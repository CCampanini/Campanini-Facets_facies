# --------------------------------------------------------------------------------------- #
# - FILE NAME:   CORAL AI - Coverage extraction from manually edited LabelMe JSONs (v3)
# - DATE:        2026-08-13
# - AUTHORS:     Pere Amer Sureda
#
#   Coverage is computed as a percentage of the ROI (the quadrat or polygon you
#   draw). No spatial calibration, no absolute areas.
#
#   FEATURES:
#     * ROI persistence (rois_store.json) -> a quadrat is never drawn twice
#     * Incremental CSV writing -> a crash no longer costs you the whole session
#     * Key Q = quit and save; stored ROIs and processed rows are kept
#     * Class "Non-identifiable / Mixture Complex" = fraction of the ROI
#       not covered by any polygon
#     * Label validation against the library: labels not found are flagged red
#     * make_valid() instead of a silent buffer(0), with a warning if the area changes
#     * Outputs: multi-sheet Excel + long CSV + wide photo x class matrix (for R)
# --------------------------------------------------------------------------------------- #

import os
import re
import csv
import json
import glob
import shutil
import datetime
from pathlib import Path

import cv2
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from shapely.geometry import Polygon, MultiPolygon, GeometryCollection
from shapely.ops import unary_union

try:
    from shapely.validation import make_valid
    _HAS_MAKE_VALID = True
except ImportError:                                    # shapely < 1.8
    _HAS_MAKE_VALID = False


# =============================================================================
# CONFIGURATION
# =============================================================================
CONFIG = {
    "paths": {
        "json_dir":    r"C:\Users\claud\Documents\COMUNE\STUDIO_LAVORO\Data_analysis\Projects\PhD_functional_coralligenous\Photoquadrats\Data\0-Data-Raw_annotations_JSON\PL3",
        "output_xlsx": r"C:\Users\claud\Documents\COMUNE\STUDIO_LAVORO\Data_analysis\Projects\PhD_functional_coralligenous\Photoquadrats\Data\1-Data-Annotations_w_summary\PotadeLlop3_cov_data.xlsx",
        # Set to None to disable label validation
        "library_xlsx": r"C:\Users\claud\Documents\COMUNE\STUDIO_LAVORO\Data_analysis\Projects\PhD_functional_coralligenous\Photoquadrats\Data\Library_CORAL_AI.xlsx",
    },

    # Fixed metadata: one transect / station per folder
    "metadata": {
        "Zone":     "Catalunya",
        "Station":  "Pota de Llop - Medes",
        "Transect": "3",
        "Date":     "2025-06-25",
    },

    "library": {
        # Library_CORAL_AI_labels.xlsx -> sheet "Library", column "Label"
        "sheet_name":   "Library",
        "label_column": "Label",
        "strict":       False,    # True = drop polygons whose label is not in the library
    },

    "background": {
        "enabled": True,
        "label":   "Non-identifiable / Mixture Complex",
        "short":   "Non Id.",
    },

    "workflow": {
        "roi_store":     "rois_store.json",       # relative to json_dir
        "csv_long":      "coverage_long.csv",     # relative to json_dir (incremental writing)
        "reuse_rois":    True,                    # reuse stored ROIs without asking
        "backup_store":  True,                    # keep a .bak copy of the ROI store per session
    },

    "ui": {
        "max_w":       1500,
        "max_h":       1000,
        "window_name": "ROI_SELECTION",
        "draw_limit":  None,      # None = draw every polygon
    },
}


# =============================================================================
# HELPERS
# =============================================================================

def cleanup_windows():
    try:
        cv2.destroyAllWindows()
        cv2.waitKey(1)
    except cv2.error:
        pass


def now_stamp():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def draw_text_panel(img, lines, x=10, y=10, line_h=28,
                    font_scale=0.6, thickness=2,
                    bg_color=(0, 0, 0), bg_alpha=0.6,
                    text_color=(255, 255, 255)):
    """Draw a semi-transparent panel with instruction lines on top of the image."""
    overlay = img.copy()
    width = max(
        cv2.getTextSize(l, cv2.FONT_HERSHEY_SIMPLEX, font_scale, thickness)[0][0]
        for l in lines
    ) + 20
    height = line_h * len(lines) + 10
    cv2.rectangle(overlay, (x, y), (x + width, y + height), bg_color, -1)
    cv2.addWeighted(overlay, bg_alpha, img, 1 - bg_alpha, 0, img)
    for i, line in enumerate(lines):
        cv2.putText(img, line, (x + 10, y + 25 + i * line_h),
                    cv2.FONT_HERSHEY_SIMPLEX, font_scale, text_color, thickness, cv2.LINE_AA)


# =============================================================================
# LABEL LIBRARY
# =============================================================================

_LABEL_HEADER_HINTS = ("label", "class", "classe", "taxa", "taxon", "species",
                       "especie", "espÃ¨cie", "name", "nom")


def _norm_key(text):
    """Comparison key: lowercase, collapsed spaces / underscores / dashes / dots."""
    t = str(text).strip().lower()
    t = re.sub(r"[\s_\-\.]+", " ", t)
    return t.strip()


def load_library(config):
    """
    Return a dict {normalised_key: canonical_label}.
    Returns None if no library is available (validation disabled).
    """
    path = config["paths"].get("library_xlsx")
    if not path:
        return None
    if not os.path.exists(path):
        print(f"[!] Library not found ({path}). Label validation disabled.")
        return None

    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception as e:
        print(f"[!] Could not open the library: {e}. Validation disabled.")
        return None

    sheet_name = config["library"].get("sheet_name")
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]

    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        print("[!] Library is empty. Validation disabled.")
        return None

    header = [str(c).strip() if c is not None else "" for c in rows[0]]

    # Locate the label column
    col_idx = None
    wanted = config["library"].get("label_column")
    if wanted:
        for i, h in enumerate(header):
            if _norm_key(h) == _norm_key(wanted):
                col_idx = i
                break
        if col_idx is None:
            print(f"[!] Column '{wanted}' not found. Falling back to auto-detection.")
    if col_idx is None:
        for i, h in enumerate(header):
            if any(hint in _norm_key(h) for hint in _LABEL_HEADER_HINTS):
                col_idx = i
                break
    if col_idx is None:
        col_idx = 0
        print(f"[!] No label column identified; using the first one ('{header[0]}').")

    lib = {}
    for r in rows[1:]:
        if col_idx >= len(r):
            continue
        val = r[col_idx]
        if val is None or not str(val).strip():
            continue
        canonical = str(val).strip()
        lib.setdefault(_norm_key(canonical), canonical)

    print(f"[i] Library loaded: {len(lib)} labels (column '{header[col_idx]}').")
    return lib


def resolve_label(raw_label, library):
    """
    Return (canonical_label, in_library: bool).
    With no library, return the trimmed label and in_library=True.
    """
    clean = str(raw_label).strip()
    if library is None:
        return clean, True
    canonical = library.get(_norm_key(clean))
    if canonical is None:
        return clean, False
    return canonical, True


# =============================================================================
# GEOMETRY
# =============================================================================

def _to_polygon(geom):
    """Extract the polygonal part of any geometry (or None)."""
    if geom is None or geom.is_empty:
        return None
    if isinstance(geom, Polygon):
        return geom if geom.area > 0 else None
    if isinstance(geom, MultiPolygon):
        return geom if geom.area > 0 else None
    if isinstance(geom, GeometryCollection):
        parts = [g for g in geom.geoms if isinstance(g, (Polygon, MultiPolygon)) and g.area > 0]
        if not parts:
            return None
        return unary_union(parts)
    return None


def fix_geometry(poly, tag=""):
    """
    Replacement for the silent buffer(0). Repairs self-intersecting polygons
    and warns whenever the repair changes the area appreciably.
    """
    if poly.is_valid:
        return poly

    area_before = abs(poly.area)
    if _HAS_MAKE_VALID:
        fixed = _to_polygon(make_valid(poly))
    else:
        fixed = _to_polygon(poly.buffer(0))

    if fixed is None:
        print(f"  [!] Unrecoverable geometry{(' (' + tag + ')') if tag else ''}: dropped.")
        return None

    if area_before > 0:
        delta = abs(fixed.area - area_before) / area_before
        if delta > 0.01:
            print(f"  [!] Geometry repaired{(' (' + tag + ')') if tag else ''}: "
                  f"area changed by {delta * 100:.1f}%.")
    return fixed


def shape_to_polygon(shape):
    """Convert a LabelMe shape into a valid polygon (or None)."""
    if shape.get("shape_type", "polygon") not in ("polygon", None):
        return None
    pts = [(float(x), float(y)) for x, y in shape["points"]]
    if len(pts) < 3:
        return None
    return fix_geometry(Polygon(pts), tag=shape.get("label", "?"))


def roi_to_polygon(roi_pts):
    """Build a valid ROI polygon from the clicked points."""
    poly = fix_geometry(Polygon(roi_pts), tag="ROI")
    if poly is None:
        raise ValueError("Invalid and unrecoverable ROI.")
    return poly


# =============================================================================
# LABELME JSON READING + MASK DRAWING
# =============================================================================

def load_labelme_json(json_path):
    try:
        with open(json_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (json.JSONDecodeError, UnicodeDecodeError, OSError) as e:
        print(f"  [X] Unreadable JSON: {e}")
        return None


def find_image_for_json(json_path):
    """Look for an image with the same stem in the same folder."""
    stem   = Path(json_path).stem
    parent = Path(json_path).parent
    for ext in [".jpg", ".JPG", ".jpeg", ".JPEG", ".png", ".PNG", ".bmp", ".tiff"]:
        candidate = parent / f"{stem}{ext}"
        if candidate.exists():
            return str(candidate)
    return None


_PALETTE = [(0,255,255),(0,165,255),(0,255,0),(255,0,255),(255,128,0),(128,0,255),
            (255,255,0),(0,128,255),(180,255,120),(255,80,80)]


def color_for_label(label):
    """Stable colour per class: the same species always gets the same colour."""
    return _PALETTE[hash(_norm_key(label)) % len(_PALETTE)]


def draw_labelme_shapes(img_disp, shapes, scale, draw_limit=None):
    subset = shapes if draw_limit is None else shapes[:draw_limit]
    for shape in subset:
        pts = (np.array(shape["points"]) * scale).astype(np.int32)
        if len(pts) < 3:
            continue
        color = color_for_label(shape.get("label", "?"))
        cv2.polylines(img_disp, [pts], True, color, 2)
        centroid = tuple(np.mean(pts, axis=0).astype(int))
        label = shape["label"]
        conf  = shape.get("confidence", None)
        text  = f"{label} ({conf:.2f})" if conf is not None else label
        cv2.putText(img_disp, text, centroid, cv2.FONT_HERSHEY_SIMPLEX, 0.5, (0,0,0), 2, cv2.LINE_AA)
        cv2.putText(img_disp, text, centroid, cv2.FONT_HERSHEY_SIMPLEX, 0.5, (255,255,255), 1, cv2.LINE_AA)


# =============================================================================
# INTERACTIVE ROI SELECTION
# =============================================================================

_points = []
_done   = False

QUIT = "__QUIT__"          # leave the session, saving everything done so far
DISCARD = None             # discard the current image


def _click_event(event, x, y, flags, param):
    global _points, _done
    if event == cv2.EVENT_LBUTTONDOWN:
        _points.append((x, y))
    elif event == cv2.EVENT_RBUTTONDOWN:
        _done = True


def _confirm_polygon(img_disp, points, scale, win_name):
    """Confirmation screen: ENTER saves, R restarts, X discards the image."""
    while True:
        temp = img_disp.copy()
        cv2.polylines(temp, [np.array(points, np.int32)], True, (255, 0, 0), 3)
        draw_text_panel(temp, ["Confirm selection?",
                               "ENTER: Save", "R: Redo", "X: Discard"],
                        x=20, y=20, font_scale=0.8, line_h=32)
        cv2.imshow(win_name, temp)
        key = cv2.waitKey(0) & 0xFF
        if key == 13:
            cleanup_windows()
            return [(int(x / scale), int(y / scale)) for (x, y) in points]
        if key == ord("r"):
            return "repeat"
        if key in (ord("x"), 27):
            cleanup_windows()
            return DISCARD


def interactive_roi_selection(original_img, shapes, config=CONFIG):
    """
    Show the image with its annotations and let the user click the ROI.
    Returns a list of points in original image coordinates, DISCARD or QUIT.
    """
    global _points, _done
    _points = []
    _done   = False

    img_h, img_w = original_img.shape[:2]
    max_w    = config["ui"]["max_w"]
    max_h    = config["ui"]["max_h"]
    win_name = config["ui"]["window_name"]

    scale    = min(max_w / img_w, max_h / img_h, 1.0)
    img_disp = cv2.resize(original_img, (int(img_w * scale), int(img_h * scale))) if scale < 1 else original_img.copy()

    draw_labelme_shapes(img_disp, shapes, scale, config["ui"]["draw_limit"])

    cleanup_windows()
    cv2.namedWindow(win_name, cv2.WINDOW_NORMAL)
    cv2.resizeWindow(win_name, img_disp.shape[1], img_disp.shape[0])
    cv2.setMouseCallback(win_name, _click_event)

    while True:
        temp = img_disp.copy()

        if len(_points) > 1:
            cv2.polylines(temp, [np.array(_points, np.int32)], False, (255, 0, 255), 2)
        for i, (x, y) in enumerate(_points):
            cv2.circle(temp, (x, y), 4, (0, 0, 255), -1)
            cv2.putText(temp, str(i + 1), (x + 6, y + 12),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.45, (255, 255, 255), 1)

        draw_text_panel(temp, [
            "LEFT: Add ROI point",
            "RIGHT: Close polygon",
            "Z: Undo last point",
            "S: Whole image",
            "X: Discard image",
            "Q: Quit and save",
            "ESC: Cancel image",
        ])

        cv2.imshow(win_name, temp)
        key = cv2.waitKey(10) & 0xFF

        if key == ord("z") and _points:
            _points.pop()
            _done = False
        if key == ord("s"):
            cleanup_windows()
            return [(0, 0), (img_w, 0), (img_w, img_h), (0, img_h)]
        if key == ord("q"):
            cleanup_windows()
            return QUIT
        if key in (ord("x"), 27):
            cleanup_windows()
            return DISCARD
        if _done and len(_points) >= 3:
            decision = _confirm_polygon(img_disp, _points, scale, win_name)
            if decision == "repeat":
                _points = []
                _done   = False
                continue
            return decision


# =============================================================================
# COVERAGE COMPUTATION
# =============================================================================

def compute_coverage(shapes, roi_poly, library, config):
    """
    Return (rows, photo_summary).

    Coverage of each polygon = intersection-with-ROI area / ROI area * 100.
    One row per polygon (overlaps are kept, so the sum may exceed 100%)
    plus one "Non-identifiable / Mixture Complex" row holding the fraction of
    the ROI not covered by any polygon (computed on the union, so no double
    counting there).
    """
    roi_area = roi_poly.area
    results = []
    inter_geoms = []
    n_unknown = 0

    for shape in shapes:
        poly = shape_to_polygon(shape)
        if poly is None:
            continue

        label, in_lib = resolve_label(shape.get("label", ""), library)
        if not in_lib:
            n_unknown += 1
            if config["library"]["strict"]:
                print(f"  [!] '{label}' is not in the library: polygon dropped (strict mode).")
                continue

        try:
            inter = poly.intersection(roi_poly)
        except Exception as e:
            print(f"  [!] Intersection error on '{label}': {e}")
            continue

        inter = _to_polygon(inter)
        if inter is None:
            continue

        inter_geoms.append(inter)
        results.append({
            "label":        label,
            "in_library":   in_lib,
            "confidence":   shape.get("confidence", None),
            "coverage_pct": (inter.area / roi_area * 100) if roi_area > 0 else 0.0,
        })

    # ---- Background / non-identifiable fraction ----
    if inter_geoms:
        union = _to_polygon(unary_union(inter_geoms))
        covered_px = union.area if union is not None else 0.0
    else:
        covered_px = 0.0
    covered_pct = (covered_px / roi_area * 100) if roi_area > 0 else 0.0

    background_pct = max(0.0, 100.0 - covered_pct)
    if config["background"]["enabled"]:
        results.append({
            "label":        config["background"]["label"],
            "in_library":   True,
            "confidence":   None,
            "coverage_pct": background_pct,
        })

    photo_summary = {
        "n_polygons":     len([r for r in results if r["label"] != config["background"]["label"]]),
        "n_unknown":      n_unknown,
        "covered_pct":    covered_pct,
        "background_pct": background_pct,
    }
    return results, photo_summary


# =============================================================================
# ROI PERSISTENCE
# =============================================================================

def load_roi_store(path):
    if not os.path.exists(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (json.JSONDecodeError, OSError) as e:
        print(f"[!] Could not read the ROI store ({e}). A new one will be created.")
        return {}


def save_roi_store(store, path):
    """Atomic write: the file is never left half-written."""
    tmp = f"{path}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(store, f, indent=2, ensure_ascii=False)
    os.replace(tmp, path)


# =============================================================================
# INCREMENTAL OUTPUT (CSV)
# =============================================================================

HEADERS = [
    "Zone", "Station", "Transect", "Date",
    "Photo_ID", "Class", "In_Library", "Confidence",
    "Coverage (%)",
]


class IncrementalCSV:
    """Flush every row to disk immediately, so a crash costs nothing."""

    def __init__(self, path, headers):
        self.path = path
        self.headers = headers
        self.f = open(path, "w", newline="", encoding="utf-8-sig")
        self.writer = csv.DictWriter(self.f, fieldnames=headers)
        self.writer.writeheader()
        self.f.flush()

    def write(self, rows):
        for r in rows:
            self.writer.writerow({h: r.get(h, "") for h in self.headers})
        self.f.flush()
        os.fsync(self.f.fileno())

    def close(self):
        try:
            self.f.close()
        except OSError:
            pass


# =============================================================================
# MAIN PROCESSING LOOP
# =============================================================================

def process_all_jsons(config, library):
    json_dir = config["paths"]["json_dir"]
    meta     = config["metadata"]
    wf       = config["workflow"]

    json_files = sorted(glob.glob(os.path.join(json_dir, "*.json")))
    store_path = os.path.join(json_dir, wf["roi_store"])
    # Never treat the ROI store itself as an annotation file
    json_files = [p for p in json_files if os.path.abspath(p) != os.path.abspath(store_path)]

    if not json_files:
        print(f"[X] No JSONs found in: {json_dir}")
        return [], [], {}

    store = load_roi_store(store_path)
    if store and wf["backup_store"]:
        shutil.copy2(store_path, f"{store_path}.bak")
    stems = [Path(p).stem for p in json_files]
    n_stored = sum(1 for k in store if k in stems)
    print(f"[i] {len(json_files)} JSONs found. {n_stored} already have a stored ROI.")

    csv_path = os.path.join(json_dir, wf["csv_long"])
    sink = IncrementalCSV(csv_path, HEADERS)

    all_rows, photo_rows = [], []
    unknown_labels = {}
    quit_early = False

    try:
        for i, json_path in enumerate(json_files, 1):
            photo_id = Path(json_path).stem
            print(f"\n[{i}/{len(json_files)}] {photo_id}")
            cleanup_windows()

            data = load_labelme_json(json_path)
            if data is None:
                continue
            shapes = [s for s in data.get("shapes", [])
                      if s.get("shape_type", "polygon") in ("polygon", None)]

            if not shapes:
                print("  [!] JSON has no polygons, skipping.")
                continue

            entry = store.get(photo_id) if wf["reuse_rois"] else None

            if entry and entry.get("status") == "discarded":
                print("  [>] Discarded in a previous session.")
                continue

            if entry and entry.get("points"):
                roi_points = [tuple(p) for p in entry["points"]]
                print(f"  [~] ROI reused ({len(roi_points)} points, {entry.get('saved_at','?')}).")
            else:
                img_path = find_image_for_json(json_path)
                original_img = cv2.imread(img_path) if img_path else None
                if original_img is None:
                    if img_path:
                        print("  [!] Unreadable image. Showing a black background.")
                    else:
                        print("  [!] No image found. Showing a black background.")
                    h = data.get("imageHeight", 1080)
                    w = data.get("imageWidth", 1920)
                    original_img = np.zeros((h, w, 3), dtype=np.uint8)

                roi_points = interactive_roi_selection(original_img, shapes, config)

                if roi_points == QUIT:
                    print("  [>] Session stopped by the user. Saving what is done.")
                    quit_early = True
                    break
                if roi_points is DISCARD:
                    print("  [>] Image discarded.")
                    store[photo_id] = {"status": "discarded", "saved_at": now_stamp()}
                    save_roi_store(store, store_path)
                    continue

                store[photo_id] = {
                    "status":       "ok",
                    "points":       [[int(x), int(y)] for x, y in roi_points],
                    "image_width":  data.get("imageWidth"),
                    "image_height": data.get("imageHeight"),
                    "saved_at":     now_stamp(),
                }
                save_roi_store(store, store_path)      # stored BEFORE anything is computed

            # ---- computation ----
            try:
                roi_poly = roi_to_polygon(roi_points)
            except ValueError as e:
                print(f"  [X] {e} Skipping the image.")
                continue

            results, psum = compute_coverage(shapes, roi_poly, library, config)

            rows = []
            for r in results:
                if not r["in_library"]:
                    unknown_labels[r["label"]] = unknown_labels.get(r["label"], 0) + 1
                rows.append({
                    "Zone":         meta["Zone"],
                    "Station":      meta["Station"],
                    "Transect":     meta["Transect"],
                    "Date":         meta["Date"],
                    "Photo_ID":     photo_id,
                    "Class":        r["label"],
                    "In_Library":   "YES" if r["in_library"] else "NO",
                    "Confidence":   round(r["confidence"], 4) if r["confidence"] is not None else "",
                    "Coverage (%)": round(r["coverage_pct"], 4),
                })

            sink.write(rows)                 # <- straight to disk
            all_rows.extend(rows)

            psum.update({"Photo_ID": photo_id, "Station": meta["Station"],
                         "Transect": meta["Transect"]})
            photo_rows.append(psum)

            warn = f", {psum['n_unknown']} off-library" if psum["n_unknown"] else ""
            print(f"  [OK] {psum['n_polygons']} polygons | covered {psum['covered_pct']:.1f}% | "
                  f"{config['background']['short']} {psum['background_pct']:.1f}%{warn}")

    except KeyboardInterrupt:
        print("\n\n[!] Interrupted with Ctrl+C. Saving progress.")
        quit_early = True
    finally:
        sink.close()
        save_roi_store(store, store_path)
        cleanup_windows()

    if quit_early:
        print("\n[i] Progress saved. Run the script again to continue "
              "(ROIs already drawn will not be asked for again).")

    return all_rows, photo_rows, unknown_labels


# =============================================================================
# EXCEL EXPORT
# =============================================================================

HEADER_FILL = PatternFill("solid", start_color="1F4E79")
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
BODY_FONT   = Font(name="Arial", size=10)
ALT_FILL    = PatternFill("solid", start_color="D6E4F0")
WARN_FILL   = PatternFill("solid", start_color="FFC7CE")
_side       = Side(style="thin", color="BFBFBF")
CELL_BORDER = Border(left=_side, right=_side, top=_side, bottom=_side)

COL_WIDTHS = {
    "Zone": 14, "Station": 16, "Transect": 10, "Date": 12,
    "Photo_ID": 22, "Class": 32, "In_Library": 11, "Confidence": 12,
    "Coverage (%)": 13,
}


def _write_header(ws, headers):
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER
    ws.row_dimensions[1].height = 22


def _set_widths(ws, headers, default=14):
    for c, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(c)].width = COL_WIDTHS.get(h, default)


def write_excel(rows, photo_rows, unknown_labels, config):
    output_path = config["paths"]["output_xlsx"]
    bg_label = config["background"]["label"]
    wb = openpyxl.Workbook()

    # ---------------- Sheet 1: Coverage (long format) ----------------
    ws = wb.active
    ws.title = "Coverage"
    ws.freeze_panes = "A2"
    _write_header(ws, HEADERS)

    for r_idx, row_data in enumerate(rows, 2):
        alt = (r_idx % 2 == 0)
        for c_idx, key in enumerate(HEADERS, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=row_data.get(key, ""))
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if alt:
                cell.fill = ALT_FILL
            if row_data.get("In_Library") == "NO":
                cell.fill = WARN_FILL
            if key == "Coverage (%)":
                cell.number_format = "0.0000"
            elif key == "Confidence":
                cell.number_format = "0.0000"
    _set_widths(ws, HEADERS)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{max(2, len(rows) + 1)}"

    # ---------------- Sheet 2: Summary_by_class ----------------
    ws2 = wb.create_sheet("Summary_by_class")
    h2 = ["Class", "N polygons", "N photos", "Mean Coverage (%)",
          "SD Coverage (%)", "In Library"]
    _write_header(ws2, h2)

    agg = {}
    n_photos = len({r["Photo_ID"] for r in rows}) or 1
    for r in rows:
        d = agg.setdefault(r["Class"], {"photos": set(), "n": 0, "lib": r["In_Library"]})
        d["photos"].add(r["Photo_ID"])
        d["n"] += 1

    # Mean across photos (zeros where the class is absent) -> true transect mean cover
    for r_idx, (cls, d) in enumerate(sorted(agg.items()), 2):
        per_photo = {}
        for r in rows:
            if r["Class"] == cls:
                per_photo[r["Photo_ID"]] = per_photo.get(r["Photo_ID"], 0.0) + r["Coverage (%)"]
        vals = list(per_photo.values()) + [0.0] * (n_photos - len(per_photo))
        mean = sum(vals) / len(vals)
        sd = (sum((v - mean) ** 2 for v in vals) / len(vals)) ** 0.5
        vals_out = [cls, d["n"], len(d["photos"]), round(mean, 4), round(sd, 4), d["lib"]]
        for c_idx, val in enumerate(vals_out, 1):
            cell = ws2.cell(row=r_idx, column=c_idx, value=val)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            cell.alignment = Alignment(horizontal="center")
            if c_idx in (4, 5):
                cell.number_format = "0.0000"
            if d["lib"] == "NO":
                cell.fill = WARN_FILL
    _set_widths(ws2, h2, default=16)
    ws2.freeze_panes = "A2"

    # ---------------- Sheet 3: Matrix_photo_x_class (for R) ----------------
    ws3 = wb.create_sheet("Matrix_photo_x_class")
    classes = sorted(agg.keys(), key=lambda c: (c == bg_label, c))   # background last
    photos = sorted({r["Photo_ID"] for r in rows})
    h3 = ["Photo_ID", "Station", "Transect"] + classes
    _write_header(ws3, h3)

    meta_by_photo = {r["Photo_ID"]: r for r in rows}
    matrix = {p: {c: 0.0 for c in classes} for p in photos}
    for r in rows:
        matrix[r["Photo_ID"]][r["Class"]] += r["Coverage (%)"]

    for r_idx, p in enumerate(photos, 2):
        m = meta_by_photo[p]
        base = [p, m["Station"], m["Transect"]]
        for c_idx, val in enumerate(base + [round(matrix[p][c], 4) for c in classes], 1):
            cell = ws3.cell(row=r_idx, column=c_idx, value=val)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            cell.alignment = Alignment(horizontal="center")
            if c_idx > 3:
                cell.number_format = "0.0000"
    ws3.freeze_panes = "D2"
    for c in range(1, len(h3) + 1):
        ws3.column_dimensions[get_column_letter(c)].width = 22 if c <= 3 else 16

    # ---------------- Sheet 4: Photo_summary ----------------
    ws4 = wb.create_sheet("Photo_summary")
    h4 = ["Photo_ID", "Station", "Transect", "N polygons",
          "Covered (%)", "Non Id. (%)", "Labels off-library"]
    _write_header(ws4, h4)
    for r_idx, p in enumerate(photo_rows, 2):
        vals = [p["Photo_ID"], p["Station"], p["Transect"], p["n_polygons"],
                round(p["covered_pct"], 3), round(p["background_pct"], 3), p["n_unknown"]]
        for c_idx, val in enumerate(vals, 1):
            cell = ws4.cell(row=r_idx, column=c_idx, value=val)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            cell.alignment = Alignment(horizontal="center")
            if c_idx in (5, 6):
                cell.number_format = "0.000"
            if c_idx == 7 and val:
                cell.fill = WARN_FILL
    _set_widths(ws4, h4, default=16)
    ws4.freeze_panes = "A2"

    # ---------------- Sheet 5: Labels not found in the library ----------------
    if unknown_labels:
        ws5 = wb.create_sheet("Labels_off_library")
        h5 = ["Label in JSON", "N polygons", "Suggested action"]
        _write_header(ws5, h5)
        for r_idx, (lab, n) in enumerate(sorted(unknown_labels.items(),
                                                key=lambda x: -x[1]), 2):
            for c_idx, val in enumerate([lab, n, "Check the library or the JSON"], 1):
                cell = ws5.cell(row=r_idx, column=c_idx, value=val)
                cell.font = BODY_FONT
                cell.border = CELL_BORDER
                cell.fill = WARN_FILL
        _set_widths(ws5, h5, default=30)

    # ---------------- Save (with a plan B if the file is open) ----------------
    try:
        wb.save(output_path)
    except PermissionError:
        stem = Path(output_path)
        alt = stem.with_name(f"{stem.stem}_{datetime.datetime.now():%Y%m%d_%H%M%S}{stem.suffix}")
        wb.save(alt)
        print(f"[!] '{output_path}' was open or locked.")
        output_path = str(alt)
    print(f"\n[OK] Excel saved: {output_path}")

    # ---------------- Matrix CSV (for R) ----------------
    csv_matrix = str(Path(output_path).with_name(
        Path(output_path).stem + "_matrix.csv"))
    with open(csv_matrix, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(h3)
        for p in photos:
            m = meta_by_photo[p]
            w.writerow([p, m["Station"], m["Transect"]] +
                       [round(matrix[p][c], 6) for c in classes])
    print(f"[OK] Matrix CSV saved: {csv_matrix}")


# =============================================================================
# MAIN
# =============================================================================

def main(config=CONFIG):
    print("=" * 70)
    print("CORAL AI - Coverage extraction from manual JSONs (v3)")
    print("=" * 70)
    m = config["metadata"]
    print(f"Zone: {m['Zone']} | Station: {m['Station']} | "
          f"Transect: {m['Transect']} | Date: {m['Date']}")

    library = load_library(config)

    rows, photo_rows, unknown = process_all_jsons(config, library)

    if not rows:
        print("\n[X] No rows generated. Check the JSONs and the configuration.")
        return

    print(f"\n[i] {len(rows)} rows generated over {len(photo_rows)} photos.")
    if unknown:
        print(f"[!] {len(unknown)} labels not found in the library: "
              f"{', '.join(sorted(unknown)[:8])}{' ...' if len(unknown) > 8 else ''}")
    write_excel(rows, photo_rows, unknown, config)
    print("[OK] Done!")


if __name__ == "__main__":
    main(CONFIG)
