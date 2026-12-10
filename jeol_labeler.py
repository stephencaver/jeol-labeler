"""
JEOL microprobe image labeler
=============================
Version 1.11.0 (2026-12-09)

HOW TO USE
  Windows: double-click this file (or open it in IDLE and press F5).
  Mac: right-click this file, choose Open With > IDLE, then press F5
       (or Open With > Python Launcher). Install Python from python.org first.
  It will:
    1. install any missing Python packages (first run only)
    2. ask for the folder of JEOL images (each image needs its matching .txt file)
    3. ask for the Excel file with SAMPLE, X_POS and Y_POS columns
    4. label every image and save it in a "labeled_images" subfolder
    5. print a summary and open the output folder
    6. save a list of every problem it found in labeled_images/problems.txt

  From PowerShell (Windows) you can also skip the pickers:
    py jeol_labeler.py "C:\\path\\to\\images" "C:\\path\\to\\data.xlsx"
  or from Terminal (Mac):
    python3 jeol_labeler.py "/path/to/images" "/path/to/data.xlsx"

The functions ImageAnnotatorConfig, annotate_image and process_images keep
the names and arguments of the original lab script this was rewritten from.

VERSION HISTORY
  1.11.0 2026-12-09  Saves PNG by default (was PDF). SAVE_AS = "png&pdf" saves both;
                     any of png, pdf, tif can be joined with &. A mistyped SAVE_AS
                     stops the run with a message saying what to type
  1.10.0 2026-12-09  Scale bar goes in a corner clear of the points and labels
                     (bottom-left if clear), or along the bottom/top edge if every
                     corner is crowded; SCALE_BAR_CORNER setting to fix one corner
  1.9.0  2026-12-09  Saves labeled_images/problems.txt listing every problem found:
                     skipped images, images with no points, points off their image
                     and data points that match no image (all of them, by name)
  1.8.0  2026-12-02  Works on Mac: pickers say what to choose, the output folder opens
                     in Finder, Mac "._" copies of images are ignored. First-run
                     package install works without admin rights and explains what to
                     do if it fails instead of closing the window
  1.7.2  2026-12-02  Renamed from jeol_labeler_easy.py to jeol_labeler.py
  1.7.1  2026-12-01  Leader lines only where plain labels would actually overlap a label
                     or point; summary says which images got them
  1.7.0  2026-12-01  Crowded labels go in an ordered row beside the cluster with tidy
                     leader lines to each point (replaces adjustText, no longer needed)
  1.6.0  2026-12-01  Crowded labels are spread out with leader lines (adjustText);
                     scale bar sits bottom-left on any image size and is no longer
                     greyed out by its label box
  1.5.0  2026-12-01  Points naming BSE9 are tried on BSE9a, BSE9b... by stage position
                     when there's no BSE9 image; clearer message for locked output files
  1.4.1  2026-12-01  Picker titles: folder no longer says .tif only; Excel says X-POS
  1.4.0  2026-12-01  Labels: short IDs (grt108), smaller (5 pt), no box, placed beside
                     the point instead of over it; settings at top of file
  1.3.0  2026-12-01  Column names match with hyphens or underscores (X-POS = X_POS)
  1.2.0  2026-12-01  Finds the header row even when it isn't row 1 (JEOL exports
                     start with the .MDB path)
  1.1.0  2026-12-01  Labels multiple image formats in one run
  1.0.0  2026-12-01  First easy version: folder/file pickers, auto package install,
                     per-image summary, scale bar fix
"""

__version__ = "1.11.0"

import importlib.util
import json
import os
import re
import subprocess
import sys
import sysconfig
import traceback
from datetime import datetime

# ------------------------------------------------------------------
# Settings you might want to change
# ------------------------------------------------------------------
SAVE_AS = "png"          # "png", "pdf" or "tif"; join with & to save several, e.g. "png&pdf"

# Labels
SHORT_LABELS = True      # "Un 53 GC-2C_BSE19_grt108" -> "grt108" (the part after the image name)
LABEL_FONT_SIZE = 5      # points
SHOW_LABEL_BOXES = False # white box behind each label
LABEL_OUTLINE = False    # thin white outline around label text, helps on dark areas
AVOID_OVERLAP = True     # put crowded labels in an ordered row with a line to each point

# Scale bar: "auto" puts it in whichever corner is clear of points and labels
# (bottom-left if that's clear). If every corner is crowded it slides along the bottom
# or top edge to a clear spot. Or always use one corner: "bottom-left", "bottom-right",
# "top-left" or "top-right".
SCALE_BAR_CORNER = "auto"

# Save a list of the problems found (skipped images, unmatched points...) as
# problems.txt in the labeled_images folder
SAVE_PROBLEM_LIST = True

# Image formats to label (capitals don't matter). If the same image is saved in
# more than one format, e.g. GrainA.tif and GrainA.jpg, the one listed first is used.
IMAGE_EXTENSIONS = [".tif", ".tiff", ".bmp", ".png", ".jpg", ".jpeg"]

# Point colors, font size etc. are in ImageAnnotatorConfig below.
# ------------------------------------------------------------------

SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "jeol_labeler_settings.json")


def _pause():
    """Keep a double-clicked window open so the messages can be read."""
    if "--no-pause" not in sys.argv:
        try:
            input("\nPress Enter to close...")
        except EOFError:
            pass


def ensure_packages():
    """Install pandas, matplotlib and openpyxl if they're missing."""
    required = {"pandas": "pandas", "matplotlib": "matplotlib", "openpyxl": "openpyxl"}
    missing = [pip for mod, pip in required.items() if importlib.util.find_spec(mod) is None]
    if not missing:
        return
    print("First-time setup: installing " + ", ".join(missing) + " (this takes a minute)...\n")
    cmd = [sys.executable, "-m", "pip", "install", *missing]
    try:
        try:
            subprocess.check_call(cmd)
        except subprocess.CalledProcessError:
            # Python installed for all users needs --user without admin rights
            subprocess.check_call(cmd + ["--user"])
    except (subprocess.CalledProcessError, OSError):
        msg = ("\nCouldn't install " + ", ".join(missing) + " automatically.\n"
               "Check the internet connection and run this again.")
        if os.path.exists(os.path.join(sysconfig.get_path("stdlib"), "EXTERNALLY-MANAGED")):
            msg += ("\nThis Python is managed by another program (Homebrew or similar) and "
                    "won't let packages be added. Install Python from python.org and use that.")
        else:
            msg += ("\nIf it still fails, install them by hand. In "
                    + ("PowerShell" if os.name == "nt" else "Terminal") + " run:\n  "
                    + subprocess.list2cmdline(cmd + ["--user"]))
        if __name__ != "__main__":
            raise ImportError(msg)
        print(msg)
        _pause()
        sys.exit(1)
    # pip may have used the per-user folder (it does so by itself when it can't write to
    # the main one). Python only searches that folder if it existed at startup.
    import site
    if site.ENABLE_USER_SITE is not False:
        site.addsitedir(site.getusersitepackages())
    importlib.invalidate_caches()
    print()


ensure_packages()

import matplotlib  # noqa: E402

if __name__ == "__main__":
    matplotlib.use("Agg")  # just save files, don't open plot windows

import matplotlib.colors as mcolors  # noqa: E402
from matplotlib import patheffects  # noqa: E402
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402

plt.rcParams["pdf.fonttype"] = 42


class ImageAnnotatorConfig:
    """Configuration for image annotation (same options as the original)."""

    def __init__(self, point_color='royalblue', text_color='royalblue', scalebar_color='k',
                 scalebar_text_color='k', point_size=5, text_offset_x=3, text_offset_y=2,
                 font_size=5, font_thickness=2, scalebar_xy=None, scalebar_thickness=2,
                 suffix="[-_.]", meta_extension=".txt", Sample_ID='SAMPLE', xposition='X_POS',
                 yposition='Y_POS', short_labels=True, label_outline=False,
                 scalebar_font_size=7, scalebar_box=True, avoid_overlap=True,
                 scalebar_corner="auto"):
        """
        text_offset_x / text_offset_y are in points (1/72 inch) from the point to the
        label's corner: labels sit up and to the right, or up and to the left near the
        right edge. (The original measured them in image pixels from the label centre.)
        scalebar_xy: left end of the scale bar in image pixels. None (the default)
        places it automatically, see scalebar_corner.
        scalebar_corner: "auto" puts the scale bar in a corner clear of points and
        labels (bottom-left first), or along the bottom/top edge if no corner is clear;
        "bottom-left", "bottom-right", "top-left" or "top-right" always use that corner.
        avoid_overlap: put labels of crowded points in an ordered row beside the
        cluster, each with a leader line to its point.
        """
        self.point_color = point_color
        self.text_color = text_color
        self.scalebar_color = scalebar_color
        self.scalebar_text_color = scalebar_text_color
        self.point_size = point_size
        self.text_offset_x = text_offset_x
        self.text_offset_y = text_offset_y
        self.font_size = font_size
        self.font_thickness = font_thickness
        self.scalebar_xy = scalebar_xy
        self.scalebar_thickness = scalebar_thickness
        self.suffix = suffix
        self.meta_extension = meta_extension
        self.Sample_ID = Sample_ID
        self.xposition = xposition
        self.yposition = yposition
        self.short_labels = short_labels
        self.label_outline = label_outline
        self.scalebar_font_size = scalebar_font_size
        self.scalebar_box = scalebar_box
        self.avoid_overlap = avoid_overlap
        self.scalebar_corner = scalebar_corner


def named_color_to_rgb(name):
    return mcolors.to_rgba(name)[:3]


# ------------------------------------------------------------------
# Reading inputs
# ------------------------------------------------------------------

def read_metadata(txt_path):
    """Read size, stage position and scale from a JEOL .txt file."""
    meta = {}
    with open(txt_path, encoding="utf-8", errors="replace") as f:
        for line in f:
            parts = line.strip().split()
            if len(parts) < 2:
                continue
            key = parts[0]
            try:
                if key in ("$CM_FULL_SIZE", "$CM_IMAGE_SIZE") and len(parts) >= 3:
                    meta["width"], meta["height"] = int(parts[1]), int(parts[2])
                elif key in ("$CM_STAGE_POS", "$CM_STAGE_POSITION") and len(parts) >= 3:
                    meta["stage_x"], meta["stage_y"] = float(parts[1]), float(parts[2])
                elif key in ("$$SM_MICRON_BAR", "$SM_MICRON_BAR"):
                    meta["bar_pixels"] = float(parts[1])
                elif key in ("$$SM_MICRON_MARKER", "$SM_MICRON_MARKER"):
                    m = re.search(r"([0-9]*\.?[0-9]+)", parts[1])
                    if m:
                        meta["bar_microns"] = float(m.group(1))
            except ValueError:
                pass

    labels = {
        "width": "$CM_FULL_SIZE/$CM_IMAGE_SIZE",
        "stage_x": "$CM_STAGE_POS/$CM_STAGE_POSITION",
        "bar_pixels": "$$SM_MICRON_BAR/$SM_MICRON_BAR",
        "bar_microns": "$$SM_MICRON_MARKER/$SM_MICRON_MARKER",
    }
    missing = [label for key, label in labels.items() if key not in meta]
    if missing:
        raise ValueError(f"{os.path.basename(txt_path)} is missing: " + ", ".join(missing))
    return meta


HEADER_SEARCH_ROWS = 100  # how far down a sheet to look for the header row


def _norm(value):
    """Compare column names ignoring case, spaces, hyphens and underscores (X_POS = X-POS = x pos)."""
    return re.sub(r"[^0-9a-z]", "", str(value).lower())


def _short(value, n=40):
    text = str(value).strip()
    return text if len(text) <= n else text[:n - 3] + "..."


def _from_raw(raw, config):
    """
    raw is a sheet read with no header row. Find the row holding the SAMPLE / X_POS /
    Y_POS headers (it isn't always row 1 -- JEOL exports often start with the
    database path), then return the cleaned data below it.
    """
    wanted = [config.Sample_ID, config.xposition, config.yposition]
    targets = [_norm(w) for w in wanted]
    raw = raw.dropna(how="all").dropna(axis=1, how="all")
    if raw.empty:
        raise ValueError("sheet is empty")

    for r in range(min(len(raw), HEADER_SEARCH_ROWS)):
        cells = [_norm(v) for v in raw.iloc[r].tolist()]
        if all(t in cells for t in targets):
            positions = [cells.index(t) for t in targets]
            out = raw.iloc[r + 1:, positions].copy()
            out.columns = wanted
            S, X, Y = wanted
            out[S] = out[S].fillna("").astype(str).str.strip()
            out[X] = pd.to_numeric(out[X], errors="coerce")
            out[Y] = pd.to_numeric(out[Y], errors="coerce")
            # drops blank rows, and repeated header rows further down
            out = out[(out[S] != "") & out[X].notna() & out[Y].notna()].reset_index(drop=True)
            out.attrs["header_row"] = int(raw.index[r]) + 1  # as Excel numbers it
            return out

    preview = []
    for r in range(min(len(raw), 3)):
        cells = [_short(v) for v in raw.iloc[r].tolist() if str(v) != "nan"][:6]
        preview.append(f"    row {int(raw.index[r]) + 1}: " + " | ".join(cells))
    raise ValueError(
        f"no row with {', '.join(wanted)} in the first {HEADER_SEARCH_ROWS} rows. It starts with:\n"
        + "\n".join(preview)
    )


def prepare_data(df, config=None):
    """Find and clean the SAMPLE / X_POS / Y_POS columns of an already-read DataFrame."""
    config = config or ImageAnnotatorConfig()
    raw = pd.DataFrame([list(df.columns)] + df.values.tolist())
    return _from_raw(raw, config)


def load_data(excel_path, sheet_name=None, config=None):
    """
    Read the Excel file. With no sheet given, use the first sheet that has the
    SAMPLE / X_POS / Y_POS headers (in any of its first 100 rows).
    """
    config = config or ImageAnnotatorConfig()
    if sheet_name is not None:
        return _from_raw(pd.read_excel(excel_path, sheet_name=sheet_name, header=None), config), sheet_name

    problems = []
    for name, raw in pd.read_excel(excel_path, sheet_name=None, header=None).items():
        try:
            return _from_raw(raw, config), name
        except ValueError as e:
            problems.append(f"  sheet '{name}': {e}")
    raise ValueError(
        f"No sheet in {os.path.basename(excel_path)} has the columns "
        f"{config.Sample_ID}, {config.xposition} and {config.yposition}.\n" + "\n".join(problems)
        + "\n\nIf the columns have different names, change Sample_ID, xposition and yposition "
        "in ImageAnnotatorConfig."
    )


def find_images(image_folder, image_extension=None, meta_extension=".txt"):
    """
    List images to process. image_extension can be one extension (".tif"), a list or
    tuple of them, or None for everything in IMAGE_EXTENSIONS. Capitals don't matter.
    When the same name exists in several formats, the earliest in the list is used.
    """
    if image_extension is None:
        image_extension = IMAGE_EXTENSIONS
    if isinstance(image_extension, str):
        image_extension = [image_extension]
    order = [("." + e.lstrip(".")).lower() for e in image_extension]

    by_base = {}
    for f in os.listdir(image_folder):
        # Hidden files include the "._BSE19.tif" copies a Mac leaves on USB sticks
        if f.startswith(".") or not os.path.isfile(os.path.join(image_folder, f)):
            continue
        base, ext = os.path.splitext(f)
        if ext.lower() in order:
            rank = order.index(ext.lower())
            key = base.lower()
            if key not in by_base or rank < by_base[key][0]:
                by_base[key] = (rank, f)
    return sorted((f for _, f in by_base.values()), key=str.lower)


# ------------------------------------------------------------------
# Labeling
# ------------------------------------------------------------------

def _short_label(sample, patterns):
    """Text after the image name: 'Un 53 GC-2C_BSE19_grt108' -> 'grt108'."""
    for pattern in patterns:
        parts = re.split(pattern, sample, maxsplit=1)
        rest = parts[1].strip() if len(parts) == 2 else ""
        if rest:
            return rest
    return sample


def parent_name(base):
    """
    'BSE9a' -> 'BSE9', 'BSE11b' -> 'BSE11'. Names that don't end in a number plus
    one or two letters have no parent and return None.
    """
    m = re.match(r"^(.*\d)([A-Za-z]{1,2})$", base)
    return m.group(1) if m else None


def callout_layout(xs, ys, widths, height, img_w, img_h, px_per_pt, offset=(3, 2)):
    """
    Decide where each label goes. All sizes are in image pixels; y increases downward.

    Isolated points keep a label just up and to the right of the point (left near the
    right edge). Points close enough for labels to collide are grouped; each group's
    labels go in a row just above (or below) the group, in the same left-to-right order
    as the points so leader lines don't cross. Dense groups alternate between two
    heights, with each line passing through the gap between labels. Large groups with
    room on both sides split into an upper row and a lower row.

    Returns one dict per point: x, y, ha, va for the label, and leader, a list of (x, y)
    vertices from the point to the label (None for isolated points). The number of
    crowded groups is left in callout_layout.last_crowded.
    """
    n = len(xs)
    pt = px_per_pt
    pad_x, gap, rise, vpad, margin = 2.5 * pt, 6 * pt, 1.5 * pt, 1.5 * pt, 2 * pt
    out = [None] * n
    if n == 0:
        return out
    wmax = max(widths)

    # group points whose default labels would run into each other or a neighbour
    parent = list(range(n))

    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    def plain_box(i):  # where the simple label (beside the point) would go
        near_right = xs[i] > img_w * 0.85
        bottom = ys[i] - offset[1] * pt
        if near_right:
            right = xs[i] - offset[0] * pt
            return right - widths[i], bottom - height, right, bottom
        left = xs[i] + offset[0] * pt
        return left, bottom - height, left + widths[i], bottom

    boxes = [plain_box(i) for i in range(n)]
    clear, dot = 1 * pt, 2 * pt   # breathing room around labels; radius kept clear around points

    def boxes_touch(a, b):
        return (a[0] - clear < b[2] and b[0] - clear < a[2]
                and a[1] - clear < b[3] and b[1] - clear < a[3])

    def covers_point(box, j):
        return (box[0] - dot < xs[j] < box[2] + dot) and (box[1] - dot < ys[j] < box[3] + dot)

    for i in range(n):
        for j in range(i + 1, n):
            if (boxes_touch(boxes[i], boxes[j]) or covers_point(boxes[i], j)
                    or covers_point(boxes[j], i)):
                parent[find(i)] = find(j)
    groups = {}
    for i in range(n):
        groups.setdefault(find(i), []).append(i)

    split_gap, split_margin = 2.5 * pt, 0   # tighter rows when a group is split

    def need(k, g=gap, m=margin):  # vertical room a row of k levels takes
        return g + rise + k * height + (k - 1) * vpad + m

    def levels_for(idx):
        # one row if it stays about as wide as the points, else alternate two heights
        span = max(xs[i] for i in idx) - min(xs[i] for i in idx)
        return 1 if len(idx) * (wmax + pad_x) <= span + 2 * wmax else 2

    def place_row(idx, side, k, g=gap):
        order = sorted(idx, key=lambda i: xs[i])
        step = (wmax + pad_x) if k == 1 else (wmax / 2 + pad_x)
        pos = [xs[i] for i in order]
        for a in range(1, len(pos)):                      # enforce spacing, left to right
            pos[a] = max(pos[a], pos[a - 1] + step)
        shift = sum(xs[i] for i in order) / len(order) - sum(pos) / len(pos)
        pos = [p + shift for p in pos]                    # centre the row on the points
        lo, hi = margin + wmax / 2, img_w - margin - wmax / 2
        if pos[0] < lo:
            pos = [p + (lo - pos[0]) for p in pos]
        elif pos[-1] > hi:
            pos = [p - (pos[-1] - hi) for p in pos]
        if side == "above":
            elbow = min(ys[i] for i in idx) - g
            base, sign, va = elbow - rise, -1, "bottom"
        else:
            elbow = max(ys[i] for i in idx) + g
            base, sign, va = elbow + rise, 1, "top"
        for a, i in enumerate(order):
            level = a % k
            ly = base + sign * level * (height + vpad)
            out[i] = dict(x=pos[a], y=ly, ha="center", va=va,
                          leader=[(xs[i], ys[i]), (pos[a], elbow), (pos[a], ly - sign * 0.5 * pt)])

    crowded = 0
    for idx in groups.values():
        if len(idx) > 1:
            crowded += 1
        if len(idx) == 1:
            i = idx[0]
            near_right = xs[i] > img_w * 0.85
            out[i] = dict(x=xs[i] + offset[0] * pt * (-1 if near_right else 1),
                          y=ys[i] - offset[1] * pt, ha="right" if near_right else "left",
                          va="bottom", leader=None)
            continue
        k = levels_for(idx)
        room_above = min(ys[i] for i in idx)
        room_below = img_h - max(ys[i] for i in idx)
        # Bigger groups: label the upper half above and the lower half below, so lines
        # from the two halves don't cross (e.g. two parallel lines of spots)
        if len(idx) >= 4:
            by_y = sorted(idx, key=lambda i: ys[i])
            upper, lower = by_y[:len(by_y) // 2], by_y[len(by_y) // 2:]
            ku, kl = levels_for(upper), levels_for(lower)
            # near an edge there may only be room for one height: use a wider single row
            if room_above < need(ku, split_gap, split_margin):
                ku = 1
            if room_below < need(kl, split_gap, split_margin):
                kl = 1
            if (room_above >= need(ku, split_gap, split_margin)
                    and room_below >= need(kl, split_gap, split_margin)):
                place_row(upper, "above", ku, split_gap)
                place_row(lower, "below", kl, split_gap)
                continue
        if room_above >= need(k) or room_above >= room_below:
            place_row(idx, "above", k)
        else:
            place_row(idx, "below", k)
    callout_layout.last_crowded = crowded
    return out


SCALEBAR_CORNERS = ("bottom-left", "bottom-right", "top-left", "top-right")


def label_boxes(layout, widths, height):
    """Box (left, top, right, bottom) of each label placed by callout_layout."""
    boxes = []
    for d, w in zip(layout, widths):
        left = {"left": d["x"], "right": d["x"] - w}.get(d["ha"], d["x"] - w / 2)
        top = d["y"] - height if d["va"] == "bottom" else d["y"]
        boxes.append((left, top, left + w, top + height))
    return boxes


def _segment_hits_box(p, q, box):
    """True if the line from p to q passes through box (Liang-Barsky clipping)."""
    (x0, y0), (x1, y1) = p, q
    dx, dy = x1 - x0, y1 - y0
    t0, t1 = 0.0, 1.0
    for d, lo, hi, s in ((dx, box[0], box[2], x0), (dy, box[1], box[3], y0)):
        if d == 0:
            if not lo <= s <= hi:
                return False
            continue
        a, b = (lo - s) / d, (hi - s) / d
        t0, t1 = max(t0, min(a, b)), min(t1, max(a, b))
        if t0 > t1:
            return False
    return True


def scalebar_spot(block_w, block_h, img_w, img_h, xs, ys, boxes, leaders, px_per_pt,
                  corner="auto"):
    """
    Choose where the scale bar (bar plus its text, a block_w x block_h box in image
    pixels) goes so it keeps clear of the points, labels and leader lines.

    corner: "auto" tries the four corners (bottom-left first), then other spots along
    the bottom and top edges, and takes the first that is clear; if none is, the one
    touching the fewest points, then the fewest labels and lines. Or name a corner
    from SCALEBAR_CORNERS to always use it.

    Returns (left, top, where, clashes): where is the corner name or "bottom"/"top"
    for a spot along an edge; clashes is how many points, labels and lines are within
    6 pt (about 2 mm) of the scale bar, 5 pt for labels and lines (0 when it is clear).
    """
    mx, my = img_w * 0.05, img_h * 0.06            # usual distance from the edges
    lo_x, hi_x = min(mx, max(0, img_w - block_w)), max(0, img_w - mx - block_w)
    hi_x = max(lo_x, hi_x)
    top_y = min(my, max(0, img_h - block_h))
    bottom_y = max(0, img_h - my - block_h)
    corners = {"bottom-left": (lo_x, bottom_y), "bottom-right": (hi_x, bottom_y),
               "top-left": (lo_x, top_y), "top-right": (hi_x, top_y)}
    if corner != "auto":
        spots = [(corner, *corners[corner])]
    else:
        spots = [(name, *corners[name]) for name in SCALEBAR_CORNERS]
        steps = 20
        for edge, ty in (("bottom", bottom_y), ("top", top_y)):
            spots += [(edge, lo_x + (hi_x - lo_x) * k / steps, ty) for k in range(1, steps)]

    point_room, label_room = 6 * px_per_pt, 5 * px_per_pt   # clear space kept around them

    def clashes(left, top):
        right, bottom = left + block_w, top + block_h
        near = (left - point_room, top - point_room, right + point_room, bottom + point_room)
        points = sum(near[0] < x < near[2] and near[1] < y < near[3] for x, y in zip(xs, ys))
        near = (left - label_room, top - label_room, right + label_room, bottom + label_room)
        others = sum(b[0] < near[2] and near[0] < b[2] and b[1] < near[3] and near[1] < b[3]
                     for b in boxes)
        others += sum(any(_segment_hits_box(p, q, near) for p, q in zip(line, line[1:]))
                      for line in leaders if line)
        return points, others

    best = min(((clashes(left, top), n, name, left, top)
                for n, (name, left, top) in enumerate(spots)),
               key=lambda s: (s[0], s[1]))
    (points, others), _, where, left, top = best
    return left, top, where, points + others


OUTPUT_FORMATS = ("png", "pdf", "tif")


def output_formats(save_as):
    """
    Turn the SAVE_AS setting into a list of file types: "png" -> ["png"],
    "png&pdf" -> ["png", "pdf"]. Capitals, dots, spaces, commas and + are allowed.
    """
    parts = [p.strip().lstrip(".").lower() for p in re.split(r"[&,+\s]+", str(save_as or ""))]
    formats = []
    for p in parts:
        p = {"tiff": "tif"}.get(p, p)
        if p and p not in formats:
            formats.append(p)
    bad = [p for p in formats if p not in OUTPUT_FORMATS]
    if bad or not formats:
        raise ValueError(
            f'SAVE_AS = "{save_as}" isn\'t a file type this can save. At the top of '
            'jeol_labeler.py set it to "png", "pdf" or "tif", or join them with & to '
            'save several, e.g. "png&pdf".')
    return formats


def label_image(image_folder, image_file_name, data, config=None, plot_result=False,
                save_fig="png", show_bbox=True, borrow_from=None):
    """
    Label one image using already-loaded data (from load_data / prepare_data).

    borrow_from: another image name (e.g. "BSE9" for image BSE9a). Points whose SAMPLE
    refers to that name are also tried on this image, and drawn only if their stage
    position falls inside it.

    Returns a dict:
      matched   - points whose SAMPLE names this image
      outside   - of those, how many fall outside the image (not drawn)
      borrowed  - points from borrow_from that fall inside and were drawn
      tried     - points from borrow_from that were tried
      drawn     - data index labels of every point drawn
      crowded   - groups of crowded points that got leader lines
    """
    config = config or ImageAnnotatorConfig()
    base = os.path.splitext(image_file_name)[0]
    meta = read_metadata(os.path.join(image_folder, base + config.meta_extension))
    image = plt.imread(os.path.join(image_folder, image_file_name))

    # Crop off the JEOL data bar if the saved image is taller than the photo area
    if image.shape[0] != meta["height"]:
        image = image[:meta["height"], :meta["width"]]
    height, width = image.shape[:2]

    px_per_micron = meta["bar_pixels"] / meta["bar_microns"]
    S, X, Y = config.Sample_ID, config.xposition, config.yposition
    own_pattern = re.escape(base) + config.suffix
    own = data[S].str.contains(own_pattern, regex=True)
    label_patterns = [own_pattern]
    borrowed_mask = pd.Series(False, index=data.index)
    if borrow_from:
        parent_pattern = re.escape(borrow_from) + config.suffix
        borrowed_mask = data[S].str.contains(parent_pattern, regex=True) & ~own
        label_patterns.append(parent_pattern)
    pts = data[own | borrowed_mask]

    # Stage positions are in mm; offsets from image centre in microns -> pixels
    x = width // 2 + 1000 * (meta["stage_x"] - pts[X]) * px_per_micron
    y = height // 2 - 1000 * (meta["stage_y"] - pts[Y]) * px_per_micron
    inside = (x >= 0) & (x < width) & (y >= 0) & (y < height)
    is_own = own[pts.index]
    result = {
        "matched": int(is_own.sum()),
        "outside": int((is_own & ~inside).sum()),
        "borrowed": int((~is_own & inside).sum()),
        "tried": int((~is_own).sum()),
        "outside_names": pts.loc[is_own & ~inside, S].tolist(),
    }
    # Only points inside the photo are drawn; the rest are reported in the summary
    pts, x, y = pts[inside], x[inside], y[inside]
    result["drawn"] = list(pts.index)
    result["crowded"] = 0

    point_color = named_color_to_rgb(config.point_color) if isinstance(config.point_color, str) else config.point_color
    text_color = named_color_to_rgb(config.text_color) if isinstance(config.text_color, str) else config.text_color
    bar_color = named_color_to_rgb(config.scalebar_color) if isinstance(config.scalebar_color, str) else config.scalebar_color
    bar_text_color = (named_color_to_rgb(config.scalebar_text_color)
                      if isinstance(config.scalebar_text_color, str) else config.scalebar_text_color)

    fig, ax = plt.subplots()
    try:
        if image.ndim == 2 or (image.ndim == 3 and image.shape[2] == 1):
            ax.imshow(image, cmap="gray")
        else:
            ax.imshow(image)

        ax.set_xlim(0, width)
        ax.set_ylim(height, 0)
        ax.axis("off")
        ax.apply_aspect()
        # image pixels per typographic point, to place things a fixed size from a point
        px_per_pt = width / (ax.get_window_extent().width * 72 / fig.dpi)

        ax.scatter(x, y, s=config.point_size, color=point_color, zorder=3)
        boxes, leaders = [], []
        texts = []
        for i in range(len(pts)):
            sample = pts[S].iloc[i]
            label = _short_label(sample, label_patterns) if config.short_labels else sample
            t = ax.text(0, 0, label or f"P{i + 1}", fontsize=config.font_size, color=text_color,
                        fontweight="bold", clip_on=True, zorder=4)
            if show_bbox:
                t.set_bbox(dict(facecolor="white", alpha=0.7, edgecolor="none", pad=0.5))
            if config.label_outline:
                t.set_path_effects([patheffects.withStroke(linewidth=1.2, foreground="white")])
            texts.append(t)

        if texts:
            # measure the labels in image pixels
            renderer = fig.canvas.get_renderer()
            px_per_display = width / ax.get_window_extent().width
            extents = [t.get_window_extent(renderer) for t in texts]
            widths = [e.width * px_per_display for e in extents]
            text_h = max(e.height for e in extents) * px_per_display
            layout = callout_layout(list(x), list(y), widths, text_h, width, height, px_per_pt,
                                    (config.text_offset_x, config.text_offset_y))
            result["crowded"] = callout_layout.last_crowded if config.avoid_overlap else 0
            if not config.avoid_overlap:  # simple placement for every label
                for d, xi, yi in zip(layout, x, y):
                    near_right = xi > width * 0.85
                    d.update(x=xi + config.text_offset_x * px_per_pt * (-1 if near_right else 1),
                             y=yi - config.text_offset_y * px_per_pt,
                             ha="right" if near_right else "left", va="bottom", leader=None)
            for t, d in zip(texts, layout):
                t.set_position((d["x"], d["y"]))
                t.set_ha(d["ha"])
                t.set_va(d["va"])
                if d["leader"]:
                    lx, ly = zip(*d["leader"])
                    ax.plot(lx, ly, color=text_color, linewidth=0.4, zorder=2.5,
                            solid_joinstyle="round", solid_capstyle="round")
            boxes = label_boxes(layout, widths, text_h)
            leaders = [d["leader"] for d in layout]

        # Scale bar: bar_pixels long, representing bar_microns, with its length written
        # above it. Placed last, in a corner (or along an edge) clear of points and labels.
        bar_len = meta["bar_pixels"]
        bar_label = f"{meta['bar_microns']:g} µm"
        st = ax.text(0, 0, bar_label, fontsize=config.scalebar_font_size,
                     color=bar_text_color, fontweight="bold", ha="center", va="bottom", zorder=5)
        if config.scalebar_box:
            st.set_bbox(dict(facecolor="white", alpha=0.7, edgecolor="none"))
        rise = 4 * px_per_pt                                 # text baseline above the bar
        if config.scalebar_xy is None:
            px_per_display = width / ax.get_window_extent().width
            ext = st.get_window_extent(fig.canvas.get_renderer())
            box_pad = 0.3 * config.scalebar_font_size * px_per_pt   # the white box's margin
            text_w = ext.width * px_per_display + 2 * box_pad
            text_h = ext.height * px_per_display + box_pad
            half = config.scalebar_thickness / 2 * px_per_pt
            block_w, block_h = max(bar_len, text_w), rise + text_h + half
            left, top, where, clash = scalebar_spot(
                block_w, block_h, width, height, list(x), list(y), boxes, leaders, px_per_pt,
                config.scalebar_corner)
            bx, by = left + (block_w - bar_len) / 2, top + block_h - half
            result["scalebar"], result["scalebar_clash"] = where, clash
        else:
            bx, by = config.scalebar_xy
            if by > height - 10:
                by = int(height * 0.93)
        ax.plot([bx, bx + bar_len], [by, by], color=bar_color, linewidth=config.scalebar_thickness,
                solid_capstyle="butt", zorder=6)  # drawn above the label's box
        st.set_position((bx + bar_len / 2, by - rise))

        out_folder = os.path.join(image_folder, "labeled_images")
        os.makedirs(out_folder, exist_ok=True)
        for fmt in output_formats(save_fig):
            out_file = os.path.join(out_folder, f"{base}_labeled.{fmt}")
            try:
                fig.savefig(out_file, dpi=300, bbox_inches="tight", pad_inches=0)
            except PermissionError:
                raise PermissionError(
                    f"can't save {os.path.basename(out_file)}. Is it open in another program "
                    "or being synced? Close it and run again.") from None
        if plot_result:
            plt.show()
    finally:
        plt.close(fig)
    return result


def annotate_image(image_path, data_path, data_table_name, sheet_name, image_file_name,
                   config=ImageAnnotatorConfig(), plot_result=True, save_fig='png', show_bbox=True):
    """Original interface: label one image, reading the Excel file itself."""
    data, _ = load_data(os.path.join(data_path, data_table_name), sheet_name, config)
    return label_image(image_path, image_file_name, data, config, plot_result, save_fig, show_bbox)


PROBLEMS_FILE = "problems.txt"


def write_problem_list(image_path, excel_path, sections, error=None):
    """
    Save problems.txt in the labeled_images folder. sections is a list of
    (heading, [lines]); empty sections are left out. Returns the file's path, or None
    if it couldn't be saved (that is printed, never raised: the images matter more).
    """
    out_folder = os.path.join(image_path, "labeled_images")
    path = os.path.join(out_folder, PROBLEMS_FILE)
    sections = [(h, lines) for h, lines in sections if lines]
    text = [f"JEOL image labeler v{__version__}, run {datetime.now():%Y-%m-%d %H:%M}",
            f"Images: {image_path}",
            f"Excel:  {excel_path}",
            ""]
    if error:
        text += ["The run stopped before labeling any images:", f"  {error}", ""]
    if sections:
        total = sum(len(lines) for _, lines in sections)
        text += [f"{total} problem{'s' if total != 1 else ''} found.", ""]
        for heading, lines in sections:
            text.append(heading)
            text += ["  " + line for line in lines]
            text.append("")
    elif not error:
        text += ["No problems found: every image was labeled and every data point was drawn."]
    try:
        os.makedirs(out_folder, exist_ok=True)
        with open(path, "w", encoding="utf-8-sig") as f:  # -sig so Notepad shows \u00b5 etc. right
            f.write("\n".join(text).rstrip() + "\n")
    except OSError as e:
        print(f"\n(Couldn't save {PROBLEMS_FILE}: {e}. Is it open in another program?)")
        return None
    return path


def process_images(image_path, data_path, data_table, sheet_name=None, config=ImageAnnotatorConfig(),
                   image_extension=None, plot_result=False, save_fig='png', show_bbox=False,
                   save_problems=True):
    """
    Label every image in a folder. Same arguments as the original; sheet_name and
    image_extension may now be left as None to detect them automatically.
    save_problems: also save labeled_images/problems.txt listing what went wrong.
    Returns a list of (image name, status message, ok) tuples.
    """
    excel_path = os.path.join(data_path, data_table)
    try:
        formats = output_formats(save_fig)
        data, used_sheet = load_data(excel_path, sheet_name, config)
        print(f"Data: {os.path.basename(excel_path)}, sheet '{used_sheet}', "
              f"headers on row {data.attrs.get('header_row', 1)} ({len(data)} points)")

        images = find_images(image_path, image_extension, config.meta_extension)
        if not images:
            raise ValueError(
                f"No image files found in\n  {image_path}"
            )
    except Exception as e:
        if save_problems and os.path.isdir(image_path):
            write_problem_list(image_path, excel_path, [], error=str(e).replace("\n", "\n  "))
        raise
    print(f"Images: {len(images)} in {image_path}")
    print(f"Saving as: {' and '.join(f.upper() for f in formats)}")
    exts = IMAGE_EXTENSIONS if image_extension is None else (
        [image_extension] if isinstance(image_extension, str) else image_extension)
    exts = [("." + e.lstrip(".")).lower() for e in exts]
    chosen = {os.path.splitext(f)[0].lower(): f for f in images}
    for f in sorted(os.listdir(image_path), key=str.lower):
        base, ext = os.path.splitext(f)
        if ext.lower() in exts and f not in images and base.lower() in chosen:
            print(f"  (also found {f}; using {chosen[base.lower()]})")
    print()

    # Lettered images (BSE9a, BSE9b) also get points that name the un-lettered image
    # (BSE9), as long as no image of that exact name is in the folder.
    bases_lower = {os.path.splitext(f)[0].lower() for f in images}
    borrow = {}
    for name in images:
        parent = parent_name(os.path.splitext(name)[0])
        if parent and parent.lower() not in bases_lower:
            borrow[name] = parent
    if borrow:
        groups = {}
        for name, parent in borrow.items():
            groups.setdefault(parent, []).append(os.path.splitext(name)[0])
        for parent, kids in sorted(groups.items()):
            print(f"  ({parent} points will be tried on {', '.join(kids)} by stage position)")
        print()

    S = config.Sample_ID
    results = []
    skipped, no_points, outside, crowded_bar = [], [], [], []   # for problems.txt
    named = pd.Series(False, index=data.index)   # SAMPLE names an image in the folder
    tried = pd.Series(False, index=data.index)   # tried on a lettered image
    drawn = pd.Series(False, index=data.index)   # actually drawn somewhere
    for n, name in enumerate(images, 1):
        base = os.path.splitext(name)[0]
        parent = borrow.get(name)
        prefix = f"[{n}/{len(images)}] {name}"
        try:
            r = label_image(image_path, name, data, config, plot_result, save_fig, show_bbox,
                            borrow_from=parent)
            named |= data[S].str.contains(re.escape(base) + config.suffix, regex=True)
            if parent:
                tried |= data[S].str.contains(re.escape(parent) + config.suffix, regex=True)
            drawn[r["drawn"]] = True

            parts = []
            if r["matched"]:
                p = f"{r['matched']} point{'s' if r['matched'] != 1 else ''}"
                if r["outside"]:
                    p += f", {r['outside']} outside the image (not drawn; wrong image or stage position?)"
                    outside += [f"{name}: {sample}" for sample in r["outside_names"]]
                parts.append(p)
            if r["tried"]:
                parts.append(f"{r['borrowed']} of {r['tried']} {parent} points fall inside")
            if r.get("crowded"):
                c = r["crowded"]
                parts.append(f"{c} crowded group{'s' if c != 1 else ''} given leader lines")
            if r.get("scalebar_clash"):
                spot = r["scalebar"] + ("" if "-" in r["scalebar"] else " edge")
                note = (f"scale bar ({spot}) is close to {r['scalebar_clash']} "
                        "point(s), labels or lines: no clear spot")
                parts.append(note)
                crowded_bar.append(f"{name}: {note}")
            if parts:
                msg = "; ".join(parts)
            else:
                msg = f"no matching points (SAMPLE names should contain '{base}_', '{base}-' or '{base}.')"
                no_points.append(f"{name}: {msg}")
            results.append((name, msg, bool(r["matched"] or r["borrowed"])))
        except FileNotFoundError:
            msg = f"SKIPPED: no {base}{config.meta_extension} next to the image"
            results.append((name, msg, False))
            skipped.append(f"{name}: no {base}{config.meta_extension} next to the image")
        except Exception as e:  # keep going with the other images
            msg = f"SKIPPED: {e}"
            results.append((name, msg, False))
            skipped.append(f"{name}: {e}")
        print(f"{prefix}: {msg}")

    def _list(rows):
        names = data.loc[rows, S].tolist()
        return ", ".join(names[:8]) + (" ..." if len(names) > 8 else "")

    no_image = ~named & ~tried
    not_placed = tried & ~named & ~drawn
    if no_image.any():
        print(f"\n{int(no_image.sum())} data point(s) didn't match any image name: {_list(no_image)}")
    if not_placed.any():
        print(f"\n{int(not_placed.sum())} point(s) were tried on lettered images but fall outside "
              f"all of them: {_list(not_placed)}")

    if save_problems:
        path = write_problem_list(image_path, excel_path, [
            ("Images skipped (not labeled):", skipped),
            ("Images with no matching points (labeled with the scale bar only):", no_points),
            ("Points outside their image (not drawn; wrong image or stage position?):", outside),
            ("Images where the scale bar couldn't avoid every point or label "
             "(set SCALE_BAR_CORNER at the top of jeol_labeler.py to choose a corner):",
             crowded_bar),
            ("Data points whose SAMPLE doesn't match any image name:",
             data.loc[no_image, S].tolist()),
            ("Points tried on lettered images but outside all of them:",
             data.loc[not_placed, S].tolist()),
        ])
        if path:
            print(f"\nProblems listed in {path}")
    return results


# ------------------------------------------------------------------
# Picking folders/files and running
# ------------------------------------------------------------------

def _load_settings():
    try:
        with open(SETTINGS_FILE) as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _save_settings(settings):
    try:
        with open(SETTINGS_FILE, "w") as f:
            json.dump(settings, f, indent=2)
    except OSError:
        pass


def clean_typed_path(text):
    """
    Tidy a path that was pasted, or dragged into the window: strip spaces and quotes,
    and on Mac undo Terminal's backslashes ("My\\ Folder" -> "My Folder").
    """
    path = text.strip().strip('"').strip("'")
    if os.name != "nt" and "\\" in path and not os.path.exists(path):
        path = re.sub(r"\\([ !\"#$&'()*;<>?\[\\\]`{|}~])", r"\1", path)
    return path


def _pick(dialog, title, **options):
    """Run a tkinter file dialog. Mac dialogs don't show a title, so show it as a message."""
    print(title + "...")
    if sys.platform == "darwin":
        try:
            return dialog(title=title, message=title, **options)
        except Exception:  # an old Tk without -message
            pass
    return dialog(title=title, **options)


def ask_for_inputs(settings):
    """Show folder and file pickers. Falls back to typed paths if there's no GUI."""
    try:
        import tkinter as tk
        from tkinter import filedialog
        if sys.platform == "darwin" and tk.TkVersion < 8.6:
            # Apple's built-in Python has an old Tk whose dialogs can crash
            raise RuntimeError("old Tk")
        root = tk.Tk()
    except Exception:
        if sys.platform == "darwin":
            print("(The file pickers need Python from python.org. Typing the paths works too;\n"
                  " drag a folder or file from Finder into this window to paste its path.)\n")
        image_folder = clean_typed_path(input("Paste the path to the image folder: "))
        excel = clean_typed_path(input("Paste the path to the Excel file: "))
        return image_folder or None, excel or None
    try:
        root.withdraw()
        root.attributes("-topmost", True)
        root.update()  # lets the dialogs come to the front on Mac
        image_folder = _pick(
            filedialog.askdirectory,
            "Choose the folder with the JEOL images and their .txt files",
            initialdir=settings.get("image_folder") or os.path.expanduser("~"))
        if not image_folder:
            return None, None
        excel = _pick(
            filedialog.askopenfilename,
            "Choose the Excel file with the SAMPLE, X-POS and Y-POS columns",
            initialdir=os.path.dirname(settings.get("excel_file", "")) or image_folder,
            filetypes=[("Excel files", "*.xlsx *.xls *.xlsm"), ("All files", "*.*")])
        return os.path.normpath(image_folder), (os.path.normpath(excel) if excel else None)
    finally:
        root.destroy()


def open_folder(folder):
    """Show a folder in Explorer (Windows), Finder (Mac) or the file manager (Linux)."""
    try:
        if hasattr(os, "startfile"):
            os.startfile(folder)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", folder])
        else:
            subprocess.Popen(["xdg-open", folder])
    except OSError:
        pass  # nothing to open it with; the path is printed anyway


def main():
    print(f"JEOL image labeler v{__version__}\n")
    settings = _load_settings()

    if len(sys.argv) >= 3:
        image_folder, excel = sys.argv[1], sys.argv[2]
    else:
        image_folder, excel = ask_for_inputs(settings)
    if not image_folder or not excel:
        print("Cancelled.")
        return
    if not os.path.isdir(image_folder):
        print(f"Can't find the folder: {image_folder}")
        return
    if not os.path.isfile(excel):
        print(f"Can't find the file: {excel}")
        return

    _save_settings({"image_folder": image_folder, "excel_file": excel})

    results = process_images(image_folder, os.path.dirname(excel), os.path.basename(excel),
                             config=ImageAnnotatorConfig(font_size=LABEL_FONT_SIZE,
                                                         short_labels=SHORT_LABELS,
                                                         label_outline=LABEL_OUTLINE,
                                                         avoid_overlap=AVOID_OVERLAP,
                                                         scalebar_corner=SCALE_BAR_CORNER),
                             save_fig=SAVE_AS, show_bbox=SHOW_LABEL_BOXES,
                             save_problems=SAVE_PROBLEM_LIST)

    done = sum(ok for _, _, ok in results)
    out = os.path.join(image_folder, "labeled_images")
    print(f"\nDone: {done} of {len(results)} images labeled. Output: {out}")
    if os.path.isdir(out):  # images and/or problems.txt
        open_folder(out)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"\nERROR: {e}")
        if not isinstance(e, ValueError):
            traceback.print_exc()
    _pause()
