#!/usr/bin/env python3
"""
generate_bt_labels.py

Reads all schedule sheets from the Distro Schedule XLSM and generates a CSV
in the same format as the BT Labels sheet for use with Bartender / Primera LX500.

Output columns: size, labelName, secLabelName, location, length, qty,
                textColor, BTColorText, bgColor, BTColorBG, cable, printed, MCD
"""

import colorsys
import csv
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
import openpyxl
from openpyxl.styles.colors import COLOR_INDEX



def load_theme_colors(xlsm_path: Path) -> dict:
    """
    Read xl/theme/theme1.xml from the workbook zip and return a dict of
    {theme_index: (R, G, B)} for every color defined in the clrScheme.

    Keys are Excel's theme index as stored in a cell's fgColor.theme.  Excel
    swaps the first two pairs relative to the XML order (dk1, lt1, dk2, lt2):
      0=lt1 (White, Background 1)   1=dk1 (Black, Text 1)
      2=lt2 (Background 2)          3=dk2 (Text 2)
      4=accent1 … 9=accent6  10=hlink  11=folHlink

    Handles both <a:srgbClr val="RRGGBB"/> and
    <a:sysClr lastClr="RRGGBB" val="..."/> elements.
    """
    NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

    def hex_to_rgb(h: str):
        h = h.strip("#").upper()
        return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

    slot_order = [
        "lt1", "dk1", "lt2", "dk2",
        "accent1", "accent2", "accent3", "accent4",
        "accent5", "accent6", "hlink", "folHlink",
    ]

    theme_colors = {}
    try:
        with zipfile.ZipFile(xlsm_path) as zf:
            # theme1.xml is usually at xl/theme/theme1.xml
            candidates = [n for n in zf.namelist() if n.endswith("theme1.xml")]
            if not candidates:
                return theme_colors
            with zf.open(candidates[0]) as fh:
                tree = ET.parse(fh)

        root = tree.getroot()
        clr_scheme = root.find(f".//{{{NS}}}clrScheme")
        if clr_scheme is None:
            return theme_colors

        for idx, slot in enumerate(slot_order):
            el = clr_scheme.find(f"{{{NS}}}{slot}")
            if el is None:
                continue
            # Try srgbClr first, then sysClr (use lastClr attribute)
            srgb = el.find(f"{{{NS}}}srgbClr")
            if srgb is not None:
                theme_colors[idx] = hex_to_rgb(srgb.get("val", "FFFFFF"))
                continue
            sys_clr = el.find(f"{{{NS}}}sysClr")
            if sys_clr is not None:
                last = sys_clr.get("lastClr", "FFFFFF")
                theme_colors[idx] = hex_to_rgb(last)
    except Exception as exc:
        print(f"Warning: could not parse theme colors — {exc}", file=sys.stderr)

    return theme_colors

# Words to ignore when building a location code from initials
_FILLER_WORDS = {"THE", "OF", "AND", "FOR", "A", "AN", "IN", "ON", "AT"}

# Values in SOCA or CC columns that are NOT standalone labeled cables
SKIP_CABLE_VALUES = {"SPLICE", "DIRECT", "N/A", "NONE"}

# Color overrides: when a cell color is within THRESHOLD of a source RGB,
# the named BT color is used directly instead of the nearest-match algorithm.
# This corrects cases where Excel's default colors don't map well to BT colors.
# Format: (source_R, source_G, source_B, bt_color_name, threshold)
COLOR_OVERRIDES = [
    (255, 194,  66, "DarkOrange", 50),  # Excel default orange → BT Goldenrod (~R240 G152 B55)
    ( 57,  11, 186, "Blue",       50),  # deep purple-blue → plain Blue
    (  0, 112, 192, "Blue",       50),  # Excel default blue → Blue (nearest-match lands on DarkCyan)
    (112,  48, 160, "Purple",     40),  # Excel default purple → Purple (nearest-match lands on DarkSlateBlue)
]


def get_location(section_name: str) -> str:
    """
    Derive a short location code from a section name without any lookup table.

    Rules (in order):
      1. Strip parenthetical annotations    e.g. "(SD29 INSIDE DS)"
      2. Strip non-alphanumeric chars       e.g. "***MULES***" → "MULES"
      3. Short first word (≤3 chars)        → use as-is:  SR, SL, US
      4. Long word + number suffix          → letter+num:  VIDEO 3 → V3, LIGHTS 15 → L15
      5. Multiple content words             → initials:    WINCH GRID → WG
      6. Single long word                   → first 3:     CURTAINS → CUR
    """
    # Step 1: strip parentheticals (handle both matched and unmatched parens)
    name = re.sub(r'\s*\(.*?\)', '', section_name)   # matched: (...)
    name = re.sub(r'\s*\(.*$',   '', name)           # unmatched opening: (foo...
    name = re.sub(r'\s*\S*\).*$','', name)           # unmatched closing: ...foo)
    name = name.strip() or section_name

    # Step 2: split, strip special chars, uppercase
    raw = [re.sub(r'[^A-Z0-9]', '', w) for w in name.upper().split()]
    words = [w for w in raw if w and w not in _FILLER_WORDS]

    if not words:
        return name[:3].upper()

    first = words[0]

    # Step 3: short first word is already an abbreviation
    if len(first) <= 3 and not first.isdigit():
        return first

    # Step 4: long word followed by a number/alphanumeric token (12, 12A, 6B)
    #          → first letter + token:  VIDEO 12A → V12A, LIGHTS 15 → L15
    if len(words) >= 2 and words[1] and words[1][0].isdigit():
        return first[0] + words[1]

    # Step 5: multiple content words → initials (skip pure numbers)
    content = [w for w in words if not w.isdigit()]
    if len(content) >= 2:
        return "".join(w[0] for w in content[:3])

    # Step 6: single long word → truncate
    return (content[0] if content else first)[:3]


def load_bt_colors(wb) -> dict:
    """Return {color_name: (R,G,B)} from the BT Colors sheet."""
    ws = wb["BT Colors"]
    colors = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] and row[2]:
            name = row[1]
            hx = row[2].lstrip("#").upper()
            if len(hx) == 6:
                colors[name] = (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
    return colors


def _override_hit(cell_rgb: str, overrides) -> str | None:
    """Return the override color name whose source is within threshold of cell_rgb."""
    hex6 = cell_rgb[-6:].upper()
    r, g, b = int(hex6[0:2], 16), int(hex6[2:4], 16), int(hex6[4:6], 16)
    for sr, sg, sb, bt_name, threshold in overrides:
        if ((r - sr) ** 2 + (g - sg) ** 2 + (b - sb) ** 2) ** 0.5 <= threshold:
            return bt_name
    return None


def load_color_overrides(input_file: Path, bt_colors: dict, log=print) -> list:
    """
    Load per-job color overrides from JSON sidecar files next to the workbook.

      <folder>/colors.json                  applies to every workbook in the folder
      <folder>/<workbook stem>.colors.json  applies to this workbook only, and wins

    Each file maps a cell fill to the BT color it should print as:

      {
        "#10253F": "OliveDrab",
        "#B3A2C7": {"color": "Plum", "threshold": 30}
      }

    The short form uses a threshold of 30 (RGB distance) — tight enough to
    catch the exact swatch and near-identical shades only.  Color names must
    exist in the workbook's BT Colors sheet; unknown names are skipped with a
    warning so Bartender never receives a color it doesn't have.

    Returns a list of (r, g, b, name, threshold), most specific first.
    """
    candidates = [
        input_file.with_name(input_file.stem + ".colors.json"),
        input_file.with_name("colors.json"),
    ]
    overrides = []
    for path in candidates:
        if not path.exists():
            continue
        try:
            with open(path, encoding="utf-8") as fh:
                mapping = json.load(fh)
        except (OSError, json.JSONDecodeError) as exc:
            log(f"  ⚠ Could not read {path.name}: {exc}")
            continue
        if not isinstance(mapping, dict):
            log(f"  ⚠ {path.name}: expected an object of {{\"#RRGGBB\": \"BTColor\"}}")
            continue
        loaded = 0
        for hex_str, spec in mapping.items():
            hx = str(hex_str).strip().lstrip("#").upper()
            if len(hx) != 6 or any(ch not in "0123456789ABCDEF" for ch in hx):
                log(f"  ⚠ {path.name}: '{hex_str}' is not a #RRGGBB color — skipped")
                continue
            if isinstance(spec, dict):
                name, threshold = spec.get("color"), spec.get("threshold", 30)
            else:
                name, threshold = spec, 30
            if name not in bt_colors:
                log(f"  ⚠ {path.name}: '{name}' is not in the BT Colors sheet — skipped")
                continue
            overrides.append((int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16),
                              name, float(threshold)))
            loaded += 1
        log(f"Loaded {loaded} color override(s) from {path.name}")
    return overrides


def match_bt_color(cell_rgb: str, bt_colors: dict, job_overrides=None) -> str:
    """Return the BT Color name whose RGB is closest to cell_rgb (6-char RRGGBB).

    Overrides are checked before the nearest-match algorithm: per-job
    overrides from the colors.json sidecars first, then the built-in
    COLOR_OVERRIDES that correct Excel's default swatches.
    """
    hit = _override_hit(cell_rgb, list(job_overrides or []) + COLOR_OVERRIDES)
    if hit:
        return hit

    hex6 = cell_rgb[-6:].upper()
    r = int(hex6[0:2], 16)
    g = int(hex6[2:4], 16)
    b = int(hex6[4:6], 16)

    best, best_d = "White", float("inf")
    for name, (cr, cg, cb) in bt_colors.items():
        d = (r - cr) ** 2 + (g - cg) ** 2 + (b - cb) ** 2
        if d < best_d:
            best_d, best = d, name
    return best


def label_colors(cell_rgb: str, bt_colors: dict, job_overrides=None) -> tuple:
    """
    Return (bgColor, textColor) for a label from a cell fill.  Text contrast is
    judged against the BT color that actually prints, not the source fill, so
    an override (or a coarse nearest-match) can't leave dark text on a dark
    label.  Black fills print Black with White text.
    """
    bg = match_bt_color(cell_rgb, bt_colors, job_overrides)
    r, g, b = bt_colors.get(bg, (int(cell_rgb[-6:-4], 16), int(cell_rgb[-4:-2], 16),
                                 int(cell_rgb[-2:], 16)))
    return bg, text_color_for(f"{r:02X}{g:02X}{b:02X}")


def text_color_for(cell_rgb: str) -> str:
    """Return 'White' or 'Black' based on perceived luminance of the background."""
    hex6 = cell_rgb[-6:]
    r = int(hex6[0:2], 16) / 255
    g = int(hex6[2:4], 16) / 255
    b = int(hex6[4:6], 16) / 255
    luminance = 0.299 * r + 0.587 * g + 0.114 * b
    return "Black" if luminance > 0.5 else "White"


def _apply_tint(base_rgb: tuple, tint: float) -> str:
    """
    Apply an Office tint to a base (R,G,B) tuple and return a 6-char hex string.

    Excel tints in HLS space, changing luminance only (ECMA-376): a negative
    tint darkens (L * (1 + tint)), a positive one lightens toward white
    (L * (1 - tint) + tint).  Scaling RGB channels directly is not the same:
    it turns e.g. "Tan, Background 2, Darker 50%" (an olive brown, #948A54)
    into a flat gray.
    """
    if not tint:
        return "%02X%02X%02X" % tuple(base_rgb)
    h, l, s = colorsys.rgb_to_hls(*(v / 255 for v in base_rgb))
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    return "%02X%02X%02X" % tuple(round(v * 255) for v in colorsys.hls_to_rgb(h, l, s))


def get_cell_rgb(cell, theme_colors: dict) -> str:
    """
    Return the 6-char RRGGBB fill color of a cell.
    Handles rgb, theme (with tint) and legacy indexed fills.
    Returns 'FFFFFF' for blank/unrecognized fills.
    theme_colors is the dict returned by load_theme_colors().
    """
    fg = cell.fill.fgColor
    if cell.fill.fill_type != "solid":
        return "FFFFFF"
    if fg.type == "rgb":
        return fg.rgb[-6:]           # strip leading AA from AARRGGBB
    if fg.type == "theme":
        base = theme_colors.get(fg.theme)
        if base:
            return _apply_tint(base, fg.tint)
    if fg.type == "indexed" and fg.indexed is not None:
        # Legacy 64-color palette (files converted from .xls); a workbook may
        # define its own.  64/65 are "system" colors, treated as no fill.
        palette = getattr(cell.parent.parent, "_colors", None) or COLOR_INDEX
        if 0 <= fg.indexed < min(len(palette), 64):
            return str(palette[fg.indexed])[-6:].upper()
    return "FFFFFF"


def is_labeled_cable(value: str) -> bool:
    """Return True if a SOCA/CC column value represents a physical labeled cable."""
    if not value:
        return False
    v = str(value).strip().upper()
    if v in SKIP_CABLE_VALUES:
        return False
    return True


def get_cable_type(value: str) -> str:
    """Derive cable type from a length/identifier string."""
    v = str(value).upper().strip()
    if v.startswith("MC"):
        return "MC"
    if v.startswith("TJ"):
        return "TJ21"
    # Socapex-style  (50A*, SXX, etc.)
    return "SOCA"


# Column offsets within a half-block (0-indexed from col A).
# Left block: base = 1 (col B).  Right block: base = 14 (col O).
# Offset names relative to the block's base column:
# All offsets are RELATIVE to base (1-based column of the block's CH# column).
# Left block base=2 (col B), right block base=15 (col O).
#
# Row offsets within a block (from block_start row):
#   +0 = MCD header row
#   +1 = RACK / SOCA / TJ labels row
#   +2 = column header row
#   +3..+10 = 8 data rows

OFF_MCD      = 0   # "MCD n"         e.g. col B / col O
OFF_SECTION  = 3   # section name    e.g. col E / col R
OFF_TJ_VAL   = 10  # TJ label name   e.g. col L / col Y  (after "TJ LABEL:" header)
# SOCA A/B label positions vary between schedules, so we scan row 3 dynamically.

# Data-row column offsets from base:
OFF_LABEL  = 1   # LABEL column   (col C / col P)
OFF_MC1    = 3   # MC1 column     (col E / col R)
OFF_MC2    = 4   # MC2 column     (col F / col S)
OFF_PC     = 5   # PC column      (50A cables – not labeled via BT)
OFF_SOCA   = 6   # SOCA column    (col H / col U)
OFF_CC     = 7   # CC column      TJ21  (col I / col V)
OFF_CC2    = 8   # CC2 column     TJ21  (col J / col W)

BLOCK_PERIOD   = 12   # rows between block starts
DATA_ROW_START = 3    # offset from block start to first data row
DATA_ROW_COUNT = 8
LABELS_ROW_OFF = 1    # offset from block start to RACK/SOCA/TJ label row


# Extras categories — each extra entry is tagged with one of these so the UI
# can group them.  The order here is the order they'll appear in the dialog.
EXTRAS_CATEGORIES = [
    ("soca_orphan", "SOCA labels without cables (qty 4, no length)"),
    ("tj_orphan",   "TJ21 labels without cables (qty 4, no length)"),
    ("unpainted",   "Unpainted cells (white bg / black text)"),
]


_MCD_HEADER_RE = re.compile(r"^MCD\s+\d+$")

# Fill values treated as "no color": Excel's default white and the template's
# light-grey placeholder shading.
UNPAINTED = ("FFFFFF", "E0E0E0")


def find_blocks(ws, strict: bool = True):
    """
    Locate every MCD block in a sheet by scanning for "MCD n" header cells,
    rather than assuming the template's fixed grid (bases at columns 2 and 15,
    a block every 12 rows).  Real-world schedules get restacked, shifted a
    column, or lose a row — and a fixed grid silently drops those blocks.

    Returns a list of (row, col) block origins in sheet order.  With
    strict=True a header only counts if the column-header row two rows below
    it starts with "CH#"; that filters stray "MCD n" text and malformed blocks
    whose data would otherwise be read at the wrong offsets.
    """
    blocks = []
    for r in range(1, min(ws.max_row, 600) + 1):
        for c in range(1, min(ws.max_column, 60) + 1):
            v = ws.cell(row=r, column=c).value
            if v is None or not _MCD_HEADER_RE.match(str(v).strip()):
                continue
            if strict:
                hdr = ws.cell(row=r + 2, column=c).value
                if str(hdr).strip().upper() != "CH#":
                    continue
            blocks.append((r, c))
    return blocks


# Template header/placeholder words found in a block's labels and column-header
# rows.  Used to tell real channel data apart from empty template scaffolding.
_HEADER_WORDS = {"RACK", "CH#", "LABEL", "TONNAGE", "MC1", "MC2", "PC",
                 "SOCA", "CC", "CC2", "CONTROLLER", "CASE", "TYPE:"}


def _block_has_data(ws, r: int, c: int) -> bool:
    """
    True if the rows under an MCD header hold anything beyond template
    headers/placeholders in the cable columns.  Lets the caller warn about a
    malformed block that carries real data while staying quiet about the
    empty spare blocks every template ships with.
    """
    # Scan only the eight channel rows under the CH# header (normally +2;
    # +1 when the labels row is missing) so template footnotes below the
    # block — e.g. "^ SINGLE CABLE" — don't count as data.
    hdr_off = next((o for o in (1, 2, 3)
                    if str(ws.cell(row=r + o, column=c).value).strip().upper() == "CH#"),
                   None)
    first = r + hdr_off + 1 if hdr_off else r + 1
    for rr in range(first, first + DATA_ROW_COUNT):
        for cc in range(c + 1, c + 9):
            v = ws.cell(row=rr, column=cc).value
            if v is None:
                continue
            s = str(v).strip().upper()
            if not s or s in _HEADER_WORDS or "LABEL" in s or s.endswith(":"):
                continue
            return True
    return False


def parse_schedule(ws, bt_colors: dict, theme_colors: dict, job_overrides=None):
    """
    Return (entries, extras, notes) for every populated channel in a sheet.

    `extras` is a list of (category, entry_dict) tuples where category is one
    of the keys in EXTRAS_CATEGORIES.  These are label entries that require
    user confirmation before being included in the final output.

    `notes` is a list of human-readable strings about decisions worth showing
    the user — cables labeled from a section label because the row had no
    channel LABEL, and cables skipped because nothing could name them.
    """
    entries, extras, notes = [], [], []
    for block_start, base in find_blocks(ws):
        e, x, n = _parse_block(ws, block_start, base, bt_colors, theme_colors,
                               job_overrides)
        entries.extend(e)
        extras.extend(x)
        notes.extend(n)
    return entries, extras, notes


def _parse_block(ws, block_start: int, base: int, bt_colors: dict,
                 theme_colors: dict, job_overrides=None):
    mcd_cell     = ws.cell(row=block_start,           column=base + OFF_MCD)
    section_cell = ws.cell(row=block_start,           column=base + OFF_SECTION)

    mcd_val = mcd_cell.value
    if not mcd_val or not str(mcd_val).startswith("MCD"):
        return [], [], []

    try:
        mcd_num = int(str(mcd_val).split()[-1])
    except ValueError:
        return [], [], []

    notes = []

    section_name = section_cell.value
    # Section name is optional — if absent, derive location from the sheet name
    if section_name:
        location = get_location(str(section_name))
    else:
        location = get_location(ws.title)

    # Labels row: TJ label name is at a fixed offset; SOCA A/B label positions
    # vary between schedules so we scan the row dynamically.
    labels_row = block_start + LABELS_ROW_OFF

    # Scan labels row for section-level SOCA A and SOCA B label names.
    # SOCA A covers circuits 1-4; SOCA B covers circuits 5-8.
    # The two label values appear as non-header, non-None cells in the labels row
    # between col base+2 and base+9 (positions vary between schedules).
    header_keywords = _HEADER_WORDS

    def _is_header_like(val) -> bool:
        """True if a label-row cell is a header/placeholder, not a real label."""
        if val is None:
            return True
        s = str(val).strip().upper()
        if not s:
            return True
        if s in header_keywords:
            return True
        # "TJ LABEL:", "SOCA LABEL:", etc. — anything ending in ':' is a prompt.
        if s.endswith(":"):
            return True
        if "LABEL" in s:
            return True
        return False

    tj_label_raw = ws.cell(row=labels_row, column=base + OFF_TJ_VAL).value
    tj_label     = None if _is_header_like(tj_label_raw) else str(tj_label_raw).strip()
    soca_section_labels = []
    for scan_col in range(base + 2, base + 10):
        v = ws.cell(row=labels_row, column=scan_col).value
        if not _is_header_like(v):
            soca_section_labels.append(str(v).strip())
    # First found value = SOCA A (circuits 1-4), second = SOCA B (circuits 5-8)
    soca_a_label = soca_section_labels[0] if len(soca_section_labels) > 0 else None
    soca_b_label = soca_section_labels[1] if len(soca_section_labels) > 1 else None

    # Collect entries grouped by type so the final order within a block is:
    #   all MC1 entries → all MC2 entries → TJ21 entries → SOCA entries
    # This matches the existing BT Labels grouping (e.g. all MC100 before all MC35).
    mc1_entries  = []
    mc2_entries  = []
    tj_entries   = []
    soca_entries = []
    tj_seen      = set()
    soca_seen    = set()   # deduplicate (label, length) — multiple channels share one cable

    # Parallel buckets for rows whose LABEL cell has no fill color (black-on-white).
    # These are collected separately so the caller can prompt the user before
    # including them in the output.
    u_mc1_entries  = []
    u_mc2_entries  = []
    u_tj_entries   = []
    u_soca_entries = []
    u_tj_seen      = set()
    u_soca_seen    = set()

    # Track whether each SOCA side actually produced an entry, and capture the
    # first usable label-cell color for use on orphan entries.
    soca_a_used  = False
    soca_b_used  = False

    # Block color = first painted LABEL cell.  Found up front so rows that
    # have no LABEL of their own (ghost rows) and orphan labels can borrow it
    # even when they come before the first painted row.
    block_rgb = None
    for row_idx in range(block_start + DATA_ROW_START,
                         block_start + DATA_ROW_START + DATA_ROW_COUNT):
        rgb = get_cell_rgb(ws.cell(row=row_idx, column=base + OFF_LABEL), theme_colors)
        if rgb not in UNPAINTED:
            block_rgb = rgb
            break

    def make_entry(label_name, length, cable, qty, rgb):
        if rgb in UNPAINTED:
            bg, txt = "White", "Black"
        else:
            bg, txt = label_colors(rgb, bt_colors, job_overrides)
        return {
            "size":         "small" if cable == "TJ21" else "med",
            "labelName":    label_name,
            "secLabelName": label_name,
            "location":     location,
            "length":       length,
            "qty":          qty,
            "textColor":    txt,
            "BTColorText":  f"BTColor.{txt}",
            "bgColor":      bg,
            "BTColorBG":    f"BTColor.{bg}",
            "cable":        cable,
            "printed":      0,
            "MCD":          mcd_num,
            "_rgb":         rgb,     # source fill, for the color audit (not written to CSV)
        }

    def emit(painted_bucket, unpainted_bucket, painted_seen, unpainted_seen,
             label_name, length, cable, qty, cell, row_rgb):
        """
        Build one entry and route it.  A painted cable cell sets its own label
        color; otherwise the row's LABEL color applies.  Entries with no color
        from either source go to the "unpainted" buckets for user confirmation.
        Shared cables (TJ/SOCA) are emitted once per (label, length, color).
        """
        rgb = get_cell_rgb(cell, theme_colors)
        if rgb in UNPAINTED:
            rgb = row_rgb
        entry = make_entry(label_name, length, cable, qty, rgb)
        unpainted = rgb in UNPAINTED
        bucket = unpainted_bucket if unpainted else painted_bucket
        seen   = unpainted_seen   if unpainted else painted_seen
        if seen is not None:
            key = (label_name, length, entry["bgColor"])
            if key in seen:
                return unpainted
            seen.add(key)
        bucket.append(entry)
        return unpainted

    for row_idx in range(block_start + DATA_ROW_START,
                         block_start + DATA_ROW_START + DATA_ROW_COUNT):
        label_cell    = ws.cell(row=row_idx, column=base + OFF_LABEL)
        channel_label = label_cell.value

        ch_num    = ws.cell(row=row_idx, column=base).value  # CH# column
        mc1_cell  = ws.cell(row=row_idx, column=base + OFF_MC1)
        mc2_cell  = ws.cell(row=row_idx, column=base + OFF_MC2)
        soca_cell = ws.cell(row=row_idx, column=base + OFF_SOCA)
        cc_cell   = ws.cell(row=row_idx, column=base + OFF_CC)
        cc2_cell  = ws.cell(row=row_idx, column=base + OFF_CC2)
        mc1, mc2, soca_val, cc_val, cc2_val = (
            c.value for c in (mc1_cell, mc2_cell, soca_cell, cc_cell, cc2_cell))
        has_cable = bool(mc1 or mc2 or soca_val or cc_val or cc2_val)

        if not channel_label and not has_cable:
            continue

        row_rgb = get_cell_rgb(label_cell, theme_colors)

        # Skip unpainted rows that have no cable data at all — they're just blank.
        if row_rgb in UNPAINTED and not has_cable:
            continue

        # Ghost row: cable data but no channel LABEL.  SOCA and TJ cables can
        # still be named from the block's section labels; they borrow the
        # block color so they match their sibling labels.
        ghost = not channel_label
        if ghost and row_rgb in UNPAINTED and block_rgb:
            row_rgb = block_rgb

        def note_ghost(cable, val, name, unpainted):
            where = (" (no fill anywhere in the block — offered as an unpainted extra)"
                     if unpainted else "")
            notes.append(f"MCD {mcd_num} ch{ch_num}: no channel LABEL — "
                         f"{cable} {val} labeled from section label '{name}'{where}")

        def note_skip(cable, val, why):
            notes.append(f"MCD {mcd_num} ch{ch_num}: {cable} {val} skipped — {why}")

        if mc1 or mc2:
            if channel_label:
                if mc1:
                    emit(mc1_entries, u_mc1_entries, None, None,
                         channel_label, mc1, "MC", 3, mc1_cell, row_rgb)
                if mc2:
                    emit(mc2_entries, u_mc2_entries, None, None,
                         channel_label, mc2, "MC", 3, mc2_cell, row_rgb)
            else:
                # MC labels are named by the channel; nothing else can name them.
                for val in (mc1, mc2):
                    if val:
                        note_skip("MC", val, "no channel LABEL to name it")

        # Use the section-level TJ label if defined, otherwise fall back to
        # the individual channel label (for schedules without named TJ trunks).
        effective_tj = tj_label or channel_label
        for cell, val in ((cc_cell, cc_val), (cc2_cell, cc2_val)):
            if val and is_labeled_cable(val):
                if not effective_tj:
                    note_skip("TJ21", val, "no TJ label or channel LABEL to name it")
                    continue
                unp = emit(tj_entries, u_tj_entries, tj_seen, u_tj_seen,
                           effective_tj, val, "TJ21", 4, cell, row_rgb)
                if ghost:
                    note_ghost("TJ21", val, effective_tj, unp)

        if soca_val and is_labeled_cable(soca_val):
            # Circuits 1-4 → SOCA A label; circuits 5-8 → SOCA B label.
            # Fall back to the individual channel label if no section label defined.
            try:
                ch = int(ch_num)
            except (TypeError, ValueError):
                ch = 0
            side_label = soca_a_label if ch <= 4 else soca_b_label
            soca_name  = side_label or channel_label
            if not soca_name:
                note_skip("SOCA", soca_val, "no SOCA label or channel LABEL to name it")
            else:
                if ch <= 4:
                    soca_a_used = True
                else:
                    soca_b_used = True
                # B/O4 breakouts get 2 labels; full socapex cables get 4.
                soca_qty = 2 if str(soca_val).strip().upper().startswith("B/O") else 4
                unp = emit(soca_entries, u_soca_entries, soca_seen, u_soca_seen,
                           soca_name, soca_val, "SOCA", soca_qty, soca_cell, row_rgb)
                if ghost:
                    note_ghost("SOCA", soca_val, soca_name, unp)

    # ── Orphan detection ─────────────────────────────────────────────────────
    # Orphan = section-level label defined but no channel produced a cable
    # entry for it (painted or unpainted).  Color comes from the first colored
    # cell in the block; if the block has no color at all, default to white.
    extras = []
    o_rgb = block_rgb or "FFFFFF"
    o_bg, o_txt = label_colors(o_rgb, bt_colors, job_overrides) if block_rgb else ("White", "Black")

    def make_orphan(label_name, cable):
        return {
            "size":         "small" if cable == "TJ21" else "med",
            "labelName":    label_name,
            "secLabelName": label_name,
            "location":     location,
            "length":       "",
            "qty":          4,
            "textColor":    o_txt,
            "BTColorText":  f"BTColor.{o_txt}",
            "bgColor":      o_bg,
            "BTColorBG":    f"BTColor.{o_bg}",
            "cable":        cable,
            "printed":      0,
            "MCD":          mcd_num,
            "_rgb":         o_rgb,
        }

    # SOCA orphans: label defined in the labels row, but no channel on that
    # side produced a SOCA entry (painted or unpainted).
    if soca_a_label and not soca_a_used:
        extras.append(("soca_orphan", make_orphan(soca_a_label, "SOCA")))
    if soca_b_label and not soca_b_used:
        extras.append(("soca_orphan", make_orphan(soca_b_label, "SOCA")))

    # TJ21 orphan: section-level TJ label defined but no channel in the block
    # produced a TJ21 entry (painted or unpainted).
    if tj_label and not tj_entries and not u_tj_entries:
        extras.append(("tj_orphan", make_orphan(str(tj_label), "TJ21")))

    # Unpainted entries — each becomes an individually selectable extra.
    for u in (u_mc1_entries + u_mc2_entries + u_tj_entries + u_soca_entries):
        extras.append(("unpainted", u))

    entries = mc1_entries + mc2_entries + tj_entries + soca_entries
    return entries, extras, notes


# ── Public API ───────────────────────────────────────────────────────────────

FIELDNAMES = [
    "size", "labelName", "secLabelName", "location", "length", "qty",
    "textColor", "BTColorText", "bgColor", "BTColorBG", "cable", "printed", "MCD",
]


def _row_key(row: dict) -> tuple:
    """Identity of a label row for diffing — every CSV field except `printed`."""
    return tuple(str(row.get(f, "")) for f in FIELDNAMES if f != "printed")


def generate(input_file: Path, output_csv: Path, log=None,
             extras_confirm=None, append: bool = False):
    """
    Core entry point — can be called from the CLI or the GUI.

    Parameters
    ----------
    input_file      : Path to the source XLSM workbook.
    output_csv      : Path where the CSV should be written.
    log             : Optional callable(str) for progress messages.
                      Defaults to print().
    extras_confirm  : Optional callable(items) -> list[bool].
                      Called when the schedule contains "extras" (SOCA or
                      TJ21 orphan labels, or unpainted rows) that need user
                      confirmation before being included.

                      `items` is a list of dicts with keys:
                        - category       : str — one of EXTRAS_CATEGORIES keys
                        - category_label : str — human-readable group label
                        - description    : str — description for display
                        - entry          : dict — the label row to emit

                      Must return a list[bool] the same length as `items`;
                      True means include that item. If None, all extras are
                      silently skipped.
    append          : If True and `output_csv` already exists, keep its rows
                      exactly as they are (including their `printed` status)
                      and add only labels that aren't already in it.  Rows in
                      the file that the schedule no longer produces are kept
                      and reported.  If False, the file is rewritten.

    Returns
    -------
    (rows, by_cable, by_location)
    """
    from collections import Counter

    if log is None:
        log = print

    log(f"Reading: {input_file.name}")
    wb = openpyxl.load_workbook(input_file)

    theme_colors = load_theme_colors(input_file)
    log(f"Loaded {len(theme_colors)} theme color slots from workbook")

    bt_colors = load_bt_colors(wb)
    log(f"Loaded {len(bt_colors)} BT Colors")

    job_overrides = load_color_overrides(input_file, bt_colors, log)
    sidecar_name  = input_file.stem + ".colors.json"

    _NON_SCHEDULE = {
        "BT Labels", "BT Colors", "Other Data Validations",
        "ACTIVE TOTALS", "SPARE WORKSHEET", "TOTALS FOR PULL SHEET",
        "DISTRO CASING", "DISTRO CASING REPORT", "COPY TO PS",
    }

    # A schedule sheet is any sheet that contains at least one MCD block.
    schedule_sheets = [
        wb[name] for name in wb.sheetnames
        if name not in _NON_SCHEDULE and find_blocks(wb[name])
    ]
    log(f"Found {len(schedule_sheets)} schedule sheet(s): "
        f"{', '.join(ws.title for ws in schedule_sheets)}")

    # Existing CSV rows to preserve in append mode
    existing = []
    if append and output_csv.exists():
        with open(output_csv, newline="", encoding="utf-8") as f:
            existing = list(csv.DictReader(f))
        log(f"Append mode: {len(existing)} existing row(s) loaded from {output_csv.name}")
    existing_keys = {_row_key(r) for r in existing}

    rows       = []
    all_extras = []
    for ws in schedule_sheets:
        # Warn about MCD headers that don't sit on a well-formed block
        # (missing labels/header rows) — their data can't be read safely.
        # Empty spare blocks from the template are ignored silently.
        loose  = set(find_blocks(ws, strict=False))
        strict = set(find_blocks(ws))
        for r, c in sorted(loose - strict):
            if _block_has_data(ws, r, c):
                log(f"  ⚠ {ws.title}: '{ws.cell(row=r, column=c).value}' at row {r} "
                    f"col {c} has data but is not a well-formed block — skipped")

        entries, extras, notes = parse_schedule(ws, bt_colors, theme_colors,
                                                job_overrides)
        # Per-sheet summary of extras, grouped by category
        per_cat = Counter(cat for cat, _ in extras)
        category_label = dict(EXTRAS_CATEGORIES)
        summary = [f"{n} {category_label.get(c, c)}" for c, n in per_cat.items()]
        log(f"  {ws.title}: {len(entries)} label entries"
            + (f"  ({'; '.join(summary)})" if summary else ""))
        for n in notes:
            log(f"    · {n}")
        rows.extend(entries)
        all_extras.extend(extras)

    # In append mode, don't re-ask about extras that are already in the file.
    if existing_keys:
        all_extras = [(c, e) for c, e in all_extras if _row_key(e) not in existing_keys]

    # ── Extras handling ───────────────────────────────────────────────────────
    if all_extras and extras_confirm is not None:
        items = []
        for cat, entry in all_extras:
            if cat == "unpainted":
                desc = (f"MCD {entry['MCD']} — {entry['labelName']}  "
                        f"({entry['length']}, {entry['cable']})  [{entry['location']}]")
            else:
                desc = (f"MCD {entry['MCD']} — {entry['labelName']}  "
                        f"[{entry['location']}]")
            items.append({
                "category":       cat,
                "category_label": dict(EXTRAS_CATEGORIES).get(cat, cat),
                "description":    desc,
                "entry":          entry,
            })
        include = extras_confirm(items)
        if include is None:
            include = [False] * len(items)
        kept = [item["entry"] for item, inc in zip(items, include) if inc]
        skipped = len(items) - len(kept)
        if kept:
            log(f"Including {len(kept)} extra label(s) per user selection.")
            rows.extend(kept)
        if skipped:
            log(f"Skipping {skipped} extra label(s) per user selection.")
    elif all_extras:
        log(f"Skipping {len(all_extras)} extra label(s) (no confirmation callback).")

    # ── Color audit ───────────────────────────────────────────────────────────
    # Show every distinct cell fill and the BT color it resolved to, so a bad
    # nearest-match is visible before anything is printed.
    audit = Counter((r.get("_rgb", ""), r["bgColor"], r["textColor"]) for r in rows)
    log("\nColor audit (cell fill → label color):")
    for (rgb, bg, txt), n in sorted(audit.items(), key=lambda kv: (-kv[1], kv[0])):
        src = f"#{rgb}" if rgb and rgb not in UNPAINTED else "(no fill)"
        via = "  [job override]" if rgb and _override_hit(rgb, job_overrides) else ""
        log(f"  {src:9} → {bg}/{txt}  ({n} label{'s' if n != 1 else ''}){via}")
    log(f"  To pin a fill to a different BT color, add it to {sidecar_name} "
        f"(this workbook) or colors.json (whole folder) next to the schedule.")

    # ── Append mode merge ─────────────────────────────────────────────────────
    if existing:
        fresh_keys = {_row_key(r) for r in rows}
        new_rows   = [r for r in rows if _row_key(r) not in existing_keys]
        stale      = [r for r in existing if _row_key(r) not in fresh_keys]
        log(f"\nAppend: keeping {len(existing)} existing row(s) with their print "
            f"status; adding {len(new_rows)} new row(s).")
        for r in new_rows:
            log(f"  + MCD {r['MCD']} — {r['labelName']} {r['length']} ({r['cable']}, "
                f"{r['bgColor']})")
        if stale:
            log(f"  {len(stale)} existing row(s) are no longer produced by the "
                f"schedule (kept as-is — check whether they were changed or removed):")
            for r in stale:
                log(f"  ? MCD {r['MCD']} — {r['labelName']} {r['length']} ({r['cable']}, "
                    f"{r['bgColor']}) printed={r['printed']}")
        rows = existing + new_rows
    elif append:
        log(f"\nAppend mode: {output_csv.name} doesn't exist yet — writing a new file.")

    log(f"\nTotal label entries: {len(rows)}")

    with open(output_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDNAMES, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)

    log(f"Written: {output_csv}")

    by_cable    = dict(Counter(r["cable"]    for r in rows))
    by_location = dict(Counter(r["location"] for r in rows))
    log(f"\nBy cable type: {by_cable}")
    log(f"By location:   {by_location}")

    return rows, by_cable, by_location


# ── CLI entry point ───────────────────────────────────────────────────────────

def _prompt_path(prompt: str, must_exist: bool = False) -> Path:
    """Prompt the user for a file path, stripping any drag-and-drop quoting."""
    while True:
        raw = input(prompt).strip().strip("'\"")
        p = Path(raw).expanduser()
        if must_exist and not p.exists():
            print(f"  File not found: {p}  — please try again.")
            continue
        return p


def _cli_extras_confirm(items: list) -> list:
    """
    CLI equivalent of the GUI extras dialog.  Groups items by category and
    asks the user y/N per category.  Returns a list[bool] matching `items`.
    """
    # Group indices by category, preserving EXTRAS_CATEGORIES order.
    by_cat = {cat: [] for cat, _ in EXTRAS_CATEGORIES}
    for i, item in enumerate(items):
        by_cat.setdefault(item["category"], []).append(i)

    print("\n⚠  The schedule contains extra label(s) that need confirmation.")
    include = [False] * len(items)
    for cat, cat_label in EXTRAS_CATEGORIES:
        idxs = by_cat.get(cat) or []
        if not idxs:
            continue
        print(f"\n  {cat_label}:")
        for i in idxs:
            print(f"    • {items[i]['description']}")
        resp = input(f"  Include all of the above? [y/N]: ").strip().lower()
        if resp in ("y", "yes"):
            for i in idxs:
                include[i] = True
    return include


def main():
    input_file = _prompt_path("Input XLSM file: ", must_exist=True)
    default_csv = input_file.with_name("BT_Labels.csv")
    raw_out = input(f"Output CSV [{default_csv.name}]: ").strip().strip("'\"")
    output_csv = Path(raw_out).expanduser() if raw_out else default_csv

    append = False
    if output_csv.exists():
        resp = input(f"{output_csv.name} exists — append new labels and keep "
                     f"print status? [Y/n]: ").strip().lower()
        append = resp in ("", "y", "yes")

    print()
    generate(input_file, output_csv,
             extras_confirm=_cli_extras_confirm, append=append)


if __name__ == "__main__":
    import warnings
    warnings.filterwarnings("ignore")
    main()
