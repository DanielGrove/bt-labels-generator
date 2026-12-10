# BT Labels Generator

Generates a Bartender-compatible CSV of cable labels from a Motion Mechanics
Distro Schedule workbook (`.xlsm` / `.xlsx`). The CSV is designed for import
into Bartender label-design software driving a Primera LX500 inkjet label
printer.

The toolkit has two front-ends:

- **`generate_bt_labels.py`** — the core parser. Can be run on its own from
  the command line.
- **`BT Labels App.py`** — a Tkinter GUI wrapper. Bundled as a macOS
  application in `BT Labels Generator.app/`.

A user-facing reference for filling in the schedule template lives in
`Distro Schedule Completion Guide.docx`.

## How it works

1. Finds every MCD block in every sheet by scanning for `MCD n` header
   cells, so blocks are read wherever they actually sit — the template's
   fixed grid (blocks at columns B and O, every 12 rows) is not assumed.
   Any sheet containing at least one well-formed block is a schedule sheet,
   regardless of its name. A block with data whose header rows are missing
   is skipped with a warning in the log.
2. For each populated channel, emits CSV rows for the cables on that channel
   (MC1, MC2, SOCA, TJ21).
3. The fill color of the LABEL cell drives the label background color; the
   nearest match from the workbook's `BT Colors` sheet is used. **A painted
   cable cell overrides that** — fill an individual SOCA / MC1 / MC2 / CC /
   CC2 cell and that one label takes the cell's color instead of the row's.
   Fills are read the way Excel shows them: standard colors, theme colors
   with their lighter/darker shades (Excel's HLS tint math, and its theme
   index order where 0 = Background 1 and 1 = Text 1), and the legacy
   indexed palette of converted `.xls` files. Black fills print as Black.
   Text color is chosen against the BT color that actually prints, so black
   labels get white text.
4. SOCA and TJ21 entries are deduplicated by `(label, length, color)`
   because multiple channels share one physical cable.
5. Quantities: 3 per MC label, 4 per SOCA / TJ21 label, 2 per B/O4 breakout.
6. **Ghost rows** — a cable value in a row whose LABEL cell is empty — are
   not dropped. SOCA and TJ21 cables on such rows are named from the
   block's section labels (SOCA A/B by circuit side, the TJ label) and take
   the block color so they match their siblings; if the block has no color
   at all they're offered as "unpainted" extras instead. MC cables can only
   be named by the channel, so they're skipped. Every case is written to the
   log as a `·` note under the sheet's line, as is anything that could not
   be named.
7. Every run ends with a **color audit** in the log — each distinct cell
   fill and the BT color it resolved to, with counts — so a bad
   nearest-match is visible before anything is printed.

### Per-job color overrides

When nearest-match picks the wrong BT color for a fill (a muted lavender
landing on DarkGray, say), pin it with a JSON sidecar next to the workbook.
The app loads both of these if present:

| File | Scope |
|---|---|
| `colors.json` | every workbook in that folder |
| `<workbook stem>.colors.json` | that one workbook — wins over the folder file |

```json
{
  "#10253F": "OliveDrab",
  "#B3A2C7": { "color": "Plum", "threshold": 30 }
}
```

Keys are the cell fill as `#RRGGBB`; values are a BT color name, or an object
with `color` and an RGB-distance `threshold` (default 30 — tight enough to
catch the exact swatch and near-identical shades only). Names are validated
against the workbook's `BT Colors` sheet; unknown names and malformed hex
values are skipped with a warning. Job overrides take precedence over the
built-in corrections for Excel's default swatches (`COLOR_OVERRIDES` in
`generate_bt_labels.py`), and the color audit tags every line they produced
with `[job override]`.

### Updating an existing CSV

Tick **"Update existing CSV — keep print status, add new labels only"** in
the app (the CLI asks the same question when the output file already
exists). The existing rows are kept exactly as they are, including their
`printed` values; only labels not already in the file are appended with
`printed=0`. Rows in the file that the schedule no longer produces are kept
and listed in the log so you can decide what to do with them. Filter on
`printed=0` in Bartender to print just the new batch.

### "Extras" prompts

When the schedule contains entries that don't fit the strict rules, the
generator collects them into an **extras** list and asks the user to opt in:

- **SOCA orphan** — a section-level SOCA A/B label is defined but no channel
  on that side has a SOCA value
- **TJ21 orphan** — a section-level TJ label is defined but no channel
  produces a TJ21 entry
- **Unpainted cell** — a LABEL cell has cable data but no fill color
  (black-on-white). The generator can emit these with a white background and
  black text.

The GUI shows a checkbox dialog grouped by category (with per-group "All" /
"None" buttons); the CLI asks y/N per category.

## Code map

- `find_blocks(ws)` — locates MCD blocks by header scan; `strict=True`
  requires `CH#` two rows below the header.
- `parse_schedule(ws, bt_colors, theme_colors, job_overrides)` → `(entries,
  extras, notes)`; `_parse_block()` does the work for one block.
- `match_bt_color(rgb, bt_colors, job_overrides)` — job sidecar overrides,
  then `COLOR_OVERRIDES`, then nearest match against the BT Colors sheet.
- `load_color_overrides(input_file, bt_colors, log)` — reads the sidecars.
- `generate(input_file, output_csv, log, extras_confirm, append)` — the
  entry point used by both the CLI and the GUI.

Entries carry an internal `_rgb` (source fill) used by the audit; it is not
written to the CSV (`FIELDNAMES` is the CSV contract).

## Running

### CLI

```bash
python3 generate_bt_labels.py
```

The script will prompt for the input `.xlsm` and an output `.csv` path.

### GUI

```bash
python3 "BT Labels App.py"
```

or double-click `BT Labels Generator.app` on macOS.

## Requirements

- Python 3.9+
- `openpyxl`

```bash
pip install openpyxl
```

Tkinter ships with Python on macOS / Windows. On Linux you may need to
install it separately (e.g. `sudo apt install python3-tk`).

## Schedule template

The expected workbook layout, naming conventions, color rules, and accepted
cable-value formats are documented in
`Distro Schedule Completion Guide.docx`.
