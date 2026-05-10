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

1. Reads every populated MCD block in every schedule sheet of the workbook.
   Schedule sheets are detected by structure, not name — anything with `MCD`
   in cell `B2` is treated as a schedule.
2. For each populated channel, emits CSV rows for the cables on that channel
   (MC1, MC2, SOCA, TJ21).
3. The fill color of the LABEL cell drives the label background color; the
   nearest match from the workbook's `BT Colors` sheet is used.
4. SOCA and TJ21 entries are deduplicated by `(label, length)` because
   multiple channels share one physical cable.
5. Quantities default to 3 per MC label and 4 per SOCA / TJ21 label.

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
