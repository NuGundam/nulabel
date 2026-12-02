# Cable Wrap & Label Batch Tool

A Windows desktop tool for making batches of Brother P-touch labels — cable wraps,
switch-port flags, PDU outlet labels and number labels — from simple tables, and
printing them straight to the label printer.

![Main window: label table on the left, live label preview on the right](docs/screenshot-main.png)

*Rows use `{rack}` placeholders, so one table makes labels for every rack. `{rack+1}` names
the next rack for a switch shared between two racks (row SW1.46 → R02.PM.01).*

![Print window: printer, cut options and a preview of the tape with cut marks](docs/screenshot-print.png)

*Printing straight to a Brother PT printer: auto cut every 4 labels with half cuts in
between, previewed as the tape comes out.*

## Download and run

Download **`CableWrapTool.zip`** from the latest [Release](../../releases), extract the
whole zip, and double-click **`Cable Wrap Tool.exe`**. Nothing to install.
(Windows SmartScreen may warn the first time because the .exe isn't signed:
*More info → Run anyway*.)

## What it does

- **Any database-linked `.lbx` template** — the tool reads the template's merge fields
  and shows one column per field. Drop new templates in `template\` (or *Add template…*).
- **Rack batches** — put `{rack}` in a cell and the row repeats for every rack in the
  Racks box (`01-04`, `12-09`, `1,3,7`). `{rack+1}` / `{rack-1}` name the next /
  previous rack for gear shared between racks; `{rackno}` gives just the number.
- **Live label preview** drawn from the template, plus a print preview of the tape
  with cut marks.
- **Print directly** to Brother PT label printers through the Windows driver — every
  label, with auto cut (every N), half cut, chain printing and trim options. Tape size
  is matched to each printer automatically. Cut options are built in for the
  PT-P910BT; other models learn them once with **Teach cut settings…**
  (saved in `printer_profiles\`).
- Or **Generate** a `.lbx` + `_DATABASE_*.csv` for P-touch Editor (CSV works on any PC —
  `.xlsx` needs Microsoft's 32-bit Access Runtime).
- Presets (one *Basic* starter per template), Iterate (continue numbering, incl. racks),
  Fill column, search, sortable columns, undo/redo, section import from Excel/CSV,
  dark mode.

See [`README.txt`](README.txt) for the full user guide.

## Folder layout

| Path | What |
|---|---|
| `source/cable_wrap_tool.pyw` | the whole program (Python 3 + Tkinter) |
| `template/` | label layouts (`.lbx`) |
| `presets/` | saved batches (`.json`) |
| `Labels/` | generated files (created when needed, not in git) |

## Run from source / build the .exe

```powershell
pip install -r requirements.txt
python source\cable_wrap_tool.pyw
```

```powershell
pyinstaller --onefile --windowed --name "Cable Wrap Tool" --hidden-import openpyxl source\cable_wrap_tool.pyw
```

Copy `dist\Cable Wrap Tool.exe` next to `template\` and `presets\` (the tool finds
those folders next to the .exe). Headless batch: `"Cable Wrap Tool.exe" --batch "<preset name>"`.
