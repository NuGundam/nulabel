<p align="center"><img src="docs/nulabel-icon.png" width="96" alt="nulabel icon"></p>

# nulabel

**Brother P-touch label batches from a table — cable wraps, switch-port flags,
PDU outlet labels and number labels — previewed live and printed straight to the
labeler.**

| Light | Dark |
|---|---|
| ![Main window, light mode: label table and live label preview](docs/screenshot-main.png) | ![Main window, dark mode](docs/screenshot-main-dark.png) |
| ![Print window, light mode: cut options and tape preview with cut marks](docs/screenshot-print.png) | ![Print window, dark mode](docs/screenshot-print-dark.png) |

*Top: rows use `{rack}` placeholders, so one table makes labels for every rack; `{rack+1}`
names the next rack for a switch shared between two racks (SW1.46 → R02.PM.01).
Bottom: printing straight to a Brother PT printer — auto cut every 4 labels with half
cuts in between, previewed as the tape comes out.*

## Download and run

Download **`nulabel.zip`** from the latest [Release](../../releases), extract the whole
zip, and double-click **`nulabel.exe`**. Nothing to install.

### Updating with nulabel-setup.exe

Each Release also has **`nulabel-setup.exe`**. It searches the PC for copies of
nulabel (Desktop, Documents, Downloads, OneDrive, Program Files, and every folder nulabel
has been started from) and lists them with their version. Pick one and click **Update**, or
choose **Install to this folder** and *Browse…* to put a copy somewhere else.

- Updating replaces only the program: `nulabel.exe`, `README.txt`, `source\`.
- Your templates, presets and printer profiles are **never overwritten**; new ones that ship
  with the update are added next to them. `settings.json` and `Labels\` are left alone.
- The replaced program files are kept in `_backup\` in that folder (last 3 updates).
- If nulabel is open there, setup offers to close it (it saves your table first).
- Optional desktop / Start menu shortcuts. Files setup writes aren't marked as downloaded,
  so only setup itself can trigger the SmartScreen warning below.

### Avoiding the "Windows protected your PC" warning

Windows shows it for programs that are **not code-signed** *and* were **downloaded**
(browser, email, GitHub, a Teams chat download). Either of these avoids it:

- **Unblock the zip before extracting:** right-click `nulabel.zip` → *Properties* →
  tick **Unblock** → *OK* (or `Unblock-File nulabel.zip` in PowerShell), then extract.
- **Share it without a download:** put the folder in a OneDrive / SharePoint / Teams-synced
  folder or copy it from a network share — those copies aren't marked as downloaded.

If it does appear: *More info → Run anyway* (once). Removing it for everyone needs the .exe
signed with a code-signing certificate.

## What it does

- **Import your files** — the bar at the top brings in rows from an **Excel / CSV** file,
  your own **P-touch template (.lbx)**, or cells **pasted from Excel**.
- **Tick-box selection** — tick rows (or *Select all*); Shift+click for a range, Ctrl+click
  to add one, **Alt+click** a cell to grab every row with that value (e.g. all `SRV 2`),
  Ctrl+A / Esc for all / none.
- **Hover help** — rest the mouse on any button, box or setting for a short explanation.
- **Any database-linked `.lbx` template** — reads the template's merge fields and shows
  one column per field. Drop new templates in `template\` (or *Add P-touch template* in the Import bar).
- **Rack batches** — put `{rack}` in a cell and the row repeats for every rack in the
  Racks box (`01-04`, `12-09`, `1,3,7`). `{rack+1}` / `{rack-1}` name the next /
  previous rack for gear shared between racks; `{rackno}` gives just the number.
- **Live label preview** drawn from the template, and a **print preview** of the tape
  with full-cut / half-cut marks.
- **Print directly** to Brother PT label printers through the Windows driver — every
  label, with auto cut (every N), half cut, chain printing and trim. Tape size is
  matched to each printer. Cut options are built in for the PT-P910BT and PT-2700; other models
  learn them once with **Teach cut settings…** (saved in `printer_profiles\`).
- **Tape check before printing** — on a USB-connected P-touch the Print window reads the
  cassette from the printer and says exactly what is wrong and what is needed ("the printer
  has 12 mm tape, but these labels need 36 mm…", no cassette, cover open, empty tape,
  switched off). The print job is then followed, and a job the printer stops part-way can be
  retried or cancelled from a clear message. The preview shows how much tape the job needs.
- **Editing comfort** — right-click menu, copy / cut / paste rows (also with Excel), find and
  replace (Ctrl+H), F2 / Enter to edit, F1 for all shortcuts; the table is restored when the
  program is reopened; a warning when long text prints much smaller than the rest.
- Or **Generate** a `.lbx` + `_DATABASE_*.csv` for P-touch Editor (CSV opens on any PC —
  `.xlsx` needs Microsoft's 32-bit Access Runtime).
- **Edit by outlet** for labels made of repeating groups (PDU banks): one line per outlet in label
  order, a live picture of the label, and paste a column from Excel (`ToR 1 - PS1` splits into device + PSU).
- **Rules…** (Ctrl+R) to change many labels at once, ReNamer-style: an ordered list of Insert, Delete,
  Replace, RegEx, Case, Serialize, Padding, Strip, Clean up, Rearrange and Mapping rules with a live
  before/after preview; save lists as rule sets.
- **Update check** (notify only): once a day it reads the latest release number from GitHub and offers to
  open the release page. It never downloads or runs anything. Turn it off in the **?** menu, with
  `NULABEL_NO_UPDATE_CHECK=1`, or with `"update_check": false` in `settings.json`.
- Presets (a *Basic* starter per template), Iterate (continue numbering, incl. racks),
  Fill column, search, sortable columns, undo/redo, section import from Excel/CSV,
  duplicate-port highlighting, light and dark mode.

Full user guide: [`README.txt`](README.txt).

## Templates included

| Template | Tape | For |
|---|---|---|
| `cat6wrap` | 12 mm | cable wrap — switch port / device, repeated around the cable |
| `powerwrap` | 12 mm | the same wrap for power cords — PDU outlet / device PSU |
| `cable_flag` | 12 mm | fold-over flag for fiber / DAC / uplinks — From / To on both halves |
| `qsfp_switch_flag` | 12 mm | QSFP flag — switch port, location, device, device port |
| `device_tag` | 12 mm | device name + info line (servers, switches, PDUs, KVM) |
| `notice` | 12 mm | white-on-black one-liner — DO NOT UNPLUG, FEED A, SPARE … |
| `port_strip` | 12 mm | 6 boxed numbers in a row for port / outlet groups |
| `num` | 12 mm | one small number or name per label (U numbers, ports, racks) |
| `id_plate` | 36 mm | big 3-line plate — rack IDs, PDU feeds, switch names |
| `PX3-5905V - 208V - TopFeed` | 36 mm | Raritan PX3 PDU outlet strip |

Each comes with one or more *Basic* starter presets (patch panel to switch, uplinks,
PDU power cords, rack units U01–U48, rack ID plates, warnings …).

## Folder layout

| Path | What |
|---|---|
| `source/nulabel.pyw` | the whole program (Python 3 + Tkinter) |
| `source/nulabel.ico` | app icon |
| `template/` | label layouts (`.lbx`) |
| `presets/` | saved batches (`.json`) |
| `Labels/` | generated files (created when needed, not in git) |

## Run from source / build the .exe

```powershell
pip install -r requirements.txt
python source\nulabel.pyw
```

```powershell
pyinstaller --onefile --windowed --name nulabel --icon source\nulabel.ico --add-data "source\nulabel.ico;." --version-file source\version_info.txt --hidden-import openpyxl source\nulabel.pyw
```

Copy `dist\nulabel.exe` next to `template\` and `presets\` (it finds those folders next to
the .exe). Headless batch: `nulabel.exe --batch "<preset name>"`.

Build the setup (run in a folder holding `nulabel.exe`, `README.txt`, `template\`,
`presets\`, `printer_profiles\`, `source\` — it bundles those as the payload):

```powershell
python source\nulabel_setup.pyw --make-payload payload .
pyinstaller --onefile --windowed --name nulabel-setup --icon source\nulabel.ico --add-data "source\nulabel.ico;." --add-data "payload;payload" --version-file source\setup_version_info.txt source\nulabel_setup.pyw
```
