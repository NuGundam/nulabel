NULABEL - P-TOUCH LABEL BATCHES
===============================
Makes Brother P-touch label batches from any database-linked .lbx template.
Nothing to install: copy this whole folder anywhere and double-click
"nulabel.exe". You only need P-touch Editor to print.

Folder contents
  nulabel.exe   the program
  template\             label layouts. Every .lbx in here shows in the Template list
                        (cat6wrap, qsfp_switch_flag, PX3-5905V TopFeed, num)
  presets\              saved batches (.json), shared with whoever copies the folder
  Labels\               generated .lbx + _DATABASE_*.csv files go here
  source\               Python source code (only needed to change the tool)

Updating an existing copy
  Run nulabel-setup.exe. It finds the copies of nulabel on this PC; pick one and
  click Update, or choose "Install to this folder" to put a copy elsewhere.
  Only the program is replaced (nulabel.exe, README.txt, source\). Your own
  templates, presets, printer profiles, settings and Labels\ are kept; new
  templates/presets from the update are added. Old program files go to _backup\.

How to use
  0. Bringing in your own files: the "Import your files" bar near the top has
       Import Excel / CSV...          rows from a spreadsheet
       Add P-touch template (.lbx)... your own label layout
       Paste from Excel               cells copied in Excel
  1. Pick a Template. The table shows one column per field in that label,
     e.g. cat6wrap = PORT, Device; qsfp_switch_flag = SW Port, Location,
     Device, Dev Port. Each row in the table is one label.
  2. Fill in the rows:
       - Double-click a cell to edit it, Tab to move to the next cell
       - 📋 Paste from Excel (Import bar, or Ctrl+V in the table): copy cells
         in the same column order, then paste
       - 📊 Import Excel / CSV (Import bar): pull rows from an existing
         .xlsx/.csv database
         (columns matched by header name)
       - Fill column: write a pattern into many rows, e.g. {rack}.SW1.{n}
  3. Rack batches: put {rack} in a cell and that row repeats for every rack
     in the Racks box (01-04, 12-09 counts down, or 1,3,7).
       {rack}   -> R01   (Rack prefix + number)
       {rackno} -> 01
       {rack+1} -> R02 (next rack), {rack-1} -> previous rack: for one
                 switch shared by two racks, e.g. PORT {rack}.SW1.46 with
                 Device {rack+1}.PM.01 gives R01.SW1.46 -> R02.PM.01.
       {n}      -> counter in Fill column; {n:02} -> 01, 02, ...
     Print: pick one rack (e.g. R03) to print just that rack, or All racks.
     A single rack adds _R03 to the file name.
     Iterate… (Ctrl+I) continues a series from the selected row(s):
       {rack}.SW1.47 -> SW1.48, SW1.49 …  Tick which columns count up.
       Select several rows (e.g. ports 21-24) to repeat the block as 25-28.
       Tick "Count up the rack too" to step the rack as well:
         R11.SW1.1 -> R12.SW1.2 -> R13.SW1.3 (untick the port column to
         keep the port and only change the rack). Rows with {rack} become
         fixed racks from the start rack you choose (R01, R02, R03 ...).
     Edit by outlet… (or double-click an outlet cell) appears for labels
       made of repeating groups, like a PDU bank (Outlet / SUT/Device /
       PSU / RU for outlets A-F). One line per outlet, top to bottom as on
       the label, with a live picture of the label. Paste a column from
       Excel into a cell to fill the lines below it; "ToR 1 - PS1" is split
       into SUT/Device "ToR 1" and PSU "PS1".
       Scroll the mouse wheel on the picture to go to the next label.
     Rules… (Ctrl+R) changes many labels at once, like the ReNamer tool:
       a list of rules that run top to bottom - Insert, Delete, Remove,
       Replace, RegEx, Case, Serialize (numbering, can restart when another
       column changes), Padding, Strip, Clean up, Rearrange and Mapping.
       Pick one column or all, the selected rows or all shown rows. The
       window shows every change before you Apply; tick a rule off to try
       without it. Save a list as a rule set to use it again. One Ctrl+Z
       undoes it all.
     Undo / Redo (Ctrl+Z / Ctrl+Y) cover every change to the table.
     Right-click a row for a menu: edit, add a row below, duplicate, iterate,
       fill, find and replace, copy / cut / paste, print only those rows, delete.

Update check
  Once a day nulabel asks GitHub what the latest version is. If it is newer,
  a small window offers to open the release page. nulabel never downloads or
  runs anything itself, and sends nothing about you.
  The ? button (top right) has Check for updates now, an on/off switch, and
  Update proxy... for networks that can't reach GitHub directly.
  To turn the check off for everyone on a PC, set the environment variable
  NULABEL_NO_UPDATE_CHECK=1, or put "update_check": false in settings.json
  next to nulabel.exe.
     Ctrl+C / Ctrl+X / Ctrl+V copy, cut and paste rows (also to and from Excel).
     Replace… (Ctrl+H) finds and replaces text, e.g. SW1 -> SW2, in the
       selected rows or all rows, in one column or all.
     F2 or Enter edits the current row; Add puts the new row below the
       selected one. F1 lists every shortcut.
     The table is remembered: close the program and it comes back as you
       left it (template, rows and batch settings).
     If long text has to be shrunk far below the label's normal size, the
       line above the preview warns how many labels are affected.
     Selecting rows: tick the box at the left of a row (the box in the
       header, or "Select all", ticks every row shown). Hotkeys:
         Click / Ctrl+click   one row / add or remove a row
         Shift+click          a range (also on the boxes)
         Alt+click a cell     every row with the same value, e.g. all
                              "SRV 2" in Note (Ctrl+Alt+click adds them)
         Ctrl+A / Esc         select all / none
         Space / Shift+Space  tick the current row / tick up to it
         Shift+Up/Down        extend; Ctrl+Shift+Home/End to top/bottom
       Delete, Duplicate, Iterate, Fill column and "Print only the selected
       rows" use the ticked rows.
     Table colours: alternating stripes and grid lines for easy reading;
     rows whose devices are all NOT USE / spare / empty are grey italic;
     a switch port used twice is shown in bold orange so duplicates stand out.
     Search (Ctrl+F) above the table shows only rows containing all the
     words you type (e.g. "BMC U13"). Esc or ✕ clears it. The search only
     hides rows on screen: Generate and the preview still use every row.
     Click a column header to sort by it (SW1.2 before SW1.10); click again
     for Z→A. Sorting changes the print order too. Ctrl+Z undoes it.
     Picking a template loads its preset automatically (the one you used
     last for that template); its presets are listed first in Preset.
  4. Copies per label: 2 = one per cable end. The hint next to the box
     changes with the type of label.
     Hover over any button, box or setting for a short explanation of it.
     Preview > Label view draws every label the way P-touch shows it.
     Zoom with the Zoom box. Click a label to jump to its row, or select
     rows to highlight their labels. The List tab shows the plain text.
  5. EASIEST: click "🖨 Print…" to print straight to the label printer —
     no P-touch Editor needed. Pick the printer (Brother labelers are listed
     first and your choice is remembered), choose All labels or Only the
     selected rows, and Print. Every label prints; nothing to set to
     "All Records". Load the tape width shown in the window.
     Cutting (in the Print window, for this print only):
       Auto cut every N labels  - full cut after every N labels
       Half cut                 - cuts the label but not the backing, so a
                                  run stays together and peels apart
       Chain printing           - the last label isn't fed/cut (saves tape;
                                  it comes out with the next print)
       Trim tape after data     - feeds and cuts the extra tape at the end
     Other P-touch printers: the tool asks each printer's driver which tape
     sizes it has and picks the one matching the label (it warns if that
     printer can't take the tape, e.g. 36 mm on a 24 mm model).
     Cut options are built in for the PT-P910BT and the PT-2700 (tapes up to
     24 mm, no half cut; install Brother's driver first). For another model, click
     "Teach cut settings…" once in the Print window: the printer's own
     settings window opens 6 times and you tick one option each time (about
     a minute, nothing prints). The result is saved in printer_profiles\
     next to the program, so everyone using this folder / zip gets it.
     Options a model doesn't have are greyed out. Non-Brother printers print
     the labels on their own page size; cutting is up to that printer.
     "Printer preferences…" still opens the driver's own settings
     (remembered per printer) for anything else.
     The right side of the Print window is a live preview of the tape as
     it comes out, with cut (red ✂), half-cut (orange) and no-cut (grey)
     lines between labels, and how many cut pieces you'll get.
     Or: Generate labels > Open in P-touch > Print.
     IMPORTANT: in P-touch's Print window, under Database choose
     "All Records". P-touch starts on "Current Record" every time, which
     prints only ONE label (easy to miss on the long PX3 PDU labels).
     Generate labels saves into the Save-to folder using File name.
     Save labels as… lets you pick the name and folder each time.
     Open in P-touch opens the label you just made. The ▾ next to it lists
     recent label files (newest first) to open an older version, Browse…
     for any .lbx, and "Open with" to pick which P-touch Editor opens them
     (Windows default, an installed version, or any program you choose).
  Tape and printer checks (USB-connected Brother P-touch)
     The Print window reads the cassette from the printer and shows it:
       "Ready: 12 mm tape, white with black text is loaded", or what is
       wrong and what to do, for example
       "The wrong tape is loaded: the printer has 12 mm tape, but these
        labels need 36 mm. Take out the 12 mm cassette, insert a 36 mm
        cassette and close the cover."
     It also reports: no cassette, cover open, empty or jammed tape, cutter
     jam, low battery, and a printer that is switched off or unplugged.
     On a PT-P910BT, P900, P900W or P950NW it also shows the battery (full,
     half, low, needs charging) and whether the power adapter is connected,
     and warns before printing on a low battery without the adapter.
     Tape left is an estimate: the printer can't measure it, so nulabel counts
     what it prints, for each tape width and colour. Click New cassette when
     you put in a full one, or Tape left... for a partly used one (or a
     cassette that isn't 8 m). It warns when a job probably won't fit, and
     never stops you from printing. Labels printed from P-touch Editor, a
     phone or another PC aren't counted.
     Print won't start until it is fixed (Retry re-checks), so no job gets
     stuck. Jobs already stuck in the queue can be cleared from the same place.
     After printing, the job is followed until it has left the printer. If the
     printer stops it part-way (tape ran out, cover opened...) a message says
     why, what is needed, and lets you try again or cancel the job.
     Resume: if a job stops part-way, choose Resume and set the last label that
     came out complete; only the rest is printed. Print... > Resume last print...
     does the same at any time until nulabel is closed. Use it when the printer
     doesn't report the problem: a PT-P910BT can't tell that the tape ran out
     or that the cover is open.
     Tape stuck? shows how to get the tape out safely. Don't pull on the tape.
     The printer has no separate cut command; on a PT-P910BT, press its power
     button twice quickly to eject and cut the last label (not when jammed).
     The preview header shows how much tape the job needs (a cassette is 8 m).
     Over Bluetooth or the network the cassette can't be read; the tool then
     only reminds you which tape to load and still watches the print job.
  Save preset… saves the table + batch settings under a name. If the name
  already exists it asks before replacing it, and the saved preset becomes
  the one that loads next time you pick that template.

Templates included
  cat6wrap          12 mm  cable wrap: switch port / device, repeated around the cable
  powerwrap         12 mm  the same wrap for power cords: PDU outlet / device PSU
  cable_flag        12 mm  fold-over flag for fiber / DAC / uplinks: From / To on both halves
  qsfp_switch_flag  12 mm  QSFP flag: switch port, location, device, device port
  device_tag        12 mm  device name + an info line (servers, switches, PDUs, KVM)
  notice            12 mm  white-on-black one-liner: DO NOT UNPLUG, FEED A, SPARE ...
  port_strip        12 mm  6 boxed numbers in a row (15 mm each) for port / outlet groups
  num               12 mm  one small number / name per label (U numbers, ports, racks)
  id_plate          36 mm  big 3-line plate: rack IDs, PDU feeds, switch names
  PX3-5905V ...     36 mm  Raritan PX3 PDU outlet strip
  Each has one or more "Basic - <template> (...)" starter presets: patch panel
  to switch, uplinks + management, PDU power cords, rack units U01-U48,
  ports 1-48, rack names, rack ID plates, PDU feed plates, warnings ...
  The new layouts are ordinary .lbx files: open one in P-touch Editor to
  change sizes or fonts (port_strip's 15 mm cell width, for example).

Presets included
  Basic - <template>      a small starter preset for every template, always
                          listed first in Preset. A template added later gets
                          one automatically (one empty row to fill in).

Adding a new label type (future templates)
  1. Design the label in P-touch Editor.
  2. File > Database > Connect to any Excel file, and link each text object
     to a column (the column headers become the field names).
  3. Save the .lbx, then click "Add P-touch template (.lbx)…" in the
     Import bar (or drop it in
     the template\ folder). Its fields show up as columns automatically.
  A template with no database link can't be batched. The tool says so.

Notes
  - Scrolling: the mouse wheel and two-finger touchpad scrolling work over
    whatever the pointer is on (table, Label view, print preview, lists).
  - Window size, position and the table/preview split are remembered
    when you close the tool (default split 60 % table / 40 % preview).
  - Dark mode: tick "Dark mode" at the top right. The choice is saved in
    settings.json in this folder, so each copy of the folder remembers its own.
    Label previews stay white, like the real tape.
  - Each .lbx is linked to its _DATABASE_ .csv by full path. If you move
    the files after generating, P-touch asks you to find the database again.
    Generating again in the new place is easier.
  - The label data is saved as a .csv (not .xlsx) on purpose: P-touch Editor
    needs extra Microsoft software (32-bit Access Runtime) to read .xlsx, so
    on many PCs an .xlsx-linked label pops up "Open Database". CSV opens
    on any PC. Labels made with an older version of this tool (.xlsx) should
    be generated again.
  - Close the _DATABASE_ .csv in Excel before generating again under the same name.
  - "Windows protected your PC" / "Unknown publisher" warning: Windows shows it
    for programs that are not digitally signed AND were downloaded (browser,
    email, GitHub, Teams chat download). To avoid it:
      * Share the folder through a OneDrive / SharePoint / Teams-synced folder
        or copy it from a network share instead of downloading it - such
        copies are not marked as downloaded, so there is no warning.
      * Or, before extracting a downloaded zip: right-click the zip >
        Properties > tick "Unblock" > OK (PowerShell: Unblock-File nulabel.zip).
        Then extract - the program runs without the warning.
      * If the warning does appear: "More info" > "Run anyway" (once).
    The only way to remove it everywhere is signing nulabel.exe with a
    code-signing certificate (e.g. your company's code-signing service).
  - Command line: "nulabel.exe" --batch "<preset name>"
    generates a preset into Labels\ without opening the window.

Rebuilding the .exe after changing source\nulabel.pyw
  pip install pyinstaller openpyxl
  pyinstaller --onefile --windowed --name nulabel --icon source\nulabel.ico --add-data "source\nulabel.ico;." --version-file source\version_info.txt source\nulabel.pyw
  then copy dist\nulabel.exe into this folder.
