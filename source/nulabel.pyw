"""
nulabel - Brother P-touch label batches (cable wraps, flags, PDU outlet labels)
-------------------------------------------------------------------------------
Builds Brother P-touch label batches for ANY .lbx template that is linked to a
database (P-touch Editor: File > Database > Connect).  The tool reads the
template's merge fields and shows one column per field.  Each row in the table
is one label.

Batching
  * Put {rack} in any cell and the row is repeated for every rack in the
    Racks box ({rack} -> R01, {rackno} -> 01). {rack+1} / {rack-1} = the next /
    previous rack, for gear shared between racks (one switch serving two racks).
  * "Copies per label" repeats each label (2 = one per cable end).
  * "Fill column..." writes patterns like {rack}.SW1.{n} with a counter.

Output: a .csv database plus a copy of the template linked to it.  Open the
.lbx in P-touch Editor and use File > Print > All Records.

Templates live in the template\\ folder next to the program; drop new .lbx
files there and they appear in the list.
"""
import csv
import json
import os
import re
import shutil
import sys
import zipfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

try:
    import openpyxl
except ImportError:  # pragma: no cover
    openpyxl = None

# Everything is relative to the tool's own folder, so the folder can be copied
# anywhere. Frozen (.exe): folder of the exe. Script in source\: folder above.
if getattr(sys, "frozen", False):
    HERE = os.path.dirname(os.path.abspath(sys.executable))
else:
    HERE = os.path.dirname(os.path.abspath(__file__))
    if os.path.basename(HERE).lower() == "source":
        HERE = os.path.dirname(HERE)
VERSION = "1.9.0"  # shown in the window title; keep source/version_info.txt in step
BOX_OFF, BOX_ON = "☐", "☒"   # table tick boxes (ticked = X)
BOX_SOME = BOX_OFF   # some rows ticked: the "N selected" count says how many
TABLE_TIP = ("Select all ticks every row shown — untick to clear. Ticked rows are what Delete, Duplicate, "
             "Iterate, Fill column and 'Print only the selected rows' work on.\n\n"
             "Selecting: tick the ☐ boxes, or click a row; Ctrl+click adds/removes one row, "
             "Shift+click selects a range, Alt+click selects every row with the same value "
             "(e.g. all 'SRV 2'; Ctrl+Alt+click adds). Ctrl+A all, Esc none, Space ticks the "
             "current row, Shift+↑/↓ extends, Ctrl+Shift+Home/End selects to the top/bottom.\n\n"
             "Table: double-click a cell to edit (Tab moves on), click a column header to sort. "
             "Orange = switch port used twice, grey = spare / NOT USE.")
PRESET_DIR = os.path.join(HERE, "presets")
LABELS_DIR = os.path.join(HERE, "Labels")
TEMPLATE_DIR = os.path.join(HERE, "template")
NOTE = "Note"  # extra, non-printing column


# ------------------------------------------------------------- templates ----
class Template:
    """Reads the merge fields and tape info out of a .lbx file."""

    def __init__(self, path):
        self.path = path
        self.name = os.path.splitext(os.path.basename(path))[0]
        with zipfile.ZipFile(path) as z:
            self.xml = z.read("label.xml").decode("utf-8")
        db = re.search(r"<database:database\b[^>]*>", self.xml)
        self.has_db = db is not None
        self.has_header = True
        if db:
            m = re.search(r'containsFieldName="(\w+)"', db.group())
            self.has_header = not (m and m.group(1) == "false")
        raw = re.findall(r'<database:dbMergeFieldStyle\b[^>]*\bfieldName="([^"]*)"', self.xml)
        if not raw:  # older files: fall back to the objects' merge names
            raw = re.findall(r'dbMergeFieldStyleName="([^"]*)"', self.xml)
        seen, fields = set(), []
        for f in raw:
            if f and f not in seen:
                seen.add(f)
                fields.append(f)
        self.fields = self._nice_order(fields)
        p = re.search(r'<style:paper\b[^>]*>', self.xml)
        self.info = ""
        if p:
            g = lambda a: float(re.search(a + r'="([\d.]+)pt"', p.group()).group(1))
            try:
                tape, length = g("width"), g("height")  # P-touch: width = tape
                self.info = f"Tape {tape / 72 * 25.4:.0f} mm, label {length / 72 * 25.4:.0f} mm"
            except (AttributeError, ValueError):
                pass

    @staticmethod
    def _nice_order(fields):
        # 'Outlet F', 'PSU E', ... -> group by trailing letter A..Z, keep order
        def key(item):
            i, f = item
            parts = f.rsplit(" ", 1)
            suf = parts[1] if len(parts) == 2 and len(parts[1]) == 1 else ""
            return (suf, i)
        if sum(1 for f in fields if re.search(r" [A-Z]$", f)) >= len(fields) * 0.8 and len(fields) > 3:
            return [f for _, f in sorted(enumerate(fields), key=key)]
        return fields


def list_templates():
    os.makedirs(TEMPLATE_DIR, exist_ok=True)
    return sorted(f for f in os.listdir(TEMPLATE_DIR) if f.lower().endswith(".lbx"))


# ----------------------------------------------------------------- logic ----
def parse_racks(text, pad=2):
    """'01-04' -> [01..04]; '12-09' -> [12..09]; '1,3,7-8' ok."""
    racks = []
    for part in re.split(r"[,\s;]+", text.strip()):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            step = 1 if b >= a else -1
            racks += [str(n).zfill(pad) for n in range(a, b + step, step)]
        elif part.isdigit():
            racks.append(part.zfill(pad))
        else:
            racks.append(part)
    return racks


def apply_counter(pattern, n):
    """{n} -> 5, {n:02} or {n:2} -> 05, {n:03} -> 005."""
    return re.sub(r"\{n(?::0?(\d+))?\}", lambda m: str(n).zfill(int(m.group(1) or 0)), pattern)


def bump_number(text, by):
    """Add `by` to the last number in text, keeping zero padding: U01 -> U02, SW1.9 -> SW1.10."""
    m = None
    for m in re.finditer(r"\d+", text):
        pass
    if not m:
        return text
    old = m.group()
    new = str(max(0, int(old) + by))
    if old.startswith("0") and len(old) > 1:
        new = new.zfill(len(old))
    return text[:m.start()] + new + text[m.end():]


def natural_key(value):
    """Sort like a person: SW1.2 before SW1.10, blanks last, case ignored."""
    v = str(value).strip()
    parts = tuple((0, int(t), "") if t.isdigit() else (1, 0, t.lower()) for t in re.split(r"(\d+)", v) if t)
    return (v == "", parts)


def bump_rack(text, by, prefix="R"):
    """Add `by` to the rack number written as <prefix><digits> (R01 -> R02),
    keeping zero padding. Only a token starting a word is touched, so U01 or
    SW1 are left alone."""
    if not prefix:
        return text
    m = re.search(r"(?<![A-Za-z0-9])" + re.escape(prefix) + r"(\d+)", text)
    if not m:
        return text
    old = m.group(1)
    new = str(max(0, int(old) + by)).zfill(len(old))
    return text[:m.start(1)] + new + text[m.end(1):]


class Tooltip:
    """Small info box that appears when the mouse rests on a widget."""
    current = None
    colors = {"bg": "#ffffff", "fg": "#1f2328", "border": "#8c959f"}

    def __init__(self, widget, text, delay=550):
        self.w, self.text, self.delay = widget, text, delay
        self.job = None
        self.tip = None
        widget.bind("<Enter>", self._enter, add="+")
        widget.bind("<Leave>", self._leave, add="+")
        widget.bind("<ButtonPress>", self._leave, add="+")
        widget.bind("<Destroy>", self._leave, add="+")

    def _enter(self, _e=None):
        self._cancel()
        self.job = self.w.after(self.delay, self._show)

    def _leave(self, _e=None):
        self._cancel()
        self._hide()

    def _cancel(self):
        if self.job:
            try:
                self.w.after_cancel(self.job)
            except tk.TclError:
                pass
            self.job = None

    def _show(self):
        self.job = None
        if Tooltip.current:
            Tooltip.current._hide()
        try:
            x, y = self.w.winfo_pointerxy()
        except tk.TclError:
            return
        c = Tooltip.colors
        tip = tk.Toplevel(self.w)
        tip.wm_overrideredirect(True)
        try:
            tip.attributes("-topmost", True)
        except tk.TclError:
            pass
        frame = tk.Frame(tip, background=c["border"], padx=1, pady=1)
        frame.pack()
        tk.Label(frame, text=self.text, justify="left", wraplength=340, background=c["bg"], foreground=c["fg"],
                 font=("Segoe UI", 9), padx=8, pady=5).pack()
        tip.update_idletasks()
        sw, sh = tip.winfo_screenwidth(), tip.winfo_screenheight()
        tw, th = tip.winfo_reqwidth(), tip.winfo_reqheight()
        tx, ty = x + 14, y + 20
        if tx + tw > sw - 4:
            tx = max(4, sw - tw - 4)
        if ty + th > sh - 40:
            ty = max(4, y - th - 10)
        tip.wm_geometry(f"+{tx}+{ty}")
        self.tip = tip
        Tooltip.current = self

    def _hide(self):
        if self.tip is not None:
            try:
                self.tip.destroy()
            except tk.TclError:
                pass
            self.tip = None
        if Tooltip.current is self:
            Tooltip.current = None


# What each control does, keyed by the text on it (buttons, checkboxes, tabs …).
TIPS = {
    # top
    "Open folder": "Open the template folder - drop .lbx files in there and they appear in the list.",
    "Save preset…": "Save the table rows and batch settings under a name, to load again later.",
    "Delete preset": "Delete the selected preset file.",
    "🌙 Dark mode": "Switch between light and dark colours (remembered).",
    "?": "Keyboard shortcuts, check for updates, and the nulabel version.",
    # import bar
    "📊 Import Excel / CSV…": "Load rows from an Excel (.xlsx) or CSV file. Columns are matched by their header "
                              "names; a file with several jobs separated by title rows lets you pick sections.",
    "🏷 Add P-touch template (.lbx)…": "Add your own P-touch label layout (.lbx) to the Template list. It must be "
                                       "linked to a database in P-touch Editor (File > Database > Connect).",
    "📋 Paste from Excel": "Paste cells copied in Excel (Ctrl+C there). Columns are filled left to right in table order.",
    # batch settings
    "Browse…": "Choose the folder generated label files are saved to.",
    "By rack": "Print all labels of the first rack, then the next rack …",
    "By row": "Print each row for every rack before moving to the next row.",
    # table buttons
    "↶ Undo": "Undo the last change to the table (Ctrl+Z).",
    "↷ Redo": "Redo what was undone (Ctrl+Y).",
    "Add": "Add an empty row below the selected row (or at the end) and start typing in it.",
    "Edit by outlet…": "Edit labels made of repeating groups (a PDU bank: Outlet / Device / PSU / RU for each outlet) "
                       "one outlet per line, in the order they appear on the label, with a live picture. "
                       "Paste a column from Excel to fill many outlets at once.",
    "Iterate…": "Continue a series from the selected row(s): SW1.45 -> SW1.46, U01 -> U02 …, optionally counting "
                "up the rack too (Ctrl+I).",
    "Duplicate": "Copy the selected rows (Ctrl+D).",
    "Delete": "Delete the selected rows (Del key).",
    "Up": "Move the selected rows up (this is also the print order).",
    "Down": "Move the selected rows down (this is also the print order).",
    "Fill column…": "Write a pattern into one column of many rows, e.g. {rack}.SW1.{n} with a counter.",
    "Replace…": "Find and replace text in the table, e.g. SW1 → SW2 (Ctrl+H). Works on the selected rows or all.",
    "Rules…": "Change many labels at once with a list of rules, like the ReNamer tool: insert, delete, "
              "replace, number, pad, change case, rearrange … They run top to bottom and the window shows "
              "every change before you apply it (Ctrl+R).",
    "Clear": "Remove all rows (Undo brings them back).",
    "✕": "Clear the search and show all rows again (Esc).",
    # preview / bottom bar
    "Label view": "Each label drawn the way it will print. Click a label to find its row.",
    "List": "The labels as plain text, one line per label.",
    "🖨 Print…": "Print straight to the label printer - every label, with cut options and a preview. "
                "No P-touch Editor needed.",
    "Generate labels": "Save a .lbx label file + its data (.csv) to the Save-to folder, for P-touch Editor.",
    "Save labels as…": "Like Generate, but choose the file name and folder yourself.",
    "Open in P-touch": "Open the label file you just made in P-touch Editor "
                       "(in its Print window choose Database > All Records).",
    "▾": "Open older label files, browse for any .lbx, or choose which P-touch Editor opens them.",
    # print dialog
    "Auto cut every": "Full cut after every N labels.",
    "Half cut between labels (backing stays whole)": "Cuts the label but not the backing, so a run stays "
                                                     "together and peels apart.",
    "Chain printing (last label isn't fed/cut — saves tape)": "The last label stays in the printer and comes out "
                                                              "with the next print - saves tape.",
    "Trim tape after data (feed + cut extra tape at end)": "Feeds and cuts the leftover tape at the end of the job.",
    "Teach cut settings…": "One-time setup for a new printer model: the printer's own settings window opens a few "
                           "times and you tick one option each time, so the tool learns where its cut settings live.",
    "Re-teach cut settings…": "Learn this printer model's cut settings again.",
    "Resume last print…": "Print the rest of the last job, starting after the last label that came out fine. "
                          "Available until nulabel is closed.",
    "Tape stuck?": "How to get the tape out without damaging the printer.",
    "New cassette": "Click this when you put in a new, full cassette: the tape-left estimate starts again.",
    "Tape left…": "Type in how much tape is left on a partly used cassette, or the length of a cassette that "
                  "isn't 8 m. nulabel only counts labels it prints itself.",
    "Printer preferences…": "Open the printer driver's own settings window (remembered for this printer).",
    "Print": "Send the labels to the printer.",
    "Cancel": "Close without printing.",
}


def fit_scale(n, W, H, aw, ah, gw, gh, eh=0.0, smin=0.5, smax=6.0):
    """Biggest scale at which n labels (W x H points) fit in an aw x ah area as a grid, with gw / gh
    pixels between columns / rows and eh extra pixels per row (a caption). Never below smin, so
    labels stay readable (the view scrolls instead), never above smax."""
    if n <= 0 or W <= 0 or H <= 0:
        return smin
    best = 0.0
    for cols in range(1, n + 1):
        rows = -(-n // cols)
        sw = (aw - (cols - 1) * gw) / (cols * W)
        sh = (ah - (rows - 1) * gh - rows * eh) / (rows * H)
        best = max(best, min(sw, sh))
        if sw < best:  # more columns only get narrower
            break
    return max(smin, min(best * 0.995, smax))


def readable_scale(W, H, px=24):
    """Scale at which the label's short side is about px pixels: small, but the text still reads."""
    return px / max(1.0, min(W, H))

# ---------------------------------------------------------------- rules (Rules… dialog)
# Each rule is a dict: {"type": "Replace", "on": True, ...settings}. Rules run top to bottom on every
# chosen cell, each one working on what the rule above it made (like ReNamer).
_WHERE = ["at the end", "at the start", "at position", "after text", "before text"]
_WHICH = ["all", "first", "last"]
RULE_SPECS = {
    # key, label, kind (text / int / choice / bool / lines), default, choices, shown-when
    "Insert": [("text", "Insert", "text", "", None, None),
               ("where", "Where", "choice", "at the end", _WHERE, None),
               ("pos", "Position", "int", "1", None, lambda r: r.get("where") == "at position"),
               ("match", "Text", "text", "", None, lambda r: r.get("where") in ("after text", "before text")),
               ("right", "Count the position from the right", "bool", False, None,
                lambda r: r.get("where") == "at position")],
    "Delete": [("start", "Start", "choice", "from position", ["from position", "after text"], None),
               ("pos", "Position", "int", "1", None, lambda r: r.get("start") == "from position"),
               ("from_text", "Text", "text", "", None, lambda r: r.get("start") == "after text"),
               ("until", "Delete", "choice", "count characters", ["count characters", "until text", "to the end"],
                None),
               ("count", "Characters", "int", "1", None, lambda r: r.get("until") == "count characters"),
               ("until_text", "Until text", "text", "", None, lambda r: r.get("until") == "until text"),
               ("right", "Work from the right", "bool", False, None, None)],
    "Remove": [("text", "Remove", "text", "", None, None),
               ("which", "Which", "choice", "all", _WHICH, None),
               ("case", "Match case", "bool", False, None, None)],
    "Replace": [("find", "Find", "text", "", None, None),
                ("repl", "Replace with", "text", "", None, None),
                ("which", "Which", "choice", "all", _WHICH, None),
                ("case", "Match case", "bool", False, None, None),
                ("word", "Whole words only", "bool", False, None, None)],
    "RegEx": [("pattern", "Pattern", "text", "", None, None),
              ("repl", "Replace with", "text", "", None, None),
              ("case", "Match case", "bool", False, None, None)],
    "Case": [("mode", "Make it", "choice", "UPPER CASE",
              ["UPPER CASE", "lower case", "Title Case", "Sentence case", "iNVERT cASE"], None)],
    "Serialize": [("start", "Start at", "int", "1", None, None),
                  ("step", "Step", "int", "1", None, None),
                  ("digits", "Pad to digits (0 = none)", "int", "0", None, None),
                  ("system", "Count with", "choice", "1, 2, 3", ["1, 2, 3", "A, B, C", "a, b, c"], None),
                  ("repeat", "Repeat each number", "int", "1", None, None),
                  ("where", "Where", "choice", "at the end",
                   ["at the end", "at the start", "at position", "replace the text"], None),
                  ("pos", "Position", "int", "1", None, lambda r: r.get("where") == "at position"),
                  ("reset_every", "Restart every N rows (0 = never)", "int", "0", None, None),
                  ("reset_col", "Restart when this column changes", "column", "", None, None)],
    "Padding": [("mode", "Numbers", "choice", "add zeros", ["add zeros", "remove zeros"], None),
                ("digits", "Digits", "int", "2", None, lambda r: r.get("mode") == "add zeros"),
                ("which", "Which numbers", "choice", "all", _WHICH, None)],
    "Strip": [("digits", "Digits", "bool", False, None, None),
              ("letters", "Letters", "bool", False, None, None),
              ("spaces", "Spaces", "bool", False, None, None),
              ("symbols", "Symbols (. - _ / …)", "bool", False, None, None),
              ("chars", "These characters", "text", "", None, None),
              ("where", "Where", "choice", "everywhere", ["everywhere", "at both ends", "at the start", "at the end"],
               None)],
    "Clean up": [("brackets", "Remove (…) [ … ] { … } and what's inside", "bool", False, None, None),
                 ("under", "Underscores → spaces", "bool", False, None, None),
                 ("collapse", "Many spaces → one", "bool", True, None, None),
                 ("trim", "Trim spaces at both ends", "bool", True, None, None),
                 ("spaces_to", "Then spaces → ", "choice", "(keep spaces)", ["(keep spaces)", "_", "-", "."], None)],
    "Rearrange": [("delims", "Split at", "text", ".", None, None),
                  ("pattern", "New order", "text", "$2.$1", None, None)],
    "Mapping": [("pairs", "Old → new (one pair per line)", "lines", "", None, None),
                ("exact", "Whole text must match (off: replace inside)", "bool", True, None, None),
                ("case", "Match case", "bool", False, None, None)],
}
RULE_HINTS = {
    "Insert": "{n} = row number   {n:02} = 01, 02 …   {Column name} = that column's text",
    "Delete": "Positions count from 1.",
    "RegEx": r"Python regex.  \1 or \g<1> = first ( ) group.   Example: (\d+)$  →  U\1",
    "Serialize": "Counts down the rows in table order.",
    "Rearrange": "$1 = first part, $2 = second …   $-1 = last part   $0 = the whole text.   "
                 "Split at several: separate them with |",
    "Mapping": "Separate old and new with a Tab (paste from Excel), =>  or a comma.",
}


def new_rule(kind="Replace"):
    r = {"type": kind, "on": True}
    for key, _l, _k, default, _c, _w in RULE_SPECS[kind]:
        r[key] = default
    return r


def _rint(r, key, lo=None):
    try:
        v = int(str(r.get(key, "")).strip() or 0)
    except ValueError:
        raise ValueError(f"{r['type']}: '{r.get(key)}' is not a whole number.") from None
    return v if lo is None else max(lo, v)


def _alpha(n, upper=True):
    """1 -> A, 26 -> Z, 27 -> AA."""
    out = ""
    n = max(1, n)
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out if upper else out.lower()


def _spans(s, find, which, case, word=False):
    if not find:
        return []
    pat = re.escape(find)
    if word:
        pat = r"(?<!\w)" + pat + r"(?!\w)"
    sp = [m.span() for m in re.finditer(pat, s, 0 if case else re.I)]
    return sp[:1] if which == "first" else sp[-1:] if which == "last" else sp


def _put(s, spans, rep):
    for a, b in reversed(spans):
        s = s[:a] + rep + s[b:]
    return s


def _expand(text, row, i):
    def f(m):
        k = m.group(1)
        mm = re.fullmatch(r"n(?::0?(\d+))?", k)
        if mm:
            return str(i + 1).zfill(int(mm.group(1) or 0))
        return row[k] if k in row else m.group(0)
    return re.sub(r"\{([^{}]+)\}", f, text)


def _insert_at(s, add, where, pos=1, match="", right=False):
    if where == "at the start":
        return add + s
    if where == "at the end":
        return s + add
    if where == "at position":
        p = min(max(0, pos - 1), len(s))
        return s[:len(s) - p] + add + s[len(s) - p:] if right else s[:p] + add + s[p:]
    i = s.lower().find(match.lower()) if match else -1
    if i < 0:
        return s
    j = i + len(match) if where == "after text" else i
    return s[:j] + add + s[j:]


def _map_pairs(text):
    out = []
    for line in str(text).splitlines():
        if not line.strip():
            continue
        for sep in ("\t", "=>", "→", ","):
            if sep in line:
                a, b = line.split(sep, 1)
                out.append((a.strip(), b.strip()))
                break
    return out


def rule_apply(r, s, row, i, serial=None):
    """One rule on one cell's text. row = the row's current texts by column, i = row number (0-based)."""
    t = r["type"]
    if t == "Insert":
        return _insert_at(s, _expand(r.get("text", ""), row, i), r.get("where"), _rint(r, "pos", 1),
                          r.get("match", ""), r.get("right"))
    if t == "Delete":
        right = bool(r.get("right"))
        w = s[::-1] if right else s
        if r.get("start") == "after text":
            ft = r.get("from_text", "")
            ft = ft[::-1] if right else ft
            k = w.lower().find(ft.lower()) if ft else -1
            if k < 0:
                return s
            a = k + len(ft)
        else:
            a = _rint(r, "pos", 1) - 1
        if a >= len(w):
            return s
        u = r.get("until")
        if u == "to the end":
            b = len(w)
        elif u == "until text":
            ut = r.get("until_text", "")
            ut = ut[::-1] if right else ut
            k = w.lower().find(ut.lower(), a) if ut else -1
            if k < 0:
                return s
            b = k
        else:
            b = a + _rint(r, "count", 0)
        w = w[:a] + w[b:]
        return w[::-1] if right else w
    if t == "Remove":
        return _put(s, _spans(s, r.get("text", ""), r.get("which"), r.get("case")), "")
    if t == "Replace":
        rep_ = _expand(r.get("repl", ""), row, i)
        return _put(s, _spans(s, r.get("find", ""), r.get("which"), r.get("case"), r.get("word")), rep_)
    if t == "RegEx":
        if not r.get("pattern"):
            return s
        try:
            return re.sub(r["pattern"], _expand(r.get("repl", ""), row, i), s, flags=0 if r.get("case") else re.I)
        except re.error as e:
            raise ValueError(f"RegEx: {e}") from None
    if t == "Case":
        m = r.get("mode")
        if m == "UPPER CASE":
            return s.upper()
        if m == "lower case":
            return s.lower()
        if m == "Title Case":
            return re.sub(r"[^\W\d_]+", lambda x: x.group()[0].upper() + x.group()[1:].lower(), s)
        if m == "Sentence case":
            s = s.lower()
            k = next((j for j, c in enumerate(s) if c.isalpha()), None)
            return s if k is None else s[:k] + s[k].upper() + s[k + 1:]
        return s.swapcase()
    if t == "Serialize":
        sysn = r.get("system")
        if sysn == "A, B, C":
            num = _alpha(serial)
        elif sysn == "a, b, c":
            num = _alpha(serial, upper=False)
        else:
            num = ("-" if serial < 0 else "") + str(abs(serial)).zfill(_rint(r, "digits", 0))
        if r.get("where") == "replace the text":
            return num
        return _insert_at(s, num, r.get("where"), _rint(r, "pos", 1))
    if t == "Padding":
        ms = list(re.finditer(r"\d+", s))
        ms = ms[:1] if r.get("which") == "first" else ms[-1:] if r.get("which") == "last" else ms
        for m in reversed(ms):
            g = m.group()
            new = g.zfill(_rint(r, "digits", 1)) if r.get("mode") == "add zeros" else (g.lstrip("0") or "0")
            s = s[:m.start()] + new + s[m.end():]
        return s
    if t == "Strip":
        chars = r.get("chars", "")

        def bad(c):
            return ((r.get("digits") and c.isdigit()) or (r.get("letters") and c.isalpha())
                    or (r.get("spaces") and c.isspace())
                    or (r.get("symbols") and not c.isalnum() and not c.isspace()) or (c in chars))
        w = r.get("where")
        if w == "everywhere":
            return "".join(c for c in s if not bad(c))
        a, b = 0, len(s)
        if w in ("at both ends", "at the start"):
            while a < b and bad(s[a]):
                a += 1
        if w in ("at both ends", "at the end"):
            while b > a and bad(s[b - 1]):
                b -= 1
        return s[a:b]
    if t == "Clean up":
        if r.get("brackets"):
            s = re.sub(r"\s*(\([^()]*\)|\[[^\[\]]*\]|\{[^{}]*\})", "", s)
        if r.get("under"):
            s = s.replace("_", " ")
        if r.get("collapse"):
            s = re.sub(r"[ \t]{2,}", " ", s)
        if r.get("trim"):
            s = s.strip()
        to = r.get("spaces_to")
        if to and to != "(keep spaces)":
            s = s.replace(" ", to)
        return s
    if t == "Rearrange":
        dl = [d for d in str(r.get("delims", "")).split("|") if d]
        parts = re.split("|".join(map(re.escape, dl)), s) if dl and s else [s]

        def part(m):
            k = int(m.group(1))
            if k == 0:
                return s
            k = k - 1 if k > 0 else k
            return parts[k] if -len(parts) <= k < len(parts) else ""
        return re.sub(r"\$(-?\d+)", part, r.get("pattern", ""))
    if t == "Mapping":
        pairs = _map_pairs(r.get("pairs", ""))
        case = r.get("case")
        if r.get("exact"):
            key = s.strip() if case else s.strip().casefold()
            for a, b in pairs:
                if (a if case else a.casefold()) == key:
                    return b
            return s
        for a, b in sorted(pairs, key=lambda p: -len(p[0])):
            if a:
                s = re.sub(re.escape(a), lambda m, b=b: b, s, flags=0 if case else re.I)
        return s
    return s


def apply_rules(rules, rows, cols, targets):
    """Run the ticked rules over rows (lists of texts, in table order) in the target column indexes.
    Returns the new rows. Raises ValueError with a message for the user."""
    on = [r for r in rules if r.get("on", True)]
    state = [{"k": -1, "last": None} for _ in on]
    out = []
    for i, vals in enumerate(rows):
        vals = list(vals)
        for ri, r in enumerate(on):
            serial = None
            if r["type"] == "Serialize":
                st = state[ri]
                rc = r.get("reset_col") or ""
                cur = vals[cols.index(rc)] if rc in cols else None
                every = _rint(r, "reset_every", 0)
                st["k"] += 1
                if (rc in cols and i and cur != st["last"]) or (every and st["k"] >= every):
                    st["k"] = 0
                st["last"] = cur
                serial = _rint(r, "start") + _rint(r, "step") * (st["k"] // _rint(r, "repeat", 1))
            row = dict(zip(cols, vals))
            for ci in targets:
                vals[ci] = rule_apply(r, vals[ci], row, i, serial)
                row[cols[ci]] = vals[ci]
        out.append(vals)
    return out


def rule_text(r):
    """One-line description of a rule for the list."""
    t = r["type"]
    q = lambda x: f"“{x}”"  # noqa: E731
    if t == "Insert":
        w = r.get("where")
        tail = (f"at position {r.get('pos')}" + (" from the right" if r.get("right") else "")
                if w == "at position" else f"{w[:-5]} {q(r.get('match', ''))}" if w in ("after text", "before text")
                else w)
        return f"Insert {q(r.get('text', ''))} {tail}"
    if t == "Delete":
        a = f"from position {r.get('pos')}" if r.get("start") == "from position" else f"after {q(r.get('from_text', ''))}"
        u = r.get("until")
        b = (f"{r.get('count')} character(s)" if u == "count characters"
             else f"until {q(r.get('until_text', ''))}" if u == "until text" else "to the end")
        return f"Delete {b} {a}" + (" (from the right)" if r.get("right") else "")
    if t == "Remove":
        return f"Remove {r.get('which')} {q(r.get('text', ''))}"
    if t == "Replace":
        return f"Replace {r.get('which')} {q(r.get('find', ''))} with {q(r.get('repl', ''))}"
    if t == "RegEx":
        return f"RegEx {q(r.get('pattern', ''))} → {q(r.get('repl', ''))}"
    if t == "Case":
        return r.get("mode", "")
    if t == "Serialize":
        w = r.get("where")
        extra = ""
        if r.get("reset_col"):
            extra = f", restart on new {r['reset_col']}"
        elif _safe_int(r.get("reset_every")):
            extra = f", restart every {r['reset_every']}"
        return (f"Number from {r.get('start')} step {r.get('step')} ({r.get('system')}) "
                f"{'as the text' if w == 'replace the text' else w}{extra}")
    if t == "Padding":
        return (f"Pad {r.get('which')} numbers to {r.get('digits')} digits" if r.get("mode") == "add zeros"
                else f"Remove leading zeros ({r.get('which')} numbers)")
    if t == "Strip":
        what = [k for k in ("digits", "letters", "spaces", "symbols") if r.get(k)]
        if r.get("chars"):
            what.append(q(r["chars"]))
        return f"Strip {', '.join(what) or 'nothing'} {r.get('where')}"
    if t == "Clean up":
        what = [lbl.split(" (")[0] for k, lbl in (("brackets", "brackets"), ("under", "_ → space"),
                                                  ("collapse", "extra spaces"), ("trim", "trim")) if r.get(k)]
        if r.get("spaces_to") not in (None, "", "(keep spaces)"):
            what.append(f"spaces → {r['spaces_to']}")
        return "Clean up: " + (", ".join(what) or "nothing")
    if t == "Rearrange":
        return f"Split at {q(r.get('delims', ''))}, put back as {q(r.get('pattern', ''))}"
    if t == "Mapping":
        n = len(_map_pairs(r.get("pairs", "")))
        return f"Map {n} value(s)" + ("" if r.get("exact") else " (inside the text)")
    return t


def _safe_int(v):
    try:
        return int(str(v).strip() or 0)
    except ValueError:
        return 0



class FlowBar(tk.Canvas):
    """Light-blue progress bar with stripes flowing to the right. Takes
    configure(maximum=..., value=...) like ttk.Progressbar; the fill glides to the new value."""
    FILL, SHINE = "#7cc4ff", "#b6dfff"

    def __init__(self, master, track="#d9d9d9", height=14, **kw):
        super().__init__(master, height=height, background=track, highlightthickness=0, bd=0, **kw)
        self._max, self._val, self._shown, self._off = 1.0, 0.0, 0.0, 0.0
        self._job = self.after(40, self._tick)

    def configure(self, cnf=None, **kw):
        if "maximum" in kw:
            self._max = max(1e-9, float(kw.pop("maximum")))
        if "value" in kw:
            self._val = float(kw.pop("value"))
            if self._val == 0:
                self._shown = 0.0
        if cnf or kw:
            return super().configure(cnf, **kw)

    config = configure

    def _tick(self):
        try:
            w = self.winfo_width()
        except tk.TclError:
            return
        target = w * max(0.0, min(1.0, self._val / self._max))
        self._shown += (target - self._shown) * 0.25
        self._off = (self._off + 1.2) % 18
        self._draw(w, self.winfo_height())
        self._job = self.after(40, self._tick)

    def _draw(self, w, h):
        self.delete("all")
        x1 = self._shown
        if x1 < 1:
            return
        self.create_rectangle(0, 0, x1, h, fill=self.FILL, width=0)
        x = -h - 18 + self._off
        while x < x1:  # slanted stripes, moved a little each frame
            self.create_polygon(x, h, x + 7, h, x + 7 + h, 0, x + h, 0, fill=self.SHINE, width=0)
            x += 18
        self.create_rectangle(x1, 0, w + 2, h, fill=self.cget("background"), width=0)  # clip at the fill edge

    def destroy(self):
        try:
            self.after_cancel(self._job)
        except tk.TclError:
            pass
        super().destroy()


class ComboItemTip:
    """Dropdown lists (ttk.Combobox) cut long entries off at the box width. Hovering an
    entry that doesn't fit shows its full text in a small box next to it."""

    def __init__(self, cb):
        self.cb, self.tip, self.shown = cb, None, None
        try:
            self.pd = str(cb.tk.call("ttk::combobox::PopdownWindow", cb))
        except tk.TclError:
            return
        self.lb = self.pd + ".f.l"
        motion = cb.register(self._motion)
        leave = cb.register(self._hide)
        cb.tk.call("bind", self.lb, "<Motion>", motion + " %x %y")
        cb.tk.call("bind", self.lb, "<Leave>", "+" + leave)
        cb.tk.call("bind", self.pd, "<Unmap>", "+" + leave)

    def _motion(self, x, y):
        tk_ = self.cb.tk
        try:
            idx = int(tk_.call(self.lb, "nearest", y))
            text = str(tk_.call(self.lb, "get", idx))
            bbox = tk_.splitlist(tk_.call(self.lb, "bbox", idx))
            fnt = tkfont.Font(root=self.cb, font=tk_.call(self.lb, "cget", "-font"))
            width = int(tk_.call("winfo", "width", self.lb))
        except (tk.TclError, ValueError):
            return
        if not text or not bbox or fnt.measure(text) <= width - 10:
            self._hide()
            return
        if self.shown == idx and self.tip:
            return
        self._hide()
        c = Tooltip.colors
        tip = tk.Toplevel(self.cb)
        tip.wm_overrideredirect(True)
        try:
            tip.attributes("-topmost", True)
        except tk.TclError:
            pass
        fr = tk.Frame(tip, background=c["border"], padx=1, pady=1)
        fr.pack()
        tk.Label(fr, text=text, background=c["bg"], foreground=c["fg"], font=("Segoe UI", 9),
                 padx=6, pady=2).pack()
        tip.update_idletasks()
        rx = int(tk_.call("winfo", "rootx", self.lb))
        ry = int(tk_.call("winfo", "rooty", self.lb)) + int(bbox[1]) - 3
        sw, tw = tip.winfo_screenwidth(), tip.winfo_reqwidth()
        tx = rx + width + 2
        if tx + tw > sw - 4:  # no room on the right: lay it over the entry instead
            tx = max(4, rx)
        tip.wm_geometry(f"+{tx}+{ry}")
        self.tip, self.shown = tip, idx

    def _hide(self, *_):
        if self.tip is not None:
            try:
                self.tip.destroy()
            except tk.TclError:
                pass
        self.tip, self.shown = None, None


def attach_tips(root, extra=None):
    """Give every widget with a known text (and any widget in `extra`) a hover tip.
    Dropdown lists also get a full-text box for entries that are cut off."""
    tips = dict(TIPS)
    def walk(w):
        if isinstance(w, ttk.Combobox) and not getattr(w, "_item_tip", None):
            w._item_tip = ComboItemTip(w)
        try:
            txt = str(w.cget("text"))
        except (tk.TclError, AttributeError):
            txt = ""
        if txt in tips and not getattr(w, "_has_tip", False):
            Tooltip(w, tips[txt])
            w._has_tip = True
        for c in w.winfo_children():
            walk(c)
    walk(root)
    for w, text in (extra or {}).items():
        if w is not None and not getattr(w, "_has_tip", False):
            Tooltip(w, text)
            w._has_tip = True


class TableGrid:
    """Draws thin row and column lines over a ttk.Treeview (which has no grid lines
    of its own). The lines follow scrolling, resizing and column-width changes."""

    def __init__(self, tree):
        self.tree = tree
        self.color = "#d0d7de"
        self.lines = []
        self._job = None
        tree.bind("<Configure>", lambda e: self.schedule(), add="+")
        tree.bind("<B1-Motion>", lambda e: self.schedule(), add="+")       # dragging a column edge
        tree.bind("<ButtonRelease-1>", lambda e: self.schedule(), add="+")
        tree.bind("<MouseWheel>", lambda e: self.schedule(), add="+")
        tree.bind("<KeyRelease>", lambda e: self.schedule(), add="+")
        for seq in ("<<TreeviewOpen>>", "<<TreeviewSelect>>"):
            tree.bind(seq, lambda e: self.schedule(), add="+")
        self._wrap_scroll("xscrollcommand")
        self._wrap_scroll("yscrollcommand")

    def _wrap_scroll(self, opt):
        """Redraw whenever the tree scrolls (the scrollbars are told via these options)."""
        def wrap(*args):
            cb = getattr(self, "_" + opt, None)
            if cb:
                cb(*args)
            self.schedule()
        self.tree.after_idle(lambda: self._hook(opt, wrap))

    def _hook(self, opt, wrap):
        cur = self.tree.cget(opt)
        if cur:
            parts = self.tree.tk.splitlist(cur)  # e.g. (".!frame.!scrollbar", "set")
            setattr(self, "_" + opt, lambda *a, c=parts: self.tree.tk.call(*c, *a))
        name = self.tree.register(wrap)
        self.tree.configure(**{opt: name})

    def set_color(self, color):
        self.color = color
        for ln in self.lines:
            ln.configure(background=color)
        self.schedule()

    def schedule(self):
        if self._job:
            self.tree.after_cancel(self._job)
        self._job = self.tree.after(30, self.draw)

    def _line(self, i):
        while len(self.lines) <= i:
            self.lines.append(tk.Frame(self.tree, background=self.color, width=1, height=1, bd=0,
                                       highlightthickness=0))
        return self.lines[i]

    def draw(self):
        self._job = None
        t = self.tree
        try:
            w, h = t.winfo_width(), t.winfo_height()
            cols = [c for c in t["displaycolumns"]] if t["displaycolumns"] != ("#all",) else list(t["columns"])
        except tk.TclError:
            return
        if cols == ["#all"]:
            cols = list(t["columns"])
        kids = t.get_children()
        top_item = t.identify_row(30) if kids else ""
        first = t.bbox(kids[0]) if kids else ""
        # heading height = y of the first visible row (or a sensible default)
        vis = [k for k in kids if t.bbox(k)]
        if vis:
            bx = t.bbox(vis[0])
            head, rowh = bx[1], bx[3]
        else:
            head, rowh = 25, 22
        n = 0
        # column lines
        total = sum(int(t.column(c, "width")) for c in cols)
        if "tree" in str(t.cget("show")):          # tick-box column on the left
            cols = ["#0"] + cols
            total += int(t.column("#0", "width"))
        x0 = -int(round(t.xview()[0] * total)) if total else 0
        x = x0
        bottom = head + rowh * len(vis) if vis else head
        for c in cols[:-1]:
            x += int(t.column(c, "width"))
            if 0 < x < w:
                self._line(n).place(x=x - 1, y=head, width=1, height=max(0, min(h, bottom) - head))
                n += 1
        # row lines (under each visible row)
        right = min(w, x0 + total)
        for i in range(1, len(vis) + 1):
            y = head + rowh * i - 1
            if y >= h:
                break
            self._line(n).place(x=0, y=y, width=max(0, right), height=1)
            n += 1
        for ln in self.lines[n:]:
            ln.place_forget()


class FlowFrame(ttk.Frame):
    """Lays its widgets out left to right and wraps onto new lines when the
    window is too narrow, so no button is ever cut off."""

    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        self._items = []
        self._last_width = 0
        self.bind("<Configure>", self._on_configure)

    def add(self, widget, gap=4):
        self._items.append((widget, gap))
        return widget

    def _on_configure(self, e):
        if e.width != self._last_width:
            self._last_width = e.width
            self.reflow()

    def reflow(self):
        width = max(self.winfo_width(), 50)
        x = y = line_h = 0
        for w, gap in self._items:
            if getattr(w, "_hidden", False):
                w.place_forget()
                continue
            rw, rh = w.winfo_reqwidth(), w.winfo_reqheight()
            if x and x + rw > width:
                x, y = 0, y + line_h + 4
                line_h = 0
            w.place(x=x, y=y)
            x += rw + gap
            line_h = max(line_h, rh)
        h = y + line_h + 2
        if int(self.cget("height") or 0) != h:
            self.configure(height=h)


def copies_hint(name, fields):
    """What "Copies per label" means for this kind of label (shown next to the box)."""
    n = name.lower()
    if field_groups(fields):
        return "1 = one set per PDU"
    if "power" in n:
        return "2 = one per cord end"
    if any(k in n for k in ("cat5", "cat6", "cable", "wrap", "flag", "fiber", "qsfp", "sfp")):
        return "2 = one per cable end"
    if any(k in n for k in ("device", "plate", "tag", "rack")):
        return "2 = front and back"
    if "strip" in n:
        return "1 = one per strip"
    if "notice" in n or "warn" in n:
        return "how many of each sign"
    return "how many of each label"


def field_groups(fields):
    """Fields that repeat in groups, e.g. 'Outlet A', 'SUT/Device A', 'PSU A', 'Outlet B', ... ->
    (bases, keys, {key: {base: field}}, other fields), or None when the template has no such groups."""
    pat = re.compile(r"^(.*\S)\s+([A-Z]|\d{1,2})$")
    by = {}
    for f in fields:
        m = pat.match(f)
        if m:
            by.setdefault(m.group(2), {})[m.group(1)] = f
    keys = [k for k, d in by.items() if len(d) >= 2]
    if len(keys) < 2:
        return None
    bases = []
    for k in keys:
        for b in by[k]:
            if b not in bases:
                bases.append(b)
    grouped = {by[k][b] for k in keys for b in by[k]}
    return bases, keys, {k: by[k] for k in keys}, [f for f in fields if f not in grouped]


_PSU_SPLIT = re.compile(r"^(.*?\S)\s*-\s*(PS\s?\d+|PSU\s?\d+)\s*$", re.I)


_RACK_TOKEN = re.compile(r"\{rack(no)?\s*([+-]\s*\d+)?\}")


def resolve_rack(text, rack, prefix):
    """Fill rack placeholders for one rack:
       {rack} -> R01   {rackno} -> 01   {rack+1} -> R02   {rack-1} -> R00   {rackno+1} -> 02
    The offsets are for shared gear, e.g. one switch in rack 01 serving racks 01 and 02."""
    def sub(m):
        num = rack
        if m.group(2) and str(rack).isdigit():
            num = str(max(0, int(rack) + int(m.group(2).replace(" ", "")))).zfill(len(str(rack)))
        return num if m.group(1) else f"{prefix}{num}"
    return _RACK_TOKEN.sub(sub, text)


def build_records(fields, rows, racks_text, prefix, copies, order="rack"):
    """rows: list of dicts keyed by field (+ Note). Returns list of dicts."""
    copies = max(1, int(copies))
    racks = parse_racks(racks_text)
    uses_rack = lambda row: any("{rack" in str(row.get(f, "")) for f in fields)
    idx = {id(r): i for i, r in enumerate(rows)}
    out = []

    def emit(row, rack):
        rec = {"_row": idx[id(row)]}
        for f in fields:
            v = str(row.get(f, ""))
            if rack is not None:
                v = resolve_rack(v, rack, prefix)
            rec[f] = v
        rec["Rack"] = f"{prefix}{rack}" if rack is not None else ""
        rec[NOTE] = row.get(NOTE, "")
        for c in range(copies):
            out.append(dict(rec, Copy=c + 1))

    if order == "row":
        for row in rows:
            for rk in (racks if uses_rack(row) and racks else [None]):
                emit(row, rk)
    else:
        for rk in (racks or [None]):
            for row in rows:
                if uses_rack(row):
                    emit(row, rk)
                elif rk is None or rk == racks[0]:
                    emit(row, None)  # rows without {rack} only once
    return out


def write_outputs(records, template, out_dir, base_name):
    if not template.has_db or not template.fields:
        raise RuntimeError("This template is not linked to a database, so it has "
                           "no fields to fill.\nIn P-touch Editor: File > Database > "
                           "Connect, link the text objects to columns, save, and try again.")
    os.makedirs(out_dir, exist_ok=True)
    # The database is a CSV, not .xlsx: P-touch Editor 5.4.017+ / 6 can only read
    # .xlsx when Microsoft's 32-bit Access Runtime is installed, so on many PCs an
    # .xlsx link pops up "Open Database". CSV works everywhere (Brother FAQ
    # faqp00100635). Excel still opens the CSV for viewing/editing.
    db_name = f"_DATABASE_{base_name}.csv"
    db_path = os.path.join(out_dir, db_name)
    lbx = os.path.join(out_dir, f"{base_name}.lbx")

    cols = list(template.fields) + ["Rack", "Copy", NOTE]
    with open(db_path, "w", encoding="utf-8-sig", newline="") as f:  # BOM: Excel + P-touch read UTF-8 correctly
        w = csv.writer(f)
        w.writerow(cols)  # always a header row, so fields match by name (F1 for header-less templates too)
        for r in records:
            w.writerow([r.get(c, "") for c in cols])

    with zipfile.ZipFile(template.path) as src:
        others = {n: src.read(n) for n in src.namelist() if n != "label.xml"}
    label = template.xml
    esc = lambda v: (v.replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;").replace(">", "&gt;"))
    win = esc(os.path.normpath(db_path))
    label = re.sub(r'databasePath="[^"]*"', lambda m: f'databasePath="{win}"', label)
    label = re.sub(r'currentRecord="\d+"', 'currentRecord="1"', label)
    # CSV links use the file name as the table name (that is what P-touch writes itself)
    label = re.sub(r'mergeTable="[^"]*"', lambda m: f'mergeTable="{esc(db_name)}"', label)
    label = re.sub(r'containsFieldName="\w+"', 'containsFieldName="true"', label)
    widths = "256 510 " + " ".join("1500" for _ in cols)
    label = re.sub(r'cellWidths="[^"]*"', lambda m: f'cellWidths="{widths}"', label)
    fields = "".join(f'<database:dbField fieldName="{esc(c)}" joinedField="false" removeEmptyLine="false"/>'
                     for c in cols)
    tables = f'<database:dbTables><database:dbTable name="{esc(db_name)}">{fields}</database:dbTable></database:dbTables>'
    if re.search(r"<database:dbTables\s*/>|<database:dbTables>.*?</database:dbTables>", label, re.S):
        label = re.sub(r"<database:dbTables\s*/>|<database:dbTables>.*?</database:dbTables>",
                       lambda m: tables, label, flags=re.S)
    else:
        label = label.replace("</database:database>", tables + "</database:database>", 1)
    with zipfile.ZipFile(lbx, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("label.xml", label.encode("utf-8"))
        for n, data in others.items():
            z.writestr(n, data)
    return lbx, db_path


def read_table_file(path, fields, has_header=True):
    """Import rows from .xlsx/.csv. Columns matched by header name, else by position."""
    rows = []
    if path.lower().endswith((".xlsx", ".xlsm")):
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except PermissionError:  # open in Excel / OneDrive lock -> read a copy
            import tempfile
            tmp = os.path.join(tempfile.mkdtemp(), os.path.basename(path))
            shutil.copy2(path, tmp)
            wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True)
        data = [list(r) for r in wb.active.iter_rows(values_only=True)]
    else:
        with open(path, newline="", encoding="utf-8-sig") as f:
            data = list(csv.reader(f))
    if not data:
        return rows
    head = [str(h).strip() if h is not None else "" for h in data[0]]
    by_name = {f: head.index(f) for f in fields if f in head}
    if by_name:
        idx, body = by_name, data[1:]
    else:
        idx, body = {f: i for i, f in enumerate(fields)}, data
    note_i = head.index(NOTE) if NOTE in head else None
    for r in body:
        if r is None or all(v in (None, "") for v in r):
            continue
        row = {f: ("" if i >= len(r) or r[i] is None else str(r[i])) for f, i in idx.items()}
        if note_i is not None and note_i < len(r) and r[note_i] is not None:
            row[NOTE] = str(r[note_i])
        rows.append(row)
    return rows


# -------------------------------------------------------------- renderer ----
import xml.etree.ElementTree as ET
import tkinter.font as tkfont

_NS = {
    "pt": "http://schemas.brother.info/ptouch/2007/lbx/main",
    "style": "http://schemas.brother.info/ptouch/2007/lbx/style",
    "text": "http://schemas.brother.info/ptouch/2007/lbx/text",
    "draw": "http://schemas.brother.info/ptouch/2007/lbx/draw",
    "image": "http://schemas.brother.info/ptouch/2007/lbx/image",
    "barcode": "http://schemas.brother.info/ptouch/2007/lbx/barcode",
    "table": "http://schemas.brother.info/ptouch/2007/lbx/table",
}


def _pt(v, default=0.0):
    try:
        return float(str(v).replace("pt", ""))
    except (TypeError, ValueError):
        return default


def _q(tag):
    p, n = tag.split(":")
    return f"{{{_NS[p]}}}{n}"


class LabelRenderer:
    """Draws a .lbx layout on a Tk canvas the way P-touch Editor shows it,
    with merge fields replaced by a record's values. Supports text (fonts,
    alignment, shrink-to-fit, reversal, rotation), tables, frames, lines and
    shapes; images and barcodes are drawn as placeholders."""

    def __init__(self, xml_text):
        root = ET.fromstring(xml_text)
        paper = root.find(".//style:paper", _NS)
        w, h = _pt(paper.get("width")), _pt(paper.get("height"))
        self.landscape = paper.get("orientation") == "landscape"
        self.tape_pt, self.length_pt = w, h            # P-touch: width = tape, height = label length
        try:
            self.paper_format = int(paper.get("format", "0"))  # driver form id, e.g. 259 = 12 mm tape
        except ValueError:
            self.paper_format = 0
        # Object coordinates are in display space: landscape shows length across.
        self.W, self.H = (h, w) if self.landscape else (w, h)
        self.ops = []
        objs = root.find(".//pt:objects", _NS)
        if objs is not None:
            for el in objs:
                self._parse(el)
        self._fonts = {}

    # ---- parsing
    @staticmethod
    def _style(el):
        os_ = el.find("pt:objectStyle", _NS)
        if os_ is None:
            return None
        pen = os_.find("pt:pen", _NS)
        brush = os_.find("pt:brush", _NS)
        exp = os_.find("pt:expanded", _NS)
        return {
            "x": _pt(os_.get("x")), "y": _pt(os_.get("y")),
            "w": _pt(os_.get("width")), "h": _pt(os_.get("height")),
            "angle": int(_pt(os_.get("angle"))),
            "back": os_.get("backColor", "#FFFFFF"),
            "pen": None if pen is None or pen.get("style") == "NULL" else
                   (max(_pt(pen.get("widthX"), 0.5), 0.3), pen.get("color", "#000000")),
            "brush": None if brush is None or brush.get("style") in (None, "NULL") else brush.get("color", "#000000"),
            "field": exp.get("dbMergeFieldStyleName") if exp is not None else None,
            "name": exp.get("objectName", "") if exp is not None else "",
        }

    def _parse_text(self, el):
        st = self._style(el)
        if st is None:
            return
        fi = el.find("text:ptFontInfo", _NS)
        lf = fi.find("text:logFont", _NS) if fi is not None else None
        fe = fi.find("text:fontExt", _NS) if fi is not None else None
        ctl = el.find("text:textControl", _NS)
        al = el.find("text:textAlign", _NS)
        ts = el.find("text:textStyle", _NS)
        data = el.find("pt:data", _NS)
        st.update({
            "kind": "text",
            "text": data.text if data is not None and data.text else "",
            "font": lf.get("name", "Arial") if lf is not None else "Arial",
            "weight": int(_pt(lf.get("weight"), 400)) if lf is not None else 400,
            "italic": lf is not None and lf.get("italic") == "true",
            "size": max(_pt(fe.get("size"), 10), _pt(ts.get("orgPoint"), 0) if ts is not None else 0) if fe is not None else 10,
            "color": fe.get("textColor", "#000000") if fe is not None else "#000000",
            "reverse": fe is not None and fe.get("effect") == "REVERSAL",
            "underline": fe is not None and fe.get("underline", "0") != "0",
            "shrink": ctl is None or ctl.get("shrink", "true") == "true",
            "halign": al.get("horizontalAlignment", "LEFT") if al is not None else "LEFT",
            "valign": al.get("verticalAlignment", "TOP") if al is not None else "TOP",
            "vertical": ts is not None and ts.get("vertical") == "true",
        })
        self.ops.append(st)

    def _parse(self, el):
        tag = el.tag
        if tag == _q("text:text"):
            self._parse_text(el)
        elif tag == _q("table:table"):
            st = self._style(el)
            gp = el.find("table:gridPosition", _NS)
            xs = [_pt(v) for v in gp.get("x", "").split()]
            ys = [_pt(v) for v in gp.get("y", "").split()]
            cells = []
            for c in el.findall("table:cells/table:cell", _NS):
                ax, ay = int(c.get("addressX", 1)), int(c.get("addressY", 1))
                sx, sy = int(c.get("spanX", 1)), int(c.get("spanY", 1))
                try:
                    cx0, cx1 = xs[ax - 1], xs[min(ax - 1 + sx, len(xs) - 1)]
                    cy0, cy1 = ys[ay - 1], ys[min(ay - 1 + sy, len(ys) - 1)]
                except IndexError:
                    continue
                cells.append((st["x"] + cx0, st["y"] + cy0, cx1 - cx0, cy1 - cy0, c.get("backColor", "#FFFFFF")))
            st.update({"kind": "table", "cells": cells})
            self.ops.append(st)
            for c in el.findall("table:cells/table:cell", _NS):
                for t in c.findall("text:text", _NS):
                    self._parse_text(t)
        elif tag == _q("pt:group") or tag.endswith("}group"):
            for child in el:
                self._parse(child)
        else:
            st = self._style(el)
            if st is None:
                return
            local = tag.split("}")[-1]
            st["kind"] = {"rect": "rect", "frame": "rect", "ellipse": "ellipse", "line": "line",
                          "poly": "line", "image": "image", "barcode": "barcode"}.get(local, "rect")
            if st["kind"] == "barcode":
                d = el.find("pt:data", _NS)
                st["text"] = d.text if d is not None and d.text else ""
            self.ops.append(st)

    # ---- drawing
    def _font(self, family, px, weight, italic, underline):
        key = (family, px, weight, italic, underline)
        f = self._fonts.get(key)
        if f is None:
            f = tkfont.Font(family=family, size=-max(1, px), weight="bold" if weight >= 600 else "normal",
                            slant="italic" if italic else "roman", underline=underline)
            self._fonts[key] = f
        return f

    def draw(self, cv, ox, oy, s, rec, tag="lbl"):
        """Draw at canvas (ox, oy), s = pixels per point."""
        X = lambda v: ox + v * s
        Y = lambda v: oy + v * s
        cv.create_rectangle(X(0), Y(0), X(self.W), Y(self.H), fill="white", outline="#999", tags=tag)
        for op in self.ops:
            x0, y0, x1, y1 = X(op["x"]), Y(op["y"]), X(op["x"] + op["w"]), Y(op["y"] + op["h"])
            k = op["kind"]
            if k == "table":
                pw = op["pen"][0] * s if op["pen"] else max(1, 0.5 * s)
                for cx, cy, cw, ch, back in op["cells"]:
                    fill = "" if back.upper() == "#FFFFFF" else back
                    cv.create_rectangle(X(cx), Y(cy), X(cx + cw), Y(cy + ch), fill=fill,
                                        outline="black", width=max(1, pw), tags=tag)
            elif k == "text":
                self._draw_text(cv, op, x0, y0, x1, y1, s, rec, tag)
            elif k in ("rect", "ellipse"):
                fill = op["brush"] or ""
                if op["pen"] or fill:
                    fn = cv.create_oval if k == "ellipse" else cv.create_rectangle
                    fn(x0, y0, x1, y1, fill=fill, outline=op["pen"][1] if op["pen"] else "",
                       width=max(1, (op["pen"][0] if op["pen"] else 0) * s), tags=tag)
            elif k == "line":
                cv.create_line(x0, y0, x1, y1, width=max(1, (op["pen"][0] if op["pen"] else 0.5) * s), tags=tag)
            elif k == "image":
                cv.create_rectangle(x0, y0, x1, y1, fill="#eee", outline="#aaa", tags=tag)
                cv.create_text((x0 + x1) / 2, (y0 + y1) / 2, text="image", fill="#888", tags=tag)
            elif k == "barcode":
                val = rec.get(op["field"], op.get("text", "")) if op["field"] else op.get("text", "")
                n = max(8, int((x1 - x0) / 3))
                for i in range(n):
                    if (hash((val, i)) >> 3) % 2:
                        bx = x0 + (x1 - x0) * i / n
                        cv.create_rectangle(bx, y0, bx + (x1 - x0) / n, y1 - 10, fill="black", width=0, tags=tag)
                cv.create_text((x0 + x1) / 2, y1 - 5, text=val, font=("Segoe UI", 7), tags=tag)

    def smallest_text_pt(self, rec):
        """Size (pt) of the smallest text on this label after shrink-to-fit. Long text in a
        small box is shrunk until it fits, which can make it too small to read."""
        s, smallest = 4.0, 999.0
        cache = self.__dict__.setdefault("_fit_cache", {})
        for k, op in enumerate(self.ops):
            if op["kind"] != "text" or not op["field"] or not op["shrink"]:
                continue
            txt = str(rec.get(op["field"], "")).replace("\r\n", "\n").replace("\r", "\n")
            if not txt.strip():
                continue
            if (k, txt) not in cache:
                ang = (360 - op["angle"]) % 360
                rot = ang in (90, 270) or op["vertical"]
                bw, bh = (op["h"] * s, op["w"] * s) if rot else (op["w"] * s, op["h"] * s)
                lines = txt.split("\n")
                px = max(1, int(op["size"] * s))
                fam = op["font"] if op["font"] in self.families() else (
                    op["font"].split()[0] if op["font"].split()[0] in self.families() else "Segoe UI")
                while True:
                    f = self._font(fam, px, op["weight"], op["italic"], op["underline"])
                    tw = max(f.measure(l) for l in lines)
                    th = f.metrics("linespace") * len(lines)
                    if px <= 4 or (tw <= bw * 1.02 and th <= bh * 1.15):
                        break
                    px = max(4, int(px * min(0.95, max(0.5, min(bw / max(tw, 1), bh / max(th, 1)) ** 0.5))))
                if len(cache) > 5000:
                    cache.clear()
                cache[(k, txt)] = px / s
            smallest = min(smallest, cache[(k, txt)])
        return smallest

    def _draw_text(self, cv, op, x0, y0, x1, y1, s, rec, tag):
        txt = str(rec.get(op["field"], "")) if op["field"] else op["text"]
        txt = txt.replace("\r\n", "\n").replace("\r", "\n")
        rev = op["reverse"] or bool(op["brush"])
        if rev:
            cv.create_rectangle(x0, y0, x1, y1, fill=op["brush"] or "black", width=0, tags=tag)
        if op["pen"]:
            cv.create_rectangle(x0, y0, x1, y1, outline=op["pen"][1], width=max(1, op["pen"][0] * s), tags=tag)
        if not txt.strip():
            return
        ang = (360 - op["angle"]) % 360  # P-touch angles turn clockwise, Tk turns counter-clockwise
        rot = ang in (90, 270) or op["vertical"]
        bw, bh = (y1 - y0, x1 - x0) if rot else (x1 - x0, y1 - y0)
        lines = txt.split("\n")
        px = max(1, int(op["size"] * s))
        fam = op["font"] if op["font"] in self.families() else (
            op["font"].split()[0] if op["font"].split()[0] in self.families() else "Segoe UI")
        while True:
            f = self._font(fam, px, op["weight"], op["italic"], op["underline"])
            tw = max(f.measure(l) for l in lines)
            th = f.metrics("linespace") * len(lines)
            if not op["shrink"] or px <= 4 or (tw <= bw * 1.02 and th <= bh * 1.15):
                break
            px = max(4, int(px * min(0.95, max(0.5, min(bw / max(tw, 1), bh / max(th, 1)) ** 0.5))))
        ha, va = op["halign"], op["valign"]
        # position in the unrotated box, then rotate around the box centre
        cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
        anchor_x = {"LEFT": "w", "RIGHT": "e"}.get(ha, "")
        anchor_y = {"TOP": "n", "BOTTOM": "s"}.get(va, "")
        dx = {"w": -bw / 2, "e": bw / 2}.get(anchor_x, 0)
        dy = {"n": -bh / 2, "s": bh / 2}.get(anchor_y, 0)
        if rot:
            a = ang if ang in (90, 270) else 270
            dx, dy = (dy, -dx) if a == 90 else (-dy, dx)
        else:
            a = ang
        anchor = (anchor_y + anchor_x) or "center"
        cv.create_text(cx + dx, cy + dy, text=txt, font=f, fill="white" if rev else op["color"],
                       anchor=anchor, angle=a, tags=tag,
                       justify={"LEFT": "left", "RIGHT": "right"}.get(ha, "center"))

    _fam_cache = None

    @classmethod
    def families(cls):
        if cls._fam_cache is None:
            cls._fam_cache = set(tkfont.families())
        return cls._fam_cache


# ------------------------------------------------------------- printing ----
# Direct printing through the Windows printer driver (Brother PT/QL drivers are
# normal Windows printers). Each label = one page, drawn with GDI from the same
# parsed layout the Label view uses. No P-touch Editor needed to print.
import ctypes
from ctypes import wintypes

_gdi = ctypes.WinDLL("gdi32", use_last_error=True)
_spool = ctypes.WinDLL("winspool.drv", use_last_error=True)


class _DOCINFOW(ctypes.Structure):
    _fields_ = [("cbSize", ctypes.c_int), ("lpszDocName", wintypes.LPCWSTR), ("lpszOutput", wintypes.LPCWSTR),
                ("lpszDatatype", wintypes.LPCWSTR), ("fwType", wintypes.DWORD)]


class _LOGFONTW(ctypes.Structure):
    _fields_ = [("lfHeight", wintypes.LONG), ("lfWidth", wintypes.LONG), ("lfEscapement", wintypes.LONG),
                ("lfOrientation", wintypes.LONG), ("lfWeight", wintypes.LONG), ("lfItalic", wintypes.BYTE),
                ("lfUnderline", wintypes.BYTE), ("lfStrikeOut", wintypes.BYTE), ("lfCharSet", wintypes.BYTE),
                ("lfOutPrecision", wintypes.BYTE), ("lfClipPrecision", wintypes.BYTE), ("lfQuality", wintypes.BYTE),
                ("lfPitchAndFamily", wintypes.BYTE), ("lfFaceName", wintypes.WCHAR * 32)]


class _SIZE(ctypes.Structure):
    _fields_ = [("cx", wintypes.LONG), ("cy", wintypes.LONG)]


class _RECT(ctypes.Structure):
    _fields_ = [("left", wintypes.LONG), ("top", wintypes.LONG), ("right", wintypes.LONG), ("bottom", wintypes.LONG)]


class _PRINTER_INFO_4W(ctypes.Structure):
    _fields_ = [("pPrinterName", wintypes.LPWSTR), ("pServerName", wintypes.LPWSTR), ("Attributes", wintypes.DWORD)]


_gdi.CreateDCW.restype = wintypes.HDC
_gdi.CreateDCW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.LPCWSTR, ctypes.c_void_p]
_gdi.CreateFontIndirectW.restype = wintypes.HFONT
_gdi.CreateFontIndirectW.argtypes = [ctypes.POINTER(_LOGFONTW)]
_gdi.SelectObject.restype = wintypes.HGDIOBJ
_gdi.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
_gdi.DeleteObject.argtypes = [wintypes.HGDIOBJ]
_gdi.GetTextExtentPoint32W.argtypes = [wintypes.HDC, wintypes.LPCWSTR, ctypes.c_int, ctypes.POINTER(_SIZE)]
_gdi.TextOutW.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, wintypes.LPCWSTR, ctypes.c_int]
_gdi.CreatePen.restype = wintypes.HPEN
_gdi.CreateSolidBrush.restype = wintypes.HBRUSH
_gdi.GetStockObject.restype = wintypes.HGDIOBJ
_gdi.Rectangle.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int]
_gdi.MoveToEx.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_void_p]
_gdi.LineTo.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int]
_gdi.StartDocW.argtypes = [wintypes.HDC, ctypes.POINTER(_DOCINFOW)]
_gdi.DeleteDC.argtypes = [wintypes.HDC]
_gdi.GetDeviceCaps.argtypes = [wintypes.HDC, ctypes.c_int]
_gdi.SetTextColor.argtypes = [wintypes.HDC, wintypes.COLORREF]
_gdi.SetBkMode.argtypes = [wintypes.HDC, ctypes.c_int]
_gdi.SetGraphicsMode.argtypes = [wintypes.HDC, ctypes.c_int]
_gdi.StartPage.argtypes = _gdi.EndPage.argtypes = _gdi.EndDoc.argtypes = _gdi.AbortDoc.argtypes = [wintypes.HDC]
_spool.OpenPrinterW.argtypes = [wintypes.LPWSTR, ctypes.POINTER(wintypes.HANDLE), ctypes.c_void_p]
_spool.ClosePrinter.argtypes = [wintypes.HANDLE]
_spool.DocumentPropertiesW.restype = wintypes.LONG
_spool.DocumentPropertiesW.argtypes = [wintypes.HWND, wintypes.HANDLE, wintypes.LPWSTR, ctypes.c_void_p,
                                       ctypes.c_void_p, wintypes.DWORD]
_user32 = ctypes.WinDLL("user32")
_user32.FillRect.argtypes = [wintypes.HDC, ctypes.POINTER(_RECT), wintypes.HBRUSH]


def list_printers():
    """Installed Windows printers; label printers (Brother PT/QL/TD) first."""
    flags = 2 | 4  # PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS
    need, count = wintypes.DWORD(0), wintypes.DWORD(0)
    _spool.EnumPrintersW(flags, None, 4, None, 0, ctypes.byref(need), ctypes.byref(count))
    if not need.value:
        return []
    buf = ctypes.create_string_buffer(need.value)
    if not _spool.EnumPrintersW(flags, None, 4, buf, need, ctypes.byref(need), ctypes.byref(count)):
        return []
    arr = ctypes.cast(buf, ctypes.POINTER(_PRINTER_INFO_4W))
    names = [arr[i].pPrinterName for i in range(count.value)]
    is_label = lambda n: bool(re.search(r"brother|\bPT-|\bQL-|\bTD-|p-touch", n, re.I))
    return sorted(names, key=lambda n: (not is_label(n), n.lower()))


def _colorref(hexcol):
    try:
        h = hexcol.lstrip("#")
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        return r | (g << 8) | (b << 16)
    except (ValueError, AttributeError, IndexError):
        return 0


# Cut settings live in each Brother driver's private DEVMODE block, at model-specific
# places. A "cut profile" records where: for every option a list of
# [offset, bitmask, value_when_off, value_when_on] (offsets from the start of the
# private block) plus the offset of the "auto cut every N labels" count.
# The PT-P910BT and PT-2700 profiles are built in; other models are learned once with
# "Teach cut settings…" and saved in printer_profiles\ next to the program.
PROFILE_DIR = os.path.join(HERE, "printer_profiles")
CUT_OPTIONS = ("auto", "half", "chain", "trim")
_BUILTIN_PROFILES = [{
    "driver": "Brother PT-P910BT", "extra": 340,
    "options": {"auto": [[22, 1, 0, 1], [280, 255, 0, 1]],
                "half": [[23, 2, 0, 2], [258, 255, 0, 1]],
                "chain": [[23, 4, 0, 4], [268, 255, 0, 1]],
                "trim": [[298, 255, 0, 1]]},
    "every": 281, "source": "built in (measured on the PT-P910BT driver)"}, {
    "driver": "Brother PT-2700", "extra": 272,  # no half cut, no "every N labels", tapes up to 24 mm
    "options": {"auto": [[22, 1, 0, 1], [244, 255, 0, 1]],
                "chain": [[23, 4, 0, 4], [256, 255, 0, 1]]},
    "every": None, "source": "built in (measured on the PT-2700 driver)"}]


class _PRINTER_INFO_2W_HEAD(ctypes.Structure):  # first fields of PRINTER_INFO_2W
    _fields_ = [("pServerName", wintypes.LPWSTR), ("pPrinterName", wintypes.LPWSTR),
                ("pShareName", wintypes.LPWSTR), ("pPortName", wintypes.LPWSTR), ("pDriverName", wintypes.LPWSTR)]


_spool.GetPrinterW.argtypes = [wintypes.HANDLE, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD,
                               ctypes.POINTER(wintypes.DWORD)]
_spool.DeviceCapabilitiesW.restype = ctypes.c_int
_spool.DeviceCapabilitiesW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.WORD, ctypes.c_void_p,
                                       ctypes.c_void_p]


def printer_info(printer):
    """(driver name, port) of an installed printer."""
    h = wintypes.HANDLE()
    if not _spool.OpenPrinterW(printer, ctypes.byref(h), None):
        return "", ""
    try:
        need = wintypes.DWORD(0)
        _spool.GetPrinterW(h, 2, None, 0, ctypes.byref(need))
        buf = ctypes.create_string_buffer(need.value or 1)
        if not _spool.GetPrinterW(h, 2, buf, need, ctypes.byref(need)):
            return "", ""
        head = ctypes.cast(buf, ctypes.POINTER(_PRINTER_INFO_2W_HEAD)).contents
        return head.pDriverName or "", head.pPortName or ""
    finally:
        _spool.ClosePrinter(h)


def paper_forms(printer):
    """The driver's paper sizes: [(form id, width_mm, length_mm, name)]."""
    _, port = printer_info(printer)
    n = _spool.DeviceCapabilitiesW(printer, port, 2, None, None)  # DC_PAPERS
    if n <= 0:
        return []
    ids = (wintypes.WORD * n)()
    sizes = (wintypes.POINT * n)()
    names = ctypes.create_unicode_buffer(64 * n)
    _spool.DeviceCapabilitiesW(printer, port, 2, ids, None)
    _spool.DeviceCapabilitiesW(printer, port, 3, sizes, None)  # DC_PAPERSIZE (0.1 mm)
    _spool.DeviceCapabilitiesW(printer, port, 16, names, None)  # DC_PAPERNAMES (64 chars each)
    raw = ctypes.wstring_at(ctypes.addressof(names), 64 * n)
    return [(ids[i], sizes[i].x / 10, sizes[i].y / 10, raw[i * 64:(i + 1) * 64].split("\0")[0]) for i in range(n)]


def pick_paper_form(printer, tape_pt, preferred=0):
    """Form id for this tape width on this printer (each model numbers its tapes itself).
    Returns (form_id, None) or (0, reason) when the printer has no tape that wide."""
    tape_mm = tape_pt / 72 * 25.4
    try:
        forms = paper_forms(printer)
    except OSError:
        forms = []
    if not forms or min(f[1] for f in forms) > 40:
        return 0, None  # not a tape printer (page printer / PDF): print on its own page size
    single = [f for f in forms if " x " not in f[3].lower() and "user" not in f[3].lower()]
    near = [f for f in (single or forms) if abs(f[1] - tape_mm) <= 1.6]
    if not near:
        widths = sorted({round(f[1]) for f in single or forms})
        return 0, (f"'{printer}' has no {tape_mm:.0f} mm tape size (it takes "
                   f"{', '.join(str(w) for w in widths)} mm).")
    for f in near:
        if f[0] == preferred:
            return preferred, None
    return min(near, key=lambda f: abs(f[1] - tape_mm))[0], None


def _bytes_view(buf):
    """Byte-indexable view of a bytes / bytearray / ctypes buffer."""
    if isinstance(buf, (bytes, bytearray)):
        return buf
    return (ctypes.c_ubyte * ctypes.sizeof(buf)).from_buffer(buf)


def _dm_layout(buf):
    b = _bytes_view(buf)
    return int.from_bytes(bytes(b[68:70]), "little"), int.from_bytes(bytes(b[70:72]), "little")


def _profile_file(driver, extra):
    return os.path.join(PROFILE_DIR, re.sub(r'[\\/:*?"<>|]+', "_", f"{driver} ({extra}).json"))


def load_cut_profile(printer, buf=None):
    """The cut profile for this printer's driver, or None if it hasn't been taught yet."""
    driver, _ = printer_info(printer)
    if buf is None:
        try:
            buf = driver_devmode(printer)
        except Exception:  # noqa: BLE001
            return None
    _, extra = _dm_layout(buf)
    try:
        with open(_profile_file(driver, extra), encoding="utf-8") as f:
            prof = json.load(f)
        if prof.get("extra") == extra:
            return prof
    except (OSError, ValueError):
        pass
    for prof in _BUILTIN_PROFILES:
        if prof["driver"].lower() == driver.lower() and prof["extra"] == extra:
            return prof
    return None


def save_cut_profile(prof):
    os.makedirs(PROFILE_DIR, exist_ok=True)
    path = _profile_file(prof["driver"], prof["extra"])
    with open(path, "w", encoding="utf-8") as f:
        json.dump(prof, f, indent=1)
    return path


def read_cut_options(buf, prof):
    b = _bytes_view(buf)
    p, _ = _dm_layout(buf)
    out = {}
    for k in CUT_OPTIONS:
        spec = prof["options"].get(k)
        out[k] = bool(spec) and all((b[p + off] & mask) == (on & mask) for off, mask, _, on in spec)
    out["every"] = max(1, b[p + prof["every"]]) if prof.get("every") is not None else 1
    return out


def apply_cut_options(buf, cut, prof):
    """Write the chosen cut options into a DEVMODE buffer using the printer's profile."""
    b = _bytes_view(buf)
    p, extra = _dm_layout(buf)
    for k in CUT_OPTIONS:
        for off, mask, offv, on in prof["options"].get(k, []):
            if off < extra:
                val = on if cut.get(k) else offv
                b[p + off] = (b[p + off] & ~mask & 0xFF) | (val & mask)
    if prof.get("every") is not None and prof["every"] < extra:
        b[p + prof["every"]] = max(1, min(99, int(cut.get("every", 1))))


def learn_cut_profile(printer, baseline, captures, every_capture=None, every_value=3):
    """Build a profile from DEVMODEs captured in the driver's own dialog:
    baseline = every cut option off; captures[option] = only that option on."""
    driver, _ = printer_info(printer)
    p, extra = _dm_layout(baseline)
    base = bytes(_bytes_view(baseline))
    prof = {"driver": driver, "extra": extra, "options": {}, "every": None,
            "source": "taught with Teach cut settings…"}
    for k, cap in captures.items():
        if cap is None:
            continue
        c = bytes(_bytes_view(cap))
        spec = []
        for i in range(extra):
            a, b2 = base[p + i], c[p + i]
            if a != b2:
                mask = a ^ b2
                spec.append([i, mask, a & mask, b2 & mask])
        if spec:
            prof["options"][k] = spec
    if every_capture is not None and captures.get("auto") is not None:
        a1, e3 = bytes(_bytes_view(captures["auto"])), bytes(_bytes_view(every_capture))
        hits = [i for i in range(extra) if e3[p + i] == every_value and a1[p + i] != e3[p + i]]
        if hits:
            prof["every"] = hits[0]
    return prof


def driver_devmode(printer, base=None):
    """The printer's DEVMODE: a saved one (from Printer preferences…) or the driver default."""
    h = wintypes.HANDLE()
    if not _spool.OpenPrinterW(printer, ctypes.byref(h), None):
        raise RuntimeError(f"Can't open printer '{printer}'.")
    try:
        size = _spool.DocumentPropertiesW(None, h, printer, None, None, 0)
        buf = ctypes.create_string_buffer(size)
        if base and len(base) == size:
            ctypes.memmove(buf, base, size)
            _spool.DocumentPropertiesW(None, h, printer, buf, buf, 2 | 8)
        else:
            _spool.DocumentPropertiesW(None, h, printer, buf, None, 2)
        return buf
    finally:
        _spool.ClosePrinter(h)


def driver_preferences_dialog(printer, base=None, parent_hwnd=None):
    """Show the driver's own Printing Preferences; returns the chosen DEVMODE bytes or None."""
    cur = driver_devmode(printer, base)
    h = wintypes.HANDLE()
    if not _spool.OpenPrinterW(printer, ctypes.byref(h), None):
        return None
    try:
        out = ctypes.create_string_buffer(len(cur.raw))
        r = _spool.DocumentPropertiesW(parent_hwnd, h, printer, out, cur, 2 | 4 | 8)  # OUT | PROMPT | IN
        return out.raw if r == 1 else None
    finally:
        _spool.ClosePrinter(h)


def _devmode(printer, paper_format, tape_pt, length_pt, landscape, cut=None, base=None):
    """Driver settings for this label: the printer's tape form for this width, the label
    length, orientation and (if the model has a cut profile) the cut options."""
    form, problem = pick_paper_form(printer, tape_pt, paper_format)
    if problem:
        raise RuntimeError(problem)
    h = wintypes.HANDLE()
    if not _spool.OpenPrinterW(printer, ctypes.byref(h), None):
        raise RuntimeError(f"Can't open printer '{printer}'.")
    try:
        size = _spool.DocumentPropertiesW(None, h, printer, None, None, 0)
        if size <= 0:
            raise RuntimeError(f"Can't read settings for printer '{printer}'.")
        buf = ctypes.create_string_buffer(size)
        if base and len(base) == size:
            ctypes.memmove(buf, base, size)  # start from the user's saved Printer preferences
        elif _spool.DocumentPropertiesW(None, h, printer, buf, None, 2) < 0:  # DM_OUT_BUFFER
            raise RuntimeError(f"Can't read settings for printer '{printer}'.")
        if cut:
            prof = load_cut_profile(printer, buf)
            if prof:
                apply_cut_options(buf, cut, prof)
        fields = ctypes.c_uint32.from_buffer(buf, 72)
        orient, papersize = ctypes.c_short.from_buffer(buf, 76), ctypes.c_short.from_buffer(buf, 78)
        plen, pwid = ctypes.c_short.from_buffer(buf, 80), ctypes.c_short.from_buffer(buf, 82)
        mm10 = lambda pt: int(round(pt / 72 * 254))  # tenths of a millimetre
        orient.value = 2 if landscape else 1
        if form:
            papersize.value = form
        pwid.value, plen.value = mm10(tape_pt), mm10(length_pt)
        fields.value |= 0x1 | 0x4 | 0x8 | (0x2 if form else 0)  # ORIENTATION PAPERLENGTH PAPERWIDTH PAPERSIZE
        _spool.DocumentPropertiesW(None, h, printer, buf, buf, 2 | 8)  # let the driver validate it
        return buf
    finally:
        _spool.ClosePrinter(h)


# ---- what is in the printer right now (Brother PT, USB) and what the print queue is doing ----
# A USB-connected P-touch answers a status request ("ESC i S") with 32 bytes: the tape
# width and type that are loaded, the tape / text colour and any error (no cassette,
# cover open, wrong tape...). Asking prints nothing. Over Bluetooth / network, or with
# another brand, the tape can't be read and the tool falls back to watching the print job.
_TAPE_COLORS = {0x01: "white", 0x02: "other colour", 0x03: "clear", 0x04: "red", 0x05: "blue", 0x06: "yellow",
                0x07: "green", 0x08: "black", 0x09: "clear", 0x20: "matte white", 0x21: "matte clear",
                0x22: "matte silver", 0x23: "satin gold", 0x24: "satin silver", 0x30: "blue", 0x31: "red",
                0x40: "fluorescent orange", 0x41: "fluorescent yellow", 0x50: "berry pink", 0x51: "light grey",
                0x52: "lime green", 0x60: "yellow fabric", 0x61: "pink fabric", 0x62: "blue fabric",
                0x70: "white heat-shrink tube", 0x90: "white flexible ID", 0x91: "yellow flexible ID",
                0xF0: "cleaning tape", 0xF1: "stencil tape"}
_TEXT_COLORS = {0x01: "white", 0x02: "other", 0x04: "red", 0x05: "blue", 0x08: "black", 0x0A: "gold", 0x62: "blue"}


class _GUID(ctypes.Structure):
    _fields_ = [("a", wintypes.DWORD), ("b", wintypes.WORD), ("c", wintypes.WORD), ("d", ctypes.c_ubyte * 8)]


class _SP_DEVICE_INTERFACE_DATA(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.DWORD), ("g", _GUID), ("Flags", wintypes.DWORD), ("Reserved", ctypes.c_void_p)]


_USBPRINT = "{28d78fad-5a12-11d1-ae5b-0000f803a8c2}"


def _usbprint_devices():
    """USB printers that are plugged in and switched on: [(device path, port name like 'USB001' or '')]."""
    import winreg
    setupapi = ctypes.WinDLL("setupapi", use_last_error=True)
    guid = _GUID(0x28d78fad, 0x5a12, 0x11d1, (ctypes.c_ubyte * 8)(0xae, 0x5b, 0x00, 0x00, 0xf8, 0x03, 0xa8, 0xc2))
    setupapi.SetupDiGetClassDevsW.restype = ctypes.c_void_p
    setupapi.SetupDiGetClassDevsW.argtypes = [ctypes.POINTER(_GUID), wintypes.LPCWSTR, wintypes.HWND, wintypes.DWORD]
    setupapi.SetupDiEnumDeviceInterfaces.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.POINTER(_GUID),
                                                     wintypes.DWORD, ctypes.POINTER(_SP_DEVICE_INTERFACE_DATA)]
    setupapi.SetupDiGetDeviceInterfaceDetailW.argtypes = [ctypes.c_void_p, ctypes.POINTER(_SP_DEVICE_INTERFACE_DATA),
                                                          ctypes.c_void_p, wintypes.DWORD,
                                                          ctypes.POINTER(wintypes.DWORD), ctypes.c_void_p]
    setupapi.SetupDiDestroyDeviceInfoList.argtypes = [ctypes.c_void_p]
    hs = setupapi.SetupDiGetClassDevsW(ctypes.byref(guid), None, None, 0x12)  # PRESENT | DEVICEINTERFACE
    if not hs or hs == ctypes.c_void_p(-1).value:
        return []
    out, i = [], 0
    try:
        while True:
            did = _SP_DEVICE_INTERFACE_DATA()
            did.cbSize = ctypes.sizeof(_SP_DEVICE_INTERFACE_DATA)
            if not setupapi.SetupDiEnumDeviceInterfaces(hs, None, ctypes.byref(guid), i, ctypes.byref(did)):
                break
            i += 1
            need = wintypes.DWORD(0)
            setupapi.SetupDiGetDeviceInterfaceDetailW(hs, ctypes.byref(did), None, 0, ctypes.byref(need), None)
            if not need.value:
                continue
            buf = ctypes.create_string_buffer(need.value)
            ctypes.cast(buf, ctypes.POINTER(wintypes.DWORD))[0] = 8 if ctypes.sizeof(ctypes.c_void_p) == 8 else 6
            if not setupapi.SetupDiGetDeviceInterfaceDetailW(hs, ctypes.byref(did), buf, need, None, None):
                continue
            path = ctypes.wstring_at(ctypes.addressof(buf) + 4)
            port = ""
            try:  # the port name Windows gave this device (USB001 ...)
                key = (r"SYSTEM\CurrentControlSet\Control\DeviceClasses" + "\\" + _USBPRINT + "\\"
                       + path.replace("\\\\?\\", "##?#").replace("\\", "#") + r"\#\Device Parameters")
                with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key) as k:
                    port = f"{winreg.QueryValueEx(k, 'Base Name')[0]}{int(winreg.QueryValueEx(k, 'Port Number')[0]):03d}"
            except (OSError, ValueError):
                pass
            out.append((path, port))
    finally:
        setupapi.SetupDiDestroyDeviceInfoList(hs)
    return out


def _ask_usb_status(path, timeout=2.5):
    """Send the status request to a USB print device and return its 32-byte answer (or None)."""
    import threading
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD,
                                wintypes.DWORD, wintypes.HANDLE]
    k32.WriteFile.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(wintypes.DWORD),
                              ctypes.c_void_p]
    k32.ReadFile.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(wintypes.DWORD),
                             ctypes.c_void_p]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    result = []

    def work():
        h = k32.CreateFileW(path, 0xC0000000, 3, None, 3, 0, None)
        if not h or h == wintypes.HANDLE(-1).value:
            return
        try:
            data = b"\x00" * 100 + b"\x1b\x40" + b"\x1b\x69\x53"  # clear, initialise, status request
            n = wintypes.DWORD(0)
            if not k32.WriteFile(h, data, len(data), ctypes.byref(n), None):
                return
            buf = ctypes.create_string_buffer(64)
            import time
            for _ in range(8):
                got = wintypes.DWORD(0)
                k32.ReadFile(h, buf, 64, ctypes.byref(got), None)
                if got.value >= 32:
                    result.append(buf.raw[:32])
                    return
                time.sleep(0.2)
        finally:
            k32.CloseHandle(h)

    t = threading.Thread(target=work, daemon=True)
    t.start()
    t.join(timeout)
    return result[0] if result else None


# Byte 6 of the status answer: (battery, adapter connected). From Brother's raster command reference for
# PT-P900/P900W/P950NW/P910BT; other models code it differently or not at all, so they show nothing.
_BATTERY_P910BT = {0x20: ("full", False), 0x22: ("half", False), 0x23: ("low", False), 0x24: ("empty", False),
                   0x30: ("full", True), 0x32: ("half", True), 0x33: ("low", True), 0x34: ("empty", True),
                   0x37: ("none", True)}
_BATTERY_P900 = {0x00: ("full", False), 0x01: ("half", False), 0x02: ("low", False), 0x03: ("empty", False),
                 0x04: ("", True)}
_BATTERY = {0x78: _BATTERY_P910BT, 0x71: _BATTERY_P900, 0x6F: _BATTERY_P900, 0x70: _BATTERY_P900}  # by model code


def battery_text(status):
    """(text, needs attention) about the printer's battery, or None when the printer doesn't tell."""
    b = (status or {}).get("battery")
    if not b:
        return None
    level, adapter = b
    name = {"full": "Battery: full", "half": "Battery: half", "low": "Battery: low", "empty": "Battery: needs charging",
            "none": "No battery installed"}.get(level)
    text = "  •  ".join(x for x in (name, ("power adapter connected" if name else "Power adapter connected")
                                    if adapter else "") if x)
    warn = level in ("low", "empty") and not adapter
    return text + (". Plug in the power adapter before printing." if warn else ""), warn


def parse_brother_status(b):
    """The 32-byte P-touch status answer as a dict (None if it isn't one)."""
    if not b or len(b) < 32 or b[0] != 0x80 or b[1] != 0x20:
        return None
    return {"connected": True, "err1": b[8], "err2": b[9], "width": b[10], "media_type": b[11],
            "tape_color": _TAPE_COLORS.get(b[24], ""), "text_color": _TEXT_COLORS.get(b[25], ""),
            "battery": _BATTERY.get(b[4], {}).get(b[6])}


def brother_status(printer):
    """What a USB Brother label printer has loaded. Returns
    None                    can't tell (Bluetooth / network / another brand / busy printing)
    {"connected": False}    a USB printer that isn't plugged in or is switched off
    {"connected": True, "width": mm, "media_type", "err1", "err2", "tape_color", "text_color",
     "battery": (level, adapter connected) or None}"""
    try:
        driver, port = printer_info(printer)
        if not re.match(r"USB\d+", port or "", re.I):
            return None
        if not re.search(r"brother|\bPT-|\bQL-|\bTD-", f"{driver} {printer}", re.I):
            return None
        devs = _usbprint_devices()
        mine = [p for p, prt in devs if prt.upper() == port.upper()]
        if not mine:
            brother = [p for p, prt in devs if "vid_04f9" in p.lower() and not prt]
            if len(brother) == 1:
                mine = brother
        if not mine:
            return {"connected": False}
        return parse_brother_status(_ask_usb_status(mine[0]))
    except Exception:  # noqa: BLE001 - a status check must never stop printing
        return None


def tape_problem(status, need_mm, printer="The printer"):
    """(what is wrong, what to do) for a status from brother_status(), or None when it is ready
    to print labels that need need_mm tape (or the status is unknown)."""
    need = f"{need_mm:.0f} mm"
    if not status:
        return None
    if not status.get("connected"):
        return (f"'{printer}' isn't connected or is switched off.",
                f"Switch the printer on and plug in its USB cable, with a {need} tape cassette loaded.")
    e1, e2, w, mt = status["err1"], status["err2"], status["width"], status["media_type"]
    if e2 & 0x10:
        return ("The printer's cassette cover is open.", f"Close the cover (with a {need} tape cassette inside).")
    if e1 & 0x01 or w == 0 or mt == 0:
        return ("There is no tape cassette in the printer (or it isn't seated properly).",
                f"Insert a {need} tape cassette and close the cover.")
    if mt == 0xFF:
        return ("The cassette in the printer isn't a tape this printer can use.",
                f"Insert a {need} TZe tape cassette and close the cover.")
    if e1 & 0x02 or e2 & 0x40:
        return ("The tape cassette is empty, or the tape can't be fed.",
                f"Replace it with a new {need} cassette (check the tape isn't jammed) and close the cover.")
    if abs(w - need_mm) > 1.6:
        return (f"The wrong tape is loaded: the printer has {w} mm tape, but these labels need {need}.",
                f"Take out the {w} mm cassette, insert a {need} cassette and close the cover.")
    if e1 & 0x04:
        return ("The cutter is jammed.", "Switch the printer off, clear the cutter, switch it back on.")
    if e1 & 0x08:
        return ("The printer's battery is too low to print.", "Charge it or plug in the power adapter.")
    if e2 & 0x20:
        return ("The printer is overheated.", "Wait a minute for it to cool down.")
    if e1 or e2:
        return (f"The printer reports an error (code {e1:02X}/{e2:02X}).",
                "Switch it off and on again, and check the cassette and cover.")
    return None


def tape_stuck_help(printer):
    """How to get tape out without hurting the printer (Brother's steps). There is no cut command: the
    printer only cuts while it prints, and feeding more tape into a jam makes it worse."""
    eject = ("press the printer's power button twice quickly. It ejects and cuts the last label."
             if re.search(r"P910", printer, re.I) else
             "use the printer's own feed / cut button (see its manual).")
    return ("Don't pull on the tape while the cassette is in the printer.\n\n"
            f"Not jammed, the label just wasn't cut: {eject}\n\n"
            "Jammed, or the tape doesn't move:\n"
            "1. Open the cover and lift the cassette straight up.\n"
            "2. Gently free the jammed tape, then cut off the damaged part with scissors.\n"
            "3. If the ink ribbon is torn, use a new cassette. If it is only loose, wind it back onto its spool.\n"
            "4. Check that the tape end goes through the tape guide, put the cassette back and close the cover.")


# ---- how much tape is left: the printer can't tell, so nulabel counts what it prints itself.
# settings.json "tape_left": {"<printer>|36|white|black": {"len": 8.0, "left": 3.2}}   (metres)
CASSETTE_M = 8.0    # a standard TZe cassette
TAPE_SPARE_M = 0.1  # warn this much early: the count is an estimate


def tape_key(printer, tape_mm, status=None):
    """One count per printer, tape width and colour (colour unknown over Bluetooth / network)."""
    st = status or {}
    return "|".join([printer, str(st.get("width") or round(tape_mm)), st.get("tape_color") or "",
                     st.get("text_color") or ""])


def tape_left(key):
    """(metres left or None when unknown, metres in a full cassette)"""
    d = (load_settings().get("tape_left") or {}).get(key)
    d = d if isinstance(d, dict) else {}

    def num(v):
        return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None
    left, full = num(d.get("left")), num(d.get("len"))
    return (None if left is None else max(0.0, left)), (full if full and full > 0 else CASSETTE_M)


def set_tape_left(key, left, full=None):
    every = load_settings().get("tape_left")
    every = dict(every) if isinstance(every, dict) else {}
    every[key] = {"len": round(full or tape_left(key)[1], 3), "left": None if left is None else round(max(0.0, left), 3)}
    save_settings(tape_left=every)


def use_tape(key, metres):
    """Count tape as used (negative: give it back, those labels weren't printed)."""
    left, full = tape_left(key)
    if left is not None:
        set_tape_left(key, min(full, left - metres))


def metres_text(m):
    return f"{m:.1f} m" if m >= 0.95 else f"{round(m * 100)} cm"


def tape_job_m(n, len_mm):
    return n * len_mm / 1000 + 0.025  # + the lead-in the printer feeds first


def tape_fit(left, full, n, len_mm):
    """Will n labels fit on what is left? Returns (text, warn)."""
    need = tape_job_m(n, len_mm)
    per_full = max(1, int((full - 0.025 + 1e-9) / (len_mm / 1000)))
    if left is None:
        if n > per_full:
            return (f"This job needs about {metres_text(need)}: {-(-n // per_full)} full cassettes of "
                    f"{full:g} m.", True)
        return f"Tape left: not known yet. This job needs about {metres_text(need)}.", False
    if need + TAPE_SPARE_M <= left:
        return f"About {metres_text(left)} of tape left, this job needs {metres_text(need)}.", False
    if need <= left:
        return (f"About {metres_text(left)} of tape left, this job needs {metres_text(need)}: it may just run out. "
                "Have a new cassette ready.", True)
    fits = min(n - 1, max(0, int((left - 0.025) / (len_mm / 1000))))
    more = max(1, -(-(n - fits) // per_full))
    return (f"About {metres_text(left)} of tape left, this job needs {metres_text(need)}: roughly {fits} of the {n} "
            f"label(s) will fit. Have {'a new cassette' if more == 1 else f'{more} new cassettes'} ready.", True)


def tape_summary(status):
    """'12 mm tape, white with black text' for a ready printer."""
    c = status.get("tape_color")
    t = status.get("text_color")
    extra = f", {c}" + (f" with {t} text" if t else "") if c else ""
    return f"{status['width']} mm tape{extra}"


class _SYSTEMTIME(ctypes.Structure):
    _fields_ = [(n, wintypes.WORD) for n in ("y", "m", "dow", "d", "h", "mi", "s", "ms")]


class _JOB_INFO_1W(ctypes.Structure):
    _fields_ = [("JobId", wintypes.DWORD), ("pPrinterName", wintypes.LPWSTR), ("pMachineName", wintypes.LPWSTR),
                ("pUserName", wintypes.LPWSTR), ("pDocument", wintypes.LPWSTR), ("pDatatype", wintypes.LPWSTR),
                ("pStatus", wintypes.LPWSTR), ("Status", wintypes.DWORD), ("Priority", wintypes.DWORD),
                ("Position", wintypes.DWORD), ("TotalPages", wintypes.DWORD), ("PagesPrinted", wintypes.DWORD),
                ("Submitted", _SYSTEMTIME)]


_spool.EnumJobsW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p,
                             wintypes.DWORD, ctypes.POINTER(wintypes.DWORD), ctypes.POINTER(wintypes.DWORD)]
_spool.SetJobW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
# job status bits that mean "stuck, someone has to do something"
JOB_STUCK = 0x1 | 0x2 | 0x20 | 0x40 | 0x200 | 0x400  # paused, error, offline, paper out, blocked, user intervention
JOB_DELETING = 0x4


def print_jobs(printer):
    """Jobs waiting in a printer's queue: [{"id", "doc", "status" (bits), "text", "pages", "printed"}]."""
    h = wintypes.HANDLE()
    if not _spool.OpenPrinterW(printer, ctypes.byref(h), None):
        return []
    try:
        need, count = wintypes.DWORD(0), wintypes.DWORD(0)
        _spool.EnumJobsW(h, 0, 64, 1, None, 0, ctypes.byref(need), ctypes.byref(count))
        if not need.value:
            return []
        buf = ctypes.create_string_buffer(need.value)
        if not _spool.EnumJobsW(h, 0, 64, 1, buf, need, ctypes.byref(need), ctypes.byref(count)):
            return []
        arr = ctypes.cast(buf, ctypes.POINTER(_JOB_INFO_1W))
        return [{"id": arr[i].JobId, "doc": arr[i].pDocument or "", "status": arr[i].Status,
                 "text": arr[i].pStatus or "", "pages": arr[i].TotalPages, "printed": arr[i].PagesPrinted}
                for i in range(count.value)]
    except OSError:
        return []
    finally:
        _spool.ClosePrinter(h)


def control_job(printer, job_id, what):
    """what: 'resume', 'restart' or 'delete' a queued print job."""
    h = wintypes.HANDLE()
    if not _spool.OpenPrinterW(printer, ctypes.byref(h), None):
        return False
    try:
        return bool(_spool.SetJobW(h, job_id, 0, None, {"resume": 2, "restart": 4, "delete": 5}[what]))
    finally:
        _spool.ClosePrinter(h)


# ---- the Brother driver's own progress popup ("Brother PT-P910BT  4 / 4  100 %  Resume  Cancel"), shown by its
# status monitor (bsp…m.exe in the spooler's driver folder) for every job. nulabel shows its own progress, so it
# makes that popup invisible while it prints (without moving or closing it), reads its page count to follow the
# real progress, and makes it visible again if the printer stops with an error.
_WNDENUM = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
_user32.EnumWindows.argtypes = [_WNDENUM, wintypes.LPARAM]
_user32.EnumChildWindows.argtypes = [wintypes.HWND, _WNDENUM, wintypes.LPARAM]
_user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
_user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
_user32.GetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int]
_user32.SetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_long]
_user32.SetLayeredWindowAttributes.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_ubyte, wintypes.DWORD]
_user32.IsWindow.argtypes = [wintypes.HWND]


def _win_text(hwnd):
    buf = ctypes.create_unicode_buffer(256)
    _user32.GetWindowTextW(hwnd, buf, 256)
    return buf.value


def _win_exe(hwnd):
    pid = wintypes.DWORD()
    _user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    k32 = ctypes.windll.kernel32
    h = k32.OpenProcess(0x1000, False, pid.value)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(1024)
        n = wintypes.DWORD(1024)
        return buf.value if k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(n)) else ""
    finally:
        k32.CloseHandle(h)


_POPUP_LOGGED = set()


def _is_driver_exe(path):
    """The driver's status monitor runs from the driver store (…\\DriverStore\\FileRepository\\bsp19av.inf_…\\
    bsp19aM.EXE), the spooler's driver folder or Brother's own folder. Windows' print-queue window has the
    same title but runs in explorer / rundll32 / printui, so those never count."""
    p = path.lower()
    name = os.path.basename(p)
    if name in ("explorer.exe", "rundll32.exe", "printui.exe", "printmanagement.exe", "systemsettings.exe",
                os.path.basename(sys.executable).lower()):
        return False
    return (not p or "\\driverstore\\" in p or "\\spool\\drivers\\" in p or "brother" in p
            or bool(re.match(r"b\w+m\.exe$", name)))


def driver_popups(printer, any_process=False):
    """Top-level windows of the printer driver's progress popup for this printer."""
    import time
    found = []

    def cb(hwnd, _):
        title = _win_text(hwnd)
        if title.strip() == printer or (title.startswith(printer) and len(title) < len(printer) + 4):
            exe = _win_exe(hwnd)
            ok = any_process or _is_driver_exe(exe)
            if ok:
                found.append(hwnd)
            key = (hwnd, ok)
            if key not in _POPUP_LOGGED:  # note what was seen, to sort out a popup that isn't hidden
                _POPUP_LOGGED.add(key)
                try:
                    with open(os.path.join(HERE, "printer_popup.log"), "a", encoding="utf-8") as f:
                        f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')}  {'hide' if ok else 'skip'}  "
                                f"title={title!r} exe={exe!r} hwnd={hwnd}\n")
                except OSError:
                    pass
        return True
    _user32.EnumWindows(_WNDENUM(cb), 0)
    return found


_PROGRESS_SEEN = {}


def _popup_texts(hwnd):
    texts = []

    def cb(child, _):
        texts.append(_win_text(child))
        return True
    _user32.EnumChildWindows(hwnd, _WNDENUM(cb), 0)
    return texts


def driver_popup_problem(texts):
    """The popup's message when the printer needs attention ("Battery weak."), else "".
    Normal progress ends in three dots ("Sending...", "Printing..."), a problem is a plain sentence."""
    for x in texts:
        x = " ".join(x.split())
        if re.fullmatch(r"[A-Z][a-z]+(?: [\w ,'/()-]+)?[.!]", x):
            return x
    return ""


def driver_popup_progress(hwnd, texts=None):
    """(page, pages, percent) read from the popup's text, or None."""
    texts = _popup_texts(hwnd) if texts is None else texts
    joined = "  ".join(t for t in texts if t)
    if _PROGRESS_SEEN.get(hwnd) != joined and _PROGRESS_SEEN.get("lines", 0) < 300:
        _PROGRESS_SEEN[hwnd] = joined
        _PROGRESS_SEEN["lines"] = _PROGRESS_SEEN.get("lines", 0) + 1
        try:
            import time
            with open(os.path.join(HERE, "printer_popup.log"), "a", encoding="utf-8") as fh:
                fh.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')}  text  hwnd={hwnd} {joined[:200]!r}\n")
        except OSError:
            pass
    # "3  /  6  25  %": label 3 of 6, 25 % of it sent. The popup's small twin reads "3  /  25  %  ...  6":
    # a "k / n" followed by % is a percentage, not a page count, so it is skipped.
    m = next((m for m in re.finditer(r"(\d+)\s*/\s*(\d+)(?!\d)(?!\s*%)", joined)
              if 1 <= int(m.group(1)) <= int(m.group(2)) <= 9999), None)
    if not m:
        return None
    p = re.search(r"(\d+)\s*%", joined[m.end():]) or re.search(r"(\d+)\s*%", joined)
    return int(m.group(1)), int(m.group(2)), int(p.group(1)) if p else None


def set_popup_visible(hwnd, visible):
    """Fade a window fully out (and let clicks pass through it) or back in. It stays open and in place."""
    if not _user32.IsWindow(hwnd):
        return
    ex = _user32.GetWindowLongW(hwnd, -20)  # GWL_EXSTYLE
    if visible:
        _user32.SetLayeredWindowAttributes(hwnd, 0, 255, 2)  # LWA_ALPHA
        _user32.SetWindowLongW(hwnd, -20, ex & ~0x20)  # clicks reach it again
    else:
        _user32.SetWindowLongW(hwnd, -20, ex | 0x80000 | 0x20)  # WS_EX_LAYERED | WS_EX_TRANSPARENT
        if not _user32.SetLayeredWindowAttributes(hwnd, 0, 0, 2):
            err = ctypes.GetLastError()
            try:
                with open(os.path.join(HERE, "printer_popup.log"), "a", encoding="utf-8") as f:
                    f.write(f"   couldn't hide hwnd={hwnd} (Windows error {err})\n")
            except OSError:
                pass


class GdiLabelPrinter:
    """Prints LabelRenderer layouts, one page per record."""

    def __init__(self, renderer):
        self.r = renderer

    def print_records(self, printer, records, doc_name="nulabel labels", output_file=None, progress=None,
                      cut=None, base=None):
        r = self.r
        dm = _devmode(printer, r.paper_format, r.tape_pt, r.length_pt, r.landscape, cut=cut, base=base)
        hdc = _gdi.CreateDCW("WINSPOOL", printer, None, dm)
        if not hdc:
            raise RuntimeError(f"Can't start printing on '{printer}'.")
        try:
            _gdi.SetGraphicsMode(hdc, 2)  # GM_ADVANCED: rotated text
            _gdi.SetBkMode(hdc, 1)  # TRANSPARENT
            dpix, dpiy = _gdi.GetDeviceCaps(hdc, 88), _gdi.GetDeviceCaps(hdc, 90)
            offx, offy = _gdi.GetDeviceCaps(hdc, 112), _gdi.GetDeviceCaps(hdc, 113)
            self.sx, self.sy = dpix / 72.0, dpiy / 72.0
            self.ox, self.oy = -offx, -offy
            di = _DOCINFOW(ctypes.sizeof(_DOCINFOW), doc_name, output_file, None, 0)
            self.job_id = _gdi.StartDocW(hdc, ctypes.byref(di))
            if self.job_id <= 0:
                raise RuntimeError("The print job was cancelled or could not start.")
            try:
                for i, rec in enumerate(records):
                    if _gdi.StartPage(hdc) <= 0:
                        raise RuntimeError("Printing stopped.")
                    self._draw(hdc, rec)
                    _gdi.EndPage(hdc)
                    if progress:
                        progress(i + 1, len(records))
            except Exception:
                _gdi.AbortDoc(hdc)
                raise
            _gdi.EndDoc(hdc)
        finally:
            _gdi.DeleteDC(hdc)
        return len(records)

    # ---- drawing helpers (points -> device pixels)
    def X(self, v):
        return int(round(v * self.sx + self.ox))

    def Y(self, v):
        return int(round(v * self.sy + self.oy))

    def _rect(self, hdc, x0, y0, x1, y1, pen=None, fill=None):
        if fill:
            br = _gdi.CreateSolidBrush(_colorref(fill))
            _user32.FillRect(hdc, ctypes.byref(_RECT(x0, y0, x1, y1)), br)
            _gdi.DeleteObject(br)
        if pen:
            p = _gdi.CreatePen(0, max(1, int(round(pen[0] * self.sx))), _colorref(pen[1]))
            old_p = _gdi.SelectObject(hdc, p)
            old_b = _gdi.SelectObject(hdc, _gdi.GetStockObject(5))  # NULL_BRUSH
            _gdi.Rectangle(hdc, x0, y0, x1 + 1, y1 + 1)
            _gdi.SelectObject(hdc, old_b)
            _gdi.SelectObject(hdc, old_p)
            _gdi.DeleteObject(p)

    def _draw(self, hdc, rec):
        for op in self.r.ops:
            x0, y0 = self.X(op["x"]), self.Y(op["y"])
            x1, y1 = self.X(op["x"] + op["w"]), self.Y(op["y"] + op["h"])
            k = op["kind"]
            if k == "table":
                pen = op["pen"] or (0.5, "#000000")
                for cx, cy, cw, ch, back in op["cells"]:
                    self._rect(hdc, self.X(cx), self.Y(cy), self.X(cx + cw), self.Y(cy + ch), pen=pen,
                               fill=None if back.upper() == "#FFFFFF" else back)
            elif k == "text":
                self._text(hdc, op, x0, y0, x1, y1, rec)
            elif k in ("rect", "ellipse"):
                self._rect(hdc, x0, y0, x1, y1, pen=op["pen"], fill=op["brush"])
            elif k == "line":
                pen = op["pen"] or (0.5, "#000000")
                p = _gdi.CreatePen(0, max(1, int(round(pen[0] * self.sx))), _colorref(pen[1]))
                old = _gdi.SelectObject(hdc, p)
                _gdi.MoveToEx(hdc, x0, y0, None)
                _gdi.LineTo(hdc, x1, y1)
                _gdi.SelectObject(hdc, old)
                _gdi.DeleteObject(p)

    def _font(self, op, px, esc):
        lf = _LOGFONTW()
        lf.lfHeight = -max(1, int(px))
        lf.lfEscapement = lf.lfOrientation = esc
        lf.lfWeight = 700 if op["weight"] >= 600 else 400
        lf.lfItalic = 1 if op["italic"] else 0
        lf.lfUnderline = 1 if op["underline"] else 0
        lf.lfCharSet = 1  # DEFAULT_CHARSET
        lf.lfQuality = 5  # CLEARTYPE / proof
        lf.lfFaceName = op["font"][:31]
        return _gdi.CreateFontIndirectW(ctypes.byref(lf))

    def _measure(self, hdc, font, lines):
        old = _gdi.SelectObject(hdc, font)
        sizes = []
        for l in lines:
            sz = _SIZE()
            _gdi.GetTextExtentPoint32W(hdc, l or " ", len(l or " "), ctypes.byref(sz))
            sizes.append((sz.cx, sz.cy))
        _gdi.SelectObject(hdc, old)
        return sizes

    def _text(self, hdc, op, x0, y0, x1, y1, rec):
        import math
        txt = str(rec.get(op["field"], "")) if op["field"] else op["text"]
        txt = txt.replace("\r\n", "\n").replace("\r", "\n")
        rev = op["reverse"] or bool(op["brush"])
        if rev:
            self._rect(hdc, x0, y0, x1, y1, fill=op["brush"] or "#000000")
        if op["pen"]:
            self._rect(hdc, x0, y0, x1, y1, pen=op["pen"])
        if not txt.strip():
            return
        ang = op["angle"] % 360  # P-touch: clockwise
        rot = ang in (90, 270) or op["vertical"]
        bw, bh = (y1 - y0, x1 - x0) if rot else (x1 - x0, y1 - y0)
        lines = txt.split("\n")
        ccw = (360 - (ang if ang else (90 if op["vertical"] else 0))) % 360  # GDI: counter-clockwise
        px = max(1, op["size"] * self.sy)
        while True:
            font = self._font(op, px, ccw * 10)
            sizes = self._measure(hdc, font, lines)
            tw, th = max(s[0] for s in sizes), sum(s[1] for s in sizes)
            if not op["shrink"] or px <= 4 or (tw <= bw * 1.02 and th <= bh * 1.15):
                break
            _gdi.DeleteObject(font)
            px = max(4, px * min(0.95, max(0.5, min(bw / max(tw, 1), bh / max(th, 1)) ** 0.5)))
        # unit vectors along the text (u) and down the lines (v), device coords (y down)
        t = math.radians(ccw)
        u = (math.cos(t), -math.sin(t))
        v = (math.sin(t), math.cos(t))
        cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
        ha, va = op["halign"], op["valign"]
        block_top = {"TOP": -bh / 2, "BOTTOM": bh / 2 - th}.get(va, -th / 2)
        old = _gdi.SelectObject(hdc, font)
        _gdi.SetTextColor(hdc, 0xFFFFFF if rev else _colorref(op["color"]))
        yy = block_top
        for line, (lw, lh) in zip(lines, sizes):
            xx = {"LEFT": -bw / 2, "RIGHT": bw / 2 - lw}.get(ha, -lw / 2)
            px0 = cx + xx * u[0] + yy * v[0]
            py0 = cy + xx * u[1] + yy * v[1]
            _gdi.TextOutW(hdc, int(round(px0)), int(round(py0)), line, len(line))
            yy += lh
        _gdi.SelectObject(hdc, old)
        _gdi.DeleteObject(font)


_DATA_LIKE = re.compile(r"[A-Za-z]+\d*(\.[A-Za-z]*\d+)+|\s*[\d.]+\s*")
_SUBTITLE = re.compile(r".*:\s*$|Rack [A-Z0-9]+|Side [AB]|System Side.*", re.I)


def split_sections(rows, fields):
    """Spreadsheets often hold several jobs separated by a title row (only the
    first column filled, e.g. 'Lab A - Cluster 1'). Returns
    [{'name', 'rows'}]; title rows are dropped so they never print.
    Generic titles ('System Side Print:', 'Rack A') get the parent's name."""
    if len(fields) < 2:
        return [{"name": "All rows", "rows": rows}] if rows else []
    first, rest = fields[0], fields[1:]
    secs, parent = [], None
    cur = None
    for r in rows:
        v = str(r.get(first, "")).strip()
        is_title = v and not any(str(r.get(f, "")).strip() for f in rest) and not _DATA_LIKE.fullmatch(v)
        if is_title:
            if _SUBTITLE.fullmatch(v) and parent:
                name = f"{parent} - {v.rstrip(': ')}"
            else:
                parent = name = v
            cur = {"name": name, "rows": []}
            secs.append(cur)
        else:
            if cur is None:
                cur = {"name": "(untitled)", "rows": []}
                secs.append(cur)
            cur["rows"].append(r)
    secs = [s for s in secs if s["rows"]]
    seen = {}
    for s in secs:  # make names unique
        n = seen.get(s["name"], 0) + 1
        seen[s["name"]] = n
        if n > 1:
            s["name"] = f"{s['name']} ({n})"
    return secs


# ---------------------------------------------------------------- themes ----
SETTINGS_FILE = os.path.join(HERE, "settings.json")

# ---------------------------------------------------------------- update check (notify only)
# nulabel never downloads or runs anything: it only reads the latest release's version number from GitHub
# and, if it is newer, offers to open the release page in the browser. Nothing about the user is sent.
UPDATE_REPO = "NuGundam/nulabel"
RELEASES_URL = f"https://github.com/{UPDATE_REPO}/releases/latest"
UPDATE_EVERY = 24 * 3600  # seconds between automatic checks


def version_tuple(v):
    """'v1.8.0' / '1.8' -> (1, 8, 0). Anything that isn't a version -> ()."""
    m = re.fullmatch(r"\s*v?(\d+(?:\.\d+){0,3})\s*", str(v or ""))
    if not m:
        return ()
    t = tuple(int(x) for x in m.group(1).split("."))
    return t + (0,) * (3 - len(t)) if len(t) < 3 else t


def update_check_allowed(cfg=None):
    """Off if the user turned it off, or a lab sets NULABEL_NO_UPDATE_CHECK=1 / "update_check": false."""
    if os.environ.get("NULABEL_NO_UPDATE_CHECK", "").strip() not in ("", "0"):
        return False
    cfg = load_settings() if cfg is None else cfg
    return cfg.get("update_check", True) is not False


def fetch_latest_release(proxy="", timeout=6):
    """(version_tuple, tag) of the latest GitHub release. Raises OSError / ValueError when it can't tell.
    Reads where github.com/<repo>/releases/latest redirects to (…/releases/tag/v1.8.0): unlike the GitHub
    API this isn't rate-limited per network, which matters behind a company proxy where everyone shares
    one address. Uses the Windows / environment proxy settings, or `proxy` (host:port) if given."""
    import urllib.request
    handlers = []
    if proxy:
        p = proxy if "://" in proxy else "http://" + proxy
        handlers.append(urllib.request.ProxyHandler({"https": p, "http": p}))
    opener = urllib.request.build_opener(*handlers)
    req = urllib.request.Request(RELEASES_URL, method="HEAD", headers={"User-Agent": "nulabel-update-check"})
    with opener.open(req, timeout=timeout) as r:
        final = r.geturl()
    m = re.match(r"https://github\.com/" + re.escape(UPDATE_REPO) + r"/releases/tag/([^/?#]+)$", final)
    if not m:
        raise ValueError("no release found")
    import urllib.parse
    tag = urllib.parse.unquote(m.group(1))[:40]
    vt = version_tuple(tag)
    if not vt:
        raise ValueError(f"'{tag}' isn't a version")
    return vt, tag
PALETTES = {
    "light": {"bg": "#f0f0f0", "fg": "#000000", "field": "#ffffff", "hint": "#666666", "ok": "#008844",
              "err": "#cc0000", "canvas": "#d9d9d9", "caption": "#444444", "select": "#0078d7",
              "selectfg": "#ffffff"},
    "dark": {"bg": "#202124", "panel": "#2b2c2f", "fg": "#e8eaed", "field": "#1b1b1d", "hint": "#9aa0a6",
             "ok": "#5bd17a", "err": "#ff7b72", "canvas": "#36373a", "caption": "#c4c7c5",
             "select": "#2f5d8a", "selectfg": "#ffffff", "border": "#4a4c50", "button": "#3a3b3e",
             "active": "#4b4d51", "heading": "#303134", "disabled": "#6f7378"},
}


def load_settings():
    try:
        with open(SETTINGS_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_settings(**kw):
    data = load_settings()
    data.update(kw)
    try:
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except OSError:
        pass  # read-only folder: the preference just isn't remembered


def set_dark_titlebar(win, dark, repaint=True):
    """Windows 10/11: dark or light title bar for a window."""
    try:
        import ctypes
        hwnd = int(win.wm_frame(), 16)
        val = ctypes.c_int(1 if dark else 0)
        for attr in (20, 19):  # DWMWA_USE_IMMERSIVE_DARK_MODE (new, old builds)
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(val), ctypes.sizeof(val)) == 0:
                break
        if repaint:
            win.withdraw(); win.deiconify()  # repaint the frame
    except Exception:  # noqa: BLE001 - cosmetic only
        pass


def find_ptouch_editors():
    """Installed P-touch Editor programs: [(label, path)], newest first."""
    import glob
    found = {}
    for root in (os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
                 os.environ.get("ProgramFiles", r"C:\Program Files")):
        base = os.path.join(root, "Brother")
        for pat in ("P-touch Editor*/**/PtouchEditor*.exe", "P-touch Editor*/**/ptedit*.exe",
                    "Ptedit*/**/ptedit*.exe"):
            for exe in glob.glob(os.path.join(base, pat), recursive=True):
                if "update" in os.path.basename(exe).lower():
                    continue
                m = re.search(r"(\d+(?:\.\d+)?)", os.path.basename(os.path.dirname(exe)) + " " + os.path.basename(exe))
                ver = m.group(1) if m else "?"
                found[os.path.normcase(exe)] = (f"P-touch Editor {ver}", exe)
    return sorted(found.values(), key=lambda t: t[0], reverse=True)


# ------------------------------------------------------------------- GUI ----
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"nulabel v{VERSION}")
        self._set_icon()
        self.minsize(720, 520)
        self._restore_window()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.dark = tk.BooleanVar(value=bool(load_settings().get("dark", False)))
        self.pal = PALETTES["light"]
        self.tpl = None
        self.cols = []
        self.last_lbx = None
        self._editor = None
        self._build()
        self._main_tips()
        self._install_wheel()
        self.apply_theme(save=False)
        self.refresh_templates()
        self.refresh_presets()
        if self.tpl:
            self.auto_preset(startup=True)
        self._restore_session()
        self._refresh_rack_list()
        self._undo.clear()
        self._undo_buttons()
        self._session_saved = None
        self.after(20000, self._autosave_tick)
        self.bind_all("<F1>", lambda e: self.show_shortcuts())
        self.bind_all("<Control-h>", lambda e: self.replace_dialog())
        self.bind_all("<Control-r>", lambda e: self.rules_dialog())
        self.after(4000, self._auto_update_check)

    # ---------------------------------------------------------- layout
    def _build(self):
        pad = dict(padx=6, pady=3)
        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")

        r0 = ttk.Frame(top)
        r0.pack(fill="x", pady=(0, 6))
        ttk.Label(r0, text="Template:").pack(side="left")
        self.tpl_var = tk.StringVar()
        self.tpl_cb = ttk.Combobox(r0, textvariable=self.tpl_var, width=34, state="readonly")
        self.tpl_cb.pack(side="left", padx=4)
        self.tpl_cb.bind("<<ComboboxSelected>>", lambda e: self._template_picked())
        ttk.Button(r0, text="Open folder", command=lambda: os.startfile(TEMPLATE_DIR)).pack(side="left", padx=2)
        self.help_btn = ttk.Button(r0, text="?", width=3, command=self._help_menu)
        self.help_btn.pack(side="right", padx=(2, 0))
        ttk.Checkbutton(r0, text="🌙 Dark mode", variable=self.dark,
                        command=self.apply_theme).pack(side="right", padx=4)
        self.tpl_info = ttk.Label(r0, text="", style="Hint.TLabel")
        self.tpl_info.pack(side="left", padx=10)

        r1 = ttk.Frame(top)
        r1.pack(fill="x", pady=(0, 6))
        ttk.Label(r1, text="Preset:").pack(side="left")
        self.preset_var = tk.StringVar()
        self.preset_cb = ttk.Combobox(r1, textvariable=self.preset_var, width=34, state="readonly")
        self.preset_cb.pack(side="left", padx=4)
        self.preset_cb.bind("<<ComboboxSelected>>", lambda e: self.load_preset())
        ttk.Button(r1, text="Save preset…", command=self.save_preset).pack(side="left", padx=2)
        ttk.Button(r1, text="Delete preset", command=self.delete_preset).pack(side="left", padx=2)

        # --- Import bar: where to bring in external files, visible at first glance
        imp = ttk.LabelFrame(top, text="📥 Import your files", padding=(8, 4), style="Import.TLabelframe")
        imp.pack(fill="x", pady=(0, 6))
        ttk.Button(imp, text="📊 Import Excel / CSV…", command=self.import_file,
                   style="Import.TButton").pack(side="left", padx=(0, 6))
        ttk.Button(imp, text="🏷 Add P-touch template (.lbx)…", command=self.add_template,
                   style="Import.TButton").pack(side="left", padx=6)
        ttk.Button(imp, text="📋 Paste from Excel", command=self.paste_rows,
                   style="Import.TButton").pack(side="left", padx=6)
        ttk.Label(imp, style="Hint.TLabel",
                  text="Rows from a spreadsheet  •  your own P-touch label layout  •  cells copied in Excel").pack(
            side="left", padx=10)

        g = ttk.LabelFrame(top, text="Batch settings", padding=6)
        g.pack(fill="x")
        self.v = {
            "racks": tk.StringVar(value="01-04"),
            "rack_prefix": tk.StringVar(value="R"),
            "copies": tk.StringVar(value="2"),
            "order": tk.StringVar(value="rack"),
            "base_name": tk.StringVar(value="Labels"),
            "out_dir": tk.StringVar(value=LABELS_DIR),
        }
        for k in ("racks", "rack_prefix"):
            self.v[k].trace_add("write", lambda *a: self._refresh_rack_list())
        for var in self.v.values():
            var.trace_add("write", lambda *a: self.update_preview())

        ttk.Label(g, text="Racks:").grid(row=0, column=0, sticky="e", **pad)
        ttk.Entry(g, textvariable=self.v["racks"], width=16).grid(row=0, column=1, sticky="w", **pad)
        rf = ttk.Frame(g)
        rf.grid(row=0, column=2, columnspan=2, sticky="w")
        ttk.Label(rf, text="Print:").pack(side="left")
        self.rack_pick = tk.StringVar(value="All racks")
        self.rack_cb = ttk.Combobox(rf, textvariable=self.rack_pick, width=10, state="readonly", values=["All racks"])
        self.rack_cb.pack(side="left", padx=4)
        self.rack_cb.bind("<<ComboboxSelected>>", lambda e: self._rack_changed())
        ttk.Label(rf, text="e.g. 01-04, 12-09, 1,3,7",
                  style="Hint.TLabel").pack(side="left", padx=6)
        ttk.Label(g, text="Rack prefix:").grid(row=0, column=4, sticky="e", **pad)
        ttk.Entry(g, textvariable=self.v["rack_prefix"], width=6).grid(row=0, column=5, sticky="w", **pad)

        ttk.Label(g, text="Copies per label:").grid(row=1, column=0, sticky="e", **pad)
        ttk.Spinbox(g, from_=1, to=50, textvariable=self.v["copies"], width=5).grid(row=1, column=1, sticky="w", **pad)
        self.copies_hint = ttk.Label(g, text="", style="Hint.TLabel")  # text set in load_template
        self.copies_hint.grid(row=1, column=2, sticky="w")
        ttk.Label(g, text="Order:").grid(row=1, column=3, sticky="e", **pad)
        of = ttk.Frame(g)
        of.grid(row=1, column=4, columnspan=2, sticky="w")
        ttk.Radiobutton(of, text="By rack", value="rack", variable=self.v["order"]).pack(side="left")
        ttk.Radiobutton(of, text="By row", value="row", variable=self.v["order"]).pack(side="left", padx=6)

        ttk.Label(g, text="File name:").grid(row=2, column=0, sticky="e", **pad)
        ttk.Entry(g, textvariable=self.v["base_name"], width=34).grid(row=2, column=1, columnspan=2, sticky="w", **pad)
        ttk.Label(g, text="Save to:").grid(row=3, column=0, sticky="e", **pad)
        ttk.Entry(g, textvariable=self.v["out_dir"]).grid(row=3, column=1, columnspan=5, sticky="ew", **pad)
        ttk.Button(g, text="Browse…", command=self.pick_outdir).grid(row=3, column=6, sticky="w", **pad)
        g.columnconfigure(3, weight=1)

        body = ttk.PanedWindow(self, orient="horizontal")
        self.body = body
        body.pack(fill="both", expand=True, padx=8, pady=4)

        left = ttk.LabelFrame(body, text="Labels — one row per label (double-click a cell to edit, tick ☐ to select)", padding=6)
        body.add(left, weight=3)
        sf = ttk.Frame(left)
        sf.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Label(sf, text="🔍 Search:").pack(side="left")
        self.filter_var = tk.StringVar()
        self.filter_ent = ttk.Entry(sf, textvariable=self.filter_var)
        self.filter_ent.pack(side="left", fill="x", expand=True, padx=4)
        self.filter_var.trace_add("write", lambda *a: self._schedule_filter())
        self.filter_ent.bind("<Escape>", lambda e: self.filter_var.set(""))
        ttk.Button(sf, text="✕", width=3, command=lambda: self.filter_var.set("")).pack(side="left")
        self.filter_info = ttk.Label(sf, text="", style="Hint.TLabel")
        self.filter_info.pack(side="left", padx=6)
        self.sel_info = ttk.Label(sf, text="", style="Hint.TLabel")
        self.sel_info.pack(side="right", padx=(6, 0))
        self.all_var = tk.BooleanVar(value=False)
        # a label rather than a Checkbutton so ticked shows ☒ (an X) like the table rows
        self.all_chk = ttk.Label(sf, text=f"{BOX_OFF} Select all", cursor="hand2", font=("Segoe UI", 10))
        self.all_chk.bind("<Button-1>", lambda e: (Tooltip.current and Tooltip.current._leave(), self.toggle_all()))
        self.all_chk.pack(side="right", padx=(10, 0))
        self._order = None        # full row order while a filter hides rows
        self._filter_job = None
        self._sort = None
        self.bind_all("<Control-f>", lambda e: (self.filter_ent.focus_set(), self.filter_ent.select_range(0, "end")))

        self.tree = ttk.Treeview(left, show="headings", selectmode="extended", style="Data.Treeview")
        ysb = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        xsb = ttk.Scrollbar(left, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree.grid(row=1, column=0, sticky="nsew")
        ysb.grid(row=1, column=1, sticky="ns")
        xsb.grid(row=2, column=0, sticky="ew")
        self.tree.bind("<Double-1>", self.edit_cell)
        self.tree.bind("<Delete>", lambda e: self.del_rows())
        self.tree.bind("<Control-v>", lambda e: self.paste_rows())
        self.tree.bind("<Control-d>", lambda e: self.dup_rows())
        # tick-box column (#0): a ticked row is a selected row
        self.tree.configure(show=("tree", "headings"))
        self.tree.column("#0", width=34, minwidth=34, stretch=False, anchor="center")
        self.tree.heading("#0", text=BOX_OFF, anchor="center", command=self.toggle_all)
        self._anchor = None
        self.tree.bind("<Button-1>", self._tree_click, add="+")
        self.tree.bind("<Control-a>", lambda e: self.select_all())
        self.tree.bind("<Control-A>", lambda e: self.select_none())      # Ctrl+Shift+A
        self.tree.bind("<Escape>", lambda e: self.select_none())
        self.tree.bind("<space>", lambda e: self._key_toggle(False))
        self.tree.bind("<Shift-space>", lambda e: self._key_toggle(True))
        self.tree.bind("<Control-Shift-Home>", lambda e: self._select_to_edge(0))
        self.tree.bind("<Control-Shift-End>", lambda e: self._select_to_edge(-1))
        self.tree.bind("<Control-c>", lambda e: self.copy_rows())
        self.tree.bind("<Control-x>", lambda e: self.copy_rows(cut=True))
        self.tree.bind("<F2>", lambda e: self._key_edit())
        self.tree.bind("<Return>", lambda e: self._key_edit())
        self.tree.bind("<Button-3>", self._row_menu)
        left.rowconfigure(1, weight=1)
        left.columnconfigure(0, weight=1)
        self.empty_hint = ttk.Label(self.tree, style="Hint.TLabel", justify="center",
                                    text="No labels yet.\n\nUse  📊 Import Excel / CSV…  or  📋 Paste from Excel  "
                                         "above,\nload a Preset, or click Add below.")

        bf = FlowFrame(left, height=34)
        bf.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        self.undo_btn = bf.add(ttk.Button(bf, text="↶ Undo", command=self.undo, state="disabled"))
        self.redo_btn = bf.add(ttk.Button(bf, text="↷ Redo", command=self.redo, state="disabled"), gap=14)
        for txt, cmd in (("Add", self.add_row), ("Iterate…", self.iterate_dialog), ("Duplicate", self.dup_rows),
                         ("Delete", self.del_rows), ("Up", lambda: self.move(-1)), ("Down", lambda: self.move(1)),
                         ("Fill column…", self.fill_dialog), ("Replace…", self.replace_dialog), ("Rules…", self.rules_dialog),
                         ("Clear", self.clear_rows)):
            bf.add(ttk.Button(bf, text=txt, command=cmd))
        self.outlet_btn = bf.add(ttk.Button(bf, text="Edit by outlet…",
                                            command=lambda: self.outlet_editor()), gap=4)
        self.outlet_btn._hidden = True
        self._btn_flow = bf
        self._undo, self._redo = [], []
        self.bind_all("<Control-z>", lambda e: self._key_undo(self.undo))
        self.bind_all("<Control-y>", lambda e: self._key_undo(self.redo))
        self.bind_all("<Control-Z>", lambda e: self._key_undo(self.redo))  # Ctrl+Shift+Z
        self.tree.bind("<Control-i>", lambda e: self.iterate_dialog())

        right = ttk.LabelFrame(body, text="Preview", padding=6)
        body.add(right, weight=2)
        self.count_lbl = ttk.Label(right, text="", font=("Segoe UI", 10, "bold"))
        self.count_lbl.pack(anchor="w")
        nb = ttk.Notebook(right)
        nb.pack(fill="both", expand=True)
        self.nb = nb

        # --- Label view (rendered like P-touch)
        lv = ttk.Frame(nb)
        nb.add(lv, text="Label view")
        tb = ttk.Frame(lv)
        tb.pack(fill="x", pady=(4, 2))
        ttk.Label(tb, text="Zoom:").pack(side="left")
        self.zoom = tk.StringVar(value="Fit")
        zc = ttk.Combobox(tb, textvariable=self.zoom, width=6, state="readonly",
                          values=["Fit", "50%", "75%", "100%", "150%", "200%", "300%"])
        zc.pack(side="left", padx=4)
        zc.bind("<<ComboboxSelected>>", lambda e: self.render_labels())
        ttk.Label(tb, text="Fit shows every label at once, as big as the view allows.",
                  style="Hint.TLabel").pack(side="left", padx=(10, 2))
        cf = ttk.Frame(lv)
        cf.pack(fill="both", expand=True)
        self.cv = tk.Canvas(cf, background=self.pal["canvas"], highlightthickness=0,
                            yscrollincrement=15, xscrollincrement=15)
        cys = ttk.Scrollbar(cf, orient="vertical", command=self.cv.yview)
        cxs = ttk.Scrollbar(cf, orient="horizontal", command=self.cv.xview)
        self.cv.configure(yscrollcommand=cys.set, xscrollcommand=cxs.set)
        self.cv.grid(row=0, column=0, sticky="nsew")
        cys.grid(row=0, column=1, sticky="ns")
        cxs.grid(row=1, column=0, sticky="ew")
        cf.rowconfigure(0, weight=1)
        cf.columnconfigure(0, weight=1)
        self.cv.bind("<Configure>", lambda e: self._schedule_render())
        self.bind("<Map>", lambda e: self.after(80, self._fix_sash) if e.widget is self else None, add="+")
        self.cv.bind("<Button-1>", self._label_clicked)
        self.tree.bind("<<TreeviewSelect>>", lambda e: (self._sync_checks(), self._highlight_selected()))
        self._render_job = None
        self._label_boxes = []   # (x0, y0, x1, y1, rec_index, row_index)

        # --- List view (text)
        pf = ttk.Frame(nb)
        nb.add(pf, text="List")
        self.prev = ttk.Treeview(pf, show="headings", style="Data.Treeview")
        pys = ttk.Scrollbar(pf, orient="vertical", command=self.prev.yview)
        pxs = ttk.Scrollbar(pf, orient="horizontal", command=self.prev.xview)
        self.prev.configure(yscrollcommand=pys.set, xscrollcommand=pxs.set)
        self.prev.grid(row=0, column=0, sticky="nsew")
        pys.grid(row=0, column=1, sticky="ns")
        pxs.grid(row=1, column=0, sticky="ew")
        pf.rowconfigure(0, weight=1)
        pf.columnconfigure(0, weight=1)
        self.tree_grid = TableGrid(self.tree)
        self.prev_grid = TableGrid(self.prev)

        bot = ttk.Frame(self, padding=8)
        bot.pack(side="bottom", fill="x", before=body)  # always visible, even in a short window
        self.status = ttk.Label(bot, text="")
        self.status.pack(side="left", fill="x", expand=True)
        self.open_menu_btn = ttk.Button(bot, text="▾", width=3, command=self._post_open_menu)
        self.open_menu_btn.pack(side="right")
        self.open_btn = ttk.Button(bot, text="Open in P-touch", command=self.open_last)
        self.open_btn.pack(side="right", padx=(4, 0))
        ttk.Button(bot, text="Save labels as…", command=self.save_labels_as).pack(side="right", padx=4)
        ttk.Button(bot, text="Generate labels", command=self.generate).pack(side="right", padx=4)
        ttk.Button(bot, text="🖨 Print…", command=self.print_dialog).pack(side="right", padx=(4, 12))

    # ---------------------------------------------------------- mouse wheel
    def _install_wheel(self):
        """Windows sends the wheel to the widget with keyboard focus; make it scroll
        whatever is under the mouse instead, in every window of the tool."""
        self._tp_acc = {}
        for cls in ("all", "Treeview", "Canvas", "Listbox", "Text", "TCombobox", "TSpinbox", "Spinbox"):
            self.bind_class(cls, "<MouseWheel>", lambda e: self._on_wheel(e, False))
            self.bind_class(cls, "<Shift-MouseWheel>", lambda e: self._on_wheel(e, True))
            try:  # Tk 9: laptop touchpads send TouchpadScroll, not MouseWheel
                self.bind_class(cls, "<TouchpadScroll>", self._on_touchpad)
            except tk.TclError:
                pass

    def _scroll_target(self, e):
        try:
            w = self.winfo_containing(e.x_root, e.y_root)
        except (KeyError, tk.TclError):
            return None
        while w is not None:
            if isinstance(w, (ttk.Treeview, tk.Canvas, tk.Listbox, tk.Text)):
                return w
            w = w.master
        return None

    def _on_touchpad(self, e):
        """Two-finger touchpad scrolling: add up the finger movement and scroll smoothly
        (about one row / 15 px of movement), whatever the pointer is over."""
        w = self._scroll_target(e)
        if w is None:
            return "break"
        try:
            dx, dy = (int(v) for v in self.tk.splitlist(self.tk.call("::tk::PreciseScrollDeltas", e.delta)))
        except (tk.TclError, ValueError):
            return "break"
        page = getattr(w, "_wheel_page", None)
        step = 60 if page else 15
        ax, ay = self._tp_acc.get(str(w), (0, 0))
        ax, ay = ax - dx, ay - dy
        ux, uy = int(ax / step), int(ay / step)
        if page:
            if uy:
                page(1 if uy > 0 else -1)
            self._tp_acc[str(w)] = (0, ay - uy * step)
            return "break"
        try:
            if uy:
                w.yview_scroll(uy, "units")
            if ux:
                w.xview_scroll(ux, "units")
        except tk.TclError:
            pass
        self._tp_acc[str(w)] = (ax - ux * step, ay - uy * step)
        return "break"

    def _on_wheel(self, e, horizontal):
        try:
            w = self.winfo_containing(e.x_root, e.y_root)
        except (KeyError, tk.TclError):  # pointer over a combobox drop-down etc.
            w = None
        if w is None:
            return "break"
        steps = -1 if e.delta > 0 else 1
        if getattr(w, "_wheel_page", None):
            if not horizontal:
                w._wheel_page(steps)
            return "break"
        if abs(e.delta) >= 240:
            steps *= abs(e.delta) // 120
        if isinstance(w, ttk.Spinbox) or w.winfo_class() in ("TSpinbox", "Spinbox"):
            if str(w.cget("state")) != "disabled":  # wheel over a number box steps the number
                w.event_generate("<<Increment>>" if steps < 0 else "<<Decrement>>")
            return "break"
        if w.winfo_class() == "TCombobox":
            return "break"  # never change a drop-down's value by accident
        if w.winfo_class() == "Canvas":
            steps *= 4  # canvases scroll in 15 px units
        over = w
        while w is not None:
            if isinstance(w, (ttk.Treeview, tk.Canvas, tk.Listbox, tk.Text)):
                if isinstance(w, tk.Canvas) and w is not over and str(w.cget("yscrollincrement")) not in ("", "0"):
                    steps *= 4  # over a box inside a scrolling form: same speed as over the form itself
                try:
                    (w.xview_scroll if horizontal else w.yview_scroll)(steps, "units")
                except tk.TclError:
                    pass
                return "break"
            w = w.master
        return "break"

    # ---------------------------------------------------------- theme
    def _toplevel(self, maximizable=False):
        """Dialog window: themed, in front of the main window, keyboard focus inside.
        maximizable=True keeps the normal Minimize/Maximize buttons (a 'transient'
        window on Windows only gets the X)."""
        win = tk.Toplevel(self)
        win.withdraw()
        win.configure(background=self.pal["bg"])
        if not maximizable:
            win.transient(self)
        if self.dark.get():
            win.update_idletasks()
            set_dark_titlebar(win, True, repaint=False)  # set before it is shown: no flicker, no lost focus
        win.deiconify()
        win.lift()
        return win

    def apply_theme(self, save=True):
        dark = self.dark.get()
        self.pal = p = PALETTES["dark" if dark else "light"]
        st = ttk.Style(self)
        if dark:
            st.theme_use("clam")
            bg, fg, field, border = p["bg"], p["fg"], p["field"], p["border"]
            st.configure(".", background=bg, foreground=fg, fieldbackground=field, bordercolor=border,
                         darkcolor=bg, lightcolor=bg, troughcolor=p["panel"], focuscolor=p["select"],
                         selectbackground=p["select"], selectforeground=p["selectfg"],
                         insertcolor=fg, arrowcolor=fg, indicatorcolor=field)
            st.map(".", foreground=[("disabled", p["disabled"])], background=[("disabled", bg)])
            st.configure("TButton", background=p["button"], bordercolor=border, padding=(8, 3))
            st.map("TButton", background=[("disabled", bg), ("pressed", p["select"]), ("active", p["active"])],
                   foreground=[("disabled", p["disabled"])])
            for w in ("TEntry", "TSpinbox", "TCombobox"):
                st.configure(w, fieldbackground=field, foreground=fg, background=p["button"],
                             insertcolor=fg, bordercolor=border, arrowcolor=fg)
                st.map(w, fieldbackground=[("readonly", field), ("disabled", bg)],
                       foreground=[("readonly", fg), ("disabled", p["disabled"])],
                       background=[("active", p["active"]), ("readonly", p["button"])],
                       selectbackground=[("readonly", p["select"])],
                       selectforeground=[("readonly", p["selectfg"])])
            st.configure("Treeview", background=field, fieldbackground=field, foreground=fg, bordercolor=border)
            st.map("Treeview", background=[("selected", p["select"])], foreground=[("selected", p["selectfg"])])
            st.configure("Treeview.Heading", background=p["heading"], foreground=fg, bordercolor=border)
            st.map("Treeview.Heading", background=[("active", p["active"])])
            st.configure("TNotebook", background=bg, bordercolor=border)
            st.configure("TNotebook.Tab", background=p["panel"], foreground=p["hint"], bordercolor=border, padding=(8, 2))
            st.map("TNotebook.Tab", background=[("selected", bg)], foreground=[("selected", fg)])
            st.configure("TLabelframe", background=bg, bordercolor=border)
            st.configure("TLabelframe.Label", background=bg, foreground=fg)
            for w in ("TCheckbutton", "TRadiobutton"):
                st.configure(w, background=bg, foreground=fg, indicatorbackground=field, indicatorforeground=fg)
                st.map(w, background=[("active", bg)], indicatorbackground=[("selected", p["select"]), ("active", p["active"])])
            for w in ("Vertical.TScrollbar", "Horizontal.TScrollbar"):
                st.configure(w, background=p["button"], troughcolor=bg, bordercolor=border, arrowcolor=fg)
                st.map(w, background=[("active", p["active"])])
            st.configure("TPanedwindow", background=bg)
            st.configure("Sash", background=p["border"], sashthickness=6)
        else:
            try:
                st.theme_use("vista")
            except tk.TclError:
                st.theme_use("clam")
        st.configure("Hint.TLabel", foreground=p["hint"])
        st.configure("Ok.TLabel", foreground=p["ok"])
        st.configure("Err.TLabel", foreground=p["err"])
        if dark:
            st.configure("TLabel", foreground=p["fg"])
        # plain Tk parts
        self.configure(background=p["bg"])
        self.option_add("*Toplevel.background", p["bg"])
        for opt, val in (("background", p["field"]), ("foreground", p["fg"]),
                         ("selectBackground", p["select"]), ("selectForeground", p["selectfg"])):
            self.option_add(f"*TCombobox*Listbox.{opt}", val)
        for cb in (self.tpl_cb, self.preset_cb, getattr(self, "rack_cb", None)):
            if cb is None:
                continue
            try:  # recolour drop-down lists that were already opened
                pop = self.tk.eval(f"ttk::combobox::PopdownWindow {cb}")
                self.tk.call(f"{pop}.f.l", "configure", "-background", p["field"], "-foreground", p["fg"],
                             "-selectbackground", p["select"], "-selectforeground", p["selectfg"])
            except tk.TclError:
                pass
        # import bar stands out a little
        st.configure("Import.TButton", font=("Segoe UI", 10, "bold"), padding=(10, 4))
        st.configure("Import.TLabelframe.Label", font=("Segoe UI", 10, "bold"),
                     foreground="#6fb0ff" if dark else "#1a5fb4")
        Tooltip.colors = ({"bg": "#2b2c2f", "fg": "#e8eaed", "border": "#5f6368"} if dark else
                          {"bg": "#ffffff", "fg": "#1f2328", "border": "#8c959f"})
        # table look (both themes): bigger rows, bold headings, stripes, grid lines
        st.configure("Data.Treeview", rowheight=24, font=("Segoe UI", 10))
        st.configure("Data.Treeview.Heading", font=("Segoe UI", 10, "bold"))
        if dark:
            st.configure("Data.Treeview", background=p["field"], fieldbackground=p["field"], foreground=p["fg"])
            st.configure("Data.Treeview.Heading", background=p["heading"], foreground=p["fg"])
        st.map("Data.Treeview", background=[("selected", p["select"])], foreground=[("selected", p["selectfg"])])
        stripe = "#26272b" if dark else "#f1f5fa"
        self._table_colors = {"stripe": stripe, "muted": "#8a8f98" if dark else "#8a8f98",
                              "dup": "#ffb74d" if dark else "#d35400", "ph": "#7fb3ff" if dark else "#1a5fb4",
                              "grid": "#3c3f45" if dark else "#d5dbe3"}
        for tree in (getattr(self, "tree", None), getattr(self, "prev", None)):
            if tree is None:
                continue
            tree.tag_configure("stripe", background=stripe)
            tree.tag_configure("muted", foreground=self._table_colors["muted"], font=("Segoe UI", 10, "italic"))
            tree.tag_configure("dup", foreground=self._table_colors["dup"], font=("Segoe UI", 10, "bold"))
        for g in (getattr(self, "tree_grid", None), getattr(self, "prev_grid", None)):
            if g:
                g.set_color(self._table_colors["grid"])
        if hasattr(self, "tree"):
            self._style_rows()
        if hasattr(self, "cv"):
            self.cv.configure(background=p["canvas"])
            self._schedule_render()
        if dark or save:
            set_dark_titlebar(self, dark)
        if save:
            save_settings(dark=dark)

    def say(self, text, ok=True):
        self.status.config(text=text, style="Ok.TLabel" if ok else "Err.TLabel")

    # ---------------------------------------------------------- templates
    def refresh_templates(self, select=None):
        names = [os.path.splitext(n)[0] for n in list_templates()]
        self.tpl_cb["values"] = names
        pick = select or (self.tpl.name if self.tpl else None) or ("cat6wrap" if "cat6wrap" in names else (names[0] if names else ""))
        if pick:
            self.tpl_var.set(pick)
            self.load_template(pick, keep_rows=False)
        else:
            self.say("No templates found. Use '🏷 Add P-touch template (.lbx)…' in the Import bar.", ok=False)

    def load_template(self, name, keep_rows=True):
        path = os.path.join(TEMPLATE_DIR, name + ".lbx")
        try:
            tpl = Template(path)
        except Exception as ex:  # noqa: BLE001
            messagebox.showerror("Template", f"Could not read {name}.lbx:\n{ex}")
            return
        old_rows = self.rows() if keep_rows and self.tpl else []
        self.tpl = tpl
        try:
            self.renderer = LabelRenderer(tpl.xml)
        except Exception:  # noqa: BLE001 - preview is best effort
            self.renderer = None
        self.copies_hint.config(text=copies_hint(name, tpl.fields))
        self.cols = tpl.fields + [NOTE]
        self.tree.delete(*self.all_iids())
        self._order = None
        self._sort = None
        for tree, cols in ((self.tree, self.cols), (self.prev, tpl.fields + ["Copy"])):
            tree.delete(*tree.get_children())
            tree["columns"] = cols
            for c in cols:
                tree.heading(c, text=c + (" (not printed)" if c == NOTE else ""), anchor="center",
                             command=(lambda c=c: self.sort_by(c)) if tree is self.tree else "")
                if c == NOTE:  # free text: wide by default, takes any spare room
                    tree.column(c, width=340, minwidth=120, anchor="w", stretch=True)
                else:
                    tree.column(c, width=60 if c == "Copy" else max(90, min(180, len(c) * 9 + 30)),
                                anchor="center", stretch=len(cols) <= 6)
        # keep rows whose fields still exist
        self.set_rows([r for r in old_rows if any(r.get(f) for f in tpl.fields)])
        self.after(50, self._fix_sash)
        if hasattr(self, "outlet_btn"):  # labels made of repeating groups (PDU banks) get the outlet editor
            self.outlet_btn._hidden = field_groups(tpl.fields) is None
            self._btn_flow.reflow()
        if not tpl.has_db or not tpl.fields:
            self.tpl_info.config(text="⚠ Not linked to a database — can't batch. "
                                      "Link it in P-touch: File > Database > Connect.", style="Err.TLabel")
        else:
            self.tpl_info.config(text=f"{tpl.info}  •  {len(tpl.fields)} field(s)"
                                      + ("" if tpl.has_header else "  •  no header row"), style="Hint.TLabel")
        if self.v["base_name"].get() in ("", "Labels") or not keep_rows:
            self.v["base_name"].set(name + "_batch")
        self.update_preview()

    def add_template(self):
        paths = filedialog.askopenfilenames(title="Add P-touch templates",
                                            filetypes=[("P-touch label", "*.lbx")])
        last = None
        for p in paths:
            dst = os.path.join(TEMPLATE_DIR, os.path.basename(p))
            if os.path.abspath(p) != os.path.abspath(dst):
                if os.path.exists(dst) and not messagebox.askyesno(
                        "Replace?", f"{os.path.basename(p)} is already in the template folder. Replace it?"):
                    continue
                shutil.copy2(p, dst)
            last = os.path.splitext(os.path.basename(p))[0]
        if last:
            self.refresh_templates(select=last)
            self.say(f"Added template '{last}'.")

    # ---------------------------------------------------------- rows
    def rows(self):
        out = []
        for iid in self.all_iids():
            vals = self.tree.item(iid, "values")
            row = {c: str(vals[i]) if i < len(vals) else "" for i, c in enumerate(self.cols)}
            if any(row[c].strip() for c in self.cols if c != NOTE):
                out.append(row)
        return out

    def set_rows(self, rows):
        self.tree.delete(*self.all_iids())
        self._order = None
        for r in rows:
            self.tree.insert("", "end", values=[r.get(c, "") for c in self.cols])
        self.apply_filter()
        self.update_preview()

    def add_row(self):
        """New empty row below the selected row (at the end when nothing is selected)."""
        self._push()
        sel = self.tree.selection()
        pos = max(self.tree.index(i) for i in sel) + 1 if sel else "end"
        iid = self.tree.insert("", pos, values=[""] * len(self.cols))
        self.tree.selection_set(iid)
        self.tree.see(iid)
        self.after(50, lambda: self.tree.exists(iid) and self._open_editor(iid, "#1"))

    def dup_rows(self):
        sel = self.tree.selection()
        if sel:
            self._push()
        for iid in sel:
            idx = self.tree.index(iid)
            self.tree.insert("", idx + len(sel), values=self.tree.item(iid, "values"))
        self.update_preview()

    def copy_rows(self, cut=False):
        """Copy the selected rows (all shown rows if none) as tab-separated text: pastes into
        Excel, and back into this table with Ctrl+V."""
        iids = [i for i in self.tree.get_children() if i in set(self.tree.selection())] or list(self.tree.get_children())
        if not iids:
            return "break"
        lines = ["\t".join(str(v) for v in (list(self.tree.item(i, "values")) + [""] * len(self.cols))[:len(self.cols)])
                 for i in iids]
        self.clipboard_clear()
        self.clipboard_append("\n".join(lines))
        if cut and self.tree.selection():
            self.del_rows()
        self.say(f"{'Cut' if cut else 'Copied'} {len(iids)} row(s) — paste into Excel or back here with Ctrl+V.")
        return "break"

    def _key_edit(self):
        iid = self.tree.focus() or (self.tree.selection() or [""])[0]
        if iid and iid in self.tree.get_children():
            self._open_editor(iid, "#1")
        return "break"

    def _row_menu(self, e):
        """Right-click menu for the row(s) under the mouse."""
        iid = self.tree.identify_row(e.y)
        col = self.tree.identify_column(e.x)
        if iid and iid not in self.tree.selection():
            self.tree.selection_set(iid)
            self._anchor = iid
        if iid:
            self.tree.focus(iid)
        self.tree.focus_set()
        n = len(self.tree.selection())
        p = self.pal
        m = tk.Menu(self, tearoff=0, background=p["field"], foreground=p["fg"],
                    activebackground=p["select"], activeforeground=p["selectfg"])
        rows = "row" if n == 1 else f"{n} rows"
        if iid and col not in ("", "#0"):
            ci = int(col[1:]) - 1
            vals = self.tree.item(iid, "values")
            val = str(vals[ci]) if ci < len(vals) else ""
            m.add_command(label="Edit this cell", accelerator="F2", command=lambda: self._open_editor(iid, col))
            if val:
                short = val if len(val) <= 24 else val[:23] + "…"
                same = [k for k in self.tree.get_children()
                        if ci < len(self.tree.item(k, "values")) and str(self.tree.item(k, "values")[ci]) == val]
                m.add_command(label=f"Select all rows with '{short}'  ({len(same)})", accelerator="Alt+click",
                              command=lambda: self.tree.selection_set(same))
            m.add_separator()
        m.add_command(label="Add row below" if iid else "Add row", command=self.add_row)
        if n:
            m.add_command(label=f"Duplicate {rows}", accelerator="Ctrl+D", command=self.dup_rows)
            m.add_command(label="Iterate (continue the series)…", accelerator="Ctrl+I", command=self.iterate_dialog)
            m.add_command(label="Fill column…", command=self.fill_dialog)
        m.add_command(label="Find and replace…", accelerator="Ctrl+H", command=self.replace_dialog)
        m.add_command(label="Rules (change many labels)…", accelerator="Ctrl+R", command=self.rules_dialog)
        m.add_separator()
        if n:
            m.add_command(label=f"Copy {rows}", accelerator="Ctrl+C", command=self.copy_rows)
            m.add_command(label=f"Cut {rows}", accelerator="Ctrl+X", command=lambda: self.copy_rows(cut=True))
        m.add_command(label="Paste rows", accelerator="Ctrl+V", command=self.paste_rows)
        if n:
            m.add_separator()
            m.add_command(label=f"Print only {'this row' if n == 1 else 'these ' + rows}…",
                          command=lambda: self.print_dialog(only_selected=True))
            m.add_command(label=f"Delete {rows}", accelerator="Del", command=self.del_rows)
        try:
            m.tk_popup(e.x_root, e.y_root)
        finally:
            m.grab_release()
        return "break"

    def replace_dialog(self):
        """Find and replace text in the table (e.g. SW1 -> SW2, U01 -> U05)."""
        if not self.tpl:
            return "break"
        win = self._toplevel()
        win.title("Find and replace")
        win.grab_set()
        pad = dict(padx=8, pady=4)
        find, repl = tk.StringVar(), tk.StringVar()
        col = tk.StringVar(value="All columns")
        scope = tk.StringVar(value="sel" if len(self.tree.selection()) > 1 else "all")
        case = tk.BooleanVar(value=False)
        ttk.Label(win, text="Find:").grid(row=0, column=0, sticky="e", **pad)
        fe = ttk.Entry(win, textvariable=find, width=30)
        fe.grid(row=0, column=1, sticky="w", **pad)
        ttk.Label(win, text="Replace with:").grid(row=1, column=0, sticky="e", **pad)
        ttk.Entry(win, textvariable=repl, width=30).grid(row=1, column=1, sticky="w", **pad)
        ttk.Label(win, text="In column:").grid(row=2, column=0, sticky="e", **pad)
        ttk.Combobox(win, textvariable=col, values=["All columns"] + self.cols, state="readonly", width=24).grid(
            row=2, column=1, sticky="w", **pad)
        sf = ttk.Frame(win)
        sf.grid(row=3, column=0, columnspan=2, sticky="w", **pad)
        ttk.Radiobutton(sf, text=f"Selected rows ({len(self.tree.selection())})", value="sel", variable=scope).pack(
            side="left")
        ttk.Radiobutton(sf, text="All shown rows", value="all", variable=scope).pack(side="left", padx=10)
        ttk.Checkbutton(win, text="Match case", variable=case).grid(row=4, column=1, sticky="w", **pad)
        info = ttk.Label(win, text="", style="Hint.TLabel")
        info.grid(row=5, column=0, columnspan=2, sticky="w", padx=8)

        def plan():
            f = find.get()
            if not f:
                return []
            rx = re.compile(re.escape(f), 0 if case.get() else re.I)
            cis = range(len(self.cols)) if col.get() == "All columns" else [self.cols.index(col.get())]
            rows = list(self.tree.selection()) if scope.get() == "sel" else list(self.tree.get_children())
            out = []
            for iid in rows:
                vals = [str(v) for v in (list(self.tree.item(iid, "values")) + [""] * len(self.cols))[:len(self.cols)]]
                new = list(vals)
                for ci in cis:
                    new[ci] = rx.sub(lambda m: repl.get(), vals[ci])
                if new != vals:
                    out.append((iid, new))
            return out

        def count(*_):
            info.config(text=f"{len(plan())} row(s) will change." if find.get() else "")

        def ok(*_):
            changes = plan()
            if not changes:
                info.config(text="Nothing found to replace.")
                return
            self._push()
            for iid, new in changes:
                self.tree.item(iid, values=new)
            win.destroy()
            self.update_preview()
            self.say(f"Replaced '{find.get()}' with '{repl.get()}' in {len(changes)} row(s). Ctrl+Z to undo.")

        for v in (find, repl, col, scope, case):
            v.trace_add("write", count)
        bf = ttk.Frame(win)
        bf.grid(row=6, column=0, columnspan=2, pady=8)
        ttk.Button(bf, text="Replace all", command=ok).pack(side="left", padx=4)
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="left", padx=4)
        win.bind("<Return>", ok)
        win.bind("<Escape>", lambda e: win.destroy())
        win.after(60, fe.focus_set)
        return "break"

    def rules_dialog(self):
        """ReNamer-style batch edit: a list of rules (top to bottom) and a live before/after preview."""
        if not self.tpl:
            return "break"
        if getattr(self, "_rules_win", None) and self._rules_win.winfo_exists():
            self._rules_win.lift()
            return "break"
        win = self._toplevel(maximizable=True)
        self._rules_win = win
        win.title("Rules – change many labels at once")
        win.grab_set()
        p = self.pal
        cfg = load_settings()
        sets = dict(cfg.get("rule_sets") or {})
        rules = [dict(r) for r in (cfg.get("rules_last") or []) if r.get("type") in RULE_SPECS] or [new_rule()]
        cur = {"i": 0, "building": False}
        pad = dict(padx=8, pady=4)
        win.columnconfigure(0, weight=1)
        win.rowconfigure(2, weight=1)

        # ---- top: rule set + what to change
        top = ttk.Frame(win)
        top.grid(row=0, column=0, sticky="ew", **pad)
        ttk.Label(top, text="Rule set:").pack(side="left")
        set_var = tk.StringVar()
        set_cb = ttk.Combobox(top, textvariable=set_var, values=sorted(sets), state="readonly", width=24)
        set_cb.pack(side="left", padx=4)
        col_var = tk.StringVar(value=cfg.get("rules_col") if cfg.get("rules_col") in self.cols else self.cols[0])
        nsel = len(self.tree.selection())
        scope = tk.StringVar(value="sel" if nsel > 1 else "all")
        tf = ttk.Frame(win)
        tf.grid(row=1, column=0, sticky="ew", **pad)
        ttk.Label(tf, text="Change column:").pack(side="left")
        ttk.Combobox(tf, textvariable=col_var, values=["All columns"] + self.cols, state="readonly",
                     width=22).pack(side="left", padx=4)
        ttk.Radiobutton(tf, text=f"Selected rows ({nsel})", value="sel", variable=scope).pack(side="left",
                                                                                            padx=(12, 0))
        ttk.Radiobutton(tf, text="All shown rows", value="all", variable=scope).pack(side="left", padx=8)

        body = ttk.PanedWindow(win, orient="vertical")
        body.grid(row=2, column=0, sticky="nsew", **pad)
        upper = ttk.Frame(body)
        body.add(upper, weight=1)
        upper.columnconfigure(0, weight=3)
        upper.columnconfigure(1, weight=2)
        upper.rowconfigure(0, weight=1)

        # ---- rule list
        lf = ttk.LabelFrame(upper, text="Rules (run top to bottom)", padding=6)
        lf.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        lf.columnconfigure(0, weight=1)
        lf.rowconfigure(0, weight=1)
        rl = ttk.Treeview(lf, columns=("n", "rule"), show="tree headings", height=7, selectmode="browse")
        rl.heading("#0", text="On")
        rl.column("#0", width=44, stretch=False, anchor="center")
        rl.heading("n", text="#")
        rl.column("n", width=30, stretch=False, anchor="center")
        rl.heading("rule", text="Rule")
        rl.column("rule", width=380)
        rl.tag_configure("off", foreground=p["hint"])
        rl.grid(row=0, column=0, sticky="nsew")
        rsb = ttk.Scrollbar(lf, orient="vertical", command=rl.yview)
        rsb.grid(row=0, column=1, sticky="ns")
        rl.configure(yscrollcommand=rsb.set)
        rb = ttk.Frame(lf)
        rb.grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 0))

        # ---- rule settings
        ef = ttk.LabelFrame(upper, text="Rule settings", padding=6)
        ef.grid(row=0, column=1, sticky="nsew")
        ef.columnconfigure(1, weight=1)
        kind_var = tk.StringVar()
        ttk.Label(ef, text="Rule:").grid(row=0, column=0, sticky="e", padx=4, pady=3)
        kind_cb = ttk.Combobox(ef, textvariable=kind_var, values=list(RULE_SPECS), state="readonly", width=16)
        kind_cb.grid(row=0, column=1, sticky="w", padx=4, pady=3)
        form = ttk.Frame(ef)
        form.grid(row=1, column=0, columnspan=2, sticky="nsew")
        form.columnconfigure(1, weight=1)
        hint = ttk.Label(ef, text="", style="Hint.TLabel", wraplength=330, justify="left")
        hint.grid(row=2, column=0, columnspan=2, sticky="w", padx=4, pady=(6, 0))
        widgets = {}

        # ---- preview
        pf = ttk.LabelFrame(body, text="Preview", padding=6)
        body.add(pf, weight=2)
        pf.columnconfigure(0, weight=1)
        pf.rowconfigure(1, weight=1)
        only = tk.BooleanVar(value=False)
        ph = ttk.Frame(pf)
        ph.grid(row=0, column=0, columnspan=2, sticky="ew")
        info = ttk.Label(ph, text="", font=("Segoe UI", 9, "bold"))
        info.pack(side="left")
        ttk.Checkbutton(ph, text="Show only changes", variable=only).pack(side="right")
        pv = ttk.Treeview(pf, columns=("row", "col", "now", "new"), show="headings", height=10)
        for c, txt, w, st in (("row", "#", 44, False), ("col", "Column", 140, False),
                              ("now", "Now", 260, True), ("new", "After the rules", 260, True)):
            pv.heading(c, text=txt)
            pv.column(c, width=w, stretch=st, anchor="center" if c == "row" else "w")
        pv.tag_configure("chg", foreground="#6cb6ff" if self.dark.get() else p["select"])
        pv.tag_configure("same", foreground=p["hint"])
        pv.grid(row=1, column=0, sticky="nsew")
        psb = ttk.Scrollbar(pf, orient="vertical", command=pv.yview)
        psb.grid(row=1, column=1, sticky="ns")
        pv.configure(yscrollcommand=psb.set)

        bf = ttk.Frame(win)
        bf.grid(row=3, column=0, sticky="e", **pad)
        apply_btn = ttk.Button(bf, text="Apply")
        apply_btn.pack(side="left", padx=4)
        ttk.Button(bf, text="Cancel", command=lambda: close()).pack(side="left", padx=4)

        def targets():
            return list(range(len(self.cols))) if col_var.get() == "All columns" else [self.cols.index(col_var.get())]

        def rows_in_scope():
            iids = list(self.tree.selection()) if scope.get() == "sel" else list(self.tree.get_children())
            order = {k: n for n, k in enumerate(self.tree.get_children())}
            iids.sort(key=lambda k: order.get(k, 0))
            return iids

        def compute():
            iids = rows_in_scope()
            old = [[str(v) for v in (list(self.tree.item(k, "values")) + [""] * len(self.cols))[:len(self.cols)]]
                   for k in iids]
            return iids, old, apply_rules(rules, old, self.cols, targets())

        def refresh(*_):
            pv.delete(*pv.get_children())
            try:
                iids, old, new = compute()
            except ValueError as e:
                info.config(text=f"⚠ {e}", foreground=p["err"] if "err" in p else "red")
                apply_btn.config(state="disabled")
                return
            info.config(foreground=p["fg"])
            order = {k: n for n, k in enumerate(self.tree.get_children())}
            n_chg = 0
            tg = targets()
            for k, a, b in zip(iids, old, new):
                rowno = order.get(k, 0) + 1
                changed = a != b
                n_chg += changed
                for ci in tg:
                    if a[ci] != b[ci]:
                        pv.insert("", "end", values=(rowno, self.cols[ci], a[ci], b[ci]), tags=("chg",))
                    elif not only.get() and (a[ci] or len(tg) == 1):
                        pv.insert("", "end", values=(rowno, self.cols[ci], a[ci], b[ci]), tags=("same",))
            info.config(text=f"{n_chg} of {len(iids)} row(s) will change." if iids else
                        "No rows to change - select rows or choose All shown rows.")
            apply_btn.config(state="normal" if n_chg else "disabled")

        def fill_list():
            rl.delete(*rl.get_children())
            for n, r in enumerate(rules):
                rl.insert("", "end", iid=str(n), text=BOX_ON if r.get("on", True) else BOX_OFF,
                          values=(n + 1, rule_text(r)), tags=() if r.get("on", True) else ("off",))
            if rules:
                cur["i"] = min(cur["i"], len(rules) - 1)
                rl.selection_set(str(cur["i"]))
                rl.see(str(cur["i"]))

        def update_row():
            i = cur["i"]
            if 0 <= i < len(rules) and rl.exists(str(i)):
                rl.item(str(i), values=(i + 1, rule_text(rules[i])))

        def enable_fields():
            r = rules[cur["i"]]
            for key, _l, _k, _d, _c, when in RULE_SPECS[r["type"]]:
                on = when is None or when(r)
                for w in widgets[key]:
                    try:
                        w.configure(state=("readonly" if isinstance(w, ttk.Combobox) else "normal") if on
                                    else "disabled")
                    except tk.TclError:
                        pass

        def build_form():
            cur["building"] = True
            for w in form.winfo_children():
                w.destroy()
            widgets.clear()
            if not rules:
                kind_var.set("")
                hint.config(text="Add a rule to start.")
                cur["building"] = False
                return
            r = rules[cur["i"]]
            kind_var.set(r["type"])
            hint.config(text=RULE_HINTS.get(r["type"], ""))
            for row_n, (key, label, kind, default, choices, _w) in enumerate(RULE_SPECS[r["type"]]):
                def setter(v, key=key):
                    if cur["building"]:
                        return
                    rules[cur["i"]][key] = v
                    update_row()
                    enable_fields()
                    refresh()
                if kind == "bool":
                    bv = tk.BooleanVar(value=bool(r.get(key, default)))
                    cb = ttk.Checkbutton(form, text=label, variable=bv)
                    cb.grid(row=row_n, column=0, columnspan=2, sticky="w", padx=4, pady=2)
                    bv.trace_add("write", lambda *_, bv=bv, st=setter: st(bv.get()))
                    widgets[key] = [cb]
                    cb._var = bv
                    continue
                lab = ttk.Label(form, text=label + ":")
                lab.grid(row=row_n, column=0, sticky="ne" if kind == "lines" else "e", padx=4, pady=2)
                if kind == "lines":
                    tx = tk.Text(form, height=6, width=30, wrap="none", background=p["field"], foreground=p["fg"],
                                 insertbackground=p["fg"], relief="solid", borderwidth=1, font=("Segoe UI", 10))
                    tx.insert("1.0", str(r.get(key, default)))
                    tx.grid(row=row_n, column=1, sticky="ew", padx=4, pady=2)
                    tx.bind("<<Modified>>", lambda e, tx=tx, st=setter: (tx.edit_modified(False),
                                                                         st(tx.get("1.0", "end-1c"))))
                    tx.edit_modified(False)
                    widgets[key] = [tx, lab]
                    continue
                sv = tk.StringVar(value=str(r.get(key, default)))
                if kind in ("choice", "column"):
                    vals = (["(never)"] + self.cols) if kind == "column" else choices
                    if kind == "column" and not sv.get():
                        sv.set("(never)")
                    w = ttk.Combobox(form, textvariable=sv, values=vals, state="readonly", width=24)
                    sv.trace_add("write", lambda *_, sv=sv, st=setter, kind=kind:
                                 st("" if kind == "column" and sv.get() == "(never)" else sv.get()))
                elif kind == "int":
                    w = ttk.Spinbox(form, from_=-9999, to=9999, textvariable=sv, width=8)
                    sv.trace_add("write", lambda *_, sv=sv, st=setter: st(sv.get()))
                else:
                    w = ttk.Entry(form, textvariable=sv, width=28)
                    sv.trace_add("write", lambda *_, sv=sv, st=setter: st(sv.get()))
                w.grid(row=row_n, column=1, sticky="w" if kind in ("int", "choice", "column") else "ew",
                       padx=4, pady=2)
                w._var = sv
                widgets[key] = [w, lab]
            cur["building"] = False
            enable_fields()
            win.after_idle(fit_sash)
            first = next((ws[0] for k, ws in widgets.items() if isinstance(ws[0], (ttk.Entry, tk.Text))
                          and not isinstance(ws[0], ttk.Spinbox)), None)
            if first is not None:
                first.focus_set()

        def fit_sash():
            """Give the rule settings room for all their boxes (Serialize has nine)."""
            try:
                win.update_idletasks()
                need = ef.winfo_reqheight() + 4
                if body.sashpos(0) < need:
                    body.sashpos(0, need)
            except tk.TclError:
                pass

        def on_pick(_e=None):
            sel = rl.selection()
            if sel and int(sel[0]) != cur["i"]:
                cur["i"] = int(sel[0])
                build_form()

        def on_click(e):
            iid = rl.identify_row(e.y)
            if iid and rl.identify_column(e.x) == "#0":
                r = rules[int(iid)]
                r["on"] = not r.get("on", True)
                rl.item(iid, text=BOX_ON if r["on"] else BOX_OFF, tags=() if r["on"] else ("off",))
                refresh()

        def on_kind(*_):
            if cur["building"] or not rules or kind_var.get() == rules[cur["i"]]["type"]:
                return
            nr = new_rule(kind_var.get())
            nr["on"] = rules[cur["i"]].get("on", True)
            rules[cur["i"]] = nr
            update_row()
            build_form()
            refresh()

        def add():
            rules.insert(cur["i"] + 1 if rules else 0, new_rule(kind_var.get() or "Replace"))
            cur["i"] = cur["i"] + 1 if len(rules) > 1 else 0
            fill_list()
            build_form()
            refresh()

        def remove():
            if rules:
                del rules[cur["i"]]
                cur["i"] = max(0, cur["i"] - 1)
                fill_list()
                build_form()
                refresh()

        def move(d):
            i = cur["i"]
            j = i + d
            if rules and 0 <= j < len(rules):
                rules[i], rules[j] = rules[j], rules[i]
                cur["i"] = j
                fill_list()
                refresh()

        def dup():
            if rules:
                rules.insert(cur["i"] + 1, dict(rules[cur["i"]]))
                cur["i"] += 1
                fill_list()
                build_form()
                refresh()

        for txt, cmd in (("+ Add", add), ("Duplicate", dup), ("Remove", remove), ("↑", lambda: move(-1)),
                         ("↓", lambda: move(1))):
            ttk.Button(rb, text=txt, command=cmd, width=len(txt) + 3 if len(txt) > 2 else 3).pack(side="left",
                                                                                                padx=(0, 4))

        def save_set():
            name = simpledialog.askstring("Save rule set", "Name for this rule set:", parent=win,
                                          initialvalue=set_var.get())
            if not name or not name.strip():
                return
            name = name.strip()
            sets[name] = [dict(r) for r in rules]
            save_settings(rule_sets=sets)
            set_cb.config(values=sorted(sets))
            set_var.set(name)
            self.say(f"Saved rule set '{name}'.")

        def load_set(*_):
            name = set_var.get()
            if name in sets:
                rules[:] = [dict(r) for r in sets[name] if r.get("type") in RULE_SPECS]
                cur["i"] = 0
                fill_list()
                build_form()
                refresh()

        def del_set():
            name = set_var.get()
            if name in sets and messagebox.askyesno("Rule set", f"Delete the rule set '{name}'?", parent=win):
                del sets[name]
                save_settings(rule_sets=sets)
                set_cb.config(values=sorted(sets))
                set_var.set("")

        ttk.Button(top, text="Save as…", command=save_set).pack(side="left", padx=4)
        ttk.Button(top, text="Delete", command=del_set).pack(side="left")
        ttk.Label(top, text="Tick or untick a rule to try it with and without.", style="Hint.TLabel").pack(
            side="left", padx=12)
        set_var.trace_add("write", load_set)

        def remember():
            save_settings(rules_last=[dict(r) for r in rules],
                          rules_col=col_var.get() if col_var.get() in self.cols else "")

        def close():
            remember()
            win.destroy()

        def ok(*_):
            try:
                iids, old, new = compute()
            except ValueError as e:
                messagebox.showerror("Rules", str(e), parent=win)
                return
            changes = [(k, b) for k, a, b in zip(iids, old, new) if a != b]
            if not changes:
                return
            self._push()
            for k, b in changes:
                self.tree.item(k, values=b)
            remember()
            win.destroy()
            self.update_preview()
            self.say(f"Rules changed {len(changes)} row(s). Ctrl+Z to undo.")

        apply_btn.config(command=ok)
        rl.bind("<<TreeviewSelect>>", on_pick)
        rl.bind("<Button-1>", on_click, add="+")
        rl.bind("<Delete>", lambda e: remove())
        kind_var.trace_add("write", on_kind)
        for v in (col_var, scope, only):
            v.trace_add("write", refresh)
        win.bind("<Control-Return>", ok)
        win.bind("<Escape>", lambda e: close())
        win.protocol("WM_DELETE_WINDOW", close)
        fill_list()
        build_form()
        refresh()
        win.geometry("1000x740")
        return "break"

    def del_rows(self):
        if self.tree.selection():
            self._push()
        for iid in self.tree.selection():
            self.tree.delete(iid)
        self.update_preview()

    def clear_rows(self):
        if self.all_iids() and messagebox.askyesno("Clear", "Remove all rows?"):
            self._push()
            self.tree.delete(*self.all_iids())
            self._order = None
            self.update_preview()

    def move(self, d):
        sel = list(self.tree.selection())
        if sel:
            self._push()
            self._clear_sort_arrows()
        if d > 0:
            sel.reverse()
        for iid in sel:
            self.tree.move(iid, "", max(0, self.tree.index(iid) + d))
        self.update_preview()

    def paste_rows(self):
        """Paste cells copied from Excel. Columns go in table order."""
        try:
            text = self.clipboard_get()
        except tk.TclError:
            return
        lines = [l for l in text.splitlines() if l.strip()]
        if lines:
            self._push()
        added = 0
        for i, line in enumerate(lines):
            parts = [p.strip() for p in line.split("\t")]
            if i == 0 and self.tpl and parts and parts[0] in self.tpl.fields:
                continue  # header row
            parts += [""] * len(self.cols)
            self.tree.insert("", "end", values=parts[:len(self.cols)])
            added += 1
        self.say(f"Pasted {added} row(s). Columns are filled left to right: {', '.join(self.cols[:4])}…")
        self.update_preview()

    def import_file(self):
        p = filedialog.askopenfilename(title="Import rows", filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv")])
        if not p or not self.tpl:
            return
        try:
            rows = read_table_file(p, self.tpl.fields, self.tpl.has_header)
        except Exception as ex:  # noqa: BLE001
            messagebox.showerror("Import", str(ex))
            return
        secs = split_sections(rows, self.tpl.fields)
        if len(secs) > 1:
            secs = self.pick_sections(secs, os.path.basename(p))
            if not secs:
                return
        n = 0
        self._push()
        for s in secs:
            for r in s["rows"]:
                self.tree.insert("", "end", values=[r.get(c, "") for c in self.cols])
                n += 1
        self.say(f"Imported {n} row(s) from {os.path.basename(p)}.")
        self.update_preview()

    def pick_sections(self, secs, title):
        """Modal list of sections with a search box. Returns the chosen ones."""
        win = self._toplevel()
        win.title(f"Pick section(s) — {title}")
        win.geometry("620x520")
        win.transient(self)
        win.grab_set()
        ttk.Label(win, text="Pick the section(s) to load. Ctrl/Shift-click for several.").pack(anchor="w", padx=10, pady=(10, 2))
        q = tk.StringVar()
        ent = ttk.Entry(win, textvariable=q)
        ent.pack(fill="x", padx=10)
        ttk.Label(win, text="Type to search, e.g. Lab A, Cluster 1, Row 3", style="Hint.TLabel").pack(anchor="w", padx=10)
        fr = ttk.Frame(win)
        fr.pack(fill="both", expand=True, padx=10, pady=6)
        lb = tk.Listbox(fr, selectmode="extended", activestyle="none", font=("Segoe UI", 10),
                        background=self.pal["field"], foreground=self.pal["fg"],
                        selectbackground=self.pal["select"], selectforeground=self.pal["selectfg"],
                        highlightthickness=0, borderwidth=1, relief="solid")
        sb = ttk.Scrollbar(fr, orient="vertical", command=lb.yview)
        lb.configure(yscrollcommand=sb.set)
        lb.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        shown = []

        def refresh(*_):
            lb.delete(0, "end")
            shown.clear()
            terms = q.get().lower().split()
            for s in secs:
                if all(t in s["name"].lower() for t in terms):
                    shown.append(s)
                    lb.insert("end", f"{s['name']}   ({len(s['rows'])} labels)")
        q.trace_add("write", refresh)
        refresh()
        result = []

        def done(all_shown=False):
            idx = range(len(shown)) if all_shown else lb.curselection()
            result.extend(shown[i] for i in idx)
            win.destroy()

        lb.bind("<Double-1>", lambda e: done())
        ent.bind("<Return>", lambda e: done() if lb.curselection() else None)
        bf = ttk.Frame(win)
        bf.pack(fill="x", padx=10, pady=(0, 10))
        ttk.Button(bf, text="Load selected", command=done).pack(side="right", padx=4)
        ttk.Button(bf, text="Load all shown", command=lambda: done(True)).pack(side="right", padx=4)
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="right", padx=4)
        ent.focus_set()
        self.wait_window(win)
        return result

    def fill_dialog(self):
        if not self.tpl:
            return
        win = self._toplevel()
        win.title("Fill column")
        win.transient(self)
        win.grab_set()
        pad = dict(padx=8, pady=4)
        col = tk.StringVar(value=self.cols[0])
        pat = tk.StringVar(value="{rack}.SW1.{n}")
        start = tk.StringVar(value="1")
        step = tk.StringVar(value="1")
        scope = tk.StringVar(value="sel" if self.tree.selection() else "all")
        newn = tk.StringVar(value="24")
        ttk.Label(win, text="Column:").grid(row=0, column=0, sticky="e", **pad)
        ttk.Combobox(win, textvariable=col, values=self.cols, state="readonly", width=24).grid(row=0, column=1, sticky="w", **pad)
        ttk.Label(win, text="Pattern:").grid(row=1, column=0, sticky="e", **pad)
        ttk.Entry(win, textvariable=pat, width=30).grid(row=1, column=1, sticky="w", **pad)
        ttk.Label(win, text="{n} counter   {n:02} = 01, 02…   {rack} = R01   {rack+1} = next rack   {rackno} = 01",
                  style="Hint.TLabel").grid(row=2, column=0, columnspan=2, sticky="w", padx=8)
        f = ttk.Frame(win)
        f.grid(row=3, column=0, columnspan=2, sticky="w", **pad)
        ttk.Label(f, text="Start n:").pack(side="left")
        ttk.Entry(f, textvariable=start, width=6).pack(side="left", padx=4)
        ttk.Label(f, text="Step:").pack(side="left", padx=(10, 0))
        ttk.Entry(f, textvariable=step, width=6).pack(side="left", padx=4)
        sf = ttk.LabelFrame(win, text="Apply to", padding=6)
        sf.grid(row=4, column=0, columnspan=2, sticky="ew", **pad)
        ttk.Radiobutton(sf, text="Selected rows", value="sel", variable=scope).grid(row=0, column=0, sticky="w")
        ttk.Radiobutton(sf, text="All shown rows", value="all", variable=scope).grid(row=1, column=0, sticky="w")
        ttk.Radiobutton(sf, text="Add new rows:", value="new", variable=scope).grid(row=2, column=0, sticky="w")
        ttk.Entry(sf, textvariable=newn, width=6).grid(row=2, column=1, sticky="w")

        def ok():
            try:
                n, st = int(start.get()), int(step.get())
            except ValueError:
                messagebox.showerror("Fill", "Start and step must be whole numbers.", parent=win)
                return
            ci = self.cols.index(col.get())
            self._push()
            if scope.get() == "new":
                try:
                    count = int(newn.get())
                except ValueError:
                    return
                targets = [self.tree.insert("", "end", values=[""] * len(self.cols)) for _ in range(count)]
            elif scope.get() == "sel":
                targets = list(self.tree.selection())
            else:
                targets = list(self.tree.get_children())
            for iid in targets:
                vals = list(self.tree.item(iid, "values")) + [""] * len(self.cols)
                vals = vals[:len(self.cols)]
                vals[ci] = apply_counter(pat.get(), n)
                self.tree.item(iid, values=vals)
                n += st
            win.destroy()
            self.update_preview()
            self.say(f"Filled {len(targets)} cell(s) in '{col.get()}'.")

        ttk.Button(win, text="Fill", command=ok).grid(row=5, column=0, columnspan=2, pady=8)

    # ---------------------------------------------------------- tick boxes / selection
    def _sync_checks(self):
        """Show ☑ on selected rows, ☐ on the rest, and the header / Select all state."""
        if not hasattr(self, "sel_info"):
            return
        sel = set(self.tree.selection())
        kids = self.tree.get_children()
        for iid in kids:
            want = BOX_ON if iid in sel else BOX_OFF
            if self.tree.item(iid, "text") != want:
                self.tree.item(iid, text=want)
        n_vis = sum(1 for i in kids if i in sel)
        full = bool(kids) and n_vis == len(kids)
        self.tree.heading("#0", text=BOX_ON if full else (BOX_SOME if n_vis else BOX_OFF))
        self.all_var.set(full)
        self.all_chk.config(text=f"{BOX_ON if full else (BOX_SOME if n_vis else BOX_OFF)} Select all")
        self.sel_info.config(text=f"{len(sel)} selected" if sel else "")

    def select_all(self):
        kids = self.tree.get_children()
        self.tree.selection_set(kids)
        if kids:
            self._anchor = kids[0]
        return "break"

    def select_none(self):
        self.tree.selection_set(())
        return "break"

    def toggle_all(self):
        kids = self.tree.get_children()
        sel = set(self.tree.selection())
        if kids and all(i in sel for i in kids):
            self.select_none()
        else:
            self.select_all()

    def _select_range(self, iid, add=True):
        """Select from the anchor row to iid (Shift). add=False replaces the selection."""
        kids = list(self.tree.get_children())
        if self._anchor not in kids:
            self._anchor = iid
        a, b = sorted((kids.index(self._anchor), kids.index(iid)))
        if add:
            self.tree.selection_add(kids[a:b + 1])
        else:
            self.tree.selection_set(kids[a:b + 1])

    def _tree_click(self, e):
        region = self.tree.identify_region(e.x, e.y)
        iid = self.tree.identify_row(e.y)
        if region not in ("tree", "cell") or not iid:
            return None
        shift, alt = e.state & 0x1, e.state & 0x20000
        col = self.tree.identify_column(e.x)
        if alt and col != "#0":
            # Alt+click: select every row with the same value in this column (e.g. all "SRV 2")
            ci = int(col[1:]) - 1
            val = str(self.tree.item(iid, "values")[ci]) if ci < len(self.tree.item(iid, "values")) else ""
            same = [k for k in self.tree.get_children()
                    if ci < len(self.tree.item(k, "values")) and str(self.tree.item(k, "values")[ci]) == val]
            if e.state & 0x4:   # Ctrl+Alt: add to what's selected
                self.tree.selection_add(same)
            else:
                self.tree.selection_set(same)
            self.tree.focus(iid)
            self.say(f"Selected {len(same)} row(s) where {self.cols[ci]} = '{val}'.")
            return "break"
        if col == "#0":
            if shift:
                self._select_range(iid)
            else:
                self.tree.selection_toggle(iid)
                self._anchor = iid
            self.tree.focus(iid)
            self.tree.focus_set()
            return "break"
        if not shift:
            self._anchor = iid
        return None     # normal click / Ctrl+click / Shift+click: Treeview handles it

    def _key_toggle(self, shift):
        iid = self.tree.focus()
        if not iid or iid not in self.tree.get_children():
            return "break"
        if shift:
            self._select_range(iid)
        else:
            self.tree.selection_toggle(iid)
            self._anchor = iid
        return "break"

    def _select_to_edge(self, edge):
        kids = self.tree.get_children()
        if not kids:
            return "break"
        cur = self.tree.focus() or kids[0]
        if self._anchor not in kids:
            self._anchor = cur
        self._select_range(kids[edge], add=False)
        self.tree.focus(kids[edge])
        self.tree.see(kids[edge])
        return "break"

    def edit_cell(self, event):
        if self.tree.identify("region", event.x, event.y) != "cell":
            return
        if self.tree.identify_column(event.x) == "#0":
            return
        iid = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if iid:
            ci = int(col[1:]) - 1
            g = field_groups(self.tpl.fields) if self.tpl else None
            if g and ci < len(self.cols) and self.cols[ci] in {f for d in g[2].values() for f in d.values()}:
                self.outlet_editor(iid, self.cols[ci])  # a bank of outlets: edit it outlet by outlet
                return "break"
            self._open_editor(iid, col)

    def _open_editor(self, iid, col):
        if self._editor:
            self._editor.destroy()
        self.tree.see(iid)
        bbox = self.tree.bbox(iid, col)
        if not bbox:
            return
        x, y, w, h = bbox
        ci = int(col[1:]) - 1
        vals = list(self.tree.item(iid, "values")) + [""] * len(self.cols)
        vals = vals[:len(self.cols)]
        e = ttk.Entry(self.tree)
        e.insert(0, vals[ci])
        e.select_range(0, "end")
        e.place(x=x, y=y, width=w, height=h)
        e.focus_set()
        self._editor = e

        def commit(move=0):
            if self._editor is not e:
                return
            if vals[ci] != e.get():
                self._push()
            vals[ci] = e.get()
            self.tree.item(iid, values=vals)
            e.destroy()
            self._editor = None
            self.update_preview()
            if move:
                nci, target = ci + move, iid
                if nci >= len(self.cols):
                    nci, target = 0, self.tree.next(iid)
                    if not target:
                        return
                self._open_editor(target, f"#{nci + 1}")

        def cancel(_=None):
            e.destroy()
            self._editor = None

        e.bind("<Return>", lambda ev: commit())
        e.bind("<Tab>", lambda ev: (commit(1), "break")[1])
        e.bind("<Escape>", cancel)
        e.bind("<FocusOut>", lambda ev: commit())

    def _template_picked(self):
        self._push()
        self.load_template(self.tpl_var.get())
        self.auto_preset()

    # ---------------------------------------------------------- column sort
    def sort_by(self, col):
        """Click a header: sort A→Z (numbers in order), click again for Z→A.
        This reorders the rows (and so the print order); Ctrl+Z undoes it."""
        if not self.tpl or col not in self.cols:
            return
        asc = not (self._sort and self._sort[0] == col and self._sort[1])
        ci = self.cols.index(col)
        full = self.all_iids()
        if len(full) < 2:
            return
        self._push()
        val = lambda iid: (list(self.tree.item(iid, "values")) + [""] * len(self.cols))[ci]
        blanks = [i for i in full if not str(val(i)).strip()]
        filled = sorted((i for i in full if str(val(i)).strip()), key=lambda i: natural_key(val(i)), reverse=not asc)
        new = filled + blanks  # blank cells always at the bottom
        for k, iid in enumerate(new):  # re-attaches hidden rows in the new order
            self.tree.move(iid, "", k)
        if self._order is not None:
            self._order = None
            self.apply_filter()
        self._sort = (col, asc)
        for c in self.cols:
            label = c + (" (not printed)" if c == NOTE else "")
            if c == col:
                label += " ▲" if asc else " ▼"
            self.tree.heading(c, text=label)
        self.update_preview()
        self.say(f"Sorted by {col} ({'A→Z' if asc else 'Z→A'}). This is also the print order — Ctrl+Z to undo.")

    def _clear_sort_arrows(self):
        if getattr(self, "_sort", None):
            self._sort = None
            for c in self.cols:
                self.tree.heading(c, text=c + (" (not printed)" if c == NOTE else ""))

    # ---------------------------------------------------------- search filter
    def all_iids(self):
        """Every row in table order, including rows hidden by the search."""
        if self._order is None:
            return list(self.tree.get_children())
        self._sync_order()
        return list(self._order)

    def _sync_order(self):
        """Fold edits made while filtered (add, delete, move) into the full order."""
        vis = list(self.tree.get_children())
        order = [i for i in self._order if self.tree.exists(i)]
        known = set(order)
        vis_known = [i for i in vis if i in known]
        vis_set = set(vis_known)
        slots = [k for k, i in enumerate(order) if i in vis_set]
        for k, i in zip(slots, vis_known):
            order[k] = i
        prev = None  # place new visible rows right after the row above them
        for i in vis:
            if i not in known:
                pos = order.index(prev) + 1 if prev in order else len(order)
                order.insert(pos, i)
                known.add(i)
            prev = i
        self._order = order

    def _schedule_filter(self):
        if self._filter_job:
            self.after_cancel(self._filter_job)
        self._filter_job = self.after(120, self.apply_filter)

    def apply_filter(self):
        self._filter_job = None
        if not hasattr(self, "filter_var"):
            return
        terms = self.filter_var.get().lower().split()
        if not terms:
            if self._order is not None:
                for k, iid in enumerate(self.all_iids()):
                    self.tree.move(iid, "", k)
                self._order = None
            self.filter_info.config(text="")
            return
        full = self.all_iids()
        self._order = full
        shown = 0
        for iid in full:
            text = " ".join(str(v) for v in self.tree.item(iid, "values")).lower()
            if all(t in text for t in terms):
                self.tree.move(iid, "", "end")
                shown += 1
            else:
                self.tree.detach(iid)
        self.filter_info.config(text=f"{shown} of {len(full)} rows")

    # ---------------------------------------------------------- single rack
    def _rack_list(self):
        return [f"{self.v['rack_prefix'].get()}{r}" for r in parse_racks(self.v["racks"].get())]

    def _refresh_rack_list(self):
        if not hasattr(self, "rack_cb"):
            return
        names = self._rack_list()
        self.rack_cb["values"] = ["All racks"] + names
        if self.rack_pick.get() not in names:
            self.rack_pick.set("All racks")

    def _racks_for_print(self):
        one = self.rack_pick.get() if hasattr(self, "rack_pick") else "All racks"
        names = self._rack_list()
        if one in names:
            return parse_racks(self.v["racks"].get())[names.index(one)]
        return self.v["racks"].get()

    def _rack_changed(self):
        one = self.rack_pick.get()
        self.update_preview()
        self.say("Printing all racks." if one == "All racks"
                 else f"Printing only {one}. Generate adds _{one} to the file name.")

    # ---------------------------------------------------------- undo / redo
    def _snapshot(self):
        return (self.tpl.name if self.tpl else "",
                [tuple(self.tree.item(i, "values")) for i in self.all_iids()])

    def _push(self):
        if not self.tpl:
            return
        snap = self._snapshot()
        if self._undo and self._undo[-1] == snap:
            return
        self._undo.append(snap)
        del self._undo[:-200]
        self._redo.clear()
        self._undo_buttons()

    def _restore(self, snap):
        name, vals = snap
        if self.tpl and name and name != self.tpl.name:
            self.tpl_var.set(name)
            self.load_template(name, keep_rows=False)
        self.tree.delete(*self.all_iids())
        self._order = None
        self._clear_sort_arrows()
        for v in vals:
            self.tree.insert("", "end", values=v)
        self.apply_filter()
        self.update_preview()

    def undo(self):
        if not self._undo:
            return
        self._redo.append(self._snapshot())
        self._restore(self._undo.pop())
        self._undo_buttons()
        self.say("Undone.")

    def redo(self):
        if not self._redo:
            return
        self._undo.append(self._snapshot())
        self._restore(self._redo.pop())
        self._undo_buttons()
        self.say("Redone.")

    def _undo_buttons(self):
        self.undo_btn.config(state="normal" if self._undo else "disabled")
        self.redo_btn.config(state="normal" if self._redo else "disabled")

    def _key_undo(self, fn):
        w = self.focus_get()
        if isinstance(w, (tk.Entry, ttk.Entry, ttk.Spinbox, ttk.Combobox)) and w is not self._editor:
            return None  # text boxes keep their own behaviour
        if self._editor:
            self._editor.event_generate("<Return>")
        fn()
        return "break"

    # ---------------------------------------------------------- outlet editor
    def outlet_editor(self, focus_iid=None, focus_field=None):
        """One line per outlet (group) for labels like PDU banks: Outlet / SUT/Device / PSU / RU repeated
        A..F. Lines follow the label from top to bottom; the label being edited is drawn live."""
        g = field_groups(self.tpl.fields) if self.tpl else None
        if not g:
            return
        if self._editor:
            self._editor.event_generate("<Return>")
        bases, keys, by, others = g
        fields = self.tpl.fields
        r = getattr(self, "renderer", None)
        pos = {}
        for op in (r.ops if r else []):
            if op.get("field"):
                pos[op["field"]] = min(pos.get(op["field"], (1e9, 1e9)), (round(op["y"]), op["x"]))
        keys = sorted(keys, key=lambda k: min(pos.get(f, (1e9, 1e9)) for f in by[k].values()))
        iids = list(self.all_iids())
        width = len(self.cols)
        data = [(list(self.tree.item(i, "values")) + [""] * width)[:width] for i in iids]
        if not data:
            data = [[""] * width]
        orig = [list(d) for d in data]
        fidx = {c: n for n, c in enumerate(self.cols)}
        psu_base = next((b for b in bases if re.search(r"\bpsu?\b|power supply", b, re.I)), None)

        win = self._toplevel(maximizable=True)
        win.title(f"Edit by outlet — {self.tpl.name}")
        win.transient(self)
        win.grab_set()
        top = ttk.Frame(win, padding=(10, 8, 10, 4))
        top.pack(fill="x")
        ttk.Label(top, style="Hint.TLabel", justify="left", wraplength=760, text=(
            "One line per outlet, top to bottom as on the label. Enter / ↑ ↓ move between lines. "
            "Paste a column (or several) from Excel into a cell to fill the lines below it — "
            f"“ToR 1 - PS1” is split into {bases[1] if len(bases) > 1 else 'device'} and {psu_base} for you."
            if psu_base else
            "One line per outlet, top to bottom as on the label. Enter / ↑ ↓ move between lines. "
            "Paste a column (or several) from Excel into a cell to fill the lines below it.")).pack(anchor="w")
        body = ttk.Frame(win, padding=(10, 0, 10, 0))
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        cv = tk.Canvas(body, background=self.pal["bg"], highlightthickness=0, yscrollincrement=15)
        ys = ttk.Scrollbar(body, orient="vertical", command=cv.yview)
        cv.configure(yscrollcommand=ys.set)
        cv.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        inner = ttk.Frame(cv)
        cv.create_window(0, 0, window=inner, anchor="nw")
        inner.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        pf = ttk.LabelFrame(body, text="Label", padding=4)
        pf.grid(row=0, column=2, sticky="ns", padx=(10, 0))
        pcap = ttk.Label(pf, text="", style="Hint.TLabel")
        pcap.pack(anchor="w")
        pc = tk.Canvas(pf, background=self.pal["canvas"], highlightthickness=0, width=260, height=520)
        pc.pack(fill="both", expand=True)
        ttk.Label(pf, text="Scroll on the picture for the next label.", style="Hint.TLabel").pack(anchor="w")

        def wide(b):
            vals = [d[fidx[by[k][b]]] for d in data for k in keys if b in by[k]]
            return max([len(str(v)) for v in vals] + [0]) > 5 or re.search(r"device|name|desc|sut", b, re.I)

        widths = {b: 22 if wide(b) else 7 for b in bases}
        vars_, lines, label_of = {}, [], {}
        state = {"cur": 0, "job": None}

        def show_label(k):
            state["cur"] = k
            pc.delete("all")
            if not r:
                return
            rec = {f: data[k][fidx[f]] for f in fields}
            cw, ch = max(120, pc.winfo_width()), max(200, pc.winfo_height())
            sc = min((cw - 16) / r.W, (ch - 16) / r.H)
            r.draw(pc, (cw - r.W * sc) / 2, 8, sc, rec)
            note = data[k][fidx[NOTE]] if NOTE in fidx else ""
            pcap.config(text=f"Label #{k + 1}" + (f" — {note}" if note else ""))

        def changed(k, f, var):
            data[k][fidx[f]] = var.get()
            if state["job"]:
                win.after_cancel(state["job"])
            state["job"] = win.after(120, lambda: show_label(k))

        def cell(parent, k, f, w):
            v = tk.StringVar(value=data[k][fidx[f]])
            v.trace_add("write", lambda *_: changed(k, f, v))
            e = ttk.Entry(parent, textvariable=v, width=w)
            vars_[(k, f)] = v
            e.bind("<FocusIn>", lambda ev: (state["cur"] != k and show_label(k), ev.widget.select_range(0, "end")))
            return e

        def build():
            for w in inner.winfo_children():
                w.destroy()
            vars_.clear()
            lines.clear()
            row = 0
            ttk.Label(inner, text="").grid(row=row, column=0)
            for c, b in enumerate(bases, 1):
                ttk.Label(inner, text=b, font=("Segoe UI", 9, "bold")).grid(row=row, column=c, sticky="w", padx=2)
            row += 1
            for k in range(len(data)):
                hdr = ttk.Frame(inner)
                hdr.grid(row=row, column=0, columnspan=len(bases) + 1, sticky="ew", pady=(10 if k else 4, 2))
                ttk.Label(hdr, text=f"Label #{k + 1}", font=("Segoe UI", 9, "bold")).pack(side="left")
                for f in others + ([NOTE] if NOTE in fidx else []):
                    ttk.Label(hdr, text=("   " + f + ":") if f != NOTE else "   Note (not printed):",
                              style="Hint.TLabel").pack(side="left")
                    cell(hdr, k, f, 34 if f == NOTE else 14).pack(side="left", padx=(4, 0))
                row += 1
                for key in keys:
                    ttk.Label(inner, text=key, style="Hint.TLabel").grid(row=row, column=0, sticky="e", padx=(0, 4))
                    line = []
                    for c, b in enumerate(bases, 1):
                        f = by[key].get(b)
                        if not f:
                            line.append(None)
                            continue
                        e = cell(inner, k, f, widths[b])
                        e.grid(row=row, column=c, sticky="w", padx=2, pady=1)
                        j, cc = len(lines), c - 1
                        e.bind("<Down>", lambda ev, j=j, cc=cc: go(j + 1, cc))
                        e.bind("<Return>", lambda ev, j=j, cc=cc: go(j + 1, cc))
                        e.bind("<Up>", lambda ev, j=j, cc=cc: go(j - 1, cc))
                        e.bind("<<Paste>>", lambda ev, j=j, cc=cc: paste(j, cc))
                        line.append(e)
                    lines.append((k, key, line))
                    row += 1
            win.after_idle(lambda: show_label(min(state["cur"], len(data) - 1)))

        def go(j, cc):
            if 0 <= j < len(lines) and lines[j][2][cc] is not None:
                e = lines[j][2][cc]
                e.focus_set()
                see(e)
            return "break"

        def step_label(d):
            """Wheel over the picture: next / previous label (after the last comes the first), and the
            cursor goes to the same cell of that label so the list on the left follows."""
            if len(data) < 2:
                return
            k = (state["cur"] + d) % len(data)
            f = win.focus_get()
            at, cc = next(((j % len(keys), c) for j, (_k, _key, line) in enumerate(lines)
                           for c, e in enumerate(line) if e is not None and e is f), (0, 0))
            show_label(k)
            go(k * len(keys) + at, cc)

        def see(e):
            win.update_idletasks()
            h = max(1, inner.winfo_height())
            y, top_, bot = e.winfo_y(), cv.canvasy(0), cv.canvasy(cv.winfo_height())
            if y < top_ + 20 or y + e.winfo_height() > bot - 10:
                cv.yview_moveto(max(0, y - cv.winfo_height() / 3) / h)

        def put(j, cc, val, split=False):
            k, key, line = lines[j]
            b = bases[cc]
            f = by[key].get(b)
            if not f:
                return
            m = _PSU_SPLIT.match(val.strip()) if psu_base and b != psu_base and by[key].get(psu_base) else None
            if m:
                vars_[(k, f)].set(m.group(1))
                vars_[(k, by[key][psu_base])].set(m.group(2).upper().replace(" ", ""))
            else:
                vars_[(k, f)].set(val.strip())
                if split and psu_base and b != psu_base and by[key].get(psu_base):
                    vars_[(k, by[key][psu_base])].set("")  # pasted device has no PSU part

        def paste(j, cc):
            try:
                txt = win.clipboard_get()
            except tk.TclError:
                return None
            grid = [ln.split("\t") for ln in txt.replace("\r", "").rstrip("\n").split("\n")]
            if len(grid) == 1 and len(grid[0]) == 1 and not (psu_base and _PSU_SPLIT.match(grid[0][0].strip())):
                return None  # ordinary paste into this one cell
            for dj, cells in enumerate(grid):
                if j + dj >= len(lines):
                    break
                for dc, val in enumerate(cells):
                    if cc + dc < len(bases):
                        put(j + dj, cc + dc, val, split=len(cells) == 1)
            self.say(f"Pasted {len(grid)} line(s).")
            return "break"

        def add_label():
            data.append([""] * width)
            build()
            win.after(50, lambda: (cv.yview_moveto(1.0), go(len(lines) - len(keys), 0)))

        def ok(*_):
            if data == orig:
                win.destroy()
                return
            self._push()
            for i, iid in enumerate(iids):
                if data[i] != orig[i]:
                    self.tree.item(iid, values=data[i])
            for d in data[len(iids):]:
                self.tree.insert("", "end", values=d)
            win.destroy()
            self.apply_filter()
            self.update_preview()
            self.say("Outlets updated. Ctrl+Z to undo.")

        def cancel(*_):
            if data != orig and not messagebox.askyesno("Edit by outlet", "Discard your changes?", parent=win):
                return
            win.destroy()

        bf = ttk.Frame(win, padding=10)
        bf.pack(fill="x")
        ttk.Button(bf, text="+ Add label", command=add_label).pack(side="left")
        ttk.Button(bf, text="OK", command=ok).pack(side="right", padx=(4, 0))
        ttk.Button(bf, text="Cancel", command=cancel).pack(side="right")
        win.protocol("WM_DELETE_WINDOW", cancel)
        win.bind("<Escape>", cancel)
        win.bind("<Control-Return>", ok)
        pc._wheel_page = step_label  # the app-wide wheel handler scrolls the list on the left itself
        pc.bind("<Configure>", lambda e: show_label(state["cur"]))
        build()
        win.update_idletasks()
        cv.configure(width=inner.winfo_reqwidth())  # every column visible
        win.update_idletasks()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        w = min(sw - 80, win.winfo_reqwidth())
        h = min(sh - 120, max(560, inner.winfo_reqheight() + 150))
        win.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 3)}")
        # start on the line that was double-clicked
        k0 = iids.index(focus_iid) if focus_iid in iids else 0
        cc0 = 0
        key0 = keys[0]
        if focus_field:
            for key in keys:
                for b, f in by[key].items():
                    if f == focus_field:
                        key0, cc0 = key, bases.index(b)
        j0 = next((j for j, (k, key, _) in enumerate(lines) if k == k0 and key == key0), 0)
        state["cur"] = k0
        win.after(80, lambda: go(j0, cc0) if lines[j0][2][cc0] is not None else None)

    # ---------------------------------------------------------- iterate
    def iterate_dialog(self):
        """Continue a series: copies the selected row(s) and adds to the last
        number in the chosen columns (SW1.45 -> SW1.46, U01 -> U02)."""
        if not self.tpl:
            return
        kids = self.tree.get_children()
        if not kids:
            messagebox.showinfo("Iterate", "Add a row first, then Iterate continues the numbering.")
            return
        sel = [i for i in kids if i in self.tree.selection()] or [kids[-1]]
        win = self._toplevel()
        win.title("Iterate")
        win.transient(self)
        win.grab_set()
        win.resizable(False, False)
        pad = dict(padx=8, pady=4)
        ttk.Label(win, text=f"Continue the series from {len(sel)} selected row(s).",
                  justify="left").grid(row=0, column=0, columnspan=4, sticky="w", **pad)
        count = tk.StringVar(value=getattr(self, "_iter_count", "1"))
        step = tk.StringVar(value=str(len(sel)))
        ttk.Label(win, text="New copies:").grid(row=1, column=0, sticky="e", **pad)
        ce = ttk.Spinbox(win, from_=1, to=500, textvariable=count, width=6)
        ce.grid(row=1, column=1, sticky="w", **pad)
        ttk.Label(win, text="Step:").grid(row=1, column=2, sticky="e", **pad)
        ttk.Spinbox(win, from_=-100, to=100, textvariable=step, width=6).grid(row=1, column=3, sticky="w", **pad)
        cf = ttk.LabelFrame(win, text="Count up in these columns", padding=6)
        cf.grid(row=2, column=0, columnspan=4, sticky="ew", **pad)
        remembered = getattr(self, "_iter_cols", {}).get(self.tpl.name)
        checks = {}
        for i, c in enumerate(self.tpl.fields):
            has_num = False
            for r in sel:
                vals = self.tree.item(r, "values")
                if i < len(vals) and re.search(r"\d", str(vals[i])):
                    has_num = True
            on = (c in remembered) if remembered is not None else has_num
            checks[c] = tk.BooleanVar(value=on)
            ttk.Checkbutton(cf, text=c, variable=checks[c]).grid(row=i // 3, column=i % 3, sticky="w", padx=4)
        ttk.Label(win, text="Unticked columns are copied as they are.", style="Hint.TLabel").grid(
            row=3, column=0, columnspan=4, sticky="w", padx=8)

        # rack number
        prefix = self.v["rack_prefix"].get()
        racks = parse_racks(self.v["racks"].get())
        pick = self.rack_pick.get()
        start_default = pick[len(prefix):] if pick.startswith(prefix) and pick != "All racks" else (racks[0] if racks else "01")
        rf = ttk.LabelFrame(win, text="Rack number", padding=6)
        rf.grid(row=4, column=0, columnspan=4, sticky="ew", **pad)
        rack_on = tk.BooleanVar(value=getattr(self, "_iter_rack", False))
        rstep = tk.StringVar(value=getattr(self, "_iter_rstep", "1"))
        rstart = tk.StringVar(value=start_default)
        ttk.Checkbutton(rf, text=f"Count up the rack too ({prefix}01 -> {prefix}02)", variable=rack_on).grid(
            row=0, column=0, columnspan=4, sticky="w")
        ttk.Label(rf, text="Rack step:").grid(row=1, column=0, sticky="e", padx=4, pady=2)
        ttk.Spinbox(rf, from_=-50, to=50, textvariable=rstep, width=5).grid(row=1, column=1, sticky="w")
        uses_ph = any("{rack" in str(v) for r in sel for v in self.tree.item(r, "values"))
        if uses_ph:
            ttk.Label(rf, text="Rows with {rack} become fixed racks, starting at:").grid(
                row=2, column=0, columnspan=3, sticky="w", padx=4, pady=(4, 0))
            ttk.Entry(rf, textvariable=rstart, width=6).grid(row=2, column=3, sticky="w", pady=(4, 0))

        nf = len(self.tpl.fields)
        originals = [(iid, (list(self.tree.item(iid, "values")) + [""] * len(self.cols))[:len(self.cols)])
                     for iid in sel]

        def plan():
            """What Iterate would do with the boxes as they are now: (first block as it ends up,
            the new rows as (block number, values)). Raises ValueError with a message for bad input."""
            try:
                n, st = int(count.get()), int(step.get())
            except ValueError:
                raise ValueError("Copies and step must be whole numbers.")
            if n < 1:
                raise ValueError("New copies must be 1 or more.")
            do_rack = rack_on.get()
            try:
                rs = int(rstep.get()) if do_rack else 0
                start_n = int(rstart.get()) if do_rack and uses_ph else 0
            except ValueError:
                raise ValueError("Rack step and start rack must be whole numbers.")
            width = max(2, len(rstart.get().strip()))
            idxs = [self.cols.index(c) for c in self.tpl.fields if checks[c].get()]

            def fix_rack(v, k):
                """Rack k steps on from the start: placeholder -> fixed rack, or bump R01."""
                if "{rack" in v:
                    num = str(max(0, start_n + rs * k)).zfill(width)
                    return resolve_rack(v, num, prefix)
                return bump_rack(v, rs * k, prefix) if k else v

            first_block = []
            for iid, vals in originals:
                if do_rack and uses_ph:  # first block becomes the start rack
                    vals = [fix_rack(str(v), 0) if i < nf else v for i, v in enumerate(vals)]
                first_block.append((iid, list(vals)))
            new = []
            for r in range(1, n + 1):
                for iid, base in originals:
                    vals = list(base)
                    for ci in idxs:
                        vals[ci] = bump_number(str(vals[ci]), st * r)
                    if do_rack:
                        for ci in range(nf):
                            vals[ci] = fix_rack(str(vals[ci]), r)
                    new.append((r, vals))
            return first_block, new

        # ---- preview of the result
        pf = ttk.LabelFrame(win, text="Preview", padding=6)
        pf.grid(row=5, column=0, columnspan=4, sticky="ew", **pad)
        pcols = ("#",) + tuple(f"c{i}" for i in range(nf))
        pv = ttk.Treeview(pf, columns=pcols, show="headings", height=7, selectmode="none")
        pv.heading("#", text="")
        pv.column("#", width=44, anchor="center", stretch=False)
        for i, c in enumerate(self.tpl.fields):
            pv.heading(f"c{i}", text=c)
            pv.column(f"c{i}", width=max(70, min(160, 300 // max(1, nf))), anchor="w")
        pys = ttk.Scrollbar(pf, orient="vertical", command=pv.yview)
        pv.configure(yscrollcommand=pys.set)
        pv.grid(row=0, column=0, sticky="nsew")
        pys.grid(row=0, column=1, sticky="ns")
        if nf > 4:
            pxs = ttk.Scrollbar(pf, orient="horizontal", command=pv.xview)
            pv.configure(xscrollcommand=pxs.set)
            pxs.grid(row=1, column=0, sticky="ew")
        pv.tag_configure("now", foreground=self.pal["hint"])
        pv.tag_configure("new", foreground=self.pal["ok"])
        pv.tag_configure("chg", foreground=self.pal["select"])
        pinfo = ttk.Label(win, text="", style="Hint.TLabel")
        pinfo.grid(row=6, column=0, columnspan=4, sticky="w", padx=8)
        SHOW = 300

        def refresh(*_):
            if not win.winfo_exists():
                return
            pv.delete(*pv.get_children())
            try:
                first_block, new = plan()
            except ValueError as e:
                pinfo.config(text=str(e), style="Err.TLabel")
                add_btn.state(["disabled"])
                return
            add_btn.state(["!disabled"])
            for (iid, vals), (_, before) in zip(first_block, originals):
                changed = vals[:nf] != list(before)[:nf]
                pv.insert("", "end", values=["now"] + [str(v) for v in vals[:nf]],
                          tags=("chg" if changed else "now",))
            for r, vals in new[:SHOW]:
                pv.insert("", "end", values=[f"+{r}"] + [str(v) for v in vals[:nf]], tags=("new",))
            kids = pv.get_children()
            if kids:
                pv.see(kids[-1])  # keep the latest new row in view
            more =f" (showing the first {SHOW})" if len(new) > SHOW else ""
            pinfo.config(text=f"Adds {len(new)} row(s) after the selection{more}.", style="Hint.TLabel")

        def ok(*_):
            try:
                first_block, new_rows = plan()
            except ValueError as e:
                messagebox.showerror("Iterate", str(e), parent=win)
                return
            cols = [c for c in self.tpl.fields if checks[c].get()]
            self._iter_count = count.get()
            self._iter_cols = dict(getattr(self, "_iter_cols", {}), **{self.tpl.name: cols})
            self._iter_rack, self._iter_rstep = rack_on.get(), rstep.get()
            self._push()
            for (iid, vals), (_, before) in zip(first_block, originals):
                if vals != before:
                    self.tree.item(iid, values=vals)
            pos = self.tree.index(sel[-1]) + 1
            new = []
            for _, vals in new_rows:
                new.append(self.tree.insert("", pos, values=vals))
                pos += 1
            win.destroy()
            self.tree.selection_set(new)
            self.tree.see(new[-1])
            self.update_preview()
            self.say(f"Added {len(new)} row(s). Ctrl+Z to undo.")

        win.bind("<Return>", ok)
        add_btn = ttk.Button(win, text="Add rows", command=ok)
        add_btn.grid(row=7, column=0, columnspan=4, pady=8)
        for var in [count, step, rack_on, rstep, rstart] + list(checks.values()):
            var.trace_add("write", refresh)
        refresh()
        attach_tips(win, {ce: "How many new copies of the selected block to add.",
                          cf: "Columns whose last number counts up (others are copied as they are)."})
        ce.focus_set()
        ce.selection_range(0, "end")

    # ---------------------------------------------------------- preview / generate
    def records(self):
        return build_records(self.tpl.fields, self.rows(), self._racks_for_print(),
                             self.v["rack_prefix"].get(), self.v["copies"].get(), self.v["order"].get())

    def update_preview(self):
        if not hasattr(self, "prev") or not self.tpl:
            return
        self.prev.delete(*self.prev.get_children())
        try:
            recs = self.records()
        except (ValueError, KeyError):
            self.count_lbl.config(text="Check the copies / racks values")
            return
        for i, r in enumerate(recs[:1000]):
            self.prev.insert("", "end", values=[r[f] for f in self.tpl.fields] + [r["Copy"]],
                             tags=("stripe",) if i % 2 else ())
        self._style_rows()
        self._sync_checks()
        rows = self.rows()
        rk = sum(1 for r in rows if any("{rack" in r.get(f, "") for f in self.tpl.fields))
        extra = f"  •  {rk} row(s) repeat per rack" if rk else "  •  no {rack} used"
        tiny = 0
        r = getattr(self, "renderer", None)
        if r:
            try:
                sizes = sorted(r.smallest_text_pt(rec) for rec in recs[:400])
                typical = sizes[len(sizes) // 2] if sizes else 0  # what this label normally prints at
                tiny = sum(1 for v in sizes if v < 2.6 or v < typical * 0.6)
            except Exception:  # noqa: BLE001 - only a hint
                tiny = 0
        if tiny:
            extra += f"  •  ⚠ {tiny} label(s) with long text that prints very small — shorten it"
        self.count_lbl.config(text=f"{len(recs)} labels from {len(rows)} row(s){extra}")
        self._recs = recs
        self._schedule_render()

    def _main_tips(self):
        """Hover info for the main window."""
        tips = {
            self.tpl_cb: "The label layout to fill. Every .lbx in the template folder is listed; "
                         "its database fields become the table columns.",
            self.preset_cb: "Saved batches for this template (Basic starter first). Picking one loads its rows "
                            "and settings.",
            self.rack_cb: "Print/generate just one rack from the range, or All racks.",
            self.filter_ent: "Show only rows containing all the words typed (Ctrl+F). Generate and Print "
                             "still use every row.",
            self.all_chk: TABLE_TIP,
            self.sel_info: TABLE_TIP,
            self.cv: "Preview of every label. Click one to select its row; wheel or touchpad to scroll.",
            self.tpl_info: "Tape width, label length and number of fields of the selected template.",
        }
        # the batch-setting fields by their variables
        for w in self.winfo_children():
            pass
        def find_entries(w, out):
            for c in w.winfo_children():
                try:
                    var = str(c.cget("textvariable"))
                except (tk.TclError, AttributeError):
                    var = ""
                if var:
                    out.setdefault(var, c)
                find_entries(c, out)
            return out
        by_var = find_entries(self, {})
        for key, text in (("racks", "Racks to make labels for: 01-04, 12-09 (counts down) or 1,3,7. Rows with "
                                    "{rack} repeat for each; {rack+1} = next rack (shared switch)."),
                          ("rack_prefix", "Put in front of the rack number: R -> R01."),
                          ("copies", "How many of each label. 2 = one for each end of the cable."),
                          ("base_name", "File name for Generate (the .lbx and its _DATABASE_ .csv)."),
                          ("out_dir", "Folder generated label files are saved to.")):
            w = by_var.get(str(self.v[key]))
            if w is not None:
                tips[w] = text
        attach_tips(self, tips)

    def _set_icon(self):
        """nulabel.ico for this window and every dialog (bundled inside the .exe)."""
        here = os.path.dirname(os.path.abspath(__file__))
        for d in (getattr(sys, "_MEIPASS", None), here, HERE, os.path.join(HERE, "source")):
            if d and os.path.exists(os.path.join(d, "nulabel.ico")):
                try:
                    self.iconbitmap(default=os.path.join(d, "nulabel.ico"))
                except tk.TclError:
                    pass
                return

    DEFAULT_SPLIT = 0.6  # table : preview = 60 : 40

    def _restore_window(self):
        """Last window size/position (kept on screen), else a large default."""
        st = load_settings()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        geo = st.get("window_geometry", "")
        m = re.fullmatch(r"(\d+)x(\d+)([+-]-?\d+)([+-]-?\d+)", geo or "")
        if m:
            w, h, x, y = int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))
            w, h = min(w, sw), min(h, sh)
            x, y = max(0, min(x, sw - 200)), max(0, min(y, sh - 120))
            self.geometry(f"{w}x{h}+{x}+{y}")
        else:
            w, h = min(1600, int(sw * 0.9)), min(940, int(sh * 0.88))
            self.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 3)}")
        if st.get("window_zoomed"):
            self.after(50, lambda: self.state("zoomed"))
        self._split = st.get("window_split", self.DEFAULT_SPLIT)
        try:
            self._split = min(0.8, max(0.3, float(self._split)))
        except (TypeError, ValueError):
            self._split = self.DEFAULT_SPLIT
        self._split_applied = False

    # ---------------------------------------------------------- continue where you left off
    def _session(self):
        return {"template": self.tpl.name if self.tpl else "", "preset": self.preset_var.get(),
                "settings": {k: v.get() for k, v in self.v.items() if k != "out_dir"},
                "rack_pick": self.rack_pick.get() if hasattr(self, "rack_pick") else "All racks",
                "rows": self.rows()}

    def _save_session(self):
        """Remember the table as it is now, so closing the program (or a crash) loses nothing."""
        if not self.tpl:
            return
        try:
            data = self._session()
        except tk.TclError:
            return
        if data != getattr(self, "_session_saved", None):
            save_settings(session=data)
            self._session_saved = data

    def _autosave_tick(self):
        self._save_session()
        self.after(20000, self._autosave_tick)

    def _restore_session(self):
        """Startup: bring back the table, template and batch settings from the last time."""
        d = load_settings().get("session")
        if not d or not d.get("rows") or d.get("template", "") + ".lbx" not in list_templates():
            return
        try:
            if not self.tpl or self.tpl.name != d["template"]:
                self.tpl_var.set(d["template"])
                self.load_template(d["template"], keep_rows=False)
            mine = self._order_presets()
            if d.get("preset") in mine:
                self.preset_var.set(d["preset"])
            for k, var in self.v.items():
                if k in d.get("settings", {}):
                    var.set(d["settings"][k])
            self.set_rows(d["rows"])
            self._refresh_rack_list()
            if d.get("rack_pick") in self.rack_cb["values"]:
                self.rack_pick.set(d["rack_pick"])
                self._rack_changed()
            self.say(f"Restored your table from last time ({len(d['rows'])} row(s)). "
                     "Pick a preset to start from that instead.")
        except (tk.TclError, KeyError, ValueError, TypeError):
            pass

    # ---------------------------------------------------------- help menu / update check
    def _help_menu(self):
        p = self.pal
        m = tk.Menu(self, tearoff=0, background=p["field"], foreground=p["fg"],
                    activebackground=p["select"], activeforeground=p["selectfg"])
        m.add_command(label="Keyboard shortcuts", accelerator="F1", command=self.show_shortcuts)
        m.add_separator()
        m.add_command(label="Check for updates now", command=lambda: self.check_updates(manual=True))
        auto = tk.BooleanVar(value=update_check_allowed())
        locked = os.environ.get("NULABEL_NO_UPDATE_CHECK", "").strip() not in ("", "0")

        def toggle():
            save_settings(update_check=bool(auto.get()))
            self.say("nulabel will check for updates once a day." if auto.get()
                     else "Automatic update checks are off.")
        m.add_checkbutton(label="Check for updates once a day" + ("  (off for this PC)" if locked else ""),
                          variable=auto, command=toggle, state="disabled" if locked else "normal")
        m._auto = auto
        m.add_command(label="Update proxy…", command=self._set_update_proxy)
        m.add_command(label="Open the releases page", command=lambda: self._open_url(RELEASES_URL))
        m.add_separator()
        m.add_command(label=f"nulabel v{VERSION}", state="disabled")
        b = self.help_btn
        try:
            m.tk_popup(b.winfo_rootx(), b.winfo_rooty() + b.winfo_height())
        finally:
            m.grab_release()

    def _open_url(self, url):
        import webbrowser
        webbrowser.open(url)

    def _set_update_proxy(self):
        cur = load_settings().get("update_proxy", "")
        v = simpledialog.askstring(
            "Update proxy", "Only needed if your network can't reach GitHub directly.\n"
                            "Proxy for the update check (host:port), or leave empty to use the Windows "
                            "settings:", initialvalue=cur, parent=self)
        if v is not None:
            save_settings(update_proxy=v.strip())

    def _auto_update_check(self):
        cfg = load_settings()
        if not update_check_allowed(cfg):
            return
        try:
            last = float(cfg.get("update_last", 0))
        except (TypeError, ValueError):
            last = 0
        import time as _t
        if _t.time() - last < UPDATE_EVERY:
            return
        self.check_updates(manual=False)

    def check_updates(self, manual=False):
        """Ask GitHub for the latest version in the background; tell the user only if it is newer
        (or, when asked from the menu, what was found)."""
        if getattr(self, "_upd_running", False):
            return
        self._upd_running = True
        import threading
        import time as _t
        box = {}
        proxy = load_settings().get("update_proxy", "")

        def work():
            try:
                box["res"] = fetch_latest_release(proxy)
            except Exception as e:  # noqa: BLE001 - any failure just means "couldn't check"
                box["err"] = e

        th = threading.Thread(target=work, daemon=True)
        th.start()
        if manual:
            self.say("Checking for updates…")

        def poll():
            if th.is_alive():
                self.after(200, poll)
                return
            self._upd_running = False
            if "err" in box:
                if manual:
                    if messagebox.askyesno(
                            "Check for updates",
                            f"Couldn't reach GitHub to check for updates.\n\n({box['err']})\n\n"
                            "If your network needs a proxy, you can set one now. Set a proxy?", parent=self):
                        self._set_update_proxy()
                return  # automatic check: stay quiet and try again another day
            save_settings(update_last=_t.time())
            vt, tag = box["res"]
            if vt > version_tuple(VERSION):
                if manual or load_settings().get("update_skip") != tag:
                    self._update_found(tag)
            elif manual:
                messagebox.showinfo("Check for updates", f"nulabel v{VERSION} is the latest version.", parent=self)
        self.after(200, poll)

    def _update_found(self, tag):
        win = self._toplevel()
        win.title("Update available")
        win.resizable(False, False)
        ttk.Label(win, text=f"nulabel {tag.lstrip('v')} is available.", font=("Segoe UI", 11, "bold")).pack(
            anchor="w", padx=14, pady=(14, 2))
        ttk.Label(win, text=f"You have v{VERSION}. The release page has the setup and the zip, and what's new.\n"
                            "nulabel doesn't download anything itself.", justify="left").pack(
            anchor="w", padx=14, pady=(0, 10))
        bf = ttk.Frame(win)
        bf.pack(fill="x", padx=14, pady=(0, 14))

        def go():
            self._open_url(RELEASES_URL)
            win.destroy()

        def skip():
            save_settings(update_skip=tag)
            win.destroy()
        ttk.Button(bf, text="Open the release page", command=go).pack(side="left")
        ttk.Button(bf, text="Skip this version", command=skip).pack(side="left", padx=6)
        ttk.Button(bf, text="Later", command=win.destroy).pack(side="left")
        win.bind("<Escape>", lambda e: win.destroy())

    def show_shortcuts(self):
        messagebox.showinfo("nulabel shortcuts", (
            "TABLE\n"
            "Double-click / F2 / Enter\tedit a cell (Tab = next cell)\n"
            "Right-click\t\tmenu for the row(s)\n"
            "Ctrl+C / Ctrl+X / Ctrl+V\tcopy / cut / paste rows (works with Excel)\n"
            "Ctrl+D / Del\t\tduplicate / delete rows\n"
            "Ctrl+I\t\t\tIterate (continue a series)\n"
            "Ctrl+H\t\t\tFind and replace\n"
            "Ctrl+R\t\t\tRules (change many labels)\n"
            "Ctrl+F\t\t\tSearch\n"
            "Ctrl+Z / Ctrl+Y\t\tUndo / Redo\n\n"
            "SELECTING\n"
            "Tick boxes, Ctrl+click\tadd / remove a row\n"
            "Shift+click\t\ta range\n"
            "Alt+click a cell\t\tevery row with the same value\n"
            "Ctrl+A / Esc\t\tall / none\n"
            "Space, Shift+\u2191/\u2193\ttick the current row / extend\n\n"
            "F1\t\t\tthis list"))

    def _on_close(self):
        self._save_session()
        try:
            zoomed = self.state() == "zoomed"
            data = {"window_zoomed": zoomed}
            if not zoomed:
                data["window_geometry"] = self.geometry()
            b = getattr(self, "body", None)
            if b and b.winfo_width() > 300:
                data["window_split"] = round(b.sashpos(0) / b.winfo_width(), 3)
            save_settings(**data)
        except (tk.TclError, OSError):
            pass
        self.destroy()

    def _fix_sash(self, tries=10):
        """First layout: put the divider at the remembered / default split (60 % table).
        Later (e.g. a wide 24-column template): never let the table be squeezed below 35 %."""
        b = getattr(self, "body", None)
        if not b:
            return
        w = b.winfo_width()
        if w < 300:  # not laid out yet
            if tries:
                self.after(100, lambda: self._fix_sash(tries - 1))
            return
        try:
            if not self._split_applied:
                b.sashpos(0, int(w * self._split))
                self._split_applied = True
            elif b.sashpos(0) < w * 0.35:
                b.sashpos(0, int(w * self.DEFAULT_SPLIT))
        except tk.TclError:
            pass

    _MUTED = re.compile(r"not\s*use|spare|empty|unused|n/?a\b|reserved", re.I)

    def _style_rows(self):
        """Stripe the table, grey out spare / NOT USE rows and flag duplicate switch ports."""
        if not self.tpl or not hasattr(self, "tree"):
            return
        if hasattr(self, "empty_hint"):  # friendly pointer to the import buttons when the table is empty
            if self.all_iids():
                self.empty_hint.place_forget()
            else:
                self.empty_hint.place(relx=0.5, rely=0.45, anchor="center")
        nf = len(self.tpl.fields)
        key_col = 0  # first column = the switch port / outlet / identifier
        counts = {}
        for iid in self.all_iids():
            v = str((self.tree.item(iid, "values") or [""])[key_col]).strip()
            if v and not v.isdigit():  # named ports (SW1.45); plain outlet numbers repeat per PDU
                counts[v] = counts.get(v, 0) + 1
        for i, iid in enumerate(self.tree.get_children()):
            vals = [str(v) for v in self.tree.item(iid, "values")[:nf]]
            tags = []
            if i % 2:
                tags.append("stripe")
            filled = [v for v in vals[1:] if v.strip()]
            key = vals[0].strip() if vals else ""
            if key and counts.get(key, 0) > 1:
                tags.append("dup")
            elif (filled and all(self._MUTED.search(v) for v in filled)) or (vals and not any(v.strip() for v in vals)):
                tags.append("muted")
            self.tree.item(iid, tags=tags)
        for g in (getattr(self, "tree_grid", None), getattr(self, "prev_grid", None)):
            if g:
                g.schedule()

    # ---------------------------------------------------------- label view
    def _schedule_render(self):
        if not hasattr(self, "cv"):
            return
        if self._render_job:
            self.after_cancel(self._render_job)
        self._render_job = self.after(150, self.render_labels)

    def render_labels(self):
        self._render_job = None
        cv = self.cv
        cv.delete("all")
        self._label_boxes = []
        if not self.tpl or not getattr(self, "renderer", None):
            return
        r = self.renderer
        recs = getattr(self, "_recs", [])
        cw = max(200, cv.winfo_width())
        ch = max(150, cv.winfo_height())
        gap, cap = 14, 16
        z = self.zoom.get()
        if z == "Fit":  # every label in view, as big as possible; scroll only if they'd get too small to read
            s = fit_scale(max(1, len(recs)), r.W, r.H, cw - 2 * gap, ch - 2 * gap, gap, gap, cap,
                          smin=readable_scale(r.W, r.H), smax=12)
        else:
            s = int(z.rstrip("%")) / 100 * 96 / 72  # 100% = actual size on a 96-dpi screen
        lw, lh = r.W * s, r.H * s
        per_row = max(1, int((cw - gap) // (lw + gap)))
        show = recs if recs else [{}]
        cap_font = tkfont.Font(family="Segoe UI", size=8)
        for i, rec in enumerate(show):
            col, row = i % per_row, i // per_row
            x = gap + col * (lw + gap)
            y = gap + row * (lh + gap + cap)
            if recs:
                parts = [f"#{i + 1}"] + ([rec["Rack"]] if rec.get("Rack") else [])                     + ([f"copy {rec['Copy']}"] if rec.get("Copy", 1) > 1 else [])
                while len(parts) > 1 and cap_font.measure("  ".join(parts)) > lw:
                    parts.pop()  # small labels: keep the caption inside its own column
                cv.create_text(x, y, anchor="nw", font=cap_font, fill=self.pal["caption"], text="  ".join(parts))
            r.draw(cv, x, y + cap, s, rec if recs else {f: f"<{f}>" for f in self.tpl.fields})
            self._label_boxes.append((x, y + cap, x + lw, y + cap + lh, i, rec.get("_row", -1)))
        bb = cv.bbox("all")
        if bb:
            cv.configure(scrollregion=(0, 0, bb[2] + gap, bb[3] + gap))
        self._highlight_selected(scroll=False)

    def _highlight_selected(self, scroll=True):
        if not hasattr(self, "cv"):
            return
        self.cv.delete("hl")
        sel = set(self.tree.selection())
        if not sel:
            return
        # rows() skips blank rows; map item -> rows() index
        mapping, n = {}, 0
        for iid in self.all_iids():
            vals = self.tree.item(iid, "values")
            if any(str(v).strip() for v in vals[:len(self.tpl.fields)]):
                mapping[iid] = n
                n += 1
        want = {mapping[i] for i in sel if i in mapping}
        first = None
        for x0, y0, x1, y1, _, ri in self._label_boxes:
            if ri in want:
                self.cv.create_rectangle(x0 - 3, y0 - 3, x1 + 3, y1 + 3, outline="#1a73e8", width=3, tags="hl")
                first = first or (x0, y0)
        if scroll and first:
            bb = self.cv.bbox("all")
            if bb and bb[3] > 0:
                self.cv.yview_moveto(max(0, (first[1] - 30) / bb[3]))

    def _label_clicked(self, e):
        x, y = self.cv.canvasx(e.x), self.cv.canvasy(e.y)
        for x0, y0, x1, y1, i, ri in self._label_boxes:
            if x0 <= x <= x1 and y0 <= y <= y1 and ri >= 0:
                kids = [iid for iid in self.all_iids()
                        if any(str(v).strip() for v in self.tree.item(iid, "values")[:len(self.tpl.fields)])]
                if ri < len(kids):
                    if kids[ri] not in self.tree.get_children():
                        self.filter_var.set("")  # row is hidden by the search: show everything
                        self.apply_filter()
                    self.tree.selection_set(kids[ri])
                    self.tree.see(kids[ri])
                return

    def generate(self):
        if not self.tpl:
            return
        rows = self.rows()
        if not rows:
            messagebox.showwarning("Nothing to do", "Add at least one row.")
            return
        base = re.sub(r'[\\/:*?"<>|]+', "_", self.v["base_name"].get().strip()) or "Labels"
        one = self.rack_pick.get()
        if one != "All racks" and one not in base:
            base = f"{base}_{one}"
        out_dir = self.v["out_dir"].get()
        if os.path.exists(os.path.join(out_dir, base + ".lbx")) and not messagebox.askyesno(
                "Overwrite?", f"{base}.lbx already exists in that folder.\nOverwrite it and its database?"):
            return
        self._write_labels(out_dir, base)

    def print_dialog(self, only_selected=False, resume=None):
        """Print straight to the label printer: every label, cut options, live preview.
        resume = self._last_print: print the rest of that job, from the label after the last good one."""
        import base64
        if not self.tpl or not getattr(self, "renderer", None):
            return
        try:
            recs_all = resume["recs"] if resume else self.records()
        except (ValueError, KeyError):
            messagebox.showwarning("Print", "Check the copies / racks values.")
            return
        last = getattr(self, "_last_print", None)
        if not recs_all:
            messagebox.showwarning("Print", "Add at least one row.")
            return
        try:
            printers = list_printers()
        except OSError:
            printers = []
        if not printers:
            messagebox.showerror("Print", "No printers are installed. Install the Brother label printer driver first.")
            return
        mapping, n = {}, 0
        for iid in self.all_iids():
            if any(str(v).strip() for v in self.tree.item(iid, "values")[:len(self.tpl.fields)]):
                mapping[iid] = n
                n += 1
        sel_rows = {mapping[i] for i in self.tree.selection() if i in mapping}
        recs_sel = [rc for rc in recs_all if rc.get("_row") in sel_rows]
        r = resume["renderer"] if resume else self.renderer
        tape_mm, len_mm = r.tape_pt / 72 * 25.4, r.length_pt / 72 * 25.4
        st = load_settings()

        def saved_base(printer):
            b64 = st.get("printer_devmode", {}).get(printer)
            try:
                return base64.b64decode(b64) if b64 else None
            except ValueError:
                return None

        win = self._toplevel(maximizable=True)
        win.title("Resume printing" if resume else "Print labels")
        win.minsize(820, 520)
        win.geometry("980x620")
        left = ttk.Frame(win, padding=(12, 10, 6, 10))
        left.pack(side="left", fill="y")
        right = ttk.LabelFrame(win, text="Print preview — as it comes out of the printer", padding=6)
        right.pack(side="left", fill="both", expand=True, padx=(6, 12), pady=10)
        pad = dict(pady=3)

        ttk.Label(left, text=resume["name"] if resume else f"{self.tpl.name}",
                  font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(left, text=f"Tape {tape_mm:.0f} mm  •  label {len_mm:.0f} mm", style="Hint.TLabel").pack(anchor="w")

        pf = ttk.Frame(left)
        pf.pack(fill="x", pady=(10, 2))
        ttk.Label(pf, text="Printer:").pack(side="left")
        want = resume["printer"] if resume else st.get("printer")
        pv = tk.StringVar(value=want if want in printers else printers[0])
        pcb = ttk.Combobox(pf, textvariable=pv, values=printers, state="readonly", width=28)
        pcb.pack(side="left", padx=4)

        which = tk.StringVar(value="sel" if recs_sel and (only_selected or st.get("print_which") == "sel")
                             else "all")
        wf = ttk.LabelFrame(left, text="Labels to print", padding=6)
        wf.pack(fill="x", **pad)
        good_v = tk.StringVar(value="0")

        def good():
            """Resume: how many labels came out fine."""
            try:
                return max(0, min(len(recs_all) - 1, int(good_v.get())))
            except ValueError:
                return 0

        def chosen():
            """The labels this window prints."""
            if resume:
                return recs_all[good():]
            return recs_all if which.get() == "all" else recs_sel

        if resume:
            good_v.set(str(max(0, min(len(recs_all) - 1, resume["shown"]))))
            gf = ttk.Frame(wf)
            gf.pack(anchor="w")
            ttk.Label(gf, text="Last good label:").pack(side="left")
            sp_good = ttk.Spinbox(gf, from_=0, to=len(recs_all) - 1, width=5, textvariable=good_v)
            sp_good.pack(side="left", padx=6)
            ttk.Label(gf, text=f"of {len(recs_all)}").pack(side="left")
            res_lbl = ttk.Label(wf, text="", wraplength=330, justify="left")
            res_lbl.pack(anchor="w", pady=(4, 0))
            ttk.Label(wf, style="Hint.TLabel", wraplength=330, justify="left", text=(
                "Check the labels that came out and set the last one that is complete (0 = none). The number is "
                "nulabel's best guess.")).pack(anchor="w", pady=(2, 0))

            def good_changed(*_):
                g, tot = good(), len(recs_all)
                res_lbl.config(text=f"Prints label {g + 1} to {tot} ({tot - g} label(s))." if tot - g > 1
                               else f"Prints label {tot} only.")
                redraw()
            good_v.trace_add("write", good_changed)
        else:
            ttk.Radiobutton(wf, text=f"All labels ({len(recs_all)})", value="all", variable=which,
                            command=lambda: redraw()).pack(anchor="w")
            rb = ttk.Radiobutton(wf, text=f"Only the selected rows ({len(recs_sel)} labels)", value="sel",
                                 variable=which, command=lambda: redraw())
            rb.pack(anchor="w")
            if not recs_sel:
                rb.state(["disabled"])
            if last:
                ttk.Button(wf, text="Resume last print…", command=lambda: (
                    win.destroy(), self.print_dialog(resume=last))).pack(anchor="w", pady=(4, 0))

        # cut options (defaults: last used for this printer, else the driver's own settings)
        cf = ttk.LabelFrame(left, text="Cutting", padding=6)
        cf.pack(fill="x", **pad)
        cv = {"auto": tk.BooleanVar(), "every": tk.StringVar(value="1"), "half": tk.BooleanVar(),
              "chain": tk.BooleanVar(), "trim": tk.BooleanVar()}
        row1 = ttk.Frame(cf)
        row1.pack(anchor="w")
        cb_auto = ttk.Checkbutton(row1, text="Auto cut every", variable=cv["auto"], command=lambda: redraw())
        cb_auto.pack(side="left")
        sp_every = ttk.Spinbox(row1, from_=1, to=99, width=4, textvariable=cv["every"], command=lambda: redraw())
        sp_every.pack(side="left", padx=4)
        ttk.Label(row1, text="label(s)").pack(side="left")
        cb_half = ttk.Checkbutton(cf, text="Half cut between labels (backing stays whole)", variable=cv["half"],
                                  command=lambda: redraw())
        cb_half.pack(anchor="w")
        cb_chain = ttk.Checkbutton(cf, text="Chain printing (last label isn't fed/cut — saves tape)",
                                   variable=cv["chain"], command=lambda: redraw())
        cb_chain.pack(anchor="w")
        cb_trim = ttk.Checkbutton(cf, text="Trim tape after data (feed + cut extra tape at end)",
                                  variable=cv["trim"], command=lambda: redraw())
        cb_trim.pack(anchor="w")
        cut_note = ttk.Label(cf, text="", style="Hint.TLabel", wraplength=330, justify="left")
        cut_note.pack(anchor="w", pady=(4, 0))
        cbtns = ttk.Frame(cf)
        cbtns.pack(anchor="w", pady=(4, 0))
        teach_btn = ttk.Button(cbtns, text="Teach cut settings…", command=lambda: teach())
        teach_btn.pack(side="left", padx=(0, 6))
        ttk.Button(cbtns, text="Printer preferences…", command=lambda: prefs()).pack(side="left")
        opt_widgets = {"auto": (cb_auto, sp_every), "half": (cb_half,), "chain": (cb_chain,), "trim": (cb_trim,)}
        cv["every"].trace_add("write", lambda *a: redraw())
        tape_warn = ttk.Label(left, text="", style="Err.TLabel", wraplength=340, justify="left")
        tape_warn.pack(anchor="w")
        state = {"supported": False, "profile": None, "tape_ok": True}

        def load_cut_defaults(*_):
            printer = pv.get()
            try:
                dm = driver_devmode(printer, saved_base(printer))
                prof = load_cut_profile(printer, dm)
                drv = read_cut_options(dm, prof) if prof else None
            except Exception:  # noqa: BLE001
                prof, drv = None, None
            state["profile"], state["supported"] = prof, bool(prof)
            last = st.get("cut", {}).get(printer)
            c = last or drv or {"auto": True, "every": 1, "half": False, "chain": False, "trim": False}
            has = set(prof["options"]) if prof else set()
            for k in ("auto", "half", "chain", "trim"):
                cv[k].set(bool(c.get(k)) and k in has)
            cv["every"].set(str(c.get("every", 1)))
            for k, ws in opt_widgets.items():
                ok = k in has and not (k == "auto" and False)
                for w in ws:
                    w.state(["!disabled"] if ok else ["disabled"])
            if prof and prof.get("every") is None:
                sp_every.state(["disabled"])
            # does this printer take this tape width at all?
            form, problem = pick_paper_form(printer, r.tape_pt, r.paper_format)
            state["tape_ok"] = not problem
            tape_warn.config(text=("⚠ " + problem) if problem else "")
            go_btn.state(["!disabled"] if not problem else ["disabled"])
            driver = printer_info(printer)[0] or printer
            if prof:
                missing = [n for k, n in (("half", "half cut"), ("chain", "chain printing"), ("trim", "trim"))
                           if k not in has]
                cut_note.config(text=(
                    f"Cut settings for {driver} ({'built in' if 'built in' in prof.get('source', '') else 'taught'}). "
                    "They apply to this print only — your saved Windows printer settings aren't changed."
                    + (f" This model has no {', '.join(missing)}." if missing else "")))
                teach_btn.config(text="Re-teach cut settings…")
            else:
                is_brother = bool(re.search(r"brother|\bPT-|\bQL-|\bTD-", driver, re.I))
                cut_note.config(text=(
                    f"{driver}: cut settings not taught yet. Click Teach cut settings… once (about a minute) "
                    "and they work from here — saved in printer_profiles\\ for everyone using this folder. "
                    "Until then the printer's own settings are used (or Printer preferences…)."
                    if is_brother else
                    f"{driver} isn't a Brother label printer, so cutting is up to that printer."))
                teach_btn.config(text="Teach cut settings…")
                teach_btn.state(["!disabled"] if is_brother else ["disabled"])
            redraw()

        def teach():
            """One-time per printer model: learn where its driver keeps each cut option by
            opening the driver's own Printing Preferences and diffing what it saves."""
            printer = pv.get()
            hwnd = int(win.wm_frame(), 16)
            steps = [
                ("baseline", "Step 1 of 6", "In the printer window that opens, UNTICK every cut option you see "
                 "(Auto Cut, Half Cut, Chain Printing, Trim tape after data, Special Tape), set "
                 "'Auto Cut every … labels' to 1 if it is shown, then click OK."),
                ("auto", "Step 2 of 6", "Tick ONLY 'Auto Cut' (leave the number at 1), then click OK."),
                ("half", "Step 3 of 6", "Tick ONLY 'Half Cut', then click OK.\n(Cancel if this printer has no Half Cut.)"),
                ("chain", "Step 4 of 6", "Tick ONLY 'Chain Printing', then click OK.\n(Cancel if it has no Chain Printing.)"),
                ("trim", "Step 5 of 6", "Tick ONLY 'Trim tape after data', then click OK.\n(Cancel if it has no such option.)"),
                ("every", "Step 6 of 6", "Tick 'Auto Cut' and set it to every 3 labels, then click OK.\n"
                 "(Cancel if there is no 'every … labels' number.)"),
            ]
            if not messagebox.askokcancel(
                    "Teach cut settings",
                    f"This teaches the tool where '{printer_info(printer)[0] or printer}' keeps its cut settings.\n\n"
                    "The printer's own settings window opens 6 times. Each time, change only what the next "
                    "message says and click OK. Nothing is printed and your saved printer settings aren't changed.",
                    parent=win):
                return
            caps, baseline = {}, None
            for key, title, text in steps:
                messagebox.showinfo(f"Teach cut settings — {title}", text, parent=win)
                got = driver_preferences_dialog(printer, baseline if key != "baseline" else saved_base(printer), hwnd)
                if key == "baseline":
                    if not got:
                        return
                    baseline = got
                    continue
                if got and key != "every" and got == baseline:
                    messagebox.showwarning("Teach cut settings", "Nothing changed in that step, so it was skipped.",
                                           parent=win)
                    got = None
                caps[key] = got
            every_cap = caps.pop("every", None)
            prof = learn_cut_profile(printer, baseline, caps, every_cap)
            if not prof["options"]:
                messagebox.showerror("Teach cut settings", "No cut settings were detected, so nothing was saved.",
                                     parent=win)
                return
            # sanity check: writing each learned option into the baseline must give what the driver saved
            for k, cap in caps.items():
                if cap and k in prof["options"]:
                    test = bytearray(baseline)
                    apply_cut_options(test, {kk: kk == k for kk in CUT_OPTIONS} | {"every": 1}, prof)
                    pd, ex = _dm_layout(baseline)
                    if bytes(test[pd:pd + ex]) != bytes(cap[pd:pd + ex]):
                        prof["options"].pop(k, None)
            try:
                path = save_cut_profile(prof)
            except OSError as ex:
                messagebox.showerror("Teach cut settings", f"Couldn't save the profile:\n{ex}", parent=win)
                return
            found = ", ".join(n for k, n in (("auto", "auto cut"), ("half", "half cut"), ("chain", "chain printing"),
                                             ("trim", "trim")) if k in prof["options"])
            messagebox.showinfo("Teach cut settings",
                                f"Learned: {found}" + (", every N labels" if prof.get("every") is not None else "")
                                + f".\n\nSaved as {os.path.basename(path)} in printer_profiles\\.", parent=win)
            cutd = st.get("cut", {}); cutd.pop(printer, None); st["cut"] = cutd
            save_settings(cut=cutd)
            load_cut_defaults()

        def cut_now():
            try:
                every = max(1, min(99, int(cv["every"].get())))
            except ValueError:
                every = 1
            return {"auto": cv["auto"].get(), "every": every, "half": cv["half"].get(),
                    "chain": cv["chain"].get(), "trim": cv["trim"].get()}

        def prefs():
            printer = pv.get()
            got = driver_preferences_dialog(printer, saved_base(printer), int(win.wm_frame(), 16))
            if got:
                allp = st.get("printer_devmode", {})
                allp[printer] = base64.b64encode(got).decode()
                st["printer_devmode"] = allp
                save_settings(printer_devmode=allp)
                prof = load_cut_profile(printer, got)
                if prof:  # show what was picked there
                    c = read_cut_options(got, prof)
                    cutd = st.get("cut", {}); cutd[printer] = c; st["cut"] = cutd
                    save_settings(cut=cutd)
                load_cut_defaults()

        # ---- what is in the printer right now
        tf = ttk.LabelFrame(left, text=f"Tape in the printer — these labels need {tape_mm:.0f} mm", padding=6)
        tf.pack(fill="x", **pad)
        tape_lbl = ttk.Label(tf, text="Checking…", wraplength=330, justify="left")
        tape_lbl.pack(anchor="w")
        bat_lbl = ttk.Label(tf, text="", wraplength=330, justify="left")  # packed when the printer tells
        left_lbl = ttk.Label(tf, text="", wraplength=330, justify="left")
        tbf = ttk.Frame(tf)
        tbf.pack(anchor="w", pady=(4, 0))
        ttk.Button(tbf, text="Check again", command=lambda: check_tape()).pack(side="left")
        new_btn = ttk.Button(tbf, text="New cassette", command=lambda: new_cassette())
        set_btn = ttk.Button(tbf, text="Tape left…", command=lambda: ask_tape_left())

        def show_tape_left():
            """The estimate under the tape line. Hidden while the wrong tape (or none) is loaded."""
            if state.get("printing"):
                return
            recs = chosen()
            if not state.get("tape_known"):
                left_lbl.pack_forget()
                new_btn.pack_forget()
                set_btn.pack_forget()
                state["tape_warn"] = ""
                return
            left_m, full = tape_left(state["tape_key"])
            text, warn = tape_fit(left_m, full, len(recs), len_mm)
            state["tape_warn"] = text if warn else ""
            left_lbl.config(text=("⚠ " if warn else "") + text,
                            style="Err.TLabel" if warn else ("Hint.TLabel" if left_m is None else "TLabel"))
            left_lbl.pack(anchor="w", pady=(2, 0), before=tbf)
            new_btn.pack(side="left", padx=4)
            set_btn.pack(side="left")

        def new_cassette():
            _, full = tape_left(state["tape_key"])
            set_tape_left(state["tape_key"], full, full)
            show_tape_left()
            fit_height()

        def ask_tape_left():
            """Type in a partly used cassette, or a cassette that isn't 8 m long."""
            left_m, full = tape_left(state["tape_key"])
            d = self._toplevel()
            d.title("Tape left")
            d.transient(win)
            d.resizable(False, False)
            lv, fv = tk.StringVar(value="" if left_m is None else f"{left_m:.1f}"), tk.StringVar(value=f"{full:g}")
            for i, (txt, v) in enumerate((("About how many metres are left:", lv), ("A full cassette holds (m):", fv))):
                ttk.Label(d, text=txt).grid(row=i, column=0, sticky="e", padx=8, pady=4)
                en = ttk.Entry(d, textvariable=v, width=8)
                en.grid(row=i, column=1, sticky="w", padx=8, pady=4)
                if not i:
                    d.after(60, en.focus_set)
            ttk.Label(d, style="Hint.TLabel", justify="left", text=(
                "Standard TZe cassettes hold 8 m; the length is on the box.\n"
                "Leave the first box empty if you don't know.")).grid(row=2, column=0, columnspan=2, sticky="w", padx=8)

            def ok(*_):
                try:
                    f = float(fv.get().replace(",", "."))
                    lm = float(lv.get().replace(",", ".")) if lv.get().strip() else None
                    if not 0 < f <= 100 or (lm is not None and not 0 <= lm <= f):
                        raise ValueError
                except ValueError:
                    messagebox.showerror("Tape left", "Type numbers in metres. What is left can't be more than a "
                                                      "full cassette.", parent=d)
                    return
                set_tape_left(state["tape_key"], lm, f)
                close()
                redraw()
                fit_height()

            def close(*_):
                d.destroy()
                win.grab_set()
            b = ttk.Frame(d)
            b.grid(row=3, column=0, columnspan=2, pady=8)
            ttk.Button(b, text="OK", command=ok).pack(side="left", padx=4)
            ttk.Button(b, text="Cancel", command=close).pack(side="left", padx=4)
            d.bind("<Return>", ok)
            d.bind("<Escape>", close)
            d.protocol("WM_DELETE_WINDOW", close)
            d.grab_set()

        def check_tape():
            """Ask the printer which cassette is loaded. Returns (what is wrong, what to do) or None."""
            printer = pv.get()
            tape_lbl.config(text="Checking…", style="TLabel")
            win.update_idletasks()
            status = brother_status(printer)
            problem = tape_problem(status, tape_mm, printer)
            if not state["tape_ok"]:  # no cassette that wide exists for this model
                problem = (f"{printer} can't print {tape_mm:.0f} mm labels.", "Choose another printer at the top.")
            bat = battery_text(status)
            state["low_battery"] = bool(bat and bat[1])
            if bat:
                bat_lbl.config(text=("⚠ " if bat[1] else "🔋 ") + bat[0], style="Err.TLabel" if bat[1] else "TLabel")
                bat_lbl.pack(anchor="w", pady=(2, 0), after=tape_lbl)
            else:
                bat_lbl.pack_forget()
            if problem:
                again = " Then click Check again." if state["tape_ok"] else ""
                tape_lbl.config(text=f"✖ {problem[0]}\n→ {problem[1]}{again}", style="Err.TLabel")
            elif status:
                tape_lbl.config(text=f"✔ Ready: {tape_summary(status)} is loaded.", style="Ok.TLabel")
            else:
                tape_lbl.config(style="Hint.TLabel", text=(
                    f"Can't read the tape from this printer (it is connected by Bluetooth or the network, or isn't "
                    f"a Brother P-touch). Make sure {tape_mm:.0f} mm tape is loaded."))
            state["tape_known"] = not problem
            state["tape_key"] = tape_key(printer, tape_mm, status)
            show_tape_left()
            fit_height()
            return problem

        def fit_height():
            """Keep Print / Cancel in view: the printer's messages can take several lines."""
            win.update_idletasks()
            need = min(left.winfo_reqheight(), win.winfo_screenheight() - 90)
            win.minsize(820, max(520, need))
            if win.state() == "normal" and win.winfo_height() < need:
                y = max(0, min(win.winfo_y(), win.winfo_screenheight() - need - 80))
                win.geometry(f"{win.winfo_width()}x{need}+{win.winfo_x()}+{y}")

        if not resume:
            ttk.Label(left, style="Hint.TLabel", justify="left", wraplength=340, text=(
                f"Copies per label: {self.v['copies'].get()} (set in the main window).")).pack(anchor="w", pady=(6, 2))
        bar = FlowBar(left, track=self.pal["canvas"])
        bar.pack(fill="x", pady=(6, 2))
        info = ttk.Label(left, text="")
        info.pack(anchor="w")
        bf = ttk.Frame(left)
        bf.pack(side="bottom", fill="x", pady=(10, 0))
        go_btn = ttk.Button(bf, text="Print", command=lambda: go())
        go_btn.pack(side="right", padx=(4, 0))
        cancel_btn = ttk.Button(bf, text="Cancel", command=win.destroy)
        cancel_btn.pack(side="right")
        stuck_btn = ttk.Button(bf, text="Tape stuck?", command=lambda: messagebox.showinfo(
            "Tape stuck?", tape_stuck_help(pv.get()), parent=win))
        stuck_btn.pack(side="left")

        # ---- preview: the tape strip with cut / half-cut marks
        tb = ttk.Frame(right)
        tb.pack(fill="x")
        prev_info = ttk.Label(tb, text="")
        prev_info.pack(side="left")
        zoom = tk.StringVar(value="Fit")
        zc = ttk.Combobox(tb, textvariable=zoom, width=6, state="readonly", values=["Fit", "50%", "100%", "150%", "200%"])
        zc.pack(side="right")
        ttk.Label(tb, text="Zoom:").pack(side="right", padx=4)
        zc.bind("<<ComboboxSelected>>", lambda e: redraw())
        cfm = ttk.Frame(right)
        cfm.pack(fill="both", expand=True, pady=(4, 0))
        canvas = tk.Canvas(cfm, background=self.pal["canvas"], highlightthickness=0,
                           yscrollincrement=15, xscrollincrement=15)
        ys = ttk.Scrollbar(cfm, orient="vertical", command=canvas.yview)
        xs = ttk.Scrollbar(cfm, orient="horizontal", command=canvas.xview)
        canvas.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        cfm.rowconfigure(0, weight=1)
        cfm.columnconfigure(0, weight=1)
        legend = ttk.Frame(right)
        legend.pack(anchor="w", pady=(4, 0))
        for color, dash, text in (("#e53935", None, "full cut ✂"), ("#fb8c00", (6, 3), "half cut"),
                                  ("#9e9e9e", (2, 4), "no cut")):
            sw = tk.Canvas(legend, width=30, height=12, highlightthickness=0, background=self.pal["bg"])
            sw.create_line(2, 6, 28, 6, fill=color, width=3, dash=dash)
            sw.pack(side="left")
            tk.Label(legend, text=text, fg=color, bg=self.pal["bg"], font=("Segoe UI", 9, "bold")).pack(
                side="left", padx=(2, 14))
        def redraw(*_, start=0):
            """Draw the strip; start > 0 (while printing) draws only the labels still to come."""
            canvas.delete("all")
            recs = chosen()
            show = recs[start:]
            c = cut_now()
            along_x = r.landscape  # tape feeds along the label's length
            vw, vh = max(200, canvas.winfo_width()), max(200, canvas.winfo_height())
            gap = 14
            x0 = 20 if along_x else 34  # room for the #numbers left of a downward strip
            if zoom.get() == "Fit":  # the whole strip in view, as big as possible (scroll if it'd get unreadable)
                rmin, rmax = readable_scale(r.W, r.H), 10
                if along_x:  # rows of labels; each row has its number captions and cut marks
                    sc = fit_scale(max(1, len(show)), r.W, r.H, vw - 40, vh - 40, gap, gap + 22, smin=rmin, smax=rmax)
                else:  # columns running down; wraps at the bottom of the view
                    sc = fit_scale(max(1, len(show)), r.W, r.H, vw - x0 - 12, vh - 30, gap + 30, gap,
                                   smin=rmin, smax=rmax)
            else:
                sc = int(zoom.get().rstrip("%")) / 100 * 96 / 72
            lw, lh = r.W * sc, r.H * sc
            y0 = 32 if along_x else 20  # room above the first row for the ✂ marks
            x, y = x0, y0
            mark = lambda x0, y0, x1, y1, color, dash: canvas.create_line(x0, y0, x1, y1, fill=color, width=2,
                                                                          dash=dash, tags=(f"L{i}",))
            for i, rec in enumerate(show, start):
                # wrap the tape onto a new row/column when it reaches the edge of the view
                if along_x and x > x0 and x + lw > vw - 20:
                    x, y = x0, y + lh + gap + 22
                elif not along_x and y > y0 and y + lh > vh - 10:
                    x, y = x + lw + gap + 30, y0
                lt = ("p", f"L{i}")
                r.draw(canvas, x, y, sc, rec, tag=lt)
                canvas.create_text((x + 3, y - 3) if along_x else (x - 4, y + 3),
                                   anchor="sw" if along_x else "ne", text=f"#{i + 1 + (good() if resume else 0)}",
                                   fill=self.pal["caption"], font=("Segoe UI", 8), tags=(f"L{i}", f"N{i}"))
                last = i == len(recs) - 1
                if last:
                    if c["chain"] and not c["trim"]:
                        kind = "chain"
                    else:
                        kind = "full" if (c["auto"] or c["trim"]) else "none"
                elif c["auto"] and (i + 1) % c["every"] == 0:
                    kind = "full"
                elif c["half"]:
                    kind = "half"
                else:
                    kind = "none"
                if along_x:
                    cx = x + lw + gap / 2
                    seg = (cx, y - 8, cx, y + lh + 8)
                    x += lw + gap
                else:
                    cy = y + lh + gap / 2
                    seg = (x - 8, cy, x + lw + 8, cy)
                    y += lh + gap
                if kind == "full":
                    mark(*seg, "#e53935", None)
                    canvas.create_text(seg[0] + (0 if along_x else -2), seg[1] - (2 if along_x else 0),
                                       text="✂", fill="#e53935", anchor="s" if along_x else "e",
                                       font=("Segoe UI Symbol", 10), tags=(f"L{i}",))
                elif kind == "half":
                    mark(*seg, "#fb8c00", (6, 3))
                elif kind == "none":
                    mark(*seg, "#9e9e9e", (2, 4))
                else:  # chain: stays in the printer until the next job pushes it out
                    canvas.create_text(seg[0] + (6 if along_x else 0), seg[1] + (lh / 2 + 8 if along_x else 4),
                                       anchor="w" if along_x else "n", fill=self.pal["caption"],
                                       font=("Segoe UI", 8, "italic"),
                                       text="chain: last label stays in the\nprinter until the next print")
            fulls = sum(1 for i in range(len(recs)) if (c["auto"] and (i + 1) % c["every"] == 0 and i < len(recs) - 1))
            pieces = fulls + (0 if (c["chain"] and not c["trim"]) else 1) if (c["auto"] or c["trim"] or not c["chain"]) else 1
            show_tape_left()
            metres = tape_job_m(len(recs), len_mm)
            tape_txt = (f"  •  about {metres:.1f} m of tape" if metres >= 1 else f"  •  about {metres * 100:.0f} cm of tape")
            full = tape_left(state["tape_key"])[1] if state.get("tape_key") else CASSETTE_M
            if metres > full:
                tape_txt += f" — more than one {full:g} m cassette ({metres / full:.1f})"
            prev_info.config(text=(f"{len(recs)} label(s)  •  about {pieces} cut piece(s)"
                                   if state["supported"] else f"{len(recs)} label(s)  •  cutting set by the printer")
                                  + tape_txt)
            bb = canvas.bbox("all")
            if bb:
                canvas.configure(scrollregion=(0, 0, bb[2] + 30, bb[3] + 30))

        def on_resize(_e):
            if zoom.get() != "Fit":
                return
            if state.get("printing"):
                state["relayout"] = True  # the print animation re-flows when no label is mid-fade
            else:
                redraw()
        canvas.bind("<Configure>", on_resize)
        pcb.bind("<<ComboboxSelected>>", load_cut_defaults)

        def go():
            recs = chosen()
            printer = pv.get()
            c = cut_now()
            # 1. earlier jobs stuck in the queue would hold this one back
            stuck = [j for j in print_jobs(printer) if j["status"] & JOB_STUCK]
            if stuck:
                names = ", ".join(f"'{j['doc']}'" for j in stuck[:3]) + ("…" if len(stuck) > 3 else "")
                ans = messagebox.askyesnocancel(
                    "Earlier print job is stuck",
                    f"{len(stuck)} earlier print job(s) are stuck in '{printer}' ({names}).\n"
                    "New labels won't print until they are gone.\n\n"
                    "Yes = cancel the stuck job(s) and print these labels\n"
                    "No = leave them and print anyway", parent=win)
                if ans is None:
                    return
                if ans:
                    for j in stuck:
                        control_job(printer, j["id"], "delete")
                    win.after(1500)
            # 2. the right cassette must be loaded: say exactly what is wrong and what is needed
            while True:
                problem = check_tape()
                if not problem:
                    break
                if not messagebox.askretrycancel(
                        "Can't print yet", f"{problem[0]}\n\nTo continue: {problem[1]}\n\n"
                        "Click Retry when that is done, or Cancel to stop.", parent=win, icon="warning"):
                    return
            low = ("\n\nThe printer's battery is low and the power adapter isn't connected, so it may stop "
                   "part-way.") if state.get("low_battery") else ""
            if resume:  # the first try used less tape than was counted
                self._tape_correct(resume.get("tape"), good() - resume["off"] + 1)
            show_tape_left()
            if state.get("tape_warn"):
                low += "\n\n" + state["tape_warn"]
            if not messagebox.askyesno("Print labels", f"Print {len(recs)} label(s) on '{printer}'?{low}", parent=win):
                return
            save_settings(printer=printer, **({} if resume else {"print_which": which.get()}))
            if state["supported"]:
                cutd = st.get("cut", {}); cutd[printer] = c; st["cut"] = cutd
                save_settings(cut=cutd)
            bar.configure(maximum=len(recs), value=0)
            go_btn.state(["disabled"])

            def step(i, total):
                bar.configure(value=i)
                info.config(text=f"Sending label {i} of {total} to the printer…")
                win.update()

            doc = self.v["base_name"].get() or "Labels"
            gp = GdiLabelPrinter(r)
            try:
                done = gp.print_records(printer, recs, doc_name=doc, progress=step,
                                        cut=c if state["supported"] else None, base=saved_base(printer))
            except Exception as ex:  # noqa: BLE001
                go_btn.state(["!disabled"])
                problem = tape_problem(brother_status(printer), tape_mm, printer)
                messagebox.showerror("Print", (f"{problem[0]}\n\nTo continue: {problem[1]}" if problem
                                               else f"Printing failed:\n{ex}"), parent=win)
                return
            self.say(f"Sent {done} label(s) to {printer} — printing…")
            # counted now, so it is right even if nulabel is closed; given back if the job is stopped
            use_tape(state["tape_key"], tape_job_m(done, len_mm))
            job_id = getattr(gp, "job_id", 0)
            self._tape_jobs = getattr(self, "_tape_jobs", {})
            tj = {"key": state["tape_key"], "len": len_mm, "n": done, "left": tape_left(state["tape_key"])[0]}
            self._tape_jobs[(printer, job_id or doc)] = tj
            # kept for "Resume last print…": the whole list, where this run started and how far it is
            off = good() if resume else 0
            state["job"] = self._last_print = {
                "recs": recs_all if resume else recs, "renderer": r, "printer": printer, "off": off, "shown": off,
                "name": resume["name"] if resume else self.tpl.name, "tape": tj, "job_id": job_id, "doc": doc}
            show_printing(printer, getattr(gp, "job_id", 0), doc, done, c)

        def show_printing(printer, job_id, doc, n, c):
            """Keep the window open while the labels come out: the label being printed pulses, printed
            labels fade away, and the window closes when all are done. The spooler only says when the
            whole job has left the queue, so the label in progress is estimated from the tape speed."""
            import time
            state["printing"] = True
            redraw()  # fresh layout, then freeze it (no relayout while printing)

            def disable(w):
                for ch in w.winfo_children():
                    if ch not in (cancel_btn, stuck_btn):
                        try:
                            ch.state(["disabled"])
                        except (AttributeError, tk.TclError):
                            pass
                    disable(ch)
            disable(left)
            info.state(["!disabled"])  # messages here must stand out
            zc.state(["disabled"])
            cancel_btn.config(text="Close", command=lambda: leave())
            go_btn.config(text="Cancel print", command=lambda: cancel_print())
            go_btn.state(["!disabled"])
            win.protocol("WM_DELETE_WINDOW", lambda: leave())
            win.bind("<Escape>", lambda e: leave())
            bar.configure(maximum=n, value=0)
            bg = [v // 257 for v in canvas.winfo_rgb(self.pal["canvas"])]
            accent = self.pal["select"]
            # seconds per label: the PT-P910BT feeds ~40-60 mm/s, the PT-2700 only 10; a cut adds about a second
            speed = 10.0 if re.search(r"PT-27\d\d", f"{printer} {printer_info(printer)[0]}", re.I) else 45.0
            cuts = (c.get("auto") or c.get("half")) if state["supported"] else True
            per = len_mm / speed + (0.9 if cuts else 0.25)
            lead = 1.5  # the printer feeds some tape and warms up before the first label
            t = {"t0": time.time(), "seen": False, "gone": False, "shown": 0, "fades": {}, "frame": 0,
                 "closing": False, "after": [], "popups": set(), "drv": None,
                 "page": 0, "pages": 0, "page_t": {}, "popup_seen": False, "popup_gone": False,
                 "trouble": {}}

            def show_popups():
                """Give the driver's own progress popup back (it has Resume / Cancel for printer errors)."""
                for h in t["popups"]:
                    set_popup_visible(h, True)

            def later(ms, fn):
                t["after"].append(win.after(ms, fn))

            def stop_timers():
                for a in t["after"]:
                    try:
                        win.after_cancel(a)
                    except tk.TclError:
                        pass
                t["after"].clear()

            def finish():
                stop_timers()
                if win.winfo_exists():
                    win.destroy()

            def cancel_print():
                """Stop the job: take it out of the printer's queue and close the window."""
                if t["closing"]:
                    return
                left_n = n - t["shown"]
                if not messagebox.askyesno("Cancel print", f"Stop printing? {left_n} of {n} label(s) aren't "
                                           "printed yet.", parent=win, icon="warning"):
                    return
                if t["closing"] or not win.winfo_exists():  # finished while the question was open
                    return
                jobs = print_jobs(printer)
                job = next((j for j in jobs if j["id"] == job_id), None) if job_id else \
                    next((j for j in jobs if j["doc"] == doc), None)
                t["closing"] = True
                show_popups()
                finish()
                if job is not None:
                    control_job(printer, job["id"], "delete")
                    self._tape_back(printer, job_id, doc, t["shown"] + 1)  # the one printing still comes out
                    self.say(f"Print cancelled. About {t['shown']} of {n} label(s) were printed; the label "
                             "that was printing may still finish. To print the rest: Print…, Resume last print…",
                             ok=False)
                else:  # the whole job is already in the printer's memory
                    self.say("The labels were already sent to the printer, so Windows can't stop them. To stop "
                             "now, press the printer's power button.", ok=False)
                    messagebox.showwarning(
                        "Cancel print", "All labels were already sent to the printer, so Windows can't stop "
                        "them anymore.\n\nTo stop now, press the printer's power button (on P-touch printers "
                        "this cancels the print).")

            def leave():
                """Close the window; the main window keeps watching the job."""
                stop_timers()
                done_all = t["closing"]
                t["closing"] = True
                show_popups()
                win.destroy()
                if not done_all:
                    self._watch_print_job(printer, job_id, doc, tape_mm, n, t["t0"], t["seen"])

            def start_fade(i):
                items = []
                for it in canvas.find_withtag(f"L{i}"):
                    cols = {}
                    for opt in ("fill", "outline"):
                        try:
                            v = canvas.itemcget(it, opt)
                        except tk.TclError:
                            continue
                        if v:
                            cols[opt] = [x // 257 for x in canvas.winfo_rgb(v)]
                    items.append((it, cols))
                t["fades"][i] = [0, items]

            def poll():
                """Ask the spooler about the job (every 0.5 s)."""
                if t["closing"] or not win.winfo_exists():
                    return
                jobs = print_jobs(printer)
                job = next((j for j in jobs if j["id"] == job_id), None) if job_id else \
                    next((j for j in jobs if j["doc"] == doc), None)
                if job is not None:
                    t["seen"] = True
                    if job["status"] & JOB_STUCK and not job["status"] & JOB_DELETING:
                        t["closing"] = True
                        show_popups()
                        finish()
                        self._print_problem(printer, job, doc, tape_mm, n, t["t0"])
                        return
                elif t["seen"] or time.time() - t["t0"] > 3:
                    t["gone"] = True
                if time.time() - t["t0"] > max(180, n * 30):
                    leave()
                    return
                later(500, poll)

            def tick():
                """Animation frame (25 per second)."""
                if not win.winfo_exists() or (t["closing"] and not t["fades"] and t["shown"] < n):
                    return
                t["frame"] += 1
                # the driver's own popup: hide it, and read how far the printer really is
                # The popup says which label it is on ("3 / 6"); its % is only how much of that label has
                # been sent, the printing takes longer. So a label is done when the next one starts.
                now = time.time()
                pops = driver_popups(printer)
                for h in pops:
                    if h not in t["popups"]:
                        set_popup_visible(h, False)
                        t["popups"].add(h)
                    texts = _popup_texts(h)
                    trouble = driver_popup_problem([x for x in texts if x.strip() != doc])
                    if trouble != t["trouble"].get(h, ""):  # printer needs attention: give its window back
                        t["trouble"][h] = trouble
                        set_popup_visible(h, bool(trouble))
                        if trouble:  # in front, without taking the keyboard
                            _user32.SetWindowPos(h, ctypes.c_void_p(-1), 0, 0, 0, 0, 0x13)
                    pr = driver_popup_progress(h, texts)
                    if pr:
                        page, pages, _pct = pr
                        if page > t["page"]:
                            t["page"], t["pages"] = page, pages
                            t["page_t"].setdefault(page, now)
                        t["drv"] = max(t["drv"] or 0, min(n - 1, round((t["page"] - 1) * n / max(1, t["pages"]))))
                for h in [h for h in t["trouble"] if h not in pops]:
                    del t["trouble"][h]
                if pops:
                    t["popup_seen"] = True
                elif t["popup_seen"]:
                    t["popup_gone"] = True  # the driver closes its popup when the last label is out
                est = int(max(0.0, now - t["t0"] - lead) / per)
                if t["drv"] is not None:  # the printer says how far it is
                    target = min(n - 1, t["drv"])
                    if t["gone"] and t["popup_gone"]:
                        target = n
                    elif t["gone"] and t["page"] >= t["pages"]:  # last label: wait as long as the others took
                        starts = sorted(t["page_t"].items())
                        gaps = [b[1] - a[1] for a, b in zip(starts, starts[1:]) if b[0] == a[0] + 1]
                        took = (sum(gaps) / len(gaps)) if gaps else per
                        if now - t["page_t"].get(t["page"], now) >= took:
                            target = n
                else:
                    target = min(n, est) if t["gone"] else min(n - 1, est)
                while t["shown"] < target:  # labels finished since the last frame start fading
                    start_fade(t["shown"])
                    t["shown"] += 1
                    state["job"]["shown"] = state["job"]["off"] + t["shown"]
                for i, (f, items) in list(t["fades"].items()):
                    f += 1
                    a = min(1.0, f / 14)
                    for it, cols in items:
                        for opt, rgb in cols.items():
                            mix = [round(c0 + (c1 - c0) * a) for c0, c1 in zip(rgb, bg)]
                            try:
                                canvas.itemconfigure(it, **{opt: "#%02x%02x%02x" % tuple(mix)})
                            except tk.TclError:
                                pass
                    if a >= 1.0:
                        canvas.delete(f"L{i}")
                        del t["fades"][i]
                        state["relayout"] = True
                    else:
                        t["fades"][i][0] = f
                # the labels still to print move up and grow to fill the space the printed ones left
                if state.get("relayout") and not state.get("relayout_at"):
                    state["relayout_at"] = time.time()
                waited = time.time() - (state.get("relayout_at") or time.time())
                if (state.get("relayout") and t["shown"] < n and zoom.get() == "Fit"
                        and (not t["fades"] or waited > 1.5)):  # labels printing fast: don't wait for every fade
                    state["relayout"], state["relayout_at"] = False, None
                    t["fades"].clear()
                    redraw(start=t["shown"])
                    canvas.xview_moveto(0)
                    canvas.yview_moveto(0)
                # pulse an outline round the label being printed
                canvas.delete("hl")
                cur = t["shown"]
                if cur < n:
                    bb = canvas.bbox(f"L{cur}&&p")  # the label itself, without its number / cut mark
                    if bb:
                        import math
                        k = (math.sin(t["frame"] / 4.0) + 1) / 2
                        acc = [x // 257 for x in canvas.winfo_rgb(accent)]
                        col = "#%02x%02x%02x" % tuple(round(b0 + (a0 - b0) * (0.35 + 0.65 * k)) for a0, b0 in zip(acc, bg))
                        canvas.create_rectangle(bb[0] - 3, bb[1] - 3, bb[2] + 3, bb[3] + 3, outline=col,
                                                width=3, tags="hl")
                        if r.landscape:  # rows have room above for a caption; columns don't (the #number stays)
                            canvas.create_text(bb[0] + 2, bb[1] - 4, anchor="sw", text=f"#{cur + 1}  Printing…",
                                               fill=col, font=("Segoe UI", 8, "bold"), tags="hl")
                            canvas.delete(f"N{cur}")
                        # keep it in view
                        sr = canvas.bbox("all")
                        top, bottom = canvas.canvasy(0), canvas.canvasy(canvas.winfo_height())
                        if sr and (bb[1] < top or bb[3] > bottom) and sr[3] > 0:
                            canvas.yview_moveto(max(0, bb[1] - 30) / max(1, sr[3] + 30))
                bar.configure(value=t["shown"])
                if t["shown"] >= n:
                    info.config(text=f"✔ All {n} label(s) printed.", style="Ok.TLabel")
                    go_btn.state(["disabled"])
                    if not t["closing"]:
                        t["closing"] = True
                        self.say(f"Printed {n} label(s) on {printer}." + self._tape_note(printer, job_id, doc))
                    if not t["fades"]:  # last one has faded: close shortly after
                        stop_timers()
                        win.after(900, finish)
                        return
                elif any(t["trouble"].values()):
                    info.config(text="⚠ The printer says: " + next(x for x in t["trouble"].values() if x)
                                     + "\nUse Resume or Cancel in its own window.", style="Err.TLabel")
                else:
                    o = state["job"]["off"]
                    info.config(text=f"Printing label {o + cur + 1} of {o + n}…", style="TLabel")
                later(40, tick)

            later(500, poll)
            tick()

        win.bind("<Escape>", lambda e: win.destroy())
        attach_tips(win, {pcb: "Which printer to use. Brother label printers are listed first; your choice is "
                               "remembered.",
                          sp_every: "Full cut after this many labels.",
                          canvas: "The tape as it comes out of the printer: red = full cut, orange = half cut, "
                                  "grey = no cut."})
        win.grab_set()
        load_cut_defaults()
        if resume:
            good_changed()
        win.after(60, redraw)
        win.after(30, go_btn.focus_force)
        win.after(250, check_tape)
        pcb.bind("<<ComboboxSelected>>", lambda e: win.after(50, check_tape), add="+")

    def _watch_print_job(self, printer, job_id, doc, tape_mm, n_labels, started=None, seen=False):
        """Follow the print job until it has left the queue. If the printer stops it (wrong or
        empty cassette, cover open, switched off...) say what is wrong and what is needed."""
        import time
        started = started or time.time()
        jobs = print_jobs(printer)
        job = next((j for j in jobs if j["id"] == job_id), None) if job_id else \
            next((j for j in jobs if j["doc"] == doc), None)
        if job is None:
            if seen or time.time() - started > 3:
                self.say(f"Printed {n_labels} label(s) on {printer}." + self._tape_note(printer, job_id, doc))
                return
        elif job["status"] & JOB_STUCK and not job["status"] & JOB_DELETING:
            self._print_problem(printer, job, doc, tape_mm, n_labels, started)
            return
        if time.time() - started > max(180, n_labels * 30):
            return  # very long job: stop watching quietly
        self.after(1500, lambda: self._watch_print_job(printer, job_id, doc, tape_mm, n_labels, started,
                                                       seen or job is not None))

    def _tape_job(self, printer, job_id, doc):
        jobs = getattr(self, "_tape_jobs", {})
        return jobs.get((printer, job_id)) or jobs.get((printer, doc))

    def _tape_back(self, printer, job_id, doc, printed):
        """The job was stopped after about `printed` labels: give the tape of the others back."""
        j = self._tape_job(printer, job_id, doc)
        if j and not j.get("back"):
            j["back"] = max(0, j["n"] - max(0, printed))
            use_tape(j["key"], -j["back"] * j["len"] / 1000)
            j["left"] = tape_left(j["key"])[0]

    def _tape_correct(self, j, printed):
        """The user said how many labels really came out. Skipped when the count was changed since
        (New cassette, Tape left…, another job)."""
        if not j or j.get("left") is None or tape_left(j["key"])[0] != j["left"]:
            return
        back = max(0, j["n"] - max(0, printed))
        use_tape(j["key"], -(back - j.get("back", 0)) * j["len"] / 1000)
        j["back"], j["left"] = back, tape_left(j["key"])[0]

    def _tape_note(self, printer, job_id, doc):
        j = self._tape_job(printer, job_id, doc)
        left = tape_left(j["key"])[0] if j else None
        return "" if left is None else f" About {metres_text(left)} of tape left."

    def _print_problem(self, printer, job, doc, tape_mm, n_labels, started):
        """The printer stopped the job: explain it and offer to continue or cancel."""
        status = brother_status(printer)
        problem = tape_problem(status, tape_mm, printer)
        tj = self._tape_job(printer, job["id"], doc)
        self._tape_back(printer, job["id"], doc, job.get("printed") or 0)
        ran_out = bool(tj and problem and "cassette is empty" in problem[0])
        if ran_out:  # the same error also means a jam: only believe "empty" when the count says so too
            before = tape_left(tj["key"])[0]
            set_tape_left(tj["key"], 0 if before is not None and before < 1 else None)
        if problem:
            what, fix = problem
        else:
            what = f"'{printer}' stopped the print job" + (f" ({job['text']})." if job["text"] else ".")
            fix = (f"Check that a {tape_mm:.0f} mm tape cassette is loaded and not empty, the cover is closed "
                   "and the printer is switched on.")
        self.say(f"Printing stopped: {what}", ok=False)
        last = getattr(self, "_last_print", None)
        if not last or last["job_id"] != job["id"] or last["printer"] != printer:
            last = None  # not the newest job: its labels aren't known any more
        elif job.get("printed"):  # sent isn't printed yet: the last one sent is the one that stopped
            last["shown"] = max(last["shown"], last["off"] + min(job["printed"], n_labels) - 1)
        ans = self._stopped_dialog(printer, what, fix, last, battery_text(status))
        if ans == "leave":
            return
        if ans == "again":
            still = tape_problem(brother_status(printer), tape_mm, printer)
            if still:
                self.after(100, lambda: self._print_problem(printer, job, doc, tape_mm, n_labels, started))
                return
            self._new_cassette_if_empty(tj)
            if tj:
                use_tape(tj["key"], tape_job_m(tj["n"], tj["len"]))  # starts over from the first label
                tj.pop("back", None)
                tj["left"] = tape_left(tj["key"])[0]
            if last:
                last["shown"] = last["off"]
            control_job(printer, job["id"], "resume")
            control_job(printer, job["id"], "restart")
            self.say("Trying again…")
            import time
            self.after(4000, lambda: self._watch_print_job(printer, job["id"], doc, tape_mm, n_labels, time.time(),
                                                           True))
            return
        control_job(printer, job["id"], "delete")
        if ans == "resume":
            for _ in range(15):  # the old job must be out of the queue first
                if not any(j["id"] == job["id"] for j in print_jobs(printer)):
                    break
                self.after(200)
            self._new_cassette_if_empty(tj)
            self.say("Choose the last good label to print the rest.")
            self.print_dialog(resume=last)
        else:
            self.say("Print job cancelled. To print the rest when the printer is ready: Print…, Resume last print…",
                     ok=False)

    @staticmethod
    def _new_cassette_if_empty(tj):
        if tj and tape_left(tj["key"])[0] == 0:  # it ran out and prints again: a new cassette
            set_tape_left(tj["key"], tape_left(tj["key"])[1])

    def _stopped_dialog(self, printer, what, fix, last, bat=None):
        """Printing stopped: returns "resume", "again" (from label 1), "delete" or "leave"."""
        win = self._toplevel()
        win.title("Printing stopped")
        win.resizable(False, False)
        res = {"a": "leave"}

        def done(a):
            res["a"] = a
            win.destroy()
        f = ttk.Frame(win, padding=14)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="⚠ " + what, style="Err.TLabel", font=("Segoe UI", 10, "bold"), wraplength=520,
                  justify="left").pack(anchor="w")
        ttk.Label(f, text="To continue: " + fix, wraplength=520, justify="left").pack(anchor="w", pady=(6, 0))
        if bat:
            ttk.Label(f, text=("⚠ " if bat[1] else "🔋 ") + bat[0], style="Err.TLabel" if bat[1] else "TLabel",
                      wraplength=520, justify="left").pack(anchor="w", pady=(6, 0))
        if last:
            ttk.Label(f, text=f"About {last['shown']} of {len(last['recs'])} label(s) came out. Resume lets you check "
                              "that number, then prints only the rest.", wraplength=520,
                      justify="left").pack(anchor="w", pady=(6, 0))
        lf = ttk.LabelFrame(f, text="If tape is stuck or hanging out", padding=8)
        lf.pack(fill="x", pady=(10, 0))
        ttk.Label(lf, text=tape_stuck_help(printer), wraplength=500, justify="left").pack(anchor="w")
        b = ttk.Frame(f)
        b.pack(fill="x", pady=(12, 0))
        acts = ([("Resume…", "resume")] if last else []) + [("Start over", "again"), ("Cancel job", "delete"),
                                                             ("Leave in queue", "leave")]
        btns = {}
        for txt, a in acts:
            btns[a] = ttk.Button(b, text=txt, command=lambda a=a: done(a))
            btns[a].pack(side="left", padx=(0, 6))
        attach_tips(win, {btns["again"]: "Prints this job again from its first label.",
                          btns["leave"]: "Does nothing now. The job stays in the printer's queue."})
        win.bind("<Escape>", lambda e: done("leave"))
        win.protocol("WM_DELETE_WINDOW", lambda: done("leave"))
        win.after(60, btns[acts[0][1]].focus_force)
        win.grab_set()
        self.wait_window(win)
        return res["a"]

    def save_labels_as(self):
        """Pick the file name and folder for the label file yourself."""
        if not self.tpl:
            return
        if not self.rows():
            messagebox.showwarning("Nothing to do", "Add at least one row.")
            return
        base = re.sub(r'[\\/:*?"<>|]+', "_", self.v["base_name"].get().strip()) or "Labels"
        one = self.rack_pick.get()
        if one != "All racks" and one not in base:
            base = f"{base}_{one}"
        path = filedialog.asksaveasfilename(
            title="Save labels as", defaultextension=".lbx", initialdir=self.v["out_dir"].get(),
            initialfile=base + ".lbx", filetypes=[("P-touch label", "*.lbx")])
        if not path:
            return  # the dialog already asked about replacing an existing file
        out_dir, fname = os.path.split(os.path.normpath(path))
        self._write_labels(out_dir, os.path.splitext(fname)[0])

    def _write_labels(self, out_dir, base):
        try:
            recs = self.records()
            lbx, _ = write_outputs(recs, self.tpl, out_dir, base)
        except PermissionError:
            messagebox.showerror("File in use", "Close the _DATABASE_ .csv / .lbx in Excel or P-touch Editor and try again.")
            return
        except Exception as ex:  # noqa: BLE001
            messagebox.showerror("Error", str(ex))
            return
        self.last_lbx = lbx
        self._saved_as = (getattr(self, "_saved_as", []) + [lbx])[-10:]
        self.say(f"Created {len(recs)} labels -> {os.path.basename(lbx)}   (in P-touch Print, choose Database > All Records)")

    def open_last(self):
        """Open the label just made; if none yet this session, the newest in the Save-to folder."""
        path = self.last_lbx if self.last_lbx and os.path.exists(self.last_lbx) else None
        if not path:
            recent = self._recent_labels(1)
            path = recent[0] if recent else None
        if not path:
            self.say("No label file yet — Generate first, or use ▾ > Browse.", ok=False)
            return
        self.open_label(path)

    def _recent_labels(self, n=15):
        dirs = [self.v["out_dir"].get(), LABELS_DIR] + [os.path.dirname(f) for f in getattr(self, "_saved_as", [])]
        folders = {os.path.normcase(os.path.abspath(d)): d for d in dirs if d}
        files = []
        for d in folders.values():
            try:
                files += [os.path.join(d, f) for f in os.listdir(d) if f.lower().endswith(".lbx")]
            except OSError:
                pass
        files = list({os.path.normcase(f): f for f in files}.values())
        return sorted(files, key=lambda f: os.path.getmtime(f), reverse=True)[:n]

    def open_label(self, path):
        """Open a .lbx with the chosen P-touch Editor (or the Windows default)."""
        import subprocess
        exe = load_settings().get("editor", "")
        try:
            if exe and os.path.exists(exe):
                subprocess.Popen([exe, path])
            else:
                os.startfile(path)
        except OSError as ex:
            messagebox.showerror("Open in P-touch", f"Could not open {os.path.basename(path)}:\n{ex}")
            return
        n = self._label_count(path)
        self.say(f"Opened {os.path.basename(path)}"
                 + (f" in {os.path.basename(os.path.dirname(exe))}" if exe and os.path.exists(exe) else "")
                 + (f"  —  in P-touch's Print window pick Database > All Records ({n})" if n else ""))
        if n and n > 1 and not load_settings().get("hide_print_tip"):
            self._print_tip(n)

    @staticmethod
    def _label_count(lbx_path):
        """Records in the label's _DATABASE_ csv (= labels that All Records prints)."""
        try:
            with zipfile.ZipFile(lbx_path) as z:
                x = z.read("label.xml").decode("utf-8", "replace")
            m = re.search(r'databasePath="([^"]*)"', x)
            db = m.group(1).replace("&amp;", "&").replace("&quot;", '"') if m else ""
            if not db.lower().endswith(".csv") or not os.path.exists(db):
                return 0
            with open(db, encoding="utf-8-sig", newline="") as f:
                return max(0, sum(1 for _ in csv.reader(f)) - 1)
        except (OSError, zipfile.BadZipFile, KeyError):
            return 0

    def _print_tip(self, n):
        """P-touch's Print window starts on 'Current Record' (1 label) every time."""
        win = self._toplevel()
        win.title("Printing all labels")
        win.resizable(False, False)
        ttk.Label(win, justify="left", text=(
            f"This file has {n} labels.\n\n"
            "In P-touch Editor, click Print. Under Database, choose\n"
            f"   ●  All Records: {n}\n"
            "before clicking Print.\n\n"
            "P-touch starts on 'Current Record' every time, which prints only 1 label."
        )).pack(padx=16, pady=(14, 8), anchor="w")
        hide = tk.BooleanVar(value=False)
        ttk.Checkbutton(win, text="Don't show this again", variable=hide).pack(padx=16, anchor="w")

        def ok(*_):
            if hide.get():
                save_settings(hide_print_tip=True)
            win.destroy()

        ttk.Button(win, text="OK", command=ok).pack(pady=12)
        win.bind("<Return>", ok)
        win.bind("<Escape>", ok)
        win.after(30, win.focus_force)

    def _post_open_menu(self):
        p = self.pal
        m = tk.Menu(self, tearoff=0, background=p["field"], foreground=p["fg"],
                    activebackground=p["select"], activeforeground=p["selectfg"])
        recent = self._recent_labels()
        if recent:
            m.add_command(label="Recent label files (newest first):", state="disabled")
            for f in recent:
                stamp = __import__("time").strftime("%b %d %H:%M", __import__("time").localtime(os.path.getmtime(f)))
                m.add_command(label=f"   {os.path.basename(f)}    {stamp}", command=lambda f=f: self.open_label(f))
        else:
            m.add_command(label="No label files in the Save-to folder yet", state="disabled")
        m.add_separator()
        m.add_command(label="Browse for a label file…", command=self._browse_label)
        m.add_separator()
        cur = load_settings().get("editor", "")
        sel = tk.StringVar(value=cur if cur and os.path.exists(cur) else "")
        self._editor_choice = sel  # keep a reference while the menu is open
        m.add_command(label="Open with:", state="disabled")
        m.add_radiobutton(label="   Windows default (.lbx file association)", variable=sel, value="",
                          command=lambda: self._set_editor(""))
        known = find_ptouch_editors()
        for label, exe in known:
            m.add_radiobutton(label=f"   {label}", variable=sel, value=exe, command=lambda e=exe: self._set_editor(e))
        if cur and os.path.exists(cur) and os.path.normcase(cur) not in {os.path.normcase(e) for _, e in known}:
            m.add_radiobutton(label=f"   {os.path.basename(cur)}", variable=sel, value=cur,
                              command=lambda: self._set_editor(cur))
        m.add_command(label="   Choose another program…", command=self._choose_editor)
        b = self.open_menu_btn
        m.tk_popup(b.winfo_rootx(), b.winfo_rooty() - 4 - m.winfo_reqheight())

    def _browse_label(self):
        path = filedialog.askopenfilename(title="Open label file", initialdir=self.v["out_dir"].get(),
                                          filetypes=[("P-touch label", "*.lbx"), ("All files", "*.*")])
        if path:
            self.open_label(os.path.normpath(path))

    def _set_editor(self, exe):
        save_settings(editor=exe)
        self.say("Labels will open with " + (os.path.basename(os.path.dirname(exe)) if exe else "the Windows default program") + ".")

    def _choose_editor(self):
        path = filedialog.askopenfilename(title="Choose the P-touch Editor program",
                                          initialdir=r"C:\Program Files (x86)\Brother",
                                          filetypes=[("Programs", "*.exe")])
        if path:
            self._set_editor(os.path.normpath(path))

    def pick_outdir(self):
        p = filedialog.askdirectory(initialdir=self.v["out_dir"].get())
        if p:
            self.v["out_dir"].set(os.path.normpath(p))

    # ---------------------------------------------------------- presets
    def refresh_presets(self):
        os.makedirs(PRESET_DIR, exist_ok=True)
        self._preset_meta = {}
        for f in os.listdir(PRESET_DIR):
            if f.lower().endswith(".json"):
                try:
                    with open(os.path.join(PRESET_DIR, f), encoding="utf-8") as fh:
                        d = json.load(fh)
                    self._preset_meta[f[:-5]] = (d.get("template", "cat6wrap"), bool(d.get("sections")),
                                                 bool(d.get("basic")))
                except (OSError, ValueError):
                    self._preset_meta[f[:-5]] = ("", False, False)
        self._order_presets()

    def _order_presets(self):
        """Presets for the current template first, the rest after."""
        meta = getattr(self, "_preset_meta", {})
        t = self.tpl.name if self.tpl else ""
        first = lambda n: (not meta[n][2], n.lower())  # basic presets first, then A-Z
        mine = sorted((n for n, m in meta.items() if m[0] == t), key=first)
        rest = sorted((n for n, m in meta.items() if m[0] != t), key=lambda n: n.lower())
        self.preset_cb["values"] = mine + rest
        return mine

    def _ensure_basic_preset(self):
        """A template with no presets (e.g. one just added) gets a 'Basic - <name>'
        preset with one empty row, so every template has a starting point."""
        if not self.tpl or not self.tpl.fields:
            return
        if any(m[0] == self.tpl.name for m in getattr(self, "_preset_meta", {}).values()):
            return
        name = f"Basic - {self.tpl.name}"
        data = {"template": self.tpl.name, "basic": True,
                "settings": {"racks": "", "rack_prefix": "R", "copies": "1", "order": "rack",
                             "base_name": f"{self.tpl.name}_basic"},
                "rows": [{f: "" for f in self.tpl.fields}]}
        try:
            with open(os.path.join(PRESET_DIR, name + ".json"), "w", encoding="utf-8") as f:
                json.dump(data, f, indent=1)
        except OSError:
            return
        self.refresh_presets()

    def auto_preset(self, startup=False):
        """Pick the preset that belongs to the selected template (the one used
        last for it, else the first). At startup only plain presets auto-load."""
        self._ensure_basic_preset()
        mine = self._order_presets()
        if not mine:
            self.preset_var.set("")
            return
        last = load_settings().get("last_preset", {}).get(self.tpl.name)
        plain = [n for n in mine if not self._preset_meta[n][1]]
        name = last if last in mine else (plain[0] if plain else mine[0])
        self.preset_var.set(name)
        if startup and self._preset_meta.get(name, ("", False))[1]:
            self.say(f"Preset '{name}' selected — pick it from the list to choose sections.")
            return
        self.load_preset()

    def load_preset(self):
        name = self.preset_var.get()
        if not name:
            return
        try:
            with open(os.path.join(PRESET_DIR, name + ".json"), encoding="utf-8") as f:
                data = json.load(f)
        except (OSError, ValueError) as ex:
            messagebox.showerror("Preset", f"Could not load preset:\n{ex}")
            return
        tname = data.get("template", "cat6wrap")
        if tname + ".lbx" not in list_templates():
            messagebox.showerror("Preset", f"This preset uses template '{tname}.lbx', "
                                           f"which is not in the template folder.")
            return
        self._push()
        self.tpl_var.set(tname)
        self.load_template(tname, keep_rows=False)
        self._order_presets()
        last = load_settings().get("last_preset", {})
        last[tname] = name
        save_settings(last_preset=last)
        for k, var in self.v.items():
            if k in data.get("settings", {}) and k != "out_dir":
                var.set(data["settings"][k])
        if data.get("sections"):
            secs = self.pick_sections(data["sections"], name)
            if not secs:
                self.set_rows([])
                self.say(f"Preset '{name}': no section picked.", ok=False)
                return
            rows = [r for s in secs for r in s["rows"]]
            self.set_rows(rows)
            base = secs[0]["name"] if len(secs) == 1 else f"{secs[0]['name']} +{len(secs) - 1}"
            self.v["base_name"].set(re.sub(r'[\\/:*?"<>|\[\],]+', "_", f"{self.tpl.name}_{base}")[:80])
            self.say(f"Loaded {len(rows)} row(s) from {len(secs)} section(s) of '{name}'.")
        else:
            self.set_rows(data.get("rows", []))
            self.say(f"Loaded preset '{name}'.")

    def save_preset(self):
        if not self.tpl:
            return
        rows = self.rows()
        if not rows:
            messagebox.showwarning("Save preset", "The table is empty — add some rows first.")
            return
        win = self._toplevel()
        win.title("Save preset")
        win.resizable(False, False)
        ttk.Label(win, text=f"Save the {len(rows)} row(s) and batch settings as a preset for '{self.tpl.name}'.").pack(
            padx=12, pady=(12, 6), anchor="w")
        ttk.Label(win, text="Preset name:").pack(padx=12, anchor="w")
        cur = self.preset_var.get()
        is_basic = getattr(self, "_preset_meta", {}).get(cur, ("", False, False))[2]
        var = tk.StringVar(value=(self.v["base_name"].get() if (not cur or is_basic) else cur))
        ent = ttk.Entry(win, textvariable=var, width=46)
        ent.pack(padx=12, fill="x")
        ttk.Label(win, text=f"Saved in: {PRESET_DIR}", style="Hint.TLabel").pack(padx=12, pady=(4, 0), anchor="w")

        def ok(*_):
            name = re.sub(r'[\\/:*?"<>|]+', "_", var.get().strip())
            if not name:
                ent.focus_set()
                return
            path = os.path.join(PRESET_DIR, name + ".json")
            if os.path.exists(path):
                extra = "\n\nThis is a Basic starter preset." if self._preset_meta.get(name, ("", False, False))[2] else ""
                if not messagebox.askyesno("Replace preset?", f"A preset called '{name}' already exists.{extra}\n\n"
                                                              f"Replace it with the current table?", parent=win):
                    ent.focus_set()
                    return
            data = {"template": self.tpl.name,
                    "settings": {k: v.get() for k, v in self.v.items() if k != "out_dir"},
                    "rows": self.rows()}
            try:
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(data, f, indent=2)
            except OSError as ex:
                messagebox.showerror("Save preset", f"Could not save the preset:\n{ex}", parent=win)
                return
            win.destroy()
            self.refresh_presets()
            self.preset_var.set(name)
            last = load_settings().get("last_preset", {})
            last[self.tpl.name] = name  # so it comes back next time you pick this template
            save_settings(last_preset=last)
            self.say(f"Saved preset '{name}' ({len(data['rows'])} rows) → presets\\{name}.json")

        bf = ttk.Frame(win)
        bf.pack(fill="x", padx=12, pady=12)
        ttk.Button(bf, text="Save", command=ok).pack(side="right", padx=(4, 0))
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="right")
        win.bind("<Return>", ok)
        win.bind("<Escape>", lambda e: win.destroy())
        win.grab_set()
        win.after(30, lambda: (ent.focus_force(), ent.select_range(0, "end"), ent.icursor("end")))

    def delete_preset(self):
        name = self.preset_var.get()
        if name and messagebox.askyesno("Delete preset", f"Delete preset '{name}'?"):
            try:
                os.remove(os.path.join(PRESET_DIR, name + ".json"))
            except OSError:
                pass
            self.preset_var.set("")
            self.refresh_presets()


# ------------------------------------------------------------- headless ----
def run_batch(preset_name):
    """'nulabel.exe --batch "<preset>"' -> generates into Labels\\."""
    with open(os.path.join(PRESET_DIR, preset_name + ".json"), encoding="utf-8") as f:
        data = json.load(f)
    tpl = Template(os.path.join(TEMPLATE_DIR, data.get("template", "cat6wrap") + ".lbx"))
    s = data["settings"]
    base = re.sub(r'[\\/:*?"<>|]+', "_", s.get("base_name", "").strip()) or "Labels"
    rows = data.get("rows") or [r for sec in data.get("sections", []) for r in sec["rows"]]
    recs = build_records(tpl.fields, rows, s.get("racks", ""), s.get("rack_prefix", "R"),
                         s.get("copies", 1), s.get("order", "rack"))
    lbx, _ = write_outputs(recs, tpl, LABELS_DIR, base)
    with open(os.path.join(LABELS_DIR, "batch_log.txt"), "a", encoding="utf-8") as f:
        f.write(f"{preset_name}: {len(recs)} labels -> {lbx}\n")


def remember_install():
    """Note this copy's folder in the registry so nulabel-setup can find it to update it."""
    if not getattr(sys, "frozen", False):
        return
    try:
        import winreg
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, r"Software\nulabel\Installs") as k:
            winreg.SetValueEx(k, HERE, 0, winreg.REG_SZ, VERSION)
    except OSError:
        pass


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "--batch":
        run_batch(sys.argv[2])
        sys.exit(0)
    if openpyxl is None:
        tk.Tk().withdraw()
        messagebox.showerror("Missing package", "openpyxl is required.\nRun:  pip install openpyxl")
        sys.exit(1)
    remember_install()
    App().mainloop()
