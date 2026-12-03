"""nulabel setup - installs nulabel, or updates copies already on this PC.

Updating replaces only the program files (nulabel.exe, README.txt, source\\). Templates,
presets and printer profiles that are already there are never touched - new ones that
ship with this version are added next to them. settings.json and the Labels\\ folder
are left alone too. The replaced program files are kept in _backup\\ in that folder.

Build (from the folder that holds nulabel.exe, template\\, presets\\, source\\ ...):
    python source\\nulabel_setup.pyw --make-payload payload
    pyinstaller --onefile --windowed --name nulabel-setup --icon source\\nulabel.ico ^
        --add-data "payload;payload" --add-data "source\\nulabel.ico;." source\\nulabel_setup.pyw
"""
import ctypes
import filecmp
import os
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
from ctypes import wintypes
from tkinter import ttk, filedialog, messagebox

APP = "nulabel"
EXE = "nulabel.exe"
OLD_EXES = ("Cable Wrap Tool.exe", "cable_wrap_tool.exe")   # names used before the rename
PROGRAM_FILES = ("nulabel.exe", "README.txt")               # always replaced
PROGRAM_DIRS = ("source",)                                  # always replaced
KEEP_DIRS = ("template", "presets", "printer_profiles")     # existing files kept, new ones added
REG_KEY = r"Software\nulabel"
NO_WINDOW = 0x08000000


def payload_dir():
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return os.path.join(base, "payload")
    return os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "payload")


# ---------------------------------------------------------------- Windows helpers
def file_version(path):
    """'1.5.1' from an .exe's version resource ('' if none)."""
    try:
        ver = ctypes.WinDLL("version")
        size = ver.GetFileVersionInfoSizeW(path, None)
        if not size:
            return ""
        buf = ctypes.create_string_buffer(size)
        if not ver.GetFileVersionInfoW(path, 0, size, buf):
            return ""
        p, n = ctypes.c_void_p(), wintypes.UINT()
        if not ver.VerQueryValueW(buf, "\\", ctypes.byref(p), ctypes.byref(n)):
            return ""
        ffi = ctypes.cast(p, ctypes.POINTER(wintypes.DWORD * 4)).contents
        ms, ls = ffi[2], ffi[3]
        parts = [ms >> 16, ms & 0xFFFF, ls >> 16, ls & 0xFFFF]
        while len(parts) > 3 and parts[-1] == 0:
            parts.pop()
        return ".".join(map(str, parts))
    except (OSError, AttributeError):
        return ""


def vkey(v):
    try:
        return tuple(int(x) for x in v.split("."))
    except ValueError:
        return (0,)


def known_folder(guid):
    """Path of a Windows known folder (Desktop, Documents, Downloads - wherever OneDrive moved it)."""
    class GUID(ctypes.Structure):
        _fields_ = [("a", wintypes.DWORD), ("b", wintypes.WORD), ("c", wintypes.WORD), ("d", ctypes.c_ubyte * 8)]
    import uuid
    u = uuid.UUID(guid)
    g = GUID(u.fields[0], u.fields[1], u.fields[2], (ctypes.c_ubyte * 8)(*u.bytes[8:]))
    p = ctypes.c_wchar_p()
    try:
        if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(g), 0, None, ctypes.byref(p)) == 0:
            path = p.value
            ctypes.windll.ole32.CoTaskMemFree(p)
            return path
    except OSError:
        pass
    return ""


DESKTOP = "{B4BFCC3A-DB2C-424C-B029-7FE99A87C641}"
DOCUMENTS = "{FDD39AD0-238F-46AF-ADB4-6C85480369C7}"
DOWNLOADS = "{374DE290-123F-4565-9164-39C4925E467B}"
PROGRAMS = "{A77F5D77-2E2B-44C3-A6A2-ABA601054A51}"   # Start menu > Programs


def running_from(folder):
    """Process ids of nulabel (or its old name) started from this folder."""
    psapi, k32 = ctypes.WinDLL("psapi"), ctypes.WinDLL("kernel32")
    arr = (wintypes.DWORD * 4096)()
    need = wintypes.DWORD()
    if not psapi.EnumProcesses(arr, ctypes.sizeof(arr), ctypes.byref(need)):
        return []
    names = {n.lower() for n in (EXE,) + OLD_EXES}
    folder = os.path.normcase(os.path.abspath(folder))
    out = []
    for pid in arr[:need.value // 4]:
        h = k32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            continue
        try:
            buf = ctypes.create_unicode_buffer(1024)
            n = wintypes.DWORD(1024)
            if k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(n)):
                p = buf.value
                if os.path.basename(p).lower() in names and os.path.normcase(os.path.dirname(p)) == folder:
                    out.append(pid)
        finally:
            k32.CloseHandle(h)
    return out


def close_gracefully(pids, wait=10):
    """Ask the program to close (like clicking X, so it saves its table first)."""
    for pid in pids:
        subprocess.run(["taskkill", "/PID", str(pid)], capture_output=True, creationflags=NO_WINDOW)
    end = time.time() + wait
    while time.time() < end:
        if not any(_alive(p) for p in pids):
            return True
        time.sleep(0.3)
    return False


def _alive(pid):
    k32 = ctypes.WinDLL("kernel32")
    h = k32.OpenProcess(0x1000, False, pid)
    if not h:
        return False
    code = wintypes.DWORD()
    k32.GetExitCodeProcess(h, ctypes.byref(code))
    k32.CloseHandle(h)
    return code.value == 259  # STILL_ACTIVE


def remembered_installs():
    """Folders nulabel recorded itself in (every copy that has been started since v1.6)."""
    import winreg
    out = []
    for sub in (REG_KEY + r"\Installs", REG_KEY):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, sub) as k:
                i = 0
                while True:
                    try:
                        name, val, _ = winreg.EnumValue(k, i)
                    except OSError:
                        break
                    i += 1
                    out.append(name if sub.endswith("Installs") else (val if name == "InstallDir" else ""))
        except OSError:
            pass
    return [p for p in out if p]


def remember_install(folder, version):
    import winreg
    try:
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, REG_KEY) as k:
            winreg.SetValueEx(k, "InstallDir", 0, winreg.REG_SZ, folder)
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, REG_KEY + r"\Installs") as k:
            winreg.SetValueEx(k, folder, 0, winreg.REG_SZ, version)
    except OSError:
        pass


# ---------------------------------------------------------------- finding copies
SKIP = {"windows", "$recycle.bin", "appdata", "node_modules", ".git", "__pycache__", "_backup", "system volume information",
        "programdata", "temp", "tmp", "cache", "caches", ".vscode", ".cache", "site-packages", "python", "build", "dist"}


def is_install(folder):
    try:
        names = {n.lower() for n in os.listdir(folder)}
    except OSError:
        return False
    has_exe = EXE in names or any(o.lower() in names for o in OLD_EXES)
    return has_exe and ("template" in names or "presets" in names)


def find_installs(progress=None):
    """Look for copies of nulabel in the usual places (Desktop, Documents, Downloads, OneDrive,
    Program Files ...) plus every folder nulabel has recorded. Returns a list of folders."""
    home = os.path.expanduser("~")
    roots = [known_folder(DESKTOP), known_folder(DOCUMENTS), known_folder(DOWNLOADS),
             os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs"),
             os.environ.get("ProgramFiles", ""), os.environ.get("ProgramFiles(x86)", ""), "C:\\Tools", "D:\\"]
    try:
        roots += [os.path.join(home, d) for d in os.listdir(home) if d.lower().startswith("onedrive")]
    except OSError:
        pass
    found, seen = [], set()

    def add(folder):
        key = os.path.normcase(os.path.abspath(folder))
        if key not in seen and is_install(folder):
            seen.add(key)
            found.append(os.path.abspath(folder))

    for p in remembered_installs():
        add(p)
    me = os.path.normcase(getattr(sys, "_MEIPASS", "") or "~none~")
    for root in [r for r in roots if r and os.path.isdir(r)]:
        base_depth = root.rstrip("\\/").count(os.sep)
        for dirpath, dirs, files in os.walk(root):
            if progress:
                progress(dirpath)
            if os.path.normcase(dirpath).startswith(me):
                dirs[:] = []
                continue
            low = {f.lower() for f in files}
            if EXE in low or any(o.lower() in low for o in OLD_EXES):
                add(dirpath)
            depth = dirpath.count(os.sep) - base_depth
            dirs[:] = [d for d in dirs if depth < 6 and d.lower() not in SKIP and not d.startswith(".")]
    return found


def install_info(folder):
    exe = os.path.join(folder, EXE)
    old = next((os.path.join(folder, o) for o in OLD_EXES if os.path.exists(os.path.join(folder, o))), "")
    path = exe if os.path.exists(exe) else old
    ver = file_version(path) if path else ""
    try:
        when = time.strftime("%Y-%m-%d", time.localtime(os.path.getmtime(path))) if path else ""
    except OSError:
        when = ""
    return {"folder": folder, "version": ver or ("old" if old and not os.path.exists(exe) else "?"), "date": when}


# ---------------------------------------------------------------- install / update
def install(target, payload, log=print):
    """Copy the program into target. Program files are replaced (the old ones go to _backup\\);
    templates / presets / printer profiles already there are kept, new ones added."""
    os.makedirs(target, exist_ok=True)
    new_ver = file_version(os.path.join(payload, EXE))
    report = {"replaced": [], "added": [], "kept": [], "backup": "", "version": new_ver}
    existing = [p for p in (EXE,) + OLD_EXES + ("README.txt",) if os.path.exists(os.path.join(target, p))] + \
               [d for d in PROGRAM_DIRS if os.path.isdir(os.path.join(target, d))]
    if existing:
        old_ver = install_info(target)["version"]
        stamp = time.strftime("%Y%m%d-%H%M%S")
        bdir = os.path.join(target, "_backup", f"{old_ver}_{stamp}")
        os.makedirs(bdir, exist_ok=True)
        for name in existing:
            src = os.path.join(target, name)
            if os.path.isdir(src):
                shutil.copytree(src, os.path.join(bdir, name))
            else:
                shutil.copy2(src, os.path.join(bdir, name))
        report["backup"] = bdir
        # keep only the 3 newest backups
        try:
            olds = sorted(os.listdir(os.path.join(target, "_backup")))
            for d in olds[:-3]:
                shutil.rmtree(os.path.join(target, "_backup", d), ignore_errors=True)
        except OSError:
            pass
        log(f"Backed up the current program to {os.path.relpath(bdir, target)}")
    # 1. program files: replace
    for name in PROGRAM_FILES:
        src = os.path.join(payload, name)
        if os.path.exists(src):
            shutil.copy2(src, os.path.join(target, name))
            report["replaced"].append(name)
    for old in OLD_EXES:  # the exe under its old name: the backup has it, nulabel.exe replaces it
        p = os.path.join(target, old)
        if os.path.exists(p):
            os.remove(p)
            log(f"Removed the old {old} (nulabel.exe replaces it; a copy is in _backup)")
    for d in PROGRAM_DIRS:
        src = os.path.join(payload, d)
        if os.path.isdir(src):
            dst = os.path.join(target, d)
            if os.path.isdir(dst):
                shutil.rmtree(dst)
            shutil.copytree(src, dst, ignore=shutil.ignore_patterns("__pycache__"))
            report["replaced"].append(d + "\\")
    # 2. templates, presets, printer profiles: add what is missing, keep everything that is there
    for d in KEEP_DIRS:
        src_dir = os.path.join(payload, d)
        os.makedirs(os.path.join(target, d), exist_ok=True)
        if not os.path.isdir(src_dir):
            continue
        for root, _, files in os.walk(src_dir):
            rel = os.path.relpath(root, payload)
            os.makedirs(os.path.join(target, rel), exist_ok=True)
            for f in files:
                s, t = os.path.join(root, f), os.path.join(target, rel, f)
                if not os.path.exists(t):
                    shutil.copy2(s, t)
                    report["added"].append(os.path.join(rel, f))
                elif not filecmp.cmp(s, t, shallow=False):
                    report["kept"].append(os.path.join(rel, f))
    os.makedirs(os.path.join(target, "Labels"), exist_ok=True)
    remember_install(target, new_ver)
    log(f"Program replaced: {', '.join(report['replaced'])}")
    log(f"New templates / presets added: {len(report['added'])}")
    if report["kept"]:
        log(f"Your own versions kept (not overwritten): {len(report['kept'])}")
    return report


def make_shortcut(lnk, target, workdir):
    ps = ("$s=(New-Object -ComObject WScript.Shell).CreateShortcut('{0}');$s.TargetPath='{1}';"
          "$s.WorkingDirectory='{2}';$s.IconLocation='{1},0';$s.Description='nulabel - Brother P-touch label batches';"
          "$s.Save()").format(lnk.replace("'", "''"), target.replace("'", "''"), workdir.replace("'", "''"))
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, creationflags=NO_WINDOW)
    return os.path.exists(lnk)


# ---------------------------------------------------------------- window
class Setup(tk.Tk):
    def __init__(self):
        super().__init__()
        self.payload = payload_dir()
        self.version = file_version(os.path.join(self.payload, EXE)) or "?"
        self.title(f"nulabel setup — v{self.version}")
        try:
            self.iconbitmap(default=os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(__file__)), "nulabel.ico"))
        except tk.TclError:
            pass
        self.geometry("760x560")
        self.minsize(640, 480)
        st = ttk.Style(self)
        st.configure("Head.TLabel", font=("Segoe UI", 13, "bold"))
        st.configure("Hint.TLabel", foreground="#57606a")
        st.configure("Ok.TLabel", foreground="#1a7f37")
        st.configure("Err.TLabel", foreground="#cf222e")
        pad = dict(padx=14)
        ttk.Label(self, text=f"nulabel v{self.version}", style="Head.TLabel").pack(anchor="w", pady=(12, 0), **pad)
        ttk.Label(self, style="Hint.TLabel", wraplength=720, justify="left", text=(
            "Updating replaces only the program (nulabel.exe, README, source). Your templates, presets, printer "
            "profiles, settings and label files stay as they are — new templates and presets from this version "
            "are added next to them. The old program files are kept in _backup\\ in that folder.")).pack(
            anchor="w", pady=(2, 8), **pad)

        self.mode = tk.StringVar(value="update")
        ttk.Radiobutton(self, text="Update a copy found on this PC:", value="update", variable=self.mode,
                        command=self._mode).pack(anchor="w", **pad)
        tf = ttk.Frame(self)
        tf.pack(fill="both", expand=True, padx=34, pady=(2, 6))
        self.tree = ttk.Treeview(tf, columns=("version", "date", "folder"), show="headings", height=6,
                                 selectmode="browse")
        for c, w, txt in (("version", 70, "Version"), ("date", 90, "Last changed"), ("folder", 520, "Folder")):
            self.tree.heading(c, text=txt, anchor="w")
            self.tree.column(c, width=w, stretch=(c == "folder"), anchor="w")
        ys = ttk.Scrollbar(tf, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ys.set)
        self.tree.pack(side="left", fill="both", expand=True)
        ys.pack(side="left", fill="y")
        self.tree.bind("<<TreeviewSelect>>", lambda e: (self.mode.set("update"), self._mode()))
        self.search_lbl = ttk.Label(self, text="Searching this PC for nulabel…", style="Hint.TLabel")
        self.search_lbl.pack(anchor="w", padx=34)

        ttk.Radiobutton(self, text="Install to this folder (new copy, or update the copy in it):", value="new",
                        variable=self.mode, command=self._mode).pack(anchor="w", pady=(8, 0), **pad)
        pf = ttk.Frame(self)
        pf.pack(fill="x", padx=34, pady=2)
        self.path = tk.StringVar(value=os.path.join(known_folder(DOCUMENTS) or os.path.expanduser("~"), "nulabel"))
        self.path_ent = ttk.Entry(pf, textvariable=self.path)
        self.path_ent.pack(side="left", fill="x", expand=True)
        ttk.Button(pf, text="Browse…", command=self._browse).pack(side="left", padx=(6, 0))
        self.path.trace_add("write", lambda *a: self._mode())

        of = ttk.Frame(self)
        of.pack(anchor="w", pady=(8, 0), **pad)
        self.desk = tk.BooleanVar(value=True)
        self.start = tk.BooleanVar(value=True)
        self.launch = tk.BooleanVar(value=True)
        ttk.Checkbutton(of, text="Desktop shortcut", variable=self.desk).pack(side="left")
        ttk.Checkbutton(of, text="Start menu shortcut", variable=self.start).pack(side="left", padx=14)
        ttk.Checkbutton(of, text="Open nulabel when finished", variable=self.launch).pack(side="left")

        self.status = ttk.Label(self, text="", wraplength=720, justify="left")
        self.status.pack(anchor="w", pady=(8, 0), **pad)
        bf = ttk.Frame(self)
        bf.pack(fill="x", side="bottom", pady=12, padx=14)
        self.go_btn = ttk.Button(bf, text="Update", command=self.go)
        self.go_btn.pack(side="right")
        ttk.Button(bf, text="Close", command=self.destroy).pack(side="right", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
        self.found = {}
        threading.Thread(target=self._search, daemon=True).start()
        self._mode()

    # ---- search in the background
    def _search(self):
        last = [0.0]

        def prog(p):
            if time.time() - last[0] > 0.15:
                last[0] = time.time()
                self.after(0, lambda: self.search_lbl.config(text=f"Searching… {p[:90]}"))
        try:
            folders = find_installs(prog)
        except Exception:  # noqa: BLE001
            folders = []
        self.after(0, lambda: self._found(folders))

    def _found(self, folders):
        infos = sorted((install_info(f) for f in folders), key=lambda i: i["date"], reverse=True)
        for i in infos:
            iid = self.tree.insert("", "end", values=(i["version"], i["date"], i["folder"]))
            self.found[iid] = i
        if infos:
            self.tree.selection_set(self.tree.get_children()[0])
            self.search_lbl.config(text=f"Found {len(infos)} cop{'y' if len(infos) == 1 else 'ies'}. "
                                        "Pick the one to update, or install somewhere else below.")
        else:
            self.mode.set("new")
            self.search_lbl.config(text="No copy of nulabel found in the usual places (Desktop, Documents, "
                                        "Downloads, OneDrive, Program Files). Use Install to this folder.")
        self._mode()

    def _browse(self):
        d = filedialog.askdirectory(title="Install nulabel to (or pick the folder of an existing copy)",
                                    initialdir=os.path.dirname(self.path.get()) or os.path.expanduser("~"))
        if d:
            self.path.set(os.path.normpath(d))
            self.mode.set("new")
            self._mode()

    def target(self):
        if self.mode.get() == "update":
            sel = self.tree.selection()
            return self.found[sel[0]]["folder"] if sel else ""
        return self.path.get().strip()

    def _mode(self):
        t = self.target()
        upd = bool(t) and is_install(t)
        self.go_btn.config(text="Update" if upd else "Install")
        self.go_btn.state(["!disabled"] if t else ["disabled"])
        if self.mode.get() == "update" and not t:
            self.status.config(text="", style="TLabel")
        elif t:
            have = install_info(t)["version"]
            have = "an older version" if have == "old" else ("unknown version" if have == "?" else f"v{have}")
            what = (f"Updates the copy in {t} ({have} → v{self.version})." if upd
                    else f"Installs a new copy in {t}.")
            self.status.config(text=what, style="TLabel")

    # ---- do it
    def go(self):
        t = self.target()
        if not t:
            return
        t = os.path.abspath(t)
        upd = is_install(t)
        if not upd and os.path.isdir(t) and os.listdir(t):
            if not messagebox.askyesno("Folder not empty", f"{t}\nalready has other files in it.\n\n"
                                       "Install nulabel there anyway? (Nothing in it is deleted.)"):
                return
        if upd:
            have = install_info(t)["version"]
            if have not in ("?", "old") and vkey(have) > vkey(self.version):
                if not messagebox.askyesno("Newer version there", f"The copy in {t} is v{have}, newer than this "
                                           f"setup (v{self.version}).\n\nReplace it with the older v{self.version}?"):
                    return
        pids = running_from(t)
        while pids:
            ans = messagebox.askyesnocancel(
                "nulabel is open", f"nulabel is running from\n{t}\n\nClose it before updating.\n\n"
                "Yes = close it for me (it saves your table first)\nNo = I closed it, check again")
            if ans is None:
                return
            if ans:
                if not close_gracefully(pids):
                    messagebox.showwarning("nulabel is open", "nulabel didn't close (a dialog may be open in it). "
                                                              "Close it yourself, then click Update again.")
                    return
            pids = running_from(t)
        self.go_btn.state(["disabled"])
        self.status.config(text="Working…", style="TLabel")
        self.update()
        lines = []
        try:
            rep = install(t, self.payload, lines.append)
        except PermissionError as ex:
            self.go_btn.state(["!disabled"])
            self.status.config(style="Err.TLabel", text=f"✖ No permission to write to {t}.\n{ex}\n"
                               "Pick a folder you can write to (e.g. in Documents), or run setup as administrator.")
            return
        except OSError as ex:
            self.go_btn.state(["!disabled"])
            self.status.config(style="Err.TLabel", text=f"✖ Couldn't finish: {ex}")
            return
        exe = os.path.join(t, EXE)
        made = []
        if self.desk.get() and known_folder(DESKTOP):
            if make_shortcut(os.path.join(known_folder(DESKTOP), "nulabel.lnk"), exe, t):
                made.append("Desktop")
        if self.start.get() and known_folder(PROGRAMS):
            if make_shortcut(os.path.join(known_folder(PROGRAMS), "nulabel.lnk"), exe, t):
                made.append("Start menu")
        kept = (f"\nYour own versions kept: {', '.join(os.path.basename(k) for k in rep['kept'][:6])}"
                + ("…" if len(rep["kept"]) > 6 else "")) if rep["kept"] else ""
        self.status.config(style="Ok.TLabel", text=(
            f"✔ nulabel v{rep['version']} is {'updated' if upd else 'installed'} in {t}\n"
            f"{len(rep['added'])} new template(s)/preset(s) added.{kept}"
            + (f"\nShortcut: {' and '.join(made)}." if made else "")
            + (f"\nOld program files saved in {os.path.relpath(rep['backup'], t)}." if rep["backup"] else "")))
        self.go_btn.config(text="Done", command=self.destroy)
        self.go_btn.state(["!disabled"])
        if self.launch.get():
            subprocess.Popen([exe], cwd=t)


def make_payload(out, src=None):
    """Collect the files setup installs from a nulabel folder into `out` (used when building)."""
    src = src or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    if os.path.isdir(out):
        shutil.rmtree(out)
    os.makedirs(out)
    for f in PROGRAM_FILES:
        shutil.copy2(os.path.join(src, f), os.path.join(out, f))
    for d in PROGRAM_DIRS + KEEP_DIRS:
        if os.path.isdir(os.path.join(src, d)):
            shutil.copytree(os.path.join(src, d), os.path.join(out, d),
                            ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
    print("payload:", out)


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "--make-payload":
        make_payload(sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
    else:
        Setup().mainloop()
