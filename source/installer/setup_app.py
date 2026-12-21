"""InkFolio Setup: a single .exe that installs (or updates, or removes) the app.

Installs for the person signed in, so no admin rights are needed:
  - the app in %LOCALAPPDATA%\\Programs\\InkFolio (with a copy of this program as the uninstaller)
  - Start menu and (optional) desktop shortcuts
  - "Open with" and Default apps entries for PDFs, with a PDF file icon
  - an entry in Settings > Apps > Installed apps
The app itself is packed inside this .exe as payload.zip (built by build_app.bat).

Command line (for IT): --silent [--dir PATH] [--no-register] [--no-desktop] installs without the
wizard; --uninstall [--silent] removes it. --no-register (testing) skips shortcuts and Windows settings.
"""
import ctypes
import os
import shutil
import subprocess
import sys
import threading
import traceback
import winreg
import zipfile
import tkinter as tk
from tkinter import messagebox, ttk

APP = "InkFolio"
VERSION = "3.1"
PUBLISHER = "InkFolio"
EXE_NAME = "InkFolio.exe"
UNINSTALLER = "Uninstall InkFolio.exe"
PROGID = "InkFolio.pdf"
DEFAULT_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "Programs", APP)
DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), APP)
UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\InkFolio"
NO_WINDOW = 0x08000000
BRAND = "#c9621f"
NAVY = "#1d2a3a"


def res(name):
    return os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))), name)


def log(text):
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(os.path.join(DATA_DIR, "setup.log"), "a", encoding="utf-8") as f:
            f.write(text + "\n")
    except OSError:
        pass


# ---------- Windows bits ----------
def app_running():
    out = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {EXE_NAME}", "/NH"], capture_output=True, text=True,
                         creationflags=NO_WINDOW).stdout
    return EXE_NAME.lower() in out.lower()


def special_folder(name):
    # Programs = Start menu programs; Desktop
    csidl = {"Programs": 2, "Desktop": 0}[name]
    buf = ctypes.create_unicode_buffer(260)
    ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf)
    return buf.value


def make_shortcut(lnk, target, icon):
    ps = ("$s=(New-Object -ComObject WScript.Shell).CreateShortcut($env:LNK);$s.TargetPath=$env:TGT;"
          "$s.WorkingDirectory=(Split-Path $env:TGT);$s.IconLocation=$env:ICO;"
          "$s.Description='Read, combine, split and add to PDFs';$s.Save()")
    env = dict(os.environ, LNK=lnk, TGT=target, ICO=icon)
    subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], env=env, check=True,
                   creationflags=NO_WINDOW, capture_output=True)


def reg_set(path, values=None, default=None):
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_WRITE) as k:
        if default is not None:
            winreg.SetValueEx(k, "", 0, winreg.REG_SZ, default)
        for name, val in (values or {}).items():
            if isinstance(val, int):
                winreg.SetValueEx(k, name, 0, winreg.REG_DWORD, val)
            elif isinstance(val, bytes):
                winreg.SetValueEx(k, name, 0, winreg.REG_NONE, val)
            else:
                winreg.SetValueEx(k, name, 0, winreg.REG_SZ, val)


def reg_delete_tree(path):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_ALL_ACCESS) as k:
            while True:
                try:
                    sub = winreg.EnumKey(k, 0)
                except OSError:
                    break
                reg_delete_tree(path + "\\" + sub)
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path)
    except FileNotFoundError:
        pass


def reg_delete_value(path, name):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_SET_VALUE) as k:
            winreg.DeleteValue(k, name)
    except FileNotFoundError:
        pass


def shell_changed():
    ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)


def installed_version():
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY) as k:
            return winreg.QueryValueEx(k, "DisplayVersion")[0]
    except OSError:
        return None


# ---------- install / uninstall ----------
def install(dest, desktop=True, register=True, progress=lambda f, t: None):
    exe = os.path.join(dest, EXE_NAME)
    progress(0, "Removing the old version…")
    if os.path.isdir(dest):
        shutil.rmtree(dest)
    os.makedirs(dest, exist_ok=True)
    with zipfile.ZipFile(res("payload.zip")) as z:
        names = z.namelist()
        for i, n in enumerate(names):
            z.extract(n, dest)
            if i % 25 == 0:
                progress(0.05 + 0.75 * i / len(names), "Copying files…")
    if getattr(sys, "frozen", False):
        shutil.copy2(sys.executable, os.path.join(dest, UNINSTALLER))
    if register:
        progress(0.85, "Adding shortcuts…")
        make_shortcut(os.path.join(special_folder("Programs"), APP + ".lnk"), exe, exe + ",0")
        desk = os.path.join(special_folder("Desktop"), APP + ".lnk")
        if desktop:
            make_shortcut(desk, exe, exe + ",0")
        elif os.path.exists(desk):
            os.remove(desk)
        progress(0.92, "Setting up PDF files…")
        open_cmd = f'"{exe}" "%1"'
        doc_icon = os.path.join(dest, "_internal", "pdf_doc.ico")
        cls = r"Software\Classes"
        reg_set(fr"{cls}\{PROGID}", {"FriendlyTypeName": "PDF document"}, "PDF document")
        reg_set(fr"{cls}\{PROGID}\DefaultIcon", default=doc_icon if os.path.exists(doc_icon) else exe + ",0")
        reg_set(fr"{cls}\{PROGID}\shell\open\command", default=open_cmd)
        reg_set(fr"{cls}\.pdf\OpenWithProgids", {PROGID: b""})
        reg_set(fr"{cls}\Applications\{EXE_NAME}", {"FriendlyAppName": APP})
        reg_set(fr"{cls}\Applications\{EXE_NAME}\shell\open\command", default=open_cmd)
        reg_set(fr"{cls}\Applications\{EXE_NAME}\SupportedTypes", {".pdf": ""})
        reg_set(r"Software\InkFolio\Capabilities", {"ApplicationName": APP,
                "ApplicationDescription": "Read, combine, split and add to PDFs. Works offline."})
        reg_set(r"Software\InkFolio\Capabilities\FileAssociations", {".pdf": PROGID})
        reg_set(r"Software\RegisteredApplications", {APP: r"Software\InkFolio\Capabilities"})
        size_kb = sum(os.path.getsize(os.path.join(r, f)) for r, _, fs in os.walk(dest) for f in fs) // 1024
        reg_set(UNINSTALL_KEY, {
            "DisplayName": APP, "DisplayVersion": VERSION, "Publisher": PUBLISHER,
            "DisplayIcon": exe + ",0", "InstallLocation": dest,
            "UninstallString": f'"{os.path.join(dest, UNINSTALLER)}" --uninstall',
            "QuietUninstallString": f'"{os.path.join(dest, UNINSTALLER)}" --uninstall --silent',
            "NoModify": 1, "NoRepair": 1, "EstimatedSize": size_kb,
        })
        shell_changed()
    progress(1, "Done")
    return exe


def uninstall(dest, register=True):
    if register:
        unregister()
    # This program may be running from inside the folder, so the folder goes once it has closed.
    here = os.path.dirname(os.path.abspath(sys.executable))
    if os.path.normcase(here) == os.path.normcase(os.path.abspath(dest)):
        subprocess.Popen(f'cmd /c timeout /t 2 /nobreak >nul & rmdir /s /q "{dest}"', creationflags=NO_WINDOW)
    else:
        shutil.rmtree(dest, ignore_errors=True)


def unregister():
    for lnk in (os.path.join(special_folder("Programs"), APP + ".lnk"), os.path.join(special_folder("Desktop"), APP + ".lnk")):
        if os.path.exists(lnk):
            os.remove(lnk)
    cls = r"Software\Classes"
    reg_delete_tree(fr"{cls}\{PROGID}")
    reg_delete_value(fr"{cls}\.pdf\OpenWithProgids", PROGID)
    reg_delete_tree(fr"{cls}\Applications\{EXE_NAME}")
    reg_delete_tree(r"Software\InkFolio")
    reg_delete_value(r"Software\RegisteredApplications", APP)
    reg_delete_tree(UNINSTALL_KEY)
    shell_changed()
    shutil.rmtree(DATA_DIR, ignore_errors=True)


# ---------- the wizard ----------
class Wizard(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP} {VERSION} Setup")
        self.resizable(False, False)
        try:
            self.iconbitmap(res("icon.ico"))
        except tk.TclError:
            pass
        w, h = 620, 420
        self.geometry(f"{w}x{h}+{(self.winfo_screenwidth() - w) // 2}+{(self.winfo_screenheight() - h) // 3}")
        self.configure(bg="white")
        style = ttk.Style(self)
        style.theme_use("vista" if "vista" in style.theme_names() else style.theme_use())
        style.configure("TCheckbutton", background="white", font=("Segoe UI", 10))
        style.configure("brand.Horizontal.TProgressbar", troughcolor="#eee", background=BRAND)
        side = tk.Frame(self, bg=NAVY, width=170)
        side.pack(side="left", fill="y"); side.pack_propagate(False)
        try:
            self.logo = tk.PhotoImage(file=res("setup_logo.png"))
            tk.Label(side, image=self.logo, bg=NAVY).pack(pady=(40, 12))
        except tk.TclError:
            pass
        tk.Label(side, text="InkFolio", bg=NAVY, fg="white", font=("Sitka Heading", 22, "bold"), justify="center").pack()
        tk.Label(side, text=f"Version {VERSION}", bg=NAVY, fg="#c8d1dc", font=("Segoe UI", 9)).pack(pady=(6, 0))
        right = tk.Frame(self, bg="white"); right.pack(side="left", fill="both", expand=True)
        self.body = tk.Frame(right, bg="white", padx=30, pady=26); self.body.pack(fill="both", expand=True)
        bar = tk.Frame(right, bg="#f3f3f3", padx=16, pady=12); bar.pack(fill="x", side="bottom")
        self.btn_cancel = ttk.Button(bar, text="Cancel", command=self.cancel); self.btn_cancel.pack(side="right")
        self.btn_next = ttk.Button(bar, text="Next >", command=self.next); self.btn_next.pack(side="right", padx=(0, 8))
        self.btn_back = ttk.Button(bar, text="< Back", command=self.back); self.btn_back.pack(side="right", padx=(0, 4))
        self.desktop = tk.BooleanVar(value=True)
        self.default = tk.BooleanVar(value=True)
        self.launch = tk.BooleanVar(value=True)
        self.step = 0
        self.busy = False
        self.protocol("WM_DELETE_WINDOW", self.cancel)
        self.show()

    def clear(self):
        for w in self.body.winfo_children():
            w.destroy()

    def h1(self, text):
        tk.Label(self.body, text=text, bg="white", font=("Segoe UI Semibold", 15), anchor="w", justify="left").pack(fill="x")

    def p(self, text, pady=(10, 0), fg="#333"):
        tk.Label(self.body, text=text, bg="white", fg=fg, font=("Segoe UI", 10), anchor="w", justify="left",
                 wraplength=390).pack(fill="x", pady=pady)

    def show(self):
        self.clear()
        self.btn_back.state(["!disabled"] if self.step == 1 else ["disabled"])
        if self.step == 0:
            old = installed_version()
            self.h1(f"Install {APP}")
            self.p("Read PDFs, combine and split them, take pages out, and add text, links, highlights, "
                   "signatures and black-outs. Everything stays on this computer.")
            self.p(f"An older version ({old}) is installed. Setup will update it." if old else
                   "It installs for you only and doesn't need admin rights.", pady=(14, 0))
            self.p(f"Installs to: {DEFAULT_DIR}", pady=(14, 0), fg="#777")
            self.btn_next.config(text="Next >")
        elif self.step == 1:
            self.h1("Choose options")
            ttk.Checkbutton(self.body, text="Put a shortcut on the desktop", variable=self.desktop).pack(anchor="w", pady=(16, 6))
            ttk.Checkbutton(self.body, text="Open PDFs with InkFolio", variable=self.default).pack(anchor="w")
            self.p("Windows asks you to confirm this: when Setup finishes, the Default apps settings open. "
                   "Next to \".pdf\", choose InkFolio.", pady=(4, 0), fg="#666")
            self.btn_next.config(text="Install")
        elif self.step == 2:
            self.h1("Installing…")
            self.status = tk.Label(self.body, text="Starting…", bg="white", fg="#555", font=("Segoe UI", 10), anchor="w")
            self.status.pack(fill="x", pady=(18, 8))
            self.bar = ttk.Progressbar(self.body, style="brand.Horizontal.TProgressbar", maximum=1.0, length=380)
            self.bar.pack(anchor="w")
            for b in (self.btn_back, self.btn_next, self.btn_cancel):
                b.state(["disabled"])
            self.busy = True
            threading.Thread(target=self.run_install, daemon=True).start()
        elif self.step == 3:
            self.h1(f"{APP} is installed")
            self.p("You'll find it in the Start menu" + (" and on the desktop." if self.desktop.get() else "."))
            if self.default.get():
                self.p("The Default apps settings will open next: choose InkFolio next to \".pdf\".", pady=(10, 0))
            ttk.Checkbutton(self.body, text=f"Open {APP} now", variable=self.launch).pack(anchor="w", pady=(18, 0))
            self.btn_next.config(text="Finish"); self.btn_next.state(["!disabled"])
            self.btn_cancel.state(["disabled"]); self.btn_back.state(["disabled"])

    def progress(self, frac, text):
        self.after(0, lambda: (self.bar.configure(value=frac), self.status.configure(text=text)))

    def run_install(self):
        try:
            self.exe = install(DEFAULT_DIR, self.desktop.get(), True, self.progress)
            self.after(0, self.done)
        except Exception as e:
            log(traceback.format_exc())
            self.after(0, lambda: self.failed(e))

    def done(self):
        self.busy = False
        self.step = 3
        self.show()

    def failed(self, e):
        self.busy = False
        messagebox.showerror(APP, f"Setup couldn't finish:\n\n{e}\n\nDetails are in {os.path.join(DATA_DIR, 'setup.log')}.")
        self.destroy()

    def next(self):
        if self.step == 1:
            while app_running():
                if not messagebox.askokcancel(APP, f"{APP} is open. Save your work and close it, then click OK."):
                    return
        if self.step == 3:
            if self.default.get():
                os.startfile("ms-settings:defaultapps?registeredAppUser=InkFolio")
            if self.launch.get():
                subprocess.Popen([self.exe], close_fds=True)
            self.destroy()
            return
        self.step += 1
        self.show()

    def back(self):
        if self.step == 1:
            self.step = 0
            self.show()

    def cancel(self):
        if self.busy:
            return
        if self.step == 3 or messagebox.askyesno(APP, "Cancel the install?"):
            self.destroy()


def main():
    args = sys.argv[1:]
    silent = "--silent" in args
    dest = DEFAULT_DIR
    if "--dir" in args and args.index("--dir") + 1 < len(args):
        dest = os.path.abspath(args[args.index("--dir") + 1])
    if "--uninstall" in args:
        if not silent and not messagebox.askyesno(APP, f"Remove {APP} from this computer?\n\nYour PDFs are not touched."):
            return
        if "--no-register" not in args:
            subprocess.run(["taskkill", "/F", "/IM", EXE_NAME], capture_output=True, creationflags=NO_WINDOW)
        uninstall(dest, "--no-register" not in args)
        if not silent:
            messagebox.showinfo(APP, f"{APP} has been removed.")
        return
    if silent:
        install(dest, "--no-desktop" not in args, "--no-register" not in args)
        return
    ctypes.windll.shcore.SetProcessDpiAwareness(1) if hasattr(ctypes.windll, "shcore") else None
    Wizard().mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        log(traceback.format_exc())
        if "--silent" not in sys.argv:
            messagebox.showerror(APP, f"Something went wrong:\n\n{e}")
        sys.exit(1)
