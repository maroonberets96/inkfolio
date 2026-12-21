"""InkFolio as a Windows desktop app.

Shows "InkFolio.html" in a native window (Microsoft Edge WebView2, built into Windows 11) and gives
the page what a browser can't: the PDF that Windows asks it to open (double-click, Open with),
the normal Open, Save and folder windows, Recent files, links opening in the web browser, the
window title, and a warning before closing with unsaved changes. Only one window runs: a PDF
double-clicked while it is open becomes a new tab there. Nothing is sent over the internet.
"""
import base64
import ctypes
import json
import os
import secrets
import shutil
import socket
import subprocess
import sys
import threading
import traceback
import webbrowser
from datetime import datetime

import webview

APP_TITLE = "InkFolio"
APP_VERSION = "3.1"
BASE_DIR = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA", BASE_DIR), APP_TITLE)


def resource(name):
    here = getattr(sys, "_MEIPASS", None)
    if here:
        return os.path.join(here, name)
    # Running from source: the built page sits in the folder above source\
    for p in (os.path.join(BASE_DIR, name), os.path.join(BASE_DIR, "..", name)):
        if os.path.exists(p):
            return os.path.abspath(p)
    return os.path.join(BASE_DIR, name)


def log_error(text):
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(os.path.join(DATA_DIR, "error.log"), "a", encoding="utf-8") as f:
            f.write(f"--- {datetime.now():%Y-%m-%d %H:%M:%S} (v{APP_VERSION})\n{text}\n")
    except OSError:
        pass


def message_box(text, error=False):
    ctypes.windll.user32.MessageBoxW(None, text, APP_TITLE, 0x10 if error else 0x40)


def dialog_kind(name):
    # pywebview 5+ uses webview.FileDialog.SAVE etc; older versions webview.SAVE_DIALOG
    fd = getattr(webview, "FileDialog", None)
    return getattr(fd, name, None) if fd else getattr(webview, f"{name}_DIALOG")


def unique_path(folder, name):
    base, ext = os.path.splitext(name)
    path, n = os.path.join(folder, name), 2
    while os.path.exists(path):
        path = os.path.join(folder, f"{base} ({n}){ext}")
        n += 1
    return path


OFFICE_EXT = {".doc": "word", ".docx": "word", ".docm": "word", ".rtf": "word", ".odt": "word", ".txt": "word",
              ".xls": "excel", ".xlsx": "excel", ".xlsm": "excel", ".xlsb": "excel", ".ods": "excel", ".csv": "excel",
              ".ppt": "powerpoint", ".pptx": "powerpoint", ".pptm": "powerpoint", ".odp": "powerpoint"}
OPEN_TYPES = ("PDFs, pictures and Office files (*.pdf;*.jpg;*.jpeg;*.png;*.gif;*.bmp;*.webp;*.tif;*.tiff;"
              + ";".join("*" + e for e in OFFICE_EXT) + ")", "All files (*.*)")
SETTINGS = os.path.join(DATA_DIR, "settings.json")
CONVERT_DIR = os.path.join(DATA_DIR, "converted")

# Word, Excel or PowerPoint (whichever is installed on this PC) saves the file as a PDF. The file is
# opened read-only and never changed. A password-protected file fails rather than asking.
CONVERT_PS = r"""
param([string]$In, [string]$Out, [string]$Kind)
$ErrorActionPreference = 'Stop'
$app = $null
try {
  if ($Kind -eq 'word') {
    $app = New-Object -ComObject Word.Application; $app.Visible = $false; $app.DisplayAlerts = 0
    $d = $app.Documents.Open($In, $false, $true, $false, 'x')
    $d.ExportAsFixedFormat($Out, 17); $d.Close(0)
  } elseif ($Kind -eq 'excel') {
    $app = New-Object -ComObject Excel.Application; $app.Visible = $false; $app.DisplayAlerts = $false
    $b = $app.Workbooks.Open($In, 0, $true, [Type]::Missing, 'x')
    $b.ExportAsFixedFormat(0, $Out); $b.Close($false)
  } else {
    $app = New-Object -ComObject PowerPoint.Application
    $p = $app.Presentations.Open($In, -1, 0, 0)
    $p.SaveAs($Out, 32); $p.Close()
  }
} finally { if ($app) { try { $app.Quit() } catch {} ; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } }
"""


def load_settings():
    try:
        with open(SETTINGS, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_settings(data):
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(SETTINGS, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=1)
    except OSError:
        pass


def file_item(path):
    return {"name": os.path.basename(path), "path": path, "folder": os.path.dirname(path)}


class Api:
    def __init__(self, paths):
        self._window = None
        self._paths = paths
        self._dirty = False

    # Files Windows asked us to open
    def startup_files(self):
        return [file_item(p) for p in self._paths]

    def open_files(self):
        result = self._window.create_file_dialog(dialog_kind("OPEN"), allow_multiple=True, file_types=OPEN_TYPES)
        return [file_item(p) for p in (result or [])]

    def read_file(self, path):
        with open(path, "rb") as f:
            data = f.read()
        if path.lower().endswith(".pdf"):
            self._remember(path)
        return base64.b64encode(data).decode("ascii")

    # Recent files (paths only, kept in %LOCALAPPDATA%\InkFolio\settings.json)
    def _remember(self, path):
        s = load_settings()
        recent = [p for p in s.get("recent", []) if os.path.normcase(p) != os.path.normcase(path)]
        s["recent"] = ([path] + recent)[:15]
        save_settings(s)

    # The signer's saved signature, name and role (kept in settings.json on this computer only)
    def get_profile(self):
        return load_settings().get("signer")

    def set_profile(self, profile):
        s = load_settings()
        s["signer"] = profile
        save_settings(s)
        return True

    def whoami(self):
        user = os.environ.get("USERNAME", "")
        domain = os.environ.get("USERDOMAIN", "")
        return f"{domain}\\{user}" if domain and user and domain.upper() != os.environ.get("COMPUTERNAME", "").upper() else user

    def recent_files(self):
        return [file_item(p) for p in load_settings().get("recent", []) if os.path.isfile(p)][:10]

    # Choices remembered between saves (page numbers, smaller files)
    def get_prefs(self):
        return load_settings().get("prefs", {})

    def set_prefs(self, prefs):
        s = load_settings()
        s["prefs"] = prefs
        save_settings(s)
        return True

    # Word, Excel and PowerPoint files become PDFs (needs Microsoft Office on this PC)
    def convert_office(self, path):
        kind = OFFICE_EXT.get(os.path.splitext(path)[1].lower())
        if not kind:
            raise Exception("this type of file can't be turned into a PDF")
        os.makedirs(CONVERT_DIR, exist_ok=True)
        for old in os.listdir(CONVERT_DIR):   # tidy up earlier conversions
            try:
                os.remove(os.path.join(CONVERT_DIR, old))
            except OSError:
                pass
        token = secrets.token_hex(4)
        src = os.path.join(CONVERT_DIR, f"{token}{os.path.splitext(path)[1]}")
        out = os.path.join(CONVERT_DIR, f"{token}.pdf")
        script = os.path.join(CONVERT_DIR, f"{token}.ps1")
        shutil.copyfile(path, src)   # Office works on a copy, so the original can stay open elsewhere
        with open(script, "w", encoding="utf-8-sig") as f:
            f.write(CONVERT_PS)
        try:
            r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                                "-File", script, src, out, kind],
                               capture_output=True, text=True, timeout=180, creationflags=0x08000000)
        except subprocess.TimeoutExpired:
            raise Exception("Office took too long to open it")
        if r.returncode != 0 or not os.path.isfile(out):
            err = (r.stderr or r.stdout or "").strip()
            log_error(f"convert {path}\n{err}")
            app_name = {"word": "Word", "excel": "Excel", "powerpoint": "PowerPoint"}[kind]
            if "80040154" in err or "COM class factory" in err:
                raise Exception(f"Microsoft {app_name} isn't installed on this computer")
            if "password" in err.lower():
                raise Exception("it's protected with a password. Open it in Office and save it as a PDF")
            raise Exception(f"{app_name} couldn't turn it into a PDF. Open it in {app_name} and save it as a PDF")
        with open(out, "rb") as f:
            data = f.read()
        for p in (src, out, script):
            try:
                os.remove(p)
            except OSError:
                pass
        return {"name": os.path.splitext(os.path.basename(path))[0] + ".pdf", "b64": base64.b64encode(data).decode("ascii")}

    def convert_office_bytes(self, name, b64):
        """A Word or Excel file dropped on the window (no path): saved to a temporary file first."""
        os.makedirs(CONVERT_DIR, exist_ok=True)
        tmp = os.path.join(CONVERT_DIR, "dropped-" + secrets.token_hex(4) + os.path.splitext(name)[1])
        with open(tmp, "wb") as f:
            f.write(base64.b64decode(b64))
        try:
            res = self.convert_office(tmp)
        finally:
            try:
                os.remove(tmp)
            except OSError:
                pass
        res["name"] = os.path.splitext(name)[0] + ".pdf"
        return res

    # Saving
    def save_file(self, suggested, b64):
        result = self._window.create_file_dialog(dialog_kind("SAVE"), save_filename=suggested,
                                                 file_types=("PDF files (*.pdf)",))
        if not result:
            return None
        path = result if isinstance(result, str) else result[0]
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        try:
            with open(path, "wb") as f:
                f.write(base64.b64decode(b64))
        except PermissionError:
            raise Exception(f"{os.path.basename(path)} is open in another program or the folder is read-only. "
                            "Close it or choose another name.")
        return path

    def choose_folder(self):
        result = self._window.create_file_dialog(dialog_kind("FOLDER"))
        if not result:
            return None
        return result if isinstance(result, str) else result[0]

    def save_in_folder(self, folder, name, b64):
        path = unique_path(folder, name)   # never overwrites an existing file
        with open(path, "wb") as f:
            f.write(base64.b64decode(b64))
        return path

    # Window
    def set_dirty(self, dirty):
        self._dirty = bool(dirty)

    def set_title(self, title):
        if self._window:
            self._window.title = title

    def open_url(self, url):
        if str(url).lower().startswith(("http://", "https://", "mailto:", "tel:")):
            webbrowser.open(url)


# ---------- one window: a second launch hands its files to the first ----------
_mutex = None
PORT_FILE = os.path.join(DATA_DIR, "instance.json")


def already_running():
    global _mutex
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.CreateMutexW.restype = ctypes.c_void_p
        _mutex = kernel32.CreateMutexW(None, False, "Local\\InkFolio")
        return ctypes.get_last_error() == 183
    except Exception:
        return False


def pass_to_running(paths):
    """Send the files to the open window. True if it took them."""
    try:
        with open(PORT_FILE, encoding="utf-8") as f:
            info = json.load(f)
        with socket.create_connection(("127.0.0.1", int(info["port"])), timeout=3) as c:
            c.sendall(json.dumps({"token": info["token"], "paths": paths}).encode("utf-8") + b"\n")
            return c.recv(2) == b"ok"
    except Exception:
        return False


def bring_to_front(window):
    try:
        if getattr(window, "minimized", False):
            window.restore()
        hwnd = ctypes.windll.user32.FindWindowW(None, window.title)
        if hwnd:
            ctypes.windll.user32.ShowWindow(hwnd, 9 if ctypes.windll.user32.IsIconic(hwnd) else 5)
            ctypes.windll.user32.SetForegroundWindow(hwnd)
    except Exception:
        log_error(traceback.format_exc())


def listen_for_files(window):
    token = secrets.token_hex(16)
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv.bind(("127.0.0.1", 0))
    srv.listen(5)
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(PORT_FILE, "w", encoding="utf-8") as f:
        json.dump({"port": srv.getsockname()[1], "token": token}, f)

    def serve():
        while True:
            try:
                conn, _ = srv.accept()
                with conn:
                    msg = json.loads(conn.makefile(encoding="utf-8").readline())
                    if msg.get("token") != token:
                        continue
                    conn.sendall(b"ok")
                items = [file_item(p) for p in msg.get("paths", []) if os.path.isfile(p)]
                if items:
                    # setTimeout: don't make this thread wait while the page reads the files through the api
                    window.evaluate_js(f"setTimeout(() => openPaths({json.dumps(items)}, 'viewer'), 0); 1")
                bring_to_front(window)
            except Exception:
                log_error(traceback.format_exc())
    threading.Thread(target=serve, daemon=True).start()


def main():
    paths = [os.path.abspath(a) for a in sys.argv[1:] if os.path.isfile(a)]
    if already_running() and pass_to_running(paths):
        return
    api = Api(paths)
    title = f"{os.path.basename(paths[0])} - {APP_TITLE}" if paths else APP_TITLE
    window = webview.create_window(
        title, resource("InkFolio.html"), js_api=api,
        width=1300, height=880, min_size=(900, 600), maximized=True,
        background_color="#f5f5f7", text_select=True,
    )
    api._window = window

    def on_closing():
        if api._dirty:
            return window.create_confirmation_dialog(
                APP_TITLE, "You have changes that haven't been saved. Close anyway?")
        return True
    window.events.closing += on_closing
    try:
        listen_for_files(window)
    except Exception:
        log_error(traceback.format_exc())

    try:
        webview.start(http_server=True, private_mode=True, icon=resource("icon.ico"))
    except Exception:
        log_error(traceback.format_exc())
        message_box("InkFolio couldn't open its window. Microsoft Edge WebView2 may be missing.\n\n"
                    f"Details are in {os.path.join(DATA_DIR, 'error.log')}.", error=True)


if __name__ == "__main__":
    try:
        main()
    except Exception:
        log_error(traceback.format_exc())
        message_box(f"Something went wrong. Details are in {os.path.join(DATA_DIR, 'error.log')}.", error=True)
