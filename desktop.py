"""
Desktop Studio Launcher — Exact Replica of the Web Studio
Starts the shared Flask app.py server locally and opens the Web Studio UI
in a native desktop window (pywebview if available, otherwise Edge/Chrome app mode).
"""

import os
import sys
import socket
import shutil
import subprocess
import threading
import time
import webbrowser

if getattr(sys, 'frozen', False):
    ROOT_DIR = getattr(sys, '_MEIPASS', os.path.dirname(sys.executable))
else:
    ROOT_DIR = os.path.dirname(os.path.abspath(__file__))

if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

os.environ["SCORM_DESKTOP"] = "1"

from app import app as flask_app


def _find_free_port():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def _find_app_browser():
    if sys.platform == "darwin":
        mac_candidates = [
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
            "/Applications/Chromium.app/Contents/MacOS/Chromium",
        ]
        return next((c for c in mac_candidates if os.path.exists(c)), None)
    candidates = [
        shutil.which("msedge"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        shutil.which("chrome"),
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    return next((c for c in candidates if c and os.path.exists(c)), None)


_SINGLE_INSTANCE_PORT = 48955
_instance_lock_sock = None


def _focus_existing_window():
    try:
        import webview
        for w in list(getattr(webview, "windows", []) or []):
            try:
                w.restore()
            except Exception:
                pass
            try:
                w.show()
            except Exception:
                pass
    except Exception:
        pass
    if sys.platform == "win32":
        try:
            import ctypes
            hwnd = ctypes.windll.user32.FindWindowW(None, "SCORM Studio")
            if hwnd:
                ctypes.windll.user32.ShowWindow(hwnd, 9)  # SW_RESTORE
                ctypes.windll.user32.SetForegroundWindow(hwnd)
        except Exception:
            pass


def _acquire_single_instance_lock():
    """Ensure only one SCORM Studio desktop instance runs; signal existing instance to focus."""
    global _instance_lock_sock
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    if sys.platform == "win32" and hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
        try:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        except Exception:
            pass
    try:
        sock.bind(("127.0.0.1", _SINGLE_INSTANCE_PORT))
        sock.listen(4)
        _instance_lock_sock = sock
    except OSError:
        try:
            sock.close()
        except Exception:
            pass
        try:
            with socket.create_connection(("127.0.0.1", _SINGLE_INSTANCE_PORT), timeout=1.5) as client:
                client.sendall(b"FOCUS\n")
        except Exception:
            pass
        return False

    def _listen():
        while True:
            try:
                conn, _ = sock.accept()
                try:
                    data = conn.recv(64)
                    if b"FOCUS" in data:
                        _focus_existing_window()
                finally:
                    conn.close()
            except OSError:
                break

    t = threading.Thread(target=_listen, daemon=True)
    t.start()
    return True


def launch_desktop_studio():
    if not _acquire_single_instance_lock():
        return
    port = _find_free_port()
    url = f"http://127.0.0.1:{port}/"

    server_thread = threading.Thread(
        target=lambda: flask_app.run(host="127.0.0.1", port=port, debug=False, use_reloader=False, threaded=True),
        daemon=True,
    )
    server_thread.start()
    time.sleep(0.6)

    try:
        import webview
        webview.create_window(
            "SCORM Studio",
            url,
            width=1360,
            height=860,
            min_size=(1024, 680),
            maximized=True,
        )
        webview.start()
        return
    except Exception:
        pass

    browser_exe = _find_app_browser()
    if browser_exe:
        proc = subprocess.Popen([browser_exe, f"--app={url}", "--start-maximized"])
        proc.wait()
    else:
        webbrowser.open(url)
        try:
            while True:
                time.sleep(1)
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    launch_desktop_studio()
