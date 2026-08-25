"""Double-click entry point: ensure the server is up, then open the browser."""

import os
import pathlib
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser

from sheetview.server import HOST, PORT

CREATE_NO_WINDOW = 0x08000000


def is_running(timeout=0.4):
    """True when a SheetView server answers on the expected port."""
    url = "http://{}:{}/health".format(HOST, PORT)
    try:
        with urllib.request.urlopen(url, timeout=timeout) as response:
            return response.status == 200
    except (urllib.error.URLError, OSError):
        return False


def start_server():
    """Spawn the server as a detached, windowless process."""
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    executable = sys.executable
    if executable.lower().endswith("pythonw.exe"):
        candidate = executable[: -len("pythonw.exe")] + "python.exe"
        if os.path.exists(candidate):
            executable = candidate
    subprocess.Popen(
        [executable, "-m", "sheetview.server"],
        cwd=root,
        creationflags=CREATE_NO_WINDOW if os.name == "nt" else 0,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


def wait_for_server(attempts=40, delay=0.25):
    """Poll health until the server answers or we give up (~10 seconds)."""
    for _ in range(attempts):
        if is_running():
            return True
        time.sleep(delay)
    return False


def viewer_url(path):
    """Build the viewer URL for one file."""
    absolute = str(pathlib.Path(path).resolve())
    return "http://{}:{}/?file={}".format(HOST, PORT, urllib.parse.quote(absolute))


def fail(message):
    """Report a failure. There is no console to print to under pythonw.exe."""
    try:
        import ctypes

        ctypes.windll.user32.MessageBoxW(0, message, "SheetView", 0x10)
    except Exception:
        sys.stderr.write(message + "\n")


def main(argv):
    if not argv:
        fail("SheetView needs a file to open.\n\nUsage: launcher.pyw <file>")
        return 2
    if not is_running():
        start_server()
        if not wait_for_server():
            fail("SheetView could not start its local server on port {}.".format(PORT))
            return 1
    webbrowser.open(viewer_url(argv[0]))
    return 0
