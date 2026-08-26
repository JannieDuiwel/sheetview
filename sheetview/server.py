"""A tiny local HTTP server that serves the viewer and reads spreadsheets."""

import argparse
import json
import mimetypes
import os
import threading
import time
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from sheetview.readers import ReadError, read_workbook
from sheetview.writers import WriteError, write_workbook

HOST = "127.0.0.1"
PORT = 8731

# Seconds without a request before the server stops itself. The page sends a
# heartbeat while it is open, so this measures "no tab open", not "not clicking".
IDLE_TIMEOUT = 600

STATIC_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static")

# Windows registry entries sometimes map .js to text/plain, which makes the
# browser refuse it as an ES module. Pin the types we care about.
mimetypes.add_type("text/javascript", ".js")
mimetypes.add_type("text/css", ".css")

_STATUS_FOR_CODE = {
    "not_found": 404,
    "unsupported_format": 415,
    "locked": 423,
    "decode_failed": 422,
    "parse_failed": 422,
    "read_only": 409,
    "multi_sheet_csv": 409,
    "write_failed": 500,
}


class Handler(BaseHTTPRequestHandler):
    server_version = "SheetView"

    def log_message(self, fmt, *args):
        """Keep the console quiet; the browser is the interface."""

    def do_GET(self):
        self.server.last_activity = time.monotonic()
        parsed = urllib.parse.urlparse(self.path)
        route = parsed.path
        if route == "/health":
            return self._send_json(200, {"status": "ok"})
        if route == "/api/open":
            return self._handle_open(parsed)
        if route == "/":
            return self._send_static("index.html")
        if route.startswith("/static/"):
            return self._send_static(route[len("/static/"):])
        self._not_found()

    def do_POST(self):
        self.server.last_activity = time.monotonic()
        if urllib.parse.urlparse(self.path).path != "/api/save":
            return self._not_found()
        length = int(self.headers.get("Content-Length") or 0)
        try:
            payload = json.loads(self.rfile.read(length))
        except (ValueError, UnicodeDecodeError):
            return self._send_json(
                400,
                {"error": {"code": "bad_request", "message": "Body is not valid JSON"}},
            )
        if not isinstance(payload, dict) or "sheets" not in payload:
            return self._send_json(
                400,
                {"error": {"code": "bad_request", "message": "Body is not a workbook"}},
            )
        try:
            written = write_workbook(payload, payload.get("save_as"))
        except WriteError as err:
            status = _STATUS_FOR_CODE.get(err.code, 500)
            return self._send_json(
                status, {"error": {"code": err.code, "message": err.message}}
            )
        self._send_json(200, {"path": written})

    def _handle_open(self, parsed):
        paths = urllib.parse.parse_qs(parsed.query).get("path")
        if not paths or not paths[0]:
            return self._send_json(
                400,
                {"error": {"code": "bad_request", "message": "Missing 'path' parameter"}},
            )
        try:
            workbook = read_workbook(paths[0])
        except ReadError as err:
            status = _STATUS_FOR_CODE.get(err.code, 422)
            return self._send_json(
                status, {"error": {"code": err.code, "message": err.message}}
            )
        self._send_json(200, workbook)

    def _send_static(self, name):
        safe = os.path.normpath(name).replace("\\", "/")
        if safe.startswith("..") or os.path.isabs(safe):
            return self._not_found()
        full = os.path.join(STATIC_DIR, safe)
        if not os.path.isfile(full):
            return self._not_found()
        content_type = mimetypes.guess_type(full)[0] or "application/octet-stream"
        with open(full, "rb") as handle:
            body = handle.read()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _not_found(self):
        self._send_json(404, {"error": {"code": "not_found", "message": "Not found"}})

    def _send_json(self, status, payload):
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


class Server(ThreadingHTTPServer):
    """A server that refuses to share its port.

    http.server sets allow_reuse_address, which on Windows lets a second
    process bind a port that is already being listened on. Both then hold it
    and requests land on whichever the OS picks, so an old build can keep
    answering after a new one appears to have started. Failing to bind is far
    easier to diagnose than that.
    """

    allow_reuse_address = os.name != "nt"


def build_server(port=PORT, idle_timeout=IDLE_TIMEOUT):
    """Create the server without starting it. Port 0 binds an ephemeral port."""
    httpd = Server((HOST, port), Handler)
    httpd.idle_timeout = idle_timeout
    httpd.last_activity = time.monotonic()
    return httpd


def start_idle_monitor(httpd, interval=None):
    """Stop the server once nothing has talked to it for idle_timeout seconds.

    Returns the watcher thread, or None when idle shutdown is disabled.
    """
    if not httpd.idle_timeout:
        return None
    if interval is None:
        interval = min(30.0, httpd.idle_timeout / 2.0)

    def watch():
        while True:
            time.sleep(interval)
            idle_for = time.monotonic() - httpd.last_activity
            if idle_for >= httpd.idle_timeout:
                # shutdown() blocks until serve_forever() returns, so it must
                # not run on the serving thread.
                httpd.shutdown()
                return

    thread = threading.Thread(target=watch, daemon=True, name="idle-monitor")
    thread.start()
    return thread


def main(argv=None):
    parser = argparse.ArgumentParser(prog="sheetview.server")
    parser.add_argument("--port", type=int, default=PORT)
    parser.add_argument(
        "--idle-timeout",
        type=float,
        default=IDLE_TIMEOUT,
        metavar="SECONDS",
        help="stop once idle this long; 0 runs forever (default: %(default)s)",
    )
    args = parser.parse_args(argv)

    httpd = build_server(port=args.port, idle_timeout=args.idle_timeout)
    start_idle_monitor(httpd)
    if args.idle_timeout:
        print(
            "SheetView listening on http://{}:{} (stops after {:g}s idle)".format(
                HOST, args.port, args.idle_timeout
            )
        )
    else:
        print("SheetView listening on http://{}:{}".format(HOST, args.port))
    try:
        httpd.serve_forever()
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
