"""A tiny local HTTP server that serves the viewer and reads spreadsheets."""

import json
import mimetypes
import os
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from sheetview.readers import ReadError, read_workbook

HOST = "127.0.0.1"
PORT = 8731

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
}


class Handler(BaseHTTPRequestHandler):
    server_version = "SheetView"

    def log_message(self, fmt, *args):
        """Keep the console quiet; the browser is the interface."""

    def do_GET(self):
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


def build_server(port=PORT):
    """Create the server without starting it. Port 0 binds an ephemeral port."""
    return ThreadingHTTPServer((HOST, port), Handler)


def main():
    httpd = build_server()
    print("SheetView listening on http://{}:{}".format(HOST, PORT))
    httpd.serve_forever()


if __name__ == "__main__":
    main()
