import json
import threading
import time
import urllib.parse
import urllib.request

import pytest

from sheetview.server import build_server, start_idle_monitor


def serve(httpd):
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    return thread


def base_url(httpd):
    return "http://127.0.0.1:{}".format(httpd.server_address[1])


def test_default_timeout_is_ten_minutes():
    httpd = build_server(port=0)
    try:
        assert httpd.idle_timeout == 600
    finally:
        httpd.server_close()


def test_server_stops_itself_once_idle():
    httpd = build_server(port=0, idle_timeout=0.4)
    thread = serve(httpd)
    start_idle_monitor(httpd, interval=0.1)
    thread.join(timeout=5)
    assert not thread.is_alive(), "server should have shut itself down when idle"
    httpd.server_close()


def test_requests_keep_the_server_alive():
    """A heartbeat from an open tab must postpone the shutdown."""
    httpd = build_server(port=0, idle_timeout=0.6)
    thread = serve(httpd)
    start_idle_monitor(httpd, interval=0.1)
    url = base_url(httpd) + "/health"

    # Poll for longer than the timeout; the server must survive throughout.
    deadline = time.monotonic() + 1.8
    while time.monotonic() < deadline:
        with urllib.request.urlopen(url, timeout=2) as response:
            assert json.loads(response.read())["status"] == "ok"
        time.sleep(0.2)

    assert thread.is_alive(), "server died while it was still being used"

    # Once the heartbeats stop, it should go away on its own.
    thread.join(timeout=5)
    assert not thread.is_alive()
    httpd.server_close()


def test_opening_a_file_counts_as_activity(make_file):
    httpd = build_server(port=0, idle_timeout=0.6)
    thread = serve(httpd)
    start_idle_monitor(httpd, interval=0.1)
    path = make_file("a.csv", "x\n1\n")
    url = base_url(httpd) + "/api/open?path=" + urllib.parse.quote(path)

    deadline = time.monotonic() + 1.2
    while time.monotonic() < deadline:
        with urllib.request.urlopen(url, timeout=2):
            pass
        time.sleep(0.2)

    assert thread.is_alive()
    thread.join(timeout=5)
    httpd.server_close()


def test_zero_timeout_disables_shutdown():
    httpd = build_server(port=0, idle_timeout=0)
    thread = serve(httpd)
    assert start_idle_monitor(httpd, interval=0.1) is None
    time.sleep(0.5)
    assert thread.is_alive(), "idle_timeout=0 must mean run forever"
    httpd.shutdown()
    thread.join(timeout=5)
    httpd.server_close()
