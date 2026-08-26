import json
import threading
import urllib.error
import urllib.parse
import urllib.request

import pytest

from sheetview.server import build_server


@pytest.fixture
def server():
    httpd = build_server(port=0)
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    yield "http://127.0.0.1:{}".format(httpd.server_address[1])
    httpd.shutdown()
    httpd.server_close()


def get(base, path):
    with urllib.request.urlopen(base + path) as response:
        return response.status, json.loads(response.read())


def test_health_returns_ok(server):
    status, body = get(server, "/health")
    assert status == 200
    assert body["status"] == "ok"


def test_open_returns_workbook(server, make_file):
    path = make_file("a.csv", "x,y\n1,2\n")
    status, body = get(server, "/api/open?path=" + urllib.parse.quote(path))
    assert status == 200
    assert body["format"] == "csv"
    assert body["sheets"][0]["rows"] == [[1, 2]]


def test_open_missing_file_returns_404_with_code(server):
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        get(server, "/api/open?path=" + urllib.parse.quote("no/such.csv"))
    assert excinfo.value.code == 404
    assert json.loads(excinfo.value.read())["error"]["code"] == "not_found"


def test_open_unsupported_returns_415(server, make_file):
    path = make_file("a.docx", b"nope")
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        get(server, "/api/open?path=" + urllib.parse.quote(path))
    assert excinfo.value.code == 415


def test_open_without_path_returns_400(server):
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        get(server, "/api/open")
    assert excinfo.value.code == 400


def test_index_is_served(server):
    with urllib.request.urlopen(server + "/") as response:
        assert response.status == 200
        assert b"sheetview" in response.read().lower()


def test_static_traversal_is_refused(server):
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(server + "/static/../server.py")
    assert excinfo.value.code == 404


def test_unknown_route_returns_404(server):
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(server + "/nope")
    assert excinfo.value.code == 404


def post(base, path, payload):
    data = json.dumps(payload).encode("utf-8")
    request = urllib.request.Request(
        base + path,
        data=data,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(request) as response:
        return response.status, json.loads(response.read())


def test_save_writes_edits(server, make_file):
    path = make_file("a.csv", "Name,Qty\nWidget,12\n")
    _, book = get(server, "/api/open?path=" + urllib.parse.quote(path))
    book["sheets"][0]["rows"][0][1] = 99
    status, body = post(server, "/api/save", book)
    assert status == 200
    assert body["path"] == path
    _, reloaded = get(server, "/api/open?path=" + urllib.parse.quote(path))
    assert reloaded["sheets"][0]["rows"] == [["Widget", 99]]


def test_save_as_writes_elsewhere(server, make_file, tmp_path):
    path = make_file("a.csv", "Name\nWidget\n")
    _, book = get(server, "/api/open?path=" + urllib.parse.quote(path))
    target = str(tmp_path / "copy.csv")
    book["save_as"] = target
    status, body = post(server, "/api/save", book)
    assert status == 200
    assert body["path"] == target


def test_save_of_read_only_xls_is_refused(server, make_xls):
    path = make_xls("a.xls", {"S": [["a"], [1]]})
    _, book = get(server, "/api/open?path=" + urllib.parse.quote(path))
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        post(server, "/api/save", book)
    assert excinfo.value.code == 409
    assert json.loads(excinfo.value.read())["error"]["code"] == "read_only"


def test_save_malformed_json_returns_400(server):
    request = urllib.request.Request(
        server + "/api/save",
        data=b"{not json",
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(request)
    assert excinfo.value.code == 400


def test_save_non_workbook_body_returns_400(server):
    request = urllib.request.Request(
        server + "/api/save",
        data=b'{"hello": 1}',
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(request)
    assert excinfo.value.code == 400


def test_post_to_unknown_route_returns_404(server):
    request = urllib.request.Request(server + "/api/nope", data=b"{}", method="POST")
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(request)
    assert excinfo.value.code == 404


def test_saving_counts_as_activity(make_file):
    """Otherwise the server could idle out mid-edit and lose a save."""
    from sheetview.server import build_server, start_idle_monitor

    httpd = build_server(port=0, idle_timeout=600)
    before = httpd.last_activity
    httpd.last_activity = before - 100
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    try:
        base = "http://127.0.0.1:{}".format(httpd.server_address[1])
        path = make_file("a.csv", "a\n1\n")
        _, book = get(base, "/api/open?path=" + urllib.parse.quote(path))
        stale = httpd.last_activity
        post(base, "/api/save", book)
        assert httpd.last_activity > stale
    finally:
        httpd.shutdown()
        thread.join(timeout=5)
        httpd.server_close()


def test_second_server_cannot_shadow_the_first():
    """Two servers on one port would answer requests unpredictably.

    http.server's default allow_reuse_address lets that happen on Windows, so
    a stale build can keep serving after a new one seems to have started.
    """
    first = build_server(port=0)
    port = first.server_address[1]
    try:
        with pytest.raises(OSError):
            build_server(port=port)
    finally:
        first.server_close()
