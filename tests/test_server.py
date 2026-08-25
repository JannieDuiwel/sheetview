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
