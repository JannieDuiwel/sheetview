import pathlib
import urllib.parse

from sheetview import launcher


def test_viewer_url_contains_absolute_encoded_path(tmp_path):
    target = tmp_path / "my file.csv"
    target.write_text("a\n")
    url = launcher.viewer_url(str(target))
    assert url.startswith("http://127.0.0.1:8731/?file=")
    encoded = url.split("file=", 1)[1]
    assert urllib.parse.unquote(encoded) == str(pathlib.Path(target).resolve())


def test_viewer_url_resolves_relative_paths(tmp_path, monkeypatch):
    target = tmp_path / "rel.csv"
    target.write_text("a\n")
    monkeypatch.chdir(tmp_path)
    url = launcher.viewer_url("rel.csv")
    unquoted = urllib.parse.unquote(url.split("file=", 1)[1])
    assert unquoted == str(pathlib.Path(target).resolve())


def test_viewer_url_encodes_spaces(tmp_path):
    target = tmp_path / "with space.csv"
    target.write_text("a\n")
    assert " " not in launcher.viewer_url(str(target))


def test_is_running_false_when_nothing_listening(monkeypatch):
    monkeypatch.setattr(launcher, "PORT", 1)
    assert launcher.is_running(timeout=0.2) is False


def test_main_without_argument_returns_error_code(monkeypatch):
    messages = []
    monkeypatch.setattr(launcher, "fail", messages.append)
    assert launcher.main([]) == 2
    assert messages
