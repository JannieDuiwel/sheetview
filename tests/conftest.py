import pytest


@pytest.fixture
def make_file(tmp_path):
    """Write bytes or text to a temp file and return its path as a string."""

    def _make(name, content, encoding=None):
        path = tmp_path / name
        if isinstance(content, bytes):
            path.write_bytes(content)
        else:
            path.write_text(content, encoding=encoding or "utf-8", newline="")
        return str(path)

    return _make
