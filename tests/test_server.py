import json
import threading
import urllib.request

from officediff.server import Session, detect_kind, make_server
from pathlib import Path

import pytest

DEMO = {
    "kind": "excel",
    "summary": {"sheets": 1},
    "sheets": [{"name_l": "S", "name_r": "S", "status": "same", "summary": {},
                "rows": [], "cols": [], "cells": [], "styles": [],
                "merges_l": [], "merges_r": [], "sheet_changes": []}],
}


@pytest.fixture()
def server():
    s = Session(None, None, demo=DEMO)
    s.recompute()
    httpd = make_server(s)
    t = threading.Thread(target=httpd.serve_forever, daemon=True)
    t.start()
    yield s, f"http://127.0.0.1:{httpd.server_address[1]}"
    httpd.shutdown()
    httpd.server_close()


def get(url):
    with urllib.request.urlopen(url, timeout=5) as r:
        return json.loads(r.read())


def test_meta_and_light_diff(server):
    s, base = server
    meta = get(base + "/api/meta")
    assert meta["kind"] == "excel" and meta["version"] == 1 and meta["demo"]
    diff = get(base + "/api/diff")
    assert "cells" not in diff["sheets"][0]
    sheet = get(base + "/api/sheet/0")
    assert sheet["cells"] == []


def test_missing_sheet_404(server):
    _, base = server
    with pytest.raises(urllib.error.HTTPError) as e:
        get(base + "/api/sheet/9")
    assert e.value.code == 404


def test_options_bumps_version(server):
    s, base = server
    req = urllib.request.Request(base + "/api/options", data=b'{"ignore_case": true}',
                                 method="POST", headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=5) as r:
        meta = json.loads(r.read())
    assert meta["version"] == 2 and meta["options"]["ignore_case"] is True


def test_static_path_traversal_blocked(server):
    _, base = server
    with pytest.raises(urllib.error.HTTPError) as e:
        get(base + "/static/../server.py")
    assert e.value.code == 404


def test_detect_kind():
    assert detect_kind(Path("a.xlsx"), Path("b.XLSM")) == "excel"
    assert detect_kind(Path("a.docx"), Path("b.docx")) == "word"
    with pytest.raises(ValueError):
        detect_kind(Path("a.xlsx"), Path("b.docx"))
