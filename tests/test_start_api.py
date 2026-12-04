import json
import threading
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

import openpyxl
import pytest

from officediff.files import Recent, clean_path
from officediff.server import Session, make_server


def _xlsx(path, v):
    wb = openpyxl.Workbook()
    wb.active["A1"] = v
    wb.save(path)
    return path


@pytest.fixture()
def srv(tmp_path, monkeypatch):
    s = Session(None, None)
    s.recent = Recent(tmp_path / "recent.json")
    s.recompute()
    httpd = make_server(s)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    yield s, f"http://127.0.0.1:{httpd.server_address[1]}", tmp_path
    httpd.shutdown()
    httpd.server_close()
    s.uploads.cleanup()


def call(url, body=None, raw=None, method=None):
    data = raw if raw is not None else (json.dumps(body).encode() if body is not None else None)
    req = urllib.request.Request(url, data=data, method=method or ("POST" if data is not None else "GET"))
    try:
        with urllib.request.urlopen(req, timeout=20) as r:
            return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read())


def test_start_without_files(srv):
    s, base, _ = srv
    code, meta = call(base + "/api/meta")
    assert code == 200 and meta["kind"] is None and meta["left"] is None
    assert call(base + "/api/diff")[1] is None


def test_stat_accepts_quoted_paths_and_rejects_bad(srv):
    _, base, tmp = srv
    p = _xlsx(tmp / "a b.xlsx", 1)
    code, info = call(base + "/api/stat", {"path": f'"{p}"'})
    assert code == 200 and info["name"] == "a b.xlsx" and info["kind"] == "excel"
    assert call(base + "/api/stat", {"path": str(tmp / "nope.xlsx")})[0] == 400
    (tmp / "x.txt").write_text("hi")
    assert call(base + "/api/stat", {"path": str(tmp / "x.txt")})[0] == 400


def test_files_compare_and_recent(srv):
    s, base, tmp = srv
    a, b = _xlsx(tmp / "a.xlsx", 1), _xlsx(tmp / "b.xlsx", 2)
    code, meta = call(base + "/api/files", {"left": str(a), "right": str(b)})
    assert code == 200 and meta["kind"] == "excel" and meta["error"] is None
    assert call(base + "/api/diff")[1]["summary"]["value"] == 1
    rec = call(base + "/api/recent")[1]
    assert rec[0]["left"] == str(a) and rec[0]["exists"] is True


def test_files_kind_mismatch(srv):
    _, base, tmp = srv
    a = _xlsx(tmp / "a.xlsx", 1)
    d = tmp / "b.docx"
    d.write_bytes(b"PK")
    code, err = call(base + "/api/files", {"left": str(a), "right": str(d)})
    assert code == 400 and "不支持" in err["error"]


def test_upload_then_compare_not_in_recent(srv):
    s, base, tmp = srv
    a, b = _xlsx(tmp / "a.xlsx", 1), _xlsx(tmp / "b.xlsx", 5)
    paths = []
    for p in (a, b):
        code, info = call(base + "/api/upload?name=" + urllib.parse.quote("旧 " + p.name), raw=p.read_bytes())
        assert code == 200 and info["uploaded"] and info["name"] == "旧 " + p.name
        paths.append(info["path"])
    code, meta = call(base + "/api/files", {"left": paths[0], "right": paths[1]})
    assert code == 200 and meta["uploaded"] == {"left": True, "right": True}
    assert call(base + "/api/recent")[1] == []


def test_upload_rejects_unsupported(srv):
    _, base, _ = srv
    code, err = call(base + "/api/upload?name=evil.exe", raw=b"MZ" * 100)
    assert code == 400


def test_upload_name_cannot_escape(srv):
    s, base, tmp = srv
    p = _xlsx(tmp / "a.xlsx", 1)
    code, info = call(base + "/api/upload?name=" + urllib.parse.quote("../../x.xlsx"), raw=p.read_bytes())
    assert code == 200 and s.uploads.owns(Path(info["path"]))


def test_pick_without_gui_reports_unavailable(srv, monkeypatch):
    import officediff.files as F
    from officediff import server as S

    def boom(*a, **k):
        raise F.PickerUnavailable("no display")
    monkeypatch.setattr(S, "pick_file", boom)
    _, base, _ = srv
    assert call(base + "/api/pick", {"side": "left"})[0] == 501


def test_clean_path():
    assert str(clean_path('  "C:\\a b\\x.xlsx" ')) == "C:\\a b\\x.xlsx"


def test_quit_stops_server(tmp_path):
    s = Session(None, None)
    s.recompute()
    httpd = make_server(s)
    t = threading.Thread(target=httpd.serve_forever, daemon=True)
    t.start()
    base = f"http://127.0.0.1:{httpd.server_address[1]}"
    assert call(base + "/api/quit", {})[1] == {"ok": True}
    t.join(timeout=5)
    assert not t.is_alive()
    httpd.server_close()


def test_exit_when_closed_after_last_page(tmp_path):
    import time as _t

    from officediff.server import exit_when_closed

    s = Session(None, None)
    s.recompute()
    httpd = make_server(s)
    t = threading.Thread(target=httpd.serve_forever, daemon=True)
    t.start()
    w = threading.Thread(target=exit_when_closed, args=(s, httpd, 1.0, 60.0), daemon=True)
    w.start()
    # a page connects, then goes away
    with s.lock:
        s.clients, s.ever_connected, s.last_client_change = 1, True, _t.monotonic()
    _t.sleep(2.5)
    assert t.is_alive()  # still a page open
    with s.lock:
        s.clients, s.last_client_change = 0, _t.monotonic()
    t.join(timeout=8)
    assert not t.is_alive()
    httpd.server_close()
