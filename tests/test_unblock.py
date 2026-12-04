import importlib.util
from pathlib import Path

_spec = importlib.util.spec_from_file_location(
    "unblock", Path(__file__).resolve().parents[1] / "packaging" / "unblock.py")
unblock = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(unblock)


def test_unblock_walks_folders_and_files(tmp_path):
    d = tmp_path / "rel"
    (d / "sub").mkdir(parents=True)
    for name in ("a.py", "sub/b.js", "sub/c.bat"):
        (d / name).write_text("x")
    z = tmp_path / "pkg.zip"
    z.write_text("x")
    marked = {str(d / "a.py"), str(d / "sub" / "c.bat"), str(z)}
    seen = []

    def fake_remove(p):
        seen.append(p)
        return p in marked

    removed, scanned, errors = unblock.unblock(
        [str(d), str(z), str(tmp_path / "missing")], remove=fake_remove, out=lambda s: None)
    assert removed == 3
    assert scanned == 6  # rel, sub, 3 files, pkg.zip
    assert errors == 1   # missing path
    assert str(d / "sub" / "b.js") in seen


def test_unblock_reports_os_errors(tmp_path):
    f = tmp_path / "x.xlsx"
    f.write_text("x")

    def deny(p):
        raise PermissionError(13, "denied")

    msgs = []
    assert unblock.unblock([str(f)], remove=deny, out=msgs.append) == (0, 1, 1)
    assert any("失败" in m for m in msgs)


def test_split_dragged_paths(tmp_path):
    spaced = tmp_path / "with space"
    spaced.mkdir()
    assert unblock._split('"C:\\a b\\x" C:\\y') == ["C:\\a b\\x", "C:\\y"]
    assert unblock._split(str(spaced)) == [str(spaced)]
    assert unblock.clean(' "C:\\x.zip" ') == "C:\\x.zip"
