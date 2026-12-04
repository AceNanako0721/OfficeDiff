"""Reader / memory-bound behaviour: streaming parser paths, budgets,
shift-invariant formulas."""

import json
import re
import zipfile

import openpyxl
from openpyxl.styles import Font, PatternFill

from officediff.core.options import DiffOptions
from officediff.excel import diff as diffmod
from officediff.excel import reader as readermod
from officediff.excel.diff import diff_workbooks
from officediff.excel.formula import Parsed, relative_form
from officediff.excel.reader import COL_BITS, WorkbookModel


def _save(wb, path):
    wb.save(path)
    return str(path)


def _rewrite_sheet(path, fn):
    """Apply ``fn`` to xl/worksheets/sheet1.xml inside the xlsx at ``path``."""
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                data = fn(data.decode()).encode()
            z.writestr(info, data)
    return str(path)


def _cells(path, sheet=0):
    w = WorkbookModel(str(path))
    try:
        sm = w.load(sheet)
    finally:
        w.close()
    return sm, {(k >> COL_BITS, k & ((1 << COL_BITS) - 1)): c for k, c in sm.cells.items()}


# ------------------------------------------------------------------ formulas
def test_relative_form():
    assert relative_form("=C52*D52", 52, 5) == relative_form("=C51*D51", 51, 5)
    assert relative_form("=$A$1+B2", 3, 3) != relative_form("=$A$2+B3", 4, 3)  # absolute part moved
    p = Parsed('=SUM($A$1:A10)&"B2"&\'x B2\'!C3', 5, 2)
    assert p.render(6, 2) == '=SUM($A$1:A11)&"B2"&\'x B2\'!C4'


def test_deleted_row_keeps_formulas_same(tmp_path):
    def build(path, skip=None):
        wb = openpyxl.Workbook()
        ws = wb.active
        r = 1
        for i in range(1, 31):
            if i == skip:
                continue
            ws.cell(r, 1, f"k{i}")
            ws.cell(r, 3, i)
            ws.cell(r, 4, i * 2)
            ws.cell(r, 5, f"=C{r}*D{r}")
            ws.cell(r, 6, "=SUM($C$1:C1)" if r == 1 else f"=F{r - 1}+C{r}")
            r += 1
        return _save(wb, path)

    a = build(tmp_path / "a.xlsx")
    b = build(tmp_path / "b.xlsx", skip=10)
    res = diff_workbooks(a, b, DiffOptions())
    s = res["sheets"][0]
    assert res["summary"]["removed_rows"] == 1
    changed = [c for c in s["cells"] if c["d"] not in ("same", "removed")]
    # Only the running total right after the gap really changes (it now adds a
    # different neighbour); the shifted =C*D formulas are equal.
    assert all(c["ac"] == 5 for c in changed), changed
    assert len(changed) <= 1
    below = next(c for c in s["cells"] if c["l"] and c["l"]["f"] == "=C20*D20")
    assert below["r"]["f"] == "=C19*D19" and below["d"] == "same"


def test_shared_formulas_are_rendered(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in range(1, 5):
        ws.cell(r, 1, r)
        ws.cell(r, 2, f"=A{r}*2")
    p = _save(wb, tmp_path / "s.xlsx")

    def to_shared(xml):
        xml = xml.replace("<f>A1*2</f>", '<f t="shared" ref="B1:B4" si="0">A1*2</f>')
        for r in range(2, 5):
            xml = xml.replace(f"<f>A{r}*2</f>", '<f t="shared" si="0"/>')
        return xml

    _rewrite_sheet(p, to_shared)
    sm, cells = _cells(p)
    assert type(cells[(3, 2)].formula).__name__ == "SharedFormula"
    res = diff_workbooks(p, p, DiffOptions())
    fs = [c["l"]["f"] for c in res["sheets"][0]["cells"] if c["ac"] == 1]
    assert fs == ["=A1*2", "=A2*2", "=A3*2", "=A4*2"]


# ------------------------------------------------------------------ parser paths
def test_generic_path_matches_fast_path(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "text"
    ws["B1"] = 1.5
    ws["C1"] = "=B1*2"
    ws["A2"].fill = PatternFill("solid", fgColor="FF0000")
    p1 = _save(wb, tmp_path / "fast.xlsx")
    p2 = _save(wb, tmp_path / "generic.xlsx")
    # attribute order t-before-r forces the generic tokenizer
    _rewrite_sheet(p2, lambda x: re.sub(r'<c r="([A-Z]+\d+)" t="(\w+)"', r'<c t="\2" r="\1"', x))
    _, fast = _cells(p1)
    _, gen = _cells(p2)
    assert {k: (c.value, c.formula, c.style, c.t) for k, c in fast.items()} == \
        {k: (c.value, c.formula, c.style, c.t) for k, c in gen.items()}
    assert fast[(1, 1)].value == "text" and fast[(1, 3)].formula == "=B1*2"
    assert fast[(2, 1)].t == "z" and dict(fast[(2, 1)].style) == {"fill.color": "#FF0000"}


def test_default_style_empty_cells_are_skipped(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 1
    for r in range(1, 50):
        ws.cell(r, 5).value = None  # touched but empty, default style
    ws.column_dimensions["C"].font = Font(bold=True)
    ws["C7"].font = Font(bold=True)  # same as its column default -> redundant
    ws["D7"].font = Font(italic=True)  # real formatting
    p = _save(wb, tmp_path / "e.xlsx")
    sm, cells = _cells(p)
    assert set(cells) == {(1, 1), (7, 4)}
    assert sm.nrows == 7 and sm.ncols == 4


def test_style_only_budget_drops_on_both_sides(tmp_path, monkeypatch):
    monkeypatch.setattr(readermod, "MAX_STYLE_ONLY_CELLS", 20)

    def build(path, n):
        wb = openpyxl.Workbook()
        ws = wb.active
        for r in range(1, 11):
            ws.cell(r, 1, r)
        for r in range(1, n + 1):
            ws.cell(r, 3).fill = PatternFill("solid", fgColor="00FF00")
        return _save(wb, path)

    a = build(tmp_path / "a.xlsx", 10)  # under the budget
    b = build(tmp_path / "b.xlsx", 40)  # over the budget
    res = diff_workbooks(a, b, DiffOptions())
    s = res["sheets"][0]
    assert all(c["d"] == "same" for c in s["cells"])
    assert len(s["cells"]) == 10
    assert [c["prop"] for c in s["sheet_changes"]] == ["truncated"]
    assert s["status"] == "same"
    json.dumps(res)


def test_cell_budget_truncates_sheet(tmp_path, monkeypatch):
    monkeypatch.setattr(readermod, "MAX_SHEET_CELLS", 50)
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in range(1, 101):
        ws.cell(r, 1, r)
        ws.cell(r, 2, f"x{r}")
    p = _save(wb, tmp_path / "big.xlsx")
    q = _save(wb, tmp_path / "big2.xlsx")
    sm, _ = _cells(p)
    assert sm.truncated_at is not None and sm.nrows <= sm.truncated_at
    res = diff_workbooks(p, q, DiffOptions())
    s = res["sheets"][0]
    assert any(c["prop"] == "truncated" for c in s["sheet_changes"])
    assert s["status"] == "same" and len(s["rows"]) == sm.nrows


def test_output_budget_lists_only_differences(tmp_path, monkeypatch):
    monkeypatch.setattr(diffmod, "MAX_OUTPUT_CELLS", 30)
    rows = [[i, f"v{i}"] for i in range(1, 41)]

    def build(path, change):
        wb = openpyxl.Workbook()
        ws = wb.active
        for r in rows:
            ws.append(r)
        if change:
            ws["B5"] = "changed"
        return _save(wb, path)

    res = diff_workbooks(build(tmp_path / "a.xlsx", False), build(tmp_path / "b.xlsx", True),
                         DiffOptions())
    s = res["sheets"][0]
    assert [c["d"] for c in s["cells"]] == ["value"]
    assert any(c["prop"] == "truncated" for c in s["sheet_changes"])
    assert s["summary"]["value"] == 1 and s["summary"]["sheet_changes"] == 0
    assert len(s["rows"]) == 40


def test_same_cells_share_side_objects(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    a = _save(wb, tmp_path / "a.xlsx")
    b = _save(wb, tmp_path / "b.xlsx")
    c = diff_workbooks(a, b, DiffOptions())["sheets"][0]["cells"][0]
    assert c["d"] == "same" and c["l"] is c["r"] and c["changes"] == []
