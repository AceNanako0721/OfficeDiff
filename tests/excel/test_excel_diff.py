import json
import subprocess
import sys
import time
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pytest
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.styles.colors import Color
from openpyxl.worksheet.datavalidation import DataValidation

from officediff.core.options import DiffOptions
from officediff.excel.diff import diff_workbooks
from officediff.excel.numfmt import format_value
from officediff.excel.style import apply_tint, parse_theme

ROOT = Path(__file__).resolve().parents[2]

BASE = [["id", "name", "qty", "price"]] + [
    [i, f"item{i}", i * 3, round(i * 1.25, 2)] for i in range(1, 21)
]


def make(path, rows=BASE, mod=None, title="Data", extra_sheets=()):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title
    for r in rows:
        ws.append(list(r))
    for name, srows in extra_sheets:
        s = wb.create_sheet(name)
        for r in srows:
            s.append(list(r))
    if mod:
        mod(wb)
    wb.save(path)
    return str(path)


def pair(tmp_path, left_mod=None, right_mod=None, left_rows=BASE, right_rows=BASE, opts=None, **kw):
    a = make(tmp_path / "a.xlsx", left_rows, left_mod, **kw)
    b = make(tmp_path / "b.xlsx", right_rows, right_mod, **kw)
    res = diff_workbooks(a, b, opts or DiffOptions())
    json.dumps(res)  # must always be serialisable
    return res


def diffs(sheet):
    return [c for c in sheet["cells"] if c["d"] != "same"]


def cell_at(sheet, r, c, side="r"):
    """Cell entry whose original (row, col) on ``side`` is (r, c)."""
    ar = next(i for i, x in enumerate(sheet["rows"]) if x[side] == r)
    ac = next(i for i, x in enumerate(sheet["cols"]) if x[side] == c)
    return next(x for x in sheet["cells"] if x["ar"] == ar and x["ac"] == ac)


def test_identical(tmp_path):
    res = pair(tmp_path)
    s = res["sheets"][0]
    assert s["status"] == "same"
    assert all(v == 0 for k, v in res["summary"].items() if k != "sheets")
    assert len(s["cells"]) == 21 * 4
    assert all(c["d"] == "same" and c["changes"] == [] for c in s["cells"])
    assert all(r["status"] == "same" and r["l"] == r["r"] for r in s["rows"])
    assert [c["l"] for c in s["cols"]] == [1, 2, 3, 4]
    assert s["rows"][0]["hl"] == 15.0 and s["cols"][0]["wl"] == 9.14  # 64px in Calibri
    assert s["mdw_l"] == 7 and s["dw_l"] == 9.14
    keys = [(c["ar"], c["ac"]) for c in s["cells"]]
    assert keys == sorted(keys)
    assert s["freeze_l"] == [0, 0] and s["merges_l"] == []


def test_value_change(tmp_path):
    rows = [list(r) for r in BASE]
    rows[5][2] = 999
    res = pair(tmp_path, right_rows=rows)
    s = res["sheets"][0]
    d = diffs(s)
    assert len(d) == 1
    c = d[0]
    assert c["d"] == "value" and (c["ar"], c["ac"]) == (5, 2)
    assert c["changes"] == [{"prop": "value", "l": "15", "r": "999"}]
    assert s["rows"][5]["status"] == "modified" and s["cols"][2]["status"] == "modified"
    assert s["rows"][4]["status"] == "same"
    assert res["summary"]["value"] == 1 and s["status"] == "modified"


def test_formula_change(tmp_path):
    def lm(wb):
        wb.active["F1"] = "=SUM(C2:C5)"

    def rm(wb):
        wb.active["F1"] = "=SUM(C2:C6)"

    res = pair(tmp_path, lm, rm)
    c = cell_at(res["sheets"][0], 1, 6)
    assert c["d"] == "value"
    assert {"prop": "formula", "l": "=SUM(C2:C5)", "r": "=SUM(C2:C6)"} in c["changes"]
    assert c["l"]["f"] == "=SUM(C2:C5)"
    # compare_formulas=False: no cached values in openpyxl files -> both empty -> same
    res = pair(tmp_path, lm, rm, opts=DiffOptions(compare_formulas=False))
    assert cell_at(res["sheets"][0], 1, 6)["d"] == "same"


def test_format_only_changes(tmp_path):
    def rm(wb):
        ws = wb.active
        ws["B2"].font = Font(bold=True)
        ws["B3"].fill = PatternFill("solid", fgColor="FFFF00")
        ws["B4"].border = Border(left=Side(style="thin", color="FF0000"))
        ws["D5"].number_format = "#,##0.00"

    res = pair(tmp_path, None, rm)
    s = res["sheets"][0]
    assert all(r["l"] == r["r"] for r in s["rows"])  # alignment unaffected
    d = {(c["ar"], c["ac"]): c for c in diffs(s)}
    assert set(d) == {(1, 1), (2, 1), (3, 1), (4, 3)}
    assert all(c["d"] == "format" for c in d.values())
    assert d[(1, 1)]["changes"] == [{"prop": "font.bold", "l": False, "r": True}]
    assert d[(2, 1)]["changes"] == [{"prop": "fill.color", "l": None, "r": "#FFFF00"}]
    assert d[(3, 1)]["changes"] == [{"prop": "border.left", "l": None, "r": "thin #FF0000"}]
    assert d[(4, 3)]["changes"] == [{"prop": "number_format", "l": "General", "r": "#,##0.00"}]
    # the display value follows the number format
    assert d[(4, 3)]["l"]["v"] == "6.25" or d[(4, 3)]["l"]["v"] == "5"
    st = s["styles"][d[(1, 1)]["r"]["s"]]
    assert st == {"font.bold": True}
    assert s["styles"][d[(1, 1)]["l"]["s"]] == {}
    assert res["summary"]["format"] == 4 and res["summary"]["value"] == 0

    # compare_formatting=False -> everything same
    res = pair(tmp_path, None, rm, opts=DiffOptions(compare_formatting=False))
    assert res["sheets"][0]["status"] == "same"
    # ignored_props: only that prop disappears
    res = pair(tmp_path, None, rm, opts=DiffOptions(ignored_props=["font", "border"]))
    props = {ch["prop"] for c in diffs(res["sheets"][0]) for ch in c["changes"]}
    assert props == {"fill.color", "number_format"}


def test_both_value_and_format(tmp_path):
    def rm(wb):
        wb.active["B2"] = "changed"
        wb.active["B2"].font = Font(italic=True)

    c = cell_at(pair(tmp_path, None, rm)["sheets"][0], 2, 2)
    assert c["d"] == "both"
    assert [ch["prop"] for ch in c["changes"]] == ["value", "font.italic"]


def test_theme_and_indexed_colors(tmp_path):
    def rm(wb):
        ws = wb.active
        ws["A2"].font = Font(color=Color(theme=4))  # accent1
        ws["A3"].fill = PatternFill("solid", fgColor=Color(theme=4, tint=0.3999755851924192))
        ws["A4"].font = Font(color=Color(indexed=2))  # red in the default palette
        ws["A5"].fill = PatternFill("solid", fgColor=Color(theme=1, tint=-0.5))

    res = pair(tmp_path, None, rm)
    s = res["sheets"][0]
    accent1 = parse_theme(None)[4]  # openpyxl writes the Office 2007 theme
    st = lambda r: s["styles"][cell_at(s, r, 1)["r"]["s"]]
    assert st(2) == {"font.color": "#" + accent1}
    assert st(3)["fill.color"] == "#" + apply_tint(accent1, 0.3999755851924192)
    assert st(4) == {"font.color": "#FF0000"}
    assert st(5)["fill.color"] == "#000000"  # dk1 (black) darkened stays black


def _close(a, b, tol=2):
    return all(abs(int(a[k:k + 2], 16) - int(b[k:k + 2], 16)) <= tol for k in (0, 2, 4))


def test_tint_algorithm():
    # Excel palette values (within rounding): accent1 4472C4 lighter 40% / 60%, darker 50% gray
    assert _close(apply_tint("4472C4", 0.3999755851924192), "8EA9DB")
    assert _close(apply_tint("4472C4", 0.5999938962981048), "B4C6E7")
    assert _close(apply_tint("ED7D31", 0.7999816888943144), "FCE4D6")
    assert _close(apply_tint("A5A5A5", -0.499984740745262), "525252")
    assert apply_tint("FFFFFF", -0.249977111117893) == "BFBFBF"
    assert apply_tint("123456", 0) == "123456"


def test_theme_xml_parsing():
    xml = (
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>'
        '<a:clrScheme name="x"><a:dk1><a:sysClr val="windowText" lastClr="111111"/></a:dk1>'
        '<a:lt1><a:sysClr val="window" lastClr="EEEEEE"/></a:lt1>'
        '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
        '<a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:themeElements></a:theme>'
    )
    cols = parse_theme(xml)
    assert cols[:5] == ["111111", "EEEEEE", "44546A", "E7E6E6", "4472C4"]


def test_inserted_row(tmp_path):
    rows = [list(r) for r in BASE]
    rows.insert(10, [100, "new", 1, 1.0])
    res = pair(tmp_path, right_rows=rows)
    s = res["sheets"][0]
    st = [r["status"] for r in s["rows"]]
    assert st.count("added") == 1 and st.count("same") == 21
    added = st.index("added")
    assert s["rows"][added] == {**s["rows"][added], "l": None, "r": 11}
    assert all(r["l"] + (1 if r["l"] >= 11 else 0) == r["r"] for r in s["rows"] if r["l"])
    assert {c["d"] for c in diffs(s)} == {"added"}
    assert res["summary"]["added_rows"] == 1 and res["summary"]["value"] == 0


def test_deleted_row(tmp_path):
    rows = [list(r) for r in BASE]
    del rows[3]
    res = pair(tmp_path, right_rows=rows)
    s = res["sheets"][0]
    removed = [r for r in s["rows"] if r["status"] == "removed"]
    assert removed == [{**removed[0], "l": 4, "r": None}]
    assert {c["d"] for c in diffs(s)} == {"removed"}
    assert res["summary"]["removed_rows"] == 1 and res["summary"]["value"] == 0


def test_inserted_column(tmp_path):
    rows = [r[:2] + ["NEW" if i == 0 else f"x{i}"] + r[2:] for i, r in enumerate(BASE)]
    res = pair(tmp_path, right_rows=rows)
    s = res["sheets"][0]
    assert [c["status"] for c in s["cols"]] == ["same", "same", "added", "same", "same"]
    assert all(r["status"] == "same" for r in s["rows"])
    assert {c["d"] for c in diffs(s)} == {"added"}
    assert res["summary"]["added_cols"] == 1


def test_columns_stay_one_to_one_when_values_change(tmp_path):
    rows = [list(r) for r in BASE]
    for r in rows[1:]:
        r[3] = r[3] * 10  # whole column changes, no structural change
    res = pair(tmp_path, right_rows=rows)
    s = res["sheets"][0]
    assert [(c["l"], c["r"]) for c in s["cols"]] == [(1, 1), (2, 2), (3, 3), (4, 4)]
    assert all(r["l"] == r["r"] for r in s["rows"])


def test_sheets_added_removed_renamed(tmp_path):
    other = [["a", "b"], [1, 2], [3, 4], ["x", "y"]]
    a = make(tmp_path / "a.xlsx", extra_sheets=[("Old", [["gone"], [1]]), ("Stats", other)])
    b = make(tmp_path / "b.xlsx", extra_sheets=[("Stats2", other), ("Fresh", [["new"]])])
    res = diff_workbooks(a, b, DiffOptions())
    json.dumps(res)
    names = [(s["name_l"], s["name_r"], s["status"]) for s in res["sheets"]]
    assert names == [
        ("Data", "Data", "same"),
        ("Old", None, "removed"),
        ("Stats", "Stats2", "modified"),
        (None, "Fresh", "added"),
    ]
    renamed = res["sheets"][2]
    assert renamed["sheet_changes"] == [{"prop": "name", "l": "Stats", "r": "Stats2"}]
    assert all(c["d"] == "same" for c in renamed["cells"])
    removed = res["sheets"][1]
    assert all(c["d"] == "removed" and c["r"] is None for c in removed["cells"])
    assert all(r["status"] == "removed" for r in removed["rows"])
    assert res["sheets"][3]["cells"][0]["d"] == "added"
    assert res["summary"]["sheets"] == 4


def test_merged_cells_and_sheet_changes(tmp_path):
    def lm(wb):
        ws = wb.active
        ws.merge_cells("A22:B22")
        ws.freeze_panes = "A2"
        ws.column_dimensions["B"].width = 20

    def rm(wb):
        ws = wb.active
        ws.merge_cells("A22:B22")
        ws.merge_cells("C22:D23")
        ws.freeze_panes = "B2"
        ws.column_dimensions["B"].width = 30
        ws.row_dimensions[3].height = 40
        ws.sheet_properties.tabColor = "FF0000"
        ws.conditional_formatting.add(
            "C2:C21", CellIsRule(operator="greaterThan", formula=["10"], font=Font(bold=True)))
        dv = DataValidation(type="list", formula1='"a,b"')
        dv.add("B2:B5")
        ws.add_data_validation(dv)

    res = pair(tmp_path, lm, rm)
    s = res["sheets"][0]
    assert s["merges_l"] == [[21, 0, 21, 1]]
    assert sorted(s["merges_r"]) == [[21, 0, 21, 1], [21, 2, 22, 3]]
    assert s["freeze_l"] == [1, 0] and s["freeze_r"] == [1, 1]
    ch = {c["prop"]: c for c in s["sheet_changes"]}
    assert ch["freeze_panes"]["l"] == "A2" and ch["freeze_panes"]["r"] == "B2"
    assert ch["merge"] == {"prop": "merge", "l": None, "r": "C22:D23"}
    assert ch["col_width.B"]["l"] == 20 and ch["col_width.B"]["r"] == 30
    assert ch["row_height.3"]["r"] == 40
    assert ch["tab_color"]["r"] == "#FF0000"
    assert ch["conditional_formatting"]["l"] is None
    assert "greaterThan" in ch["conditional_formatting"]["r"]
    assert "list" in ch["data_validation"]["r"]
    assert s["cols"][1]["wl"] == 20 and s["cols"][1]["wr"] == 30
    assert s["rows"][2]["hr"] == 40
    assert s["status"] == "modified" and s["summary"]["sheet_changes"] == len(s["sheet_changes"])
    # merges follow alignment when rows are inserted above them
    rows = [list(r) for r in BASE]
    rows.insert(2, ["ins", "ins", 0, 0])
    res = pair(tmp_path, lambda wb: wb.active.merge_cells("A10:B10"),
               lambda wb: wb.active.merge_cells("A11:B11"), right_rows=rows)
    s = res["sheets"][0]
    assert s["merges_l"] == s["merges_r"]
    assert not any(c["prop"] == "merge" for c in s["sheet_changes"])


def test_ignore_case_and_whitespace(tmp_path):
    rows = [list(r) for r in BASE]
    rows[1][1] = "ITEM1"
    rows[2][1] = "  item2 "
    res = pair(tmp_path, right_rows=rows)
    assert len(diffs(res["sheets"][0])) == 2
    res = pair(tmp_path, right_rows=rows, opts=DiffOptions(ignore_case=True, ignore_whitespace=True))
    assert res["sheets"][0]["status"] == "same"
    res = pair(tmp_path, right_rows=rows, opts=DiffOptions(ignored_props=["value"]))
    assert res["sheets"][0]["status"] == "same"


def test_cell_types_and_display(tmp_path):
    def rm(wb):
        ws = wb.active
        ws["F1"] = datetime(2024, 3, 5, 14, 30, 0)
        ws["F2"] = date(2024, 3, 5)
        ws["F3"] = True
        ws["F4"] = 0.256
        ws["F4"].number_format = "0.0%"
        ws["F5"] = 1234.5
        ws["F5"].number_format = "#,##0.00"

    s = pair(tmp_path, None, rm)["sheets"][0]
    f = lambda r: cell_at(s, r, 6)["r"]
    assert f(1)["v"] == "2024-03-05 14:30:00" and f(1)["t"] == "d" and f(1)["raw"] == "2024-03-05T14:30:00"
    assert f(2)["v"] == "2024-03-05"
    assert f(3) == {**f(3), "v": "TRUE", "t": "b", "raw": True}
    assert f(4)["v"] == "25.6%" and f(4)["raw"] == 0.256
    assert f(5)["v"] == "1,234.50"
    assert cell_at(s, 1, 6)["d"] == "added"


def test_numfmt():
    assert format_value(1234.5, "#,##0") == "1,235"
    assert format_value(0.5, "0%") == "50%"
    assert format_value(-3, '"$"#,##0.00') == "-$3.00"
    assert format_value(-3, "#,##0;(#,##0)") == "(3)"
    assert format_value(1 / 3, "General") == "0.3333333333"
    assert format_value(7, "000") == "007"
    assert format_value("abc", "@") == "abc"
    assert format_value(12, "0.00E+00") == "1.20E+01"


def test_numfmt_dates_colors_sections():
    from datetime import datetime, time, timedelta

    from officediff.excel.numfmt import format_cell

    d = datetime(2026, 10, 1)
    assert format_value(d, r"yyyy/mm/dd\ \(aaa\)") == "2026/10/01 (木)"
    assert format_value(d, "[$-804]yyyy/m/d aaaa") == "2026/10/1 星期四"
    assert format_value(d, "m/d") == "10/1"
    assert format_value(d, "mm-dd-yy") == "2026/10/1"  # built-in 14, ja/zh style
    assert format_value(d, 'ggge"年"m"月"d"日"') == "令和8年10月1日"
    assert format_value(datetime(2026, 10, 1, 9, 5), "h:mm;@") == "9:05"
    assert format_value(datetime(2026, 10, 1, 14, 7), "yyyy/m/d h:mm AM/PM") == "2026/10/1 2:07 PM"
    assert format_value(datetime(2026, 10, 1, 9, 5, 30), "mm:ss") == "05:30"
    assert format_value(time(9, 5, 3), r"[$-F400]h:mm:ss\ AM/PM") == "9:05:03"
    assert format_value(timedelta(hours=30, minutes=5), "[h]:mm:ss") == "30:05:00"
    assert format_cell(-0.17, r"0.00_ ;[Red]\-0.00\ ") == ("-0.17 ", "#FF0000")
    assert format_cell(0.52, r"0.00_ ;[Red]\-0.00\ ") == ("0.52 ", None)
    assert format_value(0, r'#,##0;\-#,##0;"-"') == "-"
    assert format_value(-5, '[<0]"neg";[>0]"pos";"zero"') == "neg"
    assert format_value("ABC", '"検収"@') == "検収ABC"
    assert format_value(3, '"派遣"0"名"') == "派遣3名"
    assert format_value(5, 'General"△a";General"△a";General"△a";General"△a"') == "5△a"
    assert format_value(1234.5, "[$¥-411]#,##0") == "¥1,235"


def test_style_only_empty_cell_is_listed(tmp_path):
    def rm(wb):
        wb.active["H30"].fill = PatternFill("solid", fgColor="00FF00")

    s = pair(tmp_path, None, rm)["sheets"][0]
    c = diffs(s)
    assert len(c) == 1 and c[0]["d"] == "added" and c[0]["r"]["t"] == "z"
    assert s["styles"][c[0]["r"]["s"]] == {"fill.color": "#00FF00"}


def test_cli_json(tmp_path):
    a = make(tmp_path / "a.xlsx")
    rows = [list(r) for r in BASE]
    rows[1][1] = "zzz"
    b = make(tmp_path / "b.xlsx", rows)
    exe = Path(sys.executable).with_name("officediff")
    cmd = [str(exe)] if exe.exists() else [sys.executable, "-m", "officediff"]
    out = subprocess.run(cmd + [a, b, "--json", "-"], capture_output=True, text=True, cwd=ROOT,
                         timeout=60)
    assert out.returncode == 0, out.stderr
    data = json.loads(out.stdout)
    assert data["kind"] == "excel" and data["summary"]["value"] == 1


@pytest.mark.slow
def test_perf_smoke(tmp_path):
    # Smoke test: a 10k x 10 sheet with scattered edits must stay fast.
    n = 10000
    import random

    rnd = random.Random(7)
    rows = [[i] + [f"t{rnd.randint(0, 999)}" if k % 2 else rnd.random() * 1000 for k in range(9)]
            for i in range(n)]
    a = make(tmp_path / "a.xlsx", rows)
    rows2 = [list(r) for r in rows]
    for k in range(0, n, 500):
        rows2[k][3] = "CHANGED"
    rows2.insert(n // 2, [0] * 10)
    del rows2[n // 4]
    b = make(tmp_path / "b.xlsx", rows2)
    t = time.perf_counter()
    res = diff_workbooks(a, b, DiffOptions())
    elapsed = time.perf_counter() - t
    sm = res["summary"]
    assert (sm["value"], sm["added_rows"], sm["removed_rows"], sm["added_cols"]) == (n // 500 - 1, 1, 1, 0)
    assert elapsed < 8, elapsed


# ---- alignment / memory regressions (2026-12-04) ----------------------

def _code(i, ident):
    return (f"int\xa0{ident}_{i}\xa0= compute(\xa0{i}00\xa0);"
            + "\xa0 " * (8 if "beta" in ident else 9) + f"/* note for item {i} */")


def test_rows_pair_when_review_columns_cleared_and_code_edited(tmp_path):
    # Old version: text + filled review columns.  New version: identifiers
    # renamed, padding changed, review columns emptied.  Rows must stay paired.
    left = [["no", "code", "no2", "code2", "kind", "note", "r1", "r2"]] + [
        [i, _code(i, "alpha_val"), i, _code(i, "alpha_val"), "<pub>", f"review note {i}", "OK", "OK"]
        for i in range(1, 31)]
    right = [["no", "code", "no2", "code2", "kind", "note", "r1", "r2"]] + [
        [i, _code(i, "alpha_beta_val"), i, _code(i, "alpha_beta_val")] for i in range(1, 31)]
    res = pair(tmp_path, left_rows=left, right_rows=right)
    sm = res["summary"]
    assert sm["added_rows"] == 0 and sm["removed_rows"] == 0, sm
    assert sm["value"] > 0


def test_renamed_sheet_that_grew_is_paired(tmp_path):
    base = [[f"h{c}" for c in range(6)]] + [[f"v{r}_{c}" for c in range(6)] for r in range(30)]
    grown = base + [[f"new{r}_{c}" for c in range(6)] for r in range(40)]
    a = make(tmp_path / "a.xlsx", [["x"]], title="Main", extra_sheets=[("OldName", base)])
    b = make(tmp_path / "b.xlsx", [["x"]], title="Main", extra_sheets=[("NewName", grown)])
    res = diff_workbooks(a, b, DiffOptions())
    names = [(s["name_l"], s["name_r"], s["status"]) for s in res["sheets"]]
    assert ("OldName", "NewName", "modified") in names, names


def test_added_sheet_emission_is_capped(tmp_path, monkeypatch):
    import officediff.excel.diff as D
    monkeypatch.setattr(D, "MAX_EMIT_CELLS", 50)
    big = [[f"c{r}_{c}" for c in range(5)] for r in range(40)]  # 200 cells
    a = make(tmp_path / "a.xlsx", [["x"]], title="Main")
    b = make(tmp_path / "b.xlsx", [["x"]], title="Main", extra_sheets=[("Added", big)])
    res = diff_workbooks(a, b, DiffOptions())
    added = [s for s in res["sheets"] if s["status"] == "added"][0]
    assert len(added["cells"]) <= 50
    assert any(c["prop"] == "truncated" for c in added["sheet_changes"])
    assert len(added["rows"]) == 40  # structure stays complete
