import openpyxl
from openpyxl.styles import Alignment, Font

from officediff.excel.diff import diff_workbooks
from officediff.excel.metrics import col_px, default_col_width, max_digit_width


def test_column_pixels_match_excel():
    # Calibri 11: default column 8.43 chars = 64px; stored width 9.140625.
    assert max_digit_width("Calibri", 11) == 7
    assert col_px(9.140625, 7) == 64
    assert col_px(default_col_width(7), 7) == 64
    # MS PGothic 11 (Japanese Excel): default column 8.38 chars = 72px.
    assert max_digit_width("ＭＳ Ｐゴシック", 11) == 8
    assert col_px(default_col_width(8), 8) == 72
    assert col_px(9, 8) == 72  # defaultColWidth="9"


def _book(path, font_name):
    wb = openpyxl.Workbook()
    wb._fonts[0] = Font(name=font_name, sz=11)  # the Normal style's font
    ws = wb.active
    ws.column_dimensions["A"].width = 17.25
    ws["A1"] = "長いテキスト" * 5
    ws["A1"].alignment = Alignment(shrink_to_fit=True)
    wb.save(path)


def test_sheet_reports_default_font_metrics(tmp_path):
    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    _book(a, "ＭＳ Ｐゴシック")
    _book(b, "ＭＳ Ｐゴシック")
    s = diff_workbooks(a, b)["sheets"][0]
    assert s["mdw_l"] == 8 and s["mdw_r"] == 8
    assert col_px(s["cols"][0]["wl"], s["mdw_l"]) == 138
    assert any(st.get("align.shrink") for st in s["styles"])


def test_whole_row_and_column_formats(tmp_path):
    from openpyxl.styles import PatternFill

    def book(p):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["B2"] = "title"
        ws.row_dimensions[2].fill = PatternFill("solid", fgColor="003300")
        ws.column_dimensions["D"].fill = PatternFill("solid", fgColor="FFFF00")
        ws["D5"] = 1
        wb.save(p)

    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    book(a)
    book(b)
    s = diff_workbooks(a, b)["sheets"][0]
    row2 = s["rows"][1]
    assert s["styles"][row2["sl"]]["fill.color"] == "#003300" and "sr" in row2
    colD = [c for c in s["cols"] if c["l"] == 4][0]
    assert s["styles"][colD["sl"]]["fill.color"] == "#FFFF00"
