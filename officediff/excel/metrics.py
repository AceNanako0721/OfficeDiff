"""Excel's screen metrics: column widths are measured in "maximum digit
widths" (MDW) of the workbook's default font, so the same ``width`` value is
wider in a workbook whose Normal style uses, say, MS PGothic than in one
using Calibri.

Pixel width of a column = trunc(width * MDW + 0.5).  The MDW values are
Excel's at 96 dpi for the common default fonts at 11pt.
"""

from __future__ import annotations

import math

# Max digit width in pixels at 11pt (96 dpi), keyed by lower-cased font name.
_MDW_11 = {
    "calibri": 7, "calibri light": 7, "arial": 8, "tahoma": 8, "verdana": 9,
    "segoe ui": 8, "times new roman": 7, "cambria": 8, "aptos": 7, "aptos narrow": 6,
    "ms pgothic": 8, "ｍｓ ｐゴシック": 8, "ms gothic": 8, "ｍｓ ゴシック": 8,
    "ms pmincho": 8, "ｍｓ ｐ明朝": 8, "ms mincho": 8, "ｍｓ 明朝": 8,
    "yu gothic": 8, "游ゴシック": 8, "yu gothic ui": 8, "yu mincho": 8, "游明朝": 8,
    "meiryo": 9, "メイリオ": 9, "meiryo ui": 8,
    "simsun": 8, "宋体": 8, "dengxian": 8, "等线": 8, "microsoft yahei": 9, "微软雅黑": 9,
    "pmingliu": 8, "新細明體": 8, "malgun gothic": 8, "맑은 고딕": 8,
}
# Default row height (pt) at 11pt when the sheet doesn't state one.
_ROW_11 = {
    "calibri": 15.0, "ms pgothic": 13.5, "ｍｓ ｐゴシック": 13.5, "ms gothic": 13.5,
    "ｍｓ ゴシック": 13.5, "yu gothic": 18.75, "游ゴシック": 18.75, "meiryo": 18.75,
    "メイリオ": 18.75, "simsun": 13.5, "宋体": 13.5, "dengxian": 14.25, "等线": 14.25,
}


def max_digit_width(name: str | None, size: float | None) -> int:
    key = (name or "calibri").strip().lower()
    size = float(size or 11)
    base = _MDW_11.get(key)
    if base is None:
        base = 7 if key.isascii() else 8  # unknown CJK fonts are wider
    return max(1, round(base * size / 11))


def default_col_width(mdw: int, base: float = 8) -> float:
    """Width (in ``width`` units) of a column with no explicit width:
    ``baseColWidth`` digits plus 5px padding, rounded up to 8px."""
    px = math.ceil((base * mdw + 5) / 8) * 8
    return px / mdw


def default_row_height(name: str | None, size: float | None) -> float:
    key = (name or "calibri").strip().lower()
    size = float(size or 11)
    return round(_ROW_11.get(key, 15.0) * size / 11 * 4) / 4


def col_px(width: float, mdw: int) -> int:
    return int(width * mdw + 0.5)
