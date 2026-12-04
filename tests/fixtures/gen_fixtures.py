"""Generate hand-made demo results that follow docs/CONTRACT.md.

These JSON files let the web UI be developed and checked without the engines:

    .venv/bin/python tests/fixtures/gen_fixtures.py            # writes excel_demo.json / word_demo.json
    .venv/bin/python tests/fixtures/gen_fixtures.py --big 20000 /path/big.json   # perf fixture (not committed)
    .venv/bin/officediff --demo tests/fixtures/excel_demo.json

The generator is deliberately a tiny "fake engine": sheets are described as
aligned rows of (left, right) cell dicts and cell diffs / summaries are derived
from them, so the output is internally consistent.
"""

from __future__ import annotations

import argparse
import json
import random
from pathlib import Path

HERE = Path(__file__).parent

# --------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------

STYLE_DEFAULTS = {
    "font.name": "Calibri", "font.size": 11, "font.bold": False, "font.italic": False,
    "font.strike": False, "font.underline": None, "font.color": None, "font.vertAlign": None,
    "fill.color": None, "fill.pattern": None, "border.left": None, "border.right": None,
    "border.top": None, "border.bottom": None, "align.horizontal": None,
    "align.vertical": None, "align.wrap": False, "align.indent": 0, "align.rotation": 0,
    "number_format": "General", "protection.locked": True,
}


def col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


class SheetBuilder:
    """Build one contract Sheet from aligned rows/cols.

    ``cols``: list of (has_left, has_right, width_l, width_r)
    rows are added with :meth:`row` as two dicts {aligned_col: cell} where a
    cell is (value, style_dict, formula) / None, or ``None`` for a missing side.
    """

    def __init__(self, name_l, name_r, cols, styles):
        self.name_l, self.name_r = name_l, name_r
        self.cols = cols
        self.styles = styles  # shared list of style dicts (dedup by json)
        self._style_ix: dict[str, int] = {}
        for i, s in enumerate(styles):
            self._style_ix[json.dumps(s, sort_keys=True)] = i
        self.rows: list[dict] = []
        self.data: list[tuple] = []
        self.merges_l: list[list[int]] = []
        self.merges_r: list[list[int]] = []
        self.sheet_changes: list[dict] = []
        self.freeze_l = [0, 0]
        self.freeze_r = [0, 0]
        self.hidden: dict[int, tuple[bool, bool]] = {}

    def style(self, s: dict) -> int:
        s = {k: v for k, v in s.items() if STYLE_DEFAULTS.get(k, object()) != v}
        key = json.dumps(s, sort_keys=True)
        if key not in self._style_ix:
            self._style_ix[key] = len(self.styles)
            self.styles.append(s)
        return self._style_ix[key]

    def row(self, left, right, hl=15.0, hr=15.0, hidden_l=False, hidden_r=False):
        self.data.append((left, right, hl, hr, hidden_l, hidden_r))

    # ---- derive the contract object -----------------------------------
    @staticmethod
    def _fmt(value, nf):
        if value is None:
            return "", None, "z"
        if isinstance(value, bool):
            return ("TRUE" if value else "FALSE"), value, "b"
        if isinstance(value, (int, float)):
            if nf and "0.00" in nf:
                s = f"{value:,.2f}"
            elif nf and "#,##0" in nf:
                s = f"{value:,.0f}"
            elif nf and nf.endswith("%"):
                s = f"{value * 100:.1f}%"
            else:
                s = f"{value:g}" if isinstance(value, float) else str(value)
            if nf and nf.startswith("¥"):
                s = "¥" + s
            return s, value, "n"
        if isinstance(value, str) and value.startswith("#") and value.endswith(("!", "?", "A")):
            return value, value, "e"
        if isinstance(value, str) and len(value) == 10 and value[4] == "-" and value[7] == "-":
            return value, value, "d"
        return str(value), str(value), "s"

    def _cell_side(self, c):
        if c is None:
            return None
        value, st, formula = (list(c) + [None, None])[:3]
        st = st or {}
        v, raw, t = self._fmt(value, st.get("number_format"))
        return {"v": v, "raw": raw, "t": t, "f": formula, "s": self.style(st)}

    def build(self):
        nl = nr = 0
        rows = []
        cells = []
        col_has_diff = [False] * len(self.cols)
        summary = {"value": 0, "format": 0, "added_rows": 0, "removed_rows": 0,
                   "added_cols": 0, "removed_cols": 0, "sheet_changes": len(self.sheet_changes)}
        for ar, (left, right, hl, hr, hid_l, hid_r) in enumerate(self.data):
            lnum = rnum = None
            if left is not None:
                nl += 1
                lnum = nl
            if right is not None:
                nr += 1
                rnum = nr
            row_diff = False
            for ac, (cl, cr, _, _) in enumerate(self.cols):
                a = self._cell_side(left.get(ac)) if (left is not None and cl) else None
                b = self._cell_side(right.get(ac)) if (right is not None and cr) else None
                if a is None and b is None:
                    continue
                d, changes = self._compare(a, b)
                cells.append({"ar": ar, "ac": ac, "l": a, "r": b, "d": d, "changes": changes})
                if d != "same" and left is not None and right is not None and cl and cr:
                    row_diff = True
                    col_has_diff[ac] = True
                    if d in ("value", "both", "added", "removed"):
                        summary["value"] += 1
                    if d == "format":
                        summary["format"] += 1
            if left is None:
                status = "added"
                summary["added_rows"] += 1
            elif right is None:
                status = "removed"
                summary["removed_rows"] += 1
            else:
                status = "modified" if row_diff else "same"
            rows.append({"l": lnum, "r": rnum,
                         "hl": hl if lnum else 15.0, "hr": hr if rnum else 15.0,
                         "hidden_l": hid_l, "hidden_r": hid_r, "status": status})
        cols = []
        il = ir = 0
        for ac, (cl, cr, wl, wr) in enumerate(self.cols):
            lnum = rnum = None
            if cl:
                il += 1
                lnum = il
            if cr:
                ir += 1
                rnum = ir
            if not cl:
                st = "added"
                summary["added_cols"] += 1
            elif not cr:
                st = "removed"
                summary["removed_cols"] += 1
            else:
                st = "modified" if col_has_diff[ac] else "same"
            cols.append({"l": lnum, "r": rnum, "wl": wl if cl else 8.43, "wr": wr if cr else 8.43,
                         "hidden_l": False, "hidden_r": False, "status": st})
        if self.name_l is None:
            status = "added"
        elif self.name_r is None:
            status = "removed"
        elif any(summary[k] for k in summary):
            status = "modified"
        else:
            status = "same"
        return {
            "name_l": self.name_l, "name_r": self.name_r, "status": status,
            "summary": summary, "rows": rows, "cols": cols, "styles": self.styles,
            "cells": cells, "merges_l": self.merges_l, "merges_r": self.merges_r,
            "sheet_changes": self.sheet_changes, "freeze_l": self.freeze_l,
            "freeze_r": self.freeze_r,
        }

    def _compare(self, a, b):
        if a is None or (a["t"] == "z" and not self.styles[a["s"]]):
            if b is None or (b["t"] == "z" and not self.styles[b["s"]]):
                return "same", []
            return "added", []
        if b is None or (b["t"] == "z" and not self.styles[b["s"]]):
            return "removed", []
        changes = []
        if a["raw"] != b["raw"]:
            changes.append({"prop": "value", "l": a["v"], "r": b["v"]})
        if a["f"] != b["f"]:
            changes.append({"prop": "formula", "l": a["f"], "r": b["f"]})
        sa, sb = self.styles[a["s"]], self.styles[b["s"]]
        fmt = False
        for k in STYLE_DEFAULTS:
            va, vb = sa.get(k, STYLE_DEFAULTS[k]), sb.get(k, STYLE_DEFAULTS[k])
            if va != vb:
                changes.append({"prop": k, "l": va, "r": vb})
                fmt = True
        val = bool(changes) and changes[0]["prop"] in ("value", "formula")
        if val and fmt:
            return "both", changes
        if val:
            return "value", changes
        if fmt:
            return "format", changes
        return "same", []


def build_excel(n_data: int = 300, seed: int = 7) -> dict:
    rnd = random.Random(seed)
    styles: list[dict] = [{}]
    thin = "thin #BFBFBF"
    title = {"font.name": "微软雅黑", "font.size": 14, "font.bold": True, "font.color": "#1F4E78",
             "align.horizontal": "center", "align.vertical": "center", "fill.color": "#DDEBF7"}
    head = {"font.bold": True, "font.color": "#FFFFFF", "fill.color": "#1F4E78",
            "align.horizontal": "center", "border.left": thin, "border.right": thin,
            "border.top": thin, "border.bottom": thin}
    date_s = {"number_format": "yyyy-mm-dd", "align.horizontal": "center"}
    money = {"number_format": "#,##0.00"}
    qty_s = {"number_format": "#,##0", "align.horizontal": "right"}
    note_s = {"align.wrap": True, "align.vertical": "top"}

    # aligned cols: A B C [D added on right] D/E E/F F/G G/H
    cols = [(True, True, 11.5, 11.5), (True, True, 8.43, 8.43), (True, True, 16.0, 18.0),
            (False, True, 0, 10.0), (True, True, 8.43, 8.43), (True, True, 10.5, 10.5),
            (True, True, 12.5, 12.5), (True, True, 24.0, 24.0)]
    sb = SheetBuilder("销售明细", "销售明细", cols, styles)
    t = ("2026 年第四季度销售明细 / Q4 Sales Detail", title)
    sb.row({0: t}, {0: t}, hl=24.0, hr=24.0)
    sb.merges_l.append([0, 0, 0, 7])
    sb.merges_r.append([0, 0, 0, 7])
    hdr_l = {0: ("日期", head), 1: ("地区", head), 2: ("产品", head), 4: ("数量", head),
             5: ("单价", head), 6: ("金额", head), 7: ("备注", head)}
    hdr_r = dict(hdr_l)
    hdr_r[3] = ("规格", head)
    sb.row(hdr_l, hdr_r, hl=18.0, hr=18.0)
    sb.freeze_l, sb.freeze_r = [2, 0], [2, 1]
    sb.sheet_changes += [
        {"prop": "freeze_panes", "l": "A3", "r": "B3"},
        {"prop": "tab_color", "l": "#FFC000", "r": "#70AD47"},
        {"prop": "col_width.C", "l": 16.0, "r": 18.0},
    ]
    regions = ["华东", "华南", "华北", "西南", "东北"]
    products = ["笔记本电脑", "显示器 27\"", "机械键盘", "无线鼠标", "USB-C 扩展坞", "Office 365 订阅"]
    specs = ["标准版", "Pro", "Max", "Lite"]
    total_l = total_r = 0.0
    for i in range(n_data):
        lr = i + 3  # original left row
        day = 1 + i % 28
        month = 10 + (i // 100) % 3
        date = f"2026-{month:02d}-{day:02d}"
        reg = regions[rnd.randrange(len(regions))]
        prod = products[rnd.randrange(len(products))]
        qty = rnd.randrange(1, 40)
        price = rnd.choice([129.0, 299.0, 1599.0, 6999.0, 89.5, 459.0])
        note = ""
        if i % 37 == 5:
            note = "客户要求分批发货，第二批预计下月到货。"
        L = {0: (date, date_s), 1: (reg, {}), 2: (prod, {}), 4: (qty, qty_s),
             5: (price, money), 6: (qty * price, money)}
        if note:
            L[7] = (note, note_s)
        R = {k: v for k, v in L.items()}
        R[3] = (specs[i % len(specs)], {"align.horizontal": "center"})
        hl = hr = 30.0 if note else 15.0
        # ---- scripted differences ----
        if lr == 15:
            R[4] = (qty + 3, qty_s)
            R[6] = ((qty + 3) * price, money)
        elif lr == 20:
            R[2] = (prod + " Pro", {})
        elif lr == 30:
            R[1] = (reg, {"font.bold": True})
        elif lr == 40:
            R[6] = (qty * price, {**money, "fill.color": "#FFFF00"})
        elif lr == 50:
            R[5] = (price, {**money, "border.bottom": "medium #FF0000", "border.top": "thin #FF0000"})
        elif lr == 60:
            R[6] = (qty * price, {"number_format": "¥#,##0.00"})
        elif lr == 70:
            R[2] = ("已退货", {"font.italic": True, "font.color": "#C00000"})
        elif lr == 90:
            R[7] = ("这一行的备注很长，用来测试文字溢出到右侧空白单元格的效果（不换行）。", {})
            L[7] = ("备注较短", {})
        elif lr == 120:
            R[0] = (date, {**date_s, "font.underline": "single"})
            R[1] = ("华中", {"font.strike": True})
        elif lr == 250:
            R[2] = (prod, {"font.strike": True, "font.color": "#7F7F7F"})
        elif lr == 260:
            R[5] = (price, {**money, "font.size": 14, "font.name": "Consolas"})
        if lr == 150:  # removed on the right
            sb.row(L, None, hl=hl)
            total_l += qty * price
            continue
        total_l += qty * price
        total_r += R[6][0]
        sb.row(L, R, hl=hl, hr=hr)
        if lr in (100, 200):  # inserted rows on the right
            for k in range(2 if lr == 100 else 1):
                q = 5 + k
                ins = {0: (date, date_s), 1: ("华东", {}), 2: ("补录订单", {"font.color": "#2E75B6"}),
                       3: ("标准版", {"align.horizontal": "center"}), 4: (q, qty_s),
                       5: (999.0, money), 6: (q * 999.0, money),
                       7: ("新增：漏录订单补登", note_s)}
                total_r += q * 999.0
                sb.row(None, ins)
    nr_last = 2 + n_data + 3 - 1  # right data rows: n_data - 1 removed + 3 inserted
    tot = {"font.bold": True, "border.top": "double #000000", "fill.color": "#F2F2F2"}
    sb.row({2: ("合计", tot), 6: (round(total_l, 2), {**money, **tot}, f"=SUM(F3:F{n_data + 2})")},
           {2: ("合计", tot), 6: (round(total_r, 2), {**money, **tot}, f"=SUM(G3:G{nr_last + 2})")},
           hl=18.0, hr=18.0)
    s1 = sb.build()

    # ---- 汇总 ----
    cols2 = [(True, True, 12.0, 12.0)] + [(True, True, 11.0, 11.0)] * 4
    b2 = SheetBuilder("汇总", "汇总", cols2, styles)
    box = {"border.left": "thin #000000", "border.right": "thin #000000",
           "border.top": "thin #000000", "border.bottom": "thin #000000"}
    h2 = {**box, "font.bold": True, "fill.color": "#FCE4D6", "align.horizontal": "center"}
    b2.row({0: ("区域汇总（单位：元）", {"font.bold": True, "font.size": 12})},
           {0: ("区域汇总（单位：元）", {"font.bold": True, "font.size": 12})}, hl=20, hr=20)
    b2.merges_l.append([0, 0, 0, 4])
    b2.merges_r.append([0, 0, 0, 4])
    hdr = {0: ("区域", h2), 1: ("十月", h2), 2: ("十一月", h2), 3: ("十二月", h2), 4: ("季度合计", h2)}
    b2.row(hdr, hdr)
    data = [("华东", 182300, 191200, 205000), ("华南", 120500, 118900, 131000),
            ("华北", 98000, 102300, 99800), ("西南", 45600, 51200, 60300)]
    for k, (reg, a, b, c) in enumerate(data):
        r = 3 + k
        mk = lambda v, extra=None: (v, {**box, "number_format": "#,##0", **(extra or {})})
        L = {0: (reg, box), 1: mk(a), 2: mk(b), 3: mk(c),
             4: (a + b + c, {**box, "number_format": "#,##0"}, f"=SUM(B{r}:D{r})")}
        R = dict(L)
        if reg == "华南":
            R[3] = mk(c + 4200)
            R[4] = (a + b + c + 4200, {**box, "number_format": "#,##0"}, f"=SUM(B{r}:D{r})")
        if reg == "华北":
            R[1] = mk(a, {"fill.color": "#C6EFCE", "font.color": "#006100"})
        if reg == "西南":
            R[4] = (a + b + c, {**box, "number_format": "#,##0"}, f"=B{r}+C{r}+D{r}")
        b2.row(L, R)
    tl = {0: ("合计", h2), 4: (sum(sum(d[1:]) for d in data), {**h2, "number_format": "#,##0"}, "=SUM(E3:E6)")}
    tr = {0: ("合计", h2), 4: (sum(sum(d[1:]) for d in data) + 4200,
                             {**h2, "number_format": "#,##0", "font.color": "#C00000"}, "=SUM(E3:E6)")}
    b2.row(tl, tr)
    b2.row({}, {})
    b2.row({0: ("增长率", {}), 1: (0.052, {"number_format": "0.0%"}), 2: ("备注合并", box)},
           {0: ("增长率", {}), 1: (0.061, {"number_format": "0.0%"}), 2: ("备注合并", box)})
    b2.merges_l.append([8, 2, 8, 3])
    b2.sheet_changes.append({"prop": "merge", "l": "C9:D9", "r": None})
    s2 = b2.build()

    # ---- added sheet ----
    b3 = SheetBuilder(None, "新增说明", [(False, True, 0, 40.0), (False, True, 0, 14.0)], styles)
    lines = [("变更说明", {"font.bold": True, "font.size": 13}), ("1. 增加“规格”列", {}),
             ("2. 补录 3 笔漏录订单", {}), ("3. 冻结窗格改为 B3", {}),
             ("审核人：", {"align.horizontal": "right"})]
    for k, (txt, st) in enumerate(lines):
        rr = {0: (txt, st)}
        if k == 4:
            rr[1] = ("张伟", {"font.underline": "single"})
        b3.row(None, rr)
    s3 = b3.build()

    # ---- removed sheet ----
    b4 = SheetBuilder("旧备注", None, [(True, False, 30.0, 0)], styles)
    for txt in ["临时备注（待删除）", "上线前清理", "TODO: 核对华北数据"]:
        b4.row({0: (txt, {"font.color": "#7F7F7F"})}, None)
    s4 = b4.build()

    # ---- unchanged sheet ----
    b5 = SheetBuilder("参数", "参数", [(True, True, 14.0, 14.0), (True, True, 10.0, 10.0)], styles)
    for k, v in [("税率", 0.13), ("汇率 USD", 7.12), ("版本", "v2.3")]:
        nf = {"number_format": "0.00%"} if k == "税率" else {}
        b5.row({0: (k, {"font.bold": True}), 1: (v, nf)}, {0: (k, {"font.bold": True}), 1: (v, nf)})
    s5 = b5.build()

    sheets = [s1, s2, s3, s4, s5]
    tot = {k: 0 for k in ["value", "format", "added_rows", "removed_rows", "added_cols",
                          "removed_cols", "sheet_changes"]}
    for s in sheets:
        for k in tot:
            tot[k] += s["summary"][k]
    # every sheet carries its own copy of the shared style table
    return {"kind": "excel", "summary": {"sheets": len(sheets), **tot}, "sheets": sheets}


def build_big_excel(n: int) -> dict:
    """Perf fixture: one sheet with ``n`` data rows and scattered diffs."""
    rnd = random.Random(1)
    styles: list[dict] = [{}]
    ncols = 8
    cols = [(True, True, 9.0 + (c % 4) * 2, 9.0 + (c % 4) * 2) for c in range(ncols)]
    sb = SheetBuilder("大表", "大表", cols, styles)
    head = {"font.bold": True, "fill.color": "#D9E1F2"}
    h = {c: (f"字段{c + 1}", head) for c in range(ncols)}
    sb.row(h, h)
    sb.freeze_l = sb.freeze_r = [1, 1]
    for i in range(n):
        L = {c: (rnd.randrange(10000) if c else f"ID-{i:06d}", {}) for c in range(ncols)}
        R = dict(L)
        k = rnd.random()
        if k < 0.004:
            R[3] = (L[3][0] + 1, {})
        elif k < 0.006:
            R[5] = (L[5][0], {"font.bold": True})
        elif k < 0.007:
            sb.row(L, None)
            continue
        elif k < 0.008:
            sb.row(None, R)
        sb.row(L, R)
    s = sb.build()
    return {"kind": "excel", "summary": {"sheets": 1, **s["summary"]}, "sheets": [s]}


# --------------------------------------------------------------------------
# Word
# --------------------------------------------------------------------------

RSTYLES = [
    {"font.ascii": "Calibri", "font.eastAsia": "等线", "font.size": 10.5},                       # 0 body
    {"font.ascii": "Calibri Light", "font.eastAsia": "等线 Light", "font.size": 22,
     "font.color": "#1F3864"},                                                                    # 1 title
    {"font.ascii": "Calibri", "font.eastAsia": "等线", "font.size": 16, "font.bold": True,
     "font.color": "#2F5496"},                                                                    # 2 H1
    {"font.ascii": "Calibri", "font.eastAsia": "等线", "font.size": 13, "font.bold": True,
     "font.color": "#2F5496"},                                                                    # 3 H2
    {"font.ascii": "Calibri", "font.eastAsia": "等线", "font.size": 10.5, "font.bold": True},    # 4 bold
    {"font.ascii": "Calibri", "font.eastAsia": "等线", "font.size": 10.5, "font.bold": True,
     "font.color": "#C00000"},                                                                    # 5 bold red
    {"font.ascii": "Calibri", "font.eastAsia": "等线", "font.size": 10.5, "font.italic": True},  # 6 italic
    {"font.ascii": "Calibri", "font.eastAsia": "等线", "font.size": 9, "font.color": "#7F7F7F"},  # 7 small grey
    {"font.ascii": "Calibri", "font.eastAsia": "等线", "font.size": 16, "font.bold": True,
     "font.color": "#C55A11"},                                                                    # 8 H1 orange
    {"font.ascii": "Calibri", "font.eastAsia": "等线", "font.size": 10.5,
     "font.highlight": "#FFFF00"},                                                                # 9 highlight
    {"font.ascii": "Consolas", "font.eastAsia": "等线", "font.size": 10, "font.shading": "#F2F2F2"},  # 10 code
    {"font.ascii": "Calibri", "font.eastAsia": "等线", "font.size": 10.5, "font.underline": "single",
     "font.color": "#0563C1"},                                                                    # 11 link
]
PSTYLES = [
    {"para.style": "Normal", "para.spacing.after": 8, "para.spacing.line": 1.08,
     "para.spacing.lineRule": "auto", "para.align": "both"},                                     # 0
    {"para.style": "Title", "para.align": "center", "para.spacing.after": 12},                   # 1
    {"para.style": "Heading 1", "para.spacing.before": 12, "para.spacing.after": 6,
     "para.keepNext": True, "para.outline": 0},                                                   # 2
    {"para.style": "Heading 2", "para.spacing.before": 8, "para.spacing.after": 4,
     "para.keepNext": True, "para.outline": 1},                                                   # 3
    {"para.style": "List Paragraph", "para.indent.left": 21, "para.indent.hanging": 21,
     "para.spacing.after": 4},                                                                    # 4
    {"para.style": "Normal", "para.align": "right", "para.spacing.after": 8},                    # 5
    {"para.style": "Normal", "para.align": "left", "para.spacing.after": 8},                     # 6
    {"para.style": "Header", "para.align": "center"},                                            # 7
    {"para.style": "Normal", "para.spacing.after": 0, "para.align": "left"},                     # 8 table text
    {"para.style": "Quote", "para.indent.left": 28, "para.indent.right": 28,
     "para.shading": "#F2F2F2", "para.spacing.after": 8},                                         # 9
]


def seg(t, s=0, d="eq", c=None, **kw):
    out = {"t": t, "s": s, "d": d}
    if c:
        out["c"] = c
    out.update(kw)
    return out


def side(ps, segs, label=None):
    return {"ps": ps, "label": label, "segs": segs}


def p_same(ps, segs, label=None):
    return {"kind": "p", "status": "same", "fmt_only": False,
            "l": side(ps, segs, label), "r": side(ps, segs, label), "changes": []}


def p_added(ps, segs, label=None):
    return {"kind": "p", "status": "added", "fmt_only": False, "l": None,
            "r": side(ps, [dict(x, d="ins") for x in segs], label), "changes": []}


def p_removed(ps, segs, label=None):
    return {"kind": "p", "status": "removed", "fmt_only": False,
            "l": side(ps, [dict(x, d="del") for x in segs], label), "r": None, "changes": []}


def run_changes(a, b):
    ka, kb = RSTYLES[a], RSTYLES[b]
    return [{"prop": k, "l": ka.get(k), "r": kb.get(k)} for k in sorted(set(ka) | set(kb))
            if ka.get(k) != kb.get(k)]


def cell(items, w, shade=None, side_l=True, side_r=True, vmerge=None):
    info = {"span": 1, "vmerge": vmerge, "shading": shade, "width": w}
    return {"l": dict(info) if side_l else None, "r": dict(info) if side_r else None, "items": items}


def build_word() -> dict:
    body = []
    body.append(p_same(1, [seg("项目进度报告 Project Status Report", 1)]))
    body.append({"kind": "p", "status": "modified", "fmt_only": True,
                 "l": side(6, [seg("编制：技术部 · 2026 年 12 月", 7)]),
                 "r": side(5, [seg("编制：技术部 · 2026 年 12 月", 7)]),
                 "changes": [{"prop": "para.align", "l": "left", "r": "right"}]})
    body.append(p_same(2, [seg("1. 概要 Overview", 2)]))
    body.append({"kind": "p", "status": "modified", "fmt_only": False,
                 "l": side(0, [seg("本季度共完成 "), seg("12", d="del"), seg(" 个里程碑，整体进度"),
                               seg("符合", d="del"), seg("预期。The team delivered the API "),
                               seg("on schedule."), ]),
                 "r": side(0, [seg("本季度共完成 "), seg("14", d="ins"), seg(" 个里程碑，整体进度"),
                               seg("略超", d="ins"), seg("预期。The team delivered the API "),
                               seg("and SDK ", d="ins"), seg("on schedule.")]),
                 "changes": []})
    ch = run_changes(0, 5)
    body.append({"kind": "p", "status": "modified", "fmt_only": True,
                 "l": side(0, [seg("关键风险："), seg("供应商交付延迟", 0, "fmt", ch),
                               seg("，可能影响 1 月份的硬件到货。")]),
                 "r": side(0, [seg("关键风险："), seg("供应商交付延迟", 5, "fmt", ch),
                               seg("，可能影响 1 月份的硬件到货。")]),
                 "changes": []})
    body.append(p_same(0, [seg("详细数据见附表。所有金额均为含税价，汇率按 "), seg("7.12", 10),
                           seg(" 计算。参见 "), seg("内部仪表盘", 11), seg("。")]))
    body.append(p_same(3, [seg("1.1 里程碑 Milestones", 3)]))
    body.append(p_same(4, [seg("需求评审完成（10 月 8 日）")], "1."))
    body.append({"kind": "p", "status": "modified", "fmt_only": False,
                 "l": side(4, [seg("后端 API "), seg("测试", d="del"), seg("上线（11 月 2 日）")], "2."),
                 "r": side(4, [seg("后端 API "), seg("正式", d="ins"), seg("上线（11 月 "),
                               seg("1", d="ins"), seg("2 日）")], "2."),
                 "changes": []})
    body.append(p_removed(4, [seg("旧版客户端停止维护")], "3."))
    body.append({"kind": "p", "status": "modified", "fmt_only": True,
                 "l": side(4, [seg("移动端 Beta 发布")], "4."),
                 "r": side(4, [seg("移动端 Beta 发布")], "3."),
                 "changes": [{"prop": "label", "l": "4.", "r": "3."}]})
    body.append(p_added(4, [seg("SDK 1.0 发布（12 月 1 日）"), seg(" 新增", 4)], "4."))
    for k in range(8):
        body.append(p_same(0, [seg(
            f"第 {k + 1} 周例行记录：完成了日常运维与缺陷修复，共关闭工单 {12 + k * 3} 个。"
            "Routine maintenance continued; no incidents were reported during this period. "
            "所有服务的可用性保持在 99.9% 以上。")]))
    body.append(p_same(3, [seg("1.2 任务分配 Assignments", 3)]))
    hdr = lambda t: [p_same(8, [seg(t, 4)])]
    txt = lambda t: [p_same(8, [seg(t)])]
    tbl = {"kind": "tbl", "status": "modified", "fmt_only": False, "changes": [], "rows": [
        {"status": "same", "cells": [cell(hdr("任务"), 3000, "#D9E2F3"), cell(hdr("负责人"), 1800, "#D9E2F3"),
                                      cell(hdr("状态"), 2200, "#D9E2F3")]},
        {"status": "same", "cells": [cell(txt("数据库迁移 DB migration"), 3000), cell(txt("李娜"), 1800),
                                      cell(txt("已完成"), 2200)]},
        {"status": "modified", "cells": [
            cell(txt("前端重构"), 3000), cell(txt("王强"), 1800),
            cell([{"kind": "p", "status": "modified", "fmt_only": False,
                   "l": side(8, [seg("进行中", d="del")]),
                   "r": side(8, [seg("已完成", 0, "ins"), seg(" ✓", 4, "ins")]), "changes": []}],
                 2200)]},
        {"status": "same", "cells": [cell(txt("性能压测"), 3000), cell(txt("赵敏"), 1800),
                                      cell(txt("未开始"), 2200)]},
        {"status": "added", "cells": [
            cell([p_added(8, [seg("安全审计 Security audit")])], 3000, side_l=False),
            cell([p_added(8, [seg("陈杰")])], 1800, side_l=False),
            cell([p_added(8, [seg("计划中")])], 2200, side_l=False)]},
    ]}
    body.append(tbl)
    body.append(p_same(0, [seg("提示："), seg("\t", obj="tab"), seg("表格中的状态每周五更新。"),
                           seg("\n", obj="break"), seg("Status is refreshed every Friday.", 6)]))
    body.append(p_same(9, [seg("“质量是团队共同的责任。” —— 内部原则", 6)]))
    body.append({"kind": "p", "status": "modified", "fmt_only": True,
                 "l": side(2, [seg("2. 下一步计划 Next Steps", 2, "fmt", run_changes(2, 8))]),
                 "r": side(2, [seg("2. 下一步计划 Next Steps", 8, "fmt", run_changes(2, 8))]),
                 "changes": []})
    body.append({"kind": "p", "status": "modified", "fmt_only": False,
                 "l": side(0, [seg("1 月份重点："), seg("完成移动端正式版", d="del"), seg("，并启动海外部署。")]),
                 "r": side(0, [seg("1 月份重点："), seg("完成移动端正式版与 SDK 文档", d="ins"),
                               seg("，并启动海外部署"), seg("（新加坡、法兰克福）", 9, "ins"), seg("。")]),
                 "changes": [{"prop": "para.spacing.after", "l": 8, "r": 12}]})
    body.append(p_same(0, [seg("[图片]", obj="image", hash="a1b2c3")]))
    body.append(p_removed(0, [seg("附录 A（已删除）：旧版接口列表，详见 Confluence。", 7)]))
    for k in range(5):
        body.append(p_same(0, [seg(f"附注 {k + 1}：本文件仅供内部使用，请勿外传。This document is for internal use only.", 7)]))
    body.append(p_added(0, [seg("附录 B：SDK 快速入门 "), seg("pip install acme-sdk", 10)]))

    header = [{"kind": "p", "status": "modified", "fmt_only": False,
               "l": side(7, [seg("机密 · 内部资料", 7)]),
               "r": side(7, [seg("机密 · 内部资料", 7), seg(" · v2", 7, "ins")]), "changes": []}]
    footer = [p_same(7, [seg("第 "), seg("1"), seg(" 页")])]

    def count(items, acc):
        for it in items:
            acc["blocks"] += 1
            if it["status"] == "modified":
                acc["format" if it.get("fmt_only") else "modified"] += 1
            elif it["status"] in ("added", "removed"):
                acc[it["status"]] += 1
        return acc

    summ = {"blocks": 0, "modified": 0, "added": 0, "removed": 0, "format": 0}
    for items in (body, header, footer):
        count(items, summ)
    return {"kind": "word", "summary": summ, "rstyles": RSTYLES, "pstyles": PSTYLES,
            "parts": [{"part": "body", "label": "正文", "items": body},
                      {"part": "header", "label": "页眉", "items": header},
                      {"part": "footer", "label": "页脚", "items": footer}]}


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--big", nargs=2, metavar=("ROWS", "OUT"))
    args = ap.parse_args()
    if args.big:
        Path(args.big[1]).write_text(json.dumps(build_big_excel(int(args.big[0])), ensure_ascii=False))
        return
    for name, obj, ind in (("excel_demo.json", build_excel(), None), ("word_demo.json", build_word(), 1)):
        (HERE / name).write_text(json.dumps(obj, ensure_ascii=False, indent=ind) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
