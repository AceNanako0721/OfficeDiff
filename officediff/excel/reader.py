"""Memory-bounded workbook reader.

openpyxl (read-only mode) supplies the workbook-level parts: styles, theme,
shared strings, sheet list.  Each worksheet's XML is then streamed in chunks
and scanned with regular expressions -- one pass gives values, formulas,
cached formula results and style ids without building per-cell openpyxl
objects.  The small parts before/after ``<sheetData>`` (column widths, panes,
merges, conditional formats, data validations, tab colour) are parsed with
ElementTree.

Cells are stored compactly (``CellData`` with ``__slots__``, keyed by a single
int ``row << 14 | col``).  Empty cells whose style is the default, or just
repeats the row/column default style, are skipped.  Budgets stop a sheet that
is too large from exhausting memory; the diff reports such sheets as
truncated.
"""

from __future__ import annotations

import hashlib
import html
import re
import warnings
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from typing import Any

from openpyxl.cell.read_only import ReadOnlyCell
from openpyxl.formatting.formatting import ConditionalFormatting
from openpyxl.reader.excel import SHARED_STRINGS, ExcelReader
from openpyxl.styles.colors import Color
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel, from_ISO8601
from openpyxl.worksheet.datavalidation import DataValidationList

from .formula import SharedFormula
from .metrics import default_col_width, default_row_height, max_digit_width
from .numfmt import format_value
from .style import StyleNormalizer

DEFAULT_ROW_HEIGHT = 15.0
DEFAULT_COL_WIDTH = 8.43

# Per sheet and side: stop reading after this many non-trivial cells.
MAX_SHEET_CELLS = 2_000_000
# Per sheet and side: style-only (empty but formatted) cells kept at most.
# Above this, all style-only cells of the sheet are dropped (see diff).
MAX_STYLE_ONLY_CELLS = 300_000

COL_BITS = 14  # Excel has 16384 = 2**14 columns
COL_MASK = (1 << COL_BITS) - 1

ERRORS = frozenset(
    ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
     "#GETTING_DATA", "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#UNKNOWN!"]
)

_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_SI, _T, _R = _NS + "si", _NS + "t", _NS + "r"

_P = rb"(?:\w+:)?"  # optional namespace prefix
# Token regex over <sheetData>.  Groups:
#   1-3  empty cell in Excel's usual attribute order   <c r="A1" s="3"/>
#   4-8  cell with content, usual attribute order       <c r="A1" s="3" t="s">...</c>
#   9    <row ...>
#   10-11 any other cell (generic attribute parsing)
_FAST_EMPTY = rb'c r="([A-Z]+)(\d+)"(?: s="(\d+)")?/>|'
_FAST_FULL = rb'c r="([A-Z]+)(\d+)"(?: s="(\d+)")?(?: t="(\w+)")?>(.*?)</c>|'
_ROW_TOK = _P + rb"row\b([^>]*?)/?>|"
# All branches start with "<", factored out so the engine can scan for it.
_TOKEN = re.compile(
    rb"<(?:" + _FAST_EMPTY + _FAST_FULL + _ROW_TOK
    + _P + rb"c\b([^>]*?)(?:/>|>(.*?)</" + _P + rb"c>))",
    re.S,
)
# Same, but never matches self-closing (empty) cells: used once style-only
# cells are no longer collected, so the regex engine skips them in C.
_TOKEN_NOEMPTY = re.compile(
    rb"<(?:(?!)()()()|" + _FAST_FULL + _ROW_TOK
    + _P + rb"c\b([^>/]*)>(.*?)</" + _P + rb"c>)",
    re.S,
)
# Fast-path regexes: literal prefixes let the engine jump between matches.
_ROW_FAST = re.compile(rb'<row r="(\d+)"([^>]*)>')
_FULL_FAST = re.compile(rb'<c r="([A-Z]+)(\d+)"((?: [\w:]+="[^"]*")*)>(.*?)</c>', re.S)
_EMPTY_FAST = re.compile(rb'<c r="([A-Z]+)(\d+)"((?: [\w:]+="[^"]*")*)/>')
_EMPTY_COUNT = re.compile(rb'<c r="[A-Z]+\d+"(?: [\w:]+="[^"]*")*/>')
# Body of a cell in the usual form: optional <f>, optional <v>, nothing else.
_BODY = re.compile(rb'(?:<f\b([^>]*?)(?:/>|>([^<]*)</f>))?(?:<v>([^<]*)</v>)?\Z')
_ATTR = re.compile(rb'([\w:]+)="([^"]*)"')
_REF = re.compile(rb"([A-Z]+)(\d+)")
_V = re.compile(rb"<" + _P + rb"v>([^<]*)</")
_F = re.compile(rb"<" + _P + rb"f\b([^>]*?)(?:/>|>([^<]*)</" + _P + rb"f>)")
_IS = re.compile(rb"<" + _P + rb"is>(.*?)</" + _P + rb"is>", re.S)
_RPH = re.compile(rb"<" + _P + rb"rPh\b.*?</" + _P + rb"rPh>", re.S)
_ISTEXT = re.compile(rb"<" + _P + rb"t\b[^>]*>([^<]*)</", re.S)
_SD_START = re.compile(rb"<" + _P + rb"sheetData\b[^>]*?(/?)>")
_SD_END = re.compile(rb"</" + _P + rb"sheetData>")
_WS_START = re.compile(rb"<(\w+:)?worksheet\b[^>]*>")
_ROW_END = re.compile(rb"</" + _P + rb"row>")

_COLNUM: dict[bytes, int] = {}


def _colnum(s: bytes) -> int:
    v = _COLNUM.get(s)
    if v is None:
        n = 0
        for ch in s:
            n = n * 26 + ch - 64
        v = _COLNUM[s] = n
    return v


def _text(b: bytes) -> str:
    s = b.decode("utf-8")
    return html.unescape(s) if "&" in s else s


class CellData:
    """One cell.  ``value`` is the displayed (cached) value; ``formula`` is
    None, an A1 string, or a :class:`SharedFormula`; ``style`` the normalised
    style key; ``t`` the contract type letter."""

    __slots__ = ("value", "formula", "style", "t", "kv")

    def __init__(self, value, formula, style, t):
        self.value = value
        self.formula = formula
        self.style = style
        self.t = t
        self.kv = None


@dataclass
class SheetModel:
    name: str
    cells: dict[int, CellData] = field(default_factory=dict)  # key: row << 14 | col
    nrows: int = 0
    ncols: int = 0
    row_ht: dict[int, float] = field(default_factory=dict)
    row_hidden: set[int] = field(default_factory=set)
    col_wd: dict[int, float] = field(default_factory=dict)
    col_hidden: set[int] = field(default_factory=set)
    default_ht: float = DEFAULT_ROW_HEIGHT
    default_wd: float = DEFAULT_COL_WIDTH
    mdw: int = 7  # max digit width (px) of the workbook's default font
    # whole-row / whole-column formats (style keys); cells that only repeat
    # them are not stored, the viewer paints them from these
    row_fmt: dict[int, tuple] = field(default_factory=dict)
    col_fmt: dict[int, tuple] = field(default_factory=dict)
    merges: list[tuple[int, int, int, int]] = field(default_factory=list)  # r1, c1, r2, c2
    freeze: str | None = None
    freeze_rc: tuple[int, int] = (0, 0)
    cf: list[str] = field(default_factory=list)
    dv: list[str] = field(default_factory=list)
    tab_color: str | None = None
    state: str = "visible"
    truncated_at: int | None = None  # last row read when the cell budget ran out
    style_only: int = 0  # style-only cells seen
    style_only_dropped: bool = False

    def height(self, r: int) -> float:
        return self.row_ht.get(r, self.default_ht)

    def width(self, c: int) -> float:
        return self.col_wd.get(c, self.default_wd)


def cell_type(value, is_error: bool = False) -> str:
    if value is None:
        return "z"
    if isinstance(value, bool):
        return "b"
    if isinstance(value, (int, float)):
        return "n"
    if isinstance(value, (datetime, date, time, timedelta)):
        return "d"
    return "e" if is_error else "s"


def raw_json(value) -> Any:
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return format_value(value, None)
    return value


# --------------------------------------------------------------------- workbook
def _fast_string_table(src) -> list[str]:
    """Plain-text shared strings (same result as openpyxl, much faster)."""
    out: list[str] = []
    for _, el in ET.iterparse(src):
        if el.tag == _SI:
            parts = []
            for ch in el:
                if ch.tag == _T:
                    parts.append(ch.text or "")
                elif ch.tag == _R:
                    t = ch.find(_T)
                    if t is not None and t.text:
                        parts.append(t.text)
            out.append("".join(parts).replace("x005F_", ""))
            el.clear()
    return out


class _Reader(ExcelReader):
    def read_strings(self):
        ct = self.package.find(SHARED_STRINGS)
        if ct is not None:
            with self.archive.open(ct.PartName[1:]) as src:
                self.shared_strings = _fast_string_table(src)


class WorkbookModel:
    """Workbook-level data; worksheets are parsed on demand by :meth:`load`."""

    def __init__(self, path: str):
        self.path = path
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            reader = _Reader(path, read_only=True, keep_vba=False, data_only=False,
                             keep_links=False, rich_text=False)
            reader.read()
        self.wb = wb = reader.wb
        self.shared = reader.shared_strings
        self.norm = StyleNormalizer(wb)
        f0 = wb._fonts[0] if len(wb._fonts) else None
        fname, fsize = (f0.name, f0.sz) if f0 is not None else (None, None)
        self.mdw = max_digit_width(fname, fsize)
        self.default_wd = default_col_width(self.mdw)
        self.default_ht = default_row_height(fname, fsize)
        self.sheet_names: list[str] = []
        self._ws = []
        for ws in wb.worksheets:
            self.sheet_names.append(ws.title)
            self._ws.append(ws)
        self._style_keys: list[tuple | None] = [None] * len(wb._cell_styles)
        self._probe = ReadOnlyCell(self._ws[0], 1, 1, None) if self._ws else None

    def close(self) -> None:
        try:
            self.wb.close()
        except Exception:  # pragma: no cover
            pass

    def style_key(self, sid: int) -> tuple:
        keys = self._style_keys
        if not 0 <= sid < len(keys):
            sid = 0
            if not keys:
                return ()
        k = keys[sid]
        if k is None:
            cell = ReadOnlyCell(self._probe.parent, 1, 1, None, "n", sid)
            k = keys[sid] = tuple(sorted(self.norm.normalize(cell).items()))
        return k

    def load(self, i: int, max_cells: int | None = None) -> SheetModel:
        """Parse sheet ``i``.  ``max_cells`` stops early (used for cheap
        content samples, e.g. when pairing renamed sheets)."""
        ws = self._ws[i]
        sm = SheetModel(name=ws.title, mdw=self.mdw, default_wd=self.default_wd,
                        default_ht=self.default_ht)
        sm.state = ws.sheet_state or "visible"
        with self.wb._archive.open(ws._worksheet_path) as fh:
            _SheetParser(self, sm, max_cells or MAX_SHEET_CELLS).run(fh)
        return sm


def file_digest(path: str) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


# --------------------------------------------------------------------- sheets
class _SheetParser:
    CHUNK = 1 << 23

    def __init__(self, wbm: WorkbookModel, sm: SheetModel, limit: int = MAX_SHEET_CELLS):
        self.limit = limit
        self.wbm = wbm
        self.sm = sm
        wb = wbm.wb
        self.date_ids = wb._date_formats
        self.td_ids = wb._timedelta_formats
        self.epoch = wb.epoch
        self.col_style: dict[int, int] = {}
        self.shared_f: dict[bytes, SharedFormula] = {}
        self.row = 0
        self.col = 0
        self.row_style = -1
        self.max_r = 0
        self.max_c = 0
        self.n_cells = 0
        self.stop = False
        self.nf_by_key: dict[tuple, str | None] = {}
        self.sid_cache: dict[bytes, tuple] = {}
        self.attr_cache: dict[bytes, tuple] = {}
        self.fattr_cache: dict[bytes, tuple] = {}
        self.prefixed = False

    # -- driver -----------------------------------------------------------
    def run(self, fh) -> None:
        buf = b""
        header = None
        while header is None:
            chunk = fh.read(self.CHUNK)
            buf += chunk
            m = _SD_START.search(buf)
            if m:
                header = buf[:m.start()]
                self_closing = m.group(1) == b"/"
                buf = buf[m.end():]
                break
            if not chunk:
                header, buf, self_closing = buf, b"", True
                break
        self._parse_header(header)
        trailer = b""
        if self_closing:
            trailer = buf + fh.read()
        else:
            while True:
                m = _SD_END.search(buf)
                if m:
                    if not self.stop:
                        self._scan(buf, 0, m.start())
                    trailer = buf[m.end():] + fh.read()
                    break
                cut = buf.rfind(b"</row>")
                if cut < 0:
                    ends = list(_ROW_END.finditer(buf))
                    cut = ends[-1].start() if ends else -1
                if cut >= 0 and not self.stop:
                    end = buf.index(b">", cut) + 1
                    self._scan(buf, 0, end)
                    buf = buf[end:]
                elif self.stop:
                    buf = buf[-64:]  # keep only enough to find </sheetData>
                chunk = fh.read(self.CHUNK)
                if not chunk:
                    if not self.stop:
                        self._scan(buf, 0, len(buf))
                    break
                buf += chunk
        self._parse_trailer(header, trailer)
        recompute_extent(self.sm)

    # -- sheetData ----------------------------------------------------------
    def _scan(self, buf: bytes, start: int, end: int) -> None:
        chunk = buf[start:end] if (start or end != len(buf)) else buf
        if not (self.prefixed or self.stop) and self._scan_fast(chunk):
            return
        self._scan_generic(chunk, 0, len(chunk))

    def _scan_fast(self, chunk: bytes) -> bool:
        """Fast path for the usual layout (``r`` first, no namespace prefix,
        every row numbered).  Returns False -- before changing anything --
        when the chunk does not fit, so the generic tokenizer handles it."""
        sm = self.sm
        rows = _ROW_FAST.findall(chunk)
        n_rows_tags = chunk.count(b"<row ") + chunk.count(b"<row>")
        if len(rows) != n_rows_tags:
            return False
        full = _FULL_FAST.findall(chunk)
        n_c = chunk.count(b"<c ") + chunk.count(b"<c>")
        collect_empty = not sm.style_only_dropped
        if collect_empty:
            empty = _EMPTY_FAST.findall(chunk)
            n_empty = len(empty)
        else:
            empty = ()
            n_empty = len(_EMPTY_COUNT.findall(chunk))
        if n_c != len(full) + n_empty:
            return False
        row_style: dict[int, int] = {}
        attr_re = _ATTR
        for rnum, rattrs in rows:
            row = int(rnum)
            self.row = row
            if not rattrs:
                continue
            a = dict(attr_re.findall(rattrs))
            ht = a.get(b"ht")
            if ht:
                sm.row_ht[row] = float(ht)
            if a.get(b"hidden") in (b"1", b"true"):
                sm.row_hidden.add(row)
            st = a.get(b"s")
            if st and a.get(b"customFormat") in (b"1", b"true"):
                row_style[row] = int(st)
                self._row_fmt(row, int(st))
        colnum_cache = _COLNUM
        st_cache = self.attr_cache
        full_cell = self._full
        for cb, rb_, attrs, body in full:
            c = colnum_cache.get(cb) or _colnum(cb)
            st = st_cache.get(attrs)
            if st is None:
                a = dict(attr_re.findall(attrs))
                st = st_cache[attrs] = (a.get(b"s", b"0"), a.get(b"t", b"n"))
            if body:
                full_cell(int(rb_), c, st[0], st[1], body)
            else:
                self.row_style = row_style.get(int(rb_), -1)
                self._empty(int(rb_), c, st[0])
        for cb, rb_, attrs in empty:
            if not attrs:
                continue  # default style
            st = st_cache.get(attrs)
            if st is None:
                a = dict(attr_re.findall(attrs))
                st = st_cache[attrs] = (a.get(b"s", b"0"), a.get(b"t", b"n"))
            r = int(rb_)
            self.row_style = row_style.get(r, -1)
            self._empty(r, colnum_cache.get(cb) or _colnum(cb), st[0])
            if sm.style_only_dropped:
                break
        if self.n_cells >= self.limit:
            sm.truncated_at = self.row
            self.stop = True
        return True

    def _scan_generic(self, buf: bytes, start: int, end: int) -> None:
        sm = self.sm
        cells = sm.cells
        wbm = self.wbm
        attr_re = _ATTR
        sid_cache = self.sid_cache
        col_style = self.col_style
        colnum_cache = _COLNUM
        tok = _TOKEN_NOEMPTY if sm.style_only_dropped else _TOKEN
        pos = start
        while True:
            m = tok.search(buf, pos, end)
            if m is None:
                break
            pos = m.end()
            g = m.groups()
            if g[0] is not None:  # fast empty cell
                cb, rb_, sb = g[0], g[1], g[2]
                if sb is None:
                    continue  # default style
                c = colnum_cache.get(cb) or _colnum(cb)
                r = int(rb_)
                self._empty(r, c, sb)
                if sm.style_only_dropped and tok is _TOKEN:
                    tok = _TOKEN_NOEMPTY
                continue
            if g[3] is not None:  # fast full cell
                c = colnum_cache.get(g[3]) or _colnum(g[3])
                r = int(g[4])
                self.col = c
                if g[7]:
                    self._full(r, c, g[5] or b"0", g[6] or b"n", g[7])
                elif g[5] is not None:
                    self._empty(r, c, g[5])
                continue
            if g[8] is not None:  # row
                a = dict(attr_re.findall(g[8]))
                rr = a.get(b"r")
                self.row = int(rr) if rr else self.row + 1
                self.col = 0
                row = self.row
                ht = a.get(b"ht")
                if ht:
                    sm.row_ht[row] = float(ht)
                if a.get(b"hidden") in (b"1", b"true"):
                    sm.row_hidden.add(row)
                st = a.get(b"s")
                self.row_style = (int(st) if st and a.get(b"customFormat") in (b"1", b"true")
                                  else -1)
                if self.row_style >= 0:
                    self._row_fmt(row, self.row_style)
                if self.n_cells >= self.limit:
                    sm.truncated_at = row - 1
                    self.stop = True
                    return
                continue
            # generic cell
            a = dict(attr_re.findall(g[9]))
            ref = a.get(b"r")
            if ref:
                rm = _REF.match(ref)
                c = _colnum(rm.group(1))
                r = int(rm.group(2))
                self.col = c
            else:
                self.col += 1
                c = self.col
                r = self.row
            body = g[10]
            if body:
                self._full(r, c, a.get(b"s", b"0"), a.get(b"t", b"n"), body)
            else:
                self._empty(r, c, a.get(b"s", b"0"))
                if sm.style_only_dropped and tok is _TOKEN:
                    tok = _TOKEN_NOEMPTY

    def _row_fmt(self, row: int, sid: int) -> None:
        key = self.wbm.style_key(sid)
        if key:
            self.sm.row_fmt[row] = key

    def _empty(self, r: int, c: int, sb: bytes) -> None:
        """An empty cell: keep it only if formatted differently from defaults."""
        sm = self.sm
        if sm.style_only_dropped:
            return
        sid = int(sb)
        if sid == self.row_style or (self.row_style < 0 and self.col_style.get(c, 0) == sid):
            return
        style = self.sid_cache.get(sb)
        if style is None:
            style = self.sid_cache[sb] = self.wbm.style_key(sid)
        if not style:
            return
        sm.style_only += 1
        if sm.style_only > MAX_STYLE_ONLY_CELLS:
            sm.style_only_dropped = True
            cells = sm.cells
            for k in [k for k, v in cells.items() if v.t == "z" and v.formula is None]:
                del cells[k]
            self.n_cells = len(cells)
            return
        sm.cells[(r << COL_BITS) | c] = CellData(None, None, style, "z")
        self.n_cells += 1
        if r > self.max_r:
            self.max_r = r
        if c > self.max_c:
            self.max_c = c

    def _full(self, r: int, c: int, sb: bytes, t: bytes, body: bytes) -> None:
        style = self.sid_cache.get(sb)
        if style is None:
            style = self.sid_cache[sb] = self.wbm.style_key(int(sb))
        formula = None
        value = None
        is_err = False
        bm = _BODY.match(body) if t != b"inlineStr" else None
        if bm is not None:
            fattrs, ftext, txt = bm.groups()
            if fattrs is not None:
                formula = self._formula(fattrs, ftext, r, c)
        else:
            txt = None
            if b"f" in body:
                fm = _F.search(body)
                if fm:
                    formula = self._formula(fm.group(1), fm.group(2), r, c)
            if t == b"inlineStr":
                im = _IS.search(body)
                if im:
                    inner = _RPH.sub(b"", im.group(1))
                    value = _text(b"".join(_ISTEXT.findall(inner)))
            else:
                vm = _V.search(body)
                if vm:
                    txt = vm.group(1)
        if txt is not None:
            if t == b"n":
                value = self._number(txt, int(sb))
            elif t == b"s":
                try:
                    value = self.wbm.shared[int(txt)]
                except (ValueError, IndexError):
                    value = _text(txt)
            elif t == b"b":
                value = txt.strip() in (b"1", b"true")
            elif t == b"d":
                try:
                    value = from_ISO8601(txt.decode())
                except ValueError:
                    value = _text(txt)
            else:  # str, e
                value = _text(txt)
                is_err = t == b"e" or (formula is not None and value in ERRORS)
        if value is None:
            if formula is None:
                if not style:
                    return
                if self.sm.style_only_dropped:
                    return
            ct = "z"
        elif type(value) is str:
            ct = "e" if is_err else "s"
        else:
            ct = cell_type(value)
        self.sm.cells[(r << COL_BITS) | c] = CellData(value, formula, style, ct)
        self.n_cells += 1
        if r > self.max_r:
            self.max_r = r
        if c > self.max_c:
            self.max_c = c

    def _number(self, txt: bytes, sid: int):
        try:
            if b"." in txt or b"E" in txt or b"e" in txt:
                num = float(txt)
            else:
                num = int(txt)
        except ValueError:
            return _text(txt)
        if sid in self.date_ids:
            try:
                return from_excel(num, self.epoch, timedelta=sid in self.td_ids)
            except (OverflowError, ValueError):
                return "#VALUE!"
        return num

    def _formula(self, fattrs: bytes, text: bytes | None, r: int, c: int):
        fa = self.fattr_cache.get(fattrs)
        if fa is None:
            a = dict(_ATTR.findall(fattrs))
            fa = self.fattr_cache[fattrs] = (a.get(b"t"), a.get(b"si"))
        ftype = fa[0]
        if ftype == b"shared":
            si = fa[1]
            if text:  # master cell of the group
                ftext = "=" + _text(text)
                self.shared_f[si] = SharedFormula(ftext, r, c)
                return ftext
            grp = self.shared_f.get(si)
            return grp if grp is not None else None
        if ftype == b"dataTable":
            return "={TABLE}"
        if text is None:
            return None
        return "=" + _text(text)

    # -- before / after sheetData ------------------------------------------
    def _parse_header(self, header: bytes) -> None:
        sm = self.sm
        m = _WS_START.search(header or b"")
        self.prefixed = bool(m and m.group(1))
        if not header:
            return
        try:
            root = ET.fromstring(header + _closing_tag(header))
        except ET.ParseError:
            return
        ns = _ns_of(root)
        fmt = root.find(f"{ns}sheetFormatPr")
        if fmt is not None:
            if fmt.get("defaultRowHeight"):
                sm.default_ht = float(fmt.get("defaultRowHeight"))
            if fmt.get("defaultColWidth"):
                sm.default_wd = float(fmt.get("defaultColWidth"))
            elif fmt.get("baseColWidth"):
                sm.default_wd = default_col_width(sm.mdw, float(fmt.get("baseColWidth")))
        pr = root.find(f"{ns}sheetPr")
        if pr is not None:
            tc = pr.find(f"{ns}tabColor")
            if tc is not None:
                try:
                    sm.tab_color = self.wbm.norm.colors.resolve(Color.from_tree(tc))
                except Exception:
                    pass
        view = root.find(f"{ns}sheetViews/{ns}sheetView")
        if view is not None:
            pane = view.find(f"{ns}pane")
            if pane is not None and pane.get("state") in ("frozen", "frozenSplit"):
                xs = int(float(pane.get("xSplit") or 0))
                ys = int(float(pane.get("ySplit") or 0))
                if xs or ys:
                    sm.freeze_rc = (ys, xs)
                    sm.freeze = f"{get_column_letter(xs + 1)}{ys + 1}"
        cols = root.find(f"{ns}cols")
        if cols is not None:
            for col in cols.findall(f"{ns}col"):
                try:
                    lo = int(col.get("min"))
                    hi = min(int(col.get("max", lo)), 16384)
                except (TypeError, ValueError):
                    continue
                w = col.get("width")
                hidden = col.get("hidden") in ("1", "true")
                st = int(col.get("style") or 0)
                for c in range(lo, hi + 1):
                    if w:
                        sm.col_wd[c] = float(w)
                    if hidden:
                        sm.col_hidden.add(c)
                    if st:
                        self.col_style[c] = st
                if st and lo <= 16384:
                    key = self.wbm.style_key(st)
                    if key:
                        # cap: a style on A:XFD only matters for the used range
                        for c in range(lo, min(hi, lo + 1024) + 1):
                            sm.col_fmt[c] = key

    def _parse_trailer(self, header: bytes, trailer: bytes) -> None:
        sm = self.sm
        if not trailer.strip():
            return
        m = _WS_START.search(header or b"")
        start = m.group(0) if m else (
            b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
        try:
            root = ET.fromstring(start + trailer)
        except ET.ParseError:
            return
        ns = _ns_of(root)
        mc = root.find(f"{ns}mergeCells")
        if mc is not None:
            for el in mc.findall(f"{ns}mergeCell"):
                rng = el.get("ref", "")
                parts = rng.split(":")
                try:
                    a = _REF.match(parts[0].encode())
                    b = _REF.match(parts[-1].encode())
                    r1, c1 = int(a.group(2)), _colnum(a.group(1))
                    r2, c2 = int(b.group(2)), _colnum(b.group(1))
                except (AttributeError, IndexError):
                    continue
                if sm.truncated_at is not None and r1 > sm.truncated_at:
                    continue
                sm.merges.append((r1, c1, r2, c2))
        sm.merges.sort()
        dxfs = getattr(self.wbm.wb, "_differential_styles", None)
        for el in root.findall(f"{ns}conditionalFormatting"):
            try:
                cf = ConditionalFormatting.from_tree(el)
                sq = str(cf.sqref)
                for rule in cf.rules:
                    if rule.dxfId is not None and dxfs is not None:
                        try:
                            rule.dxf = dxfs[rule.dxfId]
                        except IndexError:
                            pass
                    sm.cf.append(f"{sq}: {_rule_repr(rule, self.wbm.norm)}")
            except Exception:  # pragma: no cover - exotic definitions
                continue
        sm.cf.sort()
        dvl = root.find(f"{ns}dataValidations")
        if dvl is not None:
            try:
                for dv in DataValidationList.from_tree(dvl).dataValidation:
                    parts = [str(dv.sqref), dv.type or "any"]
                    if dv.operator:
                        parts.append(dv.operator)
                    for f in (dv.formula1, dv.formula2):
                        if f is not None:
                            parts.append(str(f))
                    if dv.allow_blank:
                        parts.append("allowBlank")
                    sm.dv.append(" ".join(parts))
            except Exception:  # pragma: no cover
                pass
        sm.dv.sort()


def recompute_extent(sm: SheetModel) -> None:
    """Set nrows/ncols from the stored cells and merges; trim row/col data."""
    max_r = max_c = 0
    if sm.cells:
        max_r = max(sm.cells) >> COL_BITS
        max_c = max(k & COL_MASK for k in sm.cells)
    for r1, c1, r2, c2 in sm.merges:
        max_r = max(max_r, r2)
        max_c = max(max_c, c2)
    if sm.truncated_at is not None:
        max_r = min(max_r, sm.truncated_at)
    sm.nrows, sm.ncols = max_r, max_c
    sm.col_wd = {c: w for c, w in sm.col_wd.items() if c <= max_c}
    sm.col_hidden = {c for c in sm.col_hidden if c <= max_c}
    sm.row_ht = {r: h for r, h in sm.row_ht.items() if r <= max_r}
    sm.row_hidden = {r for r in sm.row_hidden if r <= max_r}


def _closing_tag(header: bytes) -> bytes:
    m = _WS_START.search(header)
    prefix = (m.group(1) or b"") if m else b""
    return b"</" + prefix + b"worksheet>"


def _ns_of(root) -> str:
    tag = root.tag
    return tag[:tag.index("}") + 1] if tag.startswith("{") else ""


def _rule_repr(rule, norm: StyleNormalizer) -> str:
    parts = [rule.type or ""]
    if rule.operator:
        parts.append(rule.operator)
    if rule.formula:
        parts.append("[" + ", ".join(str(f) for f in rule.formula) + "]")
    for attr in ("text", "timePeriod", "rank", "percent", "bottom", "aboveAverage",
                 "equalAverage", "stdDev", "stopIfTrue"):
        v = getattr(rule, attr, None)
        if v not in (None, False):
            parts.append(f"{attr}={v}")
    for attr in ("colorScale", "dataBar", "iconSet"):
        obj = getattr(rule, attr, None)
        if obj is not None:
            parts.append(re.sub(r"\sxmlns(:\w+)?=\"[^\"]*\"", "",
                                ET.tostring(obj.to_tree(), encoding="unicode")))
    dxf = rule.dxf
    if dxf is not None:
        props = []
        res = norm.colors.resolve
        if dxf.font is not None:
            f = dxf.font
            for name, val in (("bold", f.b), ("italic", f.i), ("strike", f.strike),
                              ("underline", f.u), ("color", res(f.color))):
                if val:
                    props.append(f"font.{name}={val}")
        if dxf.fill is not None:
            fl = dxf.fill
            col = res(getattr(fl, "bgColor", None)) or res(getattr(fl, "fgColor", None))
            if col:
                props.append(f"fill={col}")
        if dxf.numFmt is not None:
            props.append(f"numFmt={dxf.numFmt.formatCode}")
        if dxf.border is not None:
            props.append("border")
        parts.append("{" + ", ".join(props) + "}")
    return " ".join(parts)
