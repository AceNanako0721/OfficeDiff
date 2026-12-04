"""Position-independent (relative, R1C1-like) formula forms.

Excel rewrites relative references when cells move: after deleting a row,
``=C52*D52`` becomes ``=C51*D51``.  Comparing formulas in a relative form,
where each relative reference is an offset from the formula's own cell and
``$``-absolute parts stay absolute, makes the comparison shift-invariant.

The same parse is used to render shared formulas (``<f t="shared">``) at
each cell of the group without openpyxl's (slower) Translator.
"""

from __future__ import annotations

import re

from openpyxl.utils import column_index_from_string, get_column_letter

# Literal spans first (strings, quoted sheet names, structured-reference
# brackets) so that references inside them are left alone.
_TOKEN = re.compile(
    r'"(?:[^"]|"")*"'
    r"|'(?:[^']|'')*'"
    r"|\[[^\]]*\]"
    r"|(?<![\w.$])(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![\w(!])"  # column range A:C
    r"|(?<![\w.$:])(\$?)(\d+):(\$?)(\d+)(?![\w(!.])"  # row range 1:3
    r"|(?<![\w.$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(!])"  # cell A1
)

_COLS: dict[str, int] = {}


def _col(s: str) -> int:
    v = _COLS.get(s)
    if v is None:
        v = _COLS[s] = column_index_from_string(s)
    return v


def _letter(c: int) -> str:
    return get_column_letter(c) if 1 <= c <= 18278 else "#REF!"


class Parsed:
    """A formula split into literal text and references relative to an origin."""

    __slots__ = ("parts", "rel")

    def __init__(self, text: str, row: int, col: int):
        parts: list = []
        rel: list[str] = []
        pos = 0
        for m in _TOKEN.finditer(text):
            if m.lastindex is None:  # literal span
                continue
            if m.start() > pos:
                lit = text[pos:m.start()]
                parts.append(lit)
                rel.append(lit)
            g = m.groups()
            if g[1] is not None:  # column range
                a = ("C", g[0] == "$", _col(g[1]) - (0 if g[0] else col),
                     g[2] == "$", _col(g[3]) - (0 if g[2] else col))
            elif g[5] is not None:  # row range
                a = ("R", g[4] == "$", int(g[5]) - (0 if g[4] else row),
                     g[6] == "$", int(g[7]) - (0 if g[6] else row))
            else:  # cell
                a = ("A", g[8] == "$", _col(g[9]) - (0 if g[8] else col),
                     g[10] == "$", int(g[11]) - (0 if g[10] else row))
            parts.append(a)
            rel.append(_rel_str(a))
            pos = m.end()
        if pos < len(text):
            parts.append(text[pos:])
            rel.append(text[pos:])
        self.parts = parts
        self.rel = "".join(rel)

    def render(self, row: int, col: int) -> str:
        out = []
        for p in self.parts:
            if type(p) is str:
                out.append(p)
                continue
            kind, a1, v1, a2, v2 = p
            if kind == "A":
                c = v1 if a1 else v1 + col
                r = v2 if a2 else v2 + row
                if r < 1 or c < 1:
                    out.append("#REF!")
                else:
                    out.append(f"{'$' if a1 else ''}{_letter(c)}{'$' if a2 else ''}{r}")
            elif kind == "C":
                c1 = v1 if a1 else v1 + col
                c2 = v2 if a2 else v2 + col
                out.append(f"{'$' if a1 else ''}{_letter(c1)}:{'$' if a2 else ''}{_letter(c2)}")
            else:
                r1 = v1 if a1 else v1 + row
                r2 = v2 if a2 else v2 + row
                out.append(f"{'$' if a1 else ''}{r1}:{'$' if a2 else ''}{r2}")
        return "".join(out)


def _rel_str(a) -> str:
    kind, a1, v1, a2, v2 = a
    if kind == "A":
        return (f"R{v2}" if a2 else f"R[{v2}]") + (f"C{v1}" if a1 else f"C[{v1}]")
    if kind == "C":
        return (f"C{v1}" if a1 else f"C[{v1}]") + ":" + (f"C{v2}" if a2 else f"C[{v2}]")
    return (f"R{v1}" if a1 else f"R[{v1}]") + ":" + (f"R{v2}" if a2 else f"R[{v2}]")


def relative_form(text: str, row: int, col: int) -> str:
    return Parsed(text, row, col).rel


class SharedFormula:
    """A shared-formula group: master text parsed once, rendered per cell."""

    __slots__ = ("text", "row", "col", "_parsed")

    def __init__(self, text: str, row: int, col: int):
        self.text = text
        self.row = row
        self.col = col
        self._parsed: Parsed | None = None

    @property
    def parsed(self) -> Parsed:
        if self._parsed is None:
            self._parsed = Parsed(self.text, self.row, self.col)
        return self._parsed

    @property
    def rel(self) -> str:
        return self.parsed.rel

    def render(self, row: int, col: int) -> str:
        if row == self.row and col == self.col:
            return self.text
        return self.parsed.render(row, col)


def formula_text(f, row: int, col: int) -> str | None:
    if f is None or type(f) is str:
        return f
    return f.render(row, col)


def formula_rel(f, row: int, col: int) -> str | None:
    if f is None:
        return None
    if type(f) is str:
        return relative_form(f, row, col)
    return f.rel
