"""Excel diff: sheet pairing, column/row alignment and cell comparison.

Produces the "Excel 结果" object described in ``docs/CONTRACT.md``.

Memory: worksheets are parsed one pair at a time and released after their
result is built.  The total number of cells emitted is capped
(``MAX_OUTPUT_CELLS``); once a sheet would exceed it only the differing
cells of that sheet are emitted and the sheet carries a ``truncated``
sheet change.
"""

from __future__ import annotations

import os
from collections import Counter
from typing import Callable, Hashable, Sequence

from openpyxl.utils import get_column_letter

from ..core.align import Pair, align, text_similarity
from ..core.options import DiffOptions
from .formula import formula_rel, formula_text
from .numfmt import format_cell, format_value
from .reader import (COL_BITS, COL_MASK, MAX_STYLE_ONLY_CELLS, CellData, SheetModel,
                     WorkbookModel, file_digest, raw_json, recompute_extent)
from .style import DEFAULTS

COL_THRESHOLD = 0.5
ROW_THRESHOLD = 0.5
SHEET_THRESHOLD = 0.5

# Cells listed in one result (both sides together, aligned).  Beyond this,
# sheets list only their differing cells.
MAX_OUTPUT_CELLS = 300_000
# Hard cap on emitted cells (differences included) across the whole result.
# An added/removed sheet with millions of cells would otherwise emit every one.
MAX_EMIT_CELLS = 600_000
# Cells read per sheet when pairing renamed sheets by content.
PAIR_SAMPLE_CELLS = 50_000
# Column similarity looks at no more than this many values per column.
COL_SAMPLE = 5000
# Dense row keys (one slot per paired column) up to this many slots.
DENSE_ROW_LIMIT = 20_000_000

_FORMAT_SHEET_PROPS = ("col_width", "row_height", "tab_color", "conditional_formatting")
_NO_CHANGES: list = []  # shared empty list for unchanged cells (never mutated)


# ---------------------------------------------------------------- helpers
def _kval(cell: CellData, opts: DiffOptions) -> Hashable:
    """Comparison key of a cell value (never includes formatting)."""
    t = cell.t
    if t == "z":
        return None
    if t == "s":
        s = opts.norm_text(cell.value)
        return s if s else None
    if t == "n":
        return cell.value
    if t == "b":
        return ("b", cell.value)
    if t == "e":
        return ("e", cell.value)
    return ("d", raw_json(cell.value))


def _fill_kvals(sm: SheetModel, opts: DiffOptions) -> None:
    for cell in sm.cells.values():
        cell.kv = _kval(cell, opts)


def align_trimmed(
    lkeys: Sequence[Hashable],
    rkeys: Sequence[Hashable],
    similarity: Callable[[int, int], float] | None,
    threshold: float,
    pair_equal: bool = False,
) -> list[Pair]:
    """``core.align`` over index sequences after stripping common prefix/suffix.

    ``similarity`` receives a left and a right *index*.  Most edits touch a
    small part of a sheet; trimming keeps difflib's work (and its behaviour
    with many duplicate keys such as blank rows) bounded.
    """
    n, m = len(lkeys), len(rkeys)
    p = 0
    lim = min(n, m)
    while p < lim and lkeys[p] == rkeys[p]:
        p += 1
    s = 0
    while s < lim - p and lkeys[n - 1 - s] == rkeys[m - 1 - s]:
        s += 1
    out: list[Pair] = [(i, i) for i in range(p)]
    if p < n - s or p < m - s:
        out.extend(_align_mid(lkeys, rkeys, p, n - s, m - s, similarity, threshold, pair_equal))
    out.extend((n - s + k, m - s + k) for k in range(s))
    return out


class _Tag:
    __slots__ = ("i", "k")

    def __init__(self, i: int, k: Hashable):
        self.i = i
        self.k = k


def _align_mid(lkeys, rkeys, p, ln, rn, similarity, threshold, pair_equal=False) -> list[Pair]:
    left = [_Tag(i, lkeys[i]) for i in range(p, ln)]
    right = [_Tag(j, rkeys[j]) for j in range(p, rn)]
    sim = (lambda a, b: similarity(a.i, b.i)) if similarity else None
    return [
        (None if i is None else i + p, None if j is None else j + p)
        for i, j in align(left, right, key=lambda t: t.k, similarity=sim, threshold=threshold,
                          pair_equal_gaps=pair_equal)
    ]


def _multiset_sim(a: Counter, b: Counter) -> float:
    na, nb = sum(a.values()), sum(b.values())
    if not na and not nb:
        return 1.0
    if not na or not nb:
        return 0.0
    return sum((a & b).values()) / max(na, nb)


def _sheet_pair_score(a: Counter, b: Counter) -> float:
    """Similarity used to pair renamed sheets.

    Besides plain overlap it rewards containment, so a sheet that was renamed
    *and* grew a lot (e.g. a template that got filled in) still pairs up.
    """
    s = _multiset_sim(a, b)
    na, nb = sum(a.values()), sum(b.values())
    if min(na, nb) >= 20:
        contained = sum((a & b).values()) / min(na, nb)
        s = max(s, 0.6 * contained)
    return s


def _sorted_values(sm: SheetModel) -> list[tuple[int, Hashable]]:
    """``(key, kv)`` of non-empty cells in (row, col) order."""
    return sorted((k, cell.kv) for k, cell in sm.cells.items() if cell.kv is not None)


# ---------------------------------------------------------------- columns
def _column_data(vals, ncols: int):
    """Per column: hash of its full content, a value sample and its header."""
    # Rolling hash per column: no per-column copy of millions of values.
    keys: list[int] = [0] * ncols
    samples: list[list] = [[] for _ in range(ncols)]
    heads: list = [None] * ncols
    for k, kv in vals:
        c = (k & COL_MASK) - 1
        r = k >> COL_BITS
        keys[c] = hash((keys[c], r, kv))
        if len(samples[c]) < COL_SAMPLE:
            samples[c].append(kv)
        if heads[c] is None and r <= 3:
            heads[c] = kv
    return keys, samples, heads


def align_columns(L: SheetModel, R: SheetModel, lvals, rvals) -> list[Pair]:
    lk, lsamp, lhead = _column_data(lvals, L.ncols)
    rk, rsamp, rhead = _column_data(rvals, R.ncols)
    if lk == rk:
        return [(i, i) for i in range(len(lk))]
    lcnt: dict[int, Counter] = {}
    rcnt: dict[int, Counter] = {}

    def cnt(cache, samples, i):
        c = cache.get(i)
        if c is None:
            c = cache[i] = Counter(samples[i])
        return c

    def sim_idx(i: int, j: int) -> float:
        if lk[i] == rk[j]:
            return 1.0
        s = _multiset_sim(cnt(lcnt, lsamp, i), cnt(rcnt, rsamp, j))
        if s < 0.6 and lhead[i] is not None and lhead[i] == rhead[j]:
            s = 0.6  # same header: probably the same column with new data
        return s

    n = len(lk)
    ident: list[float] = []
    if n == len(rk):
        ident = [sim_idx(i, i) for i in range(n)]
        if min(ident, default=1.0) >= 0.8:
            return [(i, i) for i in range(n)]  # nothing structural changed
    pairs = align_trimmed(lk, rk, sim_idx, COL_THRESHOLD)
    if n == len(rk) and any(i != j for i, j in pairs):
        # Guard: only accept a structural column change when it explains the
        # data clearly better than a plain 1:1 pairing.
        aligned = sum(sim_idx(i, j) for i, j in pairs if i is not None and j is not None)
        if aligned < sum(ident) + 1.0:
            pairs = [(i, i) for i in range(n)]
    return pairs


# ---------------------------------------------------------------- rows
_MISSING = object()


def _row_keys(sm: SheetModel, cols: list[int], vals, dense: bool) -> list[tuple]:
    """Row contents restricted to the paired columns.

    Dense: a tuple with one slot per paired column (None = empty).  Sparse:
    a tuple of ``(position, value)``.  ``cols`` is increasing and ``vals``
    sorted by (row, col), so sparse entries come out ordered.
    """
    pos = {c: k for k, c in enumerate(cols)}
    w = len(cols)
    if dense:
        rows: list = [None] * sm.nrows
        for k, kv in vals:
            p = pos.get(k & COL_MASK)
            if p is not None:
                r = (k >> COL_BITS) - 1
                row = rows[r]
                if row is None:
                    row = rows[r] = [None] * w
                row[p] = kv
        empty = (None,) * w
        return [empty if x is None else tuple(x) for x in rows]
    rows = [[] for _ in range(sm.nrows)]
    for k, kv in vals:
        p = pos.get(k & COL_MASK)
        if p is not None:
            rows[(k >> COL_BITS) - 1].append((p, kv))
    return [tuple(x) for x in rows]


def _cell_sim(x, y) -> float:
    """Cheap partial credit for two non-empty, unequal cell values.

    Shared prefix + suffix over the longer length: O(n), and it captures the
    usual edit (an identifier or number changed in the middle of a string).
    """
    if not (isinstance(x, str) and isinstance(y, str)):
        return 0.0
    n = max(len(x), len(y))
    if n == 0:
        return 0.0
    m = min(len(x), len(y))
    p = 0
    while p < m and x[p] == y[p]:
        p += 1
    q = 0
    while q < m - p and x[-1 - q] == y[-1 - q]:
        q += 1
    s = (p + q) / n
    if s < 0.9 and n <= 400:
        # Character-multiset overlap (difflib's quick_ratio idea), O(n): catches
        # several scattered edits in one string, e.g. renamed identifiers.
        common = sum((Counter(x[p:len(x) - q]) & Counter(y[p:len(y) - q])).values())
        s = max(s, 2.0 * (p + q + common) / (len(x) + len(y)))
    return s


def _row_score(shared, nl: int, nr: int) -> float:
    """Row similarity from the cells present on both sides.

    ``shared`` yields ``(x, y)`` for positions where both rows have a value;
    ``nl``/``nr`` count each row's non-empty cells.  Two views are combined:
    overlap over the union (rows that are mostly identical) and, for rows with
    at least two cells, containment over the smaller row: a row whose other
    columns were filled in or cleared (review results added, a template
    filled in) still pairs with its old self.  Exact matches are scored first;
    fuzzy cell credit is only computed when that is not enough.
    """
    n = nl + nr
    if n == 0:
        return 1.0
    shared = list(shared)
    k = len(shared)
    union = n - k
    if not union:
        return 1.0
    exact = sum(1 for x, y in shared if x == y)
    lo = min(nl, nr)

    def score(credit: float) -> float:
        s = credit / union
        if lo >= 2 and s < ROW_THRESHOLD:
            s = max(s, 0.6 * credit / lo)
        return s

    s = score(exact)
    if s >= ROW_THRESHOLD or exact == k:
        return s
    return score(exact + sum(_cell_sim(x, y) for x, y in shared if x != y))


def _sim_dense(a: tuple, b: tuple) -> float:
    nl = sum(1 for x in a if x is not None)
    nr = sum(1 for y in b if y is not None)
    s = _row_score(((x, y) for x, y in zip(a, b) if x is not None and y is not None), nl, nr)
    if s < ROW_THRESHOLD and nl + nr <= 8:
        ja = "\t".join(str(x) for x in a if x is not None)
        jb = "\t".join(str(y) for y in b if y is not None)
        s = max(s, text_similarity(ja, jb))
    return s


def _sim_sparse(a: tuple, b: tuple) -> float:
    if not a and not b:
        return 1.0
    if not a or not b:
        return 0.0
    db = dict(b)
    s = _row_score(((x, db[k]) for k, x in a if k in db), len(a), len(db))
    if s < ROW_THRESHOLD and len(a) + len(db) <= 8:
        ja = "\t".join(str(x) for _, x in a)
        jb = "\t".join(str(y) for _, y in b)
        s = max(s, text_similarity(ja, jb))
    return s


def align_rows(L: SheetModel, R: SheetModel, lcols: list[int], rcols: list[int],
               lvals, rvals) -> list[Pair]:
    dense = max(L.nrows, R.nrows) * len(lcols) <= DENSE_ROW_LIMIT
    lrows = _row_keys(L, lcols, lvals, dense)
    rrows = _row_keys(R, rcols, rvals, dense)
    # difflib works on hashes; a (practically impossible) collision would
    # only pair two rows whose cells are then compared one by one anyway.
    lk = [hash(x) for x in lrows]
    rk = [hash(x) for x in rrows]
    sim = _sim_dense if dense else _sim_sparse
    return align_trimmed(lk, rk, lambda i, j: sim(lrows[i], rrows[j]), ROW_THRESHOLD,
                         pair_equal=True)


# ---------------------------------------------------------------- sheet diff
class _StyleTable:
    def __init__(self):
        self.index: dict[tuple, int] = {}
        self.styles: list[dict] = []
        self.nf: dict[tuple, str | None] = {}

    def get(self, key: tuple) -> int:
        i = self.index.get(key)
        if i is None:
            i = self.index[key] = len(self.styles)
            d = dict(key)
            self.styles.append(d)
            self.nf[key] = d.get("number_format")
        return i


class _Side:
    """Builds the contract ``{v, raw, t, f, s}`` object of a cell."""

    def __init__(self, st: _StyleTable):
        self.st = st

    def __call__(self, cell: CellData, r: int, c: int) -> dict:
        st = self.st
        s = st.get(cell.style)
        value = cell.value
        color = None
        nf = st.nf[cell.style]
        if cell.t == "e":
            v = raw = value
        elif cell.t == "s":
            raw = value
            v, color = format_cell(value, nf) if nf and "@" in nf else (value, None)
        else:
            v, color = format_cell(value, nf)
            raw = raw_json(value)
        out = {"v": v, "raw": raw, "t": cell.t, "f": formula_text(cell.formula, r, c), "s": s}
        if color:
            out["c"] = color  # from the number format, e.g. [Red]
        return out


def _style_changes(lkey: tuple, rkey: tuple, opts: DiffOptions, cache: dict) -> list[dict]:
    ck = (lkey, rkey)
    out = cache.get(ck)
    if out is not None:
        return out
    ld, rd = dict(lkey), dict(rkey)
    out = []
    for prop in DEFAULTS:
        if prop not in ld and prop not in rd:
            continue
        lv = ld.get(prop, DEFAULTS[prop])
        rv = rd.get(prop, DEFAULTS[prop])
        if lv != rv and not opts.prop_ignored(prop):
            out.append({"prop": prop, "l": lv, "r": rv})
    cache[ck] = out
    return out


def _formula_differs(lc: CellData, rc: CellData, lr, lcn, rr, rcn, opts: DiffOptions) -> bool:
    lf, rf = lc.formula, rc.formula
    if lf is rf:
        return False
    if lf is None or rf is None:
        return True
    if type(lf) is str and type(rf) is str and lf == rf and lr == rr and lcn == rcn:
        return False
    # Shift-invariant comparison on the relative (R1C1-like) form.
    a = formula_rel(lf, lr, lcn)
    b = formula_rel(rf, rr, rcn)
    if a == b:
        return False
    return opts.norm_text(a) != opts.norm_text(b)


def _display(cell: CellData, st: _StyleTable):
    if cell.t == "z":
        return ""
    if cell.t in ("s", "e"):
        return cell.value
    st.get(cell.style)
    return format_value(cell.value, st.nf[cell.style])


def diff_sheet(L: SheetModel | None, R: SheetModel | None, opts: DiffOptions,
               budget: list[int] | None = None) -> dict:
    """Diff one sheet pair.  ``budget`` is a one-item list holding the number
    of output cells still allowed; it is decremented."""
    empty = SheetModel(name="")
    Lm, Rm = L or empty, R or empty
    sheet_notes: list[dict] = []
    _harmonise_truncation(L, R, sheet_notes)

    if L is not None and L is R:  # same file on both sides
        colpairs = [(i, i) for i in range(Lm.ncols)]
        rowpairs = [(i, i) for i in range(Lm.nrows)]
    elif L is not None and R is not None:
        lvals, rvals = _sorted_values(Lm), _sorted_values(Rm)
        colpairs = align_columns(Lm, Rm, lvals, rvals)
        lcols = [i + 1 for i, j in colpairs if i is not None and j is not None]
        rcols = [j + 1 for i, j in colpairs if i is not None and j is not None]
        rowpairs = align_rows(Lm, Rm, lcols, rcols, lvals, rvals)
        del lvals, rvals
    else:
        colpairs = [(i, None) for i in range(Lm.ncols)] + [(None, j) for j in range(Rm.ncols)]
        rowpairs = [(i, None) for i in range(Lm.nrows)] + [(None, j) for j in range(Rm.nrows)]

    lrow = [0] * (Lm.nrows + 1)
    rrow = [0] * (Rm.nrows + 1)
    for a, (i, j) in enumerate(rowpairs):
        if i is not None:
            lrow[i + 1] = a
        if j is not None:
            rrow[j + 1] = a
    lcol = [0] * (Lm.ncols + 1)
    rcol = [0] * (Rm.ncols + 1)
    for a, (i, j) in enumerate(colpairs):
        if i is not None:
            lcol[i + 1] = a
        if j is not None:
            rcol[j + 1] = a
    row_paired = [i is not None and j is not None for i, j in rowpairs]
    col_paired = [i is not None and j is not None for i, j in colpairs]
    nac = max(len(colpairs), 1)

    # Aligned keys: ar * nac + ac, merged from both sides in sorted order.
    lent = sorted(
        (lrow[k >> COL_BITS] * nac + lcol[k & COL_MASK], k)
        for k in Lm.cells if (k >> COL_BITS) <= Lm.nrows
    )
    rent = sorted(
        (rrow[k >> COL_BITS] * nac + rcol[k & COL_MASK], k)
        for k in Rm.cells if (k >> COL_BITS) <= Rm.nrows
    )
    n_union = _union_size(lent, rent)
    full = True
    if budget is not None:
        if n_union > budget[0]:
            full = False
            sheet_notes.append({
                "prop": "truncated",
                "l": f"单元格过多（{n_union}），只列出有差异的单元格",
                "r": f"单元格过多（{n_union}），只列出有差异的单元格",
            })
        else:
            budget[0] -= n_union

    st = _StyleTable()
    side = _Side(st)
    style_cache: dict = {}
    cells_out = []
    hard = budget if budget is not None and len(budget) > 1 else None
    capped = False
    row_mod = [False] * len(rowpairs)
    col_mod = [False] * len(colpairs)
    n_value = n_format = 0
    cmp_fmt = opts.compare_formatting
    cmp_f = opts.compare_formulas and not opts.prop_ignored("formula")
    cmp_v = not opts.prop_ignored("value")
    lcells, rcells = Lm.cells, Rm.cells
    li = ri = 0
    nl, nr = len(lent), len(rent)
    while li < nl or ri < nr:
        if ri >= nr or (li < nl and lent[li][0] < rent[ri][0]):
            ak, lk = lent[li]
            rk = None
            li += 1
        elif li >= nl or rent[ri][0] < lent[li][0]:
            ak, rk = rent[ri]
            lk = None
            ri += 1
        else:
            ak, lk = lent[li]
            rk = rent[ri][1]
            li += 1
            ri += 1
        ar, ac = divmod(ak, nac)
        lc = lcells[lk] if lk is not None else None
        rc = rcells[rk] if rk is not None else None
        changes = _NO_CHANGES
        if lc is None:
            d = "added"
        elif rc is None:
            d = "removed"
        else:
            lr, lcn = lk >> COL_BITS, lk & COL_MASK
            rr, rcn = rk >> COL_BITS, rk & COL_MASK
            vchg = cmp_v and lc.kv != rc.kv
            fchg = cmp_f and _formula_differs(lc, rc, lr, lcn, rr, rcn, opts)
            schg = cmp_fmt and lc.style != rc.style
            if not (vchg or fchg or schg):
                d = "same"
            else:
                changes = []
                if vchg:
                    lv, rv = _display(lc, st), _display(rc, st)
                    if lv == rv:
                        lv, rv = raw_json(lc.value), raw_json(rc.value)
                    changes.append({"prop": "value", "l": lv, "r": rv})
                if fchg:
                    changes.append({"prop": "formula", "l": formula_text(lc.formula, lr, lcn),
                                    "r": formula_text(rc.formula, rr, rcn)})
                fmt = False
                if schg:
                    sc = _style_changes(lc.style, rc.style, opts, style_cache)
                    if sc:
                        changes.extend(sc)
                        fmt = True
                vv = vchg or fchg
                d = ("both" if fmt else "value") if vv else ("format" if fmt else "same")
                if d == "same":
                    changes = _NO_CHANGES
        if d != "same" and row_paired[ar] and col_paired[ac]:
            row_mod[ar] = col_mod[ac] = True
            if d == "format":
                n_format += 1
            else:
                n_value += 1
        if not full and d == "same":
            continue
        if hard is not None:
            if hard[1] <= 0:
                if not capped:
                    capped = True
                    msg = f"差异单元格过多，超过 {MAX_EMIT_CELLS} 个之后不再列出（统计仍完整）"
                    sheet_notes.append({"prop": "truncated", "l": msg, "r": msg})
                continue
            hard[1] -= 1
        ls = side(lc, lk >> COL_BITS, lk & COL_MASK) if lc is not None else None
        if rc is None:
            rs = None
        elif lc is rc or (d == "same" and lk == rk and lc.style == rc.style
                          and type(lc.value) is type(rc.value) and lc.value == rc.value
                          and lc.formula == rc.formula):
            rs = ls  # identical content: share the object (serialises the same)
        else:
            rs = side(rc, rk >> COL_BITS, rk & COL_MASK)
        cells_out.append({"ar": ar, "ac": ac, "l": ls, "r": rs, "d": d, "changes": changes})
    del lent, rent

    rows_out = []
    for a, (i, j) in enumerate(rowpairs):
        l = None if i is None else i + 1
        r = None if j is None else j + 1
        status = "added" if l is None else "removed" if r is None else (
            "modified" if row_mod[a] else "same")
        rows_out.append({
            "l": l, "r": r,
            "hl": _w(Lm.height(l)) if l else None,
            "hr": _w(Rm.height(r)) if r else None,
            "hidden_l": l in Lm.row_hidden if l else False,
            "hidden_r": r in Rm.row_hidden if r else False,
            "status": status,
        })
        if l and l in Lm.row_fmt:
            rows_out[-1]["sl"] = st.get(Lm.row_fmt[l])
        if r and r in Rm.row_fmt:
            rows_out[-1]["sr"] = st.get(Rm.row_fmt[r])
    cols_out = []
    for a, (i, j) in enumerate(colpairs):
        l = None if i is None else i + 1
        r = None if j is None else j + 1
        status = "added" if l is None else "removed" if r is None else (
            "modified" if col_mod[a] else "same")
        cols_out.append({
            "l": l, "r": r,
            "wl": _w(Lm.width(l)) if l else None,
            "wr": _w(Rm.width(r)) if r else None,
            "hidden_l": l in Lm.col_hidden if l else False,
            "hidden_r": r in Rm.col_hidden if r else False,
            "status": status,
        })
        if l and l in Lm.col_fmt:
            cols_out[-1]["sl"] = st.get(Lm.col_fmt[l])
        if r and r in Rm.col_fmt:
            cols_out[-1]["sr"] = st.get(Rm.col_fmt[r])

    merges_l = [[lrow[r1], lcol[c1], lrow[r2], lcol[c2]] for r1, c1, r2, c2 in Lm.merges
                if r2 <= Lm.nrows and c2 <= Lm.ncols]
    merges_r = [[rrow[r1], rcol[c1], rrow[r2], rcol[c2]] for r1, c1, r2, c2 in Rm.merges
                if r2 <= Rm.nrows and c2 <= Rm.ncols]

    sheet_changes = (
        _sheet_changes(L, R, rowpairs, colpairs, merges_l, merges_r, opts)
        if L is not None and R is not None else []
    )
    sheet_changes.extend(sheet_notes)

    summary = {
        "value": n_value,
        "format": n_format,
        "added_rows": sum(1 for i, j in rowpairs if i is None),
        "removed_rows": sum(1 for i, j in rowpairs if j is None),
        "added_cols": sum(1 for i, j in colpairs if i is None),
        "removed_cols": sum(1 for i, j in colpairs if j is None),
        "sheet_changes": sum(1 for c in sheet_changes if c["prop"] != "truncated"),
    }
    if L is None:
        status = "added"
    elif R is None:
        status = "removed"
    else:
        status = "modified" if any(summary.values()) else "same"

    return {
        "name_l": L.name if L is not None else None,
        "name_r": R.name if R is not None else None,
        "status": status,
        "summary": summary,
        "rows": rows_out,
        "cols": cols_out,
        "styles": st.styles,
        "cells": cells_out,
        "merges_l": merges_l,
        "merges_r": merges_r,
        "sheet_changes": sheet_changes,
        "freeze_l": list(Lm.freeze_rc),
        "freeze_r": list(Rm.freeze_rc),
        "mdw_l": Lm.mdw if L is not None else None,
        "mdw_r": Rm.mdw if R is not None else None,
        "dw_l": _w(Lm.default_wd) if L is not None else None,
        "dw_r": _w(Rm.default_wd) if R is not None else None,
    }


def _union_size(a: list, b: list) -> int:
    i = j = n = 0
    la, lb = len(a), len(b)
    while i < la and j < lb:
        x, y = a[i][0], b[j][0]
        if x == y:
            i += 1
            j += 1
        elif x < y:
            i += 1
        else:
            j += 1
        n += 1
    return n + (la - i) + (lb - j)


def _harmonise_truncation(L: SheetModel | None, R: SheetModel | None, notes: list) -> None:
    """Apply the same read limits to both sides so they do not show up as diffs."""
    sides = [s for s in (L, R) if s is not None]
    if any(s.style_only_dropped for s in sides):
        for s in sides:
            if not s.style_only_dropped:
                for k in [k for k, v in s.cells.items() if v.t == "z" and v.formula is None]:
                    del s.cells[k]
                s.style_only_dropped = True
                recompute_extent(s)
        notes.append({
            "prop": "truncated",
            "l": f"带格式的空白单元格过多（上限 {MAX_STYLE_ONLY_CELLS}），其格式未加载、未比较",
            "r": f"带格式的空白单元格过多（上限 {MAX_STYLE_ONLY_CELLS}），其格式未加载、未比较",
        })
    cut = [s.truncated_at for s in sides if s.truncated_at is not None]
    if cut:
        limit = min(cut)
        lt = L is not None and L.truncated_at is not None
        rt = R is not None and R.truncated_at is not None
        for s in sides:
            if s.nrows > limit:
                for k in [k for k in s.cells if (k >> COL_BITS) > limit]:
                    del s.cells[k]
                s.merges = [m for m in s.merges if m[2] <= limit]
                s.truncated_at = limit if s.truncated_at is None else s.truncated_at
                recompute_extent(s)
        notes.append({
            "prop": "truncated",
            "l": f"工作表过大，只读取了前 {limit} 行" if lt else None,
            "r": f"工作表过大，只读取了前 {limit} 行" if rt else None,
        })


def _w(x: float) -> float:
    return round(float(x), 2)


def _range_str(r1: int, c1: int, r2: int, c2: int) -> str:
    a = f"{get_column_letter(c1)}{r1}"
    return a if (r1, c1) == (r2, c2) else f"{a}:{get_column_letter(c2)}{r2}"


def _list_change(lv: list[str], rv: list[str]) -> tuple | None:
    if lv == rv:
        return None
    rs, ls = set(rv), set(lv)
    lonly = [x for x in lv if x not in rs]
    ronly = [x for x in rv if x not in ls]
    if not lonly and not ronly:  # same set, different order/duplicates
        lonly, ronly = lv, rv
    return "\n".join(lonly) or None, "\n".join(ronly) or None


def _sheet_changes(L: SheetModel, R: SheetModel, rowpairs, colpairs, merges_l, merges_r,
                   opts: DiffOptions) -> list[dict]:
    out: list[dict] = []

    def add(prop: str, lv, rv) -> None:
        if lv == rv or opts.prop_ignored(prop):
            return
        if not opts.compare_formatting and prop.split(".")[0] in _FORMAT_SHEET_PROPS:
            return
        out.append({"prop": prop, "l": lv, "r": rv})

    add("name", L.name, R.name)
    add("visibility", L.state, R.state)
    add("tab_color", L.tab_color, R.tab_color)
    add("freeze_panes", L.freeze, R.freeze)

    # Merged ranges, compared in aligned coordinates so inserted rows do not
    # make every merge below them look different.
    lset = {tuple(m) for m in merges_l}
    rset = {tuple(m) for m in merges_r}
    if lset != rset:
        lm = [m for m in L.merges if m[2] <= L.nrows and m[3] <= L.ncols]
        rm = [m for m in R.merges if m[2] <= R.nrows and m[3] <= R.ncols]
        lonly = [_range_str(*m) for m, a in zip(lm, merges_l) if tuple(a) not in rset]
        ronly = [_range_str(*m) for m, a in zip(rm, merges_r) if tuple(a) not in lset]
        add("merge", ", ".join(lonly) or None, ", ".join(ronly) or None)

    for prop, lv, rv in (("conditional_formatting", L.cf, R.cf), ("data_validation", L.dv, R.dv)):
        ch = _list_change(lv, rv)
        if ch is not None:
            add(prop, ch[0], ch[1])

    for i, j in colpairs:
        if i is None or j is None:
            continue
        letter = get_column_letter(j + 1)
        wl, wr = _w(L.width(i + 1)), _w(R.width(j + 1))
        if abs(wl - wr) > 0.01:
            add(f"col_width.{letter}", wl, wr)
        add(f"col_hidden.{letter}", (i + 1) in L.col_hidden, (j + 1) in R.col_hidden)
    for i, j in rowpairs:
        if i is None or j is None:
            continue
        hl, hr = _w(L.height(i + 1)), _w(R.height(j + 1))
        if abs(hl - hr) > 0.01:
            add(f"row_height.{j + 1}", hl, hr)
        add(f"row_hidden.{j + 1}", (i + 1) in L.row_hidden, (j + 1) in R.row_hidden)
    return out


# ---------------------------------------------------------------- workbook
class _Loader:
    """Loads sheets on demand; the same file on both sides is parsed once."""

    def __init__(self, wbm: WorkbookModel, opts: DiffOptions):
        self.wbm = wbm
        self.opts = opts
        self.cache: dict[int, SheetModel] = {}

    def get(self, i: int) -> SheetModel:
        sm = self.cache.get(i)
        if sm is None:
            sm = self.wbm.load(i)
            _fill_kvals(sm, self.opts)
        return sm


def _sheet_counter(sm: SheetModel) -> Counter:
    return Counter(c.kv for c in sm.cells.values() if c.kv is not None)


def pair_sheets(lnames: list[str], rnames: list[str],
                lcount: Callable[[int], Counter] | None = None,
                rcount: Callable[[int], Counter] | None = None) -> list[Pair]:
    rname = {s: j for j, s in enumerate(rnames)}
    match: dict[int, int] = {}  # right index -> left index
    for i, s in enumerate(lnames):
        j = rname.get(s)
        if j is not None:
            match[j] = i
    lfree = [i for i in range(len(lnames)) if i not in match.values()]
    rfree = [j for j in range(len(rnames)) if j not in match]
    if lfree and rfree and lcount and rcount:
        lc = {i: lcount(i) for i in lfree}
        rc = {j: rcount(j) for j in rfree}
        cand = sorted(
            ((_sheet_pair_score(lc[i], rc[j]), i, j) for i in lfree for j in rfree),
            key=lambda x: (-x[0], x[1], x[2]),
        )
        used_l: set[int] = set()
        for s, i, j in cand:
            if s < SHEET_THRESHOLD:
                break
            if i in used_l or j in match:
                continue
            if not lc[i] and not rc[j]:  # two empty sheets: nothing to go on
                continue
            match[j] = i
            used_l.add(i)

    out: list[Pair] = [(match.get(j), j) for j in range(len(rnames))]
    matched_l = set(match.values())
    for i in range(len(lnames)):
        if i in matched_l:
            continue
        pos = 0
        for k, (li, _) in enumerate(out):
            if li is not None and li < i:
                pos = k + 1
        out.insert(pos, (i, None))
    return out


_SUMMARY_KEYS = ("value", "format", "added_rows", "removed_rows", "added_cols",
                 "removed_cols", "sheet_changes")


def _same_file(a: str, b: str) -> bool:
    try:
        if os.path.samefile(a, b):
            return True
        if os.path.getsize(a) != os.path.getsize(b):
            return False
        return file_digest(a) == file_digest(b)
    except OSError:
        return False


def diff_workbooks(left_path: str, right_path: str, options: DiffOptions | None = None) -> dict:
    opts = options or DiffOptions()
    left_path, right_path = str(left_path), str(right_path)
    lw = WorkbookModel(left_path)
    same = _same_file(left_path, right_path)
    rw = lw if same else WorkbookModel(right_path)
    try:
        ll, rl = _Loader(lw, opts), _Loader(rw, opts)
        if same:
            rl = ll

        def counter(loader):
            # A bounded sample is enough to recognise a renamed sheet and
            # avoids parsing every big sheet twice.
            def f(i):
                sm = loader.wbm.load(i, max_cells=PAIR_SAMPLE_CELLS)
                _fill_kvals(sm, opts)
                return _sheet_counter(sm)
            return f

        pairs = pair_sheets(lw.sheet_names, rw.sheet_names, counter(ll), counter(rl))
        budget = [MAX_OUTPUT_CELLS, MAX_EMIT_CELLS]
        sheets = []
        for i, j in pairs:
            L = ll.get(i) if i is not None else None
            if j is None:
                R = None
            elif same and i == j:
                R = L
            else:
                R = rl.get(j)
            sheets.append(diff_sheet(L, R, opts, budget))
            del L, R
    finally:
        lw.close()
        if rw is not lw:
            rw.close()
    summary: dict[str, int] = {"sheets": len(sheets)}
    for k in _SUMMARY_KEYS:
        summary[k] = sum(s["summary"][k] for s in sheets)
    return {"kind": "excel", "summary": summary, "sheets": sheets}
