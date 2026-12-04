"""Word document diff: block alignment, character-level text diff and
run/paragraph formatting comparison.  Output follows docs/CONTRACT.md
("Word 结果")."""

from __future__ import annotations

import unicodedata
from difflib import SequenceMatcher

from ..core.align import align, text_similarity
from ..core.options import DiffOptions
from .ooxml import Paragraph, Table, read_document

PART_LABELS = {"body": "正文", "header": "页眉", "footer": "页脚"}

BOOL_PROPS = {
    "font.bold", "font.italic", "font.strike", "font.dstrike", "font.caps",
    "font.smallCaps", "font.hidden", "para.keepNext", "para.pageBreakBefore",
}

THRESHOLD = 0.5


def diff_documents(left_path: str, right_path: str, options: DiffOptions | None = None) -> dict:
    options = options or DiffOptions()
    ldoc = read_document(str(left_path))
    rdoc = read_document(str(right_path))
    ctx = _Ctx(options)
    parts = []
    summary = {"blocks": 0, "modified": 0, "added": 0, "removed": 0, "format": 0}
    for part in ("body", "header", "footer"):
        lb, rb = getattr(ldoc, part), getattr(rdoc, part)
        if part != "body" and not (_has_content(lb) or _has_content(rb)):
            continue
        items = ctx.align_blocks(lb, rb)
        parts.append({"part": part, "label": PART_LABELS[part], "items": items})
        for it in items:
            summary["blocks"] += 1
            st = it["status"]
            if st == "modified":
                summary["format" if it.get("fmt_only") else "modified"] += 1
            elif st in ("added", "removed"):
                summary[st] += 1
    return {
        "kind": "word",
        "summary": summary,
        "rstyles": ctx.rstyles.items,
        "pstyles": ctx.pstyles.items,
        "parts": parts,
    }


def _has_content(blocks: list) -> bool:
    for b in blocks:
        if isinstance(b, Paragraph):
            if b.text.strip() or b.label:
                return True
        else:
            return True
    return False


def _is_empty(b) -> bool:
    return isinstance(b, Paragraph) and not b.label and not b.text.strip()


class _Interner:
    def __init__(self):
        self.items: list[dict] = []
        self.index: dict[tuple, int] = {}

    def get(self, key: tuple) -> int:
        i = self.index.get(key)
        if i is None:
            i = self.index[key] = len(self.items)
            self.items.append(dict(key))
        return i


# --------------------------------------------------------------------------
# tokenisation


def _is_cjk(ch: str) -> bool:
    o = ord(ch)
    if o < 0x2E80:
        return False
    return unicodedata.east_asian_width(ch) in ("W", "F") or 0x3000 <= o <= 0x9FFF


def _cls(ch: str) -> str:
    if ch.isspace():
        return "s"
    if _is_cjk(ch):
        return "c"  # one token per char
    if ch.isalnum() or ch == "_":
        return "w"
    return "p"  # punctuation: one token per char


class _Atom:
    __slots__ = ("t", "rs", "obj", "key")

    def __init__(self, t, rs, obj=None, key=None):
        self.t, self.rs, self.obj, self.key = t, rs, obj, key


def _atoms(p: Paragraph) -> list[_Atom]:
    out: list[_Atom] = []
    for pc in p.pieces:
        if pc.obj:
            out.append(_Atom(pc.t, pc.rs, pc.obj, pc.key))
        else:
            out.extend(_Atom(ch, pc.rs) for ch in pc.t)
    return out


def _tokens(atoms: list[_Atom]) -> list[tuple[int, int]]:
    toks: list[tuple[int, int]] = []
    i, n = 0, len(atoms)
    while i < n:
        a = atoms[i]
        if a.obj:
            toks.append((i, i + 1))
            i += 1
            continue
        c = _cls(a.t)
        j = i + 1
        if c in ("w", "s"):
            while j < n and not atoms[j].obj and _cls(atoms[j].t) == c:
                j += 1
        toks.append((i, j))
        i = j
    return toks


# --------------------------------------------------------------------------


class _Ctx:
    def __init__(self, opts: DiffOptions):
        self.opts = opts
        self.fmt = opts.compare_formatting
        self.rstyles = _Interner()
        self.pstyles = _Interner()
        self._sdiff: dict = {}

    # -- generic helpers ---------------------------------------------------------
    def changes(self, a: dict, b: dict, prefix_filter=None) -> list[dict]:
        if not self.fmt:
            return []
        out = []
        for k in sorted(set(a) | set(b)):
            if prefix_filter and not k.startswith(prefix_filter):
                continue
            va, vb = a.get(k), b.get(k)
            if k in BOOL_PROPS:
                va, vb = bool(va), bool(vb)
            if va != vb and not self.opts.prop_ignored(k):
                out.append({"prop": k, "l": va, "r": vb})
        return out

    def style_diff(self, ra: tuple, rb: tuple) -> list[dict]:
        if ra == rb:
            return []
        key = (ra, rb)
        c = self._sdiff.get(key)
        if c is None:
            c = self._sdiff[key] = self.changes(dict(ra), dict(rb))
        return c

    def pkey(self, p: Paragraph) -> tuple:
        return ("p", self.opts.norm_text(p.text), p.objkeys())

    def tkey(self, t: Table) -> tuple:
        return ("t", tuple(self.rowkey(r) for r in t.rows))

    def rowkey(self, row) -> tuple:
        return tuple(tuple(self.bkey(b) for b in c.blocks) for c in row.cells)

    def bkey(self, b) -> tuple:
        return self.pkey(b) if isinstance(b, Paragraph) else self.tkey(b)

    def btext(self, b) -> str:
        if isinstance(b, Paragraph):
            return self.opts.norm_text(b.text)
        return "\n".join(self.rowtext(r) for r in b.rows)

    def rowtext(self, row) -> str:
        return " | ".join("\n".join(self.btext(b) for b in c.blocks) for c in row.cells)

    def bsim(self, a, b) -> float:
        if isinstance(a, Paragraph) != isinstance(b, Paragraph):
            return 0.0
        return text_similarity(self.btext(a), self.btext(b))

    # -- blocks -------------------------------------------------------------------
    def align_blocks(self, lb: list, rb: list, cell: bool = False) -> list[dict]:
        if cell and len(lb) == len(rb) == 1 and isinstance(lb[0], Paragraph) == isinstance(rb[0], Paragraph):
            # a single-paragraph cell is always compared with its counterpart
            pairs = [(0, 0)]
        else:
            pairs = self.block_pairs(lb, rb)
        out = []
        for i, j in pairs:
            a = lb[i] if i is not None else None
            b = rb[j] if j is not None else None
            if a is not None and b is not None:
                if isinstance(a, Paragraph):
                    out.append(self.diff_para(a, b))
                else:
                    out.append(self.diff_table(a, b))
            elif a is not None:
                out.append(self.single(a, "l"))
            else:
                out.append(self.single(b, "r"))
        return out

    def block_pairs(self, lb: list, rb: list) -> list:
        """Align blocks, anchoring only on non-empty blocks.

        Empty paragraphs are "junk" for alignment: matching them exactly
        would anchor the diff on meaningless items and split edited tables /
        paragraphs into removed + added.  They are aligned first without
        them, then the empty paragraphs are slotted back in positionally.
        """
        ls = [i for i, b in enumerate(lb) if not _is_empty(b)]
        rs = [j for j, b in enumerate(rb) if not _is_empty(b)]
        if len(ls) == len(lb) and len(rs) == len(rb):
            return align(lb, rb, key=self.bkey, similarity=self.bsim, threshold=THRESHOLD)
        sig = align([lb[i] for i in ls], [rb[j] for j in rs], key=self.bkey,
                    similarity=self.bsim, threshold=THRESHOLD)
        out: list = []
        pl = pr = 0

        def flush(to_l: int, to_r: int, hard_l: bool = True, hard_r: bool = True) -> None:
            # pair empty paragraphs [pl, to_l) with [pr, to_r); leftovers are
            # emitted only on a side whose bound is a real anchor
            nonlocal pl, pr
            el, er = list(range(pl, to_l)), list(range(pr, to_r))
            k = min(len(el), len(er))
            out.extend(zip(el[:k], er[:k]))
            pl, pr = pl + k, pr + k
            if hard_l:
                out.extend((i, None) for i in el[k:])
                pl = to_l
            if hard_r:
                out.extend((None, j) for j in er[k:])
                pr = to_r

        def run_end(seq: list, start: int) -> int:
            k = start
            while k < len(seq) and _is_empty(seq[k]):
                k += 1
            return k

        for si, sj in sig:
            fi = ls[si] if si is not None else None
            fj = rs[sj] if sj is not None else None
            flush(fi if fi is not None else run_end(lb, pl),
                  fj if fj is not None else run_end(rb, pr),
                  fi is not None, fj is not None)
            out.append((fi, fj))
            if fi is not None:
                pl = fi + 1
            if fj is not None:
                pr = fj + 1
        flush(len(lb), len(rb))
        return out

    def single(self, blk, side: str) -> dict:
        status = "removed" if side == "l" else "added"
        if isinstance(blk, Paragraph):
            d = "del" if side == "l" else "ins"
            atoms = _atoms(blk)
            info = self.side_info(blk, atoms, [(d, None)] * len(atoms), side)
            return {
                "kind": "p", "status": status, "fmt_only": False,
                "l": info if side == "l" else None,
                "r": info if side == "r" else None,
                "changes": [],
            }
        rows = []
        for row in blk.rows:
            cells = []
            for c in row.cells:
                cells.append({
                    "l": dict(c.props) if side == "l" else None,
                    "r": dict(c.props) if side == "r" else None,
                    "items": [self.single(b, side) for b in c.blocks],
                })
            rows.append({"status": status, "cells": cells})
        return {"kind": "tbl", "status": status, "fmt_only": False, "rows": rows, "changes": []}

    # -- paragraphs ---------------------------------------------------------------
    def side_info(self, p: Paragraph, atoms: list[_Atom], marks: list, side: str) -> dict:
        segs: list[dict] = []
        last_key = None
        for a, (d, c) in zip(atoms, marks):
            s = self.rstyles.get(a.rs)
            if a.obj:
                seg = {"t": a.t, "s": s, "d": d, "obj": a.obj}
                if a.obj == "image" and a.key:
                    seg["hash"] = a.key
                if c:
                    seg["c"] = c
                segs.append(seg)
                last_key = None
                continue
            key = (s, d, id(c) if c else None)
            if key == last_key:
                segs[-1]["t"] += a.t
            else:
                seg = {"t": a.t, "s": s, "d": d}
                if c:
                    seg["c"] = c
                segs.append(seg)
                last_key = key
        return {"ps": self.pstyles.get(p.ps), "label": p.label, "segs": segs}

    def tokkey(self, atoms: list[_Atom], tok: tuple[int, int]) -> str:
        a = atoms[tok[0]]
        opts = self.opts
        if a.obj:
            if opts.ignore_whitespace and a.obj in ("tab", "break"):
                return " "
            return a.key or a.obj
        t = "".join(x.t for x in atoms[tok[0]:tok[1]])
        if t.isspace() and opts.ignore_whitespace:
            return " "
        return t.casefold() if opts.ignore_case else t

    def _is_ws_tok(self, atoms, tok) -> bool:
        a = atoms[tok[0]]
        if a.obj:
            return a.obj in ("tab", "break")
        return a.t.isspace()

    def diff_para(self, a: Paragraph, b: Paragraph) -> dict:
        la, ra = _atoms(a), _atoms(b)
        lt, rt = _tokens(la), _tokens(ra)
        lk = [self.tokkey(la, t) for t in lt]
        rk = [self.tokkey(ra, t) for t in rt]
        lm: list = [None] * len(la)
        rm: list = [None] * len(ra)
        text_changed = False
        fmt_changed = False
        sm = SequenceMatcher(None, lk, rk, autojunk=False)
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                for ti, tj in zip(range(i1, i2), range(j1, j2)):
                    (ls, le), (rs, re_) = lt[ti], rt[tj]
                    if le - ls == re_ - rs:
                        for x, y in zip(range(ls, le), range(rs, re_)):
                            c = self.style_diff(la[x].rs, ra[y].rs)
                            mk = ("fmt", c) if c else ("eq", None)
                            fmt_changed |= bool(c)
                            lm[x] = rm[y] = mk
                    else:  # equal under normalisation but different length
                        c = self.style_diff(la[ls].rs, ra[rs].rs)
                        mk = ("fmt", c) if c else ("eq", None)
                        fmt_changed |= bool(c)
                        for x in range(ls, le):
                            lm[x] = mk
                        for y in range(rs, re_):
                            rm[y] = mk
                continue
            ws_only = self.opts.ignore_whitespace and all(
                self._is_ws_tok(la, lt[t]) for t in range(i1, i2)
            ) and all(self._is_ws_tok(ra, rt[t]) for t in range(j1, j2))
            if not ws_only:
                text_changed = True
            for t in range(i1, i2):
                for x in range(*lt[t]):
                    lm[x] = ("eq", None) if ws_only else ("del", None)
            for t in range(j1, j2):
                for y in range(*rt[t]):
                    rm[y] = ("eq", None) if ws_only else ("ins", None)

        pa, pb = dict(a.ps), dict(b.ps)
        changes = self.changes(pa, pb)
        if self.fmt and a.numdesc != b.numdesc and not self.opts.prop_ignored("para.numbering"):
            changes.append({"prop": "para.numbering", "l": a.numdesc, "r": b.numdesc})
        if text_changed:
            status, fmt_only = "modified", False
        elif fmt_changed or changes:
            status, fmt_only = "modified", True
        else:
            status, fmt_only = "same", False
        return {
            "kind": "p", "status": status, "fmt_only": fmt_only,
            "l": self.side_info(a, la, lm, "l"),
            "r": self.side_info(b, ra, rm, "r"),
            "changes": changes,
        }

    # -- tables -------------------------------------------------------------------
    def diff_table(self, a: Table, b: Table) -> dict:
        changes = self.changes(a.props, b.props)
        pairs = align(a.rows, b.rows, key=self.rowkey,
                      similarity=lambda x, y: text_similarity(self.rowtext(x), self.rowtext(y)),
                      threshold=THRESHOLD)
        rows = []
        text_changed = False
        fmt_changed = bool(changes)
        for ar, (i, j) in enumerate(pairs):
            if i is None or j is None:
                side = "l" if j is None else "r"
                row = a.rows[i] if j is None else b.rows[j]
                status = "removed" if side == "l" else "added"
                rows.append({"status": status, "cells": [
                    {"l": dict(c.props) if side == "l" else None,
                     "r": dict(c.props) if side == "r" else None,
                     "items": [self.single(blk, side) for blk in c.blocks]}
                    for c in row.cells]})
                text_changed = True
                continue
            lrow, rrow = a.rows[i], b.rows[j]
            cells = []
            row_text = row_fmt = False
            for ci in range(max(len(lrow.cells), len(rrow.cells))):
                lc = lrow.cells[ci] if ci < len(lrow.cells) else None
                rc = rrow.cells[ci] if ci < len(rrow.cells) else None
                if lc is not None and rc is not None:
                    items = self.align_blocks(lc.blocks, rc.blocks, cell=True)
                    for ch in self.changes(lc.props, rc.props):
                        changes.append({"prop": "cell." + ch["prop"], "l": ch["l"],
                                        "r": ch["r"], "row": ar, "col": ci})
                        row_fmt = True
                elif lc is not None:
                    items = [self.single(blk, "l") for blk in lc.blocks]
                    row_text = True
                else:
                    items = [self.single(blk, "r") for blk in rc.blocks]
                    row_text = True
                for it in items:
                    if it["status"] in ("added", "removed"):
                        row_text = True
                    elif it["status"] == "modified":
                        if it.get("fmt_only"):
                            row_fmt = True
                        else:
                            row_text = True
                cells.append({
                    "l": dict(lc.props) if lc is not None else None,
                    "r": dict(rc.props) if rc is not None else None,
                    "items": items,
                })
            text_changed |= row_text
            fmt_changed |= row_fmt
            rows.append({"status": "modified" if (row_text or row_fmt) else "same",
                         "cells": cells})
        if text_changed:
            status, fmt_only = "modified", False
        elif fmt_changed:
            status, fmt_only = "modified", True
        else:
            status, fmt_only = "same", False
        return {"kind": "tbl", "status": status, "fmt_only": fmt_only, "rows": rows,
                "changes": changes}
