"""Read a .docx into a plain model with *effective* formatting.

Standard library only (zipfile + ElementTree).  The model is deliberately
simple so the diff stage does not need to know anything about OOXML:

* :class:`Paragraph` – ``pieces`` (text runs / objects with their effective
  run style), ``pstyle`` (effective paragraph properties), list ``label``.
* :class:`Table` – table properties and rows of cells, each cell holding a
  list of blocks (paragraphs / nested tables).

Tracked changes are viewed as accepted (``w:ins`` kept, ``w:del`` dropped).
Field codes are skipped; their displayed result text is kept.
"""

from __future__ import annotations

import hashlib
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field

from .numbering import Numbering, NumberingState

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
V = "{urn:schemas-microsoft-com:vml}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
PR = "{http://schemas.openxmlformats.org/package/2006/relationships}"
O = "{urn:schemas-microsoft-com:office:office}"

REL_OFFICE_DOC = "officeDocument"

HIGHLIGHT = {
    "black": "#000000", "blue": "#0000FF", "cyan": "#00FFFF", "green": "#00FF00",
    "magenta": "#FF00FF", "red": "#FF0000", "yellow": "#FFFF00", "white": "#FFFFFF",
    "darkBlue": "#000080", "darkCyan": "#008080", "darkGreen": "#008000",
    "darkMagenta": "#800080", "darkRed": "#800000", "darkYellow": "#808000",
    "darkGray": "#808080", "lightGray": "#C0C0C0",
}

TOGGLES = {
    "b": "font.bold", "i": "font.italic", "strike": "font.strike", "dstrike": "font.dstrike",
    "caps": "font.caps", "smallCaps": "font.smallCaps", "vanish": "font.hidden",
}

_LANG_SCRIPT = {"ja": "Jpan", "zh-cn": "Hans", "zh-sg": "Hans", "zh-tw": "Hant",
                "zh-hk": "Hant", "zh": "Hans", "ko": "Hang"}

_BUILTIN_NAMES = {"toc": "TOC", "toa heading": "TOA Heading"}

IMAGE_TEXT = "[图片]"
SHAPE_TEXT = "[图形]"
OBJECT_TEXT = "[对象]"


# ---------------------------------------------------------------------------
# model


@dataclass
class Piece:
    t: str
    rs: tuple  # effective run style as sorted ((prop, value), ...)
    obj: str | None = None  # None (text) | "tab" | "break" | "image"
    key: str | None = None  # comparison key for objects (e.g. image hash)


@dataclass
class Paragraph:
    pieces: list[Piece]
    ps: tuple  # effective paragraph style, sorted ((prop, value), ...)
    label: str | None = None
    numdesc: str | None = None

    _text: str | None = field(default=None, repr=False)

    @property
    def text(self) -> str:
        """Plain text; objects are represented by their placeholder text."""
        if self._text is None:
            self._text = "".join(
                ("￼" if p.obj == "image" else p.t) for p in self.pieces
            )
        return self._text

    def objkeys(self) -> str:
        return "|".join(p.key or "" for p in self.pieces if p.obj == "image")


@dataclass
class Cell:
    props: dict  # span / vmerge / shading / width
    blocks: list


@dataclass
class Row:
    cells: list[Cell]


@dataclass
class Table:
    props: dict  # table.* properties
    rows: list[Row]


@dataclass
class Document:
    body: list
    header: list
    footer: list


# ---------------------------------------------------------------------------
# helpers


def _on(el: ET.Element) -> bool:
    v = el.get(W + "val")
    return v is None or v.lower() not in ("0", "false", "off", "none")


def _int(v: str | None) -> int | None:
    if v is None:
        return None
    try:
        return int(float(v))
    except ValueError:
        return None


def _color(v: str | None) -> str | None:
    if not v or v.lower() == "auto":
        return None
    v = v.strip().lstrip("#")
    if re.fullmatch(r"[0-9A-Fa-f]{6}", v):
        return "#" + v.upper()
    return None


def _num(x: float) -> float | int:
    x = round(x, 2)
    return int(x) if x == int(x) else x


def _twips_pt(v: str | None) -> float | int | None:
    n = _int(v)
    return None if n is None else _num(n / 20)


def display_name(name: str) -> str:
    low = name.lower()
    if low in _BUILTIN_NAMES:
        return _BUILTIN_NAMES[low]
    m = re.fullmatch(r"(toc) (\d)", low)
    if m:
        return f"TOC {m.group(2)}"
    if name and "a" <= name[0] <= "z":
        return name[0].upper() + name[1:]
    return name


def freeze(d: dict) -> tuple:
    return tuple(sorted(d.items()))


def _children(el: ET.Element):
    """Iterate children, resolving mc:AlternateContent (prefer Choice)."""
    for c in el:
        if c.tag == MC + "AlternateContent":
            ch = c.find(MC + "Choice")
            if ch is None:
                ch = c.find(MC + "Fallback")
            if ch is not None:
                yield from _children(ch)
        else:
            yield c


# ---------------------------------------------------------------------------
# package


class Package:
    def __init__(self, path: str):
        self.zf = zipfile.ZipFile(path)
        self.names = set(self.zf.namelist())

    def read(self, name: str) -> bytes | None:
        if name in self.names:
            return self.zf.read(name)
        return None

    def xml(self, name: str | None) -> ET.Element | None:
        if not name:
            return None
        data = self.read(name)
        return ET.fromstring(data) if data is not None else None

    def rels(self, part: str) -> dict[str, tuple[str, str, bool]]:
        """rId -> (type suffix, absolute target, external) for a part."""
        d, base = posixpath.split(part)
        root = self.xml(posixpath.join(d, "_rels", base + ".rels"))
        out = {}
        if root is None:
            return out
        for rel in root.findall(PR + "Relationship"):
            target = rel.get("Target", "")
            ext = rel.get("TargetMode") == "External"
            if not ext:
                if target.startswith("/"):
                    target = target[1:]
                else:
                    target = posixpath.normpath(posixpath.join(d, target))
            out[rel.get("Id", "")] = (rel.get("Type", "").rsplit("/", 1)[-1], target, ext)
        return out


# ---------------------------------------------------------------------------
# styles


class Styles:
    def __init__(self, root: ET.Element | None, theme: ET.Element | None):
        self.styles: dict[str, ET.Element] = {}
        self.default: dict[str, str] = {}  # type -> default style id
        self.dd_rpr: ET.Element | None = None
        self.dd_ppr: ET.Element | None = None
        self.theme_fonts: dict[str, str | None] = {}
        self._cache: dict = {}

        if root is not None:
            dd = root.find(W + "docDefaults")
            if dd is not None:
                self.dd_rpr = dd.find(f"{W}rPrDefault/{W}rPr")
                self.dd_ppr = dd.find(f"{W}pPrDefault/{W}pPr")
            for st in root.findall(W + "style"):
                sid = st.get(W + "styleId", "")
                self.styles[sid] = st
                if _on_attr(st.get(W + "default")):
                    self.default.setdefault(st.get(W + "type", "paragraph"), sid)

        script = None
        if self.dd_rpr is not None:
            lang = self.dd_rpr.find(W + "lang")
            if lang is not None and lang.get(W + "eastAsia"):
                ea = lang.get(W + "eastAsia").lower()
                script = _LANG_SCRIPT.get(ea) or _LANG_SCRIPT.get(ea.split("-")[0])
        if theme is not None:
            fs = theme.find(f"{A}themeElements/{A}fontScheme")
            if fs is not None:
                for kind in ("major", "minor"):
                    f = fs.find(f"{A}{kind}Font")
                    if f is None:
                        continue
                    lat = f.find(A + "latin")
                    ea = f.find(A + "ea")
                    lat_v = lat.get("typeface") if lat is not None else None
                    ea_v = ea.get("typeface") if ea is not None else None
                    if not ea_v and script:
                        for sf in f.findall(A + "font"):
                            if sf.get("script") == script:
                                ea_v = sf.get("typeface")
                    self.theme_fonts[kind + "Ascii"] = lat_v or None
                    self.theme_fonts[kind + "HAnsi"] = lat_v or None
                    self.theme_fonts[kind + "EastAsia"] = ea_v or None

    # -- style chains ------------------------------------------------------
    def chain(self, sid: str | None) -> list[ET.Element]:
        out: list[ET.Element] = []
        seen = set()
        while sid and sid in self.styles and sid not in seen:
            seen.add(sid)
            st = self.styles[sid]
            out.append(st)
            b = st.find(W + "basedOn")
            sid = b.get(W + "val") if b is not None else None
        out.reverse()
        return out

    def name(self, sid: str | None) -> str | None:
        st = self.styles.get(sid or "")
        if st is None:
            return None
        n = st.find(W + "name")
        return display_name(n.get(W + "val", sid)) if n is not None else sid

    def para_style_id(self, sid: str | None) -> str | None:
        if sid and sid in self.styles:
            return sid
        return self.default.get("paragraph")

    # -- rPr -----------------------------------------------------------------
    def parse_rpr(self, el: ET.Element | None) -> dict:
        d: dict = {}
        if el is None:
            return d
        for c in el:
            tag = c.tag[len(W):] if c.tag.startswith(W) else None
            if tag is None:
                continue
            if tag == "rFonts":
                for attr, prop in (("ascii", "font.ascii"), ("eastAsia", "font.eastAsia")):
                    th = c.get(W + attr + "Theme")
                    v = self.theme_fonts.get(th) if th else None
                    if v is None:
                        v = c.get(W + attr)
                    if v is not None or th:
                        d[prop] = v
            elif tag == "sz":
                n = _int(c.get(W + "val"))
                if n is not None:
                    d["font.size"] = _num(n / 2)
            elif tag in TOGGLES:
                d[TOGGLES[tag]] = _on(c)
            elif tag == "u":
                v = c.get(W + "val", "single")
                d["font.underline"] = None if v == "none" else v
            elif tag == "color":
                d["font.color"] = _color(c.get(W + "val"))
            elif tag == "highlight":
                d["font.highlight"] = HIGHLIGHT.get(c.get(W + "val", ""))
            elif tag == "shd":
                d["font.shading"] = _color(c.get(W + "fill"))
            elif tag == "vertAlign":
                v = c.get(W + "val")
                d["font.vertAlign"] = v if v in ("superscript", "subscript") else None
            elif tag == "spacing":
                d["font.spacing"] = _twips_pt(c.get(W + "val"))
        return d

    def _chain_rpr(self, sid: str | None) -> dict:
        key = ("crpr", sid)
        if key not in self._cache:
            d: dict = {}
            for st in self.chain(sid):
                d.update(self.parse_rpr(st.find(W + "rPr")))
            self._cache[key] = d
        return self._cache[key]

    def run_style(self, tbl_sid: str | None, p_sid: str | None, r_sid: str | None,
                  direct: ET.Element | None) -> tuple:
        dkey = ET.tostring(direct) if direct is not None else b""
        key = ("run", tbl_sid, p_sid, r_sid, dkey)
        cached = self._cache.get(key)
        if cached is not None:
            return cached
        d = self.parse_rpr(self.dd_rpr)
        d.update(self._chain_rpr(tbl_sid))
        d.update(self._chain_rpr(p_sid))
        cs = self._chain_rpr(r_sid) if r_sid else {}
        for k, v in cs.items():
            if k in TOGGLES.values():
                # character style toggles relative to the paragraph-level value
                if v:
                    d[k] = not d.get(k, False)
            else:
                d[k] = v
        d.update(self.parse_rpr(direct))
        out = freeze({k: v for k, v in d.items() if v is not None and v is not False})
        self._cache[key] = out
        return out

    # -- pPr -----------------------------------------------------------------
    def parse_ppr(self, el: ET.Element | None) -> dict:
        d: dict = {}
        if el is None:
            return d
        for c in el:
            tag = c.tag[len(W):] if c.tag.startswith(W) else None
            if tag == "jc":
                v = c.get(W + "val", "left")
                d["para.align"] = {"start": "left", "end": "right"}.get(v, v)
            elif tag == "ind":
                for attrs, prop in ((("left", "start"), "para.indent.left"),
                                    (("right", "end"), "para.indent.right"),
                                    (("firstLine",), "para.indent.firstLine"),
                                    (("hanging",), "para.indent.hanging")):
                    for a in attrs:
                        if c.get(W + a) is not None:
                            d[prop] = _twips_pt(c.get(W + a))
                            break
                if "para.indent.hanging" in d and "para.indent.firstLine" in d:
                    del d["para.indent.firstLine"]
            elif tag == "spacing":
                for a in ("before", "after"):
                    if c.get(W + a) is not None:
                        d["para.spacing." + a] = _twips_pt(c.get(W + a))
                line = _int(c.get(W + "line"))
                if line is not None:
                    rule = c.get(W + "lineRule", "auto")
                    d["para.spacing.lineRule"] = rule
                    d["para.spacing.line"] = (round(line / 240, 3) if rule == "auto"
                                              else _num(line / 20))
            elif tag == "outlineLvl":
                d["para.outline"] = _int(c.get(W + "val"))
            elif tag == "keepNext":
                d["para.keepNext"] = _on(c)
            elif tag == "pageBreakBefore":
                d["para.pageBreakBefore"] = _on(c)
            elif tag == "shd":
                d["para.shading"] = _color(c.get(W + "fill"))
            elif tag == "numPr":
                il = c.find(W + "ilvl")
                ni = c.find(W + "numId")
                if il is not None:
                    d["_ilvl"] = _int(il.get(W + "val")) or 0
                if ni is not None:
                    d["_numId"] = ni.get(W + "val")
        return d

    @staticmethod
    def merge_ppr(acc: dict, new: dict) -> None:
        if "para.indent.hanging" in new:
            acc.pop("para.indent.firstLine", None)
        if "para.indent.firstLine" in new:
            acc.pop("para.indent.hanging", None)
        acc.update(new)

    def _chain_ppr(self, sid: str | None) -> dict:
        key = ("cppr", sid)
        if key not in self._cache:
            d: dict = {}
            for st in self.chain(sid):
                self.merge_ppr(d, self.parse_ppr(st.find(W + "pPr")))
            self._cache[key] = d
        return self._cache[key]

    def para_base(self, tbl_sid: str | None, p_sid: str | None) -> dict:
        """docDefaults -> table style -> paragraph style chain (incl. numPr)."""
        key = ("pbase", tbl_sid, p_sid)
        if key not in self._cache:
            d = self.parse_ppr(self.dd_ppr)
            self.merge_ppr(d, self._chain_ppr(tbl_sid))
            self.merge_ppr(d, self._chain_ppr(p_sid))
            self._cache[key] = d
        return dict(self._cache[key])


def _on_attr(v: str | None) -> bool:
    return v is not None and v.lower() in ("1", "true", "on")


_PARA_DEFAULTS = {
    "para.align": "left",
    "para.indent.left": 0, "para.indent.right": 0,
    "para.indent.firstLine": 0, "para.indent.hanging": 0,
    "para.spacing.before": 0, "para.spacing.after": 0,
}


def finalize_ppr(d: dict) -> dict:
    out = {}
    for k, v in d.items():
        if k.startswith("_") or v is None or v is False:
            continue
        if _PARA_DEFAULTS.get(k, object()) == v:
            continue
        if k == "para.outline" and (v >= 9 or v < 0):
            continue
        out[k] = v
    if out.get("para.spacing.lineRule") == "auto" and out.get("para.spacing.line") == 1.0:
        out.pop("para.spacing.lineRule")
        out.pop("para.spacing.line")
    if "para.spacing.line" not in out:
        out.pop("para.spacing.lineRule", None)
    return out


# ---------------------------------------------------------------------------
# reader


class _PartReader:
    """Reads the block content of one story (body / header / footer)."""

    def __init__(self, doc: "_DocReader", part: str, numstate: NumberingState):
        self.doc = doc
        self.styles = doc.styles
        self.part = part
        self.rels = doc.pkg.rels(part)
        self.num = numstate
        self.fields: list[str] = []  # complex field stack: "instr" | "result"

    # -- blocks ----------------------------------------------------------------
    def blocks(self, container: ET.Element, tbl_sid: str | None = None) -> list:
        out: list = []
        for c in _children(container):
            tag = c.tag
            if tag == W + "p":
                p = self.paragraph(c, tbl_sid)
                if p is not None:
                    out.append(p)
            elif tag == W + "tbl":
                t = self.table(c)
                if t.rows:  # a table whose rows are all tracked deletions vanishes
                    out.append(t)
            elif tag in (W + "sdt",):
                sc = c.find(W + "sdtContent")
                if sc is not None:
                    out.extend(self.blocks(sc, tbl_sid))
            elif tag in (W + "customXml", W + "ins", W + "moveTo"):
                out.extend(self.blocks(c, tbl_sid))
        return out

    # -- tables ----------------------------------------------------------------
    def table(self, el: ET.Element) -> Table:
        st = self.styles
        props: dict = {}
        tbl_sid = None
        tpr = el.find(W + "tblPr")
        if tpr is not None:
            ts = tpr.find(W + "tblStyle")
            if ts is not None:
                tbl_sid = ts.get(W + "val")
                props["table.style"] = st.name(tbl_sid) or tbl_sid
            jc = tpr.find(W + "jc")
            if jc is not None:
                props["table.align"] = jc.get(W + "val")
            tw = tpr.find(W + "tblW")
            if tw is not None and tw.get(W + "type") in ("dxa", "pct"):
                w = _int(tw.get(W + "w"))
                if w:
                    props["table.width"] = w if tw.get(W + "type") == "dxa" else f"{w / 50:g}%"
            lay = tpr.find(W + "tblLayout")
            if lay is not None and lay.get(W + "type") == "fixed":
                props["table.layout"] = "fixed"
            ind = tpr.find(W + "tblInd")
            if ind is not None and _int(ind.get(W + "w")):
                props["table.indent"] = _twips_pt(ind.get(W + "w"))
            bd = tpr.find(W + "tblBorders")
            if bd is not None:
                for side in bd:
                    name = side.tag[len(W):]
                    props[f"table.border.{name}"] = _border(side)
        if tbl_sid is None:
            tbl_sid = st.default.get("table")
        rows: list[Row] = []
        for tr in self._rows(el):
            cells = [self.cell(tc, tbl_sid) for tc in self._cells(tr)]
            rows.append(Row(cells))
        return Table({k: v for k, v in props.items() if v is not None}, rows)

    def _rows(self, el: ET.Element):
        for c in _children(el):
            if c.tag == W + "tr":
                trpr = c.find(W + "trPr")
                if trpr is not None and trpr.find(W + "del") is not None:
                    continue
                yield c
            elif c.tag in (W + "sdt",):
                sc = c.find(W + "sdtContent")
                if sc is not None:
                    yield from self._rows(sc)
            elif c.tag in (W + "customXml", W + "ins"):
                yield from self._rows(c)

    def _cells(self, tr: ET.Element):
        for c in _children(tr):
            if c.tag == W + "tc":
                yield c
            elif c.tag in (W + "sdt",):
                sc = c.find(W + "sdtContent")
                if sc is not None:
                    yield from self._cells(sc)
            elif c.tag in (W + "customXml",):
                yield from self._cells(c)

    def cell(self, tc: ET.Element, tbl_sid: str | None) -> Cell:
        props = {"span": 1, "vmerge": None, "shading": None, "width": None}
        pr = tc.find(W + "tcPr")
        if pr is not None:
            gs = pr.find(W + "gridSpan")
            if gs is not None:
                props["span"] = _int(gs.get(W + "val")) or 1
            vm = pr.find(W + "vMerge")
            if vm is not None:
                props["vmerge"] = "restart" if vm.get(W + "val") == "restart" else "continue"
            shd = pr.find(W + "shd")
            if shd is not None:
                props["shading"] = _color(shd.get(W + "fill"))
            w = pr.find(W + "tcW")
            if w is not None and w.get(W + "type", "dxa") == "dxa":
                props["width"] = _int(w.get(W + "w"))
        return Cell(props, self.blocks(tc, tbl_sid))

    # -- paragraphs ------------------------------------------------------------
    def paragraph(self, el: ET.Element, tbl_sid: str | None) -> Paragraph | None:
        st = self.styles
        ppr = el.find(W + "pPr")
        p_sid_raw = None
        direct = {}
        mark_deleted = False
        if ppr is not None:
            ps = ppr.find(W + "pStyle")
            if ps is not None:
                p_sid_raw = ps.get(W + "val")
            direct = st.parse_ppr(ppr)
            mrpr = ppr.find(W + "rPr")
            if mrpr is not None and mrpr.find(W + "del") is not None:
                mark_deleted = True
        p_sid = st.para_style_id(p_sid_raw)
        eff = st.para_base(tbl_sid, p_sid)
        numid = direct.get("_numId", eff.get("_numId"))
        ilvl = direct.get("_ilvl", eff.get("_ilvl", 0)) or 0
        label = numdesc = None
        if numid and numid != "0":
            lv = self.doc.numbering.level(numid, ilvl)
            if lv is not None and lv.ppr is not None:
                st.merge_ppr(eff, st.parse_ppr(lv.ppr))
        st.merge_ppr(eff, direct)

        pieces: list[Piece] = []
        self._content(el, tbl_sid, p_sid, pieces)
        if mark_deleted and not pieces:
            return None
        if numid and numid != "0":
            label, numdesc = self.num.next_label(numid, ilvl)
        name = st.name(p_sid)
        if name:
            eff["para.style"] = name
        return Paragraph(_merge_pieces(pieces), freeze(finalize_ppr(eff)), label, numdesc)

    def _content(self, el: ET.Element, tbl_sid, p_sid, out: list[Piece]) -> None:
        for c in _children(el):
            tag = c.tag
            if tag == W + "r":
                self._run(c, tbl_sid, p_sid, out)
            elif tag in (W + "hyperlink", W + "smartTag", W + "customXml", W + "ins",
                         W + "moveTo", W + "fldSimple", W + "dir", W + "bdo"):
                self._content(c, tbl_sid, p_sid, out)
            elif tag == W + "sdt":
                sc = c.find(W + "sdtContent")
                if sc is not None:
                    self._content(sc, tbl_sid, p_sid, out)
            elif tag in (M + "oMath", M + "oMathPara"):
                txt = "".join(t.text or "" for t in c.iter(M + "t"))
                if txt and self._visible():
                    out.append(Piece(txt, self.styles.run_style(tbl_sid, p_sid, None, None)))
            # w:del, w:moveFrom, bookmarks, proofErr, comments: ignored

    def _visible(self) -> bool:
        return all(s == "result" for s in self.fields)

    def _run(self, r: ET.Element, tbl_sid, p_sid, out: list[Piece]) -> None:
        rpr = r.find(W + "rPr")
        r_sid = None
        if rpr is not None:
            rs_el = rpr.find(W + "rStyle")
            if rs_el is not None:
                r_sid = rs_el.get(W + "val")
        style = None

        def rs():
            nonlocal style
            if style is None:
                style = self.styles.run_style(tbl_sid, p_sid, r_sid, rpr)
            return style

        for c in _children(r):
            tag = c.tag
            if tag == W + "fldChar":
                t = c.get(W + "fldCharType")
                if t == "begin":
                    self.fields.append("instr")
                elif t == "separate":
                    if self.fields:
                        self.fields[-1] = "result"
                elif t == "end":
                    if self.fields:
                        self.fields.pop()
                continue
            if not self._visible():
                continue
            if tag == W + "t":
                if c.text:
                    out.append(Piece(c.text, rs()))
            elif tag in (W + "tab", W + "ptab"):
                out.append(Piece("\t", rs(), "tab", "tab"))
            elif tag in (W + "br", W + "cr"):
                out.append(Piece("\n", rs(), "break", "break"))
            elif tag == W + "noBreakHyphen":
                out.append(Piece("‑", rs()))
            elif tag == W + "sym":
                code = c.get(W + "char", "")
                try:
                    out.append(Piece(chr(int(code, 16)), rs()))
                except ValueError:
                    pass
            elif tag in (W + "drawing", W + "pict", W + "object"):
                out.append(self._image(c, rs()))

    def _image(self, el: ET.Element, rs: tuple) -> Piece:
        rid = None
        for b in el.iter(A + "blip"):
            rid = b.get(R + "embed") or b.get(R + "link")
            if rid:
                break
        if rid is None:
            for b in el.iter(V + "imagedata"):
                rid = b.get(R + "id") or b.get(O + "relid")
                if rid:
                    break
        if rid is not None:
            rel = self.rels.get(rid)
            data = None
            if rel is not None and not rel[2]:
                data = self.doc.pkg.read(rel[1])
            if data is None:
                data = (rel[1] if rel else rid).encode()
            h = hashlib.sha1(data).hexdigest()[:16]
            text = OBJECT_TEXT if el.tag == W + "object" else IMAGE_TEXT
            return Piece(text, rs, "image", "img:" + h)
        txt = "".join(t.text or "" for t in el.iter(W + "t"))
        h = hashlib.sha1(txt.encode()).hexdigest()[:16]
        return Piece(SHAPE_TEXT, rs, "image", "shape:" + h)


def _border(el: ET.Element) -> str | None:
    v = el.get(W + "val")
    if not v or v in ("nil", "none"):
        return None
    parts = [v]
    if el.get(W + "sz"):
        parts.append(el.get(W + "sz"))
    parts.append(_color(el.get(W + "color")) or "auto")
    return " ".join(parts)


def _merge_pieces(pieces: list[Piece]) -> list[Piece]:
    out: list[Piece] = []
    for p in pieces:
        if out and p.obj is None and out[-1].obj is None and out[-1].rs == p.rs:
            out[-1] = Piece(out[-1].t + p.t, p.rs)
        else:
            out.append(p)
    return out


class _DocReader:
    def __init__(self, path: str):
        self.pkg = pkg = Package(path)
        main = None
        for _rid, (typ, target, _ext) in pkg.rels("").items():
            if typ == REL_OFFICE_DOC:
                main = target
        if not main or main not in pkg.names:
            main = "word/document.xml"
        self.main = main
        self.doc_rels = pkg.rels(main)

        def by_type(t):
            for typ, target, ext in self.doc_rels.values():
                if typ == t and not ext:
                    return target
            return None

        theme = pkg.xml(by_type("theme"))
        self.styles = Styles(pkg.xml(by_type("styles")), theme)
        style_numid = {}
        for sid, stel in self.styles.styles.items():
            ni = stel.find(f"{W}pPr/{W}numPr/{W}numId")
            if ni is not None:
                style_numid[sid] = ni.get(W + "val")
        self.numbering = Numbering(pkg.xml(by_type("numbering")), style_numid)

    def read(self) -> Document:
        root = self.pkg.xml(self.main)
        if root is None:
            raise ValueError("不是有效的 Word 文档（缺少 word/document.xml）")
        body = root.find(W + "body")
        if body is None:
            body = ET.Element(W + "body")
        blocks = _PartReader(self, self.main, self.numbering.new_state()).blocks(body)

        # headers / footers referenced from every sectPr, in document order
        refs: dict[str, list[str]] = {"header": [], "footer": []}
        for sp in body.iter(W + "sectPr"):
            for kind in ("header", "footer"):
                for ref in sp.findall(f"{W}{kind}Reference"):
                    rel = self.doc_rels.get(ref.get(R + "id", ""))
                    if rel and not rel[2] and rel[1] not in refs[kind]:
                        refs[kind].append(rel[1])
        hf: dict[str, list] = {"header": [], "footer": []}
        for kind, targets in refs.items():
            for target in targets:
                proot = self.pkg.xml(target)
                if proot is None:
                    continue
                reader = _PartReader(self, target, self.numbering.new_state())
                hf[kind].extend(reader.blocks(proot))
        return Document(blocks, hf["header"], hf["footer"])


def read_document(path: str) -> Document:
    return _DocReader(path).read()
