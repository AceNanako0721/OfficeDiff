"""List numbering (numbering.xml): level definitions, counters and labels."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from dataclasses import dataclass, field

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# Symbol / Wingdings private-use code points commonly used as bullets.
_BULLET_MAP = {
    "": "•",  # Symbol bullet
    "": "▪",  # Wingdings small square
    "": "●",
    "": "■",
    "": "◆",
    "": "❖",
    "": "➢",
    "": "✓",
    "": "□",
    "": "•",
    "": "➢",
}

_CJK_DIGITS = "〇一二三四五六七八九"


@dataclass
class Level:
    start: int = 1
    fmt: str = "decimal"
    text: str = ""
    restart: int | None = None  # lvlRestart: restart after this (1-based) level; 0 = never
    legal: bool = False
    ppr: ET.Element | None = None


@dataclass
class _Num:
    abstract: str
    overrides: dict[int, int] = field(default_factory=dict)  # ilvl -> startOverride
    levels: dict[int, Level] = field(default_factory=dict)  # lvlOverride/lvl replacements


def _int(v: str | None, default: int = 0) -> int:
    try:
        return int(v) if v is not None else default
    except ValueError:
        return default


def _parse_level(el: ET.Element) -> Level:
    lv = Level()
    for c in el:
        tag = c.tag
        val = c.get(W + "val")
        if tag == W + "start":
            lv.start = _int(val, 1)
        elif tag == W + "numFmt":
            lv.fmt = val or "decimal"
        elif tag == W + "lvlText":
            lv.text = val or ""
        elif tag == W + "lvlRestart":
            lv.restart = _int(val, 0)
        elif tag == W + "isLgl":
            lv.legal = val not in ("0", "false", "off")
        elif tag == W + "pPr":
            lv.ppr = c
    return lv


def _roman(n: int) -> str:
    if n <= 0:
        return str(n)
    vals = [(1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
            (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
    out = []
    for v, s in vals:
        while n >= v:
            out.append(s)
            n -= v
    return "".join(out)


def _letter(n: int) -> str:
    # Word: a..z, aa..zz, aaa..
    if n <= 0:
        return str(n)
    ch = chr(ord("a") + (n - 1) % 26)
    return ch * ((n - 1) // 26 + 1)


def _cjk(n: int) -> str:
    if n <= 0:
        return str(n)
    if n < 10:
        return _CJK_DIGITS[n]
    if n < 100:
        t, o = divmod(n, 10)
        return ("" if t == 1 else _CJK_DIGITS[t]) + "十" + (_CJK_DIGITS[o] if o else "")
    return "".join(_CJK_DIGITS[int(d)] for d in str(n))


def format_number(n: int, fmt: str) -> str:
    if fmt in ("decimal", "decimalHalfWidth"):
        return str(n)
    if fmt == "decimalZero":
        return f"{n:02d}"
    if fmt == "lowerLetter":
        return _letter(n)
    if fmt == "upperLetter":
        return _letter(n).upper()
    if fmt == "lowerRoman":
        return _roman(n)
    if fmt == "upperRoman":
        return _roman(n).upper()
    if fmt == "decimalFullWidth" or fmt == "decimalFullWidth2":
        return "".join(chr(0xFF10 + int(d)) for d in str(n))
    if fmt == "decimalEnclosedCircle" or fmt == "decimalEnclosedCircleChinese":
        if 1 <= n <= 20:
            return chr(0x2460 + n - 1)
        return str(n)
    if fmt == "decimalEnclosedParen":
        return f"({n})"
    if fmt in ("ideographDigital", "japaneseCounting", "chineseCounting",
               "chineseCountingThousand", "taiwaneseCounting", "japaneseDigitalTenThousand"):
        return _cjk(n)
    if fmt == "ordinal":
        suf = "th" if 10 <= n % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
        return f"{n}{suf}"
    if fmt in ("none", "bullet"):
        return ""
    return str(n)


class Numbering:
    """Parsed numbering definitions.  Counters live in :class:`NumberingState`."""

    def __init__(self, root: ET.Element | None, style_numid: dict[str, str] | None = None):
        self.abstracts: dict[str, dict[int, Level]] = {}
        self.abstract_link: dict[str, str] = {}  # abstractNumId -> numStyleLink style id
        self.nums: dict[str, _Num] = {}
        self.style_numid = style_numid or {}
        if root is None:
            return
        for an in root.findall(W + "abstractNum"):
            aid = an.get(W + "abstractNumId", "")
            levels = {}
            for lvl in an.findall(W + "lvl"):
                levels[_int(lvl.get(W + "ilvl"))] = _parse_level(lvl)
            self.abstracts[aid] = levels
            link = an.find(W + "numStyleLink")
            if link is not None and link.get(W + "val"):
                self.abstract_link[aid] = link.get(W + "val")
        for num in root.findall(W + "num"):
            nid = num.get(W + "numId", "")
            a = num.find(W + "abstractNumId")
            n = _Num(a.get(W + "val", "") if a is not None else "")
            for ov in num.findall(W + "lvlOverride"):
                il = _int(ov.get(W + "ilvl"))
                so = ov.find(W + "startOverride")
                if so is not None:
                    n.overrides[il] = _int(so.get(W + "val"), 1)
                lvl = ov.find(W + "lvl")
                if lvl is not None:
                    n.levels[il] = _parse_level(lvl)
            self.nums[nid] = n

    def _resolve_abstract(self, nid: str, depth: int = 0) -> str | None:
        n = self.nums.get(nid)
        if n is None:
            return None
        aid = n.abstract
        link = self.abstract_link.get(aid)
        if link and depth < 5:
            other = self.style_numid.get(link)
            if other and other != nid:
                return self._resolve_abstract(other, depth + 1) or aid
        return aid

    def level(self, nid: str, ilvl: int) -> Level | None:
        n = self.nums.get(nid)
        if n is None:
            return None
        if ilvl in n.levels:
            return n.levels[ilvl]
        aid = self._resolve_abstract(nid)
        return self.abstracts.get(aid or "", {}).get(ilvl)

    def new_state(self) -> "NumberingState":
        return NumberingState(self)


class NumberingState:
    """Running list counters for one document part."""

    def __init__(self, numbering: Numbering):
        self.nb = numbering
        self.counters: dict[str, dict[int, int]] = {}  # abstract id -> ilvl -> value
        self.seen_nums: set[str] = set()

    def next_label(self, nid: str, ilvl: int) -> tuple[str | None, str | None]:
        """Advance the counter for (numId, ilvl).

        Returns ``(label, description)`` where description is a stable
        string describing the list format (used to detect numbering changes
        independently of renumbering).
        """
        nb = self.nb
        if not nid or nid == "0" or nid not in nb.nums:
            return None, None
        lv = nb.level(nid, ilvl)
        if lv is None:
            return None, None
        aid = nb._resolve_abstract(nid) or nid
        ctr = self.counters.setdefault(aid, {})
        num = nb.nums[nid]
        if nid not in self.seen_nums:
            self.seen_nums.add(nid)
            for il, start in num.overrides.items():
                ctr[il] = start - 1
                for deeper in [k for k in ctr if k > il]:
                    del ctr[deeper]
        if ilvl in ctr:
            ctr[ilvl] += 1
        else:
            ctr[ilvl] = lv.start
        # restart deeper levels
        for k in list(ctr):
            if k > ilvl:
                dl = nb.level(nid, k)
                restart = dl.restart if dl is not None else None
                if restart is None or (restart != 0 and restart - 1 <= ilvl):
                    del ctr[k]

        if lv.fmt == "bullet":
            text = "".join(_BULLET_MAP.get(ch, ch) for ch in lv.text)
            return (text or "•"), f"bullet {text} L{ilvl + 1}"

        out = []
        i = 0
        t = lv.text
        while i < len(t):
            ch = t[i]
            if ch == "%" and i + 1 < len(t) and t[i + 1].isdigit():
                k = int(t[i + 1]) - 1
                kl = nb.level(nid, k) if k != ilvl else lv
                val = ctr.get(k, kl.start if kl else 1)
                fmt = kl.fmt if kl else "decimal"
                if lv.legal and k != ilvl:
                    fmt = "decimal"
                out.append(format_number(val, fmt))
                i += 2
            else:
                out.append(_BULLET_MAP.get(ch, ch))
                i += 1
        label = "".join(out)
        return (label or None), f"{lv.fmt} {lv.text} L{ilvl + 1}"
