"""Cell style normalisation and colour resolution.

Turns openpyxl style objects into the flat ``{prop: value}`` dicts defined in
``docs/CONTRACT.md`` (only non-default keys).  Theme and indexed colours are
resolved to ``#RRGGBB`` using the workbook's own theme / palette.
"""

from __future__ import annotations

import colorsys
import xml.etree.ElementTree as ET
from typing import Any

from openpyxl.styles.colors import COLOR_INDEX

_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

# Office 2007 default theme colours, in clrScheme order
# (dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink).
_DEFAULT_SCHEME = [
    "000000", "FFFFFF", "1F497D", "EEECE1", "4F81BD", "C0504D",
    "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF", "800080",
]
_SCHEME_TAGS = [
    "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
    "accent4", "accent5", "accent6", "hlink", "folHlink",
]

# Value used for a prop when it is absent from a style dict.
DEFAULTS: dict[str, Any] = {
    "font.name": "Calibri",
    "font.size": 11,
    "font.bold": False,
    "font.italic": False,
    "font.strike": False,
    "font.underline": None,
    "font.color": None,
    "font.vertAlign": None,
    "fill.color": None,
    "fill.pattern": None,
    "border.left": None,
    "border.right": None,
    "border.top": None,
    "border.bottom": None,
    "align.horizontal": None,
    "align.vertical": None,
    "align.wrap": False,
    "align.shrink": False,
    "align.indent": 0,
    "align.rotation": 0,
    "number_format": "General",
    "protection.locked": True,
}
PROPS = list(DEFAULTS)


def parse_theme(theme_xml: bytes | str | None) -> list[str]:
    """Return the 12 theme colours (``RRGGBB``) in clrScheme order."""
    colors = list(_DEFAULT_SCHEME)
    if not theme_xml:
        return colors
    try:
        root = ET.fromstring(theme_xml)
    except ET.ParseError:
        return colors
    scheme = root.find(f".//{_A}clrScheme")
    if scheme is None:
        return colors
    for i, tag in enumerate(_SCHEME_TAGS):
        el = scheme.find(f"{_A}{tag}")
        if el is None:
            continue
        for child in el:
            val = child.get("lastClr") if child.tag == f"{_A}sysClr" else child.get("val")
            if val and len(val) == 6:
                colors[i] = val.upper()
                break
    return colors


def apply_tint(rgb: str, tint: float) -> str:
    """Excel tint algorithm on HLS lightness (``rgb`` is ``RRGGBB``)."""
    if not tint:
        return rgb
    r, g, b = (int(rgb[k:k + 2], 16) / 255.0 for k in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    if tint < 0:
        l = l * (1.0 + tint)
    else:
        l = l * (1.0 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l)), s)
    return "".join(f"{round(x * 255):02X}" for x in (r, g, b))


class ColorResolver:
    def __init__(self, theme_xml: bytes | str | None = None, indexed: list | tuple | None = None):
        scheme = parse_theme(theme_xml)
        # Theme index -> clrScheme: Excel swaps the dk/lt pairs (0=lt1, 1=dk1, 2=lt2, 3=dk2).
        self.theme = [scheme[1], scheme[0], scheme[3], scheme[2]] + scheme[4:]
        self.indexed = list(indexed) if indexed else list(COLOR_INDEX)
        self._cache: dict = {}

    def resolve(self, color) -> str | None:
        """openpyxl ``Color`` -> ``#RRGGBB`` or None (auto / unknown)."""
        if color is None:
            return None
        ctype = getattr(color, "type", None)
        tint = getattr(color, "tint", 0.0) or 0.0
        key = (ctype, getattr(color, ctype, None) if ctype else None, tint)
        try:
            return self._cache[key]
        except (KeyError, TypeError):
            pass
        out = self._resolve(color, ctype, tint)
        try:
            self._cache[key] = out
        except TypeError:
            pass
        return out

    def _resolve(self, color, ctype, tint) -> str | None:
        rgb = None
        if ctype == "rgb":
            v = color.rgb
            if isinstance(v, str) and len(v) in (6, 8):
                rgb = v[-6:].upper()
        elif ctype == "indexed":
            i = color.indexed
            if i is not None:
                if i == 64:  # system foreground
                    rgb = "000000"
                elif i == 65:  # system background
                    rgb = "FFFFFF"
                elif 0 <= i < len(self.indexed):
                    rgb = str(self.indexed[i])[-6:].upper()
        elif ctype == "theme":
            i = color.theme
            if i is not None and 0 <= i < len(self.theme):
                rgb = self.theme[i]
        if rgb is None:
            return None
        return "#" + apply_tint(rgb, tint)


def _num(x):
    if isinstance(x, float) and x.is_integer():
        return int(x)
    return x


class StyleNormalizer:
    """Caches normalised style dicts per openpyxl style array."""

    def __init__(self, wb):
        self.colors = ColorResolver(getattr(wb, "loaded_theme", None), getattr(wb, "_colors", None))
        self._cache: dict[tuple, tuple] = {}

    def key_for(self, cell) -> tuple:
        """Return the normalised style of ``cell`` as a sorted items tuple."""
        sk = tuple(cell._style)
        try:
            return self._cache[sk]
        except KeyError:
            pass
        d = self.normalize(cell)
        out = tuple(sorted(d.items()))
        self._cache[sk] = out
        return out

    def normalize(self, cell) -> dict:
        d: dict[str, Any] = {}
        res = self.colors.resolve

        f = cell.font
        if f is not None:
            if f.name and f.name != "Calibri":
                d["font.name"] = f.name
            if f.sz is not None and _num(f.sz) != 11:
                d["font.size"] = _num(float(f.sz))
            if f.b:
                d["font.bold"] = True
            if f.i:
                d["font.italic"] = True
            if f.strike:
                d["font.strike"] = True
            if f.u and f.u != "none":
                d["font.underline"] = f.u
            c = res(f.color)
            if c and c != "#000000":
                d["font.color"] = c
            if f.vertAlign and f.vertAlign != "baseline":
                d["font.vertAlign"] = f.vertAlign

        fill = cell.fill
        pt = getattr(fill, "patternType", None) if fill is not None else None
        if fill is not None and getattr(fill, "tagname", "") == "gradientFill":
            d["fill.pattern"] = "gradient"
        elif pt == "solid":
            c = res(fill.fgColor)
            if c is None:
                c = res(fill.bgColor)
            d["fill.color"] = c or "#000000"
        elif pt and pt != "none":
            d["fill.pattern"] = pt

        b = cell.border
        if b is not None:
            for side in ("left", "right", "top", "bottom"):
                s = getattr(b, side, None)
                if s is not None and s.style:
                    d[f"border.{side}"] = f"{s.style} {res(s.color) or '#000000'}"

        a = cell.alignment
        if a is not None:
            if a.horizontal and a.horizontal != "general":
                d["align.horizontal"] = a.horizontal
            if a.vertical and a.vertical != "bottom":
                d["align.vertical"] = a.vertical
            if a.wrap_text:
                d["align.wrap"] = True
            if a.shrink_to_fit:
                d["align.shrink"] = True
            if a.indent:
                d["align.indent"] = int(a.indent)
            if a.text_rotation:
                d["align.rotation"] = int(a.text_rotation)

        nf = cell.number_format
        if nf and nf != "General":
            d["number_format"] = nf

        p = cell.protection
        if p is not None and p.locked is False:
            d["protection.locked"] = False
        return d
