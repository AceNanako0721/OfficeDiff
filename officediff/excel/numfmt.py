"""Best-effort rendering of cell values according to Excel number formats.

Covers the common cases (General, fixed decimals, thousands separators,
percent, scientific, literal prefixes/suffixes such as currency symbols, text
``@``).  Dates and times use the fixed ISO-like forms from the contract.
Anything unrecognised falls back to a General-style rendering.
"""

from __future__ import annotations

import re
from decimal import ROUND_HALF_UP, Decimal
from datetime import date, datetime, time, timedelta

_BRACKET = re.compile(r"\[[^\]]*\]")
_DATE_TOKENS = re.compile(r"[ymdhs]", re.I)
_PLACEHOLDER = set("0#?.,")

_cache: dict[str, list] = {}


def format_general(x) -> str:
    if isinstance(x, bool):
        return "TRUE" if x else "FALSE"
    if isinstance(x, int):
        return str(x)
    if isinstance(x, float):
        if x != x or x in (float("inf"), float("-inf")):
            return str(x)
        if x.is_integer() and abs(x) < 1e15:
            return str(int(x))
        s = f"{x:.10g}"
        if "e" in s:
            mant, exp = s.split("e")
            sign = exp[0]
            exp = exp[1:].lstrip("0").rjust(2, "0")
            s = f"{mant}E{sign}{exp}"
        return s
    return str(x)


def format_temporal(v) -> str:
    if isinstance(v, datetime):
        if v.hour or v.minute or v.second or v.microsecond:
            return v.strftime("%Y-%m-%d %H:%M:%S")
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, time):
        return v.strftime("%H:%M:%S")
    if isinstance(v, timedelta):
        total = int(v.total_seconds())
        sign = "-" if total < 0 else ""
        total = abs(total)
        return f"{sign}{total // 3600}:{total % 3600 // 60:02d}:{total % 60:02d}"
    return str(v)


def _split_sections(fmt: str) -> list[str]:
    out, cur, q, esc = [], [], False, False
    for ch in fmt:
        if esc:
            cur.append(ch)
            esc = False
            continue
        if ch == "\\":
            cur.append(ch)
            esc = True
        elif ch == '"':
            q = not q
            cur.append(ch)
        elif ch == ";" and not q:
            out.append("".join(cur))
            cur = []
        else:
            cur.append(ch)
    out.append("".join(cur))
    return out


def _tokenize(section: str):
    """Split a section into literal text and one numeric placeholder run.

    Returns ``(prefix, pattern, suffix, percent, sci)`` or None when the
    section is something we do not handle (dates, fractions, ...).
    """
    s = _BRACKET.sub("", section)
    lits: list[str] = []
    pattern = None
    suffix: list[str] = []
    percent = 0
    i, n = 0, len(s)
    target = lits
    raw_unquoted = []
    while i < n:
        ch = s[i]
        if ch == '"':
            j = s.find('"', i + 1)
            if j < 0:
                j = n
            target.append(s[i + 1:j])
            i = j + 1
            continue
        if ch == "\\" and i + 1 < n:
            target.append(s[i + 1])
            i += 2
            continue
        if ch == "_" and i + 1 < n:
            target.append(" ")
            i += 2
            continue
        if ch == "*" and i + 1 < n:
            i += 2
            continue
        if ch in _PLACEHOLDER and pattern is None:
            j = i
            while j < n and (s[j] in _PLACEHOLDER or (s[j] in "Ee" and j + 1 < n and s[j + 1] in "+-")):
                if s[j] in "Ee":
                    j += 2
                else:
                    j += 1
            pattern = s[i:j]
            target = suffix
            i = j
            continue
        if ch == "%":
            percent += 1
        raw_unquoted.append(ch)
        target.append(ch)
        i += 1
    if _DATE_TOKENS.search("".join(raw_unquoted)) or "/" in raw_unquoted:
        return None
    if pattern is None:
        return ("".join(lits), None, "", percent, False)
    return ("".join(lits), pattern, "".join(suffix), percent, "E" in pattern.upper())


def _round_half_up(x: float, nd: int) -> Decimal:
    # Excel rounds half away from zero; repr() keeps the shortest decimal form.
    return Decimal(repr(x)).quantize(Decimal(1).scaleb(-nd), rounding=ROUND_HALF_UP)


def _format_pattern(x: float, pattern: str, sci: bool) -> str:
    if sci:
        mant = re.split(r"[Ee]", pattern)[0]
        dec = mant.split(".")[1] if "." in mant else ""
        nd = sum(1 for c in dec if c in "0#?")
        s = f"{x:.{nd}E}"
        m, e = s.split("E")
        sign = e[0]
        return f"{m}E{sign}{e[1:].lstrip('0').rjust(2, '0')}"
    # trailing commas scale by 1000
    while pattern.endswith(","):
        x /= 1000.0
        pattern = pattern[:-1]
    intpart, _, dec = pattern.partition(".")
    nd = sum(1 for c in dec if c in "0#?")
    min_dec = sum(1 for c in dec if c == "0")
    thousands = "," in intpart
    min_int = sum(1 for c in intpart if c == "0")
    q = _round_half_up(abs(x), nd)
    s = f"{q:,.{nd}f}" if thousands else f"{q:.{nd}f}"
    if nd and min_dec < nd:  # optional decimals (#)
        ip, fp = s.split(".")
        fp = fp.rstrip("0")
        if len(fp) < min_dec:
            fp = fp.ljust(min_dec, "0")
        s = ip + ("." + fp if fp else "")
    ip, sep, fp = s.partition(".")
    digits = ip.replace(",", "")
    if digits == "0" and min_int == 0:
        ip = ""
    elif len(digits) < min_int:
        digits = digits.rjust(min_int, "0")
        ip = f"{int(digits):,}".rjust(len(digits), "0") if thousands else digits
    return ip + sep + fp


def format_value(value, fmt: str | None) -> str:
    """Display text of ``value`` under number format ``fmt``."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (datetime, date, time, timedelta)):
        return format_temporal(value)
    if isinstance(value, str):
        return value
    if not isinstance(value, (int, float)):
        return str(value)
    if not fmt or fmt == "General" or fmt == "@":
        return format_general(value)
    try:
        return _format_number(value, fmt)
    except Exception:
        return format_general(value)


def _format_number(x, fmt: str) -> str:
    secs = _cache.get(fmt)
    if secs is None:
        secs = [_tokenize(s) for s in _split_sections(fmt)]
        _cache[fmt] = secs
    neg_section = False
    if x < 0 and len(secs) >= 2:
        tok = secs[1]
        neg_section = True
    elif x == 0 and len(secs) >= 3:
        tok = secs[2]
    else:
        tok = secs[0]
    if tok is None:
        return format_general(x)
    prefix, pattern, suffix, percent, sci = tok
    if pattern is None:
        if "General" in prefix:
            body = format_general(abs(x) if neg_section else x)
            return prefix.replace("General", body) + suffix
        return prefix + suffix
    body = _format_pattern(float(abs(x)) * (100 ** percent), pattern, sci)
    # Excel puts the minus sign in front of literal prefixes ("-$5.00").
    sign = "-" if (x < 0 and not neg_section and body.strip("0.,") != "") else ""
    return f"{sign}{prefix}{body}{suffix}"
