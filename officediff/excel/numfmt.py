"""Best-effort rendering of cell values according to Excel number formats.

Covers General, fixed decimals, thousands separators, percent, scientific,
literal text, sections (positive;negative;zero;text) and conditions,
colours (``[Red]``), and date/time codes (``yyyy/mm/dd (aaa)``, ``h:mm``,
``[h]:mm``, ``AM/PM``, Japanese weekdays/eras ...).  Dates without a format
use the ISO-like forms from the contract.  Anything unrecognised falls back
to a General-style rendering.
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
    s = _BRACKET.sub(_bracket_literal, section)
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


def _bracket_literal(m) -> str:
    b = m.group(0)[1:-1]
    if b.startswith("$") and len(b) > 1:  # [$¥-411] currency / locale tag
        sym = b[1:].split("-", 1)[0]
        return f'"{sym}"' if sym else ""
    return ""


# ------------------------------------------------------------------ sections
_COLORS = {"black": "#000000", "white": "#FFFFFF", "red": "#FF0000", "green": "#00FF00",
           "blue": "#0000FF", "yellow": "#FFFF00", "magenta": "#FF00FF", "cyan": "#00FFFF"}
_COND = re.compile(r"^(<=|>=|<>|<|>|=)\s*(-?[\d.]+(?:[eE][-+]?\d+)?)$")
# Excel's built-in date/time formats, as shown by an East Asian (ja/zh) Excel
_BUILTIN = {
    "mm-dd-yy": "yyyy/m/d", "d-mmm-yy": "d-mmm-yy", "d-mmm": "d-mmm", "mmm-yy": "mmm-yy",
    "m/d/yy h:mm": "yyyy/m/d h:mm", "h:mm AM/PM": "h:mm AM/PM", "h:mm:ss AM/PM": "h:mm:ss AM/PM",
}
_SYSTEM = {"[$-F800]": "yyyy\"年\"m\"月\"d\"日\"dddd", "[$-F400]": "h:mm:ss"}


class _Section:
    __slots__ = ("code", "color", "cond", "date", "text", "num")

    def __init__(self, code: str):
        self.color = None
        self.cond = None
        for b in _BRACKET.findall(code):
            inner = b[1:-1].strip()
            low = inner.lower()
            if low in _COLORS:
                self.color = _COLORS[low]
            elif low.startswith("color") and low[5:].isdigit():
                self.color = _palette(int(low[5:]))
            else:
                m = _COND.match(inner)
                if m:
                    self.cond = (m.group(1), float(m.group(2)))
        for k, v in _SYSTEM.items():
            if code.upper().startswith(k):
                code = v
        self.code = code
        self.date = _date_tokens(code)
        self.text = "@" in _unquoted(code)
        self.num = None if self.date is not None else _tokenize(code)

    def matches(self, x: float) -> bool:
        op, v = self.cond
        return {"<": x < v, "<=": x <= v, ">": x > v, ">=": x >= v, "=": x == v, "<>": x != v}[op]


def _palette(n: int) -> str | None:
    try:
        from openpyxl.styles.colors import COLOR_INDEX
        return "#" + COLOR_INDEX[n + 7][2:]
    except Exception:
        return None


def _unquoted(code: str) -> str:
    out, q, esc = [], False, False
    for ch in code:
        if esc:
            esc = False
        elif ch == "\\":
            esc = True
        elif ch == '"':
            q = not q
        elif not q:
            out.append(ch)
    return _BRACKET.sub("", "".join(out))


def _sections(fmt: str) -> list[_Section]:
    secs = _cache.get(fmt)
    if secs is None:
        fmt = _BUILTIN.get(fmt, fmt)
        secs = _cache[fmt] = [_Section(c) for c in _split_sections(fmt)]
    return secs


def _pick(x: float, secs: list[_Section]) -> tuple[_Section, bool]:
    """Section for number ``x`` and whether it shows the absolute value."""
    nums = [s for s in secs if not (s.text and s.num is not None and s.num[1] is None and s.date is None)] or secs
    if any(s.cond for s in nums[:2]):
        for s in nums[:2]:
            if s.cond and s.matches(x):
                return s, x < 0 and s.cond[0] in ("<", "<=")
        rest = [s for s in nums if not s.cond]
        return (rest[0] if rest else nums[-1]), False
    if x < 0 and len(nums) >= 2:
        return nums[1], True
    if x == 0 and len(nums) >= 3:
        return nums[2], False
    return nums[0], False


# --------------------------------------------------------------- dates/times
_EPOCH = datetime(1899, 12, 30)
_JA_WD = "月火水木金土日"
_ZH_WD = "一二三四五六日"
_EN_WD = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
_EN_MON = ["January", "February", "March", "April", "May", "June", "July", "August",
           "September", "October", "November", "December"]
_ERAS = [(date(2019, 5, 1), "令和", "R"), (date(1989, 1, 8), "平成", "H"),
         (date(1926, 12, 25), "昭和", "S"), (date(1912, 7, 30), "大正", "T"), (date(1868, 1, 1), "明治", "M")]


def _date_tokens(code: str):
    """Tokenise a date/time section; None when it is not a date format."""
    if "general" in _unquoted(code).lower():
        return None
    toks: list[tuple[str, object]] = []
    i, n = 0, len(code)
    zh = "-804" in code or "-404" in code
    while i < n:
        ch = code[i]
        low = ch.lower()
        if ch == '"':
            j = code.find('"', i + 1)
            j = n if j < 0 else j
            toks.append(("lit", code[i + 1:j]))
            i = j + 1
        elif ch == "\\" and i + 1 < n:
            toks.append(("lit", code[i + 1]))
            i += 2
        elif ch == "_" and i + 1 < n:
            toks.append(("lit", " "))
            i += 2
        elif ch == "*" and i + 1 < n:
            i += 2
        elif ch == "[":
            j = code.find("]", i)
            j = n if j < 0 else j
            inner = code[i + 1:j].lower()
            if inner and set(inner) <= set("h") or set(inner) <= set("m") and inner or set(inner) <= set("s") and inner:
                toks.append(("elapsed", inner))
            i = j + 1
        elif code[i:i + 5].upper() == "AM/PM":
            toks.append(("ampm", "AM/PM"))
            i += 5
        elif code[i:i + 3].upper() == "A/P":
            toks.append(("ampm", code[i:i + 3]))
            i += 3
        elif low in "ymdhsega" and not (low == "a" and code[i:i + 3].lower() != "aaa"):
            j = i
            while j < n and code[j].lower() == low:
                j += 1
            toks.append((low, j - i))
            i = j
        elif ch == "." and toks and toks[-1][0] in ("s", "elapsed") and i + 1 < n and code[i + 1] == "0":
            j = i + 1
            while j < n and code[j] == "0":
                j += 1
            toks.append(("frac", j - i - 1))
            i = j
        elif low in "0#?" or ch == "@":
            return None  # a number/text pattern
        else:
            toks.append(("lit", ch))
            i += 1
    kinds = [k for k, _ in toks]
    if not any(k in ("y", "m", "d", "h", "s", "e", "g", "a", "elapsed") for k in kinds):
        return None
    # "m" right after an hour or right before a second means minutes
    real = [i for i, (k, _) in enumerate(toks) if k not in ("lit",)]
    for pos, idx in enumerate(real):
        k, v = toks[idx]
        if k != "m":
            continue
        prev = toks[real[pos - 1]] if pos else None
        nxt = toks[real[pos + 1]] if pos + 1 < len(real) else None
        if (prev and (prev[0] == "h" or (prev[0] == "elapsed" and "h" in prev[1]))) or (nxt and nxt[0] == "s"):
            toks[idx] = ("min", v)
    return toks, zh


def _to_serial(v) -> float | None:
    if isinstance(v, datetime):
        return (v - _EPOCH).total_seconds() / 86400
    if isinstance(v, date):
        return float((v - _EPOCH.date()).days)
    if isinstance(v, time):
        return (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400
    if isinstance(v, timedelta):
        return v.total_seconds() / 86400
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    return None


def _format_date(serial: float, spec) -> str:
    toks, zh = spec
    fracs = [v for k, v in toks if k == "frac"]
    nd = fracs[0] if fracs else 0
    secs_total = round(serial * 86400 * 10 ** nd) / 10 ** nd
    days = int(secs_total // 86400)
    rem = secs_total - days * 86400
    try:
        d = _EPOCH.date() + timedelta(days=days)
    except OverflowError:
        return "#" * 8
    hh, rem = int(rem // 3600), rem % 3600
    mi, ss = int(rem // 60), rem % 60
    ampm = any(k == "ampm" for k, _ in toks)
    out = []
    for k, v in toks:
        if k == "lit":
            out.append(v)
        elif k == "y":
            out.append(f"{d.year % 100:02d}" if v <= 2 else f"{d.year:04d}")
        elif k == "m":
            out.append(str(d.month) if v == 1 else f"{d.month:02d}" if v == 2 else
                       _EN_MON[d.month - 1][:3] if v == 3 else
                       _EN_MON[d.month - 1] if v == 4 else _EN_MON[d.month - 1][0])
        elif k == "d":
            wd = d.weekday()
            out.append(str(d.day) if v == 1 else f"{d.day:02d}" if v == 2 else
                       _EN_WD[wd][:3] if v == 3 else _EN_WD[wd])
        elif k == "a":  # Japanese / Chinese weekday
            wd = d.weekday()
            if zh:
                out.append(("周" if v == 3 else "星期") + _ZH_WD[wd])
            else:
                out.append(_JA_WD[wd] + ("曜日" if v >= 4 else ""))
        elif k in ("e", "g"):
            era = next((e for e in _ERAS if d >= e[0]), None)
            if k == "e":
                out.append(str(d.year - era[0].year + 1 if era else d.year).rjust(2 if v >= 2 else 1, "0"))
            else:
                out.append("" if not era else era[2] if v == 1 else era[1][0] if v == 2 else era[1])
        elif k == "h":
            h = hh % 12 or 12 if ampm else hh
            out.append(f"{h:02d}" if v >= 2 else str(h))
        elif k == "min":
            out.append(f"{mi:02d}" if v >= 2 else str(mi))
        elif k == "s":
            s_int = int(ss)
            out.append(f"{s_int:02d}" if v >= 2 else str(s_int))
        elif k == "frac":
            out.append("." + f"{ss - int(ss):.{v}f}"[2:])
        elif k == "elapsed":
            unit = v[0]
            total = secs_total / (3600 if unit == "h" else 60 if unit == "m" else 1)
            val = int(total) if total >= 0 else -int(-total)
            out.append(str(val).rjust(len(v), "0"))
        elif k == "ampm":
            pm = hh >= 12
            out.append(("PM" if pm else "AM") if v.upper() == "AM/PM" else
                       (v[2] if pm else v[0]))
    return "".join(out)


# ------------------------------------------------------------------- entry
def format_value(value, fmt: str | None) -> str:
    """Display text of ``value`` under number format ``fmt``."""
    return format_cell(value, fmt)[0]


def format_cell(value, fmt: str | None) -> tuple[str, str | None]:
    """``(text, colour)`` of ``value`` under ``fmt``; colour from ``[Red]`` etc."""
    if value is None:
        return "", None
    if isinstance(value, bool):
        return ("TRUE" if value else "FALSE"), None
    temporal = isinstance(value, (datetime, date, time, timedelta))
    if isinstance(value, str):
        if fmt and "@" in fmt:
            for sec in _sections(fmt):
                if sec.text:
                    try:
                        return _text_section(sec.code, value), sec.color
                    except Exception:
                        break
        return value, None
    if not temporal and not isinstance(value, (int, float)):
        return str(value), None
    if not fmt or fmt == "General" or fmt == "@":
        return (format_temporal(value) if temporal else format_general(value)), None
    try:
        x = _to_serial(value)
        sec, absval = _pick(x, _sections(fmt))
        if sec.date is not None:
            return _format_date(abs(x) if absval else x, sec.date), sec.color
        if temporal:
            return format_temporal(value), None
        return _format_section(x, sec, absval), sec.color
    except Exception:
        return (format_temporal(value) if temporal else format_general(value)), None


def _text_section(code: str, text: str) -> str:
    out, i, n = [], 0, len(code)
    code = _BRACKET.sub("", code)
    while i < n:
        ch = code[i]
        if ch == '"':
            j = code.find('"', i + 1)
            j = n if j < 0 else j
            out.append(code[i + 1:j])
            i = j + 1
        elif ch == "\\" and i + 1 < n:
            out.append(code[i + 1])
            i += 2
        elif ch == "_" and i + 1 < n:
            out.append(" ")
            i += 2
        elif ch == "*" and i + 1 < n:
            i += 2
        elif ch == "@":
            out.append(text)
            i += 1
        else:
            out.append(ch)
            i += 1
    return "".join(out)


def _format_section(x: float, sec: _Section, absval: bool) -> str:
    tok = sec.num
    if tok is None:
        return format_general(x)
    prefix, pattern, suffix, percent, sci = tok
    if pattern is None:
        if "General" in prefix:
            body = format_general(abs(x) if absval else x)
            return prefix.replace("General", body) + suffix.replace("General", body)
        return prefix + suffix
    body = _format_pattern(float(abs(x)) * (100 ** percent), pattern, sci)
    # Excel puts the minus sign in front of literal prefixes ("-$5.00").
    sign = "-" if (x < 0 and not absval and body.strip("0.,") != "") else ""
    return f"{sign}{prefix}{body}{suffix}"
