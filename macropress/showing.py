"""How a value shows as text under a number format: what a cell shows of it, what a filter and Find match, and what
TEXT gives. Numbers, dates and times; a format of fractions is not read. Written to Excel's recorded answers
(tests/parity, modules TShow1 to TShow6); where those leave the text open there is none, and the caller stops."""

import math
import re
from decimal import ROUND_HALF_UP, Decimal, localcontext
from functools import lru_cache

from .values import LAST_DAY, MONTH_NAMES, calendar_day, fifteen


class _Unread(Exception):
    """A format code, or a number under it, whose text is not known."""


# "text", seconds with their decimals (ss.00, [s].0), [colour], [condition], [$sign-language] or [h], an escaped \\x, a
# space as wide as x (_x), a fill (*x), AM/PM, and a run of one letter of a date
_TOKEN = re.compile(
    r'"[^"]*"|(?i:\[s+\]|s+)(?:\.0+)?|\[[^\]]*\]|\\.|[_*].|(?i:general|am/pm|a/p)|E[-+]|(?i:y+|m+|d+|h+)|.', re.S
)
_COLOURS = {"[black]", "[blue]", "[cyan]", "[green]", "[magenta]", "[red]", "[white]", "[yellow]"}
_CONDITION = re.compile(r"\[(<=|>=|<>|<|>|=)(-?\d+(?:\.\d+)?)\]")
_SIGN = re.compile(r"\[\$([^\]-]*)(?:-([0-9A-Fa-f]{1,4}|en-US))?\]")  # a longer number names other digits too
_ENGLISH = {None, "409", "809", "en-US"}  # the languages whose names of days and months are known
_ELAPSED = re.compile(r"\[(h+|m+|s+)\](?:\.(0+))?", re.I)
_SECONDS = re.compile(r"(s+)(?:\.(0+))?", re.I)
_UNITS = {"y": "year", "m": "month", "d": "day", "h": "hour"}
_OF_A_DATE = {"year", "month", "day", "hour", "minute", "second", "half", "elapsed"}
_WEEKDAYS = ("Saturday", "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday")  # serial 0 is a Saturday
_BARE = set("$-+()!^&'~{}<>= £€¥x")  # what stands for itself without quotes
_HOLDS = {
    "<": lambda x, n: x < n, "<=": lambda x, n: x <= n, ">": lambda x, n: x > n, ">=": lambda x, n: x >= n,
    "=": lambda x, n: x == n, "<>": lambda x, n: x != n,
}  # fmt: skip


class _Section:
    """One of the parts a format code has between its semicolons: a list of (kind, text), the kind one of literal,
    fill, digit, point, comma, exponent, general, text (@) and those of a date, and the condition it is for."""

    def __init__(self, tokens):
        self.parts, self.condition, self.languages, self.decimals = [], None, set(), 0
        for token in tokens:
            self._read(token)
        self.kinds = {kind for kind, _ in self.parts}
        self.of_dates = bool(self.kinds & _OF_A_DATE)
        if self.of_dates:
            self._check_date()
            self._tell_minutes()
        elif "mark" in self.kinds:  # a fraction's /
            raise _Unread

    def _read(self, token):
        first, add = token[0], self.parts.append
        if first == '"' and len(token) > 1:
            add(("literal", token[1:-1]))
        elif first == "[" and len(token) > 1:
            condition, sign = _CONDITION.fullmatch(token), _SIGN.fullmatch(token)
            if condition is not None and self.condition is None:
                self.condition = (condition.group(1), float(condition.group(2)))
            elif sign is not None and not (sign.group(2) or "").upper().startswith("F"):  # F800: the system's own date
                add(("literal", sign.group(1)))
                self.languages.add(sign.group(2))
            elif _ELAPSED.fullmatch(token):
                self._add_seconds("elapsed", _ELAPSED.fullmatch(token))
            elif token.lower() not in _COLOURS:
                raise _Unread
        elif first == "\\" and len(token) == 2:
            add(("literal", token[1]))
        elif first == "_" and len(token) == 2:
            add(("literal", " "))
        elif first == "*" and len(token) == 2:
            add(("fill", token[1]))
        elif token.lower() == "general":
            add(("general", ""))
        elif token in ("E+", "E-"):
            add(("exponent", token[1]))
        elif token in ("0", "#", "?"):
            add(("digit", token))
        elif token in (".", ",", "@", "%"):
            add(({".": "point", ",": "comma", "@": "text", "%": "percent"}[token], token))
        elif token.lower() == "am/pm" or token in ("A/P", "a/p"):
            add(("half", token if len(token) == 3 else "AM/PM"))
        elif first.lower() in _UNITS:
            add((_UNITS[first.lower()], token.lower()))
        elif first in "sS":
            self._add_seconds("second", _SECONDS.fullmatch(token))
        elif token in ("/", ":"):
            add(("mark", token))
        elif token in _BARE:
            add(("literal", token))
        else:
            raise _Unread  # one Excel may refuse

    def _add_seconds(self, kind, found):
        """Seconds, or time beyond a day, with the decimals after them: three at most."""
        decimals = len(found.group(2) or "")
        if decimals > 3 or (self.decimals and decimals):
            raise _Unread
        self.decimals = max(self.decimals, decimals)
        self.parts.append((kind, found.group(1).lower() + "." * bool(decimals)))

    def _check_date(self):
        """A date's part of a format has no digits, and names in English. With [h], [m] or [s] it shows the smaller
        units of time alone: what else stands beside those does not show as itself (recorded)."""
        if self.kinds & {"digit", "exponent", "percent", "general", "text"} or not self.languages <= _ENGLISH:
            raise _Unread
        beyond = [text for kind, text in self.parts if kind == "elapsed"]
        if beyond:
            larger = {"h": {"hour"}, "m": {"hour", "month"}, "s": {"hour", "month", "second"}}[beyond[0][0]]
            if len(beyond) > 1 or self.kinds & (larger | {"year", "day", "half"}):
                raise _Unread

    def _tell_minutes(self):
        """Which m is minutes: the first after an hour, whatever stands between, and the one a second follows with no
        other part of a date between; the first after a second, unless minutes stood before that. The rest are months."""
        waiting, last = False, None
        for i, (kind, text) in enumerate(self.parts):
            if kind == "month" and len(text) <= 2 and waiting:
                self.parts[i], waiting = ("minute", text), False
            elif kind == "hour" or (kind == "elapsed" and text[0] == "h"):
                waiting = True
            elif kind == "second":
                if last is not None and self.parts[last][0] == "month" and len(self.parts[last][1]) <= 2:
                    self.parts[last] = ("minute", self.parts[last][1])
                waiting = last is None or self.parts[last][0] != "minute"
            if self.parts[i][0] in _OF_A_DATE - {"half"}:
                last = i
        self.kinds = {kind for kind, _ in self.parts}
        if "elapsed" in self.kinds and "month" in self.kinds:
            raise _Unread


def _split(code):
    out = [[]]
    for token in _TOKEN.findall(code):
        if token == ";":
            out.append([])
        else:
            out[-1].append(token)
    return out


def section_count(code):
    """How many sections a format code has: more than four is no format."""
    return len(_split(code))


@lru_cache(maxsize=2048)
def _sections(code):
    """The sections of a format code: those for numbers (one to three), and the one for text or None."""
    sections = [_Section(tokens) for tokens in _split(code)]
    if len(sections) > 4:
        raise _Unread
    of_text = sections.pop() if len(sections) == 4 or "text" in sections[-1].kinds else None
    if any("text" in s.kinds for s in sections) or (of_text and of_text.kinds - {"literal", "fill", "text"}):
        raise _Unread
    return sections, of_text


def _read(code):
    try:
        return _sections(code)
    except _Unread:
        return None


def shown(x, code=None, fills=False):
    """The text a number shows in a column with room for it, or None where that is not known. A fill (* ) takes the
    rest of the column's width, which no text can give: None, or with `fills` (TEXT) nothing."""
    try:
        sections, _of_text = _sections("General" if code is None else code)
        if not sections:  # a format of text alone (@): a number shows as General
            return ("-" if x < 0 else "") + _general(abs(x))
        section, minus = _choose(sections, x)
        if "fill" in section.kinds and not fills:
            return None
        return _dated(section, x) if section.of_dates else _written(section, abs(x), minus)
    except _Unread:
        return None


def shows_a_date(x, code):
    """Whether a number shows as a date or a time by a format code: the section for it has letters of one."""
    read = _read(code) if code else None
    try:
        return read is not None and bool(read[0]) and _choose(read[0], x)[0].of_dates
    except _Unread:
        return False


def is_no_date(x, code):
    """Whether a number shows by a format of dates and is none: below 0, or past the year 9999. TEXT is #VALUE!
    there, and a cell shows # to its full width."""
    return shows_a_date(x, code) and not _in_calendar(x)


def shown_of_text(text, code=None, fills=False):
    """What text shows under a number format: itself, or what the format's part for text makes of it. None where
    that is not known."""
    if code is None:
        return text
    read = _read(code)
    if read is None:  # a format not read shows text as it is, unless it has a part for text
        return text if "@" not in code and section_count(code) < 4 else None
    of_text = read[1]
    if of_text is None:
        return text
    if "fill" in of_text.kinds and not fills:
        return None
    return "".join(text if kind == "text" else part for kind, part in of_text.parts if kind != "fill")


def has_text_section(code):
    """Whether a format says how text shows."""
    read = _read(code)
    return read is None or read[1] is not None


# ---------------------------------------------------------------------------------------------- which part, and its sign
def _choose(sections, x):
    """The section a number shows by, and whether it adds a minus of its own: not where the section is for negative
    numbers alone, which writes its own."""
    conditions = [s.condition for s in sections]
    if not any(conditions):
        if len(sections) == 1:
            return sections[0], x < 0
        if x < 0:
            return sections[1], False
        return sections[2 if x == 0 and len(sections) == 3 else 0], False
    if conditions[0] is None or (len(sections) == 3 and conditions[2]):
        raise _Unread
    if len(sections) == 1:  # the numbers its condition leaves out show as General
        sections, conditions = [*sections, _Section(["General"])], [*conditions, None]
    if _HOLDS[conditions[0][0]](x, conditions[0][1]):
        return sections[0], _adds_minus(x, conditions[0])
    if len(sections) == 3 or conditions[1]:
        second = conditions[1] or ("<", 0.0)
        if _HOLDS[second[0]](x, second[1]):
            return sections[1], _adds_minus(x, second)
        if len(sections) == 2:
            raise _Unread  # no part of the format is for this number
    if x < 0:  # the rest: for negative numbers alone when what came before took all others
        above = [n for op, n in filter(None, conditions) if op in (">", ">=")]
        if above and min(above) <= 0:
            if len(sections) == 3:
                raise _Unread
            return sections[1], False
    return sections[-1], x < 0


def _adds_minus(x, condition):
    op, n = condition
    negative_alone = (op == "<" and n <= 0) or (op in ("<=", "=") and n < 0)
    return x < 0 and not negative_alone


# ------------------------------------------------------------------------------------------------- one section written out
def _general(x):
    """A number of General, its sign apart: at most 11 characters. Rounded to the decimals there is room for, or with
    an exponent where its whole part is too long, or where it is below 0.0001 and has more than 9 decimals."""
    if x == 0:
        return "0"
    number = Decimal(repr(fifteen(x)))
    if number >= Decimal("0.0001"):
        whole = len(str(int(number)))
        text = _plain(_rounded(number, max(0, 10 - whole))) if whole <= 11 else ""
        if 0 < len(text) <= 11:
            return text
    elif -number.normalize().as_tuple().exponent <= 9:
        return _plain(number)
    exponent = number.adjusted()
    for _again in range(2):  # rounding may carry into another digit
        digits = 5 if abs(exponent) < 100 else 4
        mantissa = _rounded(number.scaleb(-exponent), digits)
        if mantissa < 10:
            break
        exponent += 1
    return f"{_plain(mantissa)}E{'-' if exponent < 0 else '+'}{abs(exponent):02d}"


def _plain(number):
    text = format(number, "f")
    return text.rstrip("0").rstrip(".") if "." in text else text


def _rounded(number, decimals):
    """Rounded half away from zero, as Excel shows a number."""
    with localcontext() as ctx:
        ctx.prec = 700
        return number.quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)


def _written(section, x, minus):
    """The text of a number, given without its sign, under one section."""
    parts = section.parts
    if "general" in section.kinds:
        if section.kinds - {"general", "literal", "fill"} or sum(kind == "general" for kind, _ in parts) > 1:
            raise _Unread
        number, zero = {next(i for i, p in enumerate(parts) if p[0] == "general"): _general(x)}, False
    elif "digit" in section.kinds:
        number, zero = _digits(section, x)
    else:
        if section.kinds & {"point", "comma", "exponent"}:
            raise _Unread
        number, zero = {}, False
    text = "".join(number.get(i, "") if kind in _OF_A_NUMBER else part for i, (kind, part) in enumerate(parts)
                   if kind != "fill")  # fmt: skip
    return "-" + text if minus and not zero else text


_OF_A_NUMBER = {"digit", "point", "comma", "exponent", "general"}


def _digits(section, x):
    """What stands in place of each digit, point, comma and exponent of a section, {its place: text}, and whether
    the number shows as zero, which takes no minus."""
    parts = section.parts
    places = [i for i, (kind, _) in enumerate(parts) if kind == "digit"]
    points = [i for i, (kind, _) in enumerate(parts) if kind == "point"]
    exponents = [i for i, (kind, _) in enumerate(parts) if kind == "exponent"]
    if len(points) > 1 or len(exponents) > 1:
        raise _Unread
    end = exponents[0] if exponents else len(parts)
    point = points[0] if points else None
    whole = [i for i in places if i < (end if point is None else point)]
    decimals = [i for i in places if point is not None and point < i < end]
    if (not whole and not decimals) or (point is not None and (point > end or (whole and point < whole[-1]))):
        raise _Unread
    last = decimals[-1] if decimals else point if point is not None else whole[-1]
    run = range(whole[-1] + 1 if whole else point, last + 1)  # nothing else may stand among the decimals
    before_point = [i for i in run if parts[i][0] == "comma"]
    if any(parts[i][0] not in ("digit", "point", "comma") for i in run) or any(i > point for i in before_point):
        raise _Unread
    after = last + 1
    while after < len(parts) and parts[after][0] == "comma":
        after += 1
    thousands = len(before_point) + after - last - 1
    between = [i for i in range(whole[0], whole[-1]) if parts[i][0] == "comma"] if whole else []
    if len(between) + thousands != sum(kind == "comma" for kind, _ in parts):
        raise _Unread
    percents = sum(kind == "percent" for kind, _ in parts)
    number = Decimal(repr(fifteen(x)))
    if exponents:
        if thousands or between or percents:
            raise _Unread
        return _scientific(parts, number, whole, point, decimals, exponents[0], places)
    with localcontext() as ctx:
        ctx.prec = 700
        number = number.scaleb(2 * percents - 3 * thousands)
    rounded = _rounded(number, len(decimals))
    digits = str(int(rounded)) if int(rounded) else ""
    out = _whole_digits(parts, whole, bool(between), digits) if whole else {}
    out.update(_decimals(parts, point, decimals, rounded))
    if not whole:  # .00: the whole digits all the same
        out[point] = digits + out[point]
    return out, rounded == 0


def _whole_digits(parts, whole, grouped, digits):
    """The digits before the point, each in its place from the right, those left over in the first. A place with no
    digit is 0 for 0, a space for ?, and nothing for #."""
    codes = "".join(parts[i][1] for i in whole)
    if not re.fullmatch(r"(#*|\?*)0*", codes):
        raise _Unread
    apart = whole[-1] - whole[0] + 1 != len(whole) + sum(parts[i][0] == "comma" for i in range(whole[0], whole[-1]))
    if grouped:
        if apart:
            raise _Unread
        digits = digits.zfill(codes.count("0"))
        text = f"{int(digits):0{len(digits) + (len(digits) - 1) // 3},}" if digits else ""
        return {whole[0]: text.rjust(len(codes) + (len(codes) - 1) // 3) if "?" in codes else text}
    out, left = {}, digits
    for n, i in enumerate(reversed(whole), 1):
        if n == len(whole):
            digit, left = left, ""
        else:
            digit, left = left[-1:], left[:-1]
        out[i] = digit or {"0": "0", "?": " ", "#": ""}[parts[i][1]]
    return out


def _decimals(parts, point, places, rounded):
    """The point and the digits after it: # shows no zero at the end, and ? a space for one."""
    if point is None:
        return {}
    codes = "".join(parts[i][1] for i in places)
    if not re.fullmatch(r"0*(#*|\?*)", codes):
        raise _Unread
    digits = format(rounded, "f").partition(".")[2]
    kept = max(len(digits.rstrip("0")), codes.count("0"))
    out = {point: "."}
    for n, i in enumerate(places):
        out[i] = digits[n] if n < kept else {"?": " ", "#": ""}[codes[n]]
    return out


def _scientific(parts, number, whole, point, decimals, mark, places):
    """0.00E+00, and ##0.0E+0, whose exponent goes in steps of its three whole digits."""
    codes = "".join(parts[i][1] for i in whole)
    of_exponent = [i for i in places if i > mark]
    if not re.fullmatch(r"#*0*", codes) or not whole or whole[-1] - whole[0] + 1 != len(whole) or not of_exponent:
        raise _Unread
    if number == 0 and codes not in ("0", "##0"):
        raise _Unread
    if any(parts[i][1] != "0" for i in of_exponent) or of_exponent[-1] - mark != len(of_exponent):
        raise _Unread
    if mark != (decimals[-1] if decimals else point if point is not None else whole[-1]) + 1:
        raise _Unread
    step, exponent = len(whole), 0
    if number:
        exponent = number.adjusted() // step * step
    mantissa = _rounded(number.scaleb(-exponent), len(decimals))
    if mantissa >= 10**step:  # rounding carried into another digit
        exponent += step
        mantissa = _rounded(number.scaleb(-exponent), len(decimals))
    out = {whole[0]: str(int(mantissa)).zfill(codes.count("0")) if number else "0" * step}
    out.update(_decimals(parts, point, decimals, mantissa))
    sign = "-" if exponent < 0 else "+" if parts[mark][1] == "+" else ""
    out[mark] = f"E{sign}{abs(exponent):0{len(of_exponent)}d}"
    return out, number == 0


# --------------------------------------------------------------------------------------------------------- dates and times
def _in_calendar(x):
    return x >= 0 and math.floor(x * 86400 + 0.5) < (LAST_DAY + 1) * 86400


def _dated(section, x):
    """The text of a date or a time. Its time is rounded first, to the second or to the decimals the seconds show, and
    then cut off: 12:29:59.6 is 12:30 under h:mm, 23:59:59.6 the next day. Which way Excel rounds an exact half turns
    on the last binary digits of the number, so there is a text only where both ways show the same."""
    if not _in_calendar(x):
        raise _Unread
    number = Decimal(repr(fifteen(x)))
    unit = 10**section.decimals
    with localcontext() as ctx:
        ctx.prec = 60
        ticks = number * 86400 * unit
        whole = int(ticks)
        apart = ticks - whole - Decimal("0.5")
        unsure = Decimal(1).scaleb(number.adjusted() - 14) * 86400 * unit if number else Decimal(0)
    ways = [whole, whole + 1] if abs(apart) <= unsure else [whole + (apart > 0)]
    texts = {_date_written(section, way, unit) for way in ways}
    if len(texts) > 1:
        raise _Unread
    return texts.pop()


def _date_written(section, ticks, unit):
    seconds, fraction = divmod(ticks, unit)
    serial, second = divmod(seconds, 86400)
    if serial > LAST_DAY:
        raise _Unread
    year, month, day = calendar_day(serial)
    hour, minute = second // 3600, second // 60 % 60
    decimals = f".{fraction:0{section.decimals}d}"
    out = []
    for kind, text in section.parts:
        size = len(text.rstrip("."))
        if kind == "year":
            out.append(f"{year % 100:02d}" if size <= 2 else str(year))
        elif kind == "month":
            out.append(
                _named(month, size, MONTH_NAMES[month - 1].title()) if size != 5 else MONTH_NAMES[month - 1][0].upper()
            )
        elif kind == "day":
            out.append(_named(day, size, _WEEKDAYS[serial % 7]))
        elif kind == "hour":
            out.append(_padded((hour % 12 or 12) if "half" in section.kinds else hour, size))
        elif kind == "minute":
            out.append(_padded(minute, size))
        elif kind == "second":
            out.append(_padded(second % 60, size) + (decimals if text.endswith(".") else ""))
        elif kind == "elapsed":
            total = seconds // {"h": 3600, "m": 60, "s": 1}[text[0]]
            out.append(f"{total:0{size}d}" + (decimals if text.endswith(".") else ""))
        elif kind == "half":
            half = ("AM", "PM")[hour >= 12] if text == "AM/PM" else ("A", "P")[hour >= 12]
            out.append(half.lower() if text == "a/p" else half)
        elif kind != "fill":
            out.append(text)
    return "".join(out)


def _padded(n, size):
    return f"{n:02d}" if size > 1 else str(n)


def _named(n, size, name):
    """A day or a month: in digits, by the first three letters of its name, or by all of it."""
    return _padded(n, size) if size <= 2 else name[:3] if size == 3 else name
