"""How a value shows as text under a number format: what a cell shows of it, what a filter and Find match, and what
TEXT gives. Numbers for now: a format of dates, times or fractions is not read. Written to Excel's recorded answers
(tests/parity, modules TShow1 to TShow3); where those leave the text open there is none, and the caller stops."""

import re
from decimal import ROUND_HALF_UP, Decimal, localcontext
from functools import lru_cache

from .values import fifteen


class _Unread(Exception):
    """A format code, or a number under it, whose text is not known."""


# "text", [colour], [condition] or [$sign-language], an escaped \\x, a space as wide as x (_x), a fill (*x)
_TOKEN = re.compile(r'"[^"]*"|\[[^\]]*\]|\\.|[_*].|(?i:general)|E[-+]|.', re.S)
_COLOURS = {"[black]", "[blue]", "[cyan]", "[green]", "[magenta]", "[red]", "[white]", "[yellow]"}
_CONDITION = re.compile(r"\[(<=|>=|<>|<|>|=)(-?\d+(?:\.\d+)?)\]")
_SIGN = re.compile(r"\[\$([^\]-]*)(?:-([0-9A-Fa-f]{1,4}))?\]")  # a longer number names other digits too
_BARE = set("$-+()!^&'~{}<>= £€¥x")  # what stands for itself without quotes
_HOLDS = {
    "<": lambda x, n: x < n, "<=": lambda x, n: x <= n, ">": lambda x, n: x > n, ">=": lambda x, n: x >= n,
    "=": lambda x, n: x == n, "<>": lambda x, n: x != n,
}  # fmt: skip


class _Section:
    """One of the parts a format code has between its semicolons: a list of (kind, text), the kind one of literal,
    fill, digit, point, comma, exponent, general and text (@), and the condition it is for."""

    def __init__(self, tokens):
        self.parts, self.condition = [], None
        for token in tokens:
            self._read(token)
        self.kinds = {kind for kind, _ in self.parts}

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
        elif token in _BARE:
            add(("literal", token))
        else:
            raise _Unread  # a letter of a date, a fraction's /, or one Excel may refuse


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
        return _written(section, abs(x), minus)
    except _Unread:
        return None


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
