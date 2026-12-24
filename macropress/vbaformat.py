"""VBA's Format: the text of a value under a format. It reads a format its own way, which is not the way a cell's
number format is read (showing.py): the first place, date letter or @ in it makes all of it a format of numbers, of
dates or of text, and what belongs to the other two kinds then stands for itself. Written to Excel's recorded answers
(tests/parity, modules TFmt1 to TFmt7). Names, dates and the currency are those of US regional settings."""

import calendar
import datetime as dt
import math
import re
from decimal import ROUND_HALF_UP, Decimal, localcontext
from functools import lru_cache

from .errors import VBANotImplemented, VBARuntimeError
from .values import (
    EMPTY,
    EPOCH,
    LAST_DAY,
    MONTH_NAMES,
    NULL,
    XLError,
    date_to_serial,
    fifteen,
    note,
    parse_date_text,
    parse_number_text,
    to_str,
    type_mismatch,
)

SHORT_DATE, LONG_DATE, LONG_TIME = "m/d/yyyy", "dddd, mmmm d, yyyy", "h:mm:ss AM/PM"
_NAMED = {
    "currency": "$#,##0.00;($#,##0.00)",
    "fixed": "0.00",
    "standard": "#,##0.00",
    "percent": "0.00%",
    "scientific": "0.00E+00",
    "general date": "c",
    "long date": "dddddd",
    "medium date": "dd-mmm-yy",
    "short date": "ddddd",
    "long time": "ttttt",
    "medium time": "hh:mm AM/PM",
    "short time": "hh:mm",
}
_ANSWERS = {"yes/no": ("Yes", "No"), "true/false": ("True", "False"), "on/off": ("On", "Off")}
_WEEKDAYS = ("Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday")

# "text" (the closing quote may be missing), [anything], \x, a fill *x, a mark of the half of the day, a run of one
# letter of a date as long as it means something, an exponent, and any other character
_PIECE = re.compile(
    r'"[^"]*"?|\[[^\]]*\]?|\\.?|\*.?|(?i:am/pm|a/p|ampm|d{1,6}|m{1,4}|yyyy|yy?|hh?|nn?|ss?|ww?|q|c|t{5}|e[-+])|.', re.S
)
_SINGLE = {"0": "digit", "#": "digit", ".": "point", ",": "comma", "%": "percent", ";": "end", "/": "date", ":": "date",
           "@": "place", "&": "place", "<": "case", ">": "case", "!": "left", "e": "e", "E": "e"}  # fmt: skip
_HALVES = ("am/pm", "a/p", "ampm")
_KIND = {"digit": "number", "point": "number", "date": "date", "hour": "date", "place": "text", "case": "text",
         "left": "text"}  # fmt: skip


def formatted(value, code, first_day=1, first_week=1):
    """Format(value, code): the value, already read out of its cell or object, under the format. A first day or first
    week of 0 is the machine's own, which under US settings is 1."""
    first_day, first_week = first_day or 1, first_week or 1
    if isinstance(value, XLError):
        raise type_mismatch()
    named = code.lower()
    answers = _ANSWERS.get(named)
    if named == "currency":
        note("CURRENCY-TEXT-US")
    form = _read(_NAMED.get(named, code)) if answers is None and named != "general number" else None
    if form is not None and form.kind == "text":
        return _of_text("" if value is EMPTY or value is NULL else to_str(value), form.sections)
    if isinstance(value, str):
        read = _read_text(value, form is not None and form.kind == "date")
        if read is None:
            return value  # text that is neither a number nor a date stays as it is
        value = read
    if value is EMPTY or value is NULL:
        number = form is not None and form.kind == "number"
        return _of_number(Decimal(0), form.sections[3:4]) if number and len(form.sections) > 3 else ""
    if form is not None and form.kind == "none":
        return to_str(value)
    if form is not None and form.kind == "date":
        return _of_date(_serial(value), form.sections[0], first_day, first_week)
    if form is not None:
        return _of_number(_exact(value), form.sections)
    number = -int(value) if isinstance(value, bool) else _serial(value) if isinstance(value, dt.datetime) else value
    return answers[number == 0] if answers else to_str(number)


def _read_text(text, as_date):
    """What a text holds, as Format reads it: True, a number (5% is 0.05) or a date. None for any other text."""
    bare = text.strip()
    if bare.lower() in ("true", "false"):
        return bare.lower() == "true"
    number = parse_number_text(text)
    if number is None and bare.endswith("%") and parse_number_text(bare[:-1]) is not None:
        if not re.fullmatch(r"-?\d+(\.\d+)? ?%", bare):
            raise VBANotImplemented(f"Format of the text {text!r}: whether VBA reads a percentage there is not known")
        return float(bare[:-1]) / 100
    if number is None and "$" in bare and parse_number_text(bare.replace("$", "", 1)) is not None:
        raise VBANotImplemented(f"Format of the text {text!r}: the machine's settings say whether it is an amount")
    if re.fullmatch(r"\d+\.\d+\.\d+", bare) or (as_date and re.fullmatch(r"\d\d?\.\d\d?", bare)):
        raise VBANotImplemented(f"Format of the text {text!r}, which VBA may read as a time")
    return parse_date_text(text) if number is None else number


def _serial(value):
    if isinstance(value, bool):
        return -float(value)
    return date_to_serial(value) if isinstance(value, dt.datetime) else float(value)


def _exact(value):
    """A number as Format rounds it: a Double to 15 significant digits, a whole number or a Currency as it is."""
    if isinstance(value, bool):
        return Decimal(-int(value))
    if isinstance(value, (int, Decimal)):
        return Decimal(value)
    return Decimal(repr(fifteen(_serial(value))))


# ------------------------------------------------------------------------------------------------------- reading a format
class _Form:
    """A format read: its kind (number, date, text, or none for one that says nothing) and its sections, each a tuple
    of (kind of piece, its text)."""

    def __init__(self, kind, sections):
        self.kind, self.sections = kind, sections


@lru_cache(maxsize=512)
def _read(code):
    pieces = []
    texts = _PIECE.findall(code)
    for text in texts:
        first = text[0]
        if first == '"':
            pieces.append(("literal", text[1:].removesuffix('"')))
        elif first == "\\" and len(text) > 1:
            pieces.append(("literal", text[1]))
        elif first in "[*\\":
            pass  # a colour or any other bracket, a fill, a \ with nothing after it: nothing is shown
        elif len(text) == 1 and first in _SINGLE:
            pieces.append((_SINGLE[first], text))
        elif text[0] in "eE":
            pieces.append(("exponent", text))
        else:
            pieces.append(("date" if len(text) > 1 or first in "dmyhnswqcDMYHNSWQC" else "literal", text))
    if all(text[0] == "[" and text[-1] == "]" for text in texts):
        return _Form("none", ((),))
    kind = next((_KIND[k] for k, _ in pieces if k in _KIND), "number")
    if kind == "number":
        pieces = _marks_of_numbers(pieces, texts[-1:] in (["e"], ["E"]))
    if kind == "date":
        pieces = _hours_of_dates(pieces)
    sections = [[]]
    for k, text in pieces:
        if k == "end":
            sections.append([])
        else:
            sections[-1].append((k, text) if kind == "number" or _KIND.get(k) == kind else ("literal", text))
    return _Form(kind, tuple(tuple(s) if any(k != "comma" for k, _ in s) else () for s in sections))


def _marks_of_numbers(pieces, ends_in_e):
    """The pieces of a format of numbers. A comma, a % and an exponent stand for themselves until the first place or
    point of the whole format, its earlier sections included, and a second exponent of a section always does. An E at
    the very end is an exponent with no sign, and shows nothing."""
    out, begun, exponent = [], False, False
    for k, text in pieces:
        begun = begun or k in ("digit", "point")
        if k == "end":
            exponent = False
        elif k in ("comma", "percent", "exponent") and (not begun or (k == "exponent" and exponent)):
            k = "literal"
        exponent = exponent or k == "exponent"
        out.append((k, text))
    return out[:-1] if ends_in_e and begun and not exponent else out


def _hours_of_dates(pieces):
    """The pieces of a format of dates. A mark of the half of the day makes the last hour before it, and each hour
    after it, one of twelve; an hour further back keeps its 24."""
    marks = [i for i, (k, text) in enumerate(pieces) if k == "date" and text.lower() in _HALVES]
    hours = [i for i, (k, text) in enumerate(pieces) if k == "date" and text[0] in "hH"]
    if not marks or not hours:
        return pieces
    if len(marks) > 1:
        raise VBANotImplemented("Format with hours and more than one AM/PM")
    first = max((i for i in hours if i < marks[0]), default=0)
    return [("hour", text) if i in hours and i >= first else (k, text) for i, (k, text) in enumerate(pieces)]


# --------------------------------------------------------------------------------------------------------------- numbers
class _Places:
    """One section of a format of numbers: its parts in order, and what its marks do to the number."""

    def __init__(self, section):
        self.parts, self.whole, self.decimals = [], [], []
        self.point = self.exponent = None
        self.percents = self.thousands = 0
        self.grouped = False
        self.exponent_digits = 1
        commas, run = 0, None  # the places straight after the exponent
        for kind, text in section:
            at = len(self.parts)
            if self.exponent is not None and kind in ("digit", "point"):
                if run is None or kind == "point":
                    raise VBANotImplemented("Format with more places after an exponent")
                run += text
                self.exponent_digits = min(max(run.rfind("0") + 1, 1), 3)
                continue
            run = None
            if kind == "comma":
                commas += self.point is None and self.exponent is None
                continue
            if kind == "digit":
                if self.point is None:
                    self.grouped, commas = self.grouped or commas > 0, 0
                (self.whole if self.point is None else self.decimals).append(at)
            elif kind == "point" and self.point is None:
                self.point = at
            elif kind == "percent":
                self.percents += 1
            elif kind == "exponent":
                if not (self.whole or self.decimals):
                    raise VBANotImplemented("Format with an exponent and no places before it")
                self.exponent, run = at, ""
            self.parts.append((kind, text))
        self.thousands = commas
        self.has_places = bool(self.whole or self.decimals)


@lru_cache(maxsize=512)
def _places(section):
    return _Places(section)


def _of_number(x, sections):
    """A number under its section: the second is for one below zero, which then gets no minus, the third for zero, and
    an empty one leaves it to the first. One that rounds to zero is shown as zero is."""
    minus = x < 0
    chosen = 0
    if minus and len(sections) > 1 and sections[1]:
        chosen, minus = 1, False
    elif x == 0 and len(sections) > 2 and sections[2]:
        chosen = 2
    if not sections[chosen]:
        return ""
    text, zero = _number_written(_places(sections[chosen]), abs(x))
    if zero and x != 0:
        if _places(sections[0]).exponent is not None:
            raise VBANotImplemented("Format of a number that rounds to zero, passed on to a section with an exponent")
        return _of_number(Decimal(0), sections)
    return "-" + text if minus else text


def _number_written(places, x):
    """The text of a number without its sign, and whether its places show it as zero."""
    with localcontext() as ctx:
        ctx.prec = 700
        x = x.scaleb(2 * places.percents - 3 * places.thousands)
        exponent = 0
        if places.exponent is not None and x:
            exponent = x.adjusted() + 1 - len(places.whole)
        x = x.scaleb(-exponent)
        step = Decimal(1).scaleb(-len(places.decimals))
        rounded = x.quantize(step, rounding=ROUND_HALF_UP)
        full = Decimal(1).scaleb(len(places.whole))
        if places.exponent is not None and rounded >= full:  # rounding carried into another digit
            exponent += 1
            rounded = x.scaleb(-1).quantize(step, rounding=ROUND_HALF_UP)
    whole, _, decimals = format(rounded, "f").partition(".")
    whole = whole.lstrip("0")
    shown = _whole_shown(places, whole) | _decimals_shown(places, decimals)
    if places.point is not None and not places.whole:
        shown[places.point] = whole + "."
    if places.exponent is not None:
        mark = places.parts[places.exponent][1]
        sign = "-" if exponent < 0 else mark[1].replace("-", "")
        shown[places.exponent] = f"{mark[0]}{sign}{abs(exponent):0{places.exponent_digits}d}"
    text = "".join(shown.get(i, part) for i, (_, part) in enumerate(places.parts))
    return text, places.has_places and not rounded


def _whole_shown(places, digits):
    """What each whole place shows. The first has all the digits there are no places for; from the first 0 on, and in
    a format with an exponent, a place with no digit shows 0."""
    out, places_left, zeros = {}, len(places.whole), places.exponent is not None
    digits = digits.rjust(places_left)
    for i in places.whole:
        zeros = zeros or places.parts[i][1] == "0"
        places_left -= 1
        taken = len(digits) - places_left
        text, digits = digits[:taken], digits[taken:]
        if text == " ":
            text = "0" if zeros else ""
        if places.grouped:
            left = range(places_left + len(text) - 1, places_left - 1, -1)  # how many digits follow each of these
            text = "".join(d + ("," if n and n % 3 == 0 else "") for d, n in zip(text, left, strict=True))
        out[i] = text
    return out


def _decimals_shown(places, digits):
    """What each decimal place shows. After the last digit that is not zero, the zero of a # waits for the next 0 and
    is written there, whatever stands between; where none follows it is not shown."""
    out, waiting, last = {}, "", len(digits.rstrip("0"))
    for n, i in enumerate(places.decimals):
        waiting += digits[n]
        shows = n < last or places.parts[i][1] == "0"
        out[i], waiting = (waiting, "") if shows else ("", waiting)
    return out


# --------------------------------------------------------------------------------------------------------- dates and times
def _of_date(serial, section, first_day, first_week):
    """A date under a format. Half a second is added to it and the rest of its last second cut off, in Double as VBA
    does, so which way an exact half goes turns on the last binary digits of the number, as in VBA."""
    if not -657434 <= serial < LAST_DAY + 1:  # 1 January 100 to 31 December 9999
        raise VBARuntimeError(6, "Overflow")
    serial += math.copysign(0.5 / 86400, serial)
    day = math.trunc(serial)  # a time counts on from its day before 1900 too: -1.25 is 29 December 1899, 06:00
    second = math.floor(abs(serial - day) * 86400)
    try:
        moment = EPOCH + dt.timedelta(days=day, seconds=second)
    except OverflowError:
        raise VBANotImplemented("Format of the last half second of the year 9999") from None
    return _date_written(moment, section, first_day, first_week)


def _date_written(d, section, first_day=1, first_week=1):
    out, before = [], ""  # the last part of a date before this one
    for kind, text in section:
        low = text.lower()
        if kind == "literal" or low in "/:":
            out.append(text)
            continue
        letter, size = low[0], len(low)
        if low in _HALVES:
            half = "AM" if d.hour < 12 else "PM"
            half = half[0] if low == "a/p" else half
            out.append(half.lower() if text[0] == "a" and low != "ampm" else half)
        elif letter == "d" and size > 4:
            out.append(_own(d, SHORT_DATE if size == 5 else LONG_DATE))
        elif letter == "d":
            out.append(_named(d.day, size, _WEEKDAYS[d.isoweekday() % 7]))
        elif letter == "m" and before == "h" and size <= 2:  # after the hour these are the minutes
            out.append(_padded(d.minute, size))
        elif letter == "m":
            out.append(_named(d.month, size, MONTH_NAMES[d.month - 1].title()))
        elif letter == "y":
            out.append(str(d.timetuple().tm_yday) if size == 1 else f"{d.year:04d}"[-size:])
        elif letter == "h":
            out.append(_padded((d.hour % 12 or 12) if kind == "hour" else d.hour, size))
        elif letter in "ns":
            out.append(_padded(d.minute if letter == "n" else d.second, size))
        elif letter == "w":
            out.append(str(_into_week(d, first_day) + 1 if size == 1 else _week(d, first_day, first_week)))
        elif letter == "q":
            out.append(str((d.month + 2) // 3))
        elif letter == "t":
            out.append(_own(d, LONG_TIME))
        else:
            out.append(_general_date(d))
        before = letter
    return "".join(out)


def _own(d, code):
    """A date in one of the machine's own formats."""
    note("DATE-TEXT-US")
    return _date_written(d, _read(code).sections[0])


def _general_date(d):
    """The date, the time, or both: a date with no time shows none, a time on day 0 no date."""
    timed = (d.hour, d.minute, d.second) != (0, 0, 0)
    dated = d.date() != EPOCH.date()
    return " ".join([_own(d, SHORT_DATE)] * dated + [_own(d, LONG_TIME)] * (timed or not dated))


def _into_week(d, first_day):
    """The days of a date's week before it, the week starting on first_day (1 for Sunday)."""
    return (d.isoweekday() - first_day + 1) % 7


def _week(d, first_day, first_week):
    """The week of the year: the first is the one that holds 1 January (1), has at least four days of the year (2) or
    is whole (3). A day before the first is in the last week of the year before. One mistake of VBA's is kept: with (2),
    the first day of a leap year's first week, when it is still December, is said to be in week 53."""

    def start(year):
        new_year = dt.date(year, 1, 1)
        into = _into_week(new_year, first_day)
        counts = {2: into <= 3, 3: into == 0}.get(first_week, True)
        return new_year.toordinal() - into + (0 if counts else 7)

    day = d.toordinal()
    if first_week == 2 and d.year < 9999 and day >= start(d.year + 1) + calendar.isleap(d.year + 1):
        return 1
    return (day - start(d.year if day >= start(d.year) else d.year - 1)) // 7 + 1


def _padded(n, size):
    return f"{n:02d}" if size > 1 else str(n)


def _named(n, size, name):
    """A day or a month: in digits, by the first three letters of its name, or by all of it."""
    return _padded(n, size) if size <= 2 else name[:3] if size == 3 else name


# ------------------------------------------------------------------------------------------------------------------ text
def _of_text(text, sections):
    """Text under a format: each @ and & takes a character. The places fill from the right, a @ left over showing a
    space, and what there is no place for comes at the end; with a ! the last characters fill them from the left, and
    the rest is dropped. The second section is for text of no length."""
    if not text:
        if len(sections) < 2:
            return ""
        sections = sections[1:]
    section = sections[0]
    marks = {part for kind, part in section if kind == "case"}
    if len(marks) == 1:
        text = text.lower() if marks == {"<"} else text.upper()
    size = sum(kind == "place" for kind, _ in section)
    if any(kind == "left" for kind, _ in section):
        kept, rest = text[max(len(text) - size, 0) :], ""
        filled = iter([*kept, *[None] * (size - len(kept))])
    else:
        filled, rest = iter([*[None] * (size - len(text)), *text[:size]]), text[size:]
    out = []
    for kind, part in section:
        if kind == "place":
            character = next(filled)
            out.append((" " if part == "@" else "") if character is None else character)
        elif kind == "literal":
            out.append(part)
    return "".join(out) + rest
