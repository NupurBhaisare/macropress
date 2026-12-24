"""Number formats: the ones Excel knows by number, what VBA reads from a cell that has one, and which format a
write leaves in a cell that already has one. Checked against Excel (tests/parity)."""

import functools
import re

from .errors import VBANotImplemented, VBARuntimeError

# The formats Excel knows by number, as VBA's NumberFormat gives them under US regional settings.
BUILTIN_FORMATS = {
    0: "General",
    1: "0",
    2: "0.00",
    3: "#,##0",
    4: "#,##0.00",
    5: "$#,##0_);($#,##0)",
    6: "$#,##0_);[Red]($#,##0)",
    7: "$#,##0.00_);($#,##0.00)",
    8: "$#,##0.00_);[Red]($#,##0.00)",
    9: "0%",
    10: "0.00%",
    11: "0.00E+00",
    12: "# ?/?",
    13: "# ??/??",
    14: "m/d/yyyy",
    15: "d-mmm-yy",
    16: "d-mmm",
    17: "mmm-yy",
    18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM",
    20: "h:mm",
    21: "h:mm:ss",
    22: "m/d/yyyy h:mm",
    37: "#,##0_);(#,##0)",
    38: "#,##0_);[Red](#,##0)",
    39: "#,##0.00_);(#,##0.00)",
    40: "#,##0.00_);[Red](#,##0.00)",
    41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    42: '_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    44: '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
    45: "mm:ss",
    46: "[h]:mm:ss",
    47: "mm:ss.0",
    48: "##0.0E+0",
    49: "@",
}
TEXT = "@"
DATE, TIME, DATE_AND_TIME = BUILTIN_FORMATS[14], BUILTIN_FORMATS[19], BUILTIN_FORMATS[22]
CURRENCY, CURRENCY_CENTS, CURRENCY_VALUE = BUILTIN_FORMATS[6], BUILTIN_FORMATS[8], BUILTIN_FORMATS[7]
SCIENTIFIC = BUILTIN_FORMATS[11]
REGIONAL = "a number format of the region Excel runs in, number "


def builtin_code(format_id):
    """The code of a number format the file gives no code for: one Excel knows by number. Some of those numbers mean
    a format that depends on the region Excel runs in (East Asian dates); a cell so formatted is not read."""
    return BUILTIN_FORMATS.get(format_id) or f"{REGIONAL}{format_id}"


# What a number format shows as it stands: "text", [colour] or [condition], an escaped \\x, a _x space, a *x fill.
_LITERALS = re.compile(r'"[^"]*"|\[[^\]]*\]|\\.|_.|\*.')
_SECTIONS = re.compile(rf"(?:{_LITERALS.pattern}|[^;])+")
_FIRST_SECTION = re.compile(rf"(?:{_LITERALS.pattern}|[^;])*")
_DATE_PARTS = re.compile(r"y+|d+|m+|h+|s+", re.I)


def vba_code(code):
    """A format code of the file as VBA gives it: a $ that stands bare in one is a dollar sign as it stands (\\$),
    not the currency sign of the regional settings that Excel's own currency formats have."""
    return re.sub(r'("[^"]*"|\[[^\]]*\]|\\.|_.|\*.)|\$', lambda m: m.group(1) or "\\$", code)


def _letters(code):
    """The first section of a format code without its literals, colours and conditions, and [h] as the hours it is."""
    return _LITERALS.sub("", re.sub(r"(?i)\[(h+|s+)\]", r"\1", code)).split(";")[0]


def is_date_format(code):
    """Whether VBA reads a number so formatted as a Date: its format shows a day, a month or a year. A format of
    hours, minutes and seconds alone (h:mm, [h]:mm:ss, mm:ss) reads as a Double."""
    if not code or code in ("General", TEXT):
        return False
    if code.startswith(REGIONAL):
        raise VBANotImplemented(f"reading a cell formatted with {code}")
    first = _letters(code)
    first = re.sub(r"(?i)am/pm|a/p|(?<=s)\.0+", "", first)  # ss.00 is seconds, not digits
    if re.search(r"[0#?]", first):
        return False
    parts = [p[0].lower() for p in _DATE_PARTS.findall(first)]
    for i, part in enumerate(parts):
        minutes = part == "m" and (parts[i - 1 : i] == ["h"] or parts[i + 1 : i + 2] == ["s"])
        if part in "yd" or (part == "m" and not minutes):
            return True
    return False


def has_a_date(code):
    """Whether any section of a format shows a day, a month or a year (0;d/m/yy, e): what counts as a date where a formula
    takes the format of a cell it reads, though VBA reads the value by the first section alone (is_date_format)."""
    sections = _SECTIONS.findall(code)
    return any(is_date_format(section) or re.search(r"(?i)e(?![+-])", _letters(section)) for section in sections)


def is_time_format(code):
    """Whether a format shows a time of day and no date (h:mm, h:mm:ss AM/PM): what a fill counts on by hours."""
    if not code or code in ("General", TEXT) or is_date_format(code):
        return False
    first = _letters(code)
    return not re.search(r"[0#?]", first) and bool(re.search(r"[hs]", first, re.I))


_SIGN_WRITTEN_OUT = re.compile(r'\[\$[^\]-]+(-[^\]]*)?\]|"[^"]*[$€£¥₹][^"]*"|\\[$€£¥₹]|[€£¥₹]')


def writes_a_currency_sign(code):
    """Whether a format writes a currency sign out as text, where Excel's own currency formats leave it to the
    regional settings: "$"#,##0.00, [$€-407] #,##0.00, £0.00."""
    return bool(code) and _SIGN_WRITTEN_OUT.search(code) is not None


def is_currency_format(code):
    """Whether VBA reads a number so formatted as a Currency: its format has the currency sign of the regional
    settings, as Excel's own Currency and Accounting formats do ($#,##0.00). A sign written out in the format
    ("$"#,##0.00, [$€-407]) does not count."""
    return bool(code) and "$" in _LITERALS.sub("", code)


# Excel's own formats by what they are for. A write that brings a format of another kind (a date into a cell of
# percentages) replaces one of these; it leaves a plain number format (0.00, #,##0) or one made by hand in place.
_KINDS = {"currency": (5, 6, 7, 8), "percent": (9, 10), "scientific": (11, 48), "fraction": (12, 13),
          "date": (14, 15, 16, 17, 22), "time": (18, 19, 20, 21, 45, 46, 47), "accounting": (41, 42, 43, 44)}  # fmt: skip
KIND = {BUILTIN_FORMATS[i]: kind for kind, ids in _KINDS.items() for i in ids}


@functools.lru_cache(maxsize=1024)
def kind_of(code):
    """What a format is for, by its first section: one of the kinds above, "text" when it writes no number of its own
    (@, General" kg", ;;;), or None for a plain number (0.00), which one with a currency sign other than the regional
    settings' written bare is too (£0.00). Worked out from what Excel does with some 120 codes."""
    if code in KIND:
        return KIND[code]
    first = _FIRST_SECTION.match(code).group()
    signs = [t for t in _LITERALS.findall(first) if t[0] in "[*"]
    bare = re.sub(r"(?i)am/pm|a/p|(?<=s)\.0+", "", _letters(code))
    currency = "$" in bare or any(re.match(r"\[\$[^\]-]", t) for t in signs)
    fill = any(t[0] == "*" for t in signs)
    if "general" in bare.lower():
        return "currency" if currency else "text"
    if "@" in bare:
        return "text"
    if re.search(r"(?i)[ymdhs]|e(?![+-])", bare):
        return "date" if has_a_date(first) else "time"
    if not re.search(r"[0#?]", bare):
        return "text"
    if currency:
        return "accounting" if fill else "currency"
    if re.search(r"(?i)e[+-]", bare):
        return "scientific"
    return "fraction" if "/" in bare else "percent" if "%" in bare else "accounting" if fill else None


def after_entry(cell, entry):
    """The number format a cell has after a write: `cell` is the one it had, `entry` the one the value brings (a
    Date's m/d/yyyy, the 0% of "5%", what a formula takes from the cells it reads; None for a plain number or text).
    None stands for General. A cell formatted as Text here is one that takes a value all the same: a cell that is not
    the first of the range written."""
    if entry is None or entry == cell:
        return cell
    if cell is None:
        return entry
    kind = kind_of(entry)
    if kind is None:
        return cell  # the #,##0 of "1,234": only a General cell takes it
    return entry if cell == TEXT or KIND.get(cell, kind) != kind else cell


# --- a format code a macro gives (Range.NumberFormat = "...")
_ENTERED_TOKEN = re.compile(r'"[^"]*"?|\[[^\]]*\]?|\\.|[_*].|(?i:am/pm)|[eE][-+]|.', re.S)
_COLOURS = {c.lower(): c for c in ("Black", "Blue", "Cyan", "Green", "Magenta", "Red", "White", "Yellow")}
_CONDITION = re.compile(r"\[(?:<=|>=|<>|<|>|=)-?\d+(?:\.\d+)?\]")
_ELAPSED = re.compile(r"\[(?:h+|m+|s+)\]", re.I)
# What stands in a code as it is: digits and their separators, the text sign, and the literals Excel keeps unquoted
_KEPT = set("0123456789#?.,%@ $-+/():£;")
_DATE_LETTERS = set("ymdhsYMDHS")


def entered(code):
    """The number format a cell has once a macro gives it `code`, as NumberFormat then reads it, or None for General.
    Excel keeps most codes as given and writes a few its own way: General, the letters of dates in lower case, AM/PM
    and colours ([Red]) as it spells them, "$" as a bare $. A code it cannot read is error 1004. A code with letters
    it reads as more than that (abc becomes \abbc) is not modelled."""
    if not code or code.lower() == "general":
        return None
    out, sections = [], 1
    for token in _ENTERED_TOKEN.findall(code):
        first = token[0]
        if first == '"':
            if len(token) == 1 or not token.endswith('"'):
                raise VBARuntimeError(1004, "Unable to set the NumberFormat property of the Range class")
            out.append("$" if token == '"$"' else token)
        elif first == "[":
            if not token.endswith("]"):
                raise VBARuntimeError(1004, "Unable to set the NumberFormat property of the Range class")
            inner = token[1:-1]
            if inner.lower() in _COLOURS:
                out.append(f"[{_COLOURS[inner.lower()]}]")
            elif inner.startswith("$") or _CONDITION.fullmatch(token):
                out.append(token)
            elif _ELAPSED.fullmatch(token):
                out.append(token.lower())
            else:
                raise VBANotImplemented(f"the number format {code!r}: how Excel reads {token} is not modelled")
        elif first in "\\_*" and len(token) == 2:
            out.append(token)
        elif token.lower() == "am/pm":
            out.append("AM/PM")
        elif token in ("E+", "E-"):
            out.append(token)
        elif token in ("e+", "e-"):
            raise VBARuntimeError(1004, "Unable to set the NumberFormat property of the Range class")
        elif first in _DATE_LETTERS:
            out.append(token.lower())
        elif first in _KEPT:
            sections += token == ";"
            out.append(token)
        else:
            raise VBANotImplemented(f"the number format {code!r}: how Excel reads {token!r} in it is not modelled")
    if sections > 4:
        raise VBARuntimeError(1004, "Unable to set the NumberFormat property of the Range class")
    return "".join(out)
