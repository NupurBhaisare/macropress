"""Range.Find, FindNext, FindPrevious and Replace, as recorded from Excel (tests/parity, module TFind).

Find goes through a range's cells by rows or by columns, from the cell after `After` (the top-left cell when left out)
round to `After` itself, for text that matches What whole or in part, with Excel's wildcards (* ? and ~ before either)
and without regard to case unless MatchCase. LookIn:=xlValues reads what a cell shows, as Range.Text has it, and passes
over hidden rows and columns; xlFormulas reads what the formula bar shows (the formula, or a constant as typed: 50% for
a percentage) and passes over only the rows a filter hides. A cell that shows nothing is found by "" alone.

Excel keeps LookIn, LookAt and SearchOrder from one Find to the next, at the keyboard too, and from Replace, which sets
LookIn to formulas; MatchCase it does not keep. A run knows only what its own macros set: a Find that leaves out one
the run has not set is worked out with each value it may have (formulas or values, whole or part, rows or columns), and
answered only where they agree.
"""

import re
from decimal import Decimal

from ..errors import VBANotImplemented, VBARuntimeError
from ..numfmt import is_date_format, is_time_format
from ..values import EMPTY, NOTHING, default_value, format_double, to_bool, to_long
from . import tables
from .addresses import col_letters

LOOK_IN = {-4123: "formulas", -4163: "values"}  # xlFormulas, xlValues
LOOK_AT = {1: "whole", 2: "part"}  # xlWhole, xlPart
ORDER = {1: "rows", 2: "columns"}  # xlByRows, xlByColumns
EVERY = {"lookin": ("formulas", "values"), "lookat": ("whole", "part"), "order": ("rows", "columns")}


class FindState:
    """What a run's Finds leave for the next: the settings Excel keeps (None where the run has set none), and the last
    Find's own, which FindNext and FindPrevious go on with."""

    def __init__(self):
        self.kept = dict.fromkeys(EVERY)
        self.last = None  # (what, {setting: the values it may have}, match_case)


def _given(v):
    return v is not None and default_value(v) is not EMPTY


def _on(v):
    return _given(v) and to_bool(v)


def _setting(state, name, value, table):
    """The values a setting may have for this Find: the one given (which Excel keeps), else the one kept, else all."""
    if _given(value):
        code = to_long(value)
        if code not in table:
            raise VBANotImplemented(f"Find's {name} {code}")
        state.kept[name] = table[code]
        return (table[code],)
    return (state.kept[name],) if state.kept[name] else EVERY[name]


def _text_of(what):
    """What to look for, as text: a number as Excel writes it, TRUE or FALSE."""
    v = default_value(what)
    if v is EMPTY:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)) and not isinstance(v, Decimal):
        return format_double(float(v))
    if isinstance(v, str) and len(v) <= 255:
        return v
    raise VBANotImplemented(f"Find or Replace given {type(v).__name__} {v!r} to look for (a Date is matched as shown)")


def _regex(text, case, shortest=False):
    """What matches text: * any run of characters (the shortest, where Replace finds the parts it replaces), ? one,
    and ~ before either (or ~) that character itself."""
    out, i = [], 0
    while i < len(text):
        ch = text[i]
        if ch == "~" and i + 1 < len(text) and text[i + 1] in "*?~":
            out.append(re.escape(text[i + 1]))
            i += 2
            continue
        out.append((".*?" if shortest else ".*") if ch == "*" else "." if ch == "?" else re.escape(ch))
        i += 1
    return re.compile("".join(out), re.DOTALL | (0 if case else re.IGNORECASE))


def _pattern(text, whole, case):
    regex = _regex(text, case)
    return regex.fullmatch if whole else regex.search


def _bare(code):
    """A number format without its quoted text and the characters escaped in it."""
    return re.sub(r'"[^"]*"|\\.', "", code or "")


def edit_text(rng_type, sheet, r, c):
    """What the formula bar shows for a cell: its formula, or a constant as typed. A percentage shows as 50% (recorded);
    a date or time as the machine's regional settings write it, which is not modelled, nor a fraction or E+ format."""
    cell = sheet.get_cell(r, c)
    v = sheet.raw_value(r, c) if cell.formula is None else None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        code = _bare(cell.numfmt)
        if is_date_format(cell.numfmt) or is_time_format(cell.numfmt) or "/" in code or re.search(r"(?i)e[+-]", code):
            raise VBANotImplemented(
                f"what the formula bar shows for {sheet.name}!{col_letters(c)}{r}, in the number format {cell.numfmt}"
            )
        if "%" in code:
            return format_double(float(v) * 100) + "%"
    return rng_type(sheet, r, c, r, c).get_formula()


def _held(rng):
    """The cells of the range that hold something, and whether some of its cells hold nothing."""
    sheet = rng.sheet
    r1, c1, r2, c2 = rng.rect
    held = []
    for r, row in sheet.rows.items():
        if r1 <= r <= r2:
            held += [
                (r, c) for c, cell in row.items() if c1 <= c <= c2 and not (cell.value is None and cell.formula is None)
            ]
    return held, len(held) < (r2 - r1 + 1) * (c2 - c1 + 1)


def _passed_over(sheet, r, c, lookin):
    """Whether Find passes over a cell: in values, one of a hidden row or column; in formulas, one of a row a filter
    hides (recorded)."""
    if lookin == "values":
        return r in sheet.hidden_rows or c in sheet.hidden_cols
    if not sheet.in_filter_mode() or r not in sheet.hidden_rows:
        return False
    if r in sheet.manual_hidden:
        raise VBANotImplemented("Find in formulas, with a filter on, over a row hidden by hand (unverified)")
    return True


def _matches_in(rng, r, c, lookin, matches):
    """Whether the cell's text matches: in formulas, the formula bar's; in values, what the cell shows. A formatted
    number that may not fit its column shows its text or a run of #: where both match, or neither, it is known."""
    sheet = rng.sheet
    if lookin == "formulas":
        return matches(edit_text(type(rng), sheet, r, c))
    try:
        return matches(sheet.shown_text(r, c))
    except VBANotImplemented:
        cell, v = sheet.get_cell(r, c), sheet.raw_value(r, c)
        if not isinstance(v, (int, float)) or isinstance(v, bool) or cell.numfmt in (None, "General"):
            raise
        whole = matches(sheet.cell_text(r, c))
        if whole != any(matches("#" * k) for k in range(1, 256)):
            raise
        return whole


def _start(rng, after):
    """Where the search starts after: a cell of the range (else error 13, recorded), its top-left cell when left out."""
    if after is None:  # left out (an empty cell given is a cell)
        return rng.r1, rng.c1
    if not isinstance(after, type(rng)) or after.sheet is not rng.sheet or (after.r1, after.c1) != (after.r2, after.c2):
        raise VBARuntimeError(13, "Type mismatch")
    if not (rng.r1 <= after.r1 <= rng.r2 and rng.c1 <= after.c1 <= rng.c2):
        raise VBARuntimeError(13, "Type mismatch")
    return after.r1, after.c1


def _search(rng, text, lookin, lookat, order, case, start, previous):
    """The cell found with one value of each setting, or None."""
    by_columns = order == "columns"
    held, some_empty = _held(rng)
    if text == "":
        if lookat == "part" or some_empty:
            raise VBANotImplemented('Find of "" in part of cells, or among empty cells (unverified)')
        matches = lambda s: s == ""  # noqa: E731 - the one cell text "" finds
    else:
        pattern = _pattern(text, lookat == "whole", case)
        matches = lambda s: s != "" and pattern(s) is not None  # noqa: E731 - * finds no cell that shows nothing
    key = (lambda rc: (rc[1], rc[0])) if by_columns else (lambda rc: rc)
    cells, s = sorted(held, key=key), key(start)
    if previous:
        ordered = [rc for rc in reversed(cells) if key(rc) < s] + [rc for rc in reversed(cells) if key(rc) >= s]
    else:
        ordered = [rc for rc in cells if key(rc) > s] + [rc for rc in cells if key(rc) <= s]
    for r, c in ordered:  # the first that matches: what a cell after it shows does not count
        if not _passed_over(rng.sheet, r, c, lookin) and _matches_in(rng, r, c, lookin, matches):
            return r, c
    return None


def _found(rng, text, settings, case, start, previous):
    """The cell found, the same with every value the settings may have; else the run stops."""
    results = {
        _search(rng, text, lookin, lookat, order, case, start, previous)
        for lookin in settings["lookin"]
        for lookat in settings["lookat"]
        for order in settings["order"]
    }
    if len(results) > 1:
        names = {"lookin": "LookIn", "lookat": "LookAt", "order": "SearchOrder"}
        open_ = ", ".join(names[name] for name, values in settings.items() if len(values) > 1)
        raise VBANotImplemented(
            f"Find leaving out {open_}: what it finds turns on the setting Excel kept from the last Find (made at the "
            "keyboard, perhaps), which a run cannot know"
        )
    if len(settings["lookin"]) > 1:
        rng.app.note("FIND-SETTINGS-OPEN", "LookIn")
    found = results.pop()
    return NOTHING if found is None else type(rng)(rng.sheet, found[0], found[1], found[0], found[1])


def find(rng, what, after, lookin, lookat, order, direction, match_case, match_byte, search_format):
    rng._single_sheet_target("Find")
    if _on(search_format) or _on(match_byte):
        raise VBANotImplemented("Find with SearchFormat or MatchByte")
    if _given(lookin) and to_long(lookin) not in LOOK_IN:
        raise VBANotImplemented("Find in comments")
    state = rng.app.find
    text = _text_of(what)
    settings = {
        "lookin": _setting(state, "lookin", lookin, LOOK_IN),
        "lookat": _setting(state, "lookat", lookat, LOOK_AT),
        "order": _setting(state, "order", order, ORDER),
    }
    case = _on(match_case)
    previous = _given(direction) and to_long(direction) == 2
    state.last = (text, settings, case)
    return _found(rng, text, settings, case, _start(rng, after), previous)


def find_again(rng, after, previous):
    """FindNext and FindPrevious: the last Find's What and settings, from the cell after (or before) `after`."""
    rng._single_sheet_target("FindNext")
    if rng.app.find.last is None:
        raise VBANotImplemented("FindNext or FindPrevious with no Find before it in the run (Excel goes on from the "
                                "last Find, made at the keyboard perhaps)")  # fmt: skip
    text, settings, case = rng.app.find.last
    return _found(rng, text, settings, case, _start(rng, after), previous)


def replace(rng, what, replacement, lookat, order, match_case, match_byte, search_format, replace_format, version):
    """Range.Replace: in each cell's formula-bar text, the parts that match What (the shortest a * can take: recorded),
    or the whole that does, made Replacement, and the cell written again as if typed (a number, a formula). Rows a
    filter hides are passed over (recorded). True. Excel keeps LookAt and SearchOrder from it, and LookIn as
    formulas."""
    rng._single_sheet_target("Replace")
    if _on(search_format) or _on(replace_format) or _on(match_byte) or _given(version):
        raise VBANotImplemented("Replace with SearchFormat, ReplaceFormat, MatchByte or FormulaVersion")
    sheet, state = rng.sheet, rng.app.find
    text, new = _text_of(what), _text_of(replacement)
    if "~" in new or _regex(text, True).fullmatch(""):  # what may match nothing: "" or * (unverified)
        raise VBANotImplemented(f"Replace of {text!r} with {new!r} (unverified)")
    if sheet.protects():
        raise VBANotImplemented("Replace on a protected sheet (unverified)")
    r1, c1, r2, c2 = rng.rect
    if any(r1 <= r <= r2 for r in sheet.manual_hidden & sheet.hidden_rows) or any(
        c1 <= c <= c2 for c in sheet.hidden_cols
    ):
        raise VBANotImplemented("Replace over rows or columns hidden by hand (unverified)")
    looks = _setting(state, "lookat", lookat, LOOK_AT)
    _setting(state, "order", order, ORDER)  # kept; what Replace does turns not on it
    state.kept["lookin"] = "formulas"
    case, book = _on(match_case), sheet.book
    whole, parts = _regex(text, case).fullmatch, _regex(text, case, shortest=True)
    outcomes = set()
    for look in looks:
        changes = []
        for r, c in sorted(_held(rng)[0]):
            if _passed_over(sheet, r, c, "formulas"):
                continue
            shown = edit_text(type(rng), sheet, r, c)
            after = (new if whole(shown) else shown) if look == "whole" else parts.sub(lambda m: new, shown)
            if after == shown:
                continue
            if (r, c) in sheet.spill_owner or (r, c) in sheet.array_cells or book.is_dynamic(sheet, r, c):
                raise VBANotImplemented("Replace in a dynamic array or an array formula (unverified)")
            changes.append(((r, c), after))
        outcomes.add(tuple(changes))
    if len(outcomes) > 1:
        raise VBANotImplemented("Replace leaving out LookAt: what it replaces turns on the setting Excel kept from the "
                                "last Find or Replace, which a run cannot know")  # fmt: skip
    changes = outcomes.pop()
    with tables.held(book):
        for (r, c), after in changes:
            type(rng)(sheet, r, c, r, c).let_formula(after)
    tables.replaced(sheet, [at for at, _ in changes])
    return True
