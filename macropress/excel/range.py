"""Range: reading and writing cells, moving around the sheet, copy and paste, filters and sorting."""

import datetime as dt
import re
from decimal import ROUND_HALF_UP, Decimal

from .. import entry, formula as fx, library
from ..errors import VBANotImplemented, VBARuntimeError
from ..numfmt import (
    CURRENCY_VALUE,
    DATE,
    DATE_AND_TIME,
    TEXT,
    TIME,
    entered,
    is_currency_format,
    is_date_format,
    is_time_format,
    writes_a_currency_sign,
)
from ..values import (
    EMPTY,
    NOTHING,
    NULL,
    Endless,
    VBAArray,
    VBAObject,
    XLError,
    call_bound,
    date_to_serial,
    default_value,
    format_double,
    is_currency,
    is_numeric_value,
    serial_to_date,
    to_currency,
    to_long,
    to_str,
    type_mismatch,
    typed_number,
)
from . import finding, looks, shifting, tables
from .addresses import (
    R1C1Formula,
    area_text,
    col_num,
    formula_to_r1c1,
    moved_references,
    shift_formula,
    written_r1c1,
)
from .areas import blocks, cells_of, overlap, scattered, shown, size
from .constants import MAX_COL, MAX_ROW, PENDING
from .filters import AutoFilterState, BoolCriterion, ValuesCriterion, apply_filter, criterion_from_text, criterion_text
from .storage import Cell

# ---------------------------------------------------------------------------
# Range
# ---------------------------------------------------------------------------


_LINES = {
    "rows": re.compile(r"\$?(\d+)(?::\$?(\d+))?"),
    "columns": re.compile(r"\$?([A-Za-z]{1,3})(?::\$?([A-Za-z]{1,3}))?"),
}


def _counting(start, at, period):
    """A line's values going on by 1 a step: `start` at position `at` of a block of `period` cells, repeated."""
    return lambda p: start + (p - at) // period if (p - at) % period == 0 else None


def _trend(ys):
    """The least-squares line through ys at 0, 1, 2...: what AutoFill continues numbers along."""
    n = len(ys)
    mean_x, mean_y = (n - 1) / 2, sum(ys) / n
    slope = sum((x - mean_x) * (y - mean_y) for x, y in enumerate(ys)) / sum((x - mean_x) ** 2 for x in range(n))
    return lambda p: mean_y + slope * (p - mean_x)


def _check_formula(text):
    """Excel refuses a formula with a number too large to type (1E+308) as it is entered: error 1004. So too one with a
    reference to a deleted sheet (#REF!A1), and one giving SUMIF and the rest what they cannot take (see
    formula.check_entry)."""
    for kind, piece in fx.pieces(text):
        if kind == "gone" or (kind == "num" and typed_number(piece) is None):
            raise VBARuntimeError(1004, "Application-defined or object-defined error")
    fx.check_entry(text)


class Clipboard:
    """What Copy or Cut took: the rows and columns copied, in order (closed up, when several areas were copied, or the
    rows a filter shows), and whether only their values and formats go, formulas as their values, as for the rows a
    filter shows and for several areas (recorded)."""

    def __init__(self, sheet, rows, c1, c2, cut=False, cols=None, values=False):
        self.sheet, self.rows, self.c1, self.c2, self.cut = sheet, rows, c1, c2, cut
        self.cols = list(range(c1, c2 + 1)) if cols is None else cols
        self.values = values
        self.unsure = False  # cells were deleted since, which may have ended the copy


# AutoFill's Type:= and what each does here; others are not modelled
FILL_DEFAULT, FILL_COPY, FILL_SERIES, FILL_FORMATS, FILL_VALUES, FILL_DAYS = 0, 1, 2, 3, 4, 5
# Names Excel counts on in a fill (its lists of months and weekdays, in the language of the machine)
_LISTED = {
    name.lower()
    for full in ("January February March April May June July August September October November December "
                 "Sunday Monday Tuesday Wednesday Thursday Friday Saturday").split()
    for name in (full, full[:3])
}  # fmt: skip


class Range(VBAObject):
    vba_type_name = "Range"

    def __init__(self, sheet, r1, c1, r2, c2, group=None, view="cells", origin=None):
        if r1 > r2:
            r1, r2 = r2, r1
        if c1 > c2:
            c1, c2 = c2, c1
        if r1 < 1 or c1 < 1 or r2 > MAX_ROW or c2 > MAX_COL:
            raise VBARuntimeError(1004, "Application-defined or object-defined error")
        self.sheet = sheet
        self._areas, self._seen = [(r1, c1, r2, c2)], len(sheet.log)
        self.group = group
        self.view = view
        self.origin = origin  # the cell a write here is for, when not the first, and its format: see MultiAreaRange

    @property
    def rect(self):
        if self._seen != len(self.sheet.log) or not self._areas:
            self._catch_up()
        return self._areas[0]

    r1 = property(lambda self: self.rect[0])
    c1 = property(lambda self: self.rect[1])
    r2 = property(lambda self: self.rect[2])
    c2 = property(lambda self: self.rect[3])

    @property
    def areas(self):
        """The rectangles the range is made of, in its order: one, but for a MultiAreaRange."""
        if self._seen != len(self.sheet.log) or not self._areas:
            self._catch_up()
        return list(self._areas)

    def _catch_up(self):
        """The range names the cells it was made for, wherever inserts, deletes and cuts have moved them since; one
        whose cells are all gone is error 424 (recorded). An area of several that is gone is left out."""
        log = self.sheet.log
        while self._seen < len(log) and self._areas:
            moved = log[self._seen]
            self._seen += 1
            now = [moved.follow(self.sheet, area) for area in self._areas]
            if shifting.UNSURE in now:
                self._seen -= 1  # it stays so, whenever it is used
                raise VBANotImplemented(
                    "a range in a variable, after a cut that took part of it or took it to another sheet"
                )
            self._areas = [area for area in now if area is not None]
        self._seen = len(log)
        if not self._areas:
            raise VBARuntimeError(424, "Object required")

    def vba_member(self, name, args=(), kwargs=None):
        self._ready(name)
        return super().vba_member(name, args, kwargs)

    def vba_let_member(self, name, args, kwargs, value):
        self._ready(name)
        return super().vba_let_member(name, args, kwargs, value)

    # what a loop that deletes rows one by one asks of a range, none of which reads a formula's text
    _PLAIN = frozenset("delete value value2 text row column rows columns cells count entirerow address offset resize item "
                       "worksheet parent areas hidden".split())  # fmt: skip

    def _ready(self, name):
        """Before a member is asked of the range: its cells are still there, and formulas have followed the rows
        deleted, unless it is one that does not turn on them."""
        self.areas  # noqa: B018 - error 424 for a range whose cells are gone
        if self.sheet.book._gone is not None and name.lower() not in self._PLAIN:
            self.sheet.book.settle()

    @property
    def app(self):
        return self.sheet.book.app

    def __repr__(self):
        return f"Range({self.sheet.name}!{area_text(*self.rect)})"

    def _single_sheet_target(self, what):
        if self.group and len(self.group) > 1:
            raise VBANotImplemented(f"{what} on a selection while several sheets are grouped (unverified in Excel)")

    # --- values ---
    def _vba_value(self, r, c, value2=False):
        cell = self.sheet.get_cell(r, c)
        if cell is None or cell.value is None:
            return EMPTY
        v = self.sheet.raw_value(r, c)
        if not value2 and isinstance(v, float):  # Value reads a number by its format; Value2 as it is
            if is_date_format(cell.numfmt):
                return serial_to_date(v)
            if is_currency_format(cell.numfmt):
                return to_currency(v)
            if writes_a_currency_sign(cell.numfmt):
                self.app.note("CURRENCY-SIGN-IN-FORMAT", cell.numfmt)
        return v

    def _value(self, value2=False):
        if (self.r1, self.c1) == (self.r2, self.c2):
            return self._vba_value(self.r1, self.c1, value2)
        rows, cols = self.r2 - self.r1 + 1, self.c2 - self.c1 + 1
        if rows * cols > 5_000_000:
            raise VBANotImplemented("reading the value of a very large range")
        arr = VBAArray([(1, rows), (1, cols)])
        for r in range(rows):
            for c in range(cols):
                v = self._vba_value(self.r1 + r, self.c1 + c, value2)
                if v is not EMPTY:
                    arr.set([r + 1, c + 1], v)
        return arr

    def vba_default_get(self):
        return self._value()

    def get_value(self, rangevaluedatatype=None):
        return self._value()

    def get_value2(self):
        return self._value(value2=True)

    def vba_default_let(self, value):
        self.let_value(value)

    def let_value(self, value, rangevaluedatatype=None):
        self._assign(value, plain=False)

    def let_value2(self, value):
        """Value2 writes a Date or a Currency as the bare number: no date format, no rounding to cents."""
        self._assign(value, plain=True)

    def _assign(self, value, plain):
        self._single_sheet_target("writing values")
        self.sheet.check_merged(*self.rect)
        if isinstance(value, Endless):
            value = value.in_cell(self._written_as_text())
        if value is NOTHING or (
            isinstance(value, VBAObject) and value.has_value() is False
        ):  # an object without a value
            raise VBARuntimeError(1004, "Application-defined or object-defined error")
        if (self.r2 - self.r1 + 1) * (self.c2 - self.c1 + 1) > 5_000_000:
            raise VBANotImplemented("writing one value into a very large range")
        areas = self._written_areas()
        if isinstance(value, VBAArray):
            self._guard_contents(areas)
            for r1, c1, r2, c2 in areas:
                self._write_array(value, r1, c1, r2, c2, plain)
                tables.written(self.sheet, (r1, c1, r2, c2), "values")
            return
        v, refused, text = default_value(value), False, self._written_as_text()
        for area in areas:
            if self.sheet.protects() and self.sheet.locks(*area) is not False:
                # a protected sheet: one value written over cells some of which are locked reaches the others
                self.app.note("PROTECTED-SHEET", f"{self.sheet.name}: {area_text(*area)}")
                refused = True
                for r in range(area[0], area[2] + 1):
                    for c in range(area[1], area[3] + 1):
                        if not self.sheet.locked_at(r, c):
                            self._write(v, r, c, r, c, plain, text)
            else:
                self._write(v, *area, plain, text)
                tables.written(self.sheet, area, "values")
        if refused:
            raise VBARuntimeError(1004, "The cell or chart you're trying to change is on a protected sheet")

    def _guard_contents(self, areas):
        """A change on a protected sheet to cells some of which are locked, and some not, is not modelled; to locked
        cells alone it is error 1004."""
        sheet = self.sheet
        if sheet.protects():
            if any(sheet.locks(*area) is None for area in areas):
                raise VBANotImplemented("changing locked and unlocked cells at once on a protected sheet (unverified)")
            sheet.guard("contents", areas)

    def _written_areas(self):
        """The parts of the range that a write or a clear reaches. While a filter hides rows these are the rows shown,
        hidden by the filter or by hand (recorded), each run of them on its own (an array written to the range starts
        again in each); a range whose rows are all hidden is reached whole."""
        sheet = self.sheet
        hidden = sheet.hidden_rows if sheet.in_filter_mode() else ()
        hidden = sorted(r for r in hidden if self.r1 <= r <= self.r2)
        if not hidden or len(hidden) == self.r2 - self.r1 + 1:
            return [self.rect]
        self.app.note("FILTER-WRITES-VISIBLE")
        areas, start = [], self.r1
        for r in [*hidden, self.r2 + 1]:
            if r > start:
                areas.append((start, self.c1, r - 1, self.c2))
            start = r + 1
        return areas

    def _first(self):
        """The cell a value or a formula written to the range is written for."""
        return self.origin[:2] if self.origin else (self.r1, self.c1)

    def _written_as_text(self):
        """Whether one value written to the range stays text in all of it: its first cell is formatted as Text, even
        one a filter hides. If not, the others so formatted take the value as any cell does (recorded)."""
        return (self.origin[2] if self.origin else self.sheet.format_at(self.r1, self.c1)) == TEXT

    def _write(self, v, r1, c1, r2, c2, plain, text):
        """Write one value to every cell of the rectangle, text as it is where `text` (see _written_as_text). A formula
        is the range's first cell's: its relative references move with each other one, which take the format it brings
        there."""
        if plain and isinstance(v, (dt.datetime, Decimal)):
            v = date_to_serial(v) if isinstance(v, dt.datetime) else float(v)
        as_text = self._as_text(v) if text else None
        stored, formula, fmt = (as_text or None, None, None) if as_text is not None else self._to_cell(v)
        if formula is not None and fmt is None:
            fmt = self._format_brought(formula)
        top, left = self._first()
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                moved = formula if formula is None else shift_formula(formula, r - top, c - left)
                self.sheet.put(r, c, stored, moved, fmt)

    def _write_array(self, arr, r1, c1, r2, c2, plain=False):
        if arr.bounds is None:
            raise VBARuntimeError(13, "Type mismatch")
        dims = arr.bounds
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                i, j = r - r1, c - c1
                try:
                    if len(dims) == 2:
                        v = arr.get([dims[0][0] + i, dims[1][0] + j])
                    else:
                        v = arr.get([dims[0][0] + j])
                except VBARuntimeError:
                    v = XLError("#N/A")
                cell = Range(self.sheet, r, c, r, c)  # each cell is written on its own
                cell._write(default_value(v), r, c, r, c, plain, cell._written_as_text())

    def _as_text(self, v):
        """What a cell formatted as Text holds after text or a date is written to it: the text as it is, never read
        as a number, a date or a formula. None for any other value."""
        if not isinstance(v, (str, dt.datetime, Decimal)):
            return None
        if is_currency(v):
            raise VBANotImplemented("writing a Currency to a cell formatted as Text")
        return v if isinstance(v, str) else to_str(v) if isinstance(v, dt.datetime) else None

    def _to_cell(self, v):
        """A VBA value written to a cell -> (stored value, formula, the number format the value brings)."""
        if v is EMPTY or v is NULL:
            return None, None, None
        if isinstance(v, (bool, XLError)):
            return v, None, None
        if is_currency(v):  # a Currency reaches the cell as an amount of money: rounded to cents, formatted as such
            return float(v.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)), None, CURRENCY_VALUE
        if is_numeric_value(v):
            return float(v), None, None
        if isinstance(v, dt.datetime):
            if v.date() == serial_to_date(0).date():
                return date_to_serial(v), None, TIME  # a time on its own
            return date_to_serial(v), None, DATE_AND_TIME if (v.hour, v.minute, v.second) != (0, 0, 0) else DATE
        if isinstance(v, str):
            if v == "":
                self.app.note("WRITE-EMPTY-STRING")
                return None, None, None
            value, formula, fmt = entry.read(v)
            if formula is not None:
                _check_formula(formula)
                formula = self._as_kept(formula, False, self._first())
            return (PENDING if formula is not None else value), formula, fmt
        raise VBARuntimeError(13, "Type mismatch")

    def get_listobject(self):
        """The table the range's first cell is in, or Nothing."""
        from .listobjects import of_range  # noqa: PLC0415 - listobjects imports this module

        return of_range(self)

    def get_name(self):
        """The defined name of just these cells, the first in Excel's order; error 1004 where there is none."""
        return self.sheet.book.name_of(self)

    def let_name(self, value):
        """Range.Name = "x": the workbook's name x, or with "Sheet!x" that sheet's own, refers to the cells."""
        try:
            self.sheet.book.get_names().m_add(to_str(value), self)
        except VBARuntimeError as err:
            raise VBANotImplemented(f"Range.Name = {to_str(value)!r}, which Excel does not take") from err

    def get_formula(self):
        """A formula as Excel keeps it (see _as_kept), or what a cell with no formula holds, as text: TRUE, #N/A, a
        date's number. A dynamic-array formula is shown as a formula that is not one reads it, without the @ that
        one takes as read (see formula.legacy_view). Of several cells, an array of each one's, all text (recorded)."""
        if (self.r1, self.c1) != (self.r2, self.c2):
            return self._each_cell(Range.get_formula)
        cell = self.sheet.get_cell(self.r1, self.c1)
        if cell is None or (cell.formula is None and cell.value is None):
            return ""
        if cell.formula is not None:
            text = fx.display_syntax(cell.formula)
            if self.sheet.book.is_dynamic(self.sheet, self.r1, self.c1):
                text = fx.legacy_view(text)
                if text is None:
                    raise VBANotImplemented(f"Formula of ={fx.display_syntax(cell.formula)}: where its @ goes")
            return "=" + self._shown(text)
        v = self.sheet.raw_value(self.r1, self.c1)
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, float):
            return f"{v:.0f}" if 1e15 <= abs(v) < 1e21 else format_double(v)
        return str(v)

    def _each_cell(self, read):
        """What `read` gives for each cell of the range, as an array from 1, by rows and columns."""
        rows, cols = self.r2 - self.r1 + 1, self.c2 - self.c1 + 1
        if rows * cols > 1_000_000:
            raise VBANotImplemented("reading the formulas of a very large range")
        arr = VBAArray([(1, rows), (1, cols)])
        for i in range(rows):
            for j in range(cols):
                r, c = self.r1 + i, self.c1 + j
                arr.set([i + 1, j + 1], read(Range(self.sheet, r, c, r, c)))
        return arr

    def _write_formula(self, value, dynamic, r1c1=False):
        """A formula for each cell: its relative references move with each cell, as when Excel fills a range. One
        written R1C1 style (FormulaR1C1, or Formula given R1C1 text, which Excel reads too) is each cell's own."""
        text = default_value(value)
        if not isinstance(text, str) or not text.startswith("=") or len(text) == 1:
            return self._assign(value, plain=False)  # Formula = 5, a Date or text: the same as Value
        self._single_sheet_target("writing formulas")
        self.sheet.check_merged(*self.rect)
        if self._written_as_text():
            return self._assign(text, plain=False)
        if r1c1 or written_r1c1(text[1:]):
            r1c1_formula = R1C1Formula(text[1:])

            def at(r, c):
                return self._as_kept(r1c1_formula.a1(r, c), dynamic, (r, c))
        else:
            _check_formula(text[1:])
            top, left = self._first()
            kept = self._as_kept(text[1:], dynamic, (top, left))

            def at(r, c):
                return shift_formula(kept, r - top, c - left)

        _check_formula(at(self.r1, self.c1))
        areas = self._written_areas()
        self._guard_contents(areas)
        brought = self._format_brought(at(*self._first()))
        for r1, c1, r2, c2 in areas:
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    self.sheet.put(r, c, PENDING, at(r, c), brought, dynamic=dynamic)
            tables.written(self.sheet, (r1, c1, r2, c2), "formula")

    def _format_brought(self, formula):
        """The number format `formula`, as the first cell of the range reads it, brings to the cells it is written to
        (see library.entered_format)."""
        book, sheet = self.sheet.book, self.sheet

        def format_of(node):
            try:
                ref_sheet, r, c = book._evaluator(sheet).rect_of(node)[:3]
            except fx._Err:
                return None
            return ref_sheet.format_at(r, c)

        return library.entered_format(formula, format_of)

    def let_formula(self, value):
        """Formula: a formula that returns one value (an array result gives its top-left value)."""
        self._write_formula(value, dynamic=False)

    def let_formula2(self, value):
        """Formula2: dynamic-array semantics; an array result spills into the cells below and to the right."""
        self._write_formula(value, dynamic=True)

    def get_formula2(self):
        """A formula as a dynamic-array formula reads it: one that is not one shows @ where it takes one value of a
        range or of what a function hands back (see formula.formula2_view)."""
        if (self.r1, self.c1) != (self.r2, self.c2):
            raise VBANotImplemented("Formula2 of a multi-cell range")
        cell = self.sheet.get_cell(self.r1, self.c1)
        if cell is None or cell.formula is None:
            return self.get_formula()
        text = fx.display_syntax(cell.formula)
        if not self.sheet.book.is_dynamic(self.sheet, self.r1, self.c1):
            text = fx.formula2_view(text, fx.ref_size(self.sheet.book, self.sheet))
            if text is None:
                raise VBANotImplemented(f"Formula2 of ={fx.display_syntax(cell.formula)}: where Excel puts its @")
        return "=" + self._shown(text)

    def _as_kept(self, formula, dynamic, cell):
        """A formula (without its =) given to a cell, as Excel keeps it (see formula.normalized), a defined name and a
        table's written as the workbook has them; in one that is not a dynamic array, without the @ it takes as read."""
        text = self.sheet.book.as_named(fx.normalized(formula, self.sheet.book.find_sheet), self.sheet)
        text = tables.entered(self.sheet.book, text, self.sheet, cell)
        if not dynamic and "@" in text:
            text = fx.legacy_view(text) or text
        return text if dynamic else tables.taking_one(self.sheet.book, text, self.sheet)

    def _shown(self, text):
        """A formula of the range's first cell, as display_syntax gives it, the way a cell of a table shows it."""
        table = tables.table_at(self.sheet, self.r1, self.c1) if "[" in text else None
        return text if table is None else fx.within(text, table.name)

    def get_formular1c1(self):
        """The formula written R1C1 style, as seen from its cell; for a cell with no formula, what Formula gives. Of
        several cells, an array of each one's (recorded)."""
        if (self.r1, self.c1) != (self.r2, self.c2):
            return self._each_cell(Range.get_formular1c1)
        cell = self.sheet.get_cell(self.r1, self.c1)
        if cell is None or cell.formula is None:
            return self.get_formula()
        return "=" + formula_to_r1c1(self._shown(fx.display_syntax(cell.formula)), self.r1, self.c1)

    def get_formula2r1c1(self):
        if (self.r1, self.c1) != (self.r2, self.c2):
            raise VBANotImplemented("Formula2R1C1 of a multi-cell range")
        return self.get_formular1c1()

    def let_formular1c1(self, value):
        self._write_formula(value, dynamic=False, r1c1=True)

    def let_formula2r1c1(self, value):
        self._write_formula(value, dynamic=True, r1c1=True)

    def get_text(self):
        if (self.r1, self.c1) != (self.r2, self.c2):
            raise VBANotImplemented("Text of a multi-cell range")
        return self.sheet.shown_text(self.r1, self.c1)

    def m_calculate(self):
        self.sheet.book.recalc_range(self.sheet, *self.rect)
        return True

    def get_numberformat(self):
        """The cells' number format; Null when they have more than one, in any of the range's areas (recorded)."""
        found = set().union(*(self.sheet.styles_in(*area, 0) for area in self.areas))
        if len(found) > 1:
            return NULL
        code = found.pop() or "General"
        if code in (DATE, DATE_AND_TIME):
            self.app.note("DATE-FORMAT-NAME")
        return code

    def let_numberformat(self, value):
        """A number format for the cells, as Excel reads the code it is given (numfmt.entered). On a filtered sheet it
        reaches the rows the filter shows, as a write does."""
        self._single_sheet_target("setting NumberFormat")
        v = default_value(value)
        if v is NOTHING:
            raise VBARuntimeError(5, "Invalid procedure call or argument")
        if isinstance(v, bool):  # "True" is no format Excel can read
            raise VBARuntimeError(1004, "Unable to set the NumberFormat property of the Range class")
        if isinstance(v, VBAArray):
            raise VBANotImplemented("NumberFormat set from an array")
        code = entered("" if v is EMPTY or v is NULL else to_str(v))
        self.sheet.guard("format")
        for area in self._written_areas():
            self.sheet.restyle(*area, numfmt=code)

    def get_locked(self):
        """Whether the cells are locked, as a protected sheet asks; Null when some are and some are not, in any of the
        range's areas (recorded)."""
        found = set().union(*(self.sheet.styles_in(*area, 1) for area in self.areas))
        return NULL if len(found) > 1 else found.pop()

    def let_locked(self, value):
        self._single_sheet_target("setting Locked")
        v = default_value(value)
        if not isinstance(v, (bool, int, float)) or isinstance(v, VBAArray):
            raise VBARuntimeError(13, "Type mismatch")
        self.sheet.guard("lock")
        for area in self._written_areas():
            self.sheet.restyle(*area, locked=bool(v))

    # --- geometry ---
    def get_row(self):
        return self.r1

    def get_column(self):
        return self.c1

    def get_count(self):
        if self.view == "rows":
            return self.r2 - self.r1 + 1
        if self.view == "columns":
            return self.c2 - self.c1 + 1
        return (self.r2 - self.r1 + 1) * (self.c2 - self.c1 + 1)

    def get_worksheet(self):
        return self.sheet

    def get_areas(self, index=None):
        found = Areas(self)
        return found if index is None else found.get_item(index)

    def get_parent(self):
        return self.sheet

    def get_address(self, rowabsolute=None, columnabsolute=None, referencestyle=None, external=None, relativeto=None):
        if referencestyle is not None and to_long(referencestyle) != 1:  # xlA1
            raise VBANotImplemented("Range.Address in R1C1 style")
        if external is not None and bool(default_value(external)):
            raise VBANotImplemented("Range.Address with External:=True")
        row_abs = rowabsolute is None or bool(default_value(rowabsolute))
        col_abs = columnabsolute is None or bool(default_value(columnabsolute))
        return area_text(*self.rect, row_absolute=row_abs, column_absolute=col_abs)

    def get_cells(self, rowindex=None, columnindex=None):
        if rowindex is None and columnindex is None:
            return Range(self.sheet, *self.rect)
        if columnindex is None:
            if rowindex is NOTHING:
                raise VBARuntimeError(5, "Invalid procedure call or argument")
            i = to_long(rowindex) - 1
            width = self.c2 - self.c1 + 1
            r, c = self.r1 + i // width, self.c1 + i % width
            return Range(self.sheet, r, c, r, c)
        cv = default_value(columnindex)
        if isinstance(cv, str) and ":" in cv:
            raise VBANotImplemented(f"Cells(..., {cv!r})")
        col = lines_within(cv, "columns")[0] if isinstance(cv, str) else to_long(cv)
        r = self.r1 + to_long(rowindex) - 1
        c = self.c1 + col - 1
        return Range(self.sheet, r, c, r, c)

    def vba_index(self, args, kwargs):
        if self.view == "rows" and len(args) == 1:  # still a row: Range("A1:B3").Rows(2).Count is 1
            lo, hi = lines_within(args[0], "rows")
            return Range(self.sheet, self.r1 + lo - 1, self.c1, self.r1 + hi - 1, self.c2, view="rows")
        if self.view == "columns" and len(args) == 1:
            lo, hi = lines_within(args[0], "columns")
            return Range(self.sheet, self.r1, self.c1 + lo - 1, self.r2, self.c1 + hi - 1, view="columns")
        return self.get_cells(*args)

    def get_item(self, rowindex, columnindex=None):
        return self.vba_index([rowindex] if columnindex is None else [rowindex, columnindex], {})

    def vba_iter(self):
        """For Each: the cells (or the rows, or the columns) by their number in the range as it then is, areas in
        turn, so that a loop that deletes the row it is on passes over the next (recorded)."""
        if self.view == "cells" and self.get_count() > 1_000_000:
            raise VBANotImplemented("For Each over a very large range")
        sheet, given = self.sheet, 0
        while True:
            seen, start = len(sheet.log), 0
            for r1, c1, r2, c2 in self.areas:
                across = 1 if self.view == "rows" else c2 - c1 + 1
                size = across if self.view == "columns" else (r2 - r1 + 1) * across
                for i in range(max(given - start, 0), size):
                    given += 1
                    if self.view == "rows":
                        yield Range(sheet, r1 + i, c1, r1 + i, c2)
                    elif self.view == "columns":
                        yield Range(sheet, r1, c1 + i, r2, c1 + i)
                    else:
                        r, c = r1 + i // across, c1 + i % across
                        yield Range(sheet, r, c, r, c)
                    if len(sheet.log) != seen:
                        break
                if len(sheet.log) != seen:
                    break
                start += size
            else:
                return

    def get_rows(self, rowindex=None):
        rows = Range(self.sheet, *self.rect, view="rows")
        return rows if rowindex is None else rows.vba_index([rowindex], {})

    def get_columns(self, columnindex=None):
        cols = Range(self.sheet, *self.rect, view="columns")
        return cols if columnindex is None else cols.vba_index([columnindex], {})

    def get_offset(self, rowoffset=0, columnoffset=0):
        dr, dc = to_long(rowoffset or 0), to_long(columnoffset or 0)
        return Range(self.sheet, self.r1 + dr, self.c1 + dc, self.r2 + dr, self.c2 + dc)

    def get_resize(self, rowsize=None, columnsize=None):
        rows = to_long(rowsize) if rowsize is not None else self.r2 - self.r1 + 1
        cols = to_long(columnsize) if columnsize is not None else self.c2 - self.c1 + 1
        if rows < 1 or cols < 1:
            raise VBARuntimeError(1004, "Application-defined or object-defined error")
        return Range(self.sheet, self.r1, self.c1, self.r1 + rows - 1, self.c1 + cols - 1)

    def get_entirerow(self):
        return Range(self.sheet, self.r1, 1, self.r2, MAX_COL, view="rows")

    def get_entirecolumn(self):
        return Range(self.sheet, 1, self.c1, MAX_ROW, self.c2, view="columns")

    def get_hidden(self):
        if self.view == "cells" and ((self.c1, self.c2) == (1, MAX_COL) or (self.r1, self.r2) == (1, MAX_ROW)):
            raise VBANotImplemented('Hidden of whole rows or columns named as cells (Range("7:7")), not as Rows')
        whole = self._whole()
        if whole == "rows":
            return all(r in self.sheet.hidden_rows for r in range(self.r1, self.r2 + 1))
        if whole == "columns":
            return all(c in self.sheet.hidden_cols for c in range(self.c1, self.c2 + 1))
        raise VBARuntimeError(1004, "Unable to get the Hidden property of the Range class")

    def _whole(self):
        """Whether the range is whole rows or whole columns ("rows", "columns" or None). The whole sheet is both: its
        columns where Columns or EntireColumn gave it, else its rows."""
        rows, columns = (self.c1, self.c2) == (1, MAX_COL), (self.r1, self.r2) == (1, MAX_ROW)
        if rows and not (columns and self.view == "columns"):
            return "rows"
        return "columns" if columns else None

    def let_hidden(self, value):
        """Hide whole rows or columns, as Rows, Columns, EntireRow or EntireColumn give them: Range("7:7").Hidden is
        error 1004, as is a Union of rows, which hides none, or of columns (recorded), and any range that is not whole
        rows or columns."""
        hide = bool(default_value(value))
        if self.view == "cells":
            raise VBARuntimeError(1004, "Unable to set the Hidden property of the Range class")
        whole = self._whole()
        if whole == "rows":
            self.sheet.guard("rows")
            target, rng = self.sheet.hidden_rows, range(self.r1, self.r2 + 1)
        elif whole == "columns":
            self.sheet.guard("columns")
            target, rng = self.sheet.hidden_cols, range(self.c1, self.c2 + 1)
        else:
            raise VBARuntimeError(1004, "Unable to set the Hidden property of the Range class")
        if target is self.sheet.hidden_rows and not hide:
            self.sheet.show_again(rng)
        for i in rng:
            (target.add if hide else target.discard)(i)
            if target is self.sheet.hidden_rows:
                (self.sheet.manual_hidden.add if hide else self.sheet.manual_hidden.discard)(i)
        self.sheet.changed = True
        if target is self.sheet.hidden_rows:
            self.sheet.book.rows_shown_changed(self.sheet)
        elif hide:
            self.sheet.hid_columns(self.c1, self.c2)

    def get_end(self, direction):
        """Ctrl+arrow from the range's first cell: to the end of the filled cells it is in, or to the next filled
        cell. Hidden rows and columns are passed over as if they were not there."""
        d = to_long(direction)
        if d not in (-4121, -4162, -4161, -4159):  # xlDown, xlUp, xlToRight, xlToLeft
            raise VBARuntimeError(5, "Invalid procedure call or argument")
        sheet = self.sheet.fresh()
        r, c = self.r1, self.c1
        step = 1 if d in (-4121, -4161) else -1
        if d in (-4121, -4162):
            at, last, hidden = r, MAX_ROW if step == 1 else 1, sheet.hidden_rows
            filled_lines = [x for x in sheet.rows if not sheet.is_empty(x, c)]

            def empty(i):
                return sheet.is_empty(i, c)
        else:
            at, last, hidden = c, MAX_COL if step == 1 else 1, sheet.hidden_cols
            filled_lines = [x for x in (sheet.rows.get(r) or {}) if not sheet.is_empty(r, x)]

            def empty(i):
                return sheet.is_empty(r, i)

        def beyond(i):
            """The next line that is shown, or None at the sheet's edge."""
            i += step
            while i != last + step and i in hidden:
                i += step
            return None if i == last + step else i

        nxt = beyond(at)
        if nxt is not None and not empty(at) and not empty(nxt):
            while nxt is not None and not empty(nxt):
                at, nxt = nxt, beyond(nxt)
        else:
            ahead = [x for x in filled_lines if (x > at if step == 1 else x < at) and x not in hidden]
            at = (min if step == 1 else max)(ahead, default=last)
        return Range(sheet, at, c, at, c) if d in (-4121, -4162) else Range(sheet, r, at, r, at)

    def get_currentregion(self):
        return Range(self.sheet, *self.sheet.region(self.r1, self.c1))

    # --- selection ---
    def m_select(self):
        book = self.sheet.book
        if self.sheet is not book.active:
            raise VBARuntimeError(1004, "Select method of Range class failed")
        targets = book.selected if self.sheet in book.selected else [self.sheet]
        if len(targets) > 1:
            self.app.note("GROUP-SELECT-RANGE")
        for s in targets:
            s.sel = list(self.areas)
            s.active_cell = self.areas[0][:2]
        return True

    def m_activate(self):
        book = self.sheet.book
        if self.sheet is not book.active:
            raise VBARuntimeError(1004, "Activate method of Range class failed")
        inside = any(r1 <= self.r1 <= r2 and c1 <= self.c1 <= c2 for r1, c1, r2, c2 in self.sheet.sel)
        if self.r1 == self.r2 and self.c1 == self.c2 and inside:
            self.sheet.active_cell = (self.r1, self.c1)
            return True
        return self.m_select()

    # --- editing ---
    def m_clearcontents(self):
        return self._clear(formats=False)

    def m_clear(self):
        self.app.note("FORMATS-NOT-MODELLED")
        return self._clear(formats=True)

    def _clear(self, formats):
        """ClearContents leaves the cells' number formats; Clear removes them too."""
        targets = [self.sheet]
        if self.group and len(self.group) > 1:
            targets = self.group
            self.app.note("GROUP-CLEARCONTENTS")
        for s in targets:
            s.check_merged(*self.rect)
        areas = self._written_areas() if len(targets) == 1 else [self.rect]
        for s in targets:
            s.guard("contents", areas)
        for s in targets:
            for area in areas:  # on a protected sheet Clear leaves unlocked cells' formats as they are
                s.clear_rect(*area, formats=formats and not s.protects())
                tables.written(s, area, "clear")
        return True

    def m_delete(self, shift=None):
        """The cells go and the rest close up: see shifting.py."""
        return shifting.delete(self, shift)

    def m_insert(self, shift=None, copyorigin=None):
        return shifting.insert(self, shift, copyorigin)

    # --- finding ---
    def m_find(self, what, after=None, lookin=None, lookat=None, searchorder=None, searchdirection=None, matchcase=None,
               matchbyte=None, searchformat=None):  # fmt: skip
        """The first cell that matches, or Nothing: see finding.py."""
        return finding.find(self, what, after, lookin, lookat, searchorder, searchdirection, matchcase, matchbyte,
                            searchformat)  # fmt: skip

    def m_findnext(self, after=None):
        return finding.find_again(self, after, previous=False)

    def m_findprevious(self, after=None):
        return finding.find_again(self, after, previous=True)

    def m_replace(self, what, replacement, lookat=None, searchorder=None, matchcase=None, matchbyte=None,
                  searchformat=None, replaceformat=None, formulaversion=None):  # fmt: skip
        return finding.replace(self, what, replacement, lookat, searchorder, matchcase, matchbyte, searchformat,
                               replaceformat, formulaversion)  # fmt: skip

    def m_autofit(self):
        """AutoFit, of rows or columns (of any other range it is error 1004). Widths and heights are not modelled, but
        what AutoFit does that a macro sees is (recorded): it shows the rows and columns again that were hidden (not
        rows a filter hides), a fitted row leaves the used range, and what numbers show in a fitted column is not
        known."""
        if self.view not in ("rows", "columns"):
            raise VBARuntimeError(1004, "AutoFit method of Range class failed")
        self._single_sheet_target("AutoFit")
        self.app.note("FORMATS-NOT-MODELLED")
        sheet = self.sheet
        if self.view == "columns":
            sheet.guard("columns")
            sheet.show_columns(self.c1, self.c2, True)
            sheet.fit_widths(self.c1, self.c2)
            sheet.looks.restyle(1, self.c1, MAX_ROW, self.c2)
        else:
            sheet.guard("rows")
            sheet.show_rows(self.r1, self.r2, True, "AutoFit")
            sheet.looks.heights(self.r1, self.r2, own=False)
        return True

    # --- how the cells look: not modelled, passed over when the run is told to (looks.py) ---
    def get_font(self):
        return looks.Font(self)

    def get_interior(self):
        return looks.Interior(self)

    def get_borders(self, index=None):
        borders = looks.Borders(self)
        return borders if index is None else borders.vba_index([index], {})

    def m_borderaround(self, linestyle=None, weight=None, colorindex=None, color=None, themecolor=None):
        looks.border_around(
            self, linestyle=linestyle, weight=weight, colorindex=colorindex, color=color, themecolor=themecolor
        )
        return True

    let_horizontalalignment = looks.setting("HorizontalAlignment")
    let_verticalalignment = looks.setting("VerticalAlignment")
    let_orientation = looks.setting("Orientation")
    let_indentlevel = looks.setting("IndentLevel")
    let_addindent = looks.setting("AddIndent")
    let_wraptext = looks.setting("WrapText")
    let_shrinktofit = looks.setting("ShrinkToFit")
    let_readingorder = looks.setting("ReadingOrder")

    def let_columnwidth(self, value):
        """The width passed over; but a width of 0 hides the columns and any other shows them again (recorded)."""
        width = looks.size(self, "ColumnWidth", value, 255)
        self.sheet.guard("columns")
        self.sheet.show_columns(self.c1, self.c2, width > 0)
        if width > 0:  # as a file has it: with the cell's padding
            self.sheet.set_widths(dict.fromkeys(range(self.c1, self.c2 + 1), width + 0.71))
        self.sheet.looks.restyle(1, self.c1, MAX_ROW, self.c2)
        looks.count(self.app, "ColumnWidth")

    def let_rowheight(self, value):
        """The height passed over; but a height of 0 hides the rows and any other shows again those hidden by hand,
        and a row given a height counts in the used range (recorded)."""
        height = looks.size(self, "RowHeight", value, 409.5)
        self.sheet.guard("rows")
        self.sheet.show_rows(self.r1, self.r2, height > 0, "RowHeight")
        if height > 0:
            self.sheet.looks.heights(self.r1, self.r2, own=True)
        looks.count(self.app, "RowHeight")

    def m_copy(self, destination=None):
        """Copy, to a destination or the clipboard. On a filtered sheet only the rows the filter shows are copied, and
        only their values and formats: a formula is pasted as its value (recorded)."""
        self._single_sheet_target("Copy")
        rows = list(range(self.r1, self.r2 + 1))
        hidden = [r for r in rows if r in self.sheet.hidden_rows]
        values = False
        if hidden:
            if self.sheet.in_filter_mode():
                self.app.note("COPY-VISIBLE-IN-FILTER")
                rows = [r for r in rows if r not in self.sheet.hidden_rows]
                values = True
            else:
                self.app.note("COPY-HIDDEN-NO-FILTER")
        return self._copy(Clipboard(self.sheet, rows, self.c1, self.c2, values=values), destination)

    def _copy(self, clip, destination):
        if destination is not None:
            if not isinstance(destination, Range):
                raise VBARuntimeError(424, "Object required")
            destination._paste(clip, "all", True)
            return True
        self.app.clipboard = clip
        return True

    def m_cut(self, destination=None):
        """Cut: with a destination the cells move there now; without one they move when pasted (Worksheet.Paste)."""
        self._single_sheet_target("Cut")
        if destination is None:
            self.app.clipboard = Clipboard(self.sheet, list(range(self.r1, self.r2 + 1)), self.c1, self.c2, cut=True)
            return True
        if not isinstance(destination, Range):
            raise VBARuntimeError(424, "Object required")
        self._move(destination.sheet, destination.r1, destination.c1)
        self.app.clipboard = None
        return True

    def _move(self, dst, tr, tc):
        """Move the cells to dst, their top-left cell at (tr, tc): contents and formats go, the cells left behind are
        empty and General, and every formula and name in the workbook that reads them reads them where they are now
        (see addresses.moved_references). A filter does not keep its hidden rows back."""
        src, book = self.sheet, self.sheet.book
        r1, c1, r2, c2 = self.rect
        landed = (tr, tc, tr + r2 - r1, tc + c2 - c1)
        if landed[2] > MAX_ROW or landed[3] > MAX_COL:
            raise VBARuntimeError(1004, "The copy area and the paste area are not the same size")
        dr, dc = tr - r1, tc - c1
        whole = (c1, c2) == (1, MAX_COL) or (r1, r2) == (1, MAX_ROW)
        self._refuse_move(src, self.rect, dst, landed, whole)
        if src.looks.touches(r1, c1, r2, c2):  # a look passed over moves with the cells: the used range is unknown
            src.looks.unsure = dst.looks.unsure = True
        if not whole and (r2 - r1 + 1) * (c2 - c1 + 1) > 1_000_000:
            raise VBANotImplemented("cutting more than a million cells that are not whole rows or columns")
        src.fresh()
        dst.fresh()
        book.settle()
        cells = {}  # what the cells cut hold, and their styles, before anything moves
        if whole:
            for r, row in src.rows.items():
                for c, cell in row.items():
                    if r1 <= r <= r2 and c1 <= c <= c2:
                        cells[(r, c)] = cell.copy()
        else:
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    cell = src.rows.get(r, {}).get(c)
                    cells[(r, c)] = cell.copy() if cell is not None else Cell(None, None, *src.inherited(r, c))
        cut, dest = (src, r1, c1, r2, c2), (dst, tr, tc)
        by_name = book.find_sheet
        for cell in cells.values():
            if cell.formula is not None:
                cell.formula = moved_references(cell.formula, dst, src, cut, dest, by_name)
        changed = []  # formulas elsewhere that read the cells cut, or the cells they land on
        for sheet in book.sheets:
            for r, row in sheet.rows.items():
                for c, cell in row.items():
                    if cell.formula is not None and not (sheet is src and r1 <= r <= r2 and c1 <= c <= c2):
                        text = moved_references(cell.formula, sheet, sheet, cut, dest, by_name)
                        if text != cell.formula:
                            changed.append((sheet, r, c, text))
        names = [(name, self._moved_name(name.text, cut, dest, by_name)) for name in book.all_names()]
        if (r1, r2) == (1, MAX_ROW):  # whole columns take their widths with them, and leave the sheet's (recorded)
            widths = {c: src.own_widths.get(c) for c in range(c1, c2 + 1)}
            src.set_widths(dict.fromkeys(widths))
            dst.set_widths({c + dc: width for c, width in widths.items()})
        src.vacate(*self.rect)
        dst.clear_rect(*landed, formats=False)
        for (r, c), cell in cells.items():
            dst._store(r + dr, c + dc, cell.value, cell.formula, *cell.style)
            if cell.formula is not None:
                book.register_formula(dst, r + dr, c + dc, cell.formula, False)
        for sheet, r, c, text in changed:
            sheet.rows[r][c].formula = text
            sheet.changed = True
            book.register_formula(sheet, r, c, text, False)
        for name, text in names:
            name.text = text
        cut_rect = self.rect
        book.note_move((src, cut_rect, dst, landed))
        for sheet in {src, dst}:
            sheet.log.append(shifting.CutMoved(src, cut_rect, dst, landed))
        self.app.note("CUT-MOVES-REFERENCES", f"{src.name}!{area_text(*cut_rect)} to {dst.name}!{area_text(*landed)}")
        dst.changed = True
        book.cells_changed(dst, *landed)
        tables.follow_cut(book, cut, dest)
        tables.written(dst, landed, "paste")

    @staticmethod
    def _refuse_move(src, s_rect, dst, landed, whole):
        """What a cut does that is not modelled: on a protected sheet, part of a merged area, a filter's range, a
        table, an array formula, and rows or columns that are hidden or formatted whole."""
        from .addresses import _overlaps  # noqa: PLC0415

        for sheet, rect in ((src, s_rect), (dst, landed)):
            if sheet.protection is not None and not sheet.ui_only:
                raise VBANotImplemented("cutting cells of a protected sheet (unverified)")
            sheet.check_merged(*rect)
            if sheet.autofilter is not None and _overlaps(rect, sheet.autofilter.rect):
                raise VBANotImplemented("cutting cells of a filter's range, or onto them")
            if any(_overlaps(rect, area) for area in (*sheet.spills.values(), *sheet.array_cells.values())):
                raise VBANotImplemented("cutting part of a dynamic array or array formula, or onto one")
            for t in sheet.book.tables.values():
                if t.sheet is sheet and _overlaps(rect, (t.r1, t.c1, t.r2, t.c2)):
                    raise VBANotImplemented("cutting cells of a table, or onto them")
            if whole and (
                any(rect[0] <= r <= rect[2] for r in (*sheet.hidden_rows, *sheet.row_formats))
                or any(rect[1] <= c <= rect[3] for c in (*sheet.hidden_cols, *sheet.styled_cols()))
            ):
                raise VBANotImplemented("cutting whole rows or columns that are hidden or formatted whole")

    @staticmethod
    def _moved_name(ref, cut, dest, by_name):
        text = ref[1:] if ref.startswith("=") else ref
        moved = moved_references(text, None, None, cut, dest, by_name)
        return ref if moved == text else ("=" if ref.startswith("=") else "") + moved

    def m_pastespecial(self, paste=None, operation=None, skipblanks=None, transpose=None):
        clip = self.app.copied()
        if clip is None or clip.cut:  # cells cut are pasted whole, by Worksheet.Paste
            raise VBARuntimeError(1004, "PasteSpecial method of Range class failed")
        self._single_sheet_target("PasteSpecial")
        mode = -4104 if paste is None else to_long(paste)
        if operation is not None and to_long(operation) != -4142:
            raise VBANotImplemented("PasteSpecial with an Operation")
        if skipblanks is not None and bool(default_value(skipblanks)):
            raise VBANotImplemented("PasteSpecial SkipBlanks:=True")
        if transpose is not None and bool(default_value(transpose)):
            raise VBANotImplemented("PasteSpecial Transpose:=True")
        types = {  # Paste:= -> what it pastes, and whether the copied number formats come too
            -4104: ("all", True),  # xlPasteAll
            -4123: ("formulas", False),  # xlPasteFormulas: the destination keeps its number formats
            11: ("formulas", True),  # xlPasteFormulasAndNumberFormats
            -4163: ("values", False),  # xlPasteValues
            12: ("values", True),  # xlPasteValuesAndNumberFormats
            -4122: ("formats", True),  # xlPasteFormats
        }
        if clip.values and mode in (-4123, 11):
            raise VBANotImplemented("pasting formulas copied from a filtered range, or several areas (unverified)")
        if mode == 8:  # xlPasteColumnWidths: nothing of the cells themselves
            if clip.cols != list(range(clip.c1, clip.c2 + 1)):
                raise VBANotImplemented("pasting the widths of columns copied from several areas")
            self.app.note("FORMATS-NOT-MODELLED")
            c2 = max(self.c2, self.c1 + clip.c2 - clip.c1)
            hidden = clip.sheet.hidden_cols & set(range(clip.c1, clip.c2 + 1)) or self.sheet.hidden_cols & set(
                range(self.c1, c2 + 1)
            )
            if hidden or self.sheet.protects():
                raise VBANotImplemented("pasting column widths to or from hidden columns, or onto a protected sheet")
            self._take_widths(clip, self.c1, c2)
            self.sheet.looks.restyle(1, self.c1, MAX_ROW, c2)
            return True
        if mode not in types:
            raise VBANotImplemented(f"PasteSpecial Paste:={mode}")
        self._paste(clip, *types[mode])
        return True

    def _take_widths(self, clip, c1, c2, anchor=None):
        """The columns c1 to c2 take the widths of the copied ones, over and over."""
        widths = [clip.sheet.own_widths.get(c) for c in clip.cols]
        first = c1 if anchor is None else anchor
        self.sheet.set_widths({c: widths[(c - first) % len(widths)] for c in range(c1, c2 + 1)})

    def _paste_area(self, clip):
        """Where a paste lands: the copied block from this range's top-left cell, laid down as many times as the range
        holds it, down and across. A range a whole number of blocks high (or one cell high) and a whole number wide
        (or one cell wide) is filled with blocks; any other takes the block once. A block that would run off the
        sheet is Excel's error 1004."""
        height, width = len(clip.rows), len(clip.cols)
        rows, cols = self.r2 - self.r1 + 1, self.c2 - self.c1 + 1
        if clip.values and (rows, cols) not in ((1, 1), (height, width)):
            raise VBANotImplemented("pasting cells copied from a filtered range, or several areas, over and over")
        down = rows // height if rows % height == 0 else 1 if rows == 1 else None
        across = cols // width if cols % width == 0 else 1 if cols == 1 else None
        if down is None or across is None:
            down = across = 1
        r2, c2 = self.r1 + height * down - 1, self.c1 + width * across - 1
        if r2 > MAX_ROW or c2 > MAX_COL:
            raise VBARuntimeError(1004, "The copy area and the paste area are not the same size")
        return self.r1, self.c1, r2, c2

    def _paste_rows(self, clip, area):
        """The rows of the paste area the paste reaches. One cell copied over several on a filtered sheet goes to
        the rows the filter shows, as a write does; a block of cells lands whole, hidden rows and all."""
        r1, c1, r2, c2 = area
        sheet = self.sheet
        hidden = sheet.hidden_rows if sheet.in_filter_mode() else ()
        hidden = [r for r in hidden if r1 <= r <= r2]
        if not hidden or (r1, c1) == (r2, c2):
            return range(r1, r2 + 1)
        if len(clip.rows) > 1 or len(clip.cols) > 1:
            if (r2 - r1 + 1, c2 - c1 + 1) != (len(clip.rows), len(clip.cols)):
                raise VBANotImplemented("pasting copied cells over and over into a filtered range (unverified)")
            return range(r1, r2 + 1)
        self.app.note("FILTER-WRITES-VISIBLE")
        return [r for r in range(r1, r2 + 1) if r not in hidden]

    def _paste(self, clip, what, numfmts, area=None, anchor=None, rows=None, select=True):
        """Paste the copied cells. what: "all" (formulas, constants and formats), "formulas" (formulas and constants),
        "values" or "formats"; numfmts: whether the copied number formats come too, or the destination keeps its own.
        What a filtered range or several areas gave (clip.values) is pasted as values, formats and all.
        A copied cell brings its number format and lock even when it is empty, and when it has them from its row or
        column. Formats other than those are not modelled. The block is laid over `area` (the paste area by default)
        as often as it fits, the copy's first cell on `anchor` (the area's top-left by default) and on every whole
        block from it; `rows` (all of the area by default) are the rows it reaches."""
        dest, src = self.sheet, clip.sheet
        area = area or self._paste_area(clip)
        r1, c1, r2, c2 = area
        ar, ac = anchor or (r1, c1)
        rows = self._paste_rows(clip, area) if rows is None else rows
        if dest.protects():  # unlocked cells of a protected sheet take what is pasted, but not its formats
            dest.guard("contents", [(r, c1, r, c2) for r in rows])
            if what == "all":
                what, numfmts = "formulas", False
            elif what == "formats" or numfmts:
                raise VBANotImplemented("pasting number formats onto a protected sheet (unverified)")
        height, width = len(clip.rows), len(clip.cols)
        values = what == "values" or clip.values
        place = {c: i for i, c in enumerate(clip.cols)}  # a copied column -> where it is in the copy
        if what in ("all", "formats"):
            self.app.note("FORMATS-NOT-MODELLED")
            if src.looks.touches(min(clip.rows), clip.c1, max(clip.rows), clip.c2) or dest.looks.touches(*area):
                dest.looks.unsure = True  # a look passed over is copied, or covered: what the used range is, unknown
        formats = numfmts or what in ("all", "formats")
        whole_rows = clip.c1 == 1 and clip.c2 == MAX_COL

        def across(offset):
            """The columns of the area where a copied column (its offset in the copy) lands."""
            c = c1 + (ac + offset - c1) % width
            return range(c, c2 + 1, width)

        src.fresh()
        copied = []  # the copied rows as they are now: a paste onto the copied cells must not read what it wrote
        for r in clip.rows:
            cells = {c: cell.copy() for c, cell in src.rows.get(r, {}).items() if c in place}
            if values and any(cell.value is PENDING for cell in cells.values()):
                src.raw_value(r, next(c for c, cell in cells.items() if cell.value is PENDING))  # raises: unknown
            copied.append((r, cells, src.row_style(r)))
        # where a cell with no record still has a style on either sheet, the paste may have to give it one
        styled_src = [place[c] for c in src.styled_cols() if c in place]
        formatted = {c for o in styled_src for c in across(o)}
        formatted |= {c for c in dest.styled_cols() if c1 <= c <= c2}
        col_styles = {sc: src.col_style(sc) for sc in clip.cols}
        if formats and height == MAX_ROW:  # whole columns bring their widths
            self._take_widths(clip, c1, c2, ac)
        whole_cols = formats and height == MAX_ROW and not whole_rows
        if whole_cols:  # the columns' own styles come with them: cells of rows formatted whole need records, no others
            dest._set_col_styles({c: col_styles[sc] for sc, o in place.items() for c in across(o)})
            formatted = set()
        if whole_rows:
            self.app.note("PASTE-WHOLE-ROWS")
        pasted_formulas = []
        for dr in rows:
            src_r, cells, row_style = copied[(dr - ar) % height]
            if what != "formats":
                dest.book.forget_formulas(dest, dr, c1, dr, c2)
            old = dest.rows.get(dr, {})
            columns = {c for sc in cells for c in across(place[sc])} | {c for c in old if c1 <= c <= c2}
            if formats:
                columns |= formatted
                if (row_style is not None or dr in dest.row_formats) and not whole_rows:
                    columns |= set(range(c1, c2 + 1))
            had = {c: old[c].style if c in old else dest.inherited(dr, c) for c in columns}
            if formats and whole_rows:  # the row's own style comes with it
                dest._forget_row_style(dr)
                if row_style is not None:
                    dest._set_row_style(dr, row_style)
            row = {c: cell for c, cell in old.items() if not c1 <= c <= c2}
            for c in columns:
                sc = clip.cols[(c - ac) % width]
                cell, prev = cells.get(sc), old.get(c)
                if not formats:
                    style = had[c]
                elif cell is not None:
                    style = cell.style
                else:
                    style = row_style if row_style is not None else col_styles[sc]
                value = formula = None
                if what == "formats":
                    value, formula = (prev.value, prev.formula) if prev is not None else (None, None)
                elif cell is not None and values:
                    value = cell.value
                elif cell is not None:
                    value, formula = cell.value, cell.formula
                    if formula is not None:
                        formula = shift_formula(formula, dr - src_r, c - sc)
                        value = PENDING if (dr - src_r or c - sc) else value
                        pasted_formulas.append((dr, c, formula))
                if value is not None or formula is not None or style != dest.inherited(dr, c):
                    row[c] = Cell(value, formula, *style)
            for c in old:
                if c not in row:
                    dest.left(dr, c)
            if row:
                dest.rows[dr] = row
            else:
                dest.rows.pop(dr, None)
            dest.changed = True
            if what != "formats":
                dest.book.cells_changed(dest, dr, c1, dr, c2)
        for dr, c, formula in pasted_formulas:
            dest.book.register_formula(dest, dr, c, formula, False)
        if select and dest is dest.book.active:
            dest.sel = [area]
            dest.active_cell = (r1, c1)
        if select and what != "formats":  # a fill says so itself, once it is whole
            tables.written(dest, area, "paste")

    # --- filling ---
    def _fill(self, step_r, step_c):
        """FillDown (1, 0), FillUp (-1, 0), FillRight (0, 1), FillLeft (0, -1): the range's first row (its last,
        its first column, its last) copied into the rest of it, formulas moved, formats too. A range one row deep
        fills from the row above it (and so on); none on the sheet's edge is error 1004. On a filtered sheet the
        rows the filter shows are filled."""
        self._single_sheet_target("a fill")
        r1, c1, r2, c2 = self.rect
        if step_r:
            edge = r1 if step_r == 1 else r2
            if r1 == r2:
                edge -= step_r
                if not 1 <= edge <= MAX_ROW:
                    raise VBARuntimeError(1004, "Fill method of Range class failed")
            else:
                r1, r2 = (r1 + 1, r2) if step_r == 1 else (r1, r2 - 1)
            source = (edge, c1, edge, c2)
        else:
            edge = c1 if step_c == 1 else c2
            if c1 == c2:
                edge -= step_c
                if not 1 <= edge <= MAX_COL:
                    raise VBARuntimeError(1004, "Fill method of Range class failed")
            else:
                c1, c2 = (c1 + 1, c2) if step_c == 1 else (c1, c2 - 1)
            source = (r1, edge, r2, edge)
        self.sheet.check_merged(r1, c1, r2, c2)
        clip = Clipboard(self.sheet, list(range(source[0], source[2] + 1)), source[1], source[3])
        area = (r1, c1, r2, c2)
        rows = [r for a in Range(self.sheet, *area)._written_areas() for r in range(a[0], a[2] + 1)]
        self._paste(clip, "all", True, area=area, anchor=source[:2], rows=rows, select=False)
        tables.written(
            self.sheet, (min(r1, source[0]), min(c1, source[1]), max(r2, source[2]), max(c2, source[3])), "fill"
        )
        return True

    def m_filldown(self):
        return self._fill(1, 0)

    def m_fillup(self):
        return self._fill(-1, 0)

    def m_fillright(self):
        return self._fill(0, 1)

    def m_fillleft(self):
        return self._fill(0, -1)

    def m_autofill(self, destination=None, type=None):
        """AutoFill: the destination holds this range and runs on from it one way; the range is laid down over the
        rest, line by line (each column of a fill down, each row of a fill across). A line of formulas and blank
        cells repeats; so does any line with xlFillCopy. A cell filled alone is copied (a date counts on by days);
        a number alone in its line of a larger range counts on by 1; two numbers or more go on along their trend
        (least squares). Text that counts on (Item 1, Q1, months and weekdays) is not modelled."""
        if not isinstance(destination, Range):
            raise VBARuntimeError(1004, "AutoFill method of Range class failed")
        kind = FILL_DEFAULT if type is None else to_long(type)
        if kind not in (FILL_DEFAULT, FILL_COPY, FILL_SERIES, FILL_FORMATS, FILL_VALUES, FILL_DAYS):
            raise VBANotImplemented(f"AutoFill Type:={kind}")
        dest, sheet = destination, self.sheet
        self._single_sheet_target("AutoFill")
        r1, c1, r2, c2 = self.rect
        failed = VBARuntimeError(1004, "AutoFill method of Range class failed")
        if dest.sheet is not sheet or not (dest.r1 <= r1 and r2 <= dest.r2 and dest.c1 <= c1 and c2 <= dest.c2):
            raise failed
        down = (dest.c1, dest.c2) == (c1, c2) and (dest.r1 == r1) != (dest.r2 == r2)
        across = (dest.r1, dest.r2) == (r1, r2) and (dest.c1 == c1) != (dest.c2 == c2)
        if not (down or across):
            if dest.rect == self.rect or (dest.r1, dest.r2) != (r1, r2) and (dest.c1, dest.c2) != (c1, c2):
                if dest.rect == self.rect or not (dest.r1 == r1 and dest.c1 == c1):
                    raise failed
                raise VBANotImplemented("AutoFill into a range that runs on from the source both down and across")
            raise failed
        if down:
            area = (r2 + 1, c1, dest.r2, c2) if dest.r1 == r1 else (dest.r1, c1, r1 - 1, c2)
        else:
            area = (r1, c2 + 1, r2, dest.c2) if dest.c1 == c1 else (r1, dest.c1, r2, c1 - 1)
        hidden = sheet.hidden_rows if sheet.in_filter_mode() else ()
        if any(area[0] <= r <= area[2] for r in hidden):
            raise VBANotImplemented("AutoFill into rows a filter hides (Excel fills nothing)")
        sheet.check_merged(*dest.rect)
        series = {} if kind in (FILL_COPY, FILL_FORMATS) else self._series(down, kind, area)
        what, numfmts = {FILL_FORMATS: ("formats", True), FILL_VALUES: ("formulas", False)}.get(kind, ("all", True))
        clip = Clipboard(sheet, list(range(r1, r2 + 1)), c1, c2)
        self._paste(clip, what, numfmts, area=area, anchor=(r1, c1), select=False)
        for (r, c), value in series.items():
            sheet.put(r, c, value)
        if series:
            self.app.note("AUTOFILL-SERIES")
        if what != "formats":
            tables.written(sheet, dest.rect, "fill")
        return True

    def _series(self, down, kind, area):
        """{cell of the area: value} for the lines of the source that count on rather than repeat."""
        sheet = self.sheet.fresh()
        r1, c1, r2, c2 = self.rect
        single = (r1, c1) == (r2, c2)
        lines = range(c1, c2 + 1) if down else range(r1, r2 + 1)
        out = {}
        for line in lines:
            cells = [(r, line) for r in range(r1, r2 + 1)] if down else [(line, c) for c in range(c1, c2 + 1)]
            kinds = [self._fill_kind(sheet, r, c) for r, c in cells]
            numbers = [i for i, k in enumerate(kinds) if k == "number"]
            if kind == FILL_SERIES:
                if len(cells) != 1 or kinds[0] != "number":
                    raise VBANotImplemented("AutoFill xlFillSeries of anything but one number to a line")
                values = _counting(sheet.raw_value(*cells[0]), 0, 1)
            elif kind == FILL_DAYS:
                if len(cells) != 1 or kinds[0] != "date":
                    raise VBANotImplemented("AutoFill xlFillDays of anything but one date to a line")
                values = _counting(sheet.raw_value(*cells[0]), 0, 1)
            elif set(kinds) <= {"formula", "blank", "text", "other"}:
                if "text" in kinds:
                    self.app.note("AUTOFILL-TEXT-COPIED")
                continue  # it repeats
            elif {"digits", "listed", "time"} & set(kinds):
                found = next(k for k in kinds if k in ("digits", "listed", "time"))
                raise VBANotImplemented(f"AutoFill of a series Excel makes of {'text' if found != 'time' else 'times'}")
            elif "date" in kinds:
                if not single:
                    raise VBANotImplemented("AutoFill of dates in a range of more than one cell")
                values = _counting(sheet.raw_value(*cells[0]), 0, 1)
            elif single:
                continue  # one number filled alone is copied
            elif len(numbers) == 1 and set(kinds) <= {"number", "formula", "blank"}:
                values = _counting(sheet.raw_value(*cells[numbers[0]]), numbers[0], len(cells))
            elif len(numbers) == len(cells):
                values = _trend([sheet.raw_value(*cell) for cell in cells])
            else:
                raise VBANotImplemented("AutoFill of a line that mixes numbers with text or with other numbers")
            positions = range(area[0], area[2] + 1) if down else range(area[1], area[3] + 1)
            start = r1 if down else c1
            for at in positions:
                value = values(at - start)
                if value is not None:
                    out[(at, line) if down else (line, at)] = value
        return out

    @staticmethod
    def _fill_kind(sheet, r, c):
        cell = sheet.get_cell(r, c)
        if cell is None or (cell.value is None and cell.formula is None):
            return "blank"
        if cell.formula is not None:
            return "formula"
        v = sheet.raw_value(r, c)
        if isinstance(v, (bool, XLError)):
            return "other"
        if isinstance(v, float):
            if is_date_format(cell.numfmt):
                return "date"
            return "time" if is_time_format(cell.numfmt) else "number"
        if any(ch.isdigit() for ch in v):
            return "digits"
        return "listed" if v.strip().lower() in _LISTED else "text"

    # --- filters ---
    def m_autofilter(
        self, field=None, criteria1=None, operator=None, criteria2=None, visibledropdown=None, subfield=None
    ):
        sheet = self.sheet
        sheet.guard("filter")
        table = next((t for t in tables.tables_on(sheet) if overlap(self.rect, t.rect)), None)
        if table is not None:
            raise VBANotImplemented(f"Range.AutoFilter on cells of table {table.name}, which has a filter of its own")
        af = sheet.autofilter
        if field is None and criteria1 is None and operator is None and criteria2 is None:
            if af is not None:
                sheet.remove_autofilter()
            else:
                sheet.autofilter, sheet.filtered = AutoFilterState(*self._filter_area()), True
                sheet.changed = True
            return True
        new = af is None
        if new:
            af = AutoFilterState(*self._filter_area())
        else:
            r1, c1, r2, c2 = self.rect
            overlaps = not (r2 < af.r1 or r1 > af.r2 or c2 < af.c1 or c1 > af.c2)
            if not overlaps:
                raise VBANotImplemented("AutoFilter on a range outside the sheet's existing AutoFilter (unverified)")
            if self.rect != af.rect:
                self.app.note(
                    "AF-EXISTING-RANGE",
                    f"{sheet.name}: code names {area_text(*self.rect)}, filter is {area_text(*af.rect)}",
                )
        f = to_long(field)
        if not 1 <= f <= af.c2 - af.c1 + 1:  # refused before the sheet is given a filter
            raise VBARuntimeError(1004, "AutoFilter method of Range class failed")
        criterion = None if criteria1 is None and operator is None else self._criterion(criteria1, operator, criteria2)
        sheet.autofilter, sheet.filtered = af, True
        if criterion is None:
            af.criteria.pop(f, None)
        else:
            af.criteria[f] = criterion
        apply_filter(sheet)
        return True

    def _filter_area(self):
        """What a new AutoFilter covers: this range; for one cell, its current region; for one row (a header row, or
        Rows(1)), the data below it, down its current region and across the columns of the row that hold data."""
        if (self.r1, self.c1) == (self.r2, self.c2):
            return self.get_currentregion().rect
        if self.r1 != self.r2:
            return self.rect
        row = self.sheet.fresh().rows.get(self.r1) or {}
        first = min((c for c in row if self.c1 <= c <= self.c2 and not self.sheet.is_empty(self.r1, c)), default=None)
        if first is None:
            return self.rect
        _, cc1, rr2, cc2 = Range(self.sheet, self.r1, first, self.r1, first).get_currentregion().rect
        self.app.note("AF-HEADER-ROW", f"{self.sheet.name}: {area_text(*self.rect)}")
        return (self.r1, max(self.c1, cc1), max(rr2, self.r1), min(self.c2, cc2))

    def _criterion(self, criteria1, operator, criteria2):
        op = to_long(operator) if operator is not None else None
        if op == 7:  # xlFilterValues
            values = default_value(criteria1)
            items = values.items_1d() if isinstance(values, VBAArray) else [values]
            texts = [criterion_text(default_value(v), listed=True) for v in items]
            return ValuesCriterion([t for t in texts if t != ""], blank=any(t == "" for t in texts))
        if op not in (None, 1, 2):
            raise VBANotImplemented(f"AutoFilter Operator:={op}")
        first = criterion_from_text(criteria1) if criteria1 is not None else None
        if criteria2 is None:
            if first is None:
                raise VBARuntimeError(1004, "AutoFilter method of Range class failed")
            return first
        second = criterion_from_text(criteria2)
        return BoolCriterion("or" if op == 2 else "and", first, second)

    def m_sort(
        self,
        key1=None,
        order1=None,
        key2=None,
        type=None,
        order2=None,
        key3=None,
        order3=None,
        header=None,
        ordercustom=None,
        matchcase=None,
        orientation=None,
        sortmethod=None,
        dataoption1=None,
        dataoption2=None,
        dataoption3=None,
        subfield1=None,
        subfield2=None,
        subfield3=None,
    ):
        """Range.Sort: up to three keys, ascending unless Order:=xlDescending."""
        from .sorting import SortKey, sort_range  # sorting builds on Range, so it is imported here

        if ordercustom not in (None, 1) or type is not None:
            raise VBANotImplemented("Range.Sort with a custom order or Type")
        keys = []
        for key, order, option in (
            (key1, order1, dataoption1),
            (key2, order2, dataoption2),
            (key3, order3, dataoption3),
        ):
            if key is None:
                continue
            keys.append(
                SortKey(key if isinstance(key, Range) else self.sheet.range_from_text(to_str(key)), order, 0, option)
            )
        sort_range(self.sheet, self.rect, keys, header if header is not None else 2, matchcase, orientation)
        return True

    def m_removeduplicates(self, columns=None, header=None):
        from .duplicates import remove_duplicates  # it builds on sorting, which builds on Range

        return remove_duplicates(self, columns, header)

    def get_specialcells(self, type=None, value=None):
        return special_cells(self, type, value)


# ---------------------------------------------------------------------------
# Ranges of several areas, and SpecialCells
# ---------------------------------------------------------------------------


def lines_within(index, view):
    """The first and last of a range's rows, or columns, that Rows(2), Rows("1:2") or Columns("A:B") of it names,
    counted in the range."""
    v = default_value(index)
    if not isinstance(v, str):
        return to_long(v), to_long(v)
    m = _LINES[view].fullmatch(v.strip())
    if m is None:
        other = _LINES["columns" if view == "rows" else "rows"].fullmatch(v)
        if other is not None and (view == "columns" or all(_column(end) for end in other.groups() if end)):
            raise VBARuntimeError(1004, "Application-defined or object-defined error")  # columns for rows, or rows
        if any(ch.isdigit() for ch in v):
            raise VBANotImplemented(f"{view.capitalize()}({v!r})")
        raise type_mismatch()  # text that names nothing (TLineText lt_outside)
    ends = [end for end in m.groups() if end]
    if v != v.strip() and (view == "columns" or len(ends) > 1):  # a space only by a number: Rows(" 2 ")
        raise type_mismatch()
    if view == "columns" and not all(map(_column, ends)):
        raise type_mismatch()
    found = [int(end) if view == "rows" else col_num(end) for end in ends]
    return min(found), max(found)


def _column(letters):
    """The number of the column these letters name, None past the last one: Columns("XFE"), Cells(1, "XFE")."""
    n = col_num(letters) if letters.isalpha() and len(letters) <= 3 else MAX_COL + 1
    return n if n <= MAX_COL else None


def several(sheet, areas, view="cells"):
    """A range of these areas, in this order: a Range for one, a MultiAreaRange for more."""
    if len(areas) == 1:
        return Range(sheet, *areas[0], view=view)
    return MultiAreaRange(sheet, areas, view)


class Areas(VBAObject):
    """Range.Areas: the areas of a range, in its order. Asked for one it has not, error 1004 (recorded)."""

    vba_type_name = "Areas"

    def __init__(self, rng):
        self.rng = rng

    def get_count(self):
        return len(self.rng.areas)

    def get_item(self, index):
        i = to_long(default_value(index))
        if not 1 <= i <= len(self.rng.areas):
            raise VBARuntimeError(1004, "Application-defined or object-defined error")
        return Range(self.rng.sheet, *self.rng.areas[i - 1], view=self.rng.view)

    def vba_index(self, args, kwargs):
        return call_bound(self.get_item, "Areas.Item", args, kwargs)

    def vba_iter(self):
        return [Range(self.rng.sheet, *area, view=self.rng.view) for area in self.rng.areas]

    def vba_default_get(self):
        raise VBANotImplemented("Areas read as a value")


def _own(name, prefixes):
    key = name.lower()
    return any(prefix + key in MultiAreaRange.__dict__ for prefix in prefixes)


class MultiAreaRange(Range):
    """A range of several areas: Range("A1:B2,D4"), Union, Intersect, SpecialCells, EntireRow of one of them. Its
    members are those Excel was recorded answering for it (tests/parity, TAreas and TSpecial). Row, Column, Rows.Count,
    Value, Formula, Text, Hidden and Cells(i) answer for the first area alone; writing, clearing, number formats and
    locks reach each area in order, a formula written to the first cell of the first area and moved to every other;
    Count, Address, Areas and For Each go through every area, a cell in two of them counting twice. Any other member
    is not modelled, and code that wants one rectangle cannot take one from it (rect stops the run)."""

    def __init__(self, sheet, areas, view="cells"):
        self.sheet, self.view, self.group, self.origin = sheet, view, None, None
        self._areas, self._seen = [tuple(a) for a in areas], len(sheet.log)

    @property
    def rect(self):
        raise VBANotImplemented("a range of several areas, where one rectangle is taken")

    r1 = c1 = r2 = c2 = rect

    def __repr__(self):
        return f"Range({self.sheet.name}!{','.join(area_text(*a) for a in self._areas)})"

    def vba_member(self, name, args=(), kwargs=None):
        if not _own(name, ("m_", "get_")):
            raise VBANotImplemented(f"Range.{name} of a range of several areas")
        return super().vba_member(name, args, kwargs)

    def vba_let_member(self, name, args, kwargs, value):
        key = name.lower()
        if _own(name, ("let_",)) or (not hasattr(self, "let_" + key) and _own(name, ("m_", "get_"))):
            return super().vba_let_member(name, args, kwargs, value)
        raise VBANotImplemented(f"setting Range.{name} of a range of several areas")

    def _part(self, area, view=None):
        return Range(self.sheet, *area, view=view or self.view)

    def _first(self):
        return self._part(self.areas[0])

    # --- what the first area answers ---
    def get_row(self):
        return self.areas[0][0]

    def get_column(self):
        return self.areas[0][1]

    def vba_default_get(self):
        return self._first()._value()

    def get_value(self, rangevaluedatatype=None):
        return self._first().get_value(rangevaluedatatype)

    def get_value2(self):
        return self._first().get_value2()

    def get_formula(self):
        return self._first().get_formula()

    def get_formular1c1(self):
        return self._first().get_formular1c1()

    def get_text(self):
        return self._first().get_text()

    def get_hidden(self):
        return self._first().get_hidden()

    def get_cells(self, rowindex=None, columnindex=None):
        if rowindex is None and columnindex is None:
            return MultiAreaRange(self.sheet, self.areas)
        return self._part(self.areas[0], "cells").get_cells(rowindex, columnindex)

    get_item = Range.get_item

    def vba_index(self, args, kwargs):
        return self._first().vba_index(args, kwargs)

    def get_resize(self, rowsize=None, columnsize=None):
        raise VBARuntimeError(1004, "Application-defined or object-defined error")  # recorded

    # --- what every area answers ---
    def get_count(self):
        """The cells, a cell in two areas twice; of Rows, Columns or EntireRow, the first area's rows or columns
        (recorded: Range("A1,B1").EntireRow.Count is 1)."""
        if self.view == "cells":
            return sum(size(a) for a in self.areas)
        return self._first().get_count()

    def get_address(self, rowabsolute=None, columnabsolute=None, referencestyle=None, external=None, relativeto=None):
        return ",".join(
            self._part(a).get_address(rowabsolute, columnabsolute, referencestyle, external, relativeto)
            for a in self.areas
        )

    get_areas = Range.get_areas
    get_worksheet = Range.get_worksheet
    get_parent = Range.get_parent
    get_numberformat = Range.get_numberformat
    get_locked = Range.get_locked
    m_select = Range.m_select

    vba_iter = Range.vba_iter
    m_delete = Range.m_delete
    m_insert = Range.m_insert

    def get_rows(self, rowindex=None):
        rows = MultiAreaRange(self.sheet, self.areas, view="rows")
        return rows if rowindex is None else rows.vba_index([rowindex], {})

    def get_columns(self, columnindex=None):
        cols = MultiAreaRange(self.sheet, self.areas, view="columns")
        return cols if columnindex is None else cols.vba_index([columnindex], {})

    def get_entirerow(self):
        return MultiAreaRange(self.sheet, [(a[0], 1, a[2], MAX_COL) for a in self.areas], view="rows")

    def get_entirecolumn(self):
        return MultiAreaRange(self.sheet, [(1, a[1], MAX_ROW, a[3]) for a in self.areas], view="columns")

    def get_offset(self, rowoffset=0, columnoffset=0):
        return MultiAreaRange(
            self.sheet, [self._part(a, "cells").get_offset(rowoffset, columnoffset).rect for a in self.areas]
        )

    def get_specialcells(self, type=None, value=None):
        return special_cells(self, type, value)

    # --- what reaches every area ---
    def _write_each(self, write):
        """A write to each area in turn, for the first cell of the first area (recorded)."""
        if self.sheet.protects():
            raise VBANotImplemented("writing to a range of several areas on a protected sheet (unverified)")
        first = (*self.areas[0][:2], self.sheet.format_at(*self.areas[0][:2]))
        for area in self.areas:
            write(Range(self.sheet, *area, origin=first))

    def vba_default_let(self, value):
        self.let_value(value)

    def let_value(self, value, rangevaluedatatype=None):
        self._write_each(lambda part: part.let_value(value))

    def let_value2(self, value):
        self._write_each(lambda part: part.let_value2(value))

    def let_formula(self, value):
        self._write_each(lambda part: part.let_formula(value))

    def let_formular1c1(self, value):
        self._write_each(lambda part: part.let_formular1c1(value))

    def let_numberformat(self, value):
        for area in self.areas:
            self._part(area, "cells").let_numberformat(value)

    def let_locked(self, value):
        for area in self.areas:
            self._part(area, "cells").let_locked(value)

    def let_hidden(self, value):
        """Hidden of rows or columns as EntireRow, EntireColumn, Rows or Columns give them hides each area's; of any
        other range of several areas it is error 1004, a Union of whole rows too (recorded)."""
        if self.view == "cells":
            raise VBARuntimeError(1004, "Unable to set the Hidden property of the Range class")
        for area in self.areas:
            self._part(area).let_hidden(value)

    def m_clearcontents(self):
        for area in self.areas:
            self._part(area, "cells").m_clearcontents()
        return True

    def m_clear(self):
        for area in self.areas:
            self._part(area, "cells").m_clear()
        return True

    def m_calculate(self):
        for area in self.areas:
            self.sheet.book.recalc_range(self.sheet, *area)
        return True

    def m_copy(self, destination=None):
        """Copy: areas that share their columns go one under another, by their rows; areas that share their rows, side
        by side, by their columns; only their values and formats, a formula as its value (recorded). Any other shape
        is error 1004 (recorded), but for a grid of areas and for areas that overlap, not tried."""
        areas, sheet = self.areas, self.sheet
        same_cols = len({(a[1], a[3]) for a in areas}) == 1
        same_rows = len({(a[0], a[2]) for a in areas}) == 1
        rows = sorted(r for a in areas for r in range(a[0], a[2] + 1)) if same_cols else []
        cols = sorted(c for a in areas for c in range(a[1], a[3] + 1)) if same_rows and not same_cols else []
        if same_cols or same_rows:
            if same_cols == same_rows or len(set(rows)) != len(rows) or len(set(cols)) != len(cols):
                raise VBANotImplemented("copying several areas that overlap (unverified)")
        else:
            bands = {(a[0], a[2]) for a in areas}, {(a[1], a[3]) for a in areas}
            if {(r1, c1, r2, c2) for r1, r2 in bands[0] for c1, c2 in bands[1]} == set(areas):
                raise VBANotImplemented("copying several areas that lie in a grid (unverified)")
            raise VBARuntimeError(1004, "This action won't work on multiple selections.")
        if any(r in sheet.hidden_rows for a in areas for r in range(a[0], a[2] + 1)):
            raise VBANotImplemented("copying several areas with hidden rows in them (unverified)")
        if same_cols:
            clip = Clipboard(sheet, rows, areas[0][1], areas[0][3], values=True)
        else:
            clip = Clipboard(
                sheet, list(range(areas[0][0], areas[0][2] + 1)), cols[0], cols[-1], cols=cols, values=True
            )
        return self._copy(clip, destination)

    # --- how the cells look: passed over when the run is told to, for each area (looks.py) ---
    get_font = Range.get_font
    get_interior = Range.get_interior
    get_borders = Range.get_borders
    let_horizontalalignment = Range.let_horizontalalignment
    let_verticalalignment = Range.let_verticalalignment
    let_orientation = Range.let_orientation
    let_indentlevel = Range.let_indentlevel
    let_addindent = Range.let_addindent
    let_wraptext = Range.let_wraptext
    let_shrinktofit = Range.let_shrinktofit
    let_readingorder = Range.let_readingorder


SPECIAL_LIMIT = 2_000_000  # cells SpecialCells looks through one by one; beyond, the run stops


def _kind(v):
    """What SpecialCells' Value counts a value as: xlNumbers 1 (dates too), xlTextValues 2, xlLogical 4, xlErrors 16."""
    if isinstance(v, XLError):
        return 16
    if isinstance(v, bool):
        return 4
    if isinstance(v, str):
        return 2
    return 1


def special_cells(rng, type, value):
    """Range.SpecialCells: the last cell; the visible cells; or the constants, formulas (of the kinds Value adds up,
    23 for all) or blanks, looked for only within the used range. A range of one cell means the whole sheet; for the
    visible cells, only where something is hidden (recorded: otherwise the cell itself). The cells found come as the
    areas areas.scattered makes of them; none found is error 1004, as is any SpecialCells on a protected sheet."""
    sheet, scope = rng.sheet, rng.areas
    if type is None:
        raise VBANotImplemented("SpecialCells without its Type")
    kind = to_long(default_value(type))
    if sheet.protects():
        raise VBARuntimeError(1004, "SpecialCells method of Range class failed")
    single = len(scope) == 1 and scope[0][:2] == scope[0][2:]
    if kind in (11, 12) and value is not None:
        raise VBANotImplemented(f"SpecialCells Type:={kind} with a Value (unverified)")
    if kind == 11:  # xlCellTypeLastCell
        r, c = sheet.last_cell()
        merged = [m for m in sheet.merged if m[0] <= r <= m[2] and m[1] <= c <= m[3]]
        return Range(sheet, *(merged[0] if merged else (r, c, r, c)))  # a merged area whole (recorded)
    if kind == 12:  # xlCellTypeVisible
        if single and not sheet.hidden_rows and not sheet.hidden_cols:
            return Range(sheet, *scope[0])
        if single:
            scope = [(1, 1, MAX_ROW, MAX_COL)]
        if len(scope) == 1:
            r1, c1, r2, c2 = scope[0]
            found = blocks(shown(r1, r2, sheet.hidden_rows), shown(c1, c2, sheet.hidden_cols))
        else:
            cells = {(r, c) for r, c in cells_of(scope, SPECIAL_LIMIT)
                     if r not in sheet.hidden_rows and c not in sheet.hidden_cols}  # fmt: skip
            found = scattered(cells, scope)
        return _found(sheet, found)
    if kind not in (2, -4123, 4):  # xlCellTypeConstants, xlCellTypeFormulas, xlCellTypeBlanks
        raise VBANotImplemented(f"SpecialCells Type:={kind}")
    wanted = 23 if value is None else to_long(default_value(value))
    if (kind == 4 and value is not None) or not 0 < wanted <= 23 or wanted & 8:
        raise VBANotImplemented(f"SpecialCells Value:={wanted} (unverified)")
    sheet.fresh()
    used = sheet.used_area()
    if kind == 4 and sheet.stale_area() != used:
        raise VBANotImplemented("the blank cells of a sheet whose used range has shrunk and is not settled yet")
    scope = ([used] if single else [o for a in scope if (o := overlap(a, used))]) if used is not None else []

    def inside(r, c):
        return any(r1 <= r <= r2 and c1 <= c <= c2 for r1, c1, r2, c2 in scope)

    if any(inside(r, c) for r, c in (*sheet.spill_owner, *sheet.array_cells)) or any(
        overlap(m, a) for m in sheet.merged for a in scope
    ):
        raise VBANotImplemented("SpecialCells over merged cells, an array formula or a spilled array")
    held = {(r, c): cell for r, row in sheet.rows.items() for c, cell in row.items() if inside(r, c)}
    if any(cell.formula is None and cell.value == "" for cell in held.values()):
        raise VBANotImplemented("SpecialCells where a cell holds text of no characters")
    if kind == 4:
        filled = {key for key, cell in held.items() if cell.value is not None or cell.formula is not None}
        cells = cells_of(scope, SPECIAL_LIMIT) - filled
    elif kind == 2:
        cells = {key for key, cell in held.items()
                 if cell.formula is None and cell.value is not None and _kind(cell.value) & wanted}  # fmt: skip
    else:
        cells = {
            (r, c)
            for (r, c), cell in held.items()
            if cell.formula is not None and _kind(sheet.raw_value(r, c)) & wanted
        }
    return _found(sheet, scattered(cells, scope))


def _found(sheet, areas):
    if not areas:
        raise VBARuntimeError(1004, "No cells were found.")
    return several(sheet, areas)
