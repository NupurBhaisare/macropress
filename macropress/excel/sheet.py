"""Worksheet: its cells, view state (selection, hidden rows), filter and sort state."""

import re

from .. import formula as fx
from ..errors import VBANotImplemented, VBARuntimeError
from ..numfmt import BUILTIN_FORMATS, after_entry
from ..showing import shown, shown_of_text, shows_a_date
from ..values import (
    NOTHING,
    VBAObject,
    XLError,
    default_value,
    format_double,
    to_long,
    to_str,
)
from .addresses import _COLS, col_letters, col_num, parse_area
from .constants import MAX_COL, MAX_ROW, PENDING
from .looks import SheetLooks, Tab
from .protection import ALLOW, Password, ProtectionObject, SheetProtection, check_password
from .range import Range, several
from .sorting import SortObject
from .storage import NORMAL, Cell, restyled

_COL = re.compile(r"^\$?([A-Za-z]{1,3})$")
# What Excel refuses in a sheet's name: one of :\/?*[], an apostrophe at either end, or "History".
_BAD_NAME = re.compile(r"[:\\/?*\[\]]|^'|'$|^history$", re.I)


def _as_read(new, read, text):
    """The protection the file had, where a macro protects the sheet again just as it was: the file keeps its own."""
    if read is None or (new.allow, new.objects, new.scenarios) != (read.allow, read.objects, read.scenarios):
        return new
    same = read.password.matches(text) if read.password is not None else not text
    return read if same else new


_REGION_DATES = {BUILTIN_FORMATS[n] for n in (14, 15, 16, 22)}  # written by the machine's region (recorded)

# How wide a character is at most, in digits, in Calibri and Arial, which workbooks start with: the wider of the two
_WIDTHS = {
    **dict.fromkeys("0123456789$#", 1), **dict.fromkeys("abdeghnopqu", 1.05), **dict.fromkeys("ckvxyzs", 0.92),
    **dict.fromkeys("fijlrtI", 0.7), **dict.fromkeys(" ,.:;'!", 0.56), **dict.fromkeys("-()", 0.61), "/": 0.8,
    **dict.fromkeys("ABEFJKLPSTVXYZ", 1.2), **dict.fromkeys("CDGHNOQRU", 1.42), "m": 1.6, "w": 1.45, "M": 1.7, "W": 1.8,
}  # fmt: skip
_SPARE = 0.25  # of a digit: what rounding to whole pixels may take


def _room_for(text):
    """The room text needs in a column at most, in digits."""
    return sum(_WIDTHS.get(ch, 2) for ch in text) + _SPARE


FITTED = -1.0  # the width of a column AutoFit fitted: not known, and no other column's


class Sheet(VBAObject):
    vba_type_name = "Worksheet"

    def __init__(self, book, name, code_name=None, state="visible"):
        self.book = book
        self.name = name
        self.code_name = code_name
        self.state = state
        self.rows = {}  # row -> {col: Cell}
        self.col_widths = []  # [(first column, last column, width)] of the columns given a width
        self.default_width = 9.14  # of the others: 8.43 characters and the cell's padding
        self.own_widths = {}  # col -> its width where it has one of its own: the file's, or what a macro gave it since
        self.row_formats = {}  # row -> the number format of a row formatted as a whole (None: General)
        self.col_formats = {}  # col -> the number format of a column formatted as a whole, when not General
        self.row_unlocked = set()  # rows formatted as a whole whose cells are not locked
        self.col_unlocked = set()  # columns whose cells are not locked
        self.row_given = {}  # row or column formatted as a whole -> what it was given that looks like nothing given
        self.col_given = {}  # (see storage.NORMAL)
        self.hidden_rows = set()
        self.manual_hidden = set()  # hidden rows not explained by a filter
        self.hidden_cols = set()
        self.cols_kept = set()  # columns in use for having been hidden: see hid_columns
        self.widths_deleted = False  # whether columns were deleted of a sheet whose every column had a width given
        self.cols_unsure = False  # whether columns were hidden in a way not worked out: see hid_columns
        self.merged = []  # [(r1, c1, r2, c2)]
        self.autofilter = None
        self.sel = [(1, 1, 1, 1)]  # the areas selected
        self.active_cell = (1, 1)
        self.peak = None  # [r1, c1, r2, c2] of what was in use and was cleared since the used range was settled
        self.dimension = None  # (r2, c2) from the file, until cells are put in or taken out
        self.styled = {}  # row -> the columns of its cells the file gives a look (a font, a fill...), in order
        self.log = []  # what moved the sheet's cells (Shift, CutMoved): ranges held in variables follow it
        self.changed = False
        self.spills = {}  # (r, c) of a dynamic-array formula -> the rectangle it fills
        self.spill_owner = {}  # (r, c) of a spilled value -> (r, c) of its formula
        self.dynamic_cm = {}  # (r, c) -> the cell's cm attribute in the file (dynamic-array metadata)
        self.array_cells = {}  # (r, c) of an array formula entered with Ctrl+Shift+Enter -> the rectangle it fills
        self.protection = None  # SheetProtection while the sheet is protected
        self.protection_read = None  # the protection the file had, kept as it was if a macro gives it back
        self.ui_only = False  # protected with UserInterfaceOnly: macros may change what a user may not
        self.looks = SheetLooks()  # what statements passed over (--skip-appearance) leave that a macro can see
        self._sort = None

    # --- storage ---
    def fresh(self):
        """Calculate stale formulas before the sheet's values are read."""
        if self.book.dirty or self.book._gone is not None:
            self.book.refresh(self)
        return self

    def get_cell(self, r, c):
        if self.book.dirty:
            self.book.refresh_cell(self, r, c)
        row = self.rows.get(r)
        return row.get(c) if row else None

    def is_empty(self, r, c):
        cell = self.get_cell(r, c)
        return cell is None or (cell.value is None and cell.formula is None)

    def raw_value(self, r, c):
        cell = self.get_cell(r, c)
        if cell is None:
            return None
        if cell.value is PENDING:
            raise VBANotImplemented(
                f"reading {self.name}!{col_letters(c)}{r}: a formula whose value could not "
                f"be calculated (a function or reference the evaluator does not cover)"
            )
        return cell.value

    def shown_text(self, r, c):
        """Range.Text: what the cell shows. Text shows whole. A number, TRUE or an error shows whole only where its
        column has room for it; where it has not, Excel rounds the number to fit or shows ####, which is not
        modelled: it turns on the column's width and its font."""
        text, v = self.cell_text(r, c), self.raw_value(r, c)
        if text and not isinstance(v, str):
            dated = isinstance(v, (int, float)) and shows_a_date(float(v), self.format_at(r, c))
            if not self._fits(text, c, dated):
                raise VBANotImplemented(
                    f"the displayed text of {self.name}!{col_letters(c)}{r}: {text} may not fit its column as it stands"
                )
            if not self.looks.text_known(r, c):  # Excel shows ### where the new font or width leaves too little room
                raise VBANotImplemented(
                    f"the displayed text of {self.name}!{col_letters(c)}{r}: its font, alignment or column width "
                    "changed, which is not modelled"
                )
        return text

    def _fits(self, text, c, dated):
        """Whether a column surely shows a number's text whole. A date is measured by its letters, as Wednesday is
        wider than its nine characters; another number is rounded to the digits there is room for, letters or not."""
        width = next((w for first, last, w in self.col_widths if first <= c <= last), self.default_width)
        if c not in self.hidden_cols and dated:
            return _room_for(text) <= width - 0.71
        return max(len(text), _room_for(text) - _SPARE if any(ch.isalpha() for ch in text) else 0) <= self.room(c)

    def room(self, c):
        """How many characters of the default font a column shows."""
        width = next((w for first, last, w in self.col_widths if first <= c <= last), self.default_width)
        return int(width - 0.71) if c not in self.hidden_cols else 0  # a width in the file includes the cell's padding

    def cell_text(self, r, c):
        """The text the cell shows in a column wide enough for it: what a filter matches. A number, and text, is
        shown by its number format, for the formats showing.py reads."""
        cell = self.get_cell(r, c)
        if cell is None or cell.value is None:
            return ""
        v = self.raw_value(r, c)
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, XLError):
            return str(v)
        number = isinstance(v, (int, float))
        text = shown(float(v), cell.numfmt) if number else shown_of_text(str(v), cell.numfmt)
        if number and cell.numfmt in _REGION_DATES:
            self.book.app.note("DATE-SHOWN-US")
        if text is None:
            raise VBANotImplemented(
                f"the displayed text of {self.name}!{col_letters(c)}{r}: "
                f"{format_double(float(v)) if number else repr(v)} in the number format {cell.numfmt or 'General'}"
            )
        return text

    # --- formats: a cell's number format, and whether it is locked
    def inherited(self, r, c):
        """The style (number format, locked, given) of a cell the sheet holds no record of: its row's, or else its
        column's."""
        if r in self.row_formats:
            return self.row_formats[r], r not in self.row_unlocked, self.row_given.get(r, 0)
        return self.col_formats.get(c), c not in self.col_unlocked, self.col_given.get(c, 0)

    def inherited_format(self, r, c):
        """The number format of a cell the sheet holds no record of: its row's, or else its column's."""
        return self.inherited(r, c)[0]

    def style_at(self, r, c):
        cell = self.rows.get(r, {}).get(c)
        return cell.style if cell is not None else self.inherited(r, c)

    def format_at(self, r, c):
        """The cell's number format; None for General."""
        return self.style_at(r, c)[0]

    def locked_at(self, r, c):
        return self.style_at(r, c)[1]

    def col_style(self, c):
        """The style of a column: General and locked unless it is formatted whole."""
        return self.col_formats.get(c), c not in self.col_unlocked, self.col_given.get(c, 0)

    def row_style(self, r):
        """The style of a row formatted whole, or None for one that is not."""
        return self.inherited(r, 1) if r in self.row_formats else None

    def styled_cols(self):
        """The columns formatted whole."""
        return {*self.col_formats, *self.col_unlocked, *self.col_given}

    def _set_col_styles(self, styles):
        """Give columns their styles, {column: style}. Those in use for the style they had, and no longer, have left."""
        before = self._cols_apart()
        for c, (numfmt, locked, given) in styles.items():
            for held, value in ((self.col_formats, numfmt), (self.col_given, given or None)):
                if value is None:
                    held.pop(c, None)
                else:
                    held[c] = value
            (self.col_unlocked.discard if locked else self.col_unlocked.add)(c)
        gone = before - self._cols_apart()
        if gone:
            self.left(c=min(gone))
            self.left(c=max(gone))

    def _set_row_style(self, r, style):
        numfmt, locked, given = style
        self.row_formats[r] = numfmt
        (self.row_unlocked.discard if locked else self.row_unlocked.add)(r)
        if given:
            self.row_given[r] = given
        else:
            self.row_given.pop(r, None)

    def _forget_row_style(self, r):
        """The row is formatted whole no longer."""
        if r in self.row_formats:
            del self.row_formats[r]
            self.row_unlocked.discard(r)
            self.row_given.pop(r, None)
            self.left(r=r)

    def _cols_apart(self):
        """The columns in use for how they are formatted: those whose style is not that of the sheet's last column.
        So formatting the whole sheet puts none in use, and formatting H:XFD puts A:G in use (recorded)."""
        numfmt, locked, given = self.col_style(MAX_COL)
        if (numfmt, locked, given) == NORMAL:
            return self.styled_cols()
        every = set(range(1, MAX_COL + 1))
        apart = every - {c for c, code in self.col_formats.items() if code == numfmt} if numfmt else {*self.col_formats}
        apart |= self.col_unlocked if locked else every - self.col_unlocked
        return apart | (every - {c for c, g in self.col_given.items() if g == given} if given else {*self.col_given})

    def _rows_apart(self):
        """The rows in use for how they are formatted whole, their lowest and highest: those with another style than
        the sheet's last column; where the last row is formatted whole, those with another style than its (recorded)."""
        last = self.row_style(MAX_ROW)
        if last is None:
            plain = self.col_style(MAX_COL)
            apart = [r for r in self.row_formats if self.row_style(r) != plain]
            return [min(apart), max(apart)] if apart else []
        low = next((r for r in range(1, MAX_ROW) if self.row_style(r) != last), None)
        return [low, next(r for r in range(MAX_ROW, 0, -1) if self.row_style(r) != last)] if low else []

    def _store(self, r, c, value, formula, numfmt, locked=True, given=0):
        """Keep the cell, or no record of it when it is empty and formatted as its row or column is anyway."""
        if value is None and formula is None and (numfmt, locked, given) == self.inherited(r, c):
            row = self.rows.get(r)
            if row is not None and row.pop(c, None) is not None:
                self.left(r, c)
                if not row:
                    del self.rows[r]
        else:
            self.rows.setdefault(r, {})[c] = Cell(value, formula, numfmt, locked, given)

    def put(self, r, c, value, formula=None, numfmt=None, dynamic=False):
        """Write a cell. numfmt is the format the value brings (a Date's, the 0% of "5%"): a General cell takes it,
        and so does one with a format of Excel's own for something else (see numfmt.after_entry). Any other cell
        keeps its format, even emptied (a cell with no value or formula stays for its format)."""
        self.changed = True
        self.book.forget_formulas(self, r, c, r, c)
        have = self.style_at(r, c)
        code = after_entry(have[0], numfmt)
        self._store(r, c, value, formula, *(have if code == have[0] else restyled(have, {"numfmt": code})))
        if formula is not None:
            self.book.register_formula(self, r, c, formula, dynamic)
        self.book.cells_changed(self, r, c, r, c)

    def clear_rect(self, r1, c1, r2, c2, formats=False):
        """Clear the cells' contents; their number formats stay, as with ClearContents, unless formats (Clear), which
        leaves the cells General and locked."""
        self.changed = True
        self.book.forget_formulas(self, r1, c1, r2, c2)
        held = [(r, c, cell.style) for r, row in self.rows.items() if r1 <= r <= r2
                for c, cell in row.items() if c1 <= c <= c2]  # fmt: skip
        if formats:  # those of whole rows and columns first: a cell that looks as they do then needs no record
            self._reset_formats(r1, c1, r2, c2)
            apart = [m for m in self.merged if r1 <= m[0] and m[2] <= r2 and c1 <= m[1] and m[3] <= c2]
            self.merged = [m for m in self.merged if m not in apart]  # merged cells come apart (recorded)
            for m in apart:
                self.left(m[0], m[1])
                self.left(m[2], m[3])
        for r, c, style in held:
            self._store(r, c, None, None, *(NORMAL if formats else style))
        self.book.cells_changed(self, r1, c1, r2, c2)

    def vacate(self, r1, c1, r2, c2):
        """The cells were cut: they are empty, and formatted as their row or column is (recorded)."""
        self.clear_rect(r1, c1, r2, c2, formats=True)
        for r in range(r1, r2 + 1) if r2 - r1 < len(self.rows) else [r for r in self.rows if r1 <= r <= r2]:
            for c in [c for c in self.rows.get(r, {}) if c1 <= c <= c2]:
                self._store(r, c, None, None, *self.inherited(r, c))

    def _reset_formats(self, r1, c1, r2, c2):
        """Make the rectangle's cells General and locked where a format of their row or column would say otherwise."""
        if self.looks.touches(r1, c1, r2, c2):  # a look passed over is cleared: what the used range is, unknown
            self.looks.unsure = True
        rows_whole, cols_whole = c1 == 1 and c2 == MAX_COL, r1 == 1 and r2 == MAX_ROW
        if cols_whole:
            self._set_col_styles({c: NORMAL for c in self.styled_cols() if c1 <= c <= c2})
        if rows_whole:
            for r in [r for r in self.row_formats if r1 <= r <= r2]:
                self._forget_row_style(r)
            if self.col_style(MAX_COL) != NORMAL:  # on a sheet formatted whole the rows stay in use, as General ones
                self._count(r2 - r1 + 1)
                for r in range(r1, r2 + 1):
                    self._set_row_style(r, NORMAL)
        for r in [r for r in self.styled if r1 <= r <= r2] if r2 - r1 >= len(self.styled) else range(r1, r2 + 1):
            left = tuple(c for c in self.styled.get(r, ()) if not c1 <= c <= c2)
            if left:
                self.styled[r] = left
            else:
                self.styled.pop(r, None)
        rows = [r for r in self.row_formats if r1 <= r <= r2 and self.inherited(r, 1) != NORMAL]
        cols = {c for c in self.styled_cols() if c1 <= c <= c2}
        if len(rows) * (c2 - c1 + 1) + len(cols) * (r2 - r1 + 1) > 1_000_000:
            raise VBANotImplemented("Clear on part of a great many formatted rows or columns")
        for r in rows:
            for c in range(c1, c2 + 1):
                self.rows.setdefault(r, {}).setdefault(c, Cell())
        for c in cols:
            for r in range(r1, r2 + 1):
                if r not in self.row_formats:
                    self.rows.setdefault(r, {}).setdefault(c, Cell())

    def restyle(self, r1, c1, r2, c2, **change):
        """Give the rectangle's cells a number format (numfmt=) or a lock (locked=), the rest of their styles kept, as
        Range.NumberFormat and Range.Locked do. Rows and columns formatted whole take the change themselves, so that
        a cell written there later has it; so do those of a range that runs to the sheet's last row or column, with
        their cells before the range kept as they were. Where a row's format would hide a column's, or the reverse,
        the cell is given a record of its own, as Excel gives it."""
        self.changed = True
        rows_whole, cols_whole = c1 == 1 and c2 == MAX_COL, r1 == 1 and r2 == MAX_ROW
        if rows_whole and cols_whole:
            self._restyle_sheet(change)
        elif r2 == MAX_ROW and c2 == MAX_COL and not cols_whole:
            raise VBANotImplemented("formatting a range that runs to both the last row and the last column")
        elif cols_whole:
            self._restyle_cols(c1, c2, r1, change)
        elif c2 == MAX_COL:
            self._restyle_rows(r1, r2, c1, change)
        elif r2 == MAX_ROW:
            self._restyle_cols(c1, c2, r1, change)
        else:
            if (r2 - r1 + 1) * (c2 - c1 + 1) > 1_000_000:
                raise VBANotImplemented("formatting more than a million cells that are not whole rows or columns")
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    self._restyle_cell(r, c, change)

    def _restyle_cell(self, r, c, change):
        cell = self.rows.get(r, {}).get(c)
        style = restyled(self.style_at(r, c), change)
        if cell is not None and (cell.value is not None or cell.formula is not None):
            cell.numfmt, cell.locked, cell.given = style
        else:  # an empty cell formatted as its row or column is anyway needs no record
            self._store(r, c, None, None, *style)

    def _restyle_held(self, change, r1=1, c1=1, r2=MAX_ROW, c2=MAX_COL):
        """Give the change to the rectangle's cells with a record, where it is rows or columns formatted whole."""
        for r in [r for r in self.rows if r1 <= r <= r2] if r2 > r1 else [r1] if r1 in self.rows else []:
            for c, cell in self.rows[r].items():
                if c1 <= c <= c2:
                    cell.numfmt, cell.locked, cell.given = restyled(cell.style, change)

    def _drop_alike(self, r1=1, c1=1, r2=MAX_ROW, c2=MAX_COL):
        """Once rows or columns are formatted whole, an empty cell with their very style has no record any more, and is
        not in use (recorded)."""
        for r in [r for r in self.rows if r1 <= r <= r2] if r2 > r1 else [r1] if r1 in self.rows else []:
            for c in [
                c for c, cell in self.rows[r].items()
                if cell.value is None and cell.formula is None and c1 <= c <= c2 and cell.style == self.inherited(r, c)
            ]:  # fmt: skip
                self._store(r, c, None, None, *self.inherited(r, c))

    _MAX_RECORDS = 1_000_000

    def _count(self, made):
        if made > self._MAX_RECORDS:
            raise VBANotImplemented("formatting rows or columns whose cells must keep formats of their own: too many")

    def _keep(self, made):
        """Give each (r, c, style) a record of that style, where the cell has none and the style is not what it now
        takes from its row or column: what a cell keeps of its own."""
        self._count(len(made))
        for r, c, style in made:
            if c not in self.rows.get(r, {}) and style != self.inherited(r, c):
                self.rows.setdefault(r, {})[c] = Cell(None, None, *style)

    def _restyle_sheet(self, change):
        self._restyle_held(change)
        for r in self.row_formats:
            self._set_row_style(r, restyled(self.inherited(r, 1), change))
        self._set_col_styles({c: restyled(self.col_style(c), change) for c in range(1, MAX_COL + 1)})
        self._drop_alike()

    def _restyle_rows(self, r1, r2, c1, change):
        # A row not formatted whole before has the style of the sheet's last column (none, as a rule), the change made;
        # a cell of a column with another keeps its column's, the change made, and a cell before the range keeps its
        # column's as it was, each where the row's new style would say otherwise.
        plain = self.col_style(MAX_COL)
        plain_after = restyled(plain, change)
        apart = {c: self.col_style(c) for c in self._cols_apart()}
        plain_made = [(c, restyled(st, change)) for c, st in apart.items() if c >= c1]
        plain_made += [(c, apart.get(c, plain)) for c in range(1, c1)]
        plain_made = [(c, st) for c, st in plain_made if st != plain_after]
        made = []
        for r in range(r1, r2 + 1):
            if r in self.row_formats:
                before = self.inherited(r, 1)
                after = restyled(before, change)
                made += [(r, c, before) for c in range(1, c1)] if after != before else []
            else:
                after = plain_after
                made += [(r, c, st) for c, st in plain_made]
            self._count(len(made))
            self._restyle_held(change, r, c1, r)
            self._set_row_style(r, after)
        self._keep(made)
        self._drop_alike(r1, c1, r2)

    def _restyle_cols(self, c1, c2, r1, change):
        cols = {c: self.col_style(c) for c in range(c1, c2 + 1)}
        moved = [c for c, st in cols.items() if restyled(st, change) != st]
        # the cells before the range, in rows not formatted whole, keep their columns' styles as they were
        plain = [r for r in range(1, r1) if r not in self.row_formats] if moved else []
        self._count(len(plain) * len(moved))
        made = [(r, c, cols[c]) for r in plain for c in moved]
        # a row formatted whole hides the columns' style: its cells in the range keep the row's, the change made
        for r in [r for r in self.row_formats if r >= r1]:
            before = self.inherited(r, 1)
            after = restyled(before, change)
            if after != before:
                made += [(r, c, after) for c in cols]
            self._count(len(made))
        self._restyle_held(change, r1, c1, MAX_ROW, c2)
        self._set_col_styles({c: restyled(st, change) for c, st in cols.items()})
        self._keep(made)
        self._drop_alike(r1, c1, MAX_ROW, c2)

    def styles_in(self, r1, c1, r2, c2, part):
        """The distinct number formats (part 0) or locks (part 1) of the rectangle's cells, stopping at two."""
        found = set()
        col_styles = {c: self.col_style(c)[part] for c in self.styled_cols() if c1 <= c <= c2}
        plain_cols = (c2 - c1 + 1) - len(col_styles)
        rows = sorted({r for r in (*self.rows, *self.row_formats) if r1 <= r <= r2})
        for r in rows:
            row = self.rows.get(r) or {}
            cells = [cell for c, cell in row.items() if c1 <= c <= c2]
            found.update(cell.style[part] for cell in cells)
            if len(cells) < c2 - c1 + 1:  # cells with no record take the row's style, or their columns'
                if r in self.row_formats:
                    found.add(self.inherited(r, 1)[part])
                else:
                    found.update(v for c, v in col_styles.items() if c not in row)
                    if plain_cols - sum(1 for c in row if c1 <= c <= c2 and c not in col_styles) > 0:
                        found.add(NORMAL[part])
            if len(found) > 1:
                return found
        if (r2 - r1 + 1) > len(rows):  # rows with neither records nor a format of their own: the columns' styles
            found.update(col_styles.values())
            if plain_cols:
                found.add(NORMAL[part])
        return found

    def check_merged(self, r1, c1, r2, c2):
        for m in self.merged:
            mr1, mc1, mr2, mc2 = m
            overlaps = not (mr2 < r1 or mr1 > r2 or mc2 < c1 or mc1 > c2)
            inside = r1 <= mr1 and mr2 <= r2 and c1 <= mc1 and mc2 <= c2
            if overlaps and not inside:
                raise VBARuntimeError(1004, "Cannot change part of a merged cell")

    def used_bounds(self, more_rows=(), more_cols=()):
        """The rectangle of the cells in use, or None; with these rows and columns as well."""
        if self.book.dirty:
            # A stale formula's cell is used whatever its value, so only a stale dynamic array, which may spill, can
            # change the bounds. Calculating the others here would calculate, in the middle of a formula reading a
            # range (SUM(D5:D9)), the formulas that read that formula: a circular reference that is not one.
            self.book.refresh(self, spills_only=True)
        # The cells the sheet holds, the merged ones, and the rows and columns formatted whole: a formatted column
        # counts as used (on its first row, if nothing else says which), as a formatted row does.
        rows = [r for r, row in self.rows.items() if row] + self._rows_apart() + list(more_rows)
        cols = [c for row in self.rows.values() for c in row] + list(self._cols_apart())
        cols += more_cols
        for m in self.merged:
            rows += [m[0], m[2]]
            cols += [m[1], m[3]]
        if self.log and self.styled:  # till then self.dimension says it
            rows += [min(self.styled), max(self.styled)]
            cols += [c for held in set(self.styled.values()) for c in (held[0], held[-1])]
        if not rows and not cols:
            return None
        r1, c1, r2, c2 = min(rows, default=1), min(cols, default=1), max(rows, default=1), max(cols, default=1)
        if self.dimension:
            r2, c2 = max(r2, self.dimension[0]), max(c2, self.dimension[1])
        return (r1, c1, r2, c2)

    def region(self, r, c):
        """The current region of a cell: the block of filled cells around it, out to blank rows and columns."""
        self.fresh()
        r1, c1, r2, c2 = r, c, r, c

        def any_value(rr1, cc1, rr2, cc2):
            for r in range(max(rr1, 1), min(rr2, MAX_ROW) + 1):
                for c in self.rows.get(r) or ():
                    if max(cc1, 1) <= c <= min(cc2, MAX_COL) and not self.is_empty(r, c):
                        return True
            return False

        # Each side grows as far as it can before the next is tried, so a long table costs one pass down its rows, not
        # one pass per row; the region it ends at is the same.
        changed = True
        while changed:
            changed = False
            while r1 > 1 and any_value(r1 - 1, c1 - 1, r1 - 1, c2 + 1):
                r1, changed = r1 - 1, True
            while r2 < MAX_ROW and any_value(r2 + 1, c1 - 1, r2 + 1, c2 + 1):
                r2, changed = r2 + 1, True
            while c1 > 1 and any_value(r1 - 1, c1 - 1, r2 + 1, c1 - 1):
                c1, changed = c1 - 1, True
            while c2 < MAX_COL and any_value(r1 - 1, c2 + 1, r2 + 1, c2 + 1):
                c2, changed = c2 + 1, True
        return r1, c1, r2, c2

    def filter_end(self):
        """The last row the sheet's filter covers: its own, or further down, to where the current region of the cell
        in that row and its first column ends (recorded, 500 of 500)."""
        af = self.autofilter
        return max(af.r2, self.region(af.r2, af.c1)[2])

    def in_filter_mode(self):
        return self.autofilter is not None and bool(self.autofilter.criteria)

    def show_rows(self, r1, r2, shown, what):
        """Hide whole rows, or show again those hidden, as a height of 0 or another does, or AutoFit (recorded). Rows a
        filter hides stay hidden; rows hidden by hand while a filter is on, and hiding rows then, are not modelled."""
        if self.in_filter_mode():
            if not shown or any(r1 <= r <= r2 for r in self.manual_hidden & self.hidden_rows):
                raise VBANotImplemented(
                    f"{what} on rows of a filtered sheet: hiding them, or showing rows hidden by hand"
                )
            return
        if shown:
            rows = [r for r in self.hidden_rows if r1 <= r <= r2]
            self.show_again(rows)
            self.manual_hidden.difference_update(rows)
        else:
            rows = range(r1, r2 + 1)
            self.hidden_rows.update(rows)
            self.manual_hidden.update(rows)
        if rows:
            self.changed = True
            self.book.rows_shown_changed(self)

    def show_columns(self, c1, c2, shown):
        """Hide whole columns, or show them again, as a width of 0 or another does, or AutoFit (recorded)."""
        cols = range(c1, c2 + 1)
        (self.hidden_cols.difference_update if shown else self.hidden_cols.update)(cols)
        if not shown:
            self.hid_columns(c1, c2)
        self.changed = True

    def hid_columns(self, c1, c2):
        """Columns were hidden, with Hidden or a width of 0: those as wide as the sheet's last column are not in use for
        that, and those of another width are from then on, shown again or not, and wherever cells move (recorded). So
        is one hidden in the file, with a width there (see xlsx)."""
        last = self.own_widths.get(MAX_COL, self.default_width)
        own = {c for c in range(c1, c2 + 1) if abs(self.own_widths.get(c, self.default_width) - last) > 0.02}
        self.cols_kept |= own
        if c2 == MAX_COL and MAX_COL in self.own_widths and (self.widths_deleted or c1 - 1 in self.hidden_cols):
            self.cols_unsure = True  # Excel then counts a column more, by no rule found

    def set_widths(self, widths):
        """Give columns a width of their own, or with None the sheet's, as the ones that come with a column copied."""
        for c, width in widths.items():
            if width is None or abs(width - self.default_width) <= 0.02:
                self.own_widths.pop(c, None)
            else:
                self.own_widths[c] = width

    def fit_widths(self, c1, c2):
        """AutoFit: a column with something in it gets a width of its own, not known here; an empty one keeps what it
        has (recorded)."""
        held = {c for row in self.rows.values() for c, cell in row.items() if c1 <= c <= c2 and cell.value is not None}
        self.own_widths.update(dict.fromkeys(held, FITTED))

    # --- protection ---
    def protects(self):
        """Whether the sheet's protection holds macros back: it is protected, and not with UserInterfaceOnly."""
        return self.protection is not None and not self.ui_only

    def locks(self, r1, c1, r2, c2):
        """Whether the rectangle's cells are locked: True (all), False (none) or None (some are)."""
        found = self.styles_in(r1, c1, r2, c2, 1)
        return found.pop() if len(found) == 1 else None

    def guard(self, what, rects=()):
        """Error 1004 where the sheet's protection refuses a macro: "contents" (a write, clear or paste) of any locked
        cell of rects, "format" (a number format, unless AllowFormattingCells), "lock" (Locked), "rows" or "columns"
        (hiding them, unless AllowFormattingRows or AllowFormattingColumns), "sort" (unless AllowSorting, and never
        of locked cells), "filter" (the AutoFilter method, whatever AllowFiltering says)."""
        if not self.protects():
            return
        self.book.app.note("PROTECTED-SHEET", f"{self.name}: {what}")
        allow = self.protection.allow
        refused = {
            "contents": lambda: any(self.locks(*rect) is not False for rect in rects),
            "format": lambda: "allowformattingcells" not in allow,
            "lock": lambda: True,
            "rows": lambda: "allowformattingrows" not in allow,
            "columns": lambda: "allowformattingcolumns" not in allow,
            "sort": lambda: "allowsorting" not in allow or any(self.locks(*rect) is not False for rect in rects),
            "filter": lambda: True,
        }[what]()
        if refused:
            raise VBARuntimeError(1004, f"The cell or chart you're trying to change is on a protected sheet ({what})")

    def m_protect(
        self, password=None, drawingobjects=None, contents=None, scenarios=None, userinterfaceonly=None,
        allowformattingcells=None, allowformattingcolumns=None, allowformattingrows=None, allowinsertingcolumns=None,
        allowinsertingrows=None, allowinsertinghyperlinks=None, allowdeletingcolumns=None, allowdeletingrows=None,
        allowsorting=None, allowfiltering=None, allowusingpivottables=None,
    ):  # fmt: skip
        """Protect the sheet. Options left out are off; a sheet protected again takes the options given, and keeps its
        password. UserInterfaceOnly, once given, holds for the session, as it does in Excel."""
        given = locals()
        if contents is not None and not bool(default_value(contents)):
            raise VBANotImplemented("Protect Contents:=False (a sheet whose cells are not protected)")
        text = to_str(password) if password is not None else ""
        on = lambda v, default: default if v is None else bool(default_value(v))  # noqa: E731
        allow = {option for option in ALLOW if on(given[option], False)}
        new = SheetProtection(
            Password(text=text) if text else None, allow, on(drawingobjects, True), on(scenarios, True)
        )
        new = _as_read(new, self.protection_read, text)
        old = self.protection
        if old is not None:
            same_options = (old.allow, old.objects, old.scenarios) == (new.allow, new.objects, new.scenarios)
            same_password = old.password.matches(text) if old.password is not None else not text
            if same_options:
                new = old  # nothing changes: not the password either
            elif not same_password:
                raise VBANotImplemented("protecting a protected sheet again with other options and another password")
            else:
                new.password = old.password
        if userinterfaceonly is not None:
            if not bool(default_value(userinterfaceonly)) and self.ui_only:
                raise VBANotImplemented("Protect UserInterfaceOnly:=False after UserInterfaceOnly:=True (unverified)")
            self.ui_only = self.ui_only or bool(default_value(userinterfaceonly))
        self.protection = new
        self.changed = True

    def m_unprotect(self, password=None):
        p = self.protection
        if p is None:
            return
        if password is None and p.password is not None:  # Excel asks for it
            password = self.book.app.ask(f"the password to unprotect the sheet {self.name}")
        if p.password is not None:
            check_password(p.password, to_str(password))
        self.protection = None
        self.changed = True

    def get_protectcontents(self):
        return self.protection is not None

    def get_protectdrawingobjects(self):
        return self.protection is not None and self.protection.objects

    def get_protectscenarios(self):
        return self.protection is not None and self.protection.scenarios

    def get_protectionmode(self):
        return self.ui_only

    def get_protection(self):
        return ProtectionObject(self)

    # --- VBA members ---
    def get_name(self):
        return self.name

    def let_name(self, value):
        self.book.guard_structure("rename a sheet")
        new = to_str(value)
        if not 1 <= len(new) <= 31 or _BAD_NAME.search(new):
            raise VBARuntimeError(1004, "You typed an invalid name for a sheet or chart")
        other = self.book.find_sheet(new)
        if other is not None and other is not self:
            raise VBARuntimeError(1004, "That name is already taken")
        if new != self.name:
            self.book.rename_sheet(self, new)
        self.changed = True

    def get_codename(self):
        return self.code_name or ""

    def get_index(self):
        return self.book.sheets.index(self) + 1

    def get_parent(self):
        return self.book

    def get_visible(self):
        return {"visible": -1, "hidden": 0, "veryHidden": 2}.get(self.state, -1)

    def let_visible(self, value):
        """Show or hide the sheet: True, -1 or 1 shows it, False or 0 hides it, 2 (xlSheetVeryHidden) hides it from
        the user's own Unhide. The last sheet shown cannot be hidden. When the active sheet is hidden the next one
        shown to its right is active, else the one to its left."""
        v = default_value(value)
        if isinstance(v, str) or not isinstance(v, (bool, int, float)):
            raise VBARuntimeError(1004, "Unable to set the Visible property of the Worksheet class")
        state = (
            ("visible" if v else "hidden")
            if isinstance(v, bool)
            else {-1: "visible", 1: "visible", 0: "hidden", 2: "veryHidden"}.get(to_long(v))
        )
        if state is None:
            raise VBARuntimeError(1004, "Unable to set the Visible property of the Worksheet class")
        if state == self.state:
            return
        book = self.book
        book.guard_structure("show or hide a sheet")
        shown = [s for s in book.sheets if s.state == "visible" and s is not self]
        if state != "visible" and not shown:
            raise VBARuntimeError(1004, "Unable to set the Visible property of the Worksheet class")
        self.state = state
        if state != "visible":
            if book.active is self:
                i = book.sheets.index(self)
                after = [s for s in book.sheets[i + 1 :] if s.state == "visible"]
                book.active = after[0] if after else [s for s in book.sheets[:i] if s.state == "visible"][-1]
                book.selected = [book.active]
            elif self in book.selected:
                book.selected.remove(self)

    def get_range(self, cell1, cell2=None):
        """Range(cell1) or Range(cell1, cell2): the rectangle from one to the other, by the first area of each where
        either has several; a range of several areas on its own is error 1004 (recorded)."""
        if cell2 is None:
            if isinstance(cell1, Range):
                if len(cell1.areas) > 1:
                    raise VBARuntimeError(1004, "Method 'Range' of object '_Worksheet' failed")
                return Range(cell1.sheet, *cell1.rect)
            return self.range_from_text(to_str(cell1))
        a = cell1 if isinstance(cell1, Range) else self.range_from_text(to_str(cell1))
        b = cell2 if isinstance(cell2, Range) else self.range_from_text(to_str(cell2))
        if a.sheet is not b.sheet or a.sheet is not self:
            raise VBARuntimeError(1004, "Method 'Range' of object '_Worksheet' failed")
        (ar1, ac1, ar2, ac2), (br1, bc1, br2, bc2) = a.areas[0], b.areas[0]
        return Range(self, min(ar1, br1), min(ac1, bc1), max(ar2, br2), max(ac2, bc2))

    def range_from_text(self, text):
        t = text.strip()
        if "," in t:
            return self._areas_from_text(t)
        sheet = self
        if "!" in t:
            sname, t = t.rsplit("!", 1)
            sname = sname.strip("'").replace("''", "'")
            sheet = self.book.find_sheet(sname)
            if sheet is None:
                raise VBARuntimeError(1004, f"Method 'Range' failed: no sheet {sname!r}")
        if "," in t:
            raise VBANotImplemented(f"multi-area range {text!r}")
        area = parse_area(t)
        if area is not None:
            return Range(sheet, *area)
        m = re.match(r"^([A-Za-z_][\w.]*)\[(.*)\]$", t)
        if m and m.group(1).lower() in self.book.tables:
            return self.table_range(self.book.tables[m.group(1).lower()], m.group(2))
        if t.lower() in self.book.tables:
            tbl = self.book.tables[t.lower()]
            return Range(
                self.book.find_sheet(tbl.sheet), tbl.r1 + tbl.header_rows, tbl.c1, tbl.r2 - tbl.totals_rows, tbl.c2
            )
        ref = self.book.resolve_name(t, sheet)
        ev = self.book._evaluator(sheet)
        if ref is not None and ev.named_formula(("name", t)) is not None:  # OFFSET(...): the cells it comes to
            try:
                return Range(*ev.rect_of(("name", t)))
            except fx._Err as err:
                raise VBARuntimeError(1004, f"Method 'Range' of object '_Global' failed ({text!r})") from err
        if ref is not None:
            if ref.startswith("="):
                ref = ref[1:]
            return self.range_from_text(ref)
        raise VBARuntimeError(1004, f"Method 'Range' of object '_Global' failed ({text!r})")

    def _areas_from_text(self, text):
        """Range("A1:B2,D4"): its areas as written, in order, none joined (recorded); a space may follow a comma. The
        sheet named before an area must be this one, or the same for all: two sheets are error 1004 (recorded)."""
        if len(text) > 255:
            raise VBANotImplemented("a range written in more than 255 characters")
        parts = [part.lstrip() for part in text.split(",")]
        if any(not part or part != part.rstrip() or "'" in part or "[" in part for part in parts):
            raise VBANotImplemented(f"the range {text!r}")
        found = [self.range_from_text(part) for part in parts]
        named = {r.sheet for part, r in zip(parts, found, strict=True) if "!" in part}
        if len({r.sheet for r in found}) > 1:
            if len(named) > 1:
                raise VBARuntimeError(1004, f"Method 'Range' of object '_Worksheet' failed ({text!r})")
            raise VBANotImplemented(f"the range {text!r}, an area of another sheet named before one of this one")
        if any(len(r.areas) > 1 for r in found):
            raise VBANotImplemented(f"the range {text!r}: a name for several areas within it")
        return several(found[0].sheet, [r.rect for r in found])

    def table_range(self, tbl, spec):
        sheet = self.book.find_sheet(tbl.sheet)
        body_r1, body_r2 = tbl.r1 + tbl.header_rows, tbl.r2 - tbl.totals_rows
        s = spec.strip()
        if s.lower() == "#all":
            return Range(sheet, tbl.r1, tbl.c1, tbl.r2, tbl.c2)
        if s.lower() == "#headers":
            return Range(sheet, tbl.r1, tbl.c1, tbl.r1, tbl.c2)
        if s.lower() == "#data" or s == "":
            return Range(sheet, body_r1, tbl.c1, body_r2, tbl.c2)
        col = s.strip("[]")
        names = [c.lower() for c in tbl.columns]
        if col.lower() not in names:
            raise VBARuntimeError(1004, f"Table {tbl.name} has no column {col!r}")
        c = tbl.c1 + names.index(col.lower())
        return Range(sheet, body_r1, c, body_r2, c)

    def get_cells(self, rowindex=None, columnindex=None):
        if rowindex is None and columnindex is None:
            return Range(self, 1, 1, MAX_ROW, MAX_COL)
        return Range(self, 1, 1, MAX_ROW, MAX_COL).get_cells(rowindex, columnindex)

    def get_rows(self, rowindex=None):
        if rowindex is None:
            return Range(self, 1, 1, MAX_ROW, MAX_COL, view="rows")
        v = default_value(rowindex)
        if isinstance(v, str):
            area = parse_area(v if ":" in v else f"{v}:{v}")
            if area is None or area[1] != 1 or area[3] != MAX_COL:
                raise VBARuntimeError(13, "Type mismatch")
            return Range(self, area[0], 1, area[2], MAX_COL, view="rows")
        r = to_long(v)
        if not 1 <= r <= MAX_ROW:
            raise VBARuntimeError(1004, "Application-defined or object-defined error")
        return Range(self, r, 1, r, MAX_COL, view="rows")

    def get_columns(self, columnindex=None):
        if columnindex is None:
            return Range(self, 1, 1, MAX_ROW, MAX_COL, view="columns")
        v = default_value(columnindex)
        if isinstance(v, str):
            m = _COLS.match(v) or _COL.match(v)
            if not m:
                raise VBARuntimeError(13, "Type mismatch")
            c1 = col_num(m.group(1))
            c2 = col_num(m.group(2)) if m.lastindex == 2 else c1
            return Range(self, 1, c1, MAX_ROW, c2, view="columns")
        c = to_long(v)
        return Range(self, 1, c, MAX_ROW, c, view="columns")

    def m_select(self, replace=None):
        self.book.select_sheets([self], replace is None or bool(default_value(replace)))

    def m_activate(self):
        if self.state != "visible":
            raise VBARuntimeError(1004, "Activate method of Worksheet class failed")
        if self not in self.book.selected:
            self.book.selected = [self]
        self.book.active = self

    def m_paste(self, destination=None, link=None):
        """Worksheet.Paste: what was copied, into the destination or else the sheet's selection, as Range.Copy pastes
        it; what was cut moves there."""
        if link is not None and bool(default_value(link)):
            raise VBANotImplemented("Worksheet.Paste Link:=True")
        app = self.book.app
        clip = app.copied()
        if clip is None:
            raise VBARuntimeError(1004, "Paste method of Worksheet class failed")
        if destination is None:
            if self is not self.book.active:
                raise VBARuntimeError(1004, "Paste method of Worksheet class failed")
            if len(self.sel) > 1:
                raise VBANotImplemented("Worksheet.Paste into a selection of several areas")
            destination = Range(self, *self.sel[0])
        elif not isinstance(destination, Range):
            raise VBARuntimeError(424, "Object required")
        if clip.cut:
            to, r, c = destination.sheet, destination.r1, destination.c1  # its cells are gone once others land on them
            Range(clip.sheet, clip.rows[0], clip.c1, clip.rows[-1], clip.c2)._move(to, r, c)
            app.clipboard = None
            if to is self.book.active:
                to.sel = [(r, c, r + clip.rows[-1] - clip.rows[0], c + clip.c2 - clip.c1)]
                to.active_cell = (r, c)
            return True
        destination._paste(clip, "all", True)
        return True

    def used_area(self):
        """The cells in use, as Excel counts them: also those, and the rows, formatted by statements passed over
        (--skip-appearance), the rows given a height, the rows hidden, and the columns hid_columns says (recorded).
        None for a sheet with nothing in use."""
        if self.looks.unsure:
            raise VBANotImplemented(
                f"the used range of {self.name}, once formatting passed over (--skip-appearance) was cleared or moved"
            )
        if self.cols_unsure:
            raise VBANotImplemented(
                f"the used range of {self.name}, once every column was given a width and those to the last were hidden"
            )
        rows, cols = self.looks.used()
        if self.hidden_rows:
            rows += [min(self.hidden_rows), max(self.hidden_rows)]
        if self.cols_kept:
            cols += [min(self.cols_kept), max(self.cols_kept)]
        return self.used_bounds(rows, cols)

    def get_usedrange(self):
        """The cells in use (see used_area); reading it settles where the last cell is (see last_cell)."""
        b = self.used_area()
        self.peak = None
        if b is None:
            return Range(self, 1, 1, 1, 1)
        return Range(self, *b)

    def left(self, r=None, c=None):
        """A row, column or cell that was in use is no longer: Excel's last cell stays there until the used range is
        settled (recorded), so it is kept in self.peak."""
        p = self.peak or [None] * 4
        for i, v in ((0, r), (1, c)):
            if v is not None:
                p[i] = v if p[i] is None else min(p[i], v)
                p[i + 2] = v if p[i + 2] is None else max(p[i + 2], v)
        self.peak = p

    def show_again(self, rows):
        """Show hidden rows again: they were in use (see used_area)."""
        rows = [r for r in rows if r in self.hidden_rows]
        if rows:
            self.left(r=min(rows))
            self.left(r=max(rows))
            self.hidden_rows.difference_update(rows)

    def stale_area(self):
        """The cells Excel takes as in use while the used range is not settled: what is in use now, and what was and
        has been cleared since (see left). None for none."""
        b, p = self.used_area(), self.peak
        if p is None:
            return b
        r1, c1, r2, c2 = b or (None, None, None, None)
        pick = (min, min, max, max)
        out = [f(x, y) if x is not None and y is not None else x if x is not None else y
               for f, x, y in zip(pick, (r1, c1, r2, c2), p, strict=True)]  # fmt: skip
        return tuple(v if v is not None else 1 for v in out)

    def last_cell(self):
        """SpecialCells(xlCellTypeLastCell): the last row and the last column in use, each on its own (data in E5 and G2
        make it G5). They stay where they were when what was there is cleared, until the used range is settled by
        reading UsedRange. Hidden rows and columns are passed over: it is on the row above them, in the column before
        them, or past them where they start the sheet (recorded)."""
        b = self.stale_area()
        r, c = (b[2], b[3]) if b is not None else (1, 1)
        return self._shown_near(r, self.hidden_rows, MAX_ROW), self._shown_near(c, self.hidden_cols, MAX_COL)

    def _shown_near(self, k, hidden, last):
        """The last line shown up to k, or the first one past it."""
        found = next((i for i in range(k, 0, -1) if i not in hidden), None)
        found = found or next((i for i in range(k + 1, last + 1) if i not in hidden), None)
        if found is None:
            raise VBANotImplemented("the last cell of a sheet with every row or column hidden (unverified)")
        return found

    def get_tab(self):
        return Tab(self)

    def get_autofilter(self):
        """Worksheet.AutoFilter: the sheet's filter, Nothing where it has none."""
        return AutoFilter(self) if self.autofilter is not None else NOTHING

    def get_autofiltermode(self):
        return self.autofilter is not None

    def let_autofiltermode(self, value):
        if not bool(default_value(value)) and self.autofilter is not None:
            if self.protects() and "allowfiltering" not in self.protection.allow:
                raise VBANotImplemented("removing the AutoFilter of a protected sheet that does not allow filtering")
            self.remove_autofilter()

    def get_filtermode(self):
        return self.in_filter_mode()

    def m_showalldata(self):
        if not self.in_filter_mode() or self.protects():  # nothing is filtered out, or the sheet is protected
            raise VBARuntimeError(1004, "ShowAllData method of Worksheet class failed")
        af = self.autofilter
        af.criteria = {}
        self.show_again(range(af.r1 + 1, af.r2 + 1))
        self.changed = True
        self.book.rows_shown_changed(self)

    def remove_autofilter(self):
        af = self.autofilter
        self.show_again(range(af.r1 + 1, af.r2 + 1))
        self.autofilter = None
        self.changed = True
        self.book.rows_shown_changed(self)

    def m_evaluate(self, name):
        from .functions import evaluate  # noqa: PLC0415 - functions imports range, which imports this module

        return evaluate(self, name)

    def m_calculate(self):
        self.book.recalc_all()
        return True

    def get_sort(self):
        if self._sort is None:
            self._sort = SortObject(self)
        return self._sort


class AutoFilter(VBAObject):
    """Worksheet.AutoFilter: the range the filter covers, and whether it hides anything; nothing else of it is
    modelled."""

    vba_type_name = "AutoFilter"

    def __init__(self, sheet):
        self.sheet = sheet

    def get_range(self):
        af = self.sheet.autofilter
        return Range(self.sheet, af.r1, af.c1, self.sheet.filter_end(), af.c2)

    def get_filtermode(self):
        return self.sheet.in_filter_mode()
