"""Range.Insert and Range.Delete: rows, columns and cells put into a sheet or taken out of it, and all that names a cell
following the cells: the formulas of every sheet, the defined names, the ranges a macro holds, merged areas, the
filter, tables, and what is hidden or formatted.

One rule, Shift.moved, says where a reference goes: 58,960 references Excel was recorded moving follow it, and as many
again of ranges held in variables, names and formulas on the sheet itself. What Excel does around it (what it refuses,
what a new row looks like, what a filter does to a Delete) is in tests/parity, module TShift.
"""

from bisect import bisect_left, bisect_right, insort

from .. import formula as fx
from ..errors import VBANotImplemented, VBARuntimeError
from ..values import default_value, is_numeric_value, to_long
from . import tables
from .addresses import _pieces, col_letters, parse_area
from .areas import overlap
from .constants import MAX_COL, MAX_ROW
from .filters import UnsupportedCriterion, apply_filter
from .storage import NORMAL, Cell

_REFUSED = "Application-defined or object-defined error"
SHIFTED = "shifted"  # Sheet.changed, when a Delete was the last thing to change the sheet

# ---------------------------------------------------------------------------
# Where a reference goes
# ---------------------------------------------------------------------------


class Shift:
    """Cells put in or taken out: the lines lo to hi (rows, or columns when not `down`) over the lines first to last
    of the other kind. What lies past them there moves away, or closes up."""

    def __init__(self, area, deleted, down, below=False):
        r1, c1, r2, c2 = area
        self.area, self.deleted, self.down = area, deleted, down
        self.below = below  # whether new cells look as those after them, not as those before
        self.lo, self.hi, self.first, self.last = (r1, r2, c1, c2) if down else (c1, c2, r1, r2)
        self.top, side = (MAX_ROW, MAX_COL) if down else (MAX_COL, MAX_ROW)
        self.size = self.hi - self.lo + 1
        self.whole = (self.first, self.last) == (1, side)
        self.top_row = r1  # nothing above it goes or moves

    def turn(self, rect):
        """The rectangle as (line, other line, line, other line), or back from that."""
        return rect if self.down else (rect[1], rect[0], rect[3], rect[2])

    def covers(self, rect):
        """Whether all of the rectangle's breadth is in the band that moves."""
        _, first, _, last = self.turn(rect)
        return self.first <= first and last <= self.last

    def reaches(self, rect):
        """Whether some of the rectangle's cells go or move."""
        _, first, end, last = self.turn(rect)
        return end >= self.lo and first <= self.last and self.first <= last

    def cell(self, r, c):
        """Where a cell is now; None for one taken out, or pushed off the sheet."""
        line, other = (r, c) if self.down else (c, r)
        if line >= self.lo and self.first <= other <= self.last:
            if self.deleted and line <= self.hi:
                return None
            line += -self.size if self.deleted else self.size
            if line > self.top:
                return None
        return (line, other) if self.down else (other, line)

    def moved(self, rect):
        """The cells a reference to the rectangle names now; None where Excel writes #REF!. A reference only part of
        whose breadth moves stays as it is, but for one that loses a whole edge of its breadth, which is trimmed. A
        range that ends on the sheet's last line goes on ending there."""
        a, first, b, last = self.turn(rect)
        if not (self.first <= first and last <= self.last):
            if self.deleted and self.lo <= a and b <= self.hi and first <= self.last and self.first <= last:
                if self.first <= first:
                    first = self.last + 1
                elif last <= self.last:
                    last = self.first - 1
                return self.turn((a, first, b, last))
            return rect
        if (a, b) == (1, self.top):
            return rect
        ends = self._closed_up(a, b) if self.deleted else self._pushed(a, b)
        return None if ends is None else self.turn((ends[0], first, ends[1], last))

    def _closed_up(self, a, b):
        lo, hi, size = self.lo, self.hi, self.size
        start = lo if lo <= a <= hi else a - size if a > hi else a
        if b == self.top and a < b:
            end = 0 if hi == self.top and a >= lo else b
        else:
            end = lo - 1 if lo <= b <= hi else b - size if b > hi else b
        return (start, end) if start <= end else None

    def _pushed(self, a, b):
        start = a + self.size if a >= self.lo else a
        end = b + self.size if b >= self.lo else b
        return None if start > self.top else (start, min(end, self.top))

    def changes(self, rect):
        """Whether what a formula reads in the rectangle may be other than it was: some of it went, or moved without
        the rest."""
        if not self.reaches(rect):
            return False
        a = self.turn(rect)[0]
        return not (self.covers(rect) and (a > self.hi if self.deleted else a >= self.lo))

    def follow(self, sheet, rect):
        """A range held in a variable (see Range.rect)."""
        return self.moved(rect)


class Gone:
    """Rows taken out of a sheet by one Delete after another, as one change: the numbers they had before the first. A
    macro that deletes ten thousand rows one at a time has the formulas rewritten once."""

    deleted = down = whole = True
    first, last, top = 1, MAX_COL, MAX_ROW

    def __init__(self, sheet):
        self.sheet = sheet
        self.rows = []  # in order
        self.placed = []  # [(row, key)] of the formulas whose value turns on their own row and is still right
        self._runs = None

    def was(self, r):
        """The number the row had, before any was taken out."""
        lo, hi = 0, len(self.rows)
        while lo < hi:
            mid = (lo + hi) // 2
            if self.rows[mid] - mid <= r:
                lo = mid + 1
            else:
                hi = mid
        return r + lo

    def now(self, r):
        """The number a row that is left has now."""
        return r - bisect_left(self.rows, r)

    def add(self, lo, hi):
        """Rows lo to hi, as numbered now, are taken out. Returns the first and last number they had."""
        self._runs = None
        first = r = self.was(lo)
        at = bisect_left(self.rows, r)
        if lo == hi:
            insort(self.rows, r)
            return r, r
        new, left = [], hi - lo + 1
        while left:
            if at < len(self.rows) and self.rows[at] == r:
                new.append(r)
                at += 1
            else:
                new.append(r)
                left -= 1
            r += 1
        start = bisect_left(self.rows, first)
        self.rows[start:at] = new
        return first, r - 1

    @property
    def top_row(self):
        return self.rows[0] if self.rows else MAX_ROW

    def covers(self, rect):
        return True

    def reaches(self, rect):
        return bool(self.rows) and self.rows[0] <= rect[2]

    def runs(self):
        """The rows taken out, as [(first, last)] of those that were together."""
        starts, ends, _ = self._spans()
        return list(zip(starts, ends, strict=True))

    def _spans(self):
        if self._runs is None:
            starts, ends, before = [], [], []
            for i, r in enumerate(self.rows):
                if ends and ends[-1] == r - 1:
                    ends[-1] = r
                else:
                    starts.append(r)
                    ends.append(r)
                    before.append(i)
            self._runs = starts, ends, before
        return self._runs

    def _place(self, r):
        """(the place the row has now, or the next one left has; whether it is itself one taken out)."""
        starts, ends, before = self._spans()
        i = bisect_right(starts, r) - 1
        if i < 0:
            return r, False
        if r <= ends[i]:
            return starts[i] - before[i], True
        return r - before[i] - (ends[i] - starts[i] + 1), False

    def cell(self, r, c):
        place, gone = self._place(r)
        return None if gone else (place, c)

    def moved(self, rect):
        r1, c1, r2, c2 = rect
        if (r1, r2) == (1, MAX_ROW):
            return rect
        start = self._place(r1)[0]
        if r2 == MAX_ROW and r1 < r2:
            end = r2
        else:
            end, gone = self._place(r2)
            end -= gone
        return (start, c1, end, c2) if start <= end else None

    def changes(self, rect):
        return bisect_right(self.rows, rect[2]) > bisect_left(self.rows, rect[0])


UNSURE = "unsure"  # where a range held in a variable is after a cut that took part of it, or took it to another sheet


class CutMoved:
    """Cells cut and pasted, for the ranges held in variables: one wholly within the cells cut goes with them, and one
    wholly under the cells they land on is gone (recorded)."""

    def __init__(self, src, rect, dst, landed):
        self.src, self.rect, self.dst, self.landed = src, rect, dst, landed

    def follow(self, sheet, rect):
        def within(outer):
            return outer[0] <= rect[0] and rect[2] <= outer[2] and outer[1] <= rect[1] and rect[3] <= outer[3]

        if sheet is self.src and within(self.rect):
            if self.dst is not self.src:
                return UNSURE
            dr, dc = self.landed[0] - self.rect[0], self.landed[1] - self.rect[1]
            return rect[0] + dr, rect[1] + dc, rect[2] + dr, rect[3] + dc
        if sheet is self.src and overlap(self.rect, rect):  # also where part of it is both cut and landed on
            return UNSURE
        if sheet is self.dst and within(self.landed):
            return None
        return UNSURE if sheet is self.dst and overlap(self.landed, rect) else rect


def followed(text, own, sheet, mover, find):
    """The formula after cells of `sheet` were put in or taken out: each reference to the sheet names the cells where
    they are now, its $ kept, or is #REF!. `own` is the sheet of its references that name none, or None for a defined
    name, whose text this is; `find` finds a sheet by its name."""
    out, before = [], (None, "")
    pieces = _pieces(text)
    for i, (kind, piece) in enumerate(pieces):
        new = piece
        if kind in fx.REFERENCE_KINDS and not (before[0] is None and before[1].startswith("[")):  # [Book2]Sheet1!A1
            name, area = fx.ref_parts(piece)
            if name is not None and (":" in name or (before == ("op", ":") and i > 1 and pieces[i - 2][0] == "name")):
                raise VBANotImplemented(f"inserting or deleting cells with ={text} in the workbook: a range of sheets")
            if (own if name is None else find(name)) is sheet and (own is not None or _fixed(area, mover, text)):
                new = piece[: len(piece) - len(area)] + _followed_area(area, mover)
        out.append(new)
        if kind != "ws":
            before = (kind, piece)
    return "".join(out)


def _fixed(area, mover, text):
    """Whether a reference of a defined name follows: it does where its rows (or columns) have their $. One without
    is so many rows from the cell that uses the name, and stays so (recorded)."""
    ends = [fx.END.fullmatch(end).groups() for end in area.split(":")]
    rows = {bool(fixed) for _, _, fixed, row in ends if row}
    cols = {bool(fixed) for fixed, col, _, _ in ends if col}
    kinds = (rows if mover.down else cols) if mover.whole else rows | cols
    if len(kinds) > 1:
        raise VBANotImplemented(f"inserting or deleting cells with a name = {text}: a reference partly without its $")
    return True in kinds


def _followed_area(area, mover):
    rect = parse_area(fx.area_in_order(area))
    now = mover.moved(rect) if ":" in area else getattr(mover, "one", mover.moved)(rect)
    if now == rect:
        return area
    if now is None:
        return "#REF!"
    ends = []
    for end, (r, c) in zip(fx.area_in_order(area).split(":"), (now[:2], now[2:]), strict=False):
        cabs, col, rabs, row = (part or "" for part in fx.END.fullmatch(end).groups())
        ends.append(cabs + (col_letters(c) if col else "") + rabs + (str(r) if row else ""))
    return ":".join(ends)


# ---------------------------------------------------------------------------
# Range.Delete and Range.Insert
# ---------------------------------------------------------------------------


def _is_rows(area):
    return (area[1], area[3]) == (1, MAX_COL)


def _is_columns(area):
    return (area[0], area[2]) == (1, MAX_ROW)


def _direction(sheet, areas, shift, deleted):
    """Whether cells move up or down, not to the side: as Shift says, or as the first area and what is around it say.
    Whole rows and columns go their own way, whatever Shift says (recorded)."""
    down, side = ((-4162, 2), (-4159, 1)) if deleted else ((-4121, 2), (-4161, 1))
    asked = None
    if shift is not None:
        asked = default_value(shift)
        if not is_numeric_value(asked):
            asked = 0
        elif asked not in (0, 1, 2, -4162, -4159, -4121, -4161):
            raise VBANotImplemented(f"{'Delete' if deleted else 'Insert'} with Shift:={asked}")
    kinds = {"rows" if _is_rows(a) else "columns" if _is_columns(a) else "cells" for a in areas}
    if len(kinds) > 1:
        if deleted and kinds == {"rows", "cells"}:
            raise VBARuntimeError(1004, _REFUSED)
        raise VBANotImplemented("inserting or deleting whole rows or columns and other cells at once (unverified)")
    if kinds != {"cells"}:
        return kinds == {"rows"}
    if asked is None:
        return _natural_direction(sheet, areas[0], deleted)
    if asked not in down + side:
        raise VBARuntimeError(1004, _REFUSED)
    return asked in down


def _natural_direction(sheet, area, deleted):
    """Which way cells move with Shift left out (recorded, 600 layouts of 600): the way there are cells holding
    something to move, where only one is; where both are, to the side for a range with more rows than columns, else up
    or down; where neither is, a Delete goes to the side and an Insert down."""
    r1, c1, r2, c2 = area
    beyond = 1 if deleted else 0  # an Insert moves the range's own cells too

    def held(rows, cols):
        return any(not sheet.is_empty(r, c) for r in rows for c in list(sheet.rows[r]) if c in cols)

    sheet.fresh()
    near = r2 + 1
    below = near in sheet.rows and held([near], range(c1, c2 + 1))
    start = r2 + 1 if beyond else r1
    below = below or held([r for r in sheet.rows if r >= start], range(c1, c2 + 1))
    beside = held([r for r in sheet.rows if r1 <= r <= r2], range(c2 + 1 if beyond else c1, MAX_COL + 1))
    if below and beside:
        return r2 - r1 <= c2 - c1
    return below if deleted else not beside


def _start(rng, shift, deleted):
    """The checks Delete and Insert share. Returns the sheet, the areas and which way cells move."""
    sheet, areas = rng.sheet, rng.areas
    ordered = sorted(areas)
    for i, a in enumerate(ordered):  # areas that overlap are refused, and nothing is changed (recorded)
        for b in ordered[i + 1 :]:
            if b[0] > a[2]:
                break
            if overlap(a, b):
                raise VBARuntimeError(1004, _REFUSED)
    table = _in_table(sheet, areas, shift, deleted)
    areas, down = table or (areas, _direction(sheet, areas, shift, deleted))
    if sheet.protects():
        lines = "rows" if all(map(_is_rows, areas)) else "columns" if all(map(_is_columns, areas)) else None
        allowed = lines and f"allow{'deleting' if deleted else 'inserting'}{lines}" in sheet.protection.allow
        if not allowed or (deleted and any(sheet.locks(*a) is not False for a in areas)):
            raise VBARuntimeError(1004, _REFUSED)
        if sheet.in_filter_mode():
            raise VBANotImplemented("inserting or deleting cells of a filtered, protected sheet (unverified)")
    return sheet, areas, down


def delete(rng, shift=None):
    """Range.Delete: the cells go and those below (or to the right) close up. With several areas each goes, and none
    may overlap another. While a filter hides rows, deleting rows, or cells closing up from below, deletes the whole
    of each row that is shown, and only those (recorded)."""
    sheet, areas, down = _start(rng, shift, True)
    clip = sheet.book.app.clipboard if sheet.book.app is not None else None
    if clip is not None:
        clip.unsure = True  # Excel may end the copy here, which has not been tried: a paste from it stops the run
    if down and sheet.in_filter_mode():
        areas = _shown_rows(sheet, areas)
    if down:
        areas = _table_rows_kept(sheet, areas)
    _shift_all(sheet, [Shift(a, True, down) for a in areas])
    if (1, 1, MAX_ROW, MAX_COL) in areas:  # its columns are shown again, and keep the formats they had whole (recorded)
        sheet.show_columns(1, MAX_COL, True)
    return True


def insert(rng, shift=None, copyorigin=None):
    """Range.Insert: blank cells go in before the range, which moves down (or to the right) to make room. They take
    the number format and lock of the cells before them, or, with CopyOrigin:=xlFormatFromRightOrBelow, of those after
    them (recorded)."""
    app = rng.sheet.book.app
    if app is not None and app.clipboard is not None:
        raise VBANotImplemented("Range.Insert while cells are copied or cut: Excel puts those cells in")
    below = 0 if copyorigin is None else default_value(copyorigin)
    if not is_numeric_value(below):
        raise VBARuntimeError(1004, _REFUSED)
    if below not in (0, 1) or isinstance(below, bool):
        raise VBANotImplemented(f"Range.Insert with CopyOrigin:={below}")
    sheet, areas, down = _start(rng, shift, False)
    if sheet.in_filter_mode() and (len(areas) > 1 or not (_is_rows(areas[0]) or _is_columns(areas[0]))):
        raise VBARuntimeError(1004, _REFUSED)
    _shift_all(sheet, [Shift(a, False, down, to_long(below) == 1) for a in areas])
    return True


def _shown_rows(sheet, areas):
    """The rows a Delete takes out of a filtered sheet: those shown, of all the areas together, or all their rows where
    none is shown (recorded, 400 layouts of 400)."""
    joined = []
    for lo, hi in sorted((a[0], a[2]) for a in areas):  # two areas may share rows
        if joined and lo <= joined[-1][1] + 1:
            joined[-1][1] = max(joined[-1][1], hi)
        else:
            joined.append([lo, hi])
    shown = []
    for lo, hi in joined:
        for r in [*sorted(r for r in sheet.hidden_rows if lo <= r <= hi), hi + 1]:
            if r > lo:
                shown.append((lo, r - 1))
            lo = r + 1
    return [(lo, 1, hi, MAX_COL) for lo, hi in shown or joined]


def _shift_all(sheet, shifts):
    """Make each change, from the last on the sheet to the first, so that none moves the cells of another."""
    shifts.sort(key=lambda s: s.lo, reverse=True)
    for shift in shifts:
        _Plan(sheet, shift)  # one that cannot be made stops them all before the first
    for i, shift in enumerate(shifts):
        try:
            plan = _Plan(sheet, shift)
        except VBARuntimeError as err:
            if i:
                raise VBANotImplemented("inserting or deleting several areas, one of which stops another") from err
            raise
        plan.carry_out()
        for table in plan.grown:
            if shift.lo == table.first:  # what names all of its rows names the new ones too
                tables.stretch(table, "first", table.last - shift.size)
            tables.fill_rows(table, shift.lo, shift.hi)


# ---------------------------------------------------------------------------
# Tables
# ---------------------------------------------------------------------------


def _in_table(sheet, areas, shift, deleted):
    """What Insert or Delete of cells in a table takes, and which way cells move: (areas, whether down). Cells of some
    of its columns go with the rest of their row, or of their column; Excel refuses the rest, or is not followed there
    (recorded). None where the range is in no table."""
    rects = [a for a in areas if not (_is_rows(a) or _is_columns(a))]
    met = [(a, t) for t in tables.tables_on(sheet) for a in rects if overlap(a, t.rect)]
    if not met:
        return None
    if len(areas) > 1 or len(met) > 1:
        raise VBANotImplemented("inserting or deleting cells of several areas, some of them in a table (unverified)")
    (r1, c1, r2, c2), t = met[0]
    what = f"{'deleting' if deleted else 'inserting'} these cells of table {t.name} (unverified)"
    asked = None if shift is None else _direction(sheet, areas, shift, deleted)
    exact, within = (c1, c2) == (t.c1, t.c2), t.c1 <= c1 and c2 <= t.c2
    if r1 <= t.r1 and t.header_rows:  # its header is among them
        if not deleted and within and asked is not False:
            if exact and asked:
                return areas, True  # the table moves down
            raise VBANotImplemented(what)
        if deleted and r1 == t.r1 and exact and asked is not False:
            if r2 < t.r2:
                raise VBARuntimeError(1004, _REFUSED)
            if r2 == t.r2 and asked:
                return areas, True  # all of the table goes
        raise VBANotImplemented(what)
    if t.totals_rows and r2 >= t.r2:
        raise VBANotImplemented(what)
    if not within:
        if deleted and asked is not False and c1 == t.c1:
            raise VBARuntimeError(1004, _REFUSED)
        raise VBANotImplemented(what)
    if asked is False:
        if deleted and r2 <= t.last:
            return [(t.r1, c1, t.r2, c2)], False
        raise VBANotImplemented(what)
    if asked and not (deleted or exact) and r2 <= t.last:
        raise VBARuntimeError(1004, _REFUSED)
    if t.blank and not deleted:
        raise VBANotImplemented(what)
    if exact and (deleted or r1 <= t.last):
        return areas, True
    if r2 > t.last or (asked is None and (r1, c1) != (r2, c2)):
        raise VBANotImplemented(what)
    return [(r1, t.c1, r2, t.c2)], True


def _table_rows_kept(sheet, areas):
    """Deleting all of a table's data rows leaves it one, blank: the table's own cells of its first are emptied, and
    the rest go (recorded). Returns the areas left to delete."""
    out = []
    for r1, c1, r2, c2 in areas:
        emptied = [t for t in tables.tables_on(sheet) if t.header_rows and t.r1 < r1 <= t.first and r2 >= t.last
                   and (c1, c2) in ((1, MAX_COL), (t.c1, t.c2))]  # fmt: skip
        if emptied:
            others = [t for t in tables.tables_on(sheet) if t is not emptied[0] and t.r1 <= r2 and r1 <= t.r2
                      and t.c1 <= c2 and c1 <= t.c2]  # fmt: skip
            if others or emptied[0].totals_rows or len(areas) > 1:
                raise VBANotImplemented("deleting all of a table's rows with its total row, or with another table's")
            _Plan(sheet, Shift((r1, c1, r2, c2), True, True), emptied[0])
            _empty(emptied[0])
            if r1 == r2:
                continue
            r1 += 1
        out.append((r1, c1, r2, c2))
    return out


def _empty(table):
    """The table has no rows: the first is left it, blank."""
    table.sheet.clear_rect(table.first, table.c1, table.first, table.c2)
    table.blank, table.bare = True, set()


def _check_rows(table, end):
    """Error 1004 for a row put in or taken out of a table on a protected sheet, or one whose filter hides rows, but
    at its end (recorded)."""
    sheet = table.sheet
    if sheet.protects() or (table.filtered and not end):
        raise VBARuntimeError(1004, _REFUSED)
    if sheet.in_filter_mode():
        raise VBANotImplemented(f"rows put in or taken out of table {table.name}, on a filtered sheet (unverified)")
    if not table.header_rows:
        raise VBANotImplemented(f"rows put in or taken out of table {table.name}, which has no header row")
    if sheet.book.app is not None and sheet.book.app.clipboard is not None and not table.blank:
        raise VBANotImplemented("rows put in or taken out of a table while cells are copied or cut (unverified)")


def add_row(table, at, count):
    """ListRows.Add: a row before the one at that place, from 0, or at the end. The cells below move down, in the
    table's columns alone; what names all of its rows names the new one too (recorded)."""
    _check_rows(table, at == count)
    sheet, r, was = table.sheet, table.first + at, table.last
    if table.blank:
        table.blank = False
        tables.stretch(table, "used", was)
    else:
        _Plan(sheet, Shift((r, table.c1, r, table.c2), False, True), adding=table).carry_out()
        if at in (0, count):
            tables.stretch(table, "more" if at else "first", was, put=at > 0)
    tables.fill_rows(table, r, r)


def delete_row(table, r):
    """ListRow.Delete: the row goes, and the cells below move up, in the table's columns alone (recorded)."""
    _check_rows(table, False)
    if table.first < table.last:
        _Plan(table.sheet, Shift((r, table.c1, r, table.c2), True, True)).carry_out()
    elif table.totals_rows:
        raise VBANotImplemented(f"deleting the last row of table {table.name}, which has a total row (unverified)")
    else:
        _empty(table)


def _table_now(table, shift):
    """What becomes of a table: (its range, the places of the columns it keeps), or None when all of it goes. Error
    1004 where part of it would move without the rest; a filtered one and a new column stop the run."""
    rect, every = table.rect, list(range(len(table.columns)))
    if not shift.reaches(rect):
        return rect, every
    if table.filtered:
        raise VBANotImplemented(f"inserting or deleting cells of a sheet whose table {table.name} is filtered")
    if not shift.covers(rect):
        raise VBARuntimeError(1004, _REFUSED)
    now = shift.moved(rect)
    if now is None:
        return None
    if shift.down:
        if shift.deleted and table.header_rows and shift.lo <= table.r1 <= shift.hi:
            raise VBARuntimeError(1004, _REFUSED)  # its header row goes and the table does not (recorded)
        if shift.deleted and table.totals_rows and shift.lo <= table.r2 <= shift.hi:
            raise VBANotImplemented(f"deleting the total row of table {table.name}")
        if not shift.deleted and table.blank and table.r1 < shift.lo <= table.r2:
            raise VBANotImplemented(f"inserting rows in table {table.name}, which has none (unverified)")
        return now, every
    if not shift.deleted and table.c1 < shift.lo:
        raise VBANotImplemented(f"inserting a column in table {table.name} (Excel names it)")
    return now, [i for i in every if shift.cell(rect[0], table.c1 + i) is not None]


def _without_columns(text, table, gone):
    """The formula once the table has lost columns: Table1[Amount] is #REF! (recorded). Named any other way, with a
    column that goes, the run stops."""
    out = []
    for kind, piece in _pieces(text):
        name, bracket, inside = piece.partition("[")
        if kind == "name" and bracket and name.lower() == table.name.lower():
            column = inside[:-1].lower()
            if column in gone:
                piece = "#REF!"
            elif any(f"[{g}]" in inside.lower() or f"@{g}" in inside.lower() for g in gone):
                raise VBANotImplemented(f"deleting a column of table {table.name} that ={text} reads")
        elif kind is None and piece.startswith("[") and any(g in piece.lower() for g in gone):
            raise VBANotImplemented(f"deleting a column of table {table.name} with ={text} in the workbook")
        out.append(piece)
    return "".join(out)


# ---------------------------------------------------------------------------
# What the model and the saved file follow alike (see macropress/shifted.py)
# ---------------------------------------------------------------------------


def merges_after(merged, shift):
    """The merged areas now: they follow as references do, and one that only part of would move is taken apart."""
    out = []
    for area in merged:
        now = area if not shift.reaches(area) else shift.moved(area) if shift.covers(area) else None
        if now is not None and now[:2] != now[2:]:
            out.append(now)
    return out


def filter_after(rect, fields, shift):
    """A filter's range now and {field: its number now} of the fields left, or None when the filter goes: with its
    header row, or with all of its columns. The range follows as a reference does, where the whole of it can
    (recorded)."""
    r1, c1, r2, c2 = rect
    same = rect, {field: field for field in fields}
    if shift.deleted and shift.moved((r1, c1, r1, c2)) is None:
        return None
    if not shift.whole:
        if shift.down and not shift.covers(rect):
            if not shift.deleted and shift.lo <= r1 and shift.reaches(rect):
                raise VBANotImplemented("inserting cells above some of a filter's columns")
            return same
        if not shift.down:
            if not shift.covers(rect) or shift.lo > c2:
                return same
            if shift.hi >= c1:
                raise VBANotImplemented("inserting or deleting cells within a filter's rows, moving part of it")
    now = shift.moved(rect)
    at = {field: shift.cell(r1, c1 + field - 1) for field in fields}
    return now, {field: cell[1] - now[1] + 1 for field, cell in at.items() if cell is not None}


def band_after(shift, source, held, formatted, style_at, blank):
    """The cells of the band that a change to part of the rows or columns puts somewhere: {(line, other): (cell, None)}
    for those moved, or (None, style) for one with no record of its own, whose look goes with it.

    held: {(line, other): cell} of those that go or move; formatted: the lines (rows, or columns) formatted whole, whose
    look a cell with no record has; style_at(line, other): a cell's look; source: the line new cells look as; blank(other):
    their look with none."""
    band, step = range(shift.first, shift.last + 1), -shift.size if shift.deleted else shift.size
    lines = {k for k in formatted if k >= shift.lo} | {k - step for k in formatted if shift.lo <= k - step <= shift.top}
    if len(lines) * len(band) > 1_000_000:
        raise VBANotImplemented("moving a great many cells across rows or columns formatted whole")
    moved = {(k, o): (cell, None) for (k, o), cell in held.items()}
    moved |= {(k, o): (None, style_at(k, o)) for k in lines for o in band if (k, o) not in held}
    out = {}
    if not shift.deleted:
        for o in band:
            look = None, blank(o) if source is None else style_at(source, o)
            for k in range(shift.lo, shift.hi + 1):
                out[(k, o)] = look
    for (k, o), what in moved.items():
        if not (shift.deleted and k <= shift.hi) and k + step <= shift.top:
            out[(k + step, o)] = what
    return out


# ---------------------------------------------------------------------------
# One change
# ---------------------------------------------------------------------------


class _Plan:
    """One change to a sheet: all that Excel refuses, or that is not modelled, is met here, before anything moves."""

    def __init__(self, sheet, shift, emptying=None, adding=None):
        self.sheet, self.shift, self.book, self.adding = sheet, shift, sheet.book, adding
        self.grown = []  # tables with new rows among theirs, whose columns' formulas those want
        if not shift.deleted:
            self._check_edge()
        self._check_arrays()
        self.merged = self._merged_now()
        self.tables = [(t, _table_now(t, shift)) for t in tables.tables_on(sheet) if t is not adding]
        self.tables = [] if emptying is not None else self.tables
        if adding is not None:
            every = list(range(len(adding.columns)))
            self.tables.append((adding, ((adding.r1, adding.c1, adding.r2 + 1, adding.c2), every)))
        self.below = self._looks_below()
        self._check_table_formulas()
        self.filter, self.refilter = self._filter_now()

    def _check_edge(self):
        """Cells that hold something are not pushed off the sheet: error 1004; formats alone are (recorded)."""
        shift, limit = self.shift, self.shift.top - self.shift.size
        if limit <= 0:
            raise VBARuntimeError(1004, _REFUSED)
        for r, row in self.sheet.rows.items():
            if shift.down and r <= limit:
                continue
            for c, cell in row.items():
                line, other = (r, c) if shift.down else (c, r)
                if line > limit and shift.first <= other <= shift.last:
                    if cell.value is not None or cell.formula is not None:
                        raise VBARuntimeError(1004, _REFUSED)

    def _check_arrays(self):
        """Part of an array formula is not moved without the rest: error 1004 (recorded)."""
        shift = self.shift
        for rect in self.sheet.array_cells.values():
            if shift.reaches(rect):
                a, _, b, _ = shift.turn(rect)
                together = a > shift.hi or (a >= shift.lo and b <= shift.hi) if shift.deleted else a >= shift.lo
                if not (shift.covers(rect) and together):
                    raise VBARuntimeError(1004, _REFUSED)
        if any(shift.reaches(rect) for rect in self.sheet.spills.values()) and self.book._manual():
            raise VBANotImplemented("moving a spilled array while calculation is manual (unverified)")

    def _merged_now(self):
        """The merged areas follow as references do. One that only part of would move is taken apart; Excel asks
        first, unless DisplayAlerts is False."""
        shift, merged = self.shift, self.sheet.merged
        if any(shift.reaches(area) and not shift.covers(area) for area in merged):
            if self.book.app is None or self.book.app.settings.get("displayalerts", True):
                raise VBANotImplemented("moving part of a merged area: Excel asks whether to unmerge it")
        return merges_after(merged, shift)

    def _looks_below(self):
        """Whether new cells look as those after them. A row put in right under a table's header does (recorded)."""
        shift = self.shift
        if shift.deleted or not shift.down or shift.below or self.adding is not None:
            return shift.below
        under = [
            t for t in tables.tables_on(self.sheet) if t.header_rows and shift.lo == t.first and shift.reaches(t.rect)
        ]
        if not under or not shift.whole:
            return bool(under)
        for r in (shift.lo - 1, shift.lo):
            beyond = [c for c in (*self.sheet.rows.get(r, ()), *self.sheet.styled.get(r, ()))
                      if not under[0].c1 <= c <= under[0].c2]  # fmt: skip
            if beyond or r in self.sheet.row_formats:
                raise VBANotImplemented(
                    f"inserting a row under the header of table {under[0].name}, with cells beside it"
                )
        return True

    def _check_table_formulas(self):
        """A table all of which goes, with formulas or names left that read it: what they become is not known."""
        lost = {table.name.lower(): table.name for table, now in self.tables if now is None}
        if not lost:
            return
        texts = [name.text for name in self.book.all_names()]
        for s in self.book.sheets:
            for r, row in s.rows.items():
                for c, cell in row.items():
                    if cell.formula is not None and not (s is self.sheet and self.shift.cell(r, c) is None):
                        texts.append(cell.formula)
        for text in texts:
            for kind, piece in _pieces(text):
                if kind == "name" and piece.partition("[")[0].lower() in lost:
                    raise VBANotImplemented(
                        f"deleting table {lost[piece.partition('[')[0].lower()]}, which ={text} reads"
                    )

    def _filter_now(self):
        """What becomes of the sheet's filter: ((range, criteria), whether its rows are to be hidden again), with None
        for a filter that goes. Its range follows as a reference does, where the whole of it can (recorded)."""
        af = self.sheet.autofilter
        if af is None:
            return None, False
        after = filter_after(af.rect, af.criteria, self.shift)
        if after is None:
            return None, False
        now, fields = after
        criteria = {fields[field]: criterion for field, criterion in af.criteria.items() if field in fields}
        dropped = len(criteria) < len(af.criteria)
        if dropped and any(isinstance(c, UnsupportedCriterion) for c in criteria.values()):
            raise VBANotImplemented("deleting a filter's column, with another filtered in a way that is not modelled")
        return (now, criteria), dropped

    # --- carrying it out ---
    def carry_out(self):
        sheet, shift, book = self.sheet, self.shift, self.book
        if sheet.autofilter is not None and self.filter is None:
            sheet.remove_autofilter()  # it goes, and the rows it hid are shown
        for table, now in self.tables:  # before anything moves: formulas that read a column that goes
            gone = {name.lower() for i, name in enumerate(table.columns) if i not in now[1]} if now else ()
            if gone:
                book.rewrite(lambda text, t=table, g=gone: _without_columns(text, t, g))
        together = book.start_gone(sheet, shift)  # rows deleted one after another: the formulas are rewritten once
        spilled = [] if together else self._lift_spills()
        if not together:
            book.forget_formulas(sheet, *shift.area) if shift.deleted else None
        settled = shift.deleted and sheet.peak is not None and sheet.changed is SHIFTED  # as the last delete left it
        last = None if sheet.looks.unsure or settled else sheet.stale_area()
        if together:
            book.rows_gone(sheet, shift)
        self._follow_looks()
        if not shift.whole:
            _shift_cells(sheet, shift, self.below)
        elif shift.down:
            _shift_rows(sheet, shift, self.below)
        else:
            _shift_columns(sheet, shift, self.below)
        sheet.dimension = None  # the file's own word on what is in use no longer holds: sheet.styled says it now
        if last is not None:
            self._follow_last_cell(last)
        sheet.merged = self.merged
        self._follow_arrays()
        self._follow_tables()
        if self.filter is not None:
            af = sheet.autofilter
            (af.r1, af.c1, af.r2, af.c2), af.criteria = self.filter
        sheet.log.append(shift)
        sheet.changed = SHIFTED if shift.deleted else True
        book.note_shift(sheet, shift, self.below)
        if not together:
            book.follow(sheet, shift)
            book.spill_again(sheet, spilled)
        if self.refilter:
            if sheet.autofilter.criteria:
                apply_filter(sheet)
            else:
                sheet.show_again(range(sheet.autofilter.r1 + 1, sheet.autofilter.r2 + 1))
                book.rows_shown_changed(sheet)

    def _follow_last_cell(self, used):
        """Until the used range is settled, a Delete leaves the last cell where it was, and an Insert before it moves
        it on; cells put in further out than it take it out to them (recorded)."""
        sheet, shift = self.sheet, self.shift
        a, first, b, last = shift.turn(used)
        if not shift.deleted:
            if shift.whole and shift.lo <= a:
                a += shift.size
            if shift.lo <= b + 1:
                b = min(b + shift.size, shift.top)
                last = last if shift.whole else max(last, shift.last)
        r1, c1, r2, c2 = shift.turn((a, first, b, last))
        sheet.peak = None
        sheet.left(r1, c1)
        sheet.left(r2, c2)

    def _lift_spills(self):
        """A dynamic array whose cells move, or that something stood in the way of, spills afresh where its formula is
        now. Returns where those formulas will be."""
        sheet, out = self.sheet, []
        for (r, c), rect in list(sheet.spills.items()):
            cell = sheet.rows.get(r, {}).get(c)
            blocked = cell is not None and str(cell.value) == "#SPILL!"
            if self.shift.reaches(rect) or blocked:
                self.book.lift_spill(sheet, (r, c))
                at = self.shift.cell(r, c)
                if at is not None:
                    out.append(at)
        return out

    def _follow_arrays(self):
        sheet, at = self.sheet, self.shift.cell
        for name in ("spills", "array_cells"):
            held = getattr(sheet, name)
            if held:
                setattr(sheet, name, {at(*k): self.shift.moved(rect) for k, rect in held.items() if at(*k)})
        if sheet.dynamic_cm:
            sheet.dynamic_cm = {at(*k): cm for k, cm in sheet.dynamic_cm.items() if at(*k)}
        if sheet.spill_owner:
            sheet.spill_owner = {at(*k): at(*own) for k, own in sheet.spill_owner.items() if at(*k) and at(*own)}

    def _follow_tables(self):
        for table, now in self.tables:
            if now is None:
                del self.book.tables[table.name.lower()]
                continue
            (r1, c1, r2, c2), kept = now
            top, first, last = table.r1, table.first, table.last
            at = {self.shift.cell(r, table.c1) for r in table.bare}
            if len(kept) < len(table.columns):
                table.keep_columns(kept)
            table.r1, table.c1, table.r2, table.c2 = r1, c1, r2, c2
            table.bare = {cell[0] for cell in at if cell is not None}
            tables.follow_formulas(table, self.sheet, self.shift, first)
            if r1 == top and table.last > last and table is not self.adding:
                self.grown.append(table)
        for table in self.book.tables.values():
            if table.sheet is not self.sheet:
                tables.follow_formulas(table, self.sheet, self.shift, table.first)

    def _follow_looks(self):
        """What statements passed over (--skip-appearance) left: it moves with whole rows and columns; where a cell
        delete or insert reaches it, or its outermost cells go, the used range is no longer known."""
        looks, shift = self.sheet.looks, self.shift
        areas = [looks.cells] if looks.cells is not None else []
        areas += [(looks.rows[0], 1, looks.rows[1], MAX_COL)] if looks.rows is not None else []
        areas += [(1, looks.cols[0], MAX_ROW, looks.cols[1])] if looks.cols is not None else []
        areas += [(a, 1, b, MAX_COL) for a, b in looks.tall]
        for area in areas:
            if not shift.reaches(area) or area == (1, area[1], MAX_ROW, area[3]) and shift.down and shift.whole:
                continue
            a, _, b, _ = shift.turn(area)
            if not shift.whole or (shift.deleted and not (a > shift.hi or (a < shift.lo and b > shift.hi))):
                looks.unsure = True
        if not shift.deleted and shift.whole:  # a new row or column looks as the one it takes its look from
            source = shift.lo if self.below else shift.lo - 1
            if any(shift.turn(area)[0] <= source <= shift.turn(area)[2] for area in areas):
                edge = [area for area in areas if shift.turn(area)[0 if self.below else 2] == source]
                if edge:
                    looks.unsure = True
        looks.follow(shift)


# ---------------------------------------------------------------------------
# The sheet's own cells, formats and hidden lines
# ---------------------------------------------------------------------------


def _shift_keys(held, shift, copy_from=None):
    """Move what a dict or a set holds by line (a row's cells, its format, whether it is hidden). copy_from: the line
    new lines take a dict's value, or their place in a set, from."""
    lo, hi, size = shift.lo, shift.hi, shift.size
    given = not shift.deleted and copy_from in held
    first, last, step = (hi + 1, shift.top, -size) if shift.deleted else (lo, shift.top - size, size)
    if isinstance(held, set):
        moved = {k + step for k in held if first <= k <= last}
        held.difference_update([k for k in held if k >= lo])
        held |= moved
        if given:
            held.update(range(lo, hi + 1))
        return
    value = held[copy_from] if given else None
    moved = {k + step: v for k, v in held.items() if first <= k <= last}
    past = [k for k in held if k >= lo]
    if len(past) * 2 > len(held):  # quicker built again than taken out one by one
        stay = {k: v for k, v in held.items() if k < lo}
        held.clear()
        held.update(stay)
    else:
        for k in past:
            del held[k]
    held.update(moved)
    if given:
        held.update(dict.fromkeys(range(lo, hi + 1), value))


def _source(shift, below):
    """The line new lines look as, by its number before the change; None for the sheet's first line, unless below."""
    if shift.deleted:
        return None
    return shift.lo if below else shift.lo - 1 or None


def _shift_rows(sheet, shift, below):
    """Whole rows: each takes its cells, its format and whether it is hidden with it. A new row takes the formats of
    the row before it (or after it), cell by cell, and is not hidden (recorded)."""
    source = _source(shift, below)
    looks = [(c, cell.style) for c, cell in (sheet.rows.get(source) or {}).items()]
    last = sheet.row_style(MAX_ROW) if shift.deleted else None
    _shift_keys(sheet.rows, shift)
    _shift_keys(sheet.row_formats, shift, source)
    _shift_keys(sheet.row_unlocked, shift, source)
    _shift_keys(sheet.row_given, shift, source)
    _shift_keys(sheet.styled, shift, source)
    _shift_keys(sheet.hidden_rows, shift)
    _shift_keys(sheet.manual_hidden, shift)
    if shift.deleted:
        for r in range(MAX_ROW - shift.size + 1, MAX_ROW + 1) if last is not None else ():
            sheet._set_row_style(r, last)  # noqa: SLF001 - see _shift_columns
        return
    for r in range(shift.lo, shift.hi + 1):
        cells = {c: Cell(None, None, *style) for c, style in looks if style != sheet.inherited(r, c)}
        if cells:
            sheet.rows[r] = cells


def _shift_columns(sheet, shift, below):
    source = _source(shift, below)
    looks = [(r, row[source].style) for r, row in sheet.rows.items() if source in row]
    for r in list(sheet.rows):
        _shift_keys(sheet.rows[r], shift)
        if not sheet.rows[r]:
            del sheet.rows[r]
    last = sheet.col_style(MAX_COL)
    _shift_keys(sheet.col_formats, shift, source)
    _shift_keys(sheet.col_unlocked, shift, source)
    _shift_keys(sheet.col_given, shift, source)
    if shift.deleted and last != NORMAL:  # columns that come in at the sheet's end look as its last one (recorded)
        sheet._set_col_styles(dict.fromkeys(range(MAX_COL - shift.size + 1, MAX_COL + 1), last))  # noqa: SLF001
    width = sheet.own_widths.get(MAX_COL)
    _shift_keys(sheet.own_widths, shift, source)
    if shift.deleted and width is not None:
        sheet.own_widths.update(dict.fromkeys(range(MAX_COL - shift.size + 1, MAX_COL + 1), width))
        sheet.widths_deleted = True
    _shift_keys(sheet.hidden_cols, shift)
    kept = set(sheet.cols_kept)  # in use for having been hidden: they move, a new column takes its place among them
    _shift_keys(kept, shift, source)  # from the one before, and with columns deleted the old places stay (recorded)
    sheet.cols_kept = kept | sheet.cols_kept if shift.deleted else kept
    moved = {}  # rows of a sheet are mostly styled alike: each different one is worked out once
    for r, cols in list(sheet.styled.items()):
        if cols not in moved:
            new = set(cols)
            _shift_keys(new, shift, source)
            moved[cols] = tuple(sorted(new))
        sheet.styled[r] = moved[cols]
        if not moved[cols]:
            del sheet.styled[r]
    sheet.col_widths = _shift_widths(sheet.col_widths, shift, source)
    for r, style in looks:
        for c in range(shift.lo, shift.hi + 1) if not shift.deleted else ():
            if style != sheet.inherited(r, c):
                sheet.rows.setdefault(r, {})[c] = Cell(None, None, *style)


def _shift_widths(widths, shift, source):
    """The columns' widths, [(first, last, width)]: a new column is as wide as the one it takes its look from."""
    out = []
    lo, hi, size = shift.lo, shift.hi, shift.size
    for first, last, width in widths:
        if first < lo:
            out.append((first, min(last, lo - 1), width))
        if shift.deleted:
            if last > hi:
                out.append((max(first, hi + 1) - size, last - size, width))
        elif last >= lo and max(first, lo) + size <= MAX_COL:
            out.append((max(first, lo) + size, min(last + size, MAX_COL), width))
        if not shift.deleted and source is not None and first <= source <= last:
            out.append((lo, hi, width))
    return sorted(out)


def _shift_cells(sheet, shift, below):
    """Cells, not whole rows or columns: each takes its value and its format with it, a format that was its row's or
    its column's too, where the place it goes to has another. New cells take the format of the ones before them (or
    after them); with none before, that of the column they are in, or of the row."""
    down = shift.down
    band = range(shift.first, shift.last + 1)

    def at(line, other):
        return (line, other) if down else (other, line)

    held = {}  # (line, other) -> the cells of the band that go or move
    if down:
        for r, row in sheet.rows.items():
            if r >= shift.lo:
                for c in row if len(row) < len(band) else [c for c in band if c in row]:
                    if shift.first <= c <= shift.last:
                        held[(r, c)] = row[c]
    else:
        for r in [r for r in sheet.rows if shift.first <= r <= shift.last]:
            for c, cell in sheet.rows[r].items():
                if c >= shift.lo:
                    held[(c, r)] = cell
    source = _source(shift, below)
    new = band_after(
        shift,
        source,
        held,
        sheet.row_formats if down else sheet.styled_cols(),
        lambda k, o: sheet.style_at(*at(k, o)),
        sheet.col_style if down else lambda r: sheet.row_style(r) or NORMAL,
    )
    styled = {(r, c) for r, cols in sheet.styled.items() for c in cols
              if (r if down else c) >= shift.lo - 1 and shift.first <= (c if down else r) <= shift.last}  # fmt: skip
    for k, o in held:
        r, c = at(k, o)
        del sheet.rows[r][c]
        if not sheet.rows[r]:
            del sheet.rows[r]
    for (k, o), (cell, style) in new.items():
        r, c = at(k, o)
        cell = cell or Cell(None, None, *style)
        if cell.value is not None or cell.formula is not None or cell.style != sheet.inherited(r, c):
            sheet.rows.setdefault(r, {})[c] = cell
    if styled:
        _shift_styled(sheet, shift, styled, source)


def _shift_styled(sheet, shift, cells, source):
    """The cells the file gives a look (sheet.styled) follow too, those of the band near or past the change given."""
    before = {(r, c) for r, c in cells if (r if shift.down else c) >= shift.lo}
    after = {at for r, c in before if (at := shift.cell(r, c)) is not None}
    if source is not None:
        for r, c in cells:
            if (r if shift.down else c) == source:
                after.update((k, c) if shift.down else (r, k) for k in range(shift.lo, shift.hi + 1))
    rows = {}
    for r, _ in before | after:
        rows.setdefault(r, set(sheet.styled.get(r, ())))
    for r, c in before - after:
        rows[r].discard(c)
    for r, c in after:
        rows[r].add(c)
    for r, cols in rows.items():
        if cols:
            sheet.styled[r] = tuple(sorted(cols))
        else:
            sheet.styled.pop(r, None)
