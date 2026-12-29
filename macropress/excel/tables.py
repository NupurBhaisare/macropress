"""What a table does by itself when cells in it or beside it are written (tests/parity, TTbGrow to TTbHead): it takes
in a row or a column written against its edge, fills a column with the formula given to one of its cells, gives a new
row its columns' formulas, and renames a column with its header. The objects a macro asks for are in listobjects.py;
rows put in and taken out go through shifting.py."""

import re
from contextlib import contextmanager

from .. import formula as fx, structured
from ..errors import VBANotImplemented, VBARuntimeError
from ..values import XLError, format_double
from .addresses import _pieces, col_letters, formula_to_r1c1, moved_references, shift_formula
from .areas import overlap
from .constants import PENDING
from .storage import TableColumn

_REFUSED = "Application-defined or object-defined error"
_SPACED = re.compile(r"\[\s+\[|\]\s+[\],:]|[,:]\s+\[")
_LISTS = [names.split() for names in (
    "January February March April May June July August September October November December",
    "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec",
    "Sunday Monday Tuesday Wednesday Thursday Friday Saturday", "Sun Mon Tue Wed Thu Fri Sat",
)]  # fmt: skip


def tables_on(sheet):
    return [table for table in sheet.book.tables.values() if table.sheet is sheet]


def table_at(sheet, r, c):
    """The table the cell is in, or None."""
    return next((t for t in tables_on(sheet) if t.r1 <= r <= t.r2 and t.c1 <= c <= t.c2), None)


# ---------------------------------------------------------------------------
# A table in a formula as it is entered
# ---------------------------------------------------------------------------


def entered(book, text, sheet=None, cell=None):
    """A formula given to a cell (or to a name, which is in none), its references to tables written as a file has them,
    in the capitals the table and its columns have: [@Qty], which a cell of the table may say, is
    Table1[[#This Row],[Qty]]. A table or a column there is not is error 1004."""
    lower = text.lower()
    if "[" not in text and not any(name in lower for name in book.tables):
        return text
    own = table_at(sheet, *cell) if cell is not None else None
    binds, out, pieces = fx.binds(text), [], _pieces(text)
    for i, (kind, piece) in enumerate(pieces):
        if kind is None and piece.startswith("[") and not binds:
            if i + 1 < len(pieces) and pieces[i + 1][0] in fx.REFERENCE_KINDS:  # [Book2]Sheet1!A1
                out.append(piece)
                continue
            own = own or _beside(book, sheet, cell, text)
            if own is None:
                raise VBARuntimeError(1004, _REFUSED)
            kind, piece = "name", own.name + piece
        if kind == "name" and ("[" in piece or (not binds and piece.lower() in book.tables)):
            piece = _named(book, piece)
        out.append(piece)
    return "".join(out)


def _beside(book, sheet, cell, text):
    """The table that takes in the cell right of it when it is written, whose columns it may name (recorded)."""
    if cell is None:
        return None
    r, c = cell
    for table in tables_on(sheet):
        if table.r1 < r <= table.last and c == table.c2 + 1 and not sheet.protects():
            settings = book.app.settings if book.app is not None else {}
            alone = Written(sheet, (r, c, r, c), "formula")
            if settings.get("autoexpandlistrange", True) and not alone.any_in(table.r1, c, table.r2, c, True):
                return table
        if table.r1 <= r <= table.r2 and c == table.c2 + 1:
            raise VBANotImplemented(f"={text} in a cell beside table {table.name} (unverified)")
    return None


def _named(book, piece):
    table = book.tables.get(piece.partition("[")[0].lower())
    if table is None:
        raise VBARuntimeError(1004, _REFUSED)
    if "[" not in piece:
        return f"{table.name}[]"
    found = structured.read(piece)
    if found is None:
        if _SPACED.search(piece):
            raise VBANotImplemented(f"a formula with {piece}: Excel keeps the spaces in it")
        raise VBARuntimeError(1004, _REFUSED)
    names = {name.lower(): name for name in table.columns}
    if any(name.lower() not in names for name in found[2]):
        raise VBARuntimeError(1004, _REFUSED)
    return structured.written(table.name, found[1], [names[name.lower()] for name in found[2]])


def taking_one(book, text, sheet):
    """A formula that is not a dynamic array, as it is kept: where Excel takes one value of a table's column,
    =Table1[Qty]*2, it writes the formula's own row, =Table1[@Qty]*2 (recorded); not in a table of one row."""
    if "[" not in text or not book.tables:
        return text

    def one(piece):
        table = book.tables.get(piece.partition("[")[0].lower())
        found = structured.read(piece) if table is not None else None
        if found is None or found[1] or len(found[2]) != 1:
            return piece
        if table.sheet is not sheet:
            raise VBANotImplemented(f"the formula ={text}, which takes one value of a column of another sheet's table")
        return structured.written(table.name, ("#This Row",), found[2])

    whole = [p for kind, p in _pieces(text) if kind == "name" and "[" in p and one_column(p)]
    if not whole:
        return text
    new = fx.one_of_columns(text, fx.ref_size(book, sheet, least=1), one)
    if new is None:
        raise VBANotImplemented(f"the formula ={text}: which value of a table's column Excel takes")
    return new


def one_column(piece):
    found = structured.read(piece)
    return found is not None and not found[1] and len(found[2]) == 1


# ---------------------------------------------------------------------------
# After a write
# ---------------------------------------------------------------------------


class Written:
    """A write just made: its area; how: "values", "formula" (one formula for all of it), "paste", "fill" or
    "clear"."""

    def __init__(self, sheet, area, how):
        self.sheet, self.how = sheet, how
        self.r1, self.c1, self.r2, self.c2 = area

    def cell(self, r, c):
        return self.sheet.rows.get(r, {}).get(c)

    def holds(self, r, c):
        cell = self.cell(r, c)
        return cell is not None and (cell.value is not None or cell.formula is not None)

    def any_in(self, r1, c1, r2, c2, but_written=False):
        """Whether a cell of the rectangle holds something (but_written: one the write did not reach)."""
        for r in range(r1, r2 + 1):
            for c in self.sheet.rows.get(r) or ():
                if c1 <= c <= c2 and self.holds(r, c):
                    if not (but_written and self.r1 <= r <= self.r2 and self.c1 <= c <= self.c2):
                        return True
        return False

    def one_formula_row(self):
        """Whether the write is one row, every cell of it a formula: what stops a table taking in rows (recorded)."""
        if self.r1 != self.r2:
            return False
        cells = [self.cell(self.r1, c) for c in range(self.c1, self.c2 + 1)]
        return all(cell is not None and cell.formula is not None for cell in cells)


def written(sheet, area, how):
    """Cells of the area were written: what the sheet's tables make of it."""
    if not sheet.book.tables or sheet.book.tables_held:
        return
    near = (max(area[0] - 1, 1), max(area[1] - 1, 1), area[2], area[3])
    for table in tables_on(sheet):
        if overlap(near, (table.r1, table.c1, table.r2, table.c2)):
            _after(table, Written(sheet, area, how))


def _after(table, w):
    app = table.sheet.book.app
    settings = app.settings if app is not None else {}
    down = w.how != "clear" and settings.get("autoexpandlistrange", True) and _grows_down(table, w)
    right = w.how != "clear" and settings.get("autoexpandlistrange", True) and _grows_right(table, w)
    if (down or right) and table.sheet.protects():
        return
    if (down or right) and table.filtered and any(w.r1 <= r <= min(w.r2, table.r2) for r in table.sheet.hidden_rows):
        raise VBANotImplemented(f"a write that makes table {table.name} larger over rows its filter hides")
    was = table.last  # the last row of data before
    used = table.blank and w.how != "clear" and w.any_in(table.first, table.c1, table.first, table.c2)
    used = used and w.r1 <= table.first <= w.r2
    lone = down and w.how != "fill" and w.one_formula_row()
    if down:
        if table.stuck is None:
            raise VBANotImplemented(
                f"a write below table {table.name}: whether Excel takes it in, after what went before"
            )
        if (
            w.how == "fill"
            and w.r2 == was + 1
            and all((cell := w.cell(w.r2, c)) is not None and cell.formula is not None for c in range(w.c1, w.c2 + 1))
        ):
            table.stuck = None
        _grow_down(table, w.r2)
        if lone:
            table.stuck = True
            table.bare.add(w.r2)
    elif right:
        _grow_right(table, w)
    _rename_headers(table, w)
    if right:
        table.sheet.book.table_changed(table)
    if used:
        table.blank = False
    _set_columns(table, w, was if down else None, lone, settings.get("autofillformulasinlists", True))
    if used:
        fill_rows(table, table.first, table.first)
        if w.one_formula_row():
            table.stuck = table.stuck or None
    if down and not lone:
        fill_rows(table, was + 1, table.last)


def _grows_down(table, w):
    """Whether the table takes in rows written below it: they start at its last row's next or above, are within its
    columns, and hold something, and the rest of the new rows is empty (recorded)."""
    if not (w.r1 <= table.r2 + 1 <= w.r2 and table.c1 <= w.c1 and w.c2 <= table.c2):
        return False
    if table.totals_rows or table.stuck or (table.blank and w.r1 > table.first):
        return False
    if not w.any_in(table.r2 + 1, w.c1, w.r2, w.c2):
        return False
    new = (table.r2 + 1, table.c1, w.r2, table.c2)
    if w.any_in(*new, but_written=True) or any(overlap(new, area) for area in table.sheet.merged):
        return False
    if table.stuck is None or table.sheet.protects():
        return not table.sheet.protects()
    _check_growth(table, w, new)
    if w.r1 < table.r1:
        raise VBANotImplemented(f"a write that starts above table {table.name} and ends below it (unverified)")
    return True


def _grows_right(table, w):
    """The same for columns written beside it, with its rows, totals and all."""
    if not (w.c1 <= table.c2 + 1 <= w.c2 and table.r1 <= w.r1 and w.r2 <= table.r2):
        return False
    if not w.any_in(w.r1, table.c2 + 1, w.r2, w.c2):
        return False
    new = (table.r1, table.c2 + 1, table.r2, w.c2)
    if w.any_in(*new, but_written=True) or any(overlap(new, area) for area in table.sheet.merged):
        return False
    if table.sheet.protects():
        return False
    _check_growth(table, w, new)
    if w.c1 < table.c1:
        raise VBANotImplemented(f"a write that starts left of table {table.name} and ends right of it (unverified)")
    return True


def _check_growth(table, w, new):
    if not table.header_rows:
        raise VBANotImplemented(f"a write beside table {table.name}, which has no header row (unverified)")
    if any(t is not table and overlap(new, (t.r1, t.c1, t.r2, t.c2)) for t in tables_on(table.sheet)):
        raise VBANotImplemented(f"a write between table {table.name} and another (unverified)")


class Stretched:
    """How references follow a table whose rows of data change with no cell of theirs moving: a change like a Shift, for
    shifting.followed. Only what is within the table's columns does.

    rows: "more", its rows go on to `to` where they ended at `was`: a range that ends there and starts at the header or
    the first row does too. "first", rows put in before the first one: a range of just the data rows starts there still.
    "used", the blank row of an emptied table given to a new row: the one cell in it is #REF! to what named it, and a
    range that starts there and goes on below starts one down (all recorded)."""

    down, whole, deleted = True, False, False

    def __init__(self, table, rows, was, to, put=False):
        self.rows, self.was, self.to = rows, was, to
        self.put = put  # whether the rows it goes on to were put in just before
        self.first, self.top, self.c1, self.c2 = table.first, table.r1, table.c1, table.c2
        self.ends = {was}  # the last rows of data the table had, one after another
        self.edge = {"more": was, "first": to, "used": table.first}[rows]  # the row that what follows it ends in, or is

    def goes_on(self, other):
        """Take in the change made next, where it is the same table's rows going on. Whether it was."""
        if not (self.rows == other.rows == "more" and self.to == other.was):
            return False
        if (self.first, self.top, self.c1, self.c2) != (other.first, other.top, other.c1, other.c2):
            return False
        self.ends, self.to = self.ends | other.ends, other.to
        return True

    def moved(self, rect):
        """Where a reference written as a range goes."""
        return self._named(rect, several=True)

    def one(self, rect):
        """Where a reference to one cell goes; None where Excel writes #REF!."""
        return self._named(rect, several=False)

    def _named(self, rect, several):
        r1, c1, r2, c2 = rect
        if c1 < self.c1 or c2 > self.c2:
            return rect
        if self.rows == "more":
            return (r1, c1, self.to, c2) if several and r2 in self.ends and self.top <= r1 <= self.first else rect
        if self.rows == "first":
            by = self.to - self.was
            return (self.first, c1, r2, c2) if several and (r1, r2) == (self.first + by, self.to) else rect
        if r1 == self.first:
            if not several:
                return None
            return rect if r2 == r1 else (r1 + 1, c1, r2, c2)
        return rect

    def cell(self, r, c):
        return r, c


class Widened:
    """A table took in columns written beside it. No reference follows; a chart of the whole table gets a series more
    (recorded), which the save does not give it."""

    def __init__(self, table, c2):
        self.name, self.rect = table.name, (table.r1, table.c1, table.r2, c2)


def stretched(text, key, table, change, find):
    """The formula of a cell (key: its sheet, row and column), or of a name (None), after a Stretched."""
    from .shifting import followed  # noqa: PLC0415 - shifting imports this module

    new = followed(text, key and key[0], table.sheet, change, find)
    if new != text and key is not None and _runs_on(text, new) and _one_of_several(text, *key, table, change, find):
        raise VBANotImplemented(
            f"a new row of table {table.name}, which ={text} reads: Excel follows it in a formula entered by itself, "
            "and not in one filled down with others"
        )
    return new


def _runs_on(text, new):
    """Whether a range that changed is written with the same $ at both ends and not all of them: Excel leaves such a
    one as it was in cells filled together (recorded)."""
    for (kind, old), (_, now) in zip(_pieces(text), _pieces(new), strict=True):
        if old != now and kind in fx.REFERENCE_KINDS and ":" in fx.ref_parts(old)[1]:
            (a, _, b, _), (c, _, d, _) = (fx.END.fullmatch(end).groups() for end in fx.ref_parts(old)[1].split(":"))
            if (a, b) == (c, d) and not (a and b):
                return True
    return False


def _one_of_several(text, sheet, r, c, table, change, find):
    """Whether a cell beside this one holds the same formula, seen from where it is. A row put in at the table's end,
    just before the change, may have moved what that one reads and not what this one does."""
    from .shifting import Shift, followed  # noqa: PLC0415 - shifting imports this module

    own, undo = None, Shift((change.was + 1, table.c1, change.to, table.c2), True, True)
    for r2, c2 in ((r + 1, c), (r - 1, c), (r, c + 1), (r, c - 1)):
        cell = sheet.rows.get(r2, {}).get(c2)
        if cell is not None and cell.formula is not None:
            own = own or formula_to_r1c1(text, r, c).lower()
            if formula_to_r1c1(cell.formula, r2, c2).lower() == own:
                return True
            if change.put:
                before = followed(cell.formula, sheet, table.sheet, undo, find)
                if formula_to_r1c1(before, r2, c2).lower() == own:
                    return True
    return False


def stretch_columns(book, table, change):
    """What tables fill their columns with, after a Stretched of one of them: it follows as the formula in the first
    row of data does. The table's own stay for rows put in at its top (recorded)."""
    from .shifting import followed  # noqa: PLC0415 - shifting imports this module

    for t in book.tables.values():
        for i, text in enumerate(t.formulas):
            new = text and followed(text, t.sheet, table.sheet, change, book.find_sheet)
            if new != text and (t is not table or change.rows == "more"):
                t.formulas[i] = new
            elif new != text and change.rows == "used":
                t.unsure[i] = f"what ={text} of its column {t.columns[i]} reads now"


def follow_cut(book, cut, dest):
    """The same after cells were cut and pasted (see addresses.moved_references)."""
    for table in book.tables.values():
        for i, text in enumerate(table.formulas):
            if text is None or not any(kind in fx.REFERENCE_KINDS for kind, _ in _pieces(text)):
                continue
            down, find = table.last - table.first, book.find_sheet
            first = moved_references(text, table.sheet, table.sheet, cut, dest, find)
            last = moved_references(shift_formula(text, down, 0), table.sheet, table.sheet, cut, dest, find)
            table.formulas[i] = first
            if "#REF!" in first or shift_formula(first, down, 0) != last:
                table.unsure[i] = f"what ={text} of its column {table.columns[i]} reads now"


def _grow_down(table, to):
    was, table.r2 = table.last, to
    stretch(table, "more", was)


def stretch(table, rows, was, put=False):
    """The table has other rows of data than it had: what names them follows, and is kept for the save."""
    book = table.sheet.book
    book.stretch(table, Stretched(table, rows, was, table.last, put))
    change = Stretched(table, rows, was, table.last)  # one of its own, which may take in what comes next
    last = book.shifts[-1] if book.shifts else (None, None, False)
    if not (last[0] is table.sheet and isinstance(last[1], Stretched) and last[1].goes_on(change)):
        book.shifts.append((table.sheet, change, False))
    table.sheet.changed = True


def _grow_right(table, w):
    """New columns, each named by its header, or after the one before it where that is empty."""
    sheet = table.sheet
    sheet.book.shifts.append((sheet, Widened(table, table.c2), False))
    for c in range(table.c2 + 1, w.c2 + 1):
        table.columns.append(None)
        table.formulas.append(None)
        table.marks.append(TableColumn())
        table.c2 = c
        if not w.holds(table.r1, c):
            _write_header(table, len(table.columns) - 1, _next_header(table, len(table.columns) - 1))
    sheet.changed = True


def _write_header(table, i, name):
    sheet, r, c = table.sheet, table.r1, table.c1 + i
    table.columns[i] = name
    sheet._store(r, c, name, None, *sheet.style_at(r, c))
    sheet.changed = True
    sheet.book.cells_changed(sheet, r, c, r, c)


def _next_header(table, i):
    """What Excel calls a new column: the last header counted on, as AutoFill would (Q1, Q2; 2023, 2024; Jan, Feb), or
    Column1, the first number no column has."""
    taken = {name.lower() for name in table.columns if name is not None}
    last = table.columns[i - 1]
    if last is None:  # its header was written with the rest, and it is named after them all
        last = _header_text(table, i - 1)
    counted = _counted_on(last)
    if counted is None:
        return _numbered("Column", taken, 1)
    return counted if counted.lower() not in taken else _numbered(last, taken, 2)


def _counted_on(name):
    for names in _LISTS:
        if name in names:
            return names[(names.index(name) + 1) % len(names)]
        if name.lower() in map(str.lower, names):
            raise VBANotImplemented(f"a new column of a table after {name!r}: what Excel calls it")
    m = re.fullmatch(r"(.*?)(\d+)", name, re.S)
    if re.match(r"(?i)q(?:tr|uarter)?\.? ?\d+", name) and not (m and len(m[2]) == 1 and m[2] in "123" or len(name) > 2 and m
                                                              and re.fullmatch(r"(?i)q\d\d+", name)):  # fmt: skip
        raise VBANotImplemented(f"a new column of a table after {name!r}: what Excel calls it")
    if m is None:
        if re.match(r"\d", name):
            raise VBANotImplemented(f"a new column of a table after {name!r}: what Excel calls it")
        return None
    return m[1] + str(int(m[2]) + 1).zfill(len(m[2]))


def _numbered(name, taken, n):
    while f"{name}{n}".lower() in taken:
        n += 1
    return f"{name}{n}"


def _rename_headers(table, w):
    """Headers written, or cleared, name their columns, one name to a column: a, a is a, a2 (recorded)."""
    if not table.header_rows or not (w.r1 <= table.r1 <= w.r2):
        return
    old = list(table.columns)
    mine = range(max(w.c1, table.c1) - table.c1, min(w.c2, table.c2) - table.c1 + 1)
    new = list(old)
    for i in mine:
        new[i] = _header_text(table, i)
    seen = set()
    for i, name in enumerate(new):
        taken = {n.lower() for j, n in enumerate(new) if n is not None and j != i}
        if name is None:
            new[i] = _numbered("Column", taken, 1)
        elif name.lower() in seen:
            new[i] = _numbered(name, taken, 2)
        seen.add(new[i].lower())
    for i, name in enumerate(new):
        cell = w.cell(table.r1, table.c1 + i)
        if cell is None or cell.value != name or cell.formula is not None:
            _write_header(table, i, name)
    renamed = {a: b for a, b in zip(old, new, strict=True) if a is not None and a != b}
    table.columns = new
    if renamed:
        renamed_columns(table, renamed)


def _header_text(table, i):
    sheet, r, c = table.sheet, table.r1, table.c1 + i
    cell = sheet.rows.get(r, {}).get(c)
    if cell is None or (cell.value is None and cell.formula is None) or cell.value == "":
        return None
    v = cell.value
    if cell.formula is not None or isinstance(v, XLError) or (not isinstance(v, str) and cell.numfmt is not None):
        raise VBANotImplemented(
            f"the header {col_letters(c)}{r} of table {table.name} given a formula, a date or an error"
        )
    return v if isinstance(v, str) else ("TRUE" if v else "FALSE") if isinstance(v, bool) else format_double(v)


def rename_table(table, name):
    """ListObject.Name: every formula that names the table names it anew (recorded)."""
    from .names import check_name  # noqa: PLC0415 - names imports range

    book, old = table.sheet.book, table.name
    try:
        check_name(name)
    except VBARuntimeError as err:
        raise VBANotImplemented(f"giving a table the name {name!r}, which Excel does not take") from err
    others = [t.name.lower() for t in book.tables.values() if t is not table]
    if name.lower() in others or name.lower() in book.names:
        raise VBANotImplemented(f"giving a table the name {name!r}, which something else has")

    def change(text):
        out = []
        for kind, piece in _pieces(text):
            table_name, bracket, rest = piece.partition("[")
            if kind == "name" and table_name.lower() == old.lower():
                piece = name + bracket + rest
            out.append(piece)
        return "".join(out)

    book.settle()
    book.tables = {(name if t is table else t.name).lower(): t for t in book.tables.values()}
    table.name = name
    book.rewrite(change)
    table.sheet.changed = True


def renamed_columns(table, renamed):
    """Every formula that names one of the columns names it anew: renamed is {old name: new name}."""
    names = {old.lower(): new for old, new in renamed.items()}

    def change(text):
        out = []
        for kind, piece in _pieces(text):
            if kind == "name" and "[" in piece and piece.partition("[")[0].lower() == table.name.lower():
                found = structured.read(piece)
                if found is not None and any(name.lower() in names for name in found[2]):
                    piece = structured.written(table.name, found[1], [names.get(n.lower(), n) for n in found[2]])
            out.append(piece)
        return "".join(out)

    table.sheet.book.rewrite(change)
    table.sheet.changed = True


# ---------------------------------------------------------------------------
# The formula of a column
# ---------------------------------------------------------------------------


def formula_for(table, i, r):
    """The formula a column fills the cell in row r with, or None."""
    if i in table.unsure:
        raise VBANotImplemented(f"a new row of table {table.name}: {table.unsure[i]}")
    text = table.formulas[i]
    return None if text is None else shift_formula(text, r - table.first, 0)


def fill_rows(table, r1, r2):
    """The rows r1 to r2 are new: their empty cells take their columns' formulas."""
    sheet = table.sheet
    app = sheet.book.app
    for i in range(len(table.columns)):
        if table.formulas[i] is None and i not in table.unsure:
            continue
        for r in range(r1, r2 + 1):
            cell = sheet.rows.get(r, {}).get(table.c1 + i)
            if cell is None or (cell.value is None and cell.formula is None):
                if app is not None and not app.settings.get("autofillformulasinlists", True):
                    raise VBANotImplemented("a new row of a table with AutoCorrect.AutoFillFormulasInLists off")
                sheet.put(r, table.c1 + i, PENDING, formula_for(table, i, r))


def _set_columns(table, w, was, lone, fills):
    """What the write makes of the columns' formulas. All of a column written over has the formula it was given, or
    none; a formula given to one row goes to the rest where they are empty, or hold the column's formula (recorded).
    was: the last row before the table grew, where it did."""
    last = table.last if was is None else was
    if table.blank or not (w.r1 <= table.last and w.r2 >= table.first):
        return
    for i in range(max(w.c1, table.c1) - table.c1, min(w.c2, table.c2) - table.c1 + 1):
        if w.r1 <= table.first and w.r2 >= last:
            _whole_column(table, i, w)
        elif lone or w.how in ("clear", "fill") or w.r1 != w.r2:
            continue
        elif w.how != "clear" and _formula_at(w, w.r1, table.c1 + i) is not None:
            _one_cell(table, i, w, fills)


def _formula_at(w, r, c):
    cell = w.cell(r, c)
    return None if cell is None else cell.formula


def one_formula(a, b):
    """Whether two formulas are one, a file's _xlfn. and the like aside."""
    return a == b or (a is not None and b is not None and fx.display_syntax(a) == fx.display_syntax(b))


def _whole_column(table, i, w):
    c = table.c1 + i
    texts = [_formula_at(w, r, c) for r in range(table.first, min(w.r2, table.last) + 1)]
    if all(text is None for text in texts):
        table.formulas[i] = None
        table.unsure.pop(i, None)
        return
    first = texts[0]
    if first is not None and all(
        text is not None and one_formula(shift_formula(first, n, 0), text) for n, text in enumerate(texts)
    ):
        _keep_formula(table, i, first)
    else:  # several, or some of them values: the column has none (recorded)
        table.formulas[i] = None
        table.unsure.pop(i, None)


def _keep_formula(table, i, text):
    """The column's formula, as for the first row of data."""
    table.formulas[i] = text
    table.unsure.pop(i, None)
    if _needs_dynamic(table, table.first, i, text):
        table.unsure[i] = f"its column {table.columns[i]} holds a dynamic array formula"


def _needs_dynamic(table, r, i, text):
    """Whether the cell's formula is a dynamic array's, and would not be the same entered as one that is not."""
    book = table.sheet.book
    return book.is_dynamic(table.sheet, r, table.c1 + i) and fx.needs_arrays(
        fx.display_syntax(text), fx.ref_size(book, table.sheet)
    )


def _one_cell(table, i, w, fills):
    """A formula given to one cell of a column."""
    r, c = w.r1, table.c1 + i
    if r in table.bare:
        if table.formulas[i] is None and i not in table.unsure:
            raise VBANotImplemented(f"a formula in a row of table {table.name} that a formula below it added")
        return
    text, sheet = _formula_at(w, r, c), table.sheet
    others = [k for k in range(table.first, table.last + 1) if k != r and k not in table.bare]
    held = [k for k in others if w.holds(k, c)]
    if held:
        if i in table.unsure:
            raise VBANotImplemented(f"a formula in table {table.name}: {table.unsure[i]}")
        own = table.formulas[i]
        if own is None or not all(
            one_formula(_formula_at(w, k, c), shift_formula(own, k - table.first, 0)) for k in held
        ):
            return
        if len(held) < len(others):
            if r + 1 in held:
                raise VBANotImplemented(
                    f"a formula above others of its column in table {table.name}, some of which are blank (Excel "
                    "changes some of them)"
                )
            return
    if not fills:
        return
    if sheet.protects():
        raise VBANotImplemented(
            f"a formula that fills a column of table {table.name} on a protected sheet (unverified)"
        )
    first = shift_formula(text, table.first - r, 0)
    if _needs_dynamic(table, r, i, text):
        raise VBANotImplemented(f"a dynamic array formula in a column of table {table.name}")
    for k in others:
        sheet.put(k, c, PENDING, shift_formula(first, k - table.first, 0))
    table.formulas[i] = first
    table.unsure.pop(i, None)


def follow_formulas(table, sheet, shift, first):
    """The columns' formulas after cells of `sheet` moved, the table's own maybe among them (first: its first row of
    data before): as the formula in the first row of data does, but where rows are put in at that row, or taken out from
    it on: then they stay as they were (recorded)."""
    from .shifting import followed  # noqa: PLC0415 - shifting imports this module

    if sheet is table.sheet and shift.down and shift.lo == first and shift.covers(table.rect):
        return
    for i, text in enumerate(table.formulas):
        if text is not None:
            table.formulas[i] = followed(text, table.sheet, sheet, shift, sheet.book.find_sheet)


# ---------------------------------------------------------------------------
# Range("Table1[Qty]"), and Replace
# ---------------------------------------------------------------------------


def named_cells(book, text):
    """The cells Range("Table1[Qty]") names; error 1004 where it names none (recorded)."""
    from .range import Range  # noqa: PLC0415 - range imports this module

    pieces = list(fx.pieces(text))
    if len(pieces) != 1 or pieces[0][0] != "name":
        raise VBANotImplemented(f"the range {text!r}")
    table = book.tables.get(text.partition("[")[0].lower())
    found = structured.read(text) if "[" in text else (text, (), ())
    rect = XLError("#REF!")
    if table is not None and found is not None and "#This Row" not in found[1]:
        rect = structured.cells_of(table, text, None, None)
    if isinstance(rect, XLError):
        raise VBARuntimeError(1004, f"Method 'Range' of object '_Global' failed ({text!r})")
    return Range(table.sheet, *rect)


@contextmanager
def held(book):
    """While it lasts, tables make nothing of what is written."""
    was, book.tables_held = book.tables_held, True
    try:
        yield
    finally:
        book.tables_held = was


def replaced(sheet, cells):
    """Replace wrote these cells: a table's headers and whole columns take what they were given (recorded)."""
    for table in tables_on(sheet):
        mine = [(r, c) for r, c in cells if table.r1 <= r <= table.r2 + 1 and table.c1 <= c <= table.c2 + 1]
        for c in sorted({c for _, c in mine}):
            rows = {r for r, at in mine if at == c}
            w = Written(sheet, (min(rows), c, max(rows), c), "replace")
            formulas = any(_formula_at(w, r, c) is not None for r in rows)
            if (c > table.c2 or max(rows) > table.r2) and w.any_in(min(rows), c, max(rows), c):
                raise VBANotImplemented(f"Replace in cells beside table {table.name} (unverified)")
            if table.header_rows and table.r1 in rows:
                _rename_headers(table, Written(sheet, (table.r1, c, table.r1, c), "replace"))
            if rows >= set(range(table.first, table.last + 1)):
                _whole_column(table, c - table.c1, Written(sheet, (table.first, c, table.last, c), "replace"))
            elif formulas:
                raise VBANotImplemented(
                    f"Replace in the formulas of part of a column of table {table.name} (unverified)"
                )
