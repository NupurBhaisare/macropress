"""How a sheet stores its cells, and a table (ListObject) over them."""


# ---------------------------------------------------------------------------
# Storage
# ---------------------------------------------------------------------------


class Cell:
    """A cell the sheet holds a record of: what it holds, its number format (None for General), and whether it is
    locked, as a protected sheet asks (cells are, unless their style says not). given: see NORMAL."""

    __slots__ = ("value", "formula", "numfmt", "locked", "given")

    def __init__(self, value=None, formula=None, numfmt=None, locked=True, given=0):
        self.value, self.formula, self.numfmt, self.locked, self.given = value, formula, numfmt, locked, given

    def copy(self):
        return Cell(self.value, self.formula, *self.style)

    @property
    def style(self):
        return self.numfmt, self.locked, self.given


# The style of a cell nothing formats: General, locked, and neither of them given to it. A cell given General, or a
# lock, looks the same and is not the same to Excel: it is in use, as one given any other format is (recorded). The
# third part says which were given: GIVEN_GENERAL, GIVEN_LOCKED, or both.
NORMAL = (None, True, 0)
GIVEN_GENERAL, GIVEN_LOCKED = 1, 2


def restyled(style, change):
    """A style with a number format (numfmt=) or a lock (locked=) given to it."""
    numfmt, locked, given = style
    if "numfmt" in change:
        numfmt = change["numfmt"]
        given = given | GIVEN_GENERAL if numfmt is None else given & ~GIVEN_GENERAL
    if "locked" in change:
        locked = change["locked"]
        given = given | GIVEN_LOCKED if locked else given & ~GIVEN_LOCKED
    return numfmt, locked, given


class TableColumn:
    """One column of a table, to know it by where it goes. id: the one it has in the file, None for a new one."""

    __slots__ = ("id",)

    def __init__(self):
        self.id = None


class Table:
    def __init__(self, name, sheet, r1, c1, r2, c2, columns, header_rows=1, totals_rows=0):
        self.name, self.sheet = name, sheet
        self.r1, self.c1, self.r2, self.c2 = r1, c1, r2, c2
        self.columns, self.header_rows, self.totals_rows = columns, header_rows, totals_rows
        self.filtered = False  # whether its own filter hides rows
        self.formulas = [None] * len(columns)  # what each column fills new rows with, written for the first of them
        self.unsure = {}  # a column, by its place -> why its formula is not known (see tables.py)
        self.marks = [TableColumn() for _ in columns]  # each column itself, whatever its place and its name
        self.buttons = True  # whether it has a filter's arrows
        self.part = None  # its part of the file
        self.blank = False  # whether it has no rows: the one it shows is there to be written in
        self.stuck = False  # whether cells written below it no longer make rows of it; None: not known
        self.bare = set()  # rows a formula written below it made, whose columns' formulas they were not given

    @property
    def rect(self):
        return self.r1, self.c1, self.r2, self.c2

    @property
    def first(self):
        """Its first row of data."""
        return self.r1 + self.header_rows

    @property
    def last(self):
        return self.r2 - self.totals_rows

    @property
    def data(self):
        return self.first, self.c1, self.last, self.c2

    def holds_row(self, r):
        """Whether the sheet's row r is one of its rows of data."""
        return self.first <= r <= self.last

    def keep_columns(self, kept):
        """Its columns are those at these places now."""
        self.columns, self.formulas, self.marks = (
            [held[i] for i in kept] for held in (self.columns, self.formulas, self.marks)
        )
        self.unsure = {n: self.unsure[i] for n, i in enumerate(kept) if i in self.unsure}


class DefinedName:
    """A defined name: as it is written, what it refers to (a formula without its =), the sheet it is of (scope), None
    for the workbook's, and whether it is hidden. read: its place among the names of the file, None for a new one."""

    __slots__ = ("name", "text", "scope", "hidden", "read", "comment")

    def __init__(self, name, text, scope=None, hidden=False, read=None, comment=""):
        self.name, self.text, self.scope, self.hidden = name, text, scope, hidden
        self.read, self.comment = read, comment
