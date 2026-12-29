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


class Table:
    def __init__(self, name, sheet, r1, c1, r2, c2, columns, header_rows=1, totals_rows=0):
        self.name, self.sheet = name, sheet
        self.r1, self.c1, self.r2, self.c2 = r1, c1, r2, c2
        self.columns, self.header_rows, self.totals_rows = columns, header_rows, totals_rows
        self.filtered = False  # whether its own filter hides rows
        self.calculated = False  # whether a column fills new rows with a formula
