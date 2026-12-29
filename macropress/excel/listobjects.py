"""A table as VBA sees it: ListObjects, ListObject, its rows (ListRows) and its columns (ListColumns).

What each gives, and what an old one held in a variable goes on giving, was recorded (tests/parity, TTbObj). Rows are put
in and taken out by shifting.py; what a table does when its cells are written is in tables.py. Making a table, Resize,
Unlist, Delete and adding or deleting columns are not modelled."""

from ..errors import VBANotImplemented, VBARuntimeError
from ..values import NOTHING, VBAObject, default_value, is_numeric_value, to_long, to_str
from . import shifting, tables
from .range import Range

_FAILED = "Application-defined or object-defined error"


def _at(index, count):
    """The place an index names, from 0; error 9 where there is none."""
    i = to_long(index)
    if not 1 <= i <= count:
        raise VBARuntimeError(9, "Subscript out of range")
    return i - 1


class _Collection(VBAObject):
    """What a table's collections share: Count, Item, an index after the name, For Each."""

    def get_count(self):
        return len(self.items())

    def get_item(self, index):
        return self.item(index)

    def vba_index(self, args, kwargs):
        if kwargs or len(args) != 1:
            raise VBANotImplemented(f"{self.vba_type_name} with these arguments")
        return self.item(args[0])

    def vba_iter(self):
        return self.items()

    def item(self, index):
        return self.items()[_at(index, len(self.items()))]


class ListObjectsCollection(_Collection):
    vba_type_name = "ListObjects"

    def __init__(self, sheet):
        self.sheet = sheet

    def items(self):
        return [ListObject(table) for table in tables.tables_on(self.sheet)]

    def item(self, index):
        index = default_value(index)
        if is_numeric_value(index):
            return super().item(index)
        name = to_str(index).lower()
        table = next((t for t in tables.tables_on(self.sheet) if t.name.lower() == name), None)
        if table is None:
            raise VBARuntimeError(9, "Subscript out of range")
        return ListObject(table)

    def get_parent(self):
        return self.sheet


class ListObject(VBAObject):
    vba_type_name = "ListObject"

    def __init__(self, table):
        self.table = table

    def __eq__(self, other):
        return isinstance(other, ListObject) and other.table is self.table

    def __hash__(self):
        return hash(id(self.table))

    def _there(self):
        """The table, while it is there: error 424 once it was deleted (recorded)."""
        table = self.table
        if table.sheet.book.tables.get(table.name.lower()) is not table:
            raise VBARuntimeError(424, "Object required")
        return table

    def vba_default_get(self):
        return self.get_name()

    def get_name(self):
        return self._there().name

    get_displayname = get_name

    def let_name(self, value):
        tables.rename_table(self._there(), to_str(value))

    let_displayname = let_name

    def get_parent(self):
        return self._there().sheet

    def get_range(self):
        table = self._there()
        return Range(table.sheet, *table.rect)

    def get_databodyrange(self):
        """The rows of data; Nothing where there are none."""
        table = self._there()
        return NOTHING if table.blank else Range(table.sheet, *table.data)

    def get_headerrowrange(self):
        table = self._there()
        return Range(table.sheet, table.r1, table.c1, table.r1, table.c2) if table.header_rows else NOTHING

    def get_totalsrowrange(self):
        table = self._there()
        return Range(table.sheet, table.r2, table.c1, table.r2, table.c2) if table.totals_rows else NOTHING

    def get_showtotals(self):
        return bool(self._there().totals_rows)

    def get_showheaders(self):
        return bool(self._there().header_rows)

    def get_showautofilter(self):
        return self._there().buttons

    def get_autofilter(self):
        table = self._there()
        return TableFilter(self) if table.buttons else NOTHING

    def get_listrows(self, index=None):
        rows = ListRows(self)
        return rows if index is None else rows.item(index)

    def get_listcolumns(self, index=None):
        columns = ListColumns(self)
        return columns if index is None else columns.item(index)


class TableFilter(VBAObject):
    """ListObject.AutoFilter: the cells it covers, all but the total row; nothing else of it is modelled."""

    vba_type_name = "AutoFilter"

    def __init__(self, owner):
        self.owner = owner

    def get_range(self):
        table = self.owner._there()  # noqa: SLF001 - one object of the table's to another
        return Range(table.sheet, table.r1, table.c1, table.last, table.c2)

    def get_filtermode(self):
        return self.owner._there().filtered  # noqa: SLF001


class ListRows(_Collection):
    vba_type_name = "ListRows"

    def __init__(self, owner):
        self.owner = owner

    def get_count(self):
        table = self.owner._there()  # noqa: SLF001
        return 0 if table.blank else table.last - table.first + 1

    def items(self):
        return [ListRow(self.owner, i) for i in range(self.get_count())]

    def item(self, index):
        return ListRow(self.owner, _at(index, self.get_count()))

    def get_parent(self):
        return self.owner

    def m_add(self, position=None, alwaysinsert=None):
        """A new row, at the end or before the row of that number, and the cells below the table move down to make
        room whatever AlwaysInsert says (recorded). Returns it."""
        table, count = self.owner._there(), self.get_count()  # noqa: SLF001
        at = count if position is None else to_long(position) - 1
        if not 0 <= at <= count:
            raise VBARuntimeError(9, "Subscript out of range")
        shifting.add_row(table, at, count)
        return ListRow(self.owner, at)


class ListRow(VBAObject):
    """A row by its number: once others are put in or taken out it is the row that has that number now (recorded)."""

    vba_type_name = "ListRow"

    def __init__(self, owner, at):
        self.owner, self.at, self.gone = owner, at, False

    def _place(self):
        table = self.owner._there()  # noqa: SLF001
        if self.gone:
            raise VBARuntimeError(424, "Object required")
        if self.at >= ListRows(self.owner).get_count():
            raise VBARuntimeError(1004, _FAILED)
        return table, table.first + self.at

    def get_index(self):
        self._place()
        return self.at + 1

    def get_range(self):
        table, r = self._place()
        return Range(table.sheet, r, table.c1, r, table.c2)

    def get_parent(self):
        self._place()
        return self.owner

    def m_delete(self):
        table, r = self._place()
        shifting.delete_row(table, r)
        self.gone = True


class ListColumns(_Collection):
    vba_type_name = "ListColumns"

    def __init__(self, owner):
        self.owner = owner

    def items(self):
        return [ListColumn(self.owner, key) for key in self.owner._there().marks]  # noqa: SLF001

    def item(self, index):
        index = default_value(index)
        if is_numeric_value(index):
            return super().item(index)
        table, name = self.owner._there(), to_str(index).lower()  # noqa: SLF001
        found = next((k for k, c in zip(table.marks, table.columns, strict=True) if c.lower() == name), None)
        if found is None:
            raise VBARuntimeError(9, "Subscript out of range")
        return ListColumn(self.owner, found)

    def get_parent(self):
        return self.owner


class ListColumn(VBAObject):
    """A column, wherever it goes and whatever its header becomes (recorded)."""

    vba_type_name = "ListColumn"

    def __init__(self, owner, key):
        self.owner, self.key = owner, key

    def _place(self):
        table = self.owner._there()  # noqa: SLF001
        if self.key not in table.marks:
            raise VBARuntimeError(424, "Object required")
        return table, table.marks.index(self.key)

    def vba_default_get(self):
        return self.get_name()

    def get_name(self):
        table, i = self._place()
        return table.columns[i]

    def let_name(self, value):
        """As writing the header does."""
        table, i = self._place()
        name = to_str(value)
        if (
            not name
            or not table.header_rows
            or name.lower() in (c.lower() for j, c in enumerate(table.columns) if j != i)
        ):
            raise VBANotImplemented(f"naming a column of table {table.name} {name!r}")
        if isinstance(default_value(value), str) and name.startswith(("=", "'")):
            raise VBANotImplemented(f"naming a column of table {table.name} {name!r}")
        Range(table.sheet, table.r1, table.c1 + i, table.r1, table.c1 + i).let_value(name)

    def get_index(self):
        return self._place()[1] + 1

    def get_range(self):
        table, i = self._place()
        return Range(table.sheet, table.r1, table.c1 + i, table.r2, table.c1 + i)

    def get_databodyrange(self):
        table, i = self._place()
        if table.blank:
            return NOTHING
        return Range(table.sheet, table.first, table.c1 + i, table.last, table.c1 + i)

    def get_total(self):
        table, i = self._place()
        if not table.totals_rows:
            return NOTHING
        return Range(table.sheet, table.r2, table.c1 + i, table.r2, table.c1 + i)

    def get_parent(self):
        self._place()
        return self.owner


def of_range(rng):
    """Range.ListObject: the table the range's first cell is in, or Nothing."""
    table = tables.table_at(rng.sheet, rng.r1, rng.c1)
    return NOTHING if table is None else ListObject(table)
