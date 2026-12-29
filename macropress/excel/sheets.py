"""The workbook's sheets as a list: Sheets and Worksheets, some of them at once (Sheets(Array(...))), and sheets added,
moved and deleted, as Excel answers them (tests/parity, TShAdd, TShMove, TShDel)."""

from .. import formula as fx
from ..errors import VBANotImplemented, VBARuntimeError
from ..values import NOTHING, VBAObject, default_value, is_numeric_value, to_long
from .sheet import Sheet

XL_WORKSHEET = -4167
OTHER_KINDS = (-4109, 3, 4)  # xlChart, xlExcel4MacroSheet, xlExcel4IntlMacroSheet


class SheetGone:
    """In the log of a sheet that was deleted: its cells are nowhere, so a range held on it is error 424."""

    def follow(self, sheet, area):
        return None


def _place(book, before, after, what):
    """Where in the list a sheet goes, by Before:= or After:=, as (the sheet named, 0 or 1), or None for neither. Both,
    or a sheet's name or number where a sheet is wanted, are error 1004 (recorded)."""
    given = [(x, i) for i, x in enumerate((before, after)) if x is not None]
    if not given:
        return None
    beside, shift = given[0]
    if len(given) > 1 or isinstance(beside, str) or is_numeric_value(beside):
        raise VBARuntimeError(1004, f"{what} failed")
    if beside is NOTHING and what.startswith("Add"):
        raise VBARuntimeError(5, "Invalid procedure call or argument")
    if not isinstance(beside, Sheet) or beside.deleted:
        raise VBANotImplemented(f"{what.split()[0]} Before or After what is not a sheet of the workbook")
    return beside, shift


def _guard_spans(book, doing):
    """A formula over a range of sheets, =SUM(Jan:Dec!A1), takes in the sheets between its two: not modelled."""
    for sheet in book.sheets:
        for row in sheet.rows.values():
            for cell in row.values():
                if cell.formula is not None and ":" in cell.formula and fx.spans_sheets(cell.formula):
                    raise VBANotImplemented(f"{doing} with ={cell.formula} in the workbook: a range of sheets")
    for name in book.all_names():
        if fx.spans_sheets(name.text):
            raise VBANotImplemented(f"{doing} with the name {name.name} = {name.text}: a range of sheets")


def _next_name(book):
    """SheetN, the number going on by one with each sheet added, past any the workbook has; a number is not used again,
    whatever becomes of the sheet (recorded)."""
    while True:
        book.sheets_made += 1
        name = f"Sheet{book.sheets_made}"
        if book.find_sheet(name) is None:
            return name


def add_sheets(book, before=None, after=None, count=None, type=None):
    """Sheets.Add: new sheets before the active one, or where Before or After says. The last of Count is the first in
    the list, and active. With several sheets selected and nothing said, as many are added, the first of them active."""
    book.guard_structure("add a sheet")
    if type is not None:
        kind = default_value(type)
        if isinstance(kind, str) or kind in OTHER_KINDS:
            raise VBANotImplemented(f"Sheets.Add Type:={kind}: a sheet that is not a worksheet, or from a template")
        if kind != XL_WORKSHEET:
            raise VBARuntimeError(1004, "Add method of Sheets class failed")
    place = _place(book, before, after, "Add method of Sheets class")
    group = place is None and count is None and len(book.selected) > 1
    wanted = len(book.selected) if group else 1
    if count is not None:
        v = default_value(count)
        try:
            wanted = int(float(v))  # 1.5 adds one
        except (TypeError, ValueError):
            raise VBANotImplemented(f"Sheets.Add Count:={v!r}") from None
        if wanted < 1:
            raise VBARuntimeError(1004, "Add method of Sheets class failed")
        if wanted > 1000:
            raise VBANotImplemented(f"adding {wanted} sheets at once")
    _guard_spans(book, "adding a sheet")
    beside, shift = place or (book.active, 0)
    at = book.sheets.index(beside) + shift
    added = []
    for i in range(wanted):
        sheet = Sheet(book, _next_name(book))
        book.sheets.insert(at + i if group else at, sheet)
        added.append(sheet)
    book.active = added[0] if group else added[-1]
    book.selected = [book.active]
    book.sheets_changed()
    return book.active


def move_sheets(book, sheets, before=None, after=None):
    """Sheet.Move, or Sheets(Array(...)).Move: the sheets, in the order they stand in, go before or after another; the
    first of them is then active, even hidden, and the only one selected (recorded)."""
    book.guard_structure("move a sheet")
    place = _place(book, before, after, "Move method of Worksheet class")
    if place is None:
        raise VBANotImplemented("Move without Before or After, which makes a new workbook")
    _guard_spans(book, "moving a sheet")
    sheets = [s for s in book.sheets if s in sheets]
    beside, shift = place
    if beside in sheets and len(sheets) > 1:
        raise VBANotImplemented("moving several sheets before or after one of themselves (unverified)")
    if beside not in sheets:
        rest = [s for s in book.sheets if s not in sheets]
        at = rest.index(beside) + shift
        book.sheets[:] = rest[:at] + sheets + rest[at:]
    book.active = sheets[0]
    book.selected = [sheets[0]]
    if book.app is not None:
        book.app.clipboard = None


def delete_sheets(book, sheets):
    """Sheet.Delete, or Sheets(Array(...)).Delete. Excel asks first unless DisplayAlerts is off; False for an answer of
    Cancel. When the active sheet goes the next one shown to its right is active, else the one to its left."""
    book.guard_structure("delete a sheet")
    if any(s.state == "veryHidden" for s in sheets):
        if len(sheets) > 1:
            raise VBANotImplemented("deleting several sheets at once, one hidden with xlSheetVeryHidden (unverified)")
        raise VBARuntimeError(1004, "Delete method of Worksheet class failed")
    if not any(s.state == "visible" for s in book.sheets if s not in sheets):
        if len(sheets) > 1:
            raise VBANotImplemented("deleting every sheet that is shown, several at once (unverified)")
        raise VBARuntimeError(1004, "A workbook must contain at least one visible worksheet")
    _guard_spans(book, "deleting a sheet")
    for sheet in sheets:
        book.check_loss(sheet, sheets)
    if not _confirmed(book, sheets):
        return False
    listed, active = list(book.sheets), book.active
    for sheet in sheets:
        book.lose_sheet(sheet)
        sheet.deleted = True
        sheet.log.append(SheetGone())
    book.selected = [s for s in book.selected if s not in sheets]
    if active in sheets:
        i = listed.index(active)
        shown = [s for s in listed[i:] + listed[i::-1] if s in book.sheets and s.state == "visible"]
        book.active = shown[0]
        book.selected = [shown[0]]
    if book.app is not None:
        book.app.clipboard = None
    return True


def _confirmed(book, sheets):
    """Whether the sheets are to go: Excel's own question, answered by the run's next answer, unless alerts are off."""
    app = book.app
    if app is None or not default_value(app.settings["displayalerts"]):
        return True
    names = ", ".join(s.name for s in sheets)
    answer = app.ask(f"a yes or no before it deletes the sheet {names} (DisplayAlerts is on)").strip().lower()
    if answer in ("yes", "delete", "ok"):
        return True
    if answer in ("no", "cancel"):
        return False
    raise VBANotImplemented(f"the answer {answer!r} to whether to delete the sheet {names}: delete or cancel")


class SheetsCollection(VBAObject):
    vba_type_name = "Sheets"

    def __init__(self, book):
        self.book = book

    def vba_index(self, args, kwargs):
        return self.book.sheet_item(args[0])

    def get_item(self, index):
        return self.book.sheet_item(index)

    def get_count(self):
        return len(self.book.sheets)

    def vba_iter(self):
        return list(self.book.sheets)

    def m_select(self, replace=None):
        self.book.select_sheets(self.book.sheets, replace is None or bool(default_value(replace)))

    def m_add(self, before=None, after=None, count=None, type=None):
        return add_sheets(self.book, before, after, count, type)

    def m_move(self, before=None, after=None):
        raise VBANotImplemented("Sheets.Move, of all the sheets")

    def m_delete(self):
        raise VBANotImplemented("Sheets.Delete, of all the sheets")


class SheetGroup(VBAObject):
    """Some of the sheets: Sheets(Array("a", "b")), ActiveWindow.SelectedSheets."""

    vba_type_name = "Sheets"

    def __init__(self, book, sheets):
        self.book, self.sheets = book, sheets

    def m_select(self, replace=None):
        self.book.select_sheets(self.sheets, replace is None or bool(default_value(replace)))

    def get_count(self):
        return len(self.sheets)

    def vba_index(self, args, kwargs):
        i = to_long(args[0])
        if not 1 <= i <= len(self.sheets):
            raise VBARuntimeError(9, "Subscript out of range")
        return self.sheets[i - 1]

    def vba_iter(self):
        return list(self.sheets)

    def _kept(self):
        if any(s.deleted for s in self.sheets):
            raise VBANotImplemented("a group of sheets, one of which was deleted since")
        return self.sheets

    def m_move(self, before=None, after=None):
        move_sheets(self.book, self._kept(), before, after)
        return True

    def m_delete(self):
        return delete_sheets(self.book, self._kept())
