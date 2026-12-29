"""Application and the globals VBA code sees (ActiveSheet, Range, Cells, Workbooks, ...)."""

from collections import Counter

from ..errors import VBANotImplemented, VBARuntimeError
from ..values import (
    NOTHING,
    VBAObject,
    default_value,
    is_numeric_value,
    to_bool,
    to_date,
    to_long,
    to_str,
)
from .areas import intersect, union
from .constants import XL_CONSTANTS
from .finding import FindState
from .functions import APPLICATION_OWN, WorksheetFunction, evaluate
from .looks import Window
from .range import Range, several

# ---------------------------------------------------------------------------
# Application and globals
# ---------------------------------------------------------------------------


class Application(VBAObject):
    vba_type_name = "Application"

    def __init__(self, book, ledger, clock, answers=None):
        self.book = book
        book.app = self
        self.ledger = ledger
        self.clock = clock
        self.answers = answers if answers is not None else []  # the run's answers to questions, shared with MsgBox
        self.clipboard = None
        self.constants = XL_CONSTANTS
        self.settings = {
            "screenupdating": True,
            "displayalerts": True,
            "enableevents": True,
            "calculation": -4135 if book.manual else -4105,  # as the workbook was saved: manual or automatic
            "statusbar": False,
            "displaystatusbar": True,
        }
        self.wsf = WorksheetFunction(self)
        self._globals = {}
        self.skip_appearance = False  # pass over statements that only change how a sheet looks (looks.py)
        self.passed_over = Counter()  # those passed over, by what they change
        self.window = Window(self)
        self.find = FindState()  # what Find keeps from one to the next (finding.py)

    def note(self, key, detail=None):
        self.ledger.note(key, detail)

    def vba_member(self, name, args=(), kwargs=None):
        """Application's own members, else a worksheet function by name (Application.Match), which hands an error
        back as its value where WorksheetFunction raises error 1004."""
        key = name.lower()
        if hasattr(self, "m_" + key) or hasattr(self, "get_" + key) or name.upper() in APPLICATION_OWN:
            return super().vba_member(name, args, kwargs)
        return self.wsf.call(name, list(args), kwargs or {}, hand_back=True)

    def m_evaluate(self, name):
        return evaluate(self.book.active, name)

    def ask(self, question):
        """What the user types where Excel asks: the run's next answer; without one, the run stops."""
        if not self.answers:
            raise VBANotImplemented(f"Excel asks for {question}; pass an answer")
        return to_str(self.answers.pop(0))

    def globals_for(self, module):
        """The unqualified names a module's code sees: Range, Cells, Rows and Columns are its own sheet's in a sheet's
        module, the active sheet's anywhere else."""
        sheet = None
        if module is not None and module._kind == "document":
            sheet = self.book.sheet_by_codename(module._name)
        if sheet not in self._globals:
            self._globals[sheet] = Globals(self, sheet)
        return self._globals[sheet]

    # members
    def get_application(self):
        return self

    def get_activeworkbook(self):
        return self.book

    def get_thisworkbook(self):
        return self.book

    def get_workbooks(self, index=None):
        coll = WorkbooksCollection(self.book)
        return coll if index is None else coll.item(index)

    def get_activesheet(self):
        return self.book.active

    def get_activecell(self):
        s = self.book.active
        r, c = s.active_cell
        return Range(s, r, c, r, c)

    def get_selection(self):
        s = self.book.active
        group = list(self.book.selected) if len(self.book.selected) > 1 and s in self.book.selected else None
        if len(s.sel) > 1:
            if group:
                raise VBANotImplemented("a selection of several areas while sheets are grouped")
            return several(s, s.sel)
        return Range(s, *s.sel[0], group=group)

    def get_sheets(self, index=None):
        return self.book.get_sheets(index)

    def get_worksheets(self, index=None):
        return self.book.get_worksheets(index)

    def get_names(self, index=None):
        return self.book.get_names(index)

    def get_range(self, cell1, cell2=None):
        return self.book.active.get_range(cell1, cell2)

    def get_cells(self, rowindex=None, columnindex=None):
        return self.book.active.get_cells(rowindex, columnindex)

    def get_rows(self, rowindex=None):
        return self.book.active.get_rows(rowindex)

    def get_columns(self, columnindex=None):
        return self.book.active.get_columns(columnindex)

    def get_worksheetfunction(self):
        return self.wsf

    def get_activewindow(self):
        return self.window

    def get_cutcopymode(self):
        """xlCopy (1) after a copy, xlCut (2) after a cut, 0 when nothing waits to be pasted."""
        clip = self.copied()
        return 0 if clip is None else 2 if clip.cut else 1

    def copied(self):
        """What waits to be pasted, or None."""
        if self.clipboard is not None and self.clipboard.unsure:
            raise VBANotImplemented("pasting, after cells were deleted while others were copied or cut (unverified)")
        return self.clipboard

    def let_cutcopymode(self, value):
        v = default_value(value)
        if v is False or v == 0:
            self.clipboard = None

    def _setting(name):
        def getter(self):
            return self.settings[name]

        def setter(self, value):
            self.settings[name] = default_value(value)

        return getter, setter

    get_screenupdating, let_screenupdating = _setting("screenupdating")
    get_displayalerts, let_displayalerts = _setting("displayalerts")
    get_enableevents, let_enableevents = _setting("enableevents")
    get_calculation = _setting("calculation")[0]

    def let_calculation(self, value):
        mode = to_long(value)
        if mode not in (-4105, -4135, 2):  # xlCalculationAutomatic, xlCalculationManual, xlCalculationSemiautomatic
            raise VBARuntimeError(1004, "Unable to set the Calculation property of the Application class")
        if mode == -4135:
            self.book.recalc_all()  # what automatic calculation has done by now
        self.settings["calculation"] = mode
        if mode != -4135:
            self.book.recalc_all()

    def get_autocorrect(self):
        return AutoCorrect(self)

    get_statusbar, let_statusbar = _setting("statusbar")
    get_displaystatusbar, let_displaystatusbar = _setting("displaystatusbar")

    def m_intersect(self, *ranges):
        """The cells the ranges share: each area of the first met with each of the next, joined as Union joins them
        (recorded); Nothing where they share none."""
        rs = [r for r in ranges if r is not None]
        if not rs or any(not isinstance(r, Range) for r in rs):
            raise VBARuntimeError(13, "Type mismatch")
        sheet = rs[0].sheet
        if any(r.sheet is not sheet for r in rs):
            raise VBARuntimeError(1004, "Method 'Intersect' of object '_Application' failed")
        found = rs[0].areas
        for r in rs[1:]:
            found = intersect(found, r.areas)
        return several(sheet, found) if found else NOTHING

    def m_union(self, *ranges):
        """The ranges' areas joined as Excel joins them (see areas.union). Nothing among them is error 5, and ranges of
        two sheets error 1004 (recorded)."""
        rs = [r for r in ranges if r is not None]
        if any(r is NOTHING for r in rs):
            raise VBARuntimeError(5, "Invalid procedure call or argument")
        if len(rs) < 2 or any(not isinstance(r, Range) for r in rs):
            raise VBANotImplemented("Union of fewer than two ranges, or of what is not a range")
        sheet = rs[0].sheet
        if any(r.sheet is not sheet for r in rs):
            raise VBARuntimeError(1004, "Method 'Union' of object '_Global' failed")
        if any(r.group and len(r.group) > 1 for r in rs):
            raise VBANotImplemented("Union of a selection while several sheets are grouped")
        return several(sheet, union([a for r in rs for a in r.areas]))

    def m_calculate(self):
        self.book.recalc_all()
        return True

    def m_wait(self, time):
        self.clock.wait_until(to_date(time))
        return True

    def m_run(self, macro, *args):
        raise VBANotImplemented("Application.Run (calling a macro by its name)")


class Globals(VBAObject):
    """Names usable without a qualifier: Range, Cells, ActiveSheet, Selection, ...

    In a sheet's code module, Range/Cells/Rows/Columns refer to that sheet.
    """

    vba_type_name = "Global"

    def __init__(self, app, sheet=None):
        self.app = app
        self.sheet = sheet

    def _target(self):
        return self.sheet if self.sheet is not None else self.app.book.active

    def get_application(self):
        return self.app

    def get_activeworkbook(self):
        return self.app.book

    def get_thisworkbook(self):
        return self.app.book

    def get_workbooks(self, index=None):
        return self.app.get_workbooks(index)

    def get_activesheet(self):
        return self.app.book.active

    def get_activecell(self):
        return self.app.get_activecell()

    def get_selection(self):
        return self.app.get_selection()

    def get_sheets(self, index=None):
        return self.app.book.get_sheets(index)

    def get_worksheets(self, index=None):
        return self.app.book.get_worksheets(index)

    def get_names(self, index=None):
        return self.app.book.names_of(self.sheet, index)

    def get_range(self, cell1, cell2=None):
        return self._target().get_range(cell1, cell2)

    def get_cells(self, rowindex=None, columnindex=None):
        return self._target().get_cells(rowindex, columnindex)

    def get_rows(self, rowindex=None):
        return self._target().get_rows(rowindex)

    def get_columns(self, columnindex=None):
        return self._target().get_columns(columnindex)

    def get_worksheetfunction(self):
        return self.app.wsf

    def get_activewindow(self):
        return self.app.window

    def m_evaluate(self, name):
        """Evaluate, and [A1+1]: against the active sheet, or in a sheet's module that sheet."""
        return evaluate(self._target(), name)

    def m_intersect(self, *ranges):
        return self.app.m_intersect(*ranges)

    def m_union(self, *ranges):
        return self.app.m_union(*ranges)

    def m_calculate(self):
        return self.app.m_calculate()


class AutoCorrect(VBAObject):
    """Application.AutoCorrect: whether tables take in what is written beside them, and fill their columns with a
    formula written in one cell; nothing else of it is modelled."""

    vba_type_name = "AutoCorrect"

    def __init__(self, app):
        self.settings = app.settings

    def get_autoexpandlistrange(self):
        return self.settings.get("autoexpandlistrange", True)

    def let_autoexpandlistrange(self, value):
        self.settings["autoexpandlistrange"] = to_bool(value)

    def get_autofillformulasinlists(self):
        return self.settings.get("autofillformulasinlists", True)

    def let_autofillformulasinlists(self, value):
        self.settings["autofillformulasinlists"] = to_bool(value)


class WorkbooksCollection(VBAObject):
    vba_type_name = "Workbooks"

    def __init__(self, book):
        self.book = book

    def item(self, index):
        v = default_value(index)
        if (is_numeric_value(v) and to_long(v) == 1) or (isinstance(v, str) and v.lower() == self.book.name.lower()):
            return self.book
        raise VBANotImplemented("other open workbooks")

    def vba_index(self, args, kwargs):
        return self.item(args[0])

    def get_count(self):
        return 1

    def m_open(self, *args, **kwargs):
        raise VBANotImplemented("Workbooks.Open (other files)")

    def m_add(self, *args, **kwargs):
        raise VBANotImplemented("Workbooks.Add")
