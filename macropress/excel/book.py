"""Workbook: its sheets and names, and keeping its formulas calculated as cells change."""

import math
import re
from bisect import bisect_left
from itertools import chain

from .. import formula as fx
from ..errors import VBANotImplemented, VBARuntimeError
from ..values import (
    VBAArray,
    VBAObject,
    XLError,
    default_value,
    is_numeric_value,
    to_long,
    to_str,
)
from . import tables
from .addresses import col_letters, has_relative_reference
from .constants import MAX_COL, MAX_ROW, PENDING
from .names import NamesCollection, kept_for, mentions, name_of
from .protection import BookProtection, Password, check_password
from .sheet import Sheet
from .sheets import SheetGroup, SheetsCollection, delete_sheets, move_sheets
from .shifting import Gone, followed
from .storage import Cell, DefinedName

_DIGITS = re.compile(r"\d+")
_ONE = re.compile(r"(\$?[A-Za-z]+\$?\d+):\1\b")  # a range of one cell
_PLACED = re.compile(r"(?i)\b(?:ROW|COLUMN)\(")
_TOTALS = re.compile(r"(?i)\b(?:_xlfn\.)?(?:SUBTOTAL|AGGREGATE)\(")

# ---------------------------------------------------------------------------
# Workbook and sheets
# ---------------------------------------------------------------------------

VOLATILE = {"NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY", "OFFSET", "INDIRECT", "CELL", "INFO"}


def _cell_result(v):
    """What a formula cell holds for a result: a blank shows as 0, numbers are doubles, and a number too big for one
    is #NUM!, as in Excel."""
    if v is None:
        return 0.0
    if isinstance(v, int) and not isinstance(v, bool):
        return float(v)
    if isinstance(v, float) and not math.isfinite(v):
        return XLError("#NUM!")
    return v


def _holds_something(cell):
    return cell is not None and (cell.value is not None or cell.formula is not None)


class FormulaInfo:
    """A formula, parsed, and the cells it reads. ast: None for one that cannot be read (error), or whose text has
    changed since it was parsed; placed: whether it calls ROW or COLUMN; beyond: whether it reads cells that are not
    those its text names (SUMIF's sum range, a table's column); own_row: the tables it names, where of them it reads
    cells of its own row only; single: whether it takes the one cell of a range beside
    it, once known; foot: no cell it reads, on any sheet, is below that row, nor is its own."""

    __slots__ = ("sheet", "r", "c", "text", "dynamic", "ast", "precedents", "error", "volatile", "placed", "beyond",
                 "own_row", "single", "foot")  # fmt: skip

    def __init__(self, sheet, r, c, text, dynamic):
        self.sheet, self.r, self.c, self.text, self.dynamic = sheet, r, c, text, dynamic
        self.ast, self.error, self.volatile = None, None, False
        self.placed, self.beyond, self.single = bool(_PLACED.search(text)), False, None
        self.own_row = None
        self.reads(None)

    def reads(self, rects):
        """The rectangles it reads, as (sheet, r1, c1, r2, c2); None where they are not known."""
        self.precedents = rects
        self.foot = MAX_ROW if rects is None else max([self.r, *(p[3] for p in rects)])


class Readers:
    """The formulas that read cells of one sheet, kept so that the ones a change reaches are found without passing
    the rest. A reference of a few rows is filed under each of its rows; a taller one of a few columns under each of
    its columns; one both tall and wide apart. Only formulas whose values are current are kept here: one already
    waiting to be calculated has no further to go."""

    SPAN = 32

    def __init__(self):
        self.by_row, self.by_col, self.wide = {}, {}, set()

    def _places(self, r1, c1, r2, c2):
        if r2 - r1 < self.SPAN:
            return self.by_row, range(r1, r2 + 1)
        if c2 - c1 < self.SPAN:
            return self.by_col, range(c1, c2 + 1)
        return None, ()

    def add(self, key, rect):
        index, places = self._places(*rect)
        if index is None:
            self.wide.add(key)
        for i in places:
            index.setdefault(i, set()).add(key)

    def remove(self, key, rect):
        index, places = self._places(*rect)
        self.wide.discard(key)
        for i in places:
            keys = index.get(i)
            if keys is not None:
                keys.discard(key)
                if not keys:
                    del index[i]

    def near(self, r1, c1, r2, c2):
        """The formulas that may read a cell of the rectangle: every one that does, and some that do not."""
        found = set(self.wide)
        for index, lo, hi in ((self.by_row, r1, r2), (self.by_col, c1, c2)):
            if hi - lo < len(index):
                for i in range(lo, hi + 1):
                    found.update(index.get(i, ()))
            else:
                for i, keys in index.items():
                    if lo <= i <= hi:
                        found.update(keys)
        return found


class Book(VBAObject):
    vba_type_name = "Workbook"

    def __init__(self, name="Book1"):
        self.name = name
        self.sheets = []
        self.sheets_made = 0  # the number the last sheet added was named with (sheets._next_name)
        self.sheets_lost = []  # the sheets deleted
        self._gone = None  # rows deleted one after another (Gone) that formulas and names are yet to follow
        self._names = {}  # see names
        self._kept, self._kept_unsure = set(), None  # Excel's own hidden names, and a formula it is not known for
        self._shapes = set()  # the formulas looked at for that, without their numbers
        self.named_lambdas = {}  # a defined name's LAMBDA, by the text it refers to, as worked out once
        self.named_formulas = {}  # a defined name's formula, parsed, by its text; None for one that names cells
        self.tables = {}  # lower name -> Table
        self.tables_held = False  # whether tables make nothing of what is written: see tables.held
        self.date1904 = False
        self.manual = False  # the calculation mode the file was saved in
        self.protection = None  # BookProtection while the workbook is protected
        self.protection_read = None  # the protection the file had, kept as it was if a macro gives it back
        self.seed = b""  # what a new password's salt is made from: the file's own bytes, so a run can be repeated
        self.moves = []  # cells cut and pasted: (sheet, rect, sheet, rect), for the save to check
        self.shifts = []  # cells put in, taken out (sheet, Shift or Gone, below) or cut (None, a move, False), in order
        self.calc_on_save = True
        self.active = None
        self.selected = []
        self.app = None
        self.now = None  # Now() for NOW()/TODAY() in formulas
        self.formula_index = None  # (sheet, r, c) -> FormulaInfo, built when first needed
        self.dirty = set()  # formulas to calculate before their values are read: their inputs changed
        self.stale = set()  # formulas whose inputs changed under manual calculation: they show their old values
        self._dirty_on, self._dirty_spills = {}, {}  # sheet -> its dirty formulas; its dirty dynamic arrays
        self._by_sheet, self._readers, self._always = {}, {}, set()
        self._totals = set()  # formulas that call SUBTOTAL or AGGREGATE: they pass over hidden rows, and each other
        self._evaluating = set()
        self._storing = False  # a formula's own result is being stored (see cells_changed)
        self._spill_writer = None
        self._calculating = False

    @classmethod
    def blank(cls, sheet_names=("Sheet1",)):
        book = cls()
        for i, name in enumerate(sheet_names):
            book.sheets.append(Sheet(book, name, f"Sheet{i + 1}"))
        book.active = book.sheets[0]
        book.selected = [book.sheets[0]]
        return book

    @property
    def names(self):
        """The defined names: lower-case name -> [DefinedName], one of the workbook's and one for each sheet's own."""
        self.settle()
        return self._names

    @names.setter
    def names(self, names):
        self._names = names

    def all_names(self):
        """Every defined name, in no order."""
        return [name for named in self._names.values() for name in named]

    def find_name(self, name, scope):
        """The name of this sheet's own (scope), or with None the workbook's; None where there is none."""
        return next((n for n in self.names.get(name.lower(), ()) if n.scope is scope), None)

    def as_named(self, text, sheet):
        """A formula with the defined names in it in the capitals they were given, but for one with LET or LAMBDA,
        whose own names may be the same."""
        if not self.names or not mentions(text, self.names) or fx.binds(text):
            return text
        out = []
        for kind, piece in fx.pieces(text):
            named = (self.find_name(piece, sheet) or self.find_name(piece, None)) if kind == "name" else None
            out.append(piece if named is None else named.name)
        return "".join(out)

    def drop_names(self, gone):
        self._names = {key: kept for key, named in self._names.items() if (kept := [n for n in named if n not in gone])}

    def names_changed(self, *names):
        """These names are new or gone, or refer to something else than they did: the formulas that read them, one by
        way of another name too, are read anew, and stale."""
        self._formulas()
        found = {name.lower() for name in names}
        while more := {n.name.lower() for n in self.all_names() if mentions(n.text, found)} - found:
            found |= more
        changed = [key for key, info in self.formula_index.items() if mentions(info.text, found)]
        for key in changed:
            self._retell(key, self.formula_index[key].text)
        self._spread([self._stale(key) for key in changed if key not in self.dirty and key not in self.stale])
        self.sheets_changed()

    def names_of(self, sheet, index=None):
        coll = NamesCollection(self, sheet)
        return coll if index is None else coll.item(index)

    def _keep_names(self, sheet, text, dynamic, entered=True):
        shape = _DIGITS.sub("", text) + "1" * bool(_ONE.search(text))  # one formula filled down a column is one shape
        if shape not in self._shapes:
            self._shapes.add(shape)
            found = kept_for(self, sheet, text, dynamic, entered)
            if found is None:
                self._kept_unsure = self._kept_unsure or text
            else:
                self._kept |= found

    def kept_names(self):
        """The hidden names Excel has in the workbook for its formulas, those entered since and those of the file, but
        for the ones the file has among its names."""
        self._formulas()
        for (sheet, _, _), info in self.formula_index.items():
            self._keep_names(sheet, info.text, info.dynamic, entered=False)
        if self._kept_unsure:
            raise VBANotImplemented(
                f"listing the workbook's names, with those Excel may keep for the formula ={self._kept_unsure}"
            )
        return [DefinedName(name, "#NAME?", hidden=True) for name in self._kept if self.find_name(name, None) is None]

    def name_of(self, rng):
        return name_of(self, rng)

    # --- keeping formulas current: Excel's automatic calculation, done when a value is next read ---
    def _formulas(self):
        """Every formula in the book, parsed once, with the cells it reads."""
        self.settle()
        if self.formula_index is None:
            self.formula_index, self._by_sheet, self._readers, self._always = {}, {}, {}, set()
            self._totals = set()
            for sheet in self.sheets:
                for r, row in sheet.rows.items():
                    for c, cell in row.items():
                        if cell.formula is not None:  # one saved with no value is calculated when it is read
                            dirty = cell.value is PENDING
                            self._register(sheet, r, c, cell.formula, (r, c) in sheet.spills, dirty=dirty)
        return self.formula_index

    def _register(self, sheet, r, c, text, dynamic, dirty):
        key = (sheet, r, c)
        self._unregister(key)
        info = FormulaInfo(sheet, r, c, text, dynamic)
        try:
            if (r, c) in sheet.array_cells and sheet.array_cells[(r, c)] != (r, c, r, c):
                raise VBANotImplemented("an array formula entered over several cells")
            info.ast = fx.parse(text)
            nodes = fx.references(info.ast)
            named = self._precedents(sheet, nodes, (r, c))
            beyond = fx.unnamed_reads(
                info.ast, fx.Evaluator(self, sheet, None, (r, c)).rect_of
            )  # None: known only as it is worked out
            info.reads(None if beyond is None else named + beyond)
            of_tables = [node for node in nodes if self._of_table(node, sheet)]
            info.beyond = bool(beyond) or bool(of_tables)
            info.own_row = None if beyond else self._own_row(of_tables, sheet, r)
            info.volatile = bool(VOLATILE & fx.function_names(info.ast))
        except VBANotImplemented as err:  # not evaluated: it keeps its saved value until a cell it reads changes
            info.error = str(err)
            info.reads(self._named_precedents(sheet, text, (r, c)))
        if {"SUBTOTAL", "AGGREGATE"} & fx.function_names(info.ast) if info.ast else _TOTALS.search(text):
            self._totals.add(key)
        self.formula_index[key] = info
        self._by_sheet.setdefault(sheet, set()).add(key)
        if dirty:
            self._mark(key)
        if key not in self.dirty and key not in self.stale:
            self._watch(key)
        return info

    def _of_table(self, node, sheet):
        """Whether a formula's name node is a table's, or a name for one."""
        if node[0] != "name" or "[" in node[1]:
            return node[0] == "name"
        return node[1].lower() in self.tables or any("[" in n.text for n in self.names.get(node[1].lower(), ()))

    def _own_row(self, nodes, sheet, r):
        """The tables a formula in row r names, where it reads no more of them than cells of its own row; or None."""
        found = [self.tables.get(node[1].split("[")[0].lower()) for node in nodes if "[#This Row]" in node[1]]
        whole = found and len(found) == len(nodes) and None not in found
        return found if whole and all(t.sheet is sheet and t.holds_row(r) for t in found) else None

    def _precedents(self, sheet, nodes, cell):
        """The rectangles the formula of a cell reads, from its ref and name nodes; one that is #REF! or #NAME? reads
        nothing."""
        ev = fx.Evaluator(self, sheet, None, cell)  # which names cells, and reads none
        rects = []
        for node in nodes:
            try:
                rects.append(ev.rect_of(node))
            except fx._Err:
                pass  # a #REF! or #NAME? reference reads no cells
        return rects

    def _named_precedents(self, sheet, text, cell):
        """For a formula the evaluator cannot read: the rectangles its text names, or None when it can read cells it
        does not name (through INDIRECT or OFFSET, from another workbook, or a [table column] of its own row)."""
        nodes = []
        for kind, piece in fx.pieces(text):
            if kind in fx.REFERENCE_KINDS or kind == "name":
                nodes.append(("ref" if kind in fx.REFERENCE_KINDS else "name", piece))
            elif (kind == "func" and fx.bare_name(piece) in VOLATILE) or (kind is None and piece.startswith("[")):
                return None
        try:
            return self._precedents(sheet, nodes, cell)
        except VBANotImplemented:
            return None

    def _watch(self, key):
        """The formula's value is current: from now on a change to a cell it reads makes it stale."""
        info = self.formula_index[key]
        if info.precedents is None or info.volatile:
            self._always.add(key)  # reads cells we cannot name, or recalculates on every change
        for p in info.precedents or ():
            self._readers.setdefault(p[0], Readers()).add(key, p[1:])

    def _unwatch(self, key):
        info = self.formula_index[key]
        self._always.discard(key)
        for p in info.precedents or ():
            if p[0] in self._readers:
                self._readers[p[0]].remove(key, p[1:])

    def _mark(self, key):
        self.dirty.add(key)
        self._dirty_on.setdefault(key[0], set()).add(key)
        if self.formula_index[key].dynamic:
            self._dirty_spills.setdefault(key[0], set()).add(key)

    def _unmark(self, key):
        self.dirty.discard(key)
        self.stale.discard(key)
        for index in (self._dirty_on, self._dirty_spills):
            if key[0] in index:
                index[key[0]].discard(key)

    def _unregister(self, key):
        if key not in self.formula_index:
            return
        self._unwatch(key)
        del self.formula_index[key]
        self._by_sheet.get(key[0], set()).discard(key)
        self._totals.discard(key)

    def nested_totals(self, sheet, r1, c1, r2, c2):
        """The cells of a rectangle whose formulas call SUBTOTAL or AGGREGATE anywhere: the totals those two pass over
        (=SUBTOTAL(9,A1:A5)*2 is one)."""
        self._formulas()
        return {key[1:] for key in self._totals if key[0] is sheet and r1 <= key[1] <= r2 and c1 <= key[2] <= c2}

    def rows_shown_changed(self, sheet):
        """Rows of `sheet` were hidden or shown, or its filter changed: SUBTOTAL and AGGREGATE over them, which pass
        over hidden rows, are stale, and so is whatever reads them."""
        if self.formula_index is None:
            return
        for key in list(self._totals):
            info = self.formula_index.get(key)
            if info is None or key in self.dirty or key in self.stale:
                continue
            if info.precedents is None or any(p[0] is sheet for p in info.precedents):
                self._spread([self._stale(key)])

    def _manual(self):
        return self.app is not None and self.app.settings.get("calculation") == -4135

    def is_dynamic(self, sheet, r, c):
        """Whether the cell's formula is a dynamic-array formula (Formula2), whose ranges are taken whole."""
        info = self._formulas().get((sheet, r, c))
        return info is not None and info.dynamic

    def register_formula(self, sheet, r, c, text, dynamic):
        self._formulas()
        info = self._register(sheet, r, c, text, dynamic, dirty=True)
        self._keep_names(sheet, text, dynamic)
        if info.error and self.app is not None:
            self.app.note("FORMULA-NOT-EVALUATED", f"{sheet.name}!{col_letters(c)}{r}: {info.error}")
        if self._manual():
            self.evaluate((sheet, r, c))  # entered under manual calculation: calculated once, from what cells show

    def forget_formulas(self, sheet, r1, c1, r2, c2):
        """Formulas in the rectangle are being overwritten or cleared; a spill goes with its formula."""
        if self.formula_index is None:
            return
        keys = self._by_sheet.get(sheet)
        if not keys:
            return
        r1, r2 = self._numbered(sheet, r1, r2)
        if (r2 - r1 + 1) * (c2 - c1 + 1) <= len(keys):
            found = [(sheet, r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (sheet, r, c) in keys]
        else:
            found = [k for k in keys if r1 <= k[1] <= r2 and c1 <= k[2] <= c2]
        for key in found:
            self._unmark(key)
            self._unregister(key)
            sheet.array_cells.pop((key[1], key[2]), None)
            spill = sheet.spills.pop((key[1], key[2]), None)
            if spill:
                self._drop_spill(sheet, (key[1], key[2]))
                self.cells_changed(sheet, *spill)

    def _drop_spill(self, sheet, anchor):
        """The cells a dynamic array filled are empty again; each keeps its own format, as it had it."""
        for r, c in [k for k, a in sheet.spill_owner.items() if a == anchor]:
            del sheet.spill_owner[(r, c)]
            cell = sheet.rows.get(r, {}).get(c)
            if cell is not None:
                sheet._store(r, c, None, None, *cell.style)

    def cells_changed(self, sheet, r1, c1, r2, c2):
        """Cells of `sheet` in the rectangle changed: the formulas that read them (and so on) are now stale."""
        if self._spill_writer is None and sheet.spill_owner:
            owned = sheet.spill_owner
            if (r2 - r1 + 1) * (c2 - c1 + 1) <= len(owned):
                cells = [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) in owned]
            else:
                cells = [k for k in owned if r1 <= k[0] <= r2 and c1 <= k[1] <= c2]
            for cell in cells:
                anchor = owned.pop(cell)  # written over: the formula must spill again (#SPILL!)
                if (sheet,) + anchor in self.formula_index:
                    self._stale((sheet,) + anchor)
        if self.formula_index is None:
            self._formulas()
        if self.formula_index:
            r1, r2 = self._numbered(sheet, r1, r2)
            self._spread([(sheet, r1, c1, r2, c2)])

    def _spread(self, todo):
        """The formulas that read these cells (sheet, r1, c1, r2, c2), and those that read them, are stale."""
        while todo:
            s, a1, b1, a2, b2 = todo.pop()
            # formulas that recalculate on every change (OFFSET, INDIRECT) or read cells no one can name: a change a
            # macro makes reaches them, not one a formula's own result makes, which they read afresh when worked out
            hits = [] if self._storing else list(self._always)
            if s in self._readers:
                for key in self._readers[s].near(a1, b1, a2, b2):
                    if any(
                        p[0] is s and not (p[3] < a1 or p[1] > a2 or p[4] < b1 or p[2] > b2)
                        for p in self.formula_index[key].precedents
                    ):
                        hits.append(key)
            for key in hits:
                if key != self._spill_writer and key not in self.dirty and key not in self.stale:
                    todo.append(self._stale(key))

    def _stale(self, key):
        """A formula's inputs changed. It is calculated when next read; under manual calculation it goes on showing
        the value it has until the next calculation. Returns the cells its own value fills."""
        s, r, c = key
        self._unwatch(key)
        row = self._gone.now(r) if self._gone is not None and self._gone.sheet is s else r
        cell = s.rows.get(row, {}).get(c)
        if self._manual() and not self._calculating and cell is not None and cell.value is not PENDING:
            self.stale.add(key)
            self.app.note("CALC-MANUAL")
        else:
            self._mark(key)
        return (s,) + (s.spills.get((r, c)) or (r, c, r, c))

    def refresh(self, sheet, spills_only=False):
        """Before cells of `sheet` are read: calculate its stale formulas (what Excel shows by then). With spills_only,
        only its stale dynamic arrays: their spills are what decides which cells the sheet uses."""
        if spills_only and not self._dirty_spills.get(sheet):
            return
        self.settle()
        for key in list((self._dirty_spills if spills_only else self._dirty_on).get(sheet, ())):
            if key not in self._evaluating:
                self.evaluate(key)

    def refresh_cell(self, sheet, r, c):
        """Before one cell is read: calculate its formula if stale, or the stale array formula whose value it shows,
        and any stale dynamic array that may fill it."""
        if self._gone is not None:
            if (sheet, self._numbered(sheet, r, r)[0], c) not in self.dirty and not self._dirty_spills.get(sheet):
                if (r, c) not in sheet.spill_owner:
                    return
            self.settle()
        key = (sheet, *sheet.spill_owner.get((r, c), (r, c)))
        if key in self.dirty and key not in self._evaluating:
            self.evaluate(key)
        for key in list(self._dirty_spills.get(sheet, ())):
            if key[1] <= r and key[2] <= c and key not in self._evaluating:
                self.evaluate(key)

    def recalc_all(self):
        """Calculate every formula whose inputs changed: Calculate, a save, or leaving manual calculation."""
        self.settle()
        for key in list(self.stale):
            self._mark(key)
        self.stale.clear()
        budget = 20 * len(self.formula_index or ()) + 1000
        self._calculating = True
        try:
            while self.dirty:
                budget -= 1
                if budget < 0:
                    raise VBANotImplemented("formulas that keep changing each other (a circular reference)")
                self.evaluate(next(iter(self.dirty)))
        finally:
            self._calculating = False

    def recalc_range(self, sheet, r1, c1, r2, c2):
        """Range.Calculate: the rectangle's formulas are calculated from what the cells they read show now."""
        self._formulas()
        for key in [k for k in self._by_sheet.get(sheet, ()) if r1 <= k[1] <= r2 and c1 <= k[2] <= c2]:
            self._unwatch(key)
            self.stale.discard(key)
            self._mark(key)
            self.evaluate(key)

    def evaluate(self, key):
        if key not in self.dirty:
            return
        if key in self._evaluating:
            raise VBANotImplemented(f"a circular reference through {key[0].name}!{col_letters(key[2])}{key[1]}")
        info = self.formula_index[key]
        self._evaluating.add(key)
        try:
            if info.error is not None:
                result = PENDING
            else:
                try:
                    sheet, r, c = key
                    arrays = info.dynamic or (r, c) in sheet.array_cells  # Formula2, or Ctrl+Shift+Enter
                    if info.ast is None:
                        info.ast = fx.parse(info.text)
                    result = self._evaluator(sheet, (r, c), arrays).run(info.ast)
                except VBANotImplemented as err:
                    result = PENDING
                    if self.app is not None:
                        self.app.note("FORMULA-NOT-EVALUATED", f"{key[0].name}!{col_letters(key[2])}{key[1]}: {err}")
        finally:
            self._evaluating.discard(key)
        self._unmark(key)
        self._storing = True
        try:
            self._store(key, info, result)
        finally:
            self._storing = False
        if key in self.formula_index and key not in self.dirty:
            self._watch(key)

    # --- cells put in and taken out (see shifting.py): formulas and names follow the cells they read ---
    def settle(self):
        """Have the formulas and names follow the rows deleted since they last did."""
        if self._gone is not None:
            gone, self._gone = self._gone, None
            self.follow(gone.sheet, gone)

    def _numbered(self, sheet, r1, r2):
        """Rows of the sheet by the numbers its formulas are still kept under, while some deleted are not settled."""
        if self._gone is None or self._gone.sheet is not sheet:
            return r1, r2
        return self._gone.was(r1), self._gone.was(r2)

    def start_gone(self, sheet, shift):
        """Whether a change can wait, with others like it, for the formulas to follow all at once: whole rows deleted,
        in a sheet with no array formula. Called before the change is made; every other one is followed at once."""
        if not (shift.deleted and shift.down and shift.whole) or shift.hi == MAX_ROW:
            waits = False
        else:
            waits = not (sheet.spills or sheet.array_cells)
        if waits and self._gone is not None and self._gone.sheet is sheet:
            return True
        self._formulas()
        if waits:
            gone = Gone(sheet)
            gone.placed = self._placed_on(sheet)  # may work a formula out, which makes every change that waits
            self._gone = gone
        return waits

    def _placed_on(self, sheet):
        """[(row, n, key)] of the formulas whose value turns on where they, or cells of the sheet they read, are: a
        row deleted above that row changes it."""
        found = []
        for n, (key, info) in enumerate(self.formula_index.items()):
            reads = info.precedents or ()
            if info.placed or (key[0] is sheet and any(p[0] is not sheet for p in reads) and self._takes_one(info)):
                rows = [p[3] for p in reads if p[0] is sheet] + ([key[1]] if key[0] is sheet else [])
                if rows and key not in self.dirty and key not in self.stale:
                    found.append((max(rows), n, key))
        return sorted(found, key=lambda x: x[:2])

    def _takes_one(self, info):
        """Whether the formula takes, of a range it reads, the one cell in its own row or column."""
        if info.single is None:
            many = any(p[1:3] != p[3:] for p in info.precedents or ())
            try:
                info.single = many and not info.dynamic and fx.needs_arrays(
                    fx.display_syntax(info.text), fx.ref_size(self, info.sheet)
                )  # fmt: skip
            except VBANotImplemented:
                info.single = True
        return info.single

    def rows_gone(self, sheet, shift):
        """Rows the formulas are to follow later (start_gone) are about to go: their own formulas go now, and those
        that read them are stale."""
        gone, index = self._gone, self.formula_index
        span = range(shift.lo, shift.hi + 1)
        for r in span if len(span) < len(sheet.rows) else [r for r in sheet.rows if r in span]:
            for c, cell in (sheet.rows.get(r) or {}).items():
                if cell.formula is not None:
                    key = (sheet, gone.was(r), c)
                    self._unmark(key)
                    self._unregister(key)
        first, last = gone.add(shift.lo, shift.hi)
        at = bisect_left(gone.placed, first, key=lambda x: x[0])
        placed = [key for _, _, key in gone.placed[at:] if key in index]
        del gone.placed[at:]
        placed = [key for key in placed if key not in self.dirty and key not in self.stale]
        self._spread([(sheet, first, 1, last, MAX_COL), *(self._stale(key) for key in placed)])

    def follow(self, sheet, mover):
        """Cells of the sheet were put in or taken out (mover, a Shift or a Gone; the sheet's own cells have moved):
        the names and the formulas name the cells where they are now, and the formulas that may read something else
        than they did are stale."""
        find = self.find_sheet
        for name, text in [(n, followed(n.text, None, sheet, mover, find)) for n in self.all_names()]:
            name.text = text
        index, touched, changed = self.formula_index, [], []
        top = mover.top_row
        for key, info in index.items():
            if info.foot < top and (not info.beyond or info.own_row):
                continue  # all it reads is above what moved: most formulas, where rows are added one at a time
            s, r, c = key
            at = mover.cell(r, c) if s is sheet else (r, c)
            reads, alters = info.precedents, False
            if reads is not None:
                reads = []
                for p in info.precedents:
                    now = mover.moved(p[1:]) if p[0] is sheet else p[1:]
                    if now is None:
                        alters = True
                        continue
                    reads.append((p[0], *now))
                    size = (p[3] - p[1], p[4] - p[2])
                    if size != (now[2] - now[0], now[3] - now[1]) or (p[0] is sheet and mover.changes(p[1:])):
                        alters = True
                    elif size != (0, 0) and not (mover.whole and p[0] is s):
                        if (now[0] - p[1], now[1] - p[2]) != (at[0] - r, at[1] - c) and self._takes_one(info):
                            alters = True  # it takes the cell beside it of a range that is no longer beside it
            text = info.text
            if info.precedents is None or alters or reads != info.precedents:
                text = followed(text, s, sheet, mover, find)
            same = at == (r, c) and text == info.text and reads == info.precedents
            if not same or (info.beyond and not (info.own_row and all(t.holds_row(r) for t in info.own_row))):
                touched.append((key, info, (s, *at), text, reads))
                alters = alters or info.placed
            if alters:
                changed.append((s, *at))
        waiting = [(key in self.dirty, key in self.stale, key in self._totals) for key, *_ in touched]
        for key, *_ in touched:
            self._unmark(key)
            self._unregister(key)
        for (_, info, now, text, reads), (dirty, stale, total) in zip(touched, waiting, strict=True):
            s, r, c = now
            if text != info.text:
                s.rows[r][c].formula = text
                s.changed = True
            if stale:
                self.stale.add(now)
            if info.beyond:
                if self._register(s, r, c, text, info.dynamic, dirty).precedents != reads:
                    changed.append(now)
                continue
            if text != info.text:
                info.ast = info.single = None
            info.r, info.c, info.text = r, c, text
            info.reads(reads)
            index[now] = info
            self._by_sheet.setdefault(s, set()).add(now)
            if total:
                self._totals.add(now)
            if dirty:
                self._mark(now)
            elif not stale:
                self._watch(now)
        self._spread([self._stale(key) for key in changed if key not in self.dirty and key not in self.stale])
        self._spread([(sheet, 0, 0, 0, 0)])  # and those that read cells no one can name

    def note_move(self, move):
        """Keep cells cut and pasted for the save, with its place among the cells put in and taken out."""
        self.moves.append(move)
        self.shifts.append((None, move, False))

    def note_shift(self, sheet, shift, below):
        """Keep the change for the save, which makes it again in the file; rows deleted one after another as one."""
        if shift.deleted and shift.down and shift.whole and shift.hi < MAX_ROW:
            if not self.shifts or not isinstance(self.shifts[-1][1], Gone) or self.shifts[-1][0] is not sheet:
                self.shifts.append((sheet, Gone(sheet), False))
            self.shifts[-1][1].add(shift.lo, shift.hi)
        else:
            self.shifts.append((sheet, shift, below))

    def lift_spill(self, sheet, anchor):
        """A dynamic array's values are taken off the sheet; its formula stays, to spill again (spill_again)."""
        self._drop_spill(sheet, anchor)
        sheet.spills[anchor] = (*anchor, *anchor)

    def spill_again(self, sheet, anchors):
        keys = [(sheet, *at) for at in anchors]
        self._spread([self._stale(k) for k in keys if k in self.formula_index and k not in self.dirty])

    def rewrite(self, change):
        """Give every formula and name the text `change` makes of its own."""
        self._formulas()
        for (s, r, c), info in list(self.formula_index.items()):
            text = change(info.text)
            if text != info.text:
                s.rows[r][c].formula = text
                s.changed = True
                self._register(s, r, c, text, info.dynamic, dirty=False)
                self._spread([self._stale((s, r, c))])
        self._rewrite_unseen(change)

    def _rewrite_unseen(self, change):
        """The same for the defined names, and the formulas tables fill their columns with."""
        for name in self.all_names():
            name.text = change(name.text)
        for table in self.tables.values():
            table.formulas = [text if text is None else change(text) for text in table.formulas]

    # --- tables (see tables.py) ---
    def stretch(self, table, change):
        """A table has more rows with no cell moving (a tables.Stretched): the ranges that ended with its rows go on to
        their end, and what reads it by its name reads the rest."""
        self._formulas()
        for name in self.all_names():
            text = tables.stretched(name.text, None, table, change, self.find_sheet)
            if text != name.text:
                name.text = text
                self.names_changed(name.name)
        near = (change.edge, table.c1, change.edge, table.c2)
        found = self._readers[table.sheet].near(*near) if table.sheet in self._readers else set()
        index = self.formula_index
        found = {
            key
            for key in chain(found, self.dirty, self.stale, self._always)
            if index[key].foot >= change.edge and self._reads(key, table.sheet, near)
        }
        for key in sorted(found, key=lambda k: (self.sheets.index(k[0]), *k[1:])):
            info = self.formula_index[key]
            text = tables.stretched(info.text, key, table, change, self.find_sheet)
            if text != info.text or info.beyond:
                self._reread(key, text)
        tables.stretch_columns(self, table, change)

    def _reads(self, key, sheet, rect):
        """Whether the formula names a cell of the rectangle, or cells not known."""
        r1, c1, r2, c2 = rect
        reads = self.formula_index[key].precedents
        return reads is None or any(
            p[0] is sheet and p[1] <= r2 and r1 <= p[3] and p[2] <= c2 and c1 <= p[4] for p in reads
        )

    def table_changed(self, table):
        """A table has other columns than it had: the formulas that name it, one by way of a defined name too, are
        read again."""
        self._formulas()
        name = table.name.lower()
        for named in self.all_names():
            if name in named.text.lower():
                self.names_changed(named.name)
        for key, info in list(self.formula_index.items()):
            if name in info.text.lower():
                self._reread(key, info.text)

    def _reread(self, key, text):
        """A formula's text is `text` now, or what it names is other cells: it is stale where it reads others."""
        waits, reads = key in self.dirty or key in self.stale, self.formula_index[key].precedents
        self._retell(key, text)
        now = self.formula_index[key].precedents
        if not waits and (now is None or now != reads):
            self._spread([self._stale(key)])

    def formula_cells(self, sheet, r1, c1, r2, c2):
        """The cells of a rectangle as a formula reads them (fx.Array), current: for a worksheet function VBA calls."""
        return self._evaluator(sheet).range_values((sheet, r1, c1, r2, c2))

    def _evaluator(self, sheet, cell=None, arrays=False):
        return fx.Evaluator(self, sheet, self._read_for_formula, cell, arrays, self._rows_for_formula)

    def _rows_for_formula(self, sheet, r1, c1, r2, c2):
        """A block of cells as _read_for_formula reads them one by one, read at once where none of the sheet's
        formulas waits to be calculated and none of the block is being calculated; None where one may."""
        if self._dirty_on.get(sheet) or any(
            k[0] is sheet and r1 <= k[1] <= r2 and c1 <= k[2] <= c2 for k in self._evaluating
        ):
            return None
        out, columns = [], range(c1, c2 + 1)
        for r in range(r1, r2 + 1):
            row = sheet.rows.get(r)
            if not row:
                out.append([None] * len(columns))
                continue
            values = []
            for c in columns:
                cell = row.get(c)
                if cell is not None and cell.value is PENDING:
                    return None  # read one by one, which stops where it is read
                values.append(None if cell is None else cell.value)
            out.append(values)
        return out

    def _read_for_formula(self, sheet, r, c):
        if (sheet, r, c) in self._evaluating:
            raise VBANotImplemented(f"a circular reference through {sheet.name}!{col_letters(c)}{r}")
        if self.dirty:
            self.refresh_cell(sheet, r, c)
        cell = sheet.rows.get(r, {}).get(c)
        if cell is None:
            return None
        if cell.value is PENDING:
            raise VBANotImplemented(f"{sheet.name}!{col_letters(c)}{r} holds a formula that could not be calculated")
        return cell.value

    def _store(self, key, info, result):
        sheet, r, c = key
        cell = sheet.rows.get(r, {}).get(c)
        if cell is None:
            return
        sheet.changed = True
        if self.app is not None:
            self.app.note("FORMULAS-RECALCULATED")
        old = cell.value
        if result is PENDING:
            cell.value = PENDING
            for k, a in sheet.spill_owner.items():  # its old spilled values are unknown too
                if a == (r, c):
                    sheet.rows[k[0]][k[1]].value = PENDING
        elif isinstance(result, fx.Array) and info.dynamic:
            self._spill(key, cell, result)
            return
        else:
            cell.value = _cell_result(self._one_value(sheet, r, c, result))
        if cell.value is not old and not (cell.value == old and type(cell.value) is type(old)):
            self.cells_changed(sheet, r, c, r, c)  # a formula that read the old value, entered while it was stale

    def _one_value(self, sheet, r, c, result):
        """What a formula that is not a dynamic array shows of a result of several cells: of a range, the cell in the
        formula's own row or column (#VALUE! when the range passes it by); of an array, the first value. An array
        formula entered the old way, with Ctrl+Shift+Enter, shows the first value of either."""
        if not isinstance(result, fx.Array):
            return result
        if result.rect is not None and result.extent != (1, 1) and (r, c) not in sheet.array_cells:
            _, r1, c1, r2, c2 = result.rect
            if c1 == c2 and r1 <= r <= r2:
                return result.cell(r - r1, 0)
            if r1 == r2 and c1 <= c <= c2:
                return result.cell(0, c - c1)
            return XLError("#VALUE!")
        return result.cell(0, 0)

    def _spill(self, key, cell, arr):
        """A dynamic-array result fills the cells below and to the right, or shows #SPILL! if one is in use."""
        sheet, r, c = key
        old = sheet.spills.get((r, c))
        self._drop_spill(sheet, (r, c))
        rows, cols = arr.extent  # the whole of it: a range's blank cells spill too, as 0
        new = (r, c, r + rows - 1, c + cols - 1)
        if rows == 0 or cols == 0:
            cell.value, new = XLError("#CALC!"), (r, c, r, c)
        elif (
            new[2] > MAX_ROW
            or new[3] > MAX_COL
            or any(  # a cell that holds something is in the way; one that only has a format is not
                (rr, cc) != (r, c) and _holds_something(sheet.rows.get(rr, {}).get(cc))
                for rr in range(new[0], new[2] + 1)
                for cc in range(new[1], new[3] + 1)
            )
        ):
            cell.value, new = XLError("#SPILL!"), (r, c, r, c)
        else:
            for i, values in enumerate(arr.full()):
                for j, v in enumerate(values):
                    if v is None and self.app is not None:
                        self.app.note("SPILL-BLANK-AS-ZERO")
                    if (i, j) == (0, 0):
                        cell.value = _cell_result(v)
                    else:  # the cell keeps its format and lock
                        style = sheet.style_at(r + i, c + j)
                        sheet.rows.setdefault(r + i, {})[c + j] = Cell(_cell_result(v), None, *style)
                        sheet.spill_owner[(r + i, c + j)] = (r, c)
        sheet.spills[(r, c)] = new
        self._spill_writer = key
        try:  # formulas reading cells the spill now fills, or no longer fills, are stale
            for rect in {old, new} - {None}:
                self.cells_changed(sheet, *rect)
        finally:
            self._spill_writer = None

    # --- sheets added, moved and deleted (see sheets.py) ---
    def sheets_changed(self):
        """The workbook has a sheet, or a sheet's name, it did not have: INDIRECT may find cells by it."""
        if self.formula_index is not None:
            self._spread([(None, 0, 0, 0, 0)])

    def move_sheets(self, sheets, before, after):
        move_sheets(self, sheets, before, after)
        return True

    def delete_sheets(self, sheets):
        return delete_sheets(self, sheets)

    def group(self, sheets):
        return SheetGroup(self, sheets)

    def check_loss(self, sheet, going):
        """Before a sheet is deleted: whether what reads it, on the sheets that stay, is known to become #REF!."""
        self._formulas()
        mine = {table.name.lower() for table in self.tables.values() if table.sheet is sheet}
        texts = [cell.formula for s in self.sheets if s not in going for row in s.rows.values()
                 for cell in row.values() if cell.formula is not None]  # fmt: skip
        for text in [*texts, *(n.text for n in self.all_names() if n.scope not in going)]:
            fx.without_sheet(text, sheet.name)
            if mine and any(k == "name" and p.partition("[")[0].lower() in mine for k, p in fx.pieces(text)):
                raise VBANotImplemented(f"deleting the sheet {sheet.name}, whose table ={text} reads")

    def lose_sheet(self, sheet):
        """The sheet is deleted: its formulas, names and tables go with it, and the formulas and names that read it read
        #REF! instead: those formulas, and the ones that may have found it by its name, are stale."""
        self._formulas()
        for key in list(self._by_sheet.get(sheet, ())):
            self._unmark(key)
            self._unregister(key)
        self.drop_names([name for name in self.all_names() if name.scope is sheet])
        self.tables = {key: t for key, t in self.tables.items() if t.sheet is not sheet}
        self._rewrite_unseen(lambda text: fx.without_sheet(text, sheet.name))
        self.sheets.remove(sheet)
        self.sheets_lost.append(sheet)
        changed = []
        for key, info in list(self.formula_index.items()):
            text = fx.without_sheet(info.text, sheet.name)
            if text != info.text or info.precedents is None or any(p[0] is sheet for p in info.precedents):
                self._retell(key, text)
                changed.append(key)
        self._readers.pop(sheet, None)
        self._by_sheet.pop(sheet, None)
        self._spread([self._stale(key) for key in changed if key not in self.dirty and key not in self.stale])
        self.sheets_changed()

    def _retell(self, key, text):
        """A formula's text is `text` now, or what its names stand for is not what it was: it is read anew."""
        sheet, r, c = key
        if text != self.formula_index[key].text:
            sheet.rows[r][c].formula = text
            sheet.changed = True
        self._register(sheet, r, c, text, self.formula_index[key].dynamic, dirty=False)

    def find_sheet(self, name):
        key = name.lower()
        for s in self.sheets:
            if s.name.lower() == key:
                return s
        return None

    def sheet_by_codename(self, code_name):
        for s in self.sheets:
            if s.code_name and s.code_name.lower() == code_name.lower():
                return s
        if any(s.code_name and s.code_name.lower() == code_name.lower() for s in self.sheets_lost):
            raise VBANotImplemented(f"{code_name}, the code name of a sheet that was deleted (unverified)")
        return None

    def sheet_item(self, index):
        v = default_value(index)
        if isinstance(v, VBAArray):
            return SheetGroup(self, [self.sheet_item(x) for x in v.items_1d()])
        if isinstance(v, str):
            s = self.find_sheet(v)
            if s is None:
                raise VBARuntimeError(9, f"Subscript out of range (no sheet named {v!r})")
            return s
        if is_numeric_value(v):
            i = to_long(v)
            if not 1 <= i <= len(self.sheets):
                raise VBARuntimeError(9, "Subscript out of range")
            return self.sheets[i - 1]
        raise VBARuntimeError(13, "Type mismatch")

    def get_sheets(self, index=None):
        coll = SheetsCollection(self)
        return coll if index is None else self.sheet_item(index)

    get_worksheets = get_sheets

    def get_name(self):
        return self.name

    def get_activesheet(self):
        return self.active

    def get_names(self, index=None):
        coll = NamesCollection(self)
        return coll if index is None else coll.item(index)

    def m_save(self):
        return True

    def m_protect(self, password=None, structure=None, windows=None):
        """Protect the workbook's structure: its sheets cannot be added, deleted, renamed, hidden or shown."""
        if windows is not None and bool(default_value(windows)):
            raise VBANotImplemented("Workbook.Protect Windows:=True")
        if self.protection is not None:
            raise VBANotImplemented("protecting a protected workbook again (unverified)")
        text = to_str(password) if password is not None else ""
        structure = structure is None or bool(default_value(structure))
        read = self.protection_read
        if read is not None and (read.structure, read.windows) == (structure, False):
            if read.password.matches(text, "workbook") if read.password is not None else not text:
                self.protection = read  # protected again just as the file had it: the file keeps its own
                return
        self.protection = BookProtection(Password(text=text) if text else None, structure) if structure else None

    def m_unprotect(self, password=None):
        p = self.protection
        if p is None:
            return
        if password is None and p.password is not None:  # Excel asks for it
            password = self.app.ask("the password to unprotect the workbook")
        if p.password is not None:
            check_password(p.password, to_str(password), "workbook")
        self.protection = None

    def get_protectstructure(self):
        return self.protection is not None and self.protection.structure

    def get_protectwindows(self):
        return self.protection is not None and self.protection.windows

    def guard_structure(self, what):
        """Error 1004 when the workbook's structure is protected: its sheets cannot be renamed, hidden or shown."""
        if self.protection is not None and self.protection.structure:
            raise VBARuntimeError(1004, f"Unable to {what}: the workbook is protected")

    def m_activate(self):
        return True

    # --- selection state ---
    def select_sheets(self, sheets, replace=True):
        for s in sheets:
            if s.state != "visible":
                raise VBARuntimeError(1004, f"Select method of Worksheet class failed (sheet {s.name!r} is hidden)")
        if replace:
            self.selected = list(dict.fromkeys(sheets))
            if len(sheets) > 1:
                self.app.note("GROUP-SELECT-ACTIVE")
            self.active = sheets[0]
        else:
            for s in sheets:
                if s not in self.selected:
                    self.selected.append(s)
            self.app.note("GROUP-EXTEND-KEEPS-ACTIVE")

    def rename_sheet(self, sheet, new):
        """The sheet takes a new name, and the formulas and defined names that refer to it take it too, as in Excel."""
        self.settle()
        renamed = {sheet.name.lower(): new}
        sheet.name = new
        for s in self.sheets:
            for r, row in s.rows.items():
                for c, cell in row.items():
                    if cell.formula is not None:
                        text = fx.rename_sheets(cell.formula, renamed)
                        if text != cell.formula:
                            cell.formula = text
                            s.changed = True
                            if self.formula_index is not None:  # parsed again: its references name the new sheet
                                self._register(s, r, c, text, (r, c) in s.spills, dirty=False)
        self._rewrite_unseen(lambda text: fx.rename_sheets(text, renamed))
        self.sheets_changed()

    def resolve_name(self, name, sheet):
        found = self.find_name(name, sheet) or self.find_name(name, None)
        ref = found.text if found is not None else None
        if ref is not None and has_relative_reference(ref.lstrip("=")):
            raise VBANotImplemented(f"the name {name} = {ref}: a relative reference, read from the cell that uses it")
        return ref
