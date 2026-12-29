"""Defined names: Workbook.Names, Worksheet.Names and a Name, as Excel answers them (tests/parity, TNmAdd to TNmList)."""

import datetime as dt
import re

from .. import formula as fx
from ..errors import VBANotImplemented, VBARuntimeError
from ..values import (
    VBAArray,
    VBAObject,
    date_to_serial,
    default_value,
    format_double,
    is_currency,
    is_numeric_value,
    to_long,
    to_str,
)
from . import tables
from .addresses import (
    R1C1Formula,
    _pieces,
    area_text,
    formula_to_r1c1,
    has_relative_reference,
    parse_area,
    written_r1c1,
)
from .constants import MAX_COL, MAX_ROW
from .range import Range, _check_formula
from .storage import DefinedName

_WRITTEN = re.compile(r"(?:[^\W\d]|\\)[\w.\\?]*")
_LIKE_R1C1 = re.compile(r"(?:R\d*)?(?:C\d*)?", re.I)
_NUMBERLIKE = re.compile(r"\s*[-+(.$\d]|\s*(?:true|false)\s*$", re.I)
OWN = ("print_area", "print_titles", "_filterdatabase", "criteria", "extract")  # those Excel gives a sheet itself


def check_name(name):
    """Error 1004 for what Excel refuses as a name: one that reads as a cell (AB12, R1C1, R, C), TRUE, one that starts
    with a digit or a full stop, or holds anything but letters, digits, _ . ? and a backslash (recorded)."""
    if not _WRITTEN.fullmatch(name) or len(name) > 255 or name.upper() in ("TRUE", "FALSE"):
        raise VBARuntimeError(1004, f"The name {name!r} is not valid")
    if _LIKE_R1C1.fullmatch(name):
        raise VBARuntimeError(1004, f"The name {name!r} reads as a cell")
    if name.lower() in OWN or name.lower().startswith("_xl"):
        raise VBANotImplemented(f"the name {name}, which is Excel's own")
    area = parse_area(name)
    if area is not None:
        if 1 <= area[0] <= MAX_ROW and area[1] <= MAX_COL:
            raise VBARuntimeError(1004, f"The name {name!r} reads as a cell")
        if not area[0]:
            raise VBANotImplemented(f"the name {name!r} (unverified)")


def _constant(v):
    """A value as a formula writes it."""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, str):
        return '"' + v.replace('"', '""') + '"'
    if isinstance(v, dt.datetime):
        return format_double(date_to_serial(v))
    if is_numeric_value(v) and not is_currency(v):
        return format_double(float(v))
    raise VBANotImplemented(f"a name that refers to {v!r}")


def refers_to(book, sheet, given, r1c1=False):
    """What a name is given to refer to, as Excel keeps it, without its =: a Range's address, a formula, whose cells
    are those of `sheet`, the active one, where it names none, or a value (text that starts with no = is text)."""
    if given is None:
        raise VBARuntimeError(1004, "Application-defined or object-defined error")
    if isinstance(given, Range):
        head = fx.sheet_ref(given.sheet.name)
        return ",".join(f"{head}!{area_text(*area)}" for area in given.areas)
    v = default_value(given)
    if isinstance(v, VBAArray):
        if v.bounds is None or len(v.bounds) != 1:
            raise VBANotImplemented("a name that refers to an array of more than one dimension")
        return "{" + ",".join(_constant(default_value(x)) for x in v.items_1d()) + "}"
    if v == "":
        raise VBARuntimeError(1004, "Application-defined or object-defined error")
    if not isinstance(v, str) or not v.startswith("="):
        if isinstance(v, str) and _NUMBERLIKE.match(v):
            raise VBANotImplemented(f"a name given the text {v!r}, which Excel may read as a number")
        return _constant(v)
    text, at = v[1:], book.active.active_cell
    if r1c1:
        text = R1C1Formula(text).a1(*at)
    elif written_r1c1(text):
        raise VBANotImplemented(f"a name's RefersTo written R1C1 style ({v})")
    _check_formula(text)
    if _broken(text):
        raise VBARuntimeError(1004, "Application-defined or object-defined error")
    fx.parse(text)
    text = tables.entered(book, book.as_named(fx.normalized(text, book.find_sheet), book.active))
    out = []
    for kind, piece in _pieces(text):
        if kind in fx.REFERENCE_KINDS:
            named = fx.ref_parts(piece)[0]
            if named is None:
                piece = f"{fx.sheet_ref(sheet.name)}!{piece}"
            elif book.find_sheet(named) is None:
                raise VBANotImplemented(f"the name's {v} reads a sheet the workbook has not: Excel asks for a file")
        out.append(piece)
    text = "".join(out)
    _guard_relative(book, text)
    return text


def _broken(text):
    """Whether a formula stops short: a bracket is not closed, or it ends in an operator."""
    pieces = [(kind, piece) for kind, piece in _pieces(text) if kind != "ws"]
    depth = sum({"(": 1, ")": -1}.get(piece, 0) for kind, piece in pieces if kind == "op")
    return depth != 0 or not pieces or (pieces[-1][0] == "op" and pieces[-1][1] not in (")", "}", "%", "#"))


def _guard_relative(book, text):
    """A name's relative reference is so many rows and columns from the cell it is used in, and is written as seen from
    the active cell: from A1 the way the file has it."""
    if book.active.active_cell != (1, 1) and has_relative_reference(text):
        raise VBANotImplemented(f"a name = {text}, a relative reference, with a cell other than A1 active")


def _split(book, written):
    """Sheet!name as (its sheet, name), and a name alone as (None, name)."""
    head, bang, name = written.rpartition("!")
    if not bang or not name:
        return None, written
    named = head[1:-1].replace("''", "'") if head.startswith("'") else head
    sheet = book.find_sheet(named)
    if sheet is None:
        raise VBANotImplemented(f"the name {written!r}, of a sheet the workbook has not")
    return sheet, name


def add_name(book, sheet, name, refers, hidden=False, r1c1=False):
    """Names.Add. A name there is takes what it now refers to, and its new capitals; a workbook's name given while the
    active sheet has one of its own by that name is that one (recorded)."""
    scope, name = _split(book, name)
    if sheet is not None:
        if scope not in (None, sheet):
            raise VBARuntimeError(1004, "Add method of Names class failed")
        scope = sheet
    check_name(name)
    if name.lower() in book.tables:
        raise VBANotImplemented(f"the name {name}, which a table has")
    text = refers_to(book, book.active, refers, r1c1)
    if scope is None and book.find_name(name, book.active) is not None:
        scope = book.active
    found = book.find_name(name, scope)
    if found is None:
        found = DefinedName(name, text, scope)
        book.names.setdefault(name.lower(), []).append(found)
    elif found.name != name:
        rename(book, found, name)
    found.text, found.hidden = text, hidden
    book.names_changed(name)
    return NameObject(book, found)


def name_of(book, rng):
    """Range.Name: the first name, in Excel's order, that refers to just the range's cells."""
    wanted = rng.areas
    for name in NamesCollection(book)._listed():
        head, area = fx.ref_parts(name.text.lstrip("="))
        if head is not None and book.find_sheet(head) is rng.sheet and [parse_area(area.replace("$", ""))] == wanted:
            return NameObject(book, name)
    raise VBARuntimeError(1004, "Application-defined or object-defined error")


def rename(book, named, new):
    """The name is written another way: formulas and names that use it follow (recorded)."""
    old = named.name.lower()

    def follow(text, sheet):
        if old not in text.lower():
            return text
        out, before = [], ""
        for kind, piece in _pieces(text):
            if kind in ("name", "func") and piece.lower() == old:
                if before == "!" or fx.binds(text):
                    raise VBANotImplemented(f"renaming the name {named.name}, which ={text} reads")
                if (book.find_name(old, sheet) or book.find_name(old, None)) is named:
                    piece = new
            out.append(piece)
            before = piece
        return "".join(out)

    book._formulas()
    formulas = [(key, follow(info.text, key[0])) for key, info in book.formula_index.items()]
    names = [(n, follow(n.text, n.scope)) for n in book.all_names()]
    for name, text in names:
        name.text = text
    for table in book.tables.values():
        table.formulas = [text if text is None else follow(text, table.sheet) for text in table.formulas]
    book.drop_names([named])
    named.name = new
    book.names.setdefault(new.lower(), []).append(named)
    for key, text in formulas:
        if text != book.formula_index[key].text:
            book._retell(key, text)


def mentions(text, names):
    """Whether a formula may read one of these names (in small letters)."""
    lower = text.lower()
    found = [n for n in names if n in lower]
    if not found:
        return False
    if any(not re.fullmatch(r"[a-z_][\w.]*", n) for n in found):
        return True
    return any(kind in ("name", "func") and piece.lower() in found for kind, piece in _pieces(text))


# Functions of Excel 2007, which Excel keeps a hidden name for as it does for the newer ones of fx.FILE_PREFIX
_OF_2007 = ("IFERROR", "SUMIFS", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS")


def kept_for(book, sheet, text, dynamic, entered=True):
    """The hidden names Excel keeps in the workbook for a formula, once entered or read from the file, whatever becomes
    of it: _xlfn.IFERROR for a function newer than Excel 2003, _xlfn.SINGLE where a macro has it take one value of a
    range, or enters a name there is not. They count among the names (recorded). None where that is not known."""
    found, wide = set(), ":" in text
    text = fx.display_syntax(text)
    pieces = [(kind, piece.upper()) for kind, piece in _pieces(text) if kind != "ws"]
    for kind, piece in pieces:
        if kind == "func":
            name = fx.bare_name(piece)
            if name in ("LET", "LAMBDA") or (name not in fx.FILE_PREFIX and ("." in name or name not in fx.FUNCTIONS)):
                return None
            if name in fx.FILE_PREFIX or name in _OF_2007:
                found.add(fx.FILE_PREFIX.get(name, "_xlfn." + name))
        elif kind == "name" and piece not in ("TRUE", "FALSE"):
            table, _, columns = piece.partition("[")
            named = book.find_name(piece, sheet) or book.find_name(piece, None)
            if named is None and table.lower() not in book.tables:
                if len(pieces) > 1 or not entered:
                    return None
                found.add("_xlfn.SINGLE")
            elif named is None:
                wide = wide or not columns.startswith("@")
            else:
                wide = wide or not _one_cell(named.text)
        elif piece == "@":
            found.add("_xlfn.SINGLE")
        elif kind not in fx.REFERENCE_KINDS and kind not in ("num", "str", "op", "err", "gone"):
            return None
    if wide and not dynamic:
        try:
            view = fx.formula2_view(text, fx.ref_size(book, sheet))
        except VBANotImplemented:
            return None
        if view is None or (view != text and not entered):
            return None
        if view != text:
            found.add("_xlfn.SINGLE")
    return found


def is_kept(name):
    """Whether a name is one Excel keeps for a formula."""
    return name.name.lower().startswith(("_xlfn.", "_xlpm.", "_xlws."))


def _one_cell(text):
    """Whether a name refers to one cell, or to a value."""
    kinds = [kind for kind, _ in _pieces(text.lstrip("="))]
    return len(kinds) == 1 and (kinds[0] in ("num", "str") or (kinds[0] in fx.REFERENCE_KINDS and ":" not in text))


class NamesCollection(VBAObject):
    """The workbook's names, or with a sheet those of that sheet's own."""

    vba_type_name = "Names"

    def __init__(self, book, sheet=None):
        self.book, self.sheet = book, sheet

    def _listed(self):
        """The names in Excel's order: by name, a sheet's own before the workbook's of the same name (recorded)."""
        book = self.book
        names = [n for n in book.all_names() if self.sheet is None or n.scope is self.sheet]
        if any(n.name.lower().startswith("_xlnm.") for n in names) or any(
            s.filtered for s in (book.sheets if self.sheet is None else [self.sheet])
        ):
            raise VBANotImplemented("listing names, with those Excel keeps for a filter or a print area among them")
        if self.sheet is None:
            names += book.kept_names()
        return sorted(names, key=_order)

    def item(self, index):
        v = default_value(index)
        if is_numeric_value(v):
            names = self._listed()
            if not 1 <= to_long(v) <= len(names):
                raise VBARuntimeError(9, "Subscript out of range")
            return NameObject(self.book, names[to_long(v) - 1])
        written = to_str(v)
        scope, name = _split(self.book, written) if "!" in written else (None, written)
        if self.sheet is not None:
            if scope not in (None, self.sheet):
                raise VBANotImplemented("a sheet's Names with another sheet's name")
            scope = self.sheet
        found = self.book.find_name(name, scope)
        if found is None:
            if name.lower() in OWN or name.lower().startswith("_xl"):
                raise VBANotImplemented(f"the name {written}, which is Excel's own")
            raise VBARuntimeError(1004, f"Name {written!r} not found")
        return NameObject(self.book, found)

    get_item = item

    def vba_index(self, args, kwargs):
        return self.item(args[0])

    def vba_iter(self):
        return [NameObject(self.book, name) for name in self._listed()]

    def get_count(self):
        return len(self._listed())

    def get_parent(self):
        return self.sheet or self.book

    def m_add(self, name=None, refersto=None, visible=None, referstor1c1=None):
        written = "" if name is None else to_str(name)
        if refersto is not None and referstor1c1 is not None:
            raise VBANotImplemented("Names.Add with both RefersTo and RefersToR1C1")
        hidden = visible is not None and not bool(default_value(visible))
        by_r1c1 = refersto is None and referstor1c1 is not None
        return add_name(self.book, self.sheet, written, referstor1c1 if by_r1c1 else refersto, hidden, by_r1c1)


def _order(name):
    return (fx.text_order_key(name.name), name.scope is None, name.scope and fx.text_order_key(name.scope.name))


class NameObject(VBAObject):
    vba_type_name = "Name"

    def __init__(self, book, named):
        self.book, self.named = book, named

    def _there(self):
        if not is_kept(self.named) and not any(n is self.named for n in self.book.all_names()):
            raise VBARuntimeError(424, "Object required")
        return self.named

    def _mine(self):
        if is_kept(self.named):
            raise VBANotImplemented(f"changing the name {self.named.name}, which is Excel's own")
        return self._there()

    def _refer(self, given, r1c1=False):
        self._mine().text = refers_to(self.book, self.book.active, given, r1c1)
        self.book.names_changed(self.named.name)

    def vba_default_get(self):
        return self.get_refersto()

    def get_name(self):
        name = self._there()
        return name.name if name.scope is None else f"{fx.sheet_ref(name.scope.name)}!{name.name}"

    get_namelocal = get_name

    def let_name(self, value):
        name = self._mine()
        scope, new = _split(self.book, to_str(value))
        check = new.lower() != name.name.lower()
        try:
            check_name(new)
        except VBARuntimeError as err:
            raise VBANotImplemented(f"giving a name the name {new!r}, which Excel for Mac passes over") from err
        if scope is not None or (check and (self.book.find_name(new, name.scope) or new.lower() in self.book.tables)):
            raise VBANotImplemented(f"giving a name the name {to_str(value)!r} (unverified)")
        rename(self.book, name, new)
        self.book.names_changed(new)

    def get_refersto(self):
        text = fx.display_syntax(self._there().text.lstrip("="))
        _guard_relative(self.book, text)
        return "=" + text

    def let_refersto(self, value):
        self._refer(value)

    get_value, let_value = get_refersto, let_refersto

    def get_referstor1c1(self):
        return "=" + formula_to_r1c1(self.get_refersto()[1:], *self.book.active.active_cell)

    def let_referstor1c1(self, value):
        self._refer(value, r1c1=True)

    def get_referstorange(self):
        """The cells the name refers to, or its formula comes to: OFFSET(...). Error 1004 where it comes to none."""
        name = self._there()
        if name.scope is None and self.book.find_name(name.name, self.book.active) is not None:
            raise VBANotImplemented(f"RefersToRange of the workbook's {name.name}, which the active sheet has too")
        _guard_relative(self.book, name.text)
        try:
            return (name.scope or self.book.active).range_from_text(name.name)
        except VBARuntimeError as err:
            raise VBARuntimeError(1004, "Method 'RefersToRange' of object 'Name' failed") from err

    def get_visible(self):
        return not self._there().hidden

    def let_visible(self, value):
        self._mine().hidden = not bool(default_value(value))

    def get_comment(self):
        return self._there().comment

    def let_comment(self, value):
        self._mine().comment = to_str(value)

    def get_parent(self):
        return self._there().scope or self.book

    def get_index(self):
        """Its place among all the workbook's names, a sheet's own name's too (recorded)."""
        return next(i for i, n in enumerate(NamesCollection(self.book)._listed(), 1) if n is self._there())

    def m_delete(self):
        name = self._there()
        if is_kept(name):  # stays, and says nothing (recorded)
            return
        self.book.drop_names([name])
        self.book.names_changed(name.name)
