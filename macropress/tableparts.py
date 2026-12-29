"""Tables in the saved copy: once cells have moved in the file as they did in the workbook (shifted.py), each table's
part is made to say what the workbook's table is: its name, its cells, its columns, the formula a column fills new rows
with, what its total row shows. A part that says so already is left as it is.
"""

import re

from lxml import etree

from .errors import VBANotImplemented
from .excel.tables import one_formula
from .formula import file_syntax
from .shifted import q, ref_text
from .structured import read
from .values import XLError, format_double

TOTALS = {101: "average", 102: "countNums", 103: "count", 104: "max", 105: "min", 107: "stdDev", 109: "sum", 110: "var"}
_SUBTOTAL = re.compile(r"(?i)SUBTOTAL\((\d+),([^,]+)\)")
ORDER = ["calculatedColumnFormula", "totalsRowFormula", "xmlColumnPr", "extLst"]


def write_tables(pkg, book):
    """Make the tables' parts say what the workbook's tables are, in the package."""
    for table in book.tables.values():
        if table.part is None or table.part not in pkg.names:
            continue
        root = etree.fromstring(pkg.read(table.part))
        before = etree.tostring(root)
        _write(root, table)
        if etree.tostring(root) != before:
            pkg.changed[table.part] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _write(root, table):
    if (root.get("displayName") or root.get("name")) != table.name:
        root.set("name", table.name)
        root.set("displayName", table.name)
    root.set("ref", ref_text(table.rect))
    arrows = root.find(q("autoFilter"))
    if arrows is not None:
        arrows.set("ref", ref_text((table.r1, table.c1, table.last, table.c2)))
    if table.blank:
        root.set("insertRow", "1")
    elif root.get("insertRow") in ("1", "true"):
        root.attrib.pop("insertRow")
        root.attrib.pop("insertRowShift", None)
    _columns(root, table)


def _columns(root, table):
    held = root.find(q("tableColumns"))
    known = {int(el.get("id")): el for el in held}
    kept = [mark.id for mark in table.marks]
    if root.get("tableType", "worksheet") != "worksheet" and (
        kept != list(known) or [el.get("name") for el in held] != [_written(name) for name in table.columns]
    ):
        raise VBANotImplemented(f"saving table {table.name}, which a query fills, with other columns")
    number, listed = max(known, default=0), []
    for i, name in enumerate(table.columns):
        el = known.get(kept[i]) if kept[i] is not None else None
        if el is None:
            number += 1
            el = etree.Element(q("tableColumn"), id=str(number), name=_written(name))
        elif el.get("name") != _written(name):
            el.set("name", _written(name))
        _formula(el, table, i)
        if table.totals_rows:
            _total(el, table, i)
        listed.append(el)
    if listed != list(held):
        held[:] = listed
    held.set("count", str(len(listed)))


def _written(name):
    """A column's name as the part has it."""
    return re.sub(r"[\x00-\x1f]|_(?=x[0-9A-Fa-f]{4}_)", lambda m: f"_x{ord(m[0]):04x}_", name)


def _formula(el, table, i):
    """The formula the column fills its new rows with, written for the first."""
    f, text = el.find(q("calculatedColumnFormula")), table.formulas[i]
    if f is not None and one_formula(f.text, text):
        return
    if i in table.unsure:
        raise VBANotImplemented(f"saving table {table.name}: {table.unsure[i]}")
    _child(el, "calculatedColumnFormula", None if text is None else file_syntax(text))


def _child(el, name, text):
    """Give the element a child of this name and text, in its place among the others, or none."""
    old = el.find(q(name))
    if old is not None:
        el.remove(old)
    if text is None:
        return
    new = etree.Element(q(name))
    new.text = text
    later = [q(tag) for tag in ORDER[ORDER.index(name) + 1 :]]
    place = next((n for n, x in enumerate(el) if x.tag in later), len(el))
    el.insert(place, new)


def _total(el, table, i):
    """What the part says of the column's cell in the total row: a text, one of the usual functions, or a formula."""
    r, c = table.r2, table.c1 + i
    cell = table.sheet.rows.get(r, {}).get(c)
    formula, value = (cell.formula, cell.value) if cell is not None else (None, None)
    was = el.get("totalsRowLabel"), el.get("totalsRowFunction", "none")
    if was == (None, "none") and not table.sheet.changed:
        return
    custom = el.find(q("totalsRowFormula"))
    label, function = None, "none"
    if formula is not None:
        function = _function(formula, table, i)
        if was[1] == "custom" and custom is not None and one_formula(custom.text, formula):
            return
    elif value is not None and value != "":
        if isinstance(value, XLError) or (cell.numfmt is not None and not isinstance(value, str)):
            raise VBANotImplemented(f"saving the total row of table {table.name} with a date or an error in it")
        label = (
            value
            if isinstance(value, str)
            else ("TRUE" if value else "FALSE")
            if isinstance(value, bool)
            else format_double(value)
        )
    if (label, function) == was and function != "custom":
        return
    for name, now in (("totalsRowLabel", label), ("totalsRowFunction", None if function == "none" else function)):
        el.attrib.pop(name, None)
        if now is not None:
            el.set(name, now)
    _child(el, "totalsRowFormula", file_syntax(formula) if function == "custom" else None)


def _function(formula, table, i):
    m = _SUBTOTAL.fullmatch(formula)
    found = read(m[2]) if m and "[" in m[2] else None
    if found and found[0].lower() == table.name.lower() and found[1:] == ((), (table.columns[i],)):
        return TOTALS.get(int(m[1]), "custom")
    return "custom"
