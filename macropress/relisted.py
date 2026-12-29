"""Sheets added, deleted and moved, in the saved copy: the file's list of sheets is made the workbook's, before the
writer sets the two beside each other. A new sheet gets a part of its own, as Excel makes one; a deleted sheet's part
goes, with what only it names (tables, notes, buttons); the names that belong to one sheet follow its new place.

What of the file still reads a deleted sheet, and this does not rewrite (a chart, a validation rule), refuses the save.
"""

import re

from lxml import etree

from .errors import VBANotImplemented
from .shifted import Replay, q
from .xlsx import NS, PKG_REL, REL_NS

SHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
SHEET_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
# What may go with a deleted sheet. A pivot table or a slicer has parts of the workbook's own, a query a connection.
OWN = {
    "table", "comments", "threadedComment", "drawing", "vmlDrawing", "ctrlProp", "printerSettings", "image", "hyperlink",
    "control", "activeXControlBinary", "chart", "chartUserShapes", "style", "colors", "customProperty", "themeOverride",
    "diagramData", "diagramLayout", "diagramQuickStyle", "diagramColors", "diagramDrawing", "chartStyle", "chartColorStyle",
}  # fmt: skip


def relisted(book, count):
    """Whether the workbook's sheets are not the file's `count` sheets in their order."""
    return [sheet.read for sheet in book.sheets] != list(range(count))


def relist(pkg, book):
    """Make the file's list of sheets the workbook's, in the package."""
    files = Replay(pkg, book)
    root = files.workbook
    listing = root.find(q("sheets"))
    elements = list(listing)
    kept = {sheet.read for sheet in book.sheets}
    gone = [i for i in range(len(elements)) if i not in kept]
    for i in gone:
        _check_parts(pkg, files.sheets[i])
    _check_named(pkg, [files.sheets[i] for i in gone], files)
    files.unlink("xl/workbook.xml", {elements[i].get(REL_NS + "id") for i in gone})
    numbers = [int(el.get("sheetId")) for el in elements]
    listed = []
    for sheet in book.sheets:
        if sheet.read is None:
            numbers.append(max(numbers) + 1)
            listed.append(_new_sheet(pkg, files, sheet.name, numbers[-1]))
        else:
            listed.append(elements[sheet.read])
    listing[:] = listed
    place = {sheet.read: i for i, sheet in enumerate(book.sheets) if sheet.read is not None}
    names = root.find(q("definedNames"))
    for d in list(names) if names is not None else ():
        local = d.get("localSheetId")
        if local is not None and int(local) not in place:
            names.remove(d)
        elif local is not None:
            d.set("localSheetId", str(place[int(local)]))
    files.put("xl/workbook.xml", root)


def _check_parts(pkg, sheet):
    seen, todo = {sheet.part}, [sheet.part]
    while todo:
        for _, kind, target in pkg.rels(todo.pop()):
            if kind not in OWN:
                raise VBANotImplemented(f"saving after the sheet {sheet.name} was deleted, which has a part ({kind})")
            if target in pkg.names and target not in seen:
                seen.add(target)
                todo.append(target)


def _check_named(pkg, gone, files):
    """No part that stays may name a deleted sheet, but for the formulas of cells and the defined names, which the
    writer has read #REF! already."""
    theirs = {part for sheet in gone for part in _reach(pkg, sheet.part)}
    staying = {part for s in files.sheets if s not in gone for part in _reach(pkg, s.part)}
    for part in sorted(pkg.names - (theirs - staying)):
        if not part.startswith("xl/") or not part.endswith((".xml", ".vml")) or part.endswith("sharedStrings.xml"):
            continue
        if part in ("xl/workbook.xml", "xl/styles.xml") or part.startswith("xl/theme/"):
            continue
        data = pkg.read(part)
        if part.startswith("xl/worksheets/"):
            data = re.sub(rb"<sheetData.*?</sheetData>", b"", data, flags=re.S)
        for sheet in gone:
            if sheet.named_in(data) and _names_it(data, sheet.name):
                raise VBANotImplemented(f"saving after the sheet {sheet.name} was deleted, which {part} still reads")


def _names_it(data, name):
    """Whether a part's bytes name the sheet as a reference or a source does: Data!A1, 'Data'!A1, sheet="Data"."""
    plain, quoted = re.escape(name), re.escape(name.replace("'", "''"))
    text = data.decode("utf-8", "replace").replace("&apos;", "'").replace("&amp;", "&")
    return re.search(rf"'{quoted}'!|(?<![\w.'\]]){plain}!|sheet=\"{plain}\"", text, re.I) is not None


def _reach(pkg, part):
    seen, todo = set(), [part]
    while todo:
        part = todo.pop()
        if part in pkg.names and part not in seen:
            seen.add(part)
            todo += [target for _, _, target in pkg.rels(part)]
    return seen


def _new_sheet(pkg, files, name, number):
    """A part for a sheet a macro added, listed where the workbook lists its sheets: its <sheet>."""
    n = 1
    while f"xl/worksheets/sheet{n}.xml" in pkg.names | pkg.dropped:
        n += 1
    part = f"xl/worksheets/sheet{n}.xml"
    height = "15"
    for sheet in files.sheets:
        if sheet.part in pkg.names:
            found = re.search(rb"<sheetFormatPr\b[^>]*>", pkg.read(sheet.part))
            if found and b"customHeight" not in found[0]:
                height = re.search(rb'defaultRowHeight="([\d.]+)"', found[0])[1].decode()
                break
    main, rel = NS[1:-1], REL_NS[1:-1]
    pkg.names.add(part)
    pkg.changed[part] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<worksheet xmlns="{main}" xmlns:r="{rel}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/>'
        f'</sheetViews><sheetFormatPr defaultRowHeight="{height}"/><sheetData/><pageMargins left="0.7" right="0.7" '
        'top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>'
    ).encode()
    types = etree.fromstring(pkg.read("[Content_Types].xml"))
    etree.SubElement(types, types.tag.replace("Types", "Override"), PartName=f"/{part}", ContentType=SHEET_TYPE)
    files.put("[Content_Types].xml", types)
    listing = "xl/_rels/workbook.xml.rels"
    rels = etree.fromstring(pkg.read(listing))
    ids = {el.get("Id") for el in rels}
    n = len(ids) + 1
    while f"rId{n}" in ids:
        n += 1
    etree.SubElement(rels, f"{PKG_REL}Relationship", Id=f"rId{n}", Type=SHEET_REL, Target=part.removeprefix("xl/"))
    files.put(listing, rels)
    el = etree.Element(q("sheet"), name=name, sheetId=str(number))
    el.set(REL_NS + "id", f"rId{n}")
    return el
