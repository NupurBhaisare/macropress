"""The saved copy after Range.Insert and Range.Delete.

The writer saves a copy of the original file with what the macros changed. Cells put into a sheet or taken out of it make
every part of the file that names a cell name another one: the rows and cells themselves with their looks, merged areas,
conditional formats, validation, links, the filter, tables, page breaks, notes, shapes and buttons, charts, pivot
tables. replay() makes the same changes the macros made (Book.shifts), in the same order, on those parts, the way Excel
does: its own copies after 172 inserts and deletes were compared with these part by part (13 of them stop the save). The
writer then compares the workbook read from the result with the model, as it does for any other change.

A part that names the cells moved and is not known here stops the save.
"""

import copy
import math
import posixpath
import re
import uuid

from lxml import etree

from . import formula as fx
from .errors import VBANotImplemented
from .excel import col_letters, parse_area, shift_formula
from .excel.addresses import _pieces
from .excel.constants import MAX_COL, MAX_ROW
from .excel.shifting import _shift_keys, _source, band_after, filter_after, followed, merges_after
from .excel.tables import Stretched, Widened
from .relative import Formula, areas_of, gaps, split, stretched_rule, text_at
from .xlsx import NS, REL_NS

M, R = NS[1:-1], REL_NS[1:-1]
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"

# What a sheet's part may hold that names no cell, or that is followed here. Anything else stops the save.
KNOWN = set(
    "sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges autoFilter "
    "sortState mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins "
    "pageSetup headerFooter rowBreaks colBreaks customProperties ignoredErrors drawing legacyDrawing legacyDrawingHF "
    "picture oleObjects controls tableParts extLst AlternateContent".split()
)
UNKNOWN_PARTS = {"tableSingleCells", "namedSheetView", "queryTable"}
TYPES = "[Content_Types].xml"
AT_ONCE = {"colorScale", "dataBar", "iconSet", "duplicateValues", "uniqueValues", "top10", "aboveAverage"}
VML_SHAPE = r"<v:shape\s.*?</v:shape>"
LINKS = {"fmlaLink", "fmlaRange", "fmlaGroup", "fmlaTxbx", "linkedCell", "listFillRange", "textlink", "cellRange"}


def q(tag):
    return f"{{{M}}}{tag}"


def ln(el):
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def ref_text(rect):
    """A rectangle as the file writes it: H1:H1048576, not H:H."""
    r1, c1, r2, c2 = rect
    a = f"{col_letters(c1)}{r1}"
    return a if (r1, c1) == (r2, c2) else f"{a}:{col_letters(c2)}{r2}"


def sqref(rects):
    return " ".join(map(ref_text, rects))


def replay(pkg, book, check_moves):
    """Make the changes on the package's parts, before it is read or written. check_moves: the writer's check of cells
    cut and pasted, made where each cut was among the changes."""
    Replay(pkg, book).run(check_moves)


class Replay:
    def __init__(self, pkg, book):
        self.pkg, self.book = pkg, book
        root = etree.fromstring(pkg.read("xl/workbook.xml"))
        rels = {rid: target for rid, _, target in pkg.rels("xl/workbook.xml")}
        self.sheets = [SheetFile(self, el.get("name"), rels[el.get(f"{{{R}}}id")]) for el in root.iter(q("sheet"))]
        self.by_name = {s.name.lower(): s for s in self.sheets}
        self.workbook = root
        self.looks = Looks(self)
        self.others = None  # the parts of the workbook, not of one sheet, that name cells: charts, pivot tables

    def find(self, name):
        return self.by_name.get(name.lower())

    def run(self, check_moves):
        kept = {sheet.read for sheet in self.book.sheets}
        for sheet, mover, below in self.book.shifts:
            if sheet is None:
                self.write()
                check_moves(self.pkg, [(s.name, s.part) for s in self.sheets], [mover])
                continue
            if sheet.read is None or sheet.deleted:  # one a macro added, which nothing in the file reads, or deleted
                continue
            moved = self.sheets[sheet.read]
            if isinstance(mover, Widened):
                self._widen(moved, mover)
                continue
            if isinstance(mover, Stretched):
                for i, other in enumerate(self.sheets):
                    if i in kept:
                        other.stretch(moved, mover)
                self._follow_others(moved, mover)
                continue
            moved.shift(mover, below)
            for i, other in enumerate(self.sheets):
                if i in kept:
                    other.follow(moved, mover, below)
            self._follow_others(moved, mover)
            self._follow_filter_name(moved, mover)
        self.write()

    def write(self):
        for sheet in self.sheets:
            sheet.write()
        for part, root in (self.others or {}).items():
            if part in self.pkg.names:
                self.put(part, root)
        self.put("xl/workbook.xml", self.workbook)

    def put(self, part, root):
        self.pkg.changed[part] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    def unlink(self, owner, rids):
        """A part no longer names these others. Those that nothing else names go out of the file, with what they name."""
        if not rids:
            return
        before = self._reached()
        folder, name = posixpath.split(owner)
        self._strike(f"{folder}/_rels/{name}.rels", "Id", rids)
        gone = before - self._reached()
        for part in gone:
            folder, name = posixpath.split(part)
            for lost in {part, f"{folder}/_rels/{name}.rels"} & self.pkg.names:
                self.pkg.names.discard(lost)
                self.pkg.dropped.add(lost)
                self.pkg.changed.pop(lost, None)
        self._strike(TYPES, "PartName", {f"/{part}" for part in gone})

    def _strike(self, listing, attr, values):
        root = etree.fromstring(self.pkg.read(listing))
        for el in [el for el in root if el.get(attr) in values]:
            root.remove(el)
        self.put(listing, root)

    def _reached(self):
        """The parts that another names, from the workbook on."""
        seen, todo = set(), ["xl/workbook.xml"]
        while todo:
            part = todo.pop()
            if part in self.pkg.names and part not in seen:
                seen.add(part)
                todo += [target for _, _, target in self.pkg.rels(part)]
        return seen

    def text(self, text, own, sheet, mover):
        return followed(text, own, sheet, mover, self.find) if text else text

    def _follow_filter_name(self, sheet, mover):
        """The hidden name Excel keeps for a sheet's filter follows it. The other names are the model's (writer)."""
        index = str(self.sheets.index(sheet))
        for d in list(self.workbook.iter(q("definedName"))):
            if d.get("name") == "_xlnm._FilterDatabase" and d.get("localSheetId") == index:
                if sheet.filter_gone:
                    d.getparent().remove(d)
                else:
                    d.text = self.text(d.text, sheet, sheet, mover)

    def _parts(self):
        """The parts that belong to no sheet in particular and name cells: charts, pivot tables' sources."""
        if self.others is None:
            known = {part for s in self.sheets for part in s.parts()}
            self.others = {}
            for part in sorted(self.pkg.names - known):
                if not part.startswith("xl/") or not part.endswith(".xml") or part.count("/") < 2:
                    continue
                if part.startswith(("xl/worksheets/", "xl/theme/", "xl/pivotCache/pivotCacheRecords")):
                    continue
                data = self.pkg.read(part)
                if any(s.named_in(data) for s in self.sheets):
                    self.others[part] = etree.fromstring(data)
        return self.others

    def _widen(self, sheet, change):
        """A table took in a column: a chart of all of it would have a series more."""
        r1, c1, r2, c2 = change.rect
        for part, root in self._parts().items():
            if ln(root) != "chartSpace":
                continue
            read = set()
            for text in {el.text for el in root.iter() if ln(el) == "f" and el.text}:
                for kind, piece in _pieces(text):
                    name, area = fx.ref_parts(piece) if kind in fx.REFERENCE_KINDS else (None, "")
                    if name is not None and self.find(name) is sheet:
                        a = parse_area(area)
                        if a[0] <= r2 and r1 <= a[2]:
                            read.update(range(max(a[1], c1), min(a[3], c2) + 1))
            if len(read) == c2 - c1 + 1:
                raise VBANotImplemented(f"saving a chart of table {change.name}, which took in a column ({part})")

    def _follow_others(self, sheet, mover):
        """What they name follows."""
        for part, root in self._parts().items():
            nowhere = object()  # a reference that names no sheet
            for el in root.iter():
                name = ln(el)
                if name == "worksheetSource" or name == "rangeSet":
                    if el.get("ref") and self.find(el.get("sheet") or "") is sheet and el.get(f"{{{R}}}id") is None:
                        now = mover.moved(parse_area(el.get("ref")))
                        if now is None:
                            raise VBANotImplemented("saving after all of a pivot table's source cells were deleted")
                        if isinstance(mover, Stretched) and ref_text(now) != el.get("ref"):
                            raise VBANotImplemented("saving a pivot table of cells that a table has more rows of now")
                        el.set("ref", ref_text(now))
                elif name in ("f", "sqref") and el.text and "!" in el.text:
                    el.text = self.text(el.text, nowhere, sheet, mover)
                else:
                    for value in (el.text or "", *el.attrib.values()):
                        if "!" in value and self.text(value, nowhere, sheet, mover) != value:
                            raise VBANotImplemented(f"saving cells moved that {part} reads ({value})")


class SheetFile:
    """One sheet's part, and those that go with it: its tables, notes, drawing, buttons."""

    def __init__(self, replay, name, part):
        self.replay, self.pkg, self.name, self.part = replay, replay.pkg, name, part
        self.root = None  # parsed, once something in it has to follow
        self.cells = None  # Cells, once its own cells have moved
        self.other = {}  # part -> its root, of those parsed
        self.vml = {}  # part -> its text
        self.rels = self.pkg.rels(part)
        self.filter_gone = False
        self.named = {}  # another sheet -> whether something here names it
        self.arrays, self.controls = [], []

    def parts(self):
        """The parts that belong to the sheet, its own included."""
        kinds = {"table", "comments", "threadedComment", "drawing", "vmlDrawing", "ctrlProp", "pivotTable"}
        return {self.part} | {target for _, kind, target in self.rels if kind in kinds}

    def of(self, kind):
        for _, rtype, target in self.rels:
            if rtype == kind and target in self.pkg.names:
                if target not in self.other:
                    self.other[target] = etree.fromstring(self.pkg.read(target))
                yield target, self.other[target]

    def drawings(self):
        for _, rtype, target in self.rels:
            if rtype == "vmlDrawing" and target in self.pkg.names:
                if target not in self.vml:
                    self.vml[target] = self.pkg.read(target).decode("utf-8")
                yield target

    def load(self):
        if self.root is None:
            self.root = root = etree.fromstring(self.pkg.read(self.part))
            data = root.find(q("sheetData"))
            self.arrays = [f for f in data.iter(q("f")) if f.get("t") == "array"]
            self.controls = [el for part in root if part is not data for el in part.iter()
                             if ln(el) in ("controlPr", "objectPr")]  # fmt: skip
        return self.root

    def named_in(self, data):
        """Whether the bytes of a part may name this sheet."""
        name = self.name.replace("'", "''")
        text = name.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        lower = data.lower()
        return any(t.lower().encode() + end in lower for t in {text, name} for end in (b"!", b"'!", b"&apos;!", b'"'))

    def write(self):
        if self.root is not None:
            if self.cells is not None:
                self.cells.write()
            self.replay.put(self.part, self.root)
        for part, root in self.other.items():
            if part in self.pkg.names:
                self.replay.put(part, root)
        for part, text in self.vml.items():
            self.pkg.changed[part] = text.encode("utf-8")

    # --- its own cells move ---
    def shift(self, mover, below):
        """Cells of this sheet were put in or taken out: all in it that is somewhere."""
        root = self.load()
        for el in root:
            if ln(el) not in KNOWN and isinstance(el.tag, str):
                raise VBANotImplemented(f"inserting or deleting cells of {self.name}, whose part has <{ln(el)}>")
        for _, rtype, _ in self.rels:
            if rtype in UNKNOWN_PARTS:
                raise VBANotImplemented(f"inserting or deleting cells of {self.name}, which has a {rtype}")
        if self.cells is None:
            self.cells = Cells(self)
        shapes = [shape for shape in self._shapes(mover) if shape.follows]
        still = [] if mover.down else [shape for shape in self._shapes(Still()) if shape.kind != "twoCell"]
        if self._filter(mover, shapes + still):  # rows it hid are shown again
            for shape in still:
                shape.place()
        self.cells.shift(mover, below)
        self._place(shapes)
        self._view(mover)
        self._merges(mover)
        self._links(mover)
        self._breaks(mover)
        self._looks(mover, below)
        self._tables(mover)
        self._notes(mover)
        self._pivots(mover)

    def _view(self, mover):
        """Frozen panes: rows put in above their edge are frozen too; one of them is left, whatever goes (recorded).
        The selection stays where it is."""
        if not mover.whole:
            return
        attr = "ySplit" if mover.down else "xSplit"
        for pane in self.root.iterfind(f"{q('sheetViews')}/{q('sheetView')}/{q('pane')}"):
            held = int(float(pane.get(attr, 0)))
            if pane.get("state") not in ("frozen", "frozenSplit") or not held:
                continue
            if mover.deleted:
                now = max(1, held - sum(max(0, min(e, held) - s + 1) for s, e in gaps(mover)))
            else:
                now = held + mover.size if mover.lo <= held else held
            if now != held:
                pane.set(attr, str(now))
                r, c = parse_area(pane.get("topLeftCell", "A1"))[:2]
                pane.set("topLeftCell", ref_text((now + 1, c) * 2 if mover.down else (r, now + 1) * 2))

    def _merges(self, mover):
        el = self.root.find(q("mergeCells"))
        if el is None:
            return
        now = merges_after([parse_area(m.get("ref")) for m in el], mover)
        for m in list(el):
            el.remove(m)
        for area in now:
            etree.SubElement(el, q("mergeCell"), ref=ref_text(area))
        el.set("count", str(len(now)))
        if not now:
            self.root.remove(el)

    def _filter(self, mover, shapes):
        """The filter follows as a reference does. The rows it hid are shown again before shapes are placed, where it
        goes or no column of it is filtered any more (recorded). Returns whether any were."""
        self.filter_gone, shown = False, False
        for el in self.root.findall(q("sortState")):
            self._sort(el, mover, None)
        el = self.root.find(q("autoFilter"))
        if el is None:
            return shown
        rect = parse_area(el.get("ref"))
        columns = {int(fc.get("colId")) + 1: fc for fc in el.findall(q("filterColumn"))}
        after = filter_after(rect, columns, mover)
        if columns and (after is None or not after[1]):
            for r, row in self.cells.rows.items():
                if rect[0] < r <= rect[2]:
                    shown |= row.attrib.pop("hidden", None) is not None
        elif after is not None and len(after[1]) < len(columns) and any(shape.kind != "twoCell" for shape in shapes):
            raise VBANotImplemented("saving shapes that keep their size, with one of several filtered columns deleted")
        if after is None:
            self.root.remove(el)
            self.filter_gone = True
            return shown
        now, fields = after
        el.set("ref", ref_text(now))
        for field, fc in columns.items():
            if field in fields:
                fc.set("colId", str(fields[field] - 1))
            else:
                el.remove(fc)
        for state in el.findall(q("sortState")):
            self._sort(state, mover, (now[0] + 1, now[1], now[2], now[3]))
        return shown

    def _sort(self, el, mover, under):
        """How a range was sorted last: gone once a column it was sorted by is (recorded)."""
        rect = under or mover.moved(parse_area(el.get("ref")))
        keys = [(c, mover.moved(parse_area(c.get("ref")))) for c in el.findall(q("sortCondition"))]
        for c, key in keys:
            if key is None:
                el.remove(c)
            else:
                c.set("ref", ref_text(key))
        if rect is None or rect[0] > rect[2] or not any(key for _, key in keys):
            el.getparent().remove(el)
        else:
            el.set("ref", ref_text(rect))

    def _links(self, mover):
        """The cells a link is on move. The place it goes to is a text: it stays (recorded)."""
        links = self.root.find(q("hyperlinks"))
        for el in list(links if links is not None else ()):
            now = mover.moved(parse_area(el.get("ref")))
            if now is None:
                links.remove(el)
            else:
                el.set("ref", ref_text(now))
        if links is not None and not len(links):
            self.root.remove(links)

    def _breaks(self, mover):
        """A page break goes with the row (or column) after it, and is gone with it."""
        el = self.root.find(q("rowBreaks" if mover.down else "colBreaks"))
        if el is None or not mover.whole:
            return
        for brk in list(el):
            line = int(brk.get("id")) + 1
            now = mover.cell(line, 1) if mover.down else mover.cell(1, line)
            line = now and now[0 if mover.down else 1]
            if line is None or line == 1:
                el.remove(brk)
            else:
                brk.set("id", str(line - 1))
        el.set("count", str(len(el)))
        el.set("manualBreakCount", str(sum(brk.get("man") in ("1", "true") for brk in el)))
        if not len(el):
            self.root.remove(el)

    def _looks(self, mover, below):
        """Ranges without a formula that go with the cells' looks: those a password opens, the errors not to mark."""
        for tag, extend in (("protectedRanges", True), ("ignoredErrors", False)):
            held = self.root.find(q(tag))
            for el in list(held if held is not None else ()):
                if ln(el) == "extLst":
                    continue
                now = split(areas_of(el.get("sqref")), (), self, self, mover, below, extend=extend)
                if now:
                    el.set("sqref", sqref(now[()]))
                else:
                    held.remove(el)
            if held is not None and not len(held):
                self.root.remove(held)

    def _tables(self, mover):
        for part, root in list(self.of("table")):
            rect = parse_area(root.get("ref"))
            now = mover.moved(rect)
            if now is None:
                self._drop_table(part)
                continue
            root.set("ref", ref_text(now))
            columns = root.find(q("tableColumns"))
            for i, column in enumerate(list(columns)):
                at = mover.cell(rect[0], rect[1] + i) if not mover.down else True
                if at is None:
                    columns.remove(column)
            columns.set("count", str(len(columns)))
            for el in [*root.findall(q("autoFilter")), *root.findall(q("sortState"))]:
                if ln(el) == "sortState":
                    self._sort(el, mover, None)
                    continue
                el.set("ref", ref_text(mover.moved(parse_area(el.get("ref"))) or now))
                for state in el.findall(q("sortState")):
                    self._sort(state, mover, None)

    def _drop_table(self, part):
        rid = next(rid for rid, _, target in self.rels if target == part)
        parts = self.root.find(q("tableParts"))
        for el in list(parts):
            if el.get(f"{{{R}}}id") == rid:
                parts.remove(el)
        parts.set("count", str(len(parts)))
        if not len(parts):
            self.root.remove(parts)
        self.replay.unlink(self.part, {rid})
        self.rels = [rel for rel in self.rels if rel[0] != rid]
        del self.other[part]

    def _notes(self, mover):
        """Notes go with their cells, the boxes they show in as well: as far from the cell as they were (recorded)."""
        for kind in ("comments", "threadedComment"):
            for _, root in self.of(kind):
                for el in [el for el in root.iter() if ln(el) in ("comment", "threadedComment") and el.get("ref")]:
                    r, c = parse_area(el.get("ref"))[:2]
                    now = mover.cell(r, c)
                    if now is None:
                        el.getparent().remove(el)
                    else:
                        el.set("ref", ref_text(now * 2))

        def moved(match):
            shape = match.group(0)
            row, col = (re.search(rf"(<x:{tag}>\s*)(\d+)", shape) for tag in ("Row", "Column"))
            if 'ObjectType="Note"' not in shape or row is None or col is None:
                return shape
            r, c = int(row.group(2)) + 1, int(col.group(2)) + 1
            now = mover.cell(r, c)
            if now is None:
                return ""
            shape = re.sub(r"(<x:Row>\s*)\d+", rf"\g<1>{now[0] - 1}", shape)
            shape = re.sub(r"(<x:Column>\s*)\d+", rf"\g<1>{now[1] - 1}", shape)
            anchor = re.search(r"<x:Anchor>([^<]*)</x:Anchor>", shape)
            if anchor:
                n = [int(x) for x in anchor.group(1).split(",")]
                for i, by in ((0, now[1] - c), (4, now[1] - c), (2, now[0] - r), (6, now[0] - r)):
                    n[i] = max(0, n[i] + by)
                shape = shape.replace(anchor.group(0), f"<x:Anchor>\r\n    {', '.join(map(str, n))}</x:Anchor>")
            return shape

        for part in list(self.drawings()):
            self.vml[part] = re.sub(VML_SHAPE + r"\s*", moved, self.vml[part], flags=re.S)

    def _pivots(self, mover):
        for _, root in self.of("pivotTable"):
            el = root.find(q("location"))
            r1, c1, r2, c2 = rect = parse_area(el.get("ref"))
            now = mover.moved(rect)
            if now is None or (now[2] - now[0], now[3] - now[1]) != (r2 - r1, c2 - c1):
                raise VBANotImplemented(f"inserting or deleting cells of {self.name} within a pivot table")
            corners = [mover.cell(r, c) for r in (r1, r2) for c in (c1, c2)]
            if corners != [(r, c) for r in (now[0], now[2]) for c in (now[1], now[3])]:
                raise VBANotImplemented(f"inserting or deleting cells of {self.name} across a pivot table")
            el.set("ref", ref_text(now))

    # --- shapes ---
    def _shapes(self, mover):
        """All that lies over the cells, notes aside. A button is up to three of them, with one number: in the drawing,
        in the sheet's own part, and in the older drawing."""
        sizes = self.cells.sizes(mover.down)
        for part, root in self.of("drawing"):
            for el in root.iter():
                if ln(el) in ("twoCellAnchor", "oneCellAnchor"):
                    kind = "oneCell" if ln(el) == "oneCellAnchor" else el.get("editAs", "twoCell")
                    old = next((x.get("spid") for x in el.iter() if ln(x) == "compatExt"), None)
                    yield Shape(ElementAnchor(el, part), kind, sizes, mover, old and old.rpartition("_s")[2])
        for el in self.root.iter():
            if ln(el) == "anchor":
                moves, resizes = (el.get(a) in ("1", "true") for a in ("moveWithCells", "sizeWithCells"))
                kind = "twoCell" if moves and resizes else "oneCell" if moves else "absolute"
                yield Shape(ElementAnchor(el, None), kind, sizes, mover, el.getparent().getparent().get("shapeId"))
        for part in self.drawings():
            for i, shape in enumerate(re.findall(VML_SHAPE, self.vml[part], re.S)):
                if 'ObjectType="Note"' in shape or "<x:Anchor>" not in shape:
                    continue
                stays = [
                    re.search(rf"<x:{tag}\s*/>|<x:{tag}>\s*(?!F)", shape) for tag in ("MoveWithCells", "SizeWithCells")
                ]
                kind = "absolute" if stays[0] else "oneCell" if stays[1] else "twoCell"
                number = re.search(r'(?:id|o:spid)="_x0000_s(\d+)"', shape)
                yield Shape(VmlAnchor(self, part, i), kind, sizes, mover, number.group(1) if number else "?")

    def _place(self, shapes):
        gone = {shape.number for shape in shapes if shape.gone and shape.number}
        lost = [shape for shape in shapes if shape.gone or shape.number in gone]
        for shape in shapes:
            if shape not in lost:
                shape.place()
        for shape in reversed(lost):  # those of the older drawing are known by their place in it: the last one first
            anchor = shape.anchor
            if isinstance(anchor, VmlAnchor):
                self.vml[anchor.part] = anchor.without()
            elif anchor.part is None:
                self._drop_control(anchor.el.getparent().getparent())
            else:
                root = self.other[anchor.part]
                rids = _rids(anchor.el)
                _take_out(anchor.el)
                self.replay.unlink(anchor.part, rids - _rids(root))

    def _drop_control(self, el):
        if ln(el) != "control":
            raise VBANotImplemented("saving after the cells under an embedded object were deleted")
        rid, holder = el.get(f"{{{R}}}id"), _outer(el).getparent()
        _take_out(el)
        if not len(holder):
            _take_out(holder)
        self.controls = [c for c in self.controls if c.getparent() is not el]
        self.replay.unlink(self.part, {rid})
        self.rels = [rel for rel in self.rels if rel[0] != rid]

    # --- the cells of any sheet move ---
    def follow(self, sheet, mover, below):
        """What this sheet's part says of the cells of `sheet`: rules, array formulas, linked buttons and shapes."""
        if self is not sheet and not self._names(sheet):
            return
        root = self.load()
        text = self.replay.text
        Formats(self, sheet, mover, below).run()
        for el in list(root.iterfind(f"{q('dataValidations')}/{q('dataValidation')}")):
            self._rule(el, el, el.findall(q("formula1")) + el.findall(q("formula2")), sheet, mover, below)
        held = root.find(q("dataValidations"))
        if held is not None:
            held.set("count", str(len(held)))
            if not len(held):
                root.remove(held)
        self._extensions(sheet, mover, below)
        for f in self.arrays:
            if f.text:
                f.text = text(f.text, self, sheet, mover)
        for holder in [root, *(el for kind in ("ctrlProp", "drawing") for _, el in self.of(kind))]:
            for el in holder.iter() if holder is not root else self.controls:
                for name in LINKS & set(map(str, el.attrib)):
                    el.set(name, text(el.get(name), self, sheet, mover))
        for part in list(self.drawings()):
            self.vml[part] = re.sub(
                r"(<x:Fmla(?:Link|Range|Group|Txbx)>\s*)([^<]*?)(\s*<)",
                lambda m: m.group(1) + text(m.group(2), self, sheet, mover) + m.group(3),
                self.vml[part],
            )

    # --- a table of any sheet has other rows ---
    def stretch(self, sheet, mover):
        """A table of `sheet` has other rows of data, and no cell moved (tables.Stretched): the rules for its cells, and
        what here reads them. Its own part is written last (tableparts.py)."""
        if self is not sheet and not self._names(sheet):
            return
        root, text = self.load(), self.replay.text
        for el, at in rule_blocks(root):
            whole = [f for rule in el if rule.get("type") in AT_ONCE for f in rule if ln(f) in ("formula", "f")]
            ends = [f for x in el.iter() if ln(x) == "cfvo" for f in [x.find(f"{{{XM}}}f")] if f is not None]
            ends = [f.text for f in whole + ends] + [x.get("val") for x in el.iter() if ln(x) == "cfvo"]
            if any(end and text(end, self, sheet, mover) != end for end in ends):
                raise VBANotImplemented("saving a scale or a data bar that reads rows of a table which has others now")
            formulas = [f for rule in el if rule.get("type") not in AT_ONCE for f in rule if ln(f) in ("formula", "f")]
            self._stretch_rule(el if at is None else at, formulas, sheet, mover, "format")
        for el, at, formulas in self._validations():
            plain = len(formulas) == 1 and len(_pieces(formulas[0].text or "")) == 1 and "!" not in formulas[0].text
            kind = "list" if plain and self is sheet and el.get("type") == "list" else "check"
            if kind == "check" and el.get("type") == "list" and len(_pieces(formulas[0].text or "")) > 1:
                if any(text(f.text, self, sheet, mover) != f.text for f in formulas if f.text):
                    raise VBANotImplemented(f"saving a list to pick from, ={formulas[0].text}, of a table's rows")
            self._stretch_rule(at, formulas, sheet, mover, kind)
        for f in self.arrays:
            if f.text:
                f.text = text(f.text, self, sheet, mover)
        links = [el.get(name) for el in self.controls for name in LINKS & set(map(str, el.attrib))]
        for kind in ("ctrlProp", "drawing"):
            links += [
                el.get(n) for _, part in self.of(kind) for el in part.iter() for n in LINKS & set(map(str, el.attrib))
            ]
        for part in self.drawings():
            links += re.findall(r"<x:Fmla(?:Link|Range|Group|Txbx)>\s*([^<]*?)\s*<", self.vml[part])
        later = root.find(q("extLst"))
        links += [f.text for f in later.iter(f"{{{XM}}}f") if ln(f.getparent()) in ("sparkline", "sparklineGroup")] \
            if later is not None else []  # fmt: skip
        for link in links:
            if text(link, self, sheet, mover) != link:
                raise VBANotImplemented(f"saving a control, a shape or a sparkline that reads {link}, rows of a table")
        if self is sheet and mover.rows == "used":
            self._row_used(mover)

    def _stretch_rule(self, holder, formulas, sheet, mover, kind):
        """A rule's cells and formulas. holder: the element that names the cells, by its attribute or its own text."""
        by_text = ln(holder) == "sqref"
        before = areas_of(holder.text if by_text else holder.get("sqref"))
        after = [mover.moved(area) for area in before] if self is sheet else before
        was = min(a[0] for a in before), min(a[1] for a in before)
        for f in formulas:
            if f.text:
                f.text = stretched_rule(f.text, was, after, self, sheet, mover, self.replay.find, kind)
        if after != before:
            if by_text:
                holder.text = sqref(after)
            else:
                holder.set("sqref", sqref(after))

    def _validations(self):
        """Its validations: (the element, the one that names its cells, the formulas)."""
        for el in self.root.iterfind(f"{q('dataValidations')}/{q('dataValidation')}"):
            yield el, el, el.findall(q("formula1")) + el.findall(q("formula2"))
        for el in self.root.iterfind(f"{q('extLst')}/{q('ext')}/{{{X14}}}dataValidations/{{{X14}}}dataValidation"):
            yield el, el.find(f"{{{XM}}}sqref"), [f for x in el if ln(x) in ("formula1", "formula2") for f in x]

    def _row_used(self, mover):
        """The blank row of an emptied table became a row: cells a password opens there are none now, or start one row
        down (recorded)."""
        held = self.root.find(q("protectedRanges"))
        for el in list(held if held is not None else ()):
            areas = [
                None
                if a[0] == a[2] == mover.first and mover.moved((*a[:2], a[2] + 1, a[3]))[0] != a[0]
                else mover.moved(a)
                for a in areas_of(el.get("sqref"))
            ]
            if None in areas and len(areas) == 1:
                held.remove(el)
            else:
                el.set("sqref", sqref([a for a in areas if a is not None]))
        if held is not None and not len(held):
            self.root.remove(held)
        links = self.root.find(q("hyperlinks"))
        cells = [parse_area(el.get("ref")) for el in (links if links is not None else ())]
        for _, root in self.of("comments"):
            cells += [parse_area(el.get("ref")) for el in root.iter(q("comment"))]
        if any(a[0] <= mover.first <= a[2] and a[1] <= mover.c2 and mover.c1 <= a[3] for a in cells):
            raise VBANotImplemented("saving a note or a link in the first row of a table whose rows were all deleted")

    def _names(self, sheet):
        """Whether anything here but a plain formula names the sheet."""
        if sheet not in self.named:
            self.named[sheet] = self._find_name(sheet)
        return self.named[sheet]

    def _find_name(self, sheet):
        for part in self.parts():
            if part in self.pkg.names:
                data = self.pkg.read(part)
                if part == self.part and b't="array"' not in data:
                    data = re.sub(rb"<sheetData.*</sheetData>", b"", data, flags=re.S)
                if sheet.named_in(data):
                    return True
        return False

    def _rule(self, el, holder, formulas, sheet, mover, below):
        """A validation: its cells and its formulas. holder: the element that names the cells, by its attribute or its
        own text."""
        by_text = ln(holder) == "sqref"
        areas = areas_of(holder.text if by_text else holder.get("sqref"))
        if any(f.text is None for f in formulas):
            raise VBANotImplemented("saving cells moved under a validation with an empty formula")
        after = split(areas, [f.text for f in formulas], self, sheet, mover, below, self.replay.find, keeps=True)
        for key, rects in after.items():
            new = copy.deepcopy(el)
            for name in [a for a in new.attrib if a.endswith("}uid")] if len(after) > 1 else ():
                del new.attrib[name]
            top = min(r[0] for r in rects), min(r[1] for r in rects)
            texts = [f for f in new.iter() if ln(f) in ("formula1", "formula2")]
            for f, k in zip(texts, key, strict=True):
                inner = f.find(f"{{{XM}}}f")
                (f if inner is None else inner).text = text_at(k, *top)
            if by_text:
                next(x for x in new if ln(x) == "sqref").text = sqref(rects)
            else:
                new.set("sqref", sqref(rects))
            el.addprevious(new)
        el.getparent().remove(el)

    def _extensions(self, sheet, mover, below):
        """What later versions of Excel keep apart: rules that read other sheets, sparklines."""
        held = self.root.find(q("extLst"))
        for ext in list(held if held is not None else ()):
            for box in list(ext):
                kind = ln(box)
                if kind == "dataValidations":
                    for el in list(box):
                        formulas = [f for x in el if ln(x) in ("formula1", "formula2") for f in x]
                        self._rule(el, el.find(f"{{{XM}}}sqref"), formulas, sheet, mover, below)
                    box.set("count", str(len(box)))
                elif kind == "sparklineGroups":
                    self._sparklines(box, sheet, mover, below)
                elif kind != "conditionalFormattings":  # those are Formats'
                    self._unknown(box, sheet)
                if not len(box) and not box.attrib.get("ref"):
                    if kind in ("dataValidations", "sparklineGroups", "conditionalFormattings"):
                        ext.remove(box)
            if not len(ext):
                held.remove(ext)
        if held is not None and not len(held):
            self.root.remove(held)

    def _unknown(self, box, sheet):
        for el in box.iter():
            cells = ln(el) in ("sqref", "f", "ref") or {"ref", "sqref"} & set(el.attrib)
            if cells and (self is sheet or sheet.named_in(etree.tostring(el))):
                raise VBANotImplemented(f"saving cells moved in a sheet whose part has <{ln(box)}>")

    def _sparklines(self, box, sheet, mover, below):
        """A small chart in a cell goes with it, and reads its cells where they are. A cell put in that looks as one
        with a sparkline is given one too, of the cells beside it (recorded)."""
        text, moves = self.replay.text, self is sheet
        for group in list(box):
            for f in group.findall(f"{{{XM}}}f"):  # its dates
                f.text = text(f.text, self, sheet, mover)
            lines = group.find(f"{{{X14}}}sparklines")
            for el in list(lines):
                f, at = el.find(f"{{{XM}}}f"), el.find(f"{{{XM}}}sqref")
                r, c = parse_area(at.text)[:2]
                now = mover.cell(r, c) if moves else (r, c)
                after = text(f.text, self, sheet, mover) if f is not None else None
                if now is not None:
                    at.text = ref_text(now * 2)
                    if after is not None and "#REF!" in after:
                        el.remove(f)
                    elif after is not None:
                        f.text = after
                if moves and not mover.deleted and now is not None:
                    line, other = (r, c) if mover.down else (c, r)
                    if line == (mover.lo if below else mover.lo - 1) and mover.first <= other <= mover.last:
                        for k in range(mover.hi, mover.lo - 1, -1):
                            new, cell = copy.deepcopy(el), (k, c) if mover.down else (r, k)
                            new.find(f"{{{XM}}}sqref").text = ref_text(cell * 2)
                            if (g := new.find(f"{{{XM}}}f")) is not None:
                                g.text = shift_formula(g.text, cell[0] - now[0], cell[1] - now[1])
                            el.addnext(new)
                if now is None:
                    lines.remove(el)
            if not len(lines):
                box.remove(group)


# ---------------------------------------------------------------------------
# Rows and cells
# ---------------------------------------------------------------------------


def default_width(root, book):
    """The width, as the file writes widths, of a column the sheet gives no width of its own: the sheet's default if
    the file says it, else the one Excel for Windows works out from the base width and the widest digit of Calibri 11
    (seven pixels), in whole steps of eight pixels. A workbook with another font may show it a little otherwise."""
    pr = root.find(q("sheetFormatPr"))
    if pr is not None and pr.get("defaultColWidth"):
        return pr.get("defaultColWidth")
    if book.app is not None:
        book.app.note("COLUMN-WIDTH-DEFAULT")
    base = int(pr.get("baseColWidth", 8)) if pr is not None else 8
    pixels = -(-(base * 7 + 5) // 8) * 8
    return repr(math.trunc(pixels / 7 * 256) / 256)


class Cells:
    """A sheet's rows, cells and columns by number, while its cells move. They are numbered again when it is written."""

    def __init__(self, sheet):
        self.sheet, self.root = sheet, sheet.root
        data = self.root.find(q("sheetData"))
        self.rows, self.cells = {}, {}  # row -> its element, emptied; row -> {column: cell element}
        masters = {}
        for row in data:
            r = int(row.get("r"))
            self.rows[r], self.cells[r] = row, {}
            for c in list(row):
                if ln(c) == "c":
                    self.cells[r][parse_area(c.get("r"))[1]] = c
                    self._plain(c, r, masters)
                    row.remove(c)
            data.remove(row)
        self.cols = []  # [(first, last, element)]
        cols = self.root.find(q("cols"))
        for col in cols if cols is not None else ():
            self.cols.append((int(col.get("min")), int(col.get("max")), col))

    def _plain(self, c, r, masters):
        """A shared formula is written out: the cells that share it no longer stand as they did."""
        f = c.find(q("f"))
        if f is None:
            return
        if f.get("t") == "dataTable":
            raise VBANotImplemented(f"inserting or deleting cells of {self.sheet.name}, which has a data table")
        if f.get("t") == "shared":
            col = parse_area(c.get("r"))[1]
            si, text = f.get("si"), f.text
            if text:
                masters[si] = r, col, text
            elif si in masters:
                mr, mc, mt = masters[si]
                f.text = shift_formula(mt, r - mr, col - mc)
            for attr in ("t", "si", "ref"):
                f.attrib.pop(attr, None)

    # --- looks ---
    def _row_style(self, r):
        row = self.rows.get(r)
        return row.get("s", "0") if row is not None and row.get("customFormat") in ("1", "true") else None

    def _col_style(self, c):
        return next((el.get("style", "0") for a, b, el in self.cols if a <= c <= b), "0")

    def _inherited(self, r, c):
        return self._row_style(r) or self._col_style(c)

    def _style(self, r, c):
        el = self.cells.get(r, {}).get(c)
        return el.get("s", "0") if el is not None else self._inherited(r, c)

    def _blank(self, r, c, style):
        """An empty cell, where it does not look as its row or column does."""
        if style != self._inherited(r, c):
            row = self.cells.setdefault(r, {})
            row[c] = etree.Element(q("c"), s=style) if style != "0" else etree.Element(q("c"))
            if r not in self.rows:
                self.rows[r] = etree.Element(q("row"))

    # --- moving ---
    def shift(self, mover, below):
        if not mover.whole:
            self._band(mover, below)
        elif mover.down:
            self._rows(mover, below)
        else:
            self._columns(mover, below)
        for f in self.sheet.arrays:
            now = mover.moved(parse_area(f.get("ref"))) if f.get("ref") else None
            if now:
                f.set("ref", ref_text(now))

    def _between(self, mover, below):
        """The lines new cells stand between: (the one they look as, the other), None past the sheet's edge."""
        source = _source(mover, below)
        other = (mover.lo - 1 or None) if below else mover.lo
        return source, other

    def _rows(self, mover, below):
        if hasattr(mover, "runs"):  # rows deleted one after another
            for name in ("rows", "cells"):
                held = getattr(self, name)
                setattr(self, name, {at[0]: v for r, v in held.items() if (at := mover.cell(r, 1)) is not None})
            return
        source, other = self._between(mover, below)
        look, whole, looks = None, None, {}
        if not mover.deleted and source is not None:
            joint = self.sheet.replay.looks.joint
            look, whole = self.rows.get(source), self._row_style(source)
            columns = {*self.cells.get(source, ()), *self.cells.get(other, ())} | self._columns_between(source, other)
            looks = {c: joint(self._style(source, c), other and self._style(other, c)) for c in columns}
            whole = whole and joint(whole, other and self._row_style(other))
        _shift_keys(self.rows, mover)
        _shift_keys(self.cells, mover)
        for r in range(mover.lo, mover.hi + 1) if not mover.deleted else ():
            row = etree.Element(q("row"))
            for name, value in look.attrib.items() if look is not None else ():
                if name not in ("r", "spans", "hidden", "collapsed", "thickTop", "thickBot"):
                    row.set(name, value)  # its height and outline level too, but it is not hidden
            if whole is not None:
                row.set("s", whole)
            if set(row.attrib) - {a for a in row.attrib if a.endswith("}dyDescent")}:
                self.rows[r] = row
            for c, style in looks.items():
                self._blank(r, c, style)
        if mover.deleted and mover.size == MAX_ROW:  # the whole sheet: its columns keep their formats alone (recorded)
            self.cols = [(first, last, self._plain_width(el)) for first, last, el in self.cols if el.get("style")]

    def _plain_width(self, el):
        """A formatted column, at the width the sheet's columns have unless told otherwise, and shown."""
        width = default_width(self.root, self.sheet.replay.book)
        return etree.Element(q("col"), width=width, style=el.get("style"))

    def _columns_between(self, source, other):
        """The columns formatted whole in which a row put in there does not look as its row or its column does."""
        mine, theirs, joint = self._row_style(source), self._row_style(other), self.sheet.replay.looks.joint
        whole, out = mine and joint(mine, other and theirs), set()
        for first, last, el in self.cols if mine != theirs else ():
            style = el.get("style", "0")
            if style != "0" and joint(mine or style, other and (theirs or style)) != (whole or style):
                if last - first > 1000:
                    raise VBANotImplemented("saving a row put in between bordered rows and columns formatted whole")
                out.update(range(first, last + 1))
        return out

    def _columns(self, mover, below):
        source, other = self._between(mover, below)
        looks, whole = {}, None
        if not mover.deleted and source is not None:
            joint = self.sheet.replay.looks.joint
            whole = joint(self._col_style(source), other and self._col_style(other))
            rows = [r for r, row in self.cells.items() if source in row or other in row]
            looks = {r: joint(self._style(r, source), other and self._style(r, other)) for r in rows}
        for row in self.cells.values():
            _shift_keys(row, mover)
        out, lo, hi, size = [], mover.lo, mover.hi, mover.size
        for first, last, el in self.cols:
            if first < lo:
                out.append((first, min(last, lo - 1), el))
            if mover.deleted:
                if last > hi:
                    out.append((max(first, hi + 1) - size, last - size, copy.deepcopy(el)))
            elif last >= lo and max(first, lo) + size <= MAX_COL:
                out.append((max(first, lo) + size, min(last + size, MAX_COL), copy.deepcopy(el)))
            if not mover.deleted and source is not None and first <= source <= last:
                new = copy.deepcopy(el)
                for name in ("hidden", "collapsed"):
                    new.attrib.pop(name, None)
                if new.get("style"):
                    new.set("style", whole)
                if float(new.get("width", 1)) == 0:  # beside one hidden with no width of its own (recorded)
                    new = self._plain_width(new) if new.get("style") else None
                if new is not None:
                    out.append((lo, hi, new))
        self.cols = sorted(out, key=lambda col: col[0])
        for r, style in looks.items():
            for c in range(lo, hi + 1):
                self._blank(r, c, style)

    def _band(self, mover, below):
        down = mover.down

        def at(line, other):
            return (line, other) if down else (other, line)

        held = {}
        for r, row in self.cells.items():
            if r >= mover.lo if down else mover.first <= r <= mover.last:
                for c, el in row.items():
                    if mover.first <= c <= mover.last if down else c >= mover.lo:
                        held[(r, c) if down else (c, r)] = el
        if down:
            formatted = [r for r in self.rows if self._row_style(r) is not None]
        else:
            formatted = {c for a, b, el in self.cols if el.get("style", "0") != "0"
                         for c in ([*range(a, min(b, a + mover.size) + 1), *range(max(a, b - mover.size), b + 1)]
                                   if b - a > 2 * mover.size else range(a, b + 1))}  # fmt: skip
        after = band_after(
            mover,
            _source(mover, below),
            held,
            formatted,
            lambda line, other: self._style(*at(line, other)),
            self._col_style if down else lambda r: self._row_style(r) or "0",
        )
        if not mover.deleted:
            other = self._between(mover, below)[1]
            for o in range(mover.first, mover.last + 1):
                beside = other and self._style(*at(other, o))
                style = self.sheet.replay.looks.joint(after[(mover.lo, o)][1], beside)
                after |= {(line, o): (None, style) for line in range(mover.lo, mover.hi + 1)}
        for line, other in held:
            r, c = at(line, other)
            del self.cells[r][c]
        for (line, other), (el, style) in after.items():
            r, c = at(line, other)
            if el is None:
                self._blank(r, c, style)
            else:
                self.cells.setdefault(r, {})[c] = el
                if r not in self.rows:
                    self.rows[r] = etree.Element(q("row"))

    # --- sizes ---
    def sizes(self, down):
        return Sizes(self, down)

    def write(self):
        data = self.root.find(q("sheetData"))
        for row in list(data):  # of a write before this one
            data.remove(row)
        used = []
        for r in sorted(self.rows):
            row, cells = self.rows[r], self.cells.get(r) or {}
            row.set("r", str(r))
            row.attrib.pop("spans", None)
            for c in row.findall(q("c")):
                row.remove(c)
            for i, c in enumerate(sorted(cells)):
                cells[c].set("r", f"{col_letters(c)}{r}")
                row.insert(i, cells[c])
            if cells:
                used.append((r, min(cells), max(cells)))
            data.append(row)
        dim = self.root.find(q("dimension"))
        if dim is not None:
            rect = (used[0][0], min(u[1] for u in used), used[-1][0], max(u[2] for u in used)) if used else (1,) * 4
            dim.set("ref", ref_text(rect))
        cols = self.root.find(q("cols"))
        if cols is not None:
            for el in list(cols):
                cols.remove(el)
            for first, last, el in self.cols:
                el = el if el.getparent() is None else copy.deepcopy(el)
                el.set("min", str(first))
                el.set("max", str(last))
                cols.append(el)
            if not self.cols:
                self.root.remove(cols)


class Sizes:
    """The heights of a sheet's rows, or the widths of its columns, as drawings measure them (12,700 to a point)."""

    def __init__(self, cells, down):
        self.cells, self.down = cells, down
        app = cells.sheet.pkg
        mac = "docProps/app.xml" in app.names and b"Macintosh" in app.read("docProps/app.xml")
        self.pixel, self.digit = (12700, 6) if mac else (9525, 7)  # of Calibri 11, on the screen it was saved from
        pr = cells.root.find(q("sheetFormatPr"))
        pr = pr if pr is not None else {}
        if down:
            self.default = 0 if pr.get("zeroHeight") in ("1", "true") else self._height(pr.get("defaultRowHeight", 15))
        elif pr.get("defaultColWidth"):
            self.default = self._width(pr.get("defaultColWidth"))
        else:
            pixels = int(pr.get("baseColWidth", 8)) * self.digit + 5
            self.default = (pixels if mac else -(-pixels // 8) * 8) * self.pixel

    def _height(self, points):
        return round(float(points) * 12700)

    def _width(self, characters):
        return math.trunc((256 * float(characters) + 128 // self.digit) / 256 * self.digit) * self.pixel

    def __call__(self, n):
        """The size of the line numbered n."""
        if self.down:
            row = self.cells.rows.get(n)
            if row is None:
                return self.default
            return (
                0
                if row.get("hidden") in ("1", "true")
                else self._height(row.get("ht"))
                if row.get("ht")
                else self.default
            )
        for first, last, el in self.cells.cols:
            if first <= n <= last:
                hidden = el.get("hidden") in ("1", "true")
                return 0 if hidden else self._width(el.get("width")) if el.get("width") else self.default
        return self.default


class Looks:
    """The workbook's cell styles, for what cells put in look as: as the cell before them (or after), but with those of
    its borders only that the cell on their other side has as well (recorded)."""

    def __init__(self, replay):
        self.replay, self.held, self.formats, self.borders = replay, {}, None, None
        if "xl/styles.xml" in replay.pkg.names:
            self.root = etree.fromstring(replay.pkg.read("xl/styles.xml"))
            self.formats, self.borders = (self.root.find(q(tag)) for tag in ("cellXfs", "borders"))

    def _border(self, style):
        return self.borders[int(self.formats[int(style)].get("borderId", 0))]

    def joint(self, style, other):
        """The style, by number, of a cell that looks as one of `style` and stands beside one of `other` (None: the
        sheet's edge)."""
        if style == other or self.formats is None or self.borders is None:
            return style
        if (style, other) not in self.held:
            self.held[(style, other)] = self._joint(style, other)
        return self.held[(style, other)]

    def _joint(self, style, other):
        mine = self._border(style)
        theirs = {ln(side): _alike(side) for side in self._border(other)} if other is not None else {}
        new = copy.deepcopy(mine)
        for side in new:
            if side.get("style") and theirs.get(ln(side)) != _alike(side):
                for name in ("diagonalUp", "diagonalDown") if ln(side) == "diagonal" else ():
                    new.attrib.pop(name, None)
                side.attrib.clear()
                for el in list(side):
                    side.remove(el)
        if _alike(new) == _alike(mine):
            return style
        at = self._add(self.borders, new)
        xf = copy.deepcopy(self.formats[int(style)])
        xf.set("borderId", str(at))
        return str(self._add(self.formats, xf))

    def _add(self, held, new):
        alike = _alike(new)
        at = next((i for i, el in enumerate(held) if _alike(el) == alike), None)
        if at is None:
            at = len(held)
            held.append(new)
            held.set("count", str(len(held)))
            self.replay.put("xl/styles.xml", self.root)
        return at


def _alike(el):
    """What an element says, however it is written."""
    return ln(el), tuple(sorted(el.attrib.items())), tuple(_alike(x) for x in el)


# ---------------------------------------------------------------------------
# Shapes, pictures, charts, buttons
# ---------------------------------------------------------------------------


def _outer(el):
    """The element, or the choice between versions of Excel it stands in alone."""
    while ln(el.getparent()) in ("Choice", "Fallback") and len(el.getparent()) == 1:
        el = el.getparent().getparent()
    return el


def _take_out(el):
    el = _outer(el)
    el.getparent().remove(el)


def _rids(el):
    """The other parts it names: a picture, a chart."""
    return {value for x in el.iter() for name, value in x.attrib.items() if name.startswith(f"{{{R}}}")}


class Still:
    """A change in which no row moves: for shapes above rows that are only shown again."""

    down, whole, deleted, first, last = True, True, False, 1, MAX_COL

    @staticmethod
    def cell(r, c):
        return r, c


class ElementAnchor:
    """Where a shape starts and ends: for each, (rows before it, how far into the next), and the same for columns."""

    unit = 1

    def __init__(self, el, part):
        self.el, self.part = el, part  # part: the drawing it is in, None for the sheet's own part
        self.ends = []
        for name in ("from", "to"):
            end = next((x for x in el if ln(x) == name), None)
            if end is not None:
                self.ends.append({ln(x): x for x in end})

    def read(self, down):
        line, off = ("row", "rowOff") if down else ("col", "colOff")
        return [(int(end[line].text), int(end[off].text)) for end in self.ends]

    def write(self, down, ends):
        line, off = ("row", "rowOff") if down else ("col", "colOff")
        for end, (n, by) in zip(self.ends, ends, strict=True):
            end[line].text, end[off].text = str(n), str(by)


class VmlAnchor:
    """The same of the older drawing Excel keeps for a button, in pixels."""

    def __init__(self, sheet, part, index):
        self.sheet, self.part, self.index = sheet, part, index

    def _shape(self):
        shape = list(re.finditer(VML_SHAPE, self.sheet.vml[self.part], re.S))[self.index]
        return shape, re.search(r"<x:Anchor>([^<]*)</x:Anchor>", shape.group(0))

    def read(self, down):
        n, at = [int(x) for x in self._shape()[1].group(1).split(",")], 2 if down else 0
        return [(n[i], n[i + 1] * self.unit) for i in (at, at + 4)]

    def write(self, down, ends):
        shape, anchor = self._shape()
        n, at = [int(x) for x in anchor.group(1).split(",")], 2 if down else 0
        for i, (line, off) in zip((at, at + 4), ends, strict=True):
            n[i], n[i + 1] = line, round(off / self.unit)
        text = self.sheet.vml[self.part]
        a, b = shape.start() + anchor.start(1), shape.start() + anchor.end(1)
        self.sheet.vml[self.part] = text[:a] + "\r\n    " + ", ".join(map(str, n)) + text[b:]

    @property
    def unit(self):
        return self.sheet.cells.sizes(True).pixel

    def without(self):
        shape, text = self._shape()[0], self.sheet.vml[self.part]
        return text[: shape.start()] + text[shape.end() :].lstrip()


class Shape:
    """A shape on a sheet whose rows or columns move. Its corners go with the cells under them, and it is gone if all of
    them are; one set to move but not to change size, or to stay where it is, is measured before and placed after.

    Where only some cells of the rows or columns move (all recorded): up or down, a shape goes with them if both its
    sides are above cells that move, or its left one if it keeps its size; to the side, if its top is on their rows, a
    button if its bottom is too."""

    def __init__(self, anchor, kind, sizes, mover, number=None):
        self.anchor, self.kind, self.sizes, self.mover, self.number = anchor, kind, sizes, mover, number
        self.before = anchor.read(mover.down)
        ends = self._lines(self.before)
        inside = [mover.first <= line <= mover.last for line in self._lines(anchor.read(not mover.down))]
        lost = kind == "twoCell" and any(s <= ends[0] and ends[-1] <= e for s, e in gaps(mover))
        both = number is not None or (kind == "twoCell" and mover.down)
        self.follows = mover.whole or (kind != "absolute" and (all(inside) if both or lost else inside[0]))
        self.gone = self.follows and lost
        if len(self.before) == 2 and kind != "twoCell":
            (a, off), (b, end) = self.before
            self.length = sum(sizes(n + 1) for n in range(a, b)) - min(off, sizes(a + 1)) + min(end, sizes(b + 1))
            self.start = sum(sizes(n + 1) for n in range(a)) + min(off, sizes(a + 1)) if kind == "absolute" else 0

    @staticmethod
    def _lines(ends):
        """The first and last rows (or columns) it is over, by number."""
        return [line + (off > 0 or i == 0 or line == ends[0][0]) for i, (line, off) in enumerate(ends)]

    def place(self):
        ends = self.before
        if self.kind == "absolute" and len(ends) == 2:
            start = self._on((0, 0), self.start)
            ends = [start, self._on(start, self.length)]
        else:
            ends = [self._corner(*ends[0])]
            if len(self.before) == 2:
                line, off = self.before[1]
                if self.kind == "oneCell":
                    ends.append(self._on(ends[0], self.length))
                elif off or line == self.before[0][0]:
                    ends.append(self._corner(line, off))
                else:  # it ends where the line before does
                    line, off = self._corner(line - 1, 1)
                    ends.append((line + off, 0))
        if ends != self.before:
            self.anchor.write(self.mover.down, ends)

    def _corner(self, line, off):
        mover = self.mover
        cell = mover.cell(line + 1, mover.first) if mover.down else mover.cell(mover.first, line + 1)
        if cell is not None:
            return cell[0 if mover.down else 1] - 1, off
        if not mover.deleted:
            return (MAX_ROW if mover.down else MAX_COL) - 1, off
        first = next(s for s, e in gaps(mover) if s <= line + 1 <= e)
        return first - 1 - sum(e - s + 1 for s, e in gaps(mover) if e < first), 0

    def _on(self, start, length):
        """The place so far on from another."""
        line, left = start[0], min(start[1], self.sizes(start[0] + 1)) + length
        while (
            left > 0 and left >= (size := self.sizes(line + 1)) and line < (MAX_ROW if self.mover.down else MAX_COL) - 1
        ):
            left -= size
            line += 1
        return line, left


# ---------------------------------------------------------------------------
# Conditional formats
# ---------------------------------------------------------------------------


def rule_blocks(root):
    """A sheet's conditional formats: [(the element, the one whose text names its cells, None where it does)]."""
    later = f"{q('extLst')}/{q('ext')}/{{{X14}}}conditionalFormattings/{{{X14}}}conditionalFormatting"
    return [(el, None) for el in root.findall(q("conditionalFormatting"))] + [
        (el, el.find(f"{{{XM}}}sqref")) for el in root.findall(later)
    ]


class Formats:
    """A sheet's conditional formats after cells moved. Where two that Excel puts elsewhere in their order color the same
    cells and it is not known which it would let win, the save stops."""

    def __init__(self, sheet, moved, mover, below):
        self.sheet, self.moved, self.mover, self.below = sheet, moved, mover, below
        self.blocks = rule_blocks(sheet.root)

    def run(self):
        placed = {
            True: [],
            False: [],
            None: [],
        }  # whether they keep their place, None where that is not known: [(cells,
        # rule, (the first column of its block's cells, the block, the piece of it))]
        for i, (el, at) in enumerate(self.blocks):
            before = areas_of(at.text if at is not None else el.get("sqref"))
            rules = [rule for rule in el if ln(rule) == "cfRule"]
            for rule in rules:
                el.remove(rule)
            for piece, (rects, new, same) in enumerate(self._after(before, rules)):
                block = copy.deepcopy(el)
                if at is None:
                    block.set("sqref", sqref(rects))
                else:
                    block.find(f"{{{XM}}}sqref").text = sqref(rects)
                for n, rule in enumerate(new):
                    block.insert(n, rule)
                    if rule.get("priority"):
                        placed[same].append((rects, rule, (min(r[1] for r in before), i, piece)))
                el.addprevious(block)
            el.getparent().remove(el)
        self._in_order(placed[True], placed[False], placed[None])

    def _after(self, before, rules):
        """What becomes of the rules for the cells `before`, which stay together (recorded): [(cells, rules, whether
        they keep their place in the order)]. One that looks at all of its cells at once (a scale, the top ten,
        duplicates) splits only with another."""
        sheet, mover, find = self.sheet, self.mover, self.sheet.replay.find
        at_once = any(rule.get("type") in AT_ONCE for rule in rules)

        def formulas(rules):
            reading = [rule for rule in rules if rule.get("type") not in AT_ONCE]
            return [f for rule in reading for f in rule if ln(f) in ("formula", "f") and f.text]

        texts = [f.text for f in formulas(rules)]
        after = split(before, texts, sheet, self.moved, mover, self.below, find, keeps=not at_once)
        top = min(r[0] for r in before), min(r[1] for r in before)
        written = tuple(Formula(text, *top, sheet, find).after(top, top, None, None) for text in texts)
        cut = sheet is self.moved and mover.deleted and self._loses(before)
        out = []
        for key, rects in after.items():
            new = [copy.deepcopy(rule) for rule in rules]
            top = min(r[0] for r in rects), min(r[1] for r in rects)
            for f, k in zip(formulas(new), key, strict=True):
                f.text = text_at(k, *top)
            for rule in new if out else ():
                if rule.get("id"):
                    name = uuid.uuid5(uuid.NAMESPACE_OID, f"{rule.get('id')} {len(out)}")
                    rule.set("id", f"{{{str(name).upper()}}}")
            limits = [self._limits(rule) for rule in new]
            same = len(after) == 1 or (key == written and not at_once)
            if mover.deleted and same:
                same = not any(limits) and (not cut or (key == written and not at_once))
            if same and key != written and sheet is self.moved and self._turns(written, key):
                same = None
            out.append((rects, new, same))
        return out

    def _turns(self, written, key):
        """Whether a rule may lose its place for how its formulas changed: some that read a range or a cell written
        with two $ do when cells go, and some when part of a row or column moves; which was not found out."""
        if not self.mover.whole:
            return True
        for old, new in zip(written, key, strict=True):
            for a, b in zip(old, new, strict=True):
                if a != b and self.mover.deleted:
                    lines = a[1]
                    if max(map(len, lines)) > 1 or not any(rel for line in lines for _, rel in line):
                        return True
        return False

    def _limits(self, block):
        """The cells a color scale or a data bar reads its ends from follow. Whether any changed."""
        changed = False
        for el in block.iter():
            if ln(el) == "cfvo":
                holder = el.find(f"{{{XM}}}f")
                old = holder.text if holder is not None else el.get("val")
                if not old or not any(kind in fx.REFERENCE_KINDS for kind, _ in _pieces(old)):
                    continue
                new = self.sheet.replay.text(old, self.sheet, self.moved, self.mover)
                if new != old:
                    changed = True
                    if holder is not None:
                        holder.text = new
                    else:
                        el.set("val", new)
        return changed

    def _loses(self, areas):
        """Whether cells of the range went."""
        mover = self.mover
        for area in areas:
            for s, e in gaps(mover):
                line = (s, 1, e, MAX_COL) if mover.down else (1, s, MAX_ROW, e)
                if not mover.whole:
                    line = mover.area
                if area[0] <= line[2] and line[0] <= area[2] and area[1] <= line[3] and line[1] <= area[3]:
                    return True
        return False

    def _in_order(self, kept, made, unsure):
        """Those that changed come after the others, by the first column of the range they were for (recorded)."""
        for i, (rects, rule, (column, block, _)) in enumerate(unsure):
            for others, state in ((kept, True), (made, False), (unsure[i + 1 :], None)):
                for cells, other, came in others:
                    if came[1] == block or not self._meet(rects, cells) or not self._conflict(rule, other):
                        continue
                    first = int(rule.get("priority")) < int(other.get("priority"))
                    if state is None or (first if state else column >= came[0]):
                        raise VBANotImplemented(
                            "saving cells deleted that one of two overlapping conditional formats reads"
                        )
        kept = kept + unsure
        for i, (rects, rule, (column, block, _)) in enumerate(made):
            for others, other, came in made[i + 1 :]:
                if came[0] == column and came[1] != block and self._meet(rects, others) and self._conflict(rule, other):
                    raise VBANotImplemented("saving cells moved under conditional formats that overlap and both change")
        made.sort(key=lambda entry: (*entry[2], int(entry[1].get("priority"))))
        last = max([int(rule.get("priority")) for _, rule, _ in kept], default=0)
        for i, (_, rule, _) in enumerate(made):
            rule.set("priority", str(last + 1 + i))

    @staticmethod
    def _meet(a, b):
        return any(x[0] <= y[2] and y[0] <= x[2] and x[1] <= y[3] and y[1] <= x[3] for x in a for y in b)

    def _conflict(self, a, b):
        """Whether it matters which of two rules comes first."""
        if "1" in (a.get("stopIfTrue"), b.get("stopIfTrue")):
            return True
        x, y = self._sets(a), self._sets(b)
        return any(k in y and x[k] != y[k] for k in x)

    def _sets(self, rule):
        """{what the rule sets of a cell's look: how}."""
        kind = rule.get("type")
        if kind in ("colorScale", "dataBar", "iconSet"):
            return {{"colorScale": "fill"}.get(kind, kind): id(rule)}
        dxf = rule.find(f"{{{X14}}}dxf")
        if dxf is None and rule.get("dxfId") is not None:
            if not hasattr(self.sheet.replay, "dxfs"):
                styles = etree.fromstring(self.sheet.pkg.read("xl/styles.xml"))
                self.sheet.replay.dxfs = styles.findall(f"{q('dxfs')}/{q('dxf')}")
            dxf = self.sheet.replay.dxfs[int(rule.get("dxfId"))]
        out = {}
        for part in dxf if dxf is not None else ():
            for el in part if ln(part) == "font" else [part]:
                out[ln(part) + ln(el)] = etree.tostring(el)
        return out
