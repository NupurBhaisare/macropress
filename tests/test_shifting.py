"""Cells, rows and columns put in and taken out: how fast, and what the saved copy's other parts say afterwards.

What a macro reads afterwards is compared with Excel in the parity suite. The results expected here of a saved copy are
the ones Excel saved after the same step on the same workbook.
"""

import re
import time
import zipfile

import pytest
from test_workbook_files import PARTS, _press, _run, _value, _workbook

from macropress import runtime
from macropress.errors import VBANotImplemented, VBARuntimeError
from macropress.excel import Book, DefinedName
from macropress.excel.addresses import parse_area
from macropress.excel.sheet import Sheet
from macropress.xlsx import read_workbook

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SHEET = "xl/worksheets/sheet1.xml"
LETTERS = "ABCDEFGHIJKLMNOPQR"


def _file(path, after="", before="", rows=10, cols=7, formulas=None, more=None):
    """A workbook whose cells hold 10 * row + column, but for the formulas given, with this XML before and after them."""
    formulas = formulas or {}
    body = "".join(
        f'<row r="{r}">'
        + "".join(
            f'<c r="{c}{r}">'
            + (f"<f>{formulas[c + str(r)]}</f>" if c + str(r) in formulas else "")
            + f"<v>{r * 10 + n}</v></c>"
            for n, c in enumerate(LETTERS[:cols], 1)
        )
        + "</row>"
        for r in range(1, rows + 1)
    )
    xml = (
        f'<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetFormatPr defaultRowHeight="15"/>{before}'
        f"<sheetData>{body}</sheetData>{after}</worksheet>"
    )
    return _workbook(path, {**PARTS, SHEET: xml, **(more or {})})


def _saved(tmp_path, vba, part=SHEET, **file):
    """The part's XML in the copy saved after the macro ran on _file(**file)."""
    _press(_file(tmp_path / "in.xlsx", **file), tmp_path / "out.xlsx", vba)
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        return z.read(part).decode() if part in z.namelist() else None


def _rules(xml):
    """{(cells, formulas)} of the conditional formats and the validation of a sheet's XML."""
    found = set()
    for tag in ("conditionalFormatting", "dataValidation"):
        for sqref, body in re.findall(rf'<{tag} [^>]*?sqref="([^"]*)"[^>]*>(.*?)</{tag}>', xml, re.S):
            for rule in re.findall(r"<cfRule.*?(?:/>|</cfRule>)", body, re.S) or [body]:
                texts = re.findall(r"<formula\d?>([^<]*)<", rule)
                found.add(
                    (" ".join(sorted(sqref.split())), *(t.replace("&gt;", ">").replace("&lt;", "<") for t in texts))
                )
    return found


def _covered(sqref):
    """The cells of some areas."""
    found = set()
    for area in sqref.split():
        r1, c1, r2, c2 = parse_area(area)
        found |= {(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
    return found


def _when(sqref, formula, priority):
    rule = f'<cfRule type="expression" priority="{priority}"><formula>{formula}</formula></cfRule>'
    return f'<conditionalFormatting sqref="{sqref}">{rule}</conditionalFormatting>'


def _custom(*rules):
    made = "".join(
        f'<dataValidation type="custom" sqref="{a}"><formula1>{f}</formula1></dataValidation>' for a, f in rules
    )
    return f'<dataValidations count="{len(rules)}">{made}</dataValidations>'


def _sheets(*names):
    book = Book.blank()
    book.sheets[0].name = names[0]
    book.sheets += [Sheet(book, name) for name in names[1:]]
    return book


def test_deleting_rows_one_at_a_time_takes_time_in_proportion():
    def seconds(n):
        vba = (
            f'Range("A1:A{2 * n}").Formula = "=ROW()"\nRange("A1:A{2 * n}").Value = Range("A1:A{2 * n}").Value\n'
            f'Range("B1:B{2 * n}").Formula = "=A1*2"\nRange("D1").Formula = "=SUM(B1:B{2 * n})"\n'
            f'For i = {2 * n} To 2 Step -2\nRows(i).Delete\nNext\nRows(1).Insert\nDebug.Print Range("D2").Value'
        )
        start = time.perf_counter()
        # the odd rows are left: twice the sum of the first n odd numbers
        assert _run(runtime.Context(book=Book.blank()), vba) == [str(2 * n * n)]
        return time.perf_counter() - start

    assert seconds(1600) < 24 * max(seconds(200), 0.01)


def test_rows_deleted_while_formulas_that_take_one_cell_of_a_named_range_wait():
    book = _sheets("Data", "Two")
    book.names["area"] = [DefinedName("Area", "Two!$A$1:$A$9")]
    vba = (
        'For i = 1 To 9\nWorksheets("Two").Cells(i, 1).Value = i\nNext\n'
        'For i = 3 To 9\nCells(i, 2).Formula = "=Area+Two!A1:A9"\nNext\n'
        'Range("C1").Value = 4\nRows(8).Delete\nRows(4).Delete\nDebug.Print Range("B4").Value, Range("B7").Value'
    )
    assert _run(runtime.Context(book=book), vba) == ["8 14"]  # each takes the cell in the row it is in now


def test_a_name_that_is_a_formula_is_worked_out_and_follows_what_it_reads(tmp_path):
    def run(refers_to, vba):
        names = f'</sheets><definedNames><definedName name="Block">{refers_to}</definedName></definedNames>'
        more = {"xl/workbook.xml": PARTS["xl/workbook.xml"].replace("</sheets>", names)}
        return _run(runtime.Context(str(_file(tmp_path / "in.xlsx", more=more))), vba)

    vba = 'Range("I1").Value = 3\nRange("J1").Formula = "=SUM(Block)"\nDebug.Print Range("J1").Value\n'
    more = 'Range("I1").Value = 2\nDebug.Print Range("J1").Value, Range("Block").Address'
    for refers_to in ("OFFSET(Data!$A$1,0,0,Data!$I$1,1)", "Data!$A$1:INDEX(Data!$A$1:$A$9,Data!$I$1)"):
        assert run(refers_to, vba + more) == [str(11 + 21 + 31), f"{11 + 21} $A$1:$A$2"]
    assert run("SUM(Data!$A$1:$A$2)*0.5", vba + 'Rows(2).Delete\nDebug.Print Range("J1").Value') == ["16", "5.5"]
    with pytest.raises(VBARuntimeError):  # a constant names no cells
        run("0.2", 'x = Range("Block").Value')


def test_conditional_formats_and_validation_are_split_where_the_rows_changed_as_excel_splits_them(tmp_path):
    rules = {
        "after": _when("A2:G2", "A$1&gt;3", 5)
        + _when("C2:C10", "COUNTIF($A$1:$A2,$A2)&gt;1", 2)
        + _when("D2:D10", "D2&gt;D3", 1)
        + _when("F1:F12", "SUM($A1:$E1)&gt;9", 6)
        + _when("G3:G5 G8:G10", "G3=MAX(G$2:G$9)", 7)
        + _custom(("G2:G10", "G2&lt;G3"), ("E3:E5 E8:E10", "$A3"))
    }
    assert _rules(_saved(tmp_path, "Rows(4).Delete", **rules)) == {
        ("A2:G2", "A$1>3"),
        ("C2:C9", "COUNTIF($A$1:$A2,$A2)>1"),
        ("D2 D4:D9", "D2>D3"),
        ("D3", "D3>#REF!"),
        ("F1:F11", "SUM($A1:$E1)>9"),
        ("G3:G4 G7:G9", "G3=MAX(G$2:G$8)"),
        ("G2 G4:G9", "G2<G3"),
        ("G3", "G3<#REF!"),
        ("E3:E4 E7:E9", "$A3"),
    }
    assert _rules(_saved(tmp_path, "Rows(5).Insert", **rules)) == {
        ("A2:G2", "A$1>3"),
        ("C2:C11", "COUNTIF($A$1:$A2,$A2)>1"),
        ("D2:D3 D6:D11", "D2>D3"),
        ("D4:D5", "D4>D6"),
        ("F1:F13", "SUM($A1:$E1)>9"),
        ("G3:G6 G9:G11", "G3=MAX(G$2:G$10)"),
        ("G2:G3 G6:G11", "G2<G3"),
        ("G4:G5", "G4<G6"),
        ("E3:E6 E9:E11", "$A3"),
    }


def test_a_rule_that_reads_only_its_own_cell_keeps_the_cells_others_close_up_from_the_right_into(tmp_path):
    kept = _when("D2:D10", "D2&gt;$P$1", 1)
    assert _rules(_saved(tmp_path, 'Range("B4:B5").Delete xlToLeft', after=kept)) == {("C4:C5 D2:D3 D6:D10", "C2>$P$1")}
    # one that reads the cell on its left: Excel's file says something else than its screen, so the copy is not saved
    with pytest.raises(VBANotImplemented):
        _saved(tmp_path, 'Range("B4:B5").Delete xlToLeft', after=_when("D2:D10", "D2&gt;C1", 1))


@pytest.mark.parametrize(
    ("area", "delete", "left"),
    [
        ("A2:D4", 'Range("A4:C4").Delete xlUp', "A2:D4"),  # the last cells of some columns: the area stays whole
        ("A2:D4", 'Range("A4:C6").Delete xlUp', "A2:D4"),
        ("A2:D4", 'Range("D2:D3").Delete xlToLeft', "A2:D4"),
        ("A2:D4", 'Range("A2:C4").Delete xlUp', "D2:D4"),
        ("A2:D4", 'Range("A3:C3").Delete xlUp', "A2:D3 D4"),
        ("A2:D4", 'Range("A2:C2").Delete xlUp', "A2:C3 D2:D4"),
        ("A2:D8", 'Range("A6:C7").Delete xlUp', "A2:D5 A6:C6 D6:D8"),
        ("B2:B8", 'Range("B8").Delete xlUp', "B2:B7"),
        ("A2:A4 C2:D4", 'Range("A4:C4").Delete xlUp', "A2:A3 C2:D4"),
    ],
)
def test_a_rules_area_after_cells_of_some_of_its_columns_go(tmp_path, area, delete, left):
    first = area[0] + "2"
    saved = _rules(_saved(tmp_path, delete, after=_when(area, f"LEN({first})&gt;1", 1)))
    assert len(saved) == 1
    assert _covered(saved.pop()[0]) == _covered(left)  # the same cells: Excel may cut them into other rectangles


def test_merged_areas_names_and_array_formulas_of_the_file_follow_the_rows(tmp_path):
    workbook = PARTS["xl/workbook.xml"].replace(
        "</sheets>",
        '</sheets><definedNames><definedName name="Cell">Data!$B$4</definedName>'
        '<definedName name="Gone">Data!$A$2</definedName><definedName name="List">Data!$A$2:$A$8</definedName></definedNames>',
    )
    sheet = _press(
        _file(
            tmp_path / "in.xlsx",
            after='<mergeCells count="3"><mergeCell ref="A2:B2"/><mergeCell ref="C2:D5"/><mergeCell ref="E7:F8"/></mergeCells>',
            formulas={"G9": "SUM(A1:A8)", "G10": "Data!A2+B4"},
            more={"xl/workbook.xml": workbook},
        ),
        tmp_path / "out.xlsx",
        "Rows(2).Delete",
    )
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        xml, names = z.read(SHEET).decode(), z.read("xl/workbook.xml").decode()
    assert set(re.findall(r'<mergeCell ref="([^"]*)"', xml)) == {"C2:D4", "E6:F7"}
    assert dict(re.findall(r'<definedName name="(\w+)">([^<]*)<', names)) == {
        "Cell": "Data!$B$3",
        "Gone": "Data!#REF!",
        "List": "Data!$A$2:$A$7",
    }
    assert [sheet.rows[r][7].formula for r in (8, 9)] == ["SUM(A1:A7)", "Data!#REF!+B3"]
    assert _value(sheet, 8, 7) == 11 + sum(r * 10 + 1 for r in range(3, 9)) and _value(sheet, 9, 7) == "#REF!"


def test_formulas_catch_up_with_deleted_rows_in_a_copy_saved_without_calculating(tmp_path):
    manual = PARTS["xl/workbook.xml"].replace("</workbook>", '<calcPr calcMode="manual" calcOnSave="0"/></workbook>')
    vba = "Rows(3).Delete\nRows(5).Delete"
    sheet = _press(
        _file(tmp_path / "in.xlsx", formulas={"G9": "A4+A7", "G10": "SUM(B2:B8)"}, more={"xl/workbook.xml": manual}),
        tmp_path / "out.xlsx",
        vba,
    )
    assert [sheet.rows[r][7].formula for r in (7, 8)] == ["A3+A5", "SUM(B2:B6)"]


def _hidden(xml):
    """{column: its width in the file} of the hidden columns."""
    found = {}
    for el in re.findall(r"<col [^>]*>", xml):
        at = dict(re.findall(r'(\w+)="([^"]*)"', el))
        if at.get("hidden") == "1":
            found.update({c: at.get("width") for c in range(int(at["min"]), int(at["max"]) + 1)})
    return found


def test_columns_a_macro_hides_or_shows_are_saved(tmp_path):
    cols = '<cols><col min="3" max="5" width="20" hidden="1" customWidth="1"/></cols>'
    xml = _saved(tmp_path, "Columns(4).Hidden = False\nColumns(8).Hidden = True", before=cols)
    assert set(_hidden(xml)) == {3, 5, 8} and re.search(r'<col [^>]*min="4" max="4"[^>]*width="20"', xml)
    # with nothing else changed, and none in the file before
    assert set(_hidden(_saved(tmp_path, 'Columns("B:C").Hidden = True'))) == {2, 3}
    assert _hidden(_saved(tmp_path, "Columns.Hidden = False", before=cols)) == {}


def test_hidden_columns_follow_the_ones_put_in_and_all_are_shown_when_the_whole_sheet_goes(tmp_path):
    cols = '<cols><col min="3" max="3" width="0" hidden="1" customWidth="1"/><col min="5" max="5" width="20" hidden="1"/></cols>'
    # the column put in beside one hidden at no width is as wide as any other, not a second one nobody can see
    xml = _saved(tmp_path, "Columns(4).Insert", before=cols)
    assert set(_hidden(xml)) == {3, 6}
    assert not re.search(r'<col [^>]*min="4"[^>]*width="0"', xml)
    assert set(_hidden(_saved(tmp_path, 'Rows("1:10").Delete', before=cols))) == {3, 5}
    xml = _saved(tmp_path, "Cells.Delete", before=cols)
    assert _hidden(xml) == {} and "<v>" not in xml


STYLES = f"""<styleSheet xmlns="{MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>
<border><left/><right/><top style="thin"/><bottom style="thin"/><diagonal/></border>
<border><left style="thin"/><right/><top/><bottom style="thin"/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1"/>
<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>"""


def _styled():
    """The parts of a workbook that has formats."""
    kinds = PARTS["[Content_Types].xml"].replace(
        "</Types>",
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
    )
    rels = PARTS["xl/_rels/workbook.xml.rels"].replace(
        "</Relationships>", f'<Relationship Id="rId2" Type="{REL}/styles" Target="styles.xml"/></Relationships>'
    )
    return {"[Content_Types].xml": kinds, "xl/_rels/workbook.xml.rels": rels, "xl/styles.xml": STYLES}


def test_a_row_put_in_looks_as_the_one_above_with_the_borders_both_its_neighbours_have(tmp_path):
    cell = '<c r="{}" s="{}"><v>1</v></c>'
    xml = f'<worksheet xmlns="{MAIN}"><sheetData>' + "".join(
        f'<row r="{r}">{cell.format(f"A{r}", a)}{cell.format(f"B{r}", b)}</row>' for r, a, b in ((1, 1, 3), (2, 2, 0))
    ) + "</sheetData></worksheet>"  # fmt: skip
    more = {**_styled(), SHEET: xml}
    _press(_workbook(tmp_path / "in.xlsx", {**PARTS, **more}), tmp_path / "out.xlsx", "Rows(2).Insert")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        styles, xml = z.read("xl/styles.xml").decode(), z.read(SHEET).decode()
    looks = re.findall(r'<xf [^>]*borderId="(\d+)"', styles.split("<cellXfs")[1])
    borders = re.findall(r"<border>(.*?)</border>", styles, re.S)
    cells = [dict(re.findall(r'(\w+)="(\w+)"', el)) for el in re.findall(r"<c ([^>]*)>", xml)]
    style = {at["r"]: at["s"] for at in cells}
    # thin above and below in row 1, thin on the left and below under it: the new cell keeps the line below alone
    assert re.findall(r'<(\w+) style="thin"', borders[int(looks[int(style["A2"])])]) == ["bottom"]
    assert style["B2"] == style["B1"]  # a number format, and no border: just as the cell above


def test_a_sheet_formatted_whole_stays_so_to_its_edge_when_a_column_goes(tmp_path):
    vba = 'Cells.NumberFormat = "0.00"\nColumns(2).Delete'
    sheet = _press(_file(tmp_path / "in.xlsx", more=_styled()), tmp_path / "out.xlsx", vba)
    assert {sheet.format_at(r, c) for r in (1, 5, 1048576) for c in (1, 6, 7, 16384)} == {"0.00"}
    assert sheet.used_area() == (1, 1, 10, 6)


def test_clear_takes_merged_cells_apart_in_the_saved_copy(tmp_path):
    merged = '<mergeCells count="2"><mergeCell ref="A2:B3"/><mergeCell ref="E7:F8"/></mergeCells>'
    path = _file(tmp_path / "in.xlsx", after=merged)
    assert _press(path, tmp_path / "one.xlsx", 'Range("A1:C4").Clear').merged == [(7, 5, 8, 6)]
    assert _press(path, tmp_path / "none.xlsx", "Cells.Clear").merged == []
    with zipfile.ZipFile(tmp_path / "none.xlsx") as z:
        assert "mergeCell" not in z.read(SHEET).decode()
    with pytest.raises(VBARuntimeError):  # part of a merged area
        _press(path, tmp_path / "part.xlsx", 'Range("A1:A4").Clear')


def test_shapes_move_with_their_cells_and_go_with_them(tmp_path):
    def shape(name, r1, r2):
        ends = [
            f"<xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r}</xdr:row><xdr:rowOff>0</xdr:rowOff>"
            for r in (r1, r2)
        ]
        return (
            f"<xdr:twoCellAnchor><xdr:from>{ends[0]}</xdr:from><xdr:to>{ends[1].replace('>1<', '>3<', 1)}</xdr:to>"
            f'<xdr:sp macro="" textlink="$A$9"><xdr:nvSpPr><xdr:cNvPr id="{r1 + 2}" name="{name}"/><xdr:cNvSpPr/></xdr:nvSpPr>'
            "<xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>"
        )

    drawing = "xl/drawings/drawing1.xml"
    more = {
        "xl/worksheets/_rels/sheet1.xml.rels": PARTS["xl/_rels/workbook.xml.rels"]
        .replace("/worksheet", "/drawing")
        .replace("worksheets/sheet1.xml", "../drawings/drawing1.xml"),
        drawing: '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">'
        + shape("Below", 6, 8)
        + shape("Within", 2, 4)
        + "</xdr:wsDr>",
    }
    file = {"after": '<drawing r:id="rId1"/>', "more": more}

    def rows(xml):
        found = re.findall(r"<xdr:twoCellAnchor.*?</xdr:twoCellAnchor>", xml, re.S)
        return {re.search(r'name="(\w+)"', a).group(1): re.findall(r"<xdr:row>(\d+)<", a) for a in found}

    assert rows(_saved(tmp_path, 'Rows("2:2").Delete', drawing, **file)) == {"Below": ["5", "7"], "Within": ["1", "3"]}
    xml = _saved(tmp_path, 'Rows("2:6").Delete', drawing, **file)
    assert rows(xml) == {"Below": ["1", "3"]} and "$A$4" in xml


TABLE = f"""<table xmlns="{MAIN}" id="1" name="Sales" displayName="Sales" ref="A2:C6" totalsRowShown="0">
<autoFilter ref="A2:C6"/><tableColumns count="3"><tableColumn id="1" name="x"/><tableColumn id="2" name="y"/>
<tableColumn id="3" name="z"/></tableColumns></table>"""


def test_a_table_loses_the_rows_deleted_inside_it(tmp_path):
    names = (
        '<row r="2">'
        + "".join(f'<c r="{c}2" t="inlineStr"><is><t>{t}</t></is></c>' for c, t in zip("ABC", "xyz", strict=True))
        + "</row>"
    )
    path = _file(
        tmp_path / "in.xlsx",
        after='<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
        more={
            "xl/tables/table1.xml": TABLE,
            "xl/worksheets/_rels/sheet1.xml.rels": PARTS["xl/_rels/workbook.xml.rels"]
            .replace("/worksheet", "/table")
            .replace("worksheets/sheet1.xml", "../tables/table1.xml"),
        },
    )
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode() for n in z.namelist()}
    parts[SHEET] = re.sub(r'<row r="2">.*?</row>', names, parts[SHEET])
    _press(_workbook(path, parts), tmp_path / "out.xlsx", "Rows(4).Delete\nRows(1).Insert")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        assert re.findall(r'ref="([^"]*)"', z.read("xl/tables/table1.xml").decode()) == ["A3:C6", "A3:C6"]


def test_the_original_file_and_the_cells_above_are_left_as_they_were(tmp_path):
    path = _file(tmp_path / "in.xlsx")
    before = path.read_bytes()
    sheet = _press(path, tmp_path / "out.xlsx", 'Rows("4:5").Delete\nRange("B2").Insert xlDown')
    assert path.read_bytes() == before
    assert [_value(sheet, r, 1) for r in (1, 3, 4)] == [11, 31, 61]
    assert [_value(sheet, r, 2) for r in (1, 2, 3)] == [12, None, 22]
    assert read_workbook(str(path)).find_sheet("Data").rows[4][1].value == 41
