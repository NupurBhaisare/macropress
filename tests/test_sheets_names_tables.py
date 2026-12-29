"""Sheets added, moved and deleted, names a macro makes and tables that grow, as the saved copy has them.

What a macro reads afterwards is compared with Excel in the parity suite. The results expected here of a saved copy are
the ones Excel saved after the same step on the same workbook.
"""

import importlib.util
import re
import time
import zipfile
from pathlib import Path

import pytest
from test_workbook_files import _run

from macropress import runtime, structured
from macropress.errors import VBANotImplemented, VBARuntimeError
from macropress.xlsx import read_workbook

_spec = importlib.util.spec_from_file_location(
    "build", Path(__file__).resolve().parent.parent / "examples" / "build.py"
)
build = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(build)

START = (
    'Dim w As Object, L As Object, n As Object\nSet w = Worksheets("One")\nSet L = w.ListObjects(1)\n'
    "Application.DisplayAlerts = False\n"
)


def _table(name, sheet, totals=()):
    """A sheet with a table from A1: Item, Qty and Twice, which is calculated, and three rows."""
    f = f"{name}[[#This Row],[Qty]]*2"
    rows = [["Item", "Qty", "Twice"], *([f"i{k}", k * 10, {"f": f, "v": k * 20}] for k in (1, 2, 3))]
    if totals:
        rows.append(["Total", {"f": f"SUBTOTAL(109,{name}[Qty])", "v": 60}])
    columns = ["Item", "Qty", ("Twice", f)]
    return sheet, [10] * 5, rows, [], {"tables": [(name, f"A1:C{len(rows)}", columns, totals)]}


def _book(tmp_path, *sheets, names=()):
    """A workbook with a macro part, whose modules are those of the sheets it has when it is opened."""
    (tmp_path / "Module1.bas").write_text('Attribute VB_Name = "Module1"\nSub Old()\nEnd Sub\n')
    sheets = sheets or (
        _table("Orders", "One"),
        _table("Costs", "Two", ("Total", "=sum", None)),
        ("Three", [], [[5]], []),
    )
    path = tmp_path / "in.xlsm"
    build.write_workbook(path, build.build_workbook("x", {"sheets": list(sheets), "names": names}, folder=tmp_path))
    return path


def _saved(tmp_path, vba, *sheets, names=(), answers=()):
    """({part: its XML} of the copy saved after the macro ran, the copy as it is read again)."""
    ctx = runtime.Context(str(_book(tmp_path, *sheets, names=names)), answers=answers)
    _run(ctx, (START if not sheets else "") + vba)
    ctx.save(str(tmp_path / "out.xlsm"))
    with zipfile.ZipFile(tmp_path / "out.xlsm") as z:
        assert z.testzip() is None
        parts = {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()}
    return parts, read_workbook(str(tmp_path / "out.xlsm"))


def _prints(tmp_path, vba, *sheets, names=(), answers=()):
    ctx = runtime.Context(str(_book(tmp_path, *sheets, names=names)), answers=answers)
    return _run(ctx, (START if not sheets else "") + vba)


def _cells(book, sheet):
    """{cell: its formula, with "=", or its value} of a sheet of a copy read again."""
    rows = book.find_sheet(sheet).rows
    return {
        f"{'ABCDEFGH'[c - 1]}{r}": f"={x.formula}" if x.formula is not None else x.value
        for r, row in rows.items()
        for c, x in row.items()
        if x.formula is not None or x.value is not None
    }


def _refs(parts, table):
    """What the table's part says of its cells: ref, the filter's ref."""
    xml = next(x for n, x in parts.items() if n.startswith("xl/tables/") and f'displayName="{table}"' in x)
    return re.findall(r'ref="([^"]*)"', xml), xml


# -------------------------------------------------------------------------------------------------------------- sheets


def test_an_added_sheet_is_saved_with_what_the_macro_wrote_in_it(tmp_path):
    parts, book = _saved(
        tmp_path,
        'Set n = Sheets.Add(After:=w)\nn.Name = "R & D"\nn.Range("A1").Value = 7\nn.Range("A2").Formula = "=A1*Three!A1"\n'
        'w.Range("F1").Formula = "=\'R & D\'!A2+1"',
    )
    assert [s.name for s in book.sheets] == ["One", "R & D", "Two", "Three"]
    assert _cells(book, "R & D") == {"A1": 7, "A2": "=A1*Three!A1"}
    assert _cells(book, "One")["F1"] == "='R & D'!A2+1"
    part = "xl/worksheets/sheet4.xml"
    assert f'PartName="/{part}"' in parts["[Content_Types].xml"]
    ids = re.findall(r'<sheet name="([^"]*)" sheetId="(\d+)"[^>]*r:id="(\w+)"', parts["xl/workbook.xml"])
    assert [name for name, _, _ in ids] == ["One", "R &amp; D", "Two", "Three"]
    assert len({number for _, number, _ in ids}) == 4
    target = f'Id="{ids[1][2]}"[^>]*Target="worksheets/sheet4.xml"'
    assert re.search(target, parts["xl/_rels/workbook.xml.rels"])
    assert "xl/vbaProject.bin" in parts  # as the file had it: Excel makes a module for the new sheet when it opens this


def test_a_deleted_sheet_takes_its_parts_with_it_and_leaves_ref_errors(tmp_path):
    parts, book = _saved(
        tmp_path,
        'Worksheets("Three").Range("A2").Formula = "=SUM(Two!B1:B3)"\n'
        'ThisWorkbook.Names.Add "far", "=Two!$B$2"\nSheets("Two").Delete',
    )
    assert [s.name for s in book.sheets] == ["One", "Three"]
    assert _cells(book, "Three") == {"A1": 5, "A2": "=SUM(#REF!)"}
    assert re.findall(r"<definedName [^>]*>([^<]*)<", parts["xl/workbook.xml"]) == ["#REF!"]
    assert not any('displayName="Costs"' in xml for xml in parts.values())
    for part in parts:  # nothing points at a part that went
        for target in re.findall(r'Target="([^"]*)"', parts[part]) if part.endswith(".rels") else ():
            name = target.rpartition("/")[2]
            assert any(p.endswith(f"/{name}") for p in parts), (part, target)
    listed = re.findall(r'PartName="/([^"]*)"', parts["[Content_Types].xml"])
    assert sorted(set(listed) - set(parts)) == []


def test_moved_sheets_keep_their_cells_and_the_names_that_are_theirs(tmp_path):
    parts, book = _saved(
        tmp_path,
        'Worksheets("Three").Names.Add "mine", "=Three!$A$1"\nw.Names.Add "mine", "=One!$B$2"\n'
        'Worksheets("Three").Move Before:=w\nw.Move After:=Sheets(Sheets.Count)',
    )
    assert [s.name for s in book.sheets] == ["Three", "Two", "One"]
    assert _cells(book, "Three") == {"A1": 5}
    named = re.findall(r"<definedName ([^>]*)>([^<]*)<", parts["xl/workbook.xml"])
    assert {(re.search(r'localSheetId="(\d)"', a)[1], text) for a, text in named} == {
        ("0", "Three!$A$1"),
        ("2", "One!$B$2"),
    }


def test_deleting_a_sheet_with_alerts_on_waits_for_an_answer(tmp_path):
    ask = 'Application.DisplayAlerts = True\nDebug.Print Sheets("Three").Delete\nDebug.Print Sheets.Count'
    assert _prints(tmp_path, ask, answers=["delete"]) == ["True", "2"]
    assert _prints(tmp_path, ask, answers=["cancel"]) == ["False", "3"]
    with pytest.raises(VBANotImplemented, match="deletes the sheet Three"):
        _prints(tmp_path, ask)


def test_the_last_sheet_that_is_shown_cannot_go(tmp_path):
    with pytest.raises(VBARuntimeError, match="visible"):
        _prints(tmp_path, 'Sheets("Two").Visible = False\nSheets("Three").Delete\nw.Delete')


@pytest.mark.parametrize(
    "vba",
    [
        "w.Copy After:=w",  # a copy brings the whole look of the sheet
        "w.Move",  # makes a new workbook
        'Worksheets("Three").Range("B1").Formula = "=SUM(Orders[Qty])"\nw.Delete',
        'w.Range("H1").Formula = "=SUM(One:Three!A1)"\nSheets.Add',
        "Sheets.Add Type:=3",
    ],
)
def test_what_is_not_modelled_of_sheets_stops_the_macro(tmp_path, vba):
    with pytest.raises(VBANotImplemented):
        _prints(tmp_path, vba)


# --------------------------------------------------------------------------------------------------------------- names


def test_names_are_saved_as_the_macro_left_them(tmp_path):
    parts, _ = _saved(
        tmp_path,
        'With ThisWorkbook.Names\n.Add "Rate", 0.2\n.Add "Area", "=One!$A$1:$B$2"\n.Add "Gone", 1\n.Add "Quiet", "=1", False\n'
        '.Add "Words", "a ""b"""\n.Item("Gone").Delete\n.Item("Area").Comment = "x & y"\n.Item("start").RefersTo = "=Three!$A$1"\nEnd With\n'
        'w.Range("B2").Name = "One!here"\nw.Range("F1").Formula = "=Rate*here"',
        names=[("start", "One!$A$1", False), ("old", "One!$A$2", False)],
    )
    found = dict(re.findall(r'<definedName name="(\w+)"(.*?)</definedName>', parts["xl/workbook.xml"]))
    assert found == {
        "Area": ' comment="x &amp; y">One!$A$1:$B$2',
        "here": ' localSheetId="0">One!$B$2',
        "old": ">One!$A$2",
        "Quiet": ' hidden="1">1',
        "Rate": ">0.2",
        "start": ">Three!$A$1",
        "Words": '>"a ""b"""',
    }


def test_names_are_listed_in_excels_order(tmp_path):
    vba = (
        'With ThisWorkbook.Names\n.Add "b2x", 1\n.Add "Alpha", 1\n.Add "_low", 1\n.Add "alp.ha", 1\n.Add "a1b", 1\nEnd With\n'
        'Sheets("Two").Names.Add "alpha", 1\nFor Each n In ThisWorkbook.Names\nDebug.Print n.Name\nNext n\n'
        'Debug.Print ThisWorkbook.Names(1).Index & Sheets("Two").Names.Count'
    )
    assert _prints(tmp_path, vba) == ["_low", "a1b", "alp.ha", "Two!alpha", "Alpha", "b2x", "11"]


def test_a_name_for_a_tables_column_follows_the_table(tmp_path):
    vba = (
        'ThisWorkbook.Names.Add "Amounts", "=Orders[Qty]"\nw.Range("F1").Formula = "=SUM(Amounts)"\n'
        'w.Range("A5").Value = "new"\nw.Range("B5").Value = 5\nDebug.Print w.Range("F1").Value & Range("Amounts").Address'
    )
    assert _prints(tmp_path, vba) == ["65$B$2:$B$5"]


# -------------------------------------------------------------------------------------------------------------- tables


def test_a_table_written_below_grows_in_the_saved_copy(tmp_path):
    parts, book = _saved(tmp_path, 'w.Range("A5").Value = "new"\nw.Range("B5").Value = 4\nw.Range("D1").Value = "Note"')
    refs, xml = _refs(parts, "Orders")
    assert refs == ["A1:D5", "A1:D5"]
    assert re.findall(r'<tableColumn id="(\d)" name="(\w+)"', xml) == [
        ("1", "Item"),
        ("2", "Qty"),
        ("3", "Twice"),
        ("4", "Note"),
    ]
    assert '<tableColumns count="4">' in xml
    assert _cells(book, "One")["C5"] == "=Orders[[#This Row],[Qty]]*2"
    assert _refs(parts, "Costs")[0] == ["A1:C5", "A1:C4"]  # the other table, with its total row, is as it was


def test_rows_added_to_a_table_with_a_total_row_are_saved_above_it(tmp_path):
    parts, book = _saved(
        tmp_path,
        'Set L = Worksheets("Two").ListObjects(1)\nL.ListRows.Add.Range(1, 2).Value = 40\nL.ListRows.Add(1).Range(1, 2).Value = 1\n'
        "L.ListRows(2).Delete",
    )
    assert _refs(parts, "Costs")[0] == ["A1:C6", "A1:C5"]
    cells = _cells(book, "Two")
    assert [cells.get(f"B{r}") for r in range(2, 7)] == [1, 20, 30, 40, "=SUBTOTAL(109,Costs[Qty])"]
    assert book.find_sheet("Two").rows[6][2].value == 91


def test_a_table_left_with_no_rows_is_saved_as_excel_saves_one(tmp_path):
    parts, _ = _saved(
        tmp_path, "Do While L.ListRows.Count > 0\nL.ListRows(1).Delete\nLoop\nDebug.Print L.DataBodyRange Is Nothing"
    )
    refs, xml = _refs(parts, "Orders")
    assert refs == ["A1:C2", "A1:C2"] and 'insertRow="1"' in xml
    again = runtime.Context(str(tmp_path / "out.xlsm"))
    said = _run(
        again,
        'Set L = Worksheets("One").ListObjects(1)\nDebug.Print L.ListRows.Count\nL.ListRows.Add\nDebug.Print L.ListRows.Count & L.Range.Address',
    )
    assert said == ["0", "1$A$1:$C$2"]


def test_a_header_a_macro_changes_is_saved_in_the_table_and_in_formulas(tmp_path):
    parts, book = _saved(tmp_path, 'w.Range("F1").Formula = "=SUM(Orders[Qty])"\nw.Range("B1").Value = "Net [EUR]"')
    assert 'name="Net [EUR]"' in _refs(parts, "Orders")[1]
    assert _cells(book, "One")["F1"] == "=SUM(Orders[Net '[EUR']])"
    assert "<calculatedColumnFormula>Orders[[#This Row],[Net '[EUR']]]*2<" in _refs(parts, "Orders")[1]


def test_a_formula_put_in_a_column_is_saved_as_the_columns(tmp_path):
    parts, book = _saved(tmp_path, 'w.Range("C2:C4").Formula = "=[@Qty]*5"\nL.ListRows.Add')
    formula = "Orders[[#This Row],[Qty]]*5"
    assert f"<calculatedColumnFormula>{formula}<" in _refs(parts, "Orders")[1]
    assert [_cells(book, "One")[f"C{r}"] for r in range(2, 6)] == [f"={formula}"] * 4


def _looks(rules):
    """The three-row table's sheet with these conditional formats after its cells: (cells, formula)."""
    name, columns, rows, buttons, more = _table("Orders", "One")
    made = "".join(
        f'<conditionalFormatting sqref="{cells}"><cfRule type="expression" priority="{i}"><formula>{formula}</formula>'
        "</cfRule></conditionalFormatting>"
        for i, (cells, formula) in enumerate(rules, 1)
    )
    return name, columns, rows, buttons, {**more, "protection": made}


@pytest.mark.parametrize(
    ("grow", "lower", "longer"),
    [
        ('w.Range("A5").Value = "new"', "A3:A4", "B2:B9"),  # one that begins lower is left as it is
        ("w.ListObjects(1).ListRows.Add", "A3:A5", "B2:B10"),  # cells are put in, which moves what is below
    ],
)
def test_rules_and_references_over_a_tables_rows_take_in_the_new_ones(tmp_path, grow, lower, longer):
    rules = [("B2:B4", "B2&gt;SUM($B$2:$B$4)/2"), ("A3:A4", "$B3=1"), ("B2:B9", "B2=1"), ("F1", "SUM($B$2:$B$3)=1")]
    vba = f'Set w = Worksheets("One")\nw.Range("F2").Formula = "=SUM(B2:B4)+SUM(B2:B3)"\n{grow}'
    parts, book = _saved(tmp_path, vba, _looks(rules))
    found = re.findall(r'<conditionalFormatting sqref="([^"]*)".*?<formula>([^<]*)<', parts["xl/worksheets/sheet1.xml"])
    assert dict(found) == {
        "B2:B5": "B2&gt;SUM($B$2:$B$5)/2",
        lower: "$B3=1",
        longer: "B2=1",
        "F1": "SUM($B$2:$B$3)=1",
    }
    assert _cells(book, "One")["F2"] == "=SUM(B2:B5)+SUM(B2:B3)"


def test_a_cut_elsewhere_in_a_workbook_with_a_table(tmp_path):
    vba = 'Worksheets("Three").Range("A1").Cut Worksheets("Three").Range("C3")\nDebug.Print Worksheets("Three").Range("C3").Value'
    assert _prints(tmp_path, vba) == ["5"]


@pytest.mark.parametrize(
    "vba",
    [
        'L.Resize w.Range("A1:C9")',
        "L.Unlist",
        "L.ListColumns.Add",
        'w.ListObjects.Add 1, w.Range("F1:G3")',
        'L.Range.AutoFilter 2, ">15"',  # a table's own filter, set by a macro
    ],
)
def test_what_is_not_modelled_of_tables_stops_the_macro(tmp_path, vba):
    with pytest.raises(VBANotImplemented):
        _prints(tmp_path, vba)


def test_many_rows_added_to_a_table_take_time_in_proportion(tmp_path):
    def seconds(n):
        t = time.perf_counter()
        _prints(tmp_path, f"Dim i As Long\nFor i = 1 To {n}\nL.ListRows.Add.Range(1, 2).Value = i\nNext i")
        return time.perf_counter() - t

    seconds(20)
    # eight times the rows: about nine times as long, where looking at every formula for each row took 26 times
    assert seconds(1600) < 16 * max(seconds(200), 0.05)


@pytest.mark.parametrize(
    ("piece", "read", "shown"),
    [
        ("T[Qty]", ("T", (), ("Qty",)), "T[Qty]"),
        ("T[[#This Row],[Qty]]", ("T", ("#This Row",), ("Qty",)), "T[@Qty]"),
        ("T[[#This Row],[Two words]]", ("T", ("#This Row",), ("Two words",)), "T[@[Two words]]"),
        ("T[[#Headers],[#Data],[Qty]]", ("T", ("#Headers", "#Data"), ("Qty",)), "T[[#Headers],[#Data],[Qty]]"),
        ("T[[Item]:[Qty]]", ("T", (), ("Item", "Qty")), "T[[Item]:[Qty]]"),
        ("T[a'#b]", ("T", (), ("a#b",)), "T[a'#b]"),
        ("T[]", ("T", (), ()), "T"),
        ("T[#all]", ("T", ("#All",), ()), "T[#all]"),
    ],
)
def test_references_to_a_table_are_read_and_shown(piece, read, shown):
    assert structured.read(piece) == read
    assert structured.shown(piece) == shown


@pytest.mark.parametrize("piece", ["T[[Qty]", "T[ Qty]", "T[[Qty],[Item]]", "T[[Qty]:]"])
def test_what_is_no_reference_to_a_table_is_not_read_as_one(piece):
    assert structured.read(piece) is None
