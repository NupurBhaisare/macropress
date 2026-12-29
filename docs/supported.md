# What MacroPress models

MacroPress models the parts of VBA and Excel that macros behind buttons use. Anything outside this list stops the
button with `stopped: not modelled` and a message naming what was missing, rather than being skipped or guessed.

What is modelled is checked against Excel itself: [tests/parity](../tests/parity) holds over a thousand small macros
with the answers Excel gave, and every test run compares MacroPress's answers with them. Where MacroPress knowingly
differs from Excel, a run that meets the difference says so in its report, under `unverified_behaviours`;
[macropress/ledger.py](../macropress/ledger.py) lists them all.

## The VBA language

- `Sub` and `Function` procedures, with `ByRef` and `ByVal` arguments, `Optional` arguments and named arguments
  (`Key1:=...`), calls between modules (`Module1.DoThis`) and recursion
- `Dim`, `ReDim` (with `Preserve`), `Const`, `Set`, module-level variables, `Option Explicit`, `Option Compare Text`
- `Enum` blocks, date literals (`#1/5/2024#`), `ParamArray`, and `#If ... #End If`, read as 64-bit Excel for Windows
  reads it (`VBA7`, `Win64` and `Win32` true, `Mac` false)
- `If` / `ElseIf` / `Else` (block and single-line), `Select Case` (values, lists, `x To y` ranges and `Is > x`),
  `For ... Next` (with `Step`), `For Each`, `Do ... Loop` (`While` and `Until`, before or after), `While ... Wend`,
  `With`, `GoTo` and labels, `Exit`, `End`, `Erase`, the `Mid` statement and the `Error` statement
- `On Error GoTo label`, `On Error Resume Next`, `On Error GoTo 0`, `Resume`, `Resume Next` and the `Err` object, with
  VBA's error numbers (for example 9, subscript out of range; 11, division by zero; 13, type mismatch; 1004 from Excel)
- A division by zero that `On Error` lets the macro go on from. As in Excel, `d = a / b` with `d` a Double or Single and
  neither side a Variant leaves an infinity in `d`, not its old value (0 / 0 leaves what is not a number): a cell given it
  shows `#NUM!`, and sums, comparisons, `Abs`, `Int`, `Round` and the like work with it. So it is with sums of numbers
  around the division (`d = 1 - a / b`). `d` stays as it was where the division is given to a function
  (`d = Round(a / b, 2)`, `d = IIf(b = 0, 0, a / b)`), where a Variant takes part, and where `d` is a public variable of an
  object. What is not known stops the run: such a `d` as text, given to a cell in an array, or in a sum that has no answer
  (`d - d`). One difference: a sum of Doubles past 1.8E+308 leaves the old value too, where VBA leaves an infinity
- Variants and VBA's conversions between them, `Empty`, `Null`, `Nothing`, error values, arrays with any bounds,
  `Currency` with its four decimals and its own rules of arithmetic, and dates as VBA stores them. `Nothing` where a
  value is wanted is error 91, and 1004 given to a cell
- Whole numbers, with one difference from VBA: MacroPress has a single whole-number type. A variable declared
  `Integer` or `Long` overflows where VBA's does, but `TypeName` and `VarType` go by the number's size (a small
  `Long` reads as `Integer`), and two Integers whose sum or product passes 32,767 give the number, where VBA stops
  with error 6. A `Single` is kept as a Double, with a Double's digits and range
- Sheet and `ThisWorkbook` modules: a sheet module's unqualified `Range` is its own sheet, `Me`, and code names
  (`Sheet1.Range("A1")`)
- `Collection`, made by `New Collection` or `Dim c As New Collection` (which makes a new one whenever it is used
  holding none, so `c Is Nothing` is never true): `Add` with a key and `Before` or `After`, `Item`, `Remove`, `Count`
  and `For Each`, with VBA's error numbers: 457 for a key used twice, 5 for a key not there or any item of an empty
  collection, 9 for a number out of range, 13 for a key that is not text. Keys compare without regard to case, and
  `ß` as `ss`; a number with a fraction rounds to even. An array is kept as it was added, a `Range` as the range
  itself. `For Each` takes the item it goes to next before the loop's body runs, so an item added right after the
  one it is on is passed over. A key with characters beyond ASCII and Latin-1's letters stops the run, as does a
  `For Each` that removes the item it goes to next
- Class modules: `New Person`, `Dim p As New Person`, public variables, methods, `Property Get`, `Let` and `Set`, `Me`,
  `Friend` members, `Class_Initialize`, a default member, `For Each` over a class that hands out its Collection's
  `[_NewEnum]`, `TypeOf ... Is`, and the object a class with `VB_PredeclaredId` has under its own name. Each object has
  its own variables and its own `Static` ones. An error a method does not handle reaches the procedure that called it.
  A member used through a variable declared `As Object` or `Variant` in a way it does not allow gives Excel's error:
  438 for one that is missing or `Private`, 448 to 451 for wrong arguments and for a property that cannot be given a
  value. Through a variable declared `As Person` VBA does not compile it, and the run stops before it starts
- Arrays declared `As New`: an element is made when it is first used. `For Each`, and a Variant given the array, find
  `Nothing` where none was made yet
- `p.Name(i) = value` with procedures of the project on both sides of the `=`: they run in Excel's order, which depends
  on how `p` is declared. An order that was not recorded stops the conversion
- `Property` procedures in standard, sheet and `ThisWorkbook` modules, with or without arguments. A sheet's own public
  procedures also answer through what holds the sheet: a variable declared `As Object`, `ActiveSheet`, `Worksheets(1)`
- `Type ... End Type`, with fields of any type, nested, in arrays and with arrays inside: copied when assigned, itself
  when passed to a procedure or named in a `With`. What VBA does not compile (a Type put in a Variant or a Collection,
  compared or passed `ByVal`, or a `Private` one in a `Public` procedure) stops the run
- `String * n`: always n characters, cut or filled up with spaces

Not modelled: `Scripting.Dictionary` (it exists only in Excel for Windows, where its answers have not been recorded),
UserForms, calling a function that a `Declare` statement brings in from a library (the statement itself is read), file
statements (`Open`, `Print #`, `Close`), and `GoSub`. Of class modules: `Implements`, a class's own events (`Event`,
`RaiseEvent`), a `WithEvents` variable whose events have procedures, a `Class_Terminate` that does more than let go of
the class's own variables (Excel runs it the moment the last reference goes), a whole array declared `As New` passed to a
procedure, an object given without `Set` to a `Property Let` whose value is declared as an object, and an item of the
array a property gives, or one given a value from outside (`p.List(0) = 5`, where `p` is declared `As Person`). Of a
Type: `Len`, `LSet`, and a field straight from the function that gives it (`MakePoint(5, 6).Y`). A constant of VBA or
Excel that MacroPress does not know (`vbSomething`, `xlSomething`) stops the conversion: it is never read as an empty
variable.

## VBA functions

Abs, Array, Asc, CBool, CByte, CCur, CDate, CDbl, CDec, CInt, CLng, CSng, CStr, CVErr, CVar, Choose, Chr, ChrW, Date,
DateAdd, DateDiff, DateSerial, DateValue, Day, DoEvents, Exp, Fix, Format, Hour, IIf, InStr, InStrRev, InputBox, Int,
IsArray, IsDate, IsEmpty, IsError, IsMissing, IsNull, IsNumeric, IsObject, Join, LBound, LCase, LTrim, Left, Len, Log,
Mid, Minute, Month, MsgBox, Now, RGB, RTrim, Replace, Right, Round, Second, Sgn, Space, Split, Sqr, Str, StrComp,
StrReverse, String, Switch, Time, TimeSerial, TimeValue, Timer, Trim, TypeName, UBound, UCase, Val, VarType, Weekday,
Year

Some come with limits, and stop the run outside them:

- `Format` reads a format string as VBA does, which is not how a cell's number format is read: `n` is minutes, `q`,
  `w`, `ww` and `y` are the quarter, the weekday, the week and the day of the year, `@`, `&`, `<`, `>` and `!` lay text
  out, a comma after the decimals does not divide by a thousand (`0.0,,` gives all of the number), and `[Red]` or a
  condition in brackets says nothing. The named formats (`"Currency"`, `"Percent"`, `"Short Date"`, `"Yes/No"`, ...) and
  the first day and first week of the year are taken too. The machine's own dates and currency are those of US settings,
  and the report notes each use. It stops at: digit places after an exponent, or an exponent with none before it; hours
  with more than one `AM/PM`; a number that rounds to zero and passes to a section with an exponent; the last half
  second of the year 9999; and text VBA may read by the machine's settings (`"$5"`, `"1.2.3"`, and `"1.30"`
  under a date format).
- `MsgBox` with only an OK button is noted in the report and returns `vbOK`. One that asks a question (`vbYesNo`,
  `vbOKCancel`, ...) and `InputBox` take their answers from `--answer`, in order: `yes`, `no`, `ok`, `cancel`, or a
  number for `MsgBox`, and any text for `InputBox`.
- `Now`, `Date`, `Time` and `Timer` start from `--now` (or the real time) and move on by a millisecond each time they
  are read, so a loop that waits for the time to pass ends. `Application.Wait` moves the clock to the time it waits for.
- `Rnd` stops the run (its numbers cannot be repeated). `Environ("NAME")` returns what `--env NAME=VALUE` gives it, and
  stops the run for a name it was not given (its values depend on the machine).
- Text is read as a number the way VBA reads it (`"1,234"`, `"(5)"`, `"5-"`, `"&H1F"`, `"1D3"`), but text with a
  currency sign stops the run: whether `"$5"` is a number depends on the machine's regional settings.
- A run that would not end is stopped by `--timeout`; a procedure that calls itself without end stops with VBA's
  error 28.

## Excel objects

| Object | Members |
| --- | --- |
| Application (and the globals) | ActiveCell, ActiveSheet, ActiveWindow (below), ActiveWorkbook, Calculate, Calculation, Cells, Columns, CutCopyMode, DisplayAlerts, DisplayStatusBar, EnableEvents, Evaluate (and `[A1+1]`), Intersect, Range, Rows, ScreenUpdating, Selection, Sheets, StatusBar, ThisWorkbook, Union (below), Wait, Workbooks, WorksheetFunction, Worksheets, and the worksheet functions by name (`Application.Match`, below) |
| Workbook | Activate, ActiveSheet, Name, Names (below), Protect, ProtectStructure, ProtectWindows, Save (the copy is saved when the run ends), Sheets, Unprotect, Worksheets |
| Sheets, Worksheets | Add (below), Count, Item, Select (selecting several sheets groups them, as in Excel); Move and Delete of some of them (`Sheets(Array(...))`) |
| Worksheet | Activate, AutoFilter (its Range and FilterMode), AutoFilterMode, Calculate, Cells, CodeName, Columns, Delete (below), Evaluate, FilterMode, Index, ListObjects (below), Move (below), Name (renaming a sheet updates the formulas and names that refer to it), Parent, Paste, Protect, ProtectContents, ProtectDrawingObjects, Protection (its Allow... options), ProtectionMode, ProtectScenarios, Range, Rows, Select, ShowAllData, Sort, Tab (below), Unprotect, UsedRange, Visible |
| Range | Activate, Address, Areas, AutoFill, AutoFilter, AutoFit (of rows or columns: below), Calculate, Cells, Clear, ClearContents, Column, Columns, Copy, Count, CurrentRegion, Cut, Delete (below), End, EntireColumn, EntireRow, FillDown, FillLeft, FillRight, FillUp, Find, FindNext, FindPrevious (below), Formula, Formula2, Formula2R1C1, FormulaR1C1, Hidden, Insert (below), Item, Locked, NumberFormat, Offset, Parent, PasteSpecial, RemoveDuplicates (below), Replace (below), Resize, Row, Rows, Select, Sort, SpecialCells (below), Text, Value, Value2, Worksheet; set only, when told to pass over them (below): Borders, BorderAround, ColumnWidth, Font, Interior, RowHeight and the alignment settings |
| Areas | Count, Item, For Each |
| Sort (Worksheet.Sort) | SortFields (Add, Add2, Clear, Count), SetRange, Header, MatchCase, Orientation, SortMethod, Apply |
| Name | Name, RefersTo, RefersToRange |
| WorksheetFunction | Every worksheet function MacroPress calculates that Excel lets VBA reach by name (below), and Transpose |

Within those, a few cases stop the run: `PasteSpecial` with `Transpose`, `SkipBlanks` or an `Operation`; `Sort` by
colour, with a custom order or left to right; `AutoFilter` with criteria other than values, comparisons and wildcards;
`Address` in R1C1 style; the members of a range of several areas other than those below; and the cases of number
formats, protection, fills, cuts, `RemoveDuplicates` and worksheet functions listed below.

### Worksheet functions from VBA

- **`WorksheetFunction.X` and `Application.X`** reach every function listed under Formulas that Excel lets VBA call by
  name; a name with a dot drops it (`WorksheetFunction.StDev_S`). Excel's own that VBA has its own for, or none
  (`Len`, `Year`, `Abs`, `Mod`, `If`, `IfS`), are error 438, as in Excel. A wrong number of arguments is error 1004.
- **An error** the function comes to is error 1004 through `WorksheetFunction`, and comes back as its value through
  `Application`, which is what `IsError(Application.Match(...))` relies on (`CStr` of it is `Error 2042`).
- **Arguments** are VBA's values as a formula has them: a `Range` is its cells, an array an array of the formula (one
  of one dimension a row), a `Date` its serial number, `Empty` an argument left empty (`Application.Max(Empty, -1)` is
  0). `Application.X`, and `WorksheetFunction` held in an `Object`, go through a range or an array given for one value
  value by value and hand back an array (`Application.RoundUp(Array(1.2, 2.5), 0)`). `WorksheetFunction.X` written out
  turns an argument into the type its parameter is declared as first (`TRUE` into -1, a range of several cells into
  error 13, `TextJoin` of several texts into the last); since which of the two a call is cannot be told from the
  object, those arguments (`TRUE`, a range or an array for one value, text such as `"5%"`) stop the run there.
- **What comes back**: a `Double`, a `String`, a `Boolean`; cells a function hands back as a `Range`
  (`Application.Index(Range("A1:B5"), 0, 2)`); an array as a VBA array from 1, one row of one dimension and more of
  two. `Transpose` reads a range as `Value2` does (a date is a number) and hands numbers back as `Double`s.
  `WorksheetFunction.Round` is Excel's (`Round(2.5, 0)` is 3), not VBA's.
- **`Evaluate`**, `Application.Evaluate`, `Worksheet.Evaluate` and `[...]` work a formula's text out against the
  active sheet (a sheet's own, in its module), its ranges taken whole: `Evaluate("SUM(A1:A3*2)")` is 12. A reference
  is a `Range`, an array a VBA array, an error its value; text that is no formula, or longer than 255 characters, is
  `#VALUE!`. A formula MacroPress cannot work out stops the run, as one in a cell does when read.

## Cells and their number formats

- **Text written to a cell** is read as Excel reads typed text. `"$5"`, `"5%"`, `"1,234"`, `"(5)"`, `"1e3"`,
  `"1 1/2"`, `"TRUE"` and `"#N/A"` become values, with the number format Excel gives the cell; `"1,23"`, `"5-"` and
  `" TRUE"` stay text; a leading apostrophe keeps anything as text. Text that Excel would turn into a date or a time
  (`"1/2"`, `"Jan 5"`, `"3:30"`) stops the run, because Excel reads it by the machine's regional settings. Write a
  `Date` value instead (`DateSerial(2024, 1, 5)`).
- **Number formats** decide what VBA reads and what a write leaves, whether the workbook brought them or a macro set
  them. `Value` gives a `Date` for a format that shows a day, a month or a year, a `Double` for a
  time alone, and a `Currency` (four decimals) for Excel's own currency formats; `Value2` gives the bare number. A
  cell formatted as Text keeps what is written to it as text. A write replaces one of Excel's own formats of another
  kind (a date written to a cell of percentages) and leaves a plain number format, or one made by hand, in place.
  `Clear` resets the format, `ClearContents` keeps it, and a copy brings it along.
- **Setting `NumberFormat`** gives the code as Excel reads it: `general` is General, the letters of a date are
  lower-cased (`MM/DD/YYYY` reads back `mm/dd/yyyy`), colours and `AM/PM` are spelled Excel's way, `"$"` becomes a bare
  `$`, and a code Excel cannot read (`[Red`, five sections, `0.00e+00`) is error 1004. A code with letters Excel reads
  its own way (`abc` becomes `\abbc`, `0.00 kg` is refused) stops the run. A whole row, column or sheet takes the
  format itself, so that cells written there later have it; a range that runs to the sheet's last row formats its
  columns, and its cells above keep theirs. Several cells with different formats read as `Null`. `Locked` is set and
  read the same way. `NumberFormatLocal`, `Style` and an array of formats stop the run.
- **`UsedRange`** counts, besides cells with something in them, an empty cell whose format or lock differs from its
  row's or column's, one *given* `General` or locked included; rows and columns whose format or lock differs from the
  sheet's last column's, so that the whole sheet formatted alike adds nothing; merged areas; and rows and columns
  hidden, as said under `AutoFit` below.
- **`Text`** gives what the cell shows, by the number formats below. It stops the run for any other format, for one
  that fills its cell (`* `, as Excel's accounting formats have), and wherever the column's width would decide what
  shows: Excel rounds a number that does not fit, or shows `####`. So it does for a number whose font, alignment or
  column width changed (below).
- **Numbers as text**, for `Text`, filters, `Find` and `TEXT`: General (11 characters at most, then rounded or with an
  exponent: `0.333333333`, `1.23457E+11`), and formats of up to four sections (positive; negative; zero; text) with
  conditions (`[>=1000]`) and colours, the digits `0`, `#` and `?`, commas between digits for thousands and after them
  to divide by a thousand (`0.0,,"M"`), `%`, `E+00`, `"text"`, `\x`, `_x` (a space) and currency signs (`$`, `£`,
  `[$€-407]`). Rounding is half away from zero, on 15 digits. A format of one section writes the minus itself, though
  not on a number it shows as zero (`-0.001` under `0.00` is `0.00`); a section for negative numbers alone writes its
  own or none. Fractions are not read yet, nor `[Color10]`.
- **Dates and times as text**, for the same four: `d` to `dddd`, `m` to `mmmmm`, `yy` and `yyyy`, `h`, `m` and `s` with
  their zeros, `AM/PM` and `A/P`, seconds with up to three decimals (`ss.00`), hours, minutes or seconds beyond a day
  (`[h]:mm`), with names in English (`[$-409]`, `[$-809]`). `m` is minutes after an hour or before a second, and a
  month otherwise. A time is rounded to the second first and then cut off, so 12:29:59.6 is `12:30` under `h:mm`.
  Day 0 is `1900-01-00` and day 60 `1900-02-29`, as Excel's calendar has them. A negative number, or one past the year
  9999, is no date: `TEXT` is `#VALUE!`, and a cell, which shows `####`, stops the run. So do another language
  (`[$-407]`), the region's own long date and time (`[$-F800]`, `[$-F400]`), a digit or `General` beside a date's
  letters, and a time on the very half of the last second shown, which Excel rounds either way. `Text` gives a date
  only where its column surely has room for it.
- **A filtered range**: a value, an array, a clear, a number format or a fill reaches only the rows the filter shows,
  as in Excel, and so does one cell copied over it; a block of cells pasted there lands whole. A filter matches the
  text each cell shows (`1,250.00`, not `1250`), without regard to case or to the spaces around it. A wildcard finds
  text alone, never a number (`*K` passes over a 1234.5 shown as `1.2K`), and `<>` compares a number by its value, so
  `<>1.2K` keeps it. A filter for an amount with a `$` stops the run.
- **A filter for a date**: `"1/25/2024"`, or a `Date` without a time, finds the cells that show just that text. After
  `>`, `>=`, `<`, `<=` and `<>` a date stands for its number, however the cells show it. It is read month first
  whatever the region (`1/25/2024`, `1/25/24`), and as `2024-01-25`, `25-Jan-2024`, `Jan 25, 2024` or `1/2024`, with a
  time after it or not; text that is no such date (`25/1/2024`) is compared as text, as in Excel. A date without its
  year (`>=1/25`), one spelled another way, and a `Date` with a time or in a list of values stop the run.

## Protection and hidden sheets

- **A protected sheet**, protected in the file or by the macro, refuses what Excel refuses, with error 1004: a write
  to a locked cell (a value written over locked and unlocked cells reaches the unlocked ones first), a clear, paste or
  fill touching one, a number format (unless `AllowFormattingCells`), `Locked`, hiding rows or columns (unless
  `AllowFormattingRows` or `AllowFormattingColumns`), sorting (unless `AllowSorting`, and never locked cells) and the
  `AutoFilter` method, whatever `AllowFiltering` says. A paste, fill or `Clear` into unlocked cells changes their
  contents and leaves their formats. `UserInterfaceOnly:=True` lets macros change anything, for the rest of the run,
  as it holds in Excel until the workbook closes.
- **Passwords** are checked against the hash the file keeps, in either of the two forms Excel writes. `Unprotect`
  without the password of a sheet that has one asks for it, as Excel does: pass the answer with `--answer`. A
  password the macro sets is saved as Excel saves one (salted SHA-512), and a protection given back just as it was
  keeps the file's own. `Protect` again on a protected sheet takes the options it is given and keeps the password,
  except with other options and another password, which stops the run.
- **`Workbook.Protect`** locks the structure: renaming, hiding and showing sheets are error 1004.
- **`Visible`**: `False` or `0` hides a sheet, `xlSheetVeryHidden` hides it from the user's own Unhide, `True`, `-1` or
  `1` shows it; anything else is error 1004, as is hiding the last sheet shown. Hiding the active sheet makes the next
  sheet shown to its right active, else the one to its left. A hidden sheet is read and written as usual; activating
  or selecting it is error 1004, as in Excel for Windows.

## Filling, copying and moving cells

- **`FillDown`, `FillUp`, `FillRight`, `FillLeft`** copy the range's first row (last row, first column, last column)
  into the rest of it: values, formulas with their references moved, and formats. A range one row deep fills from the
  row above it, and on the sheet's edge is error 1004.
- **A copy onto a larger range** repeats the copied block where the range holds it a whole number of times down and
  across (a range one cell high or wide counts as holding it); any other range takes the block once, from its first
  cell. `Worksheet.Paste` pastes what was copied into its destination or the selection.
- **`AutoFill`**: a line of formulas and blank cells repeats, as does any line with `xlFillCopy`; a cell filled alone
  is copied, a date counts on by days, a number alone in its line of a larger range counts on by 1, and two numbers
  or more go on along their least-squares trend. `xlFillFormats`, `xlFillValues`, `xlFillSeries` and `xlFillDays`
  behave as in Excel. Text that counts on (`Item 1`, `Q1`, month and weekday names), a destination that runs on both
  down and across, and rows a filter hides stop the run.
- **`Cut`** moves the cells, contents and formats, and leaves them empty and General; every formula and defined name
  that reads them reads them where they are now, one that read the cells they landed on reads `#REF!`, and one that
  read part of a range they belong to is left as it was. A cut on a protected sheet, of part of a filter's range, a
  table or an array formula, of whole rows or columns that are hidden or formatted whole, or that moves the end of a
  range along it (Excel stretches the range) or part of it to another sheet, stops the run. So does saving a copy
  whose conditional formats, validation, hyperlinks or charts cover the cells moved: those parts are not rewritten.
- **A copy of a filtered range** takes only the rows the filter shows, and pastes their values and formats: a formula
  is pasted as its value, as Excel pastes it. So does a copy of several areas (below).

Not modelled: `Sheets.Copy`, `Workbooks.Add`, `Workbooks.Open`, `Workbook.SaveAs`, `Workbook.Close`,
`Application.Run`, formats other than number formats and `Locked` (`Font`, `Interior`, `Borders`, `ColumnWidth`: never
read, and set only when the run passes over them, below), `PageSetup`, charts, pivot tables, shapes and comments.

## Sheets added, moved and deleted

- **`Sheets.Add`** (`Worksheets.Add`): a new sheet goes before the active one unless `Before` or `After` says where, and
  is the active one and the only one selected. With several sheets selected and nothing said, as many are added. `Count`
  adds several, the last made first in the list. It is named `Sheet` and a number that goes up with each sheet added,
  past any name the workbook has. The copy opens in Excel with no module for the new sheet in the VBA project; Excel
  makes one.
- **`Move`**, of one sheet or of several (`Sheets(Array("a", "b")).Move After:=...`), which keep the order they stand in.
- **`Delete`** returns `True`. Excel asks first unless `DisplayAlerts` is off: pass `delete` or `cancel` with `--answer`,
  or the run stops. The last sheet shown cannot go, nor one that is very hidden (error 1004). The next sheet shown to
  its right is then active, else the one to its left. A variable that holds the sheet, or a range on it, is error 424.
- **References to a deleted sheet** become `#REF!` in formulas (`=SUM(#REF!A1:A2)`) and in names; `INDIRECT` finds a new
  sheet given the old name. Under manual calculation the formulas show their old values until they are calculated.
- **What stops the run**: `Copy`, a sheet that is not a worksheet, a workbook with a formula over a range of sheets
  (`=SUM(Jan:Dec!A1)`), and deleting a sheet whose table formulas elsewhere use. **What stops the save**: a chart, a
  rule or a pivot table that still reads a deleted sheet.

## Names a macro makes

- **`Names.Add`** and **`Range.Name = "Rate"`** make a name for the workbook, or for one sheet (`"Data!Rate"`,
  `Worksheets("Data").Names.Add`), or give one that is there something else to refer to. `RefersTo` takes a formula, a
  `Range`, a value or an array; text with no `=` is text. A cell with no sheet is on the active one.
- **What Excel refuses**, with error 1004: a name that reads as a cell (`A1`, `R1C1`, `R`, `XFD1`), starts with a digit
  or has a space or a dash in it, and a formula that is broken.
- A `Name` has `Name`, `RefersTo`, `RefersToR1C1`, `Value`, `Visible` and `Comment`, which can be set, and
  `RefersToRange`, `Index`, `Parent` and `Delete`. `Range.Name` reads the name of exactly those cells. `Names` lists
  them in Excel's order, with the hidden ones Excel keeps for newer functions (`_xlfn.IFERROR`).
- **Formulas follow**: one that was `#NAME?` comes right when the name appears, one that reads a deleted name is
  `#NAME?`, and a renamed name is renamed in them.
- **What stops the run**: a name with a relative reference while a cell other than A1 is active, `RefersTo` written R1C1
  style, and listing the names where it is not known which hidden ones Excel keeps (after a filter, a print area, `LET` or
  `LAMBDA`). A formula that says whose sheet's a name is (`=Data!Rate`) is saved without a value, for Excel to calculate.

## Tables

- **`ListObjects`** by number or name, and `Range.ListObject`; a table's `Range`, `DataBodyRange` (`Nothing` when it has no
  rows), `HeaderRowRange`, `TotalsRowRange`, `Name`, `ListRows` and `ListColumns`, with `Add` (`Position`) and `Delete`
  of rows, and `Name`, `Index`, `Range` and `DataBodyRange` of columns.
- **A new row** takes the number formats and locks of the row above it, and the formulas of calculated columns; what is
  below the table moves down, in the table's columns only. A table whose last row is deleted keeps one blank row, which
  the next row added takes.
- **A table grows** when a macro writes just below it or just to its right, as it does for a user, unless there is a
  total row or something in the way. A new column with no header is named `Column1`. A formula written to one cell of a
  column with nothing else in it fills the column. `AutoCorrect.AutoExpandListRange` and `AutoFillFormulasInLists` turn
  this off.
- **References to a table** (`Orders[Qty]`, `Orders[@Qty]`, `[@Qty]` inside it, `Orders[[#Headers],[Qty]]`, `Orders[#All]`)
  in formulas, names and `Range("Orders[Qty]")`. A new header renames the column in all of them.
- **References to a table's cells** (`B2:B4`, all of a column's rows) take in the rows added at its end, in formulas,
  names, charts, conditional formats and validation, as in Excel.
- **What stops the run**: `Resize`, `Unlist`, `ListObjects.Add`, `ListColumns.Add` and `Delete`, a table's filter set or cleared,
  a date, an error or a formula as a header, and a write that enlarges a filtered table over hidden rows.

## Rows, columns and cells put in and taken out

- **`Range.Insert`** and **`Range.Delete`** take whole rows, whole columns or cells, of one area or several (areas that
  overlap are error 1004). `Shift` says which way cells move; whole rows and columns go their own way whatever it says.
  Left out, cells move the way there is something to move. Where that is both ways, a range with more rows than columns
  moves cells to the side, another up or down; where it is neither, `Delete` goes to the side and `Insert` down.
- **What follows the cells**: references to them in the formulas of every sheet, in defined names and in the ranges
  the macro holds in variables. A range loses the rows deleted inside it and gains the rows inserted inside it; an
  insert at its first row moves it, and one just below its last does not stretch it. A reference to cells that are gone
  is `#REF!`. Merged areas, the filter's range, tables, spills, and what is hidden, locked or formatted follow too. A
  reference held as text (`INDIRECT("A5")`) does not.
- **New cells** take the number format and lock of the cells before them, or with
  `CopyOrigin:=xlFormatFromRightOrBelow` of those after them. A new row or column is not hidden.
- **While a filter hides rows**, `Delete` of rows, or of cells that others close up from below, takes out the whole of
  each row that is shown, and only those (all of them where none is shown). `Insert` of cells there is error 1004.
- **What Excel refuses**, with error 1004: pushing cells that hold something off the sheet, moving part of an array
  formula, deleting a table's header row without the table, and a protected sheet, unless it allows inserting or
  deleting rows or columns (and, for a delete, none of the cells is locked).
- **The saved copy** follows: rows and cells with their looks, column widths, conditional formats, validation, links,
  page breaks, notes, shapes and buttons, charts' and pivot tables' sources, sparklines.
- **What stops the run**: `Insert` while cells are copied (Excel puts those cells in), part of a merged area moved
  while `DisplayAlerts` is on (Excel asks), whole rows or columns together with other cells, cells that move part of
  a table, a new column in a table, a deleted total row, a filtered table, and a workbook with a formula over a range of sheets (`=SUM(Jan:Dec!A1)`) or a name that is partly relative.
- **What stops the save**: a data table, an embedded object whose cells were deleted, a rule that reads the cell to its
  left where the change splits it, overlapping conditional formats where it is not known which Excel would let win, and
  any part of the file that names the cells moved and that MacroPress does not know.

## Find and Replace

- **`Find`** goes through the range by rows or by columns (`SearchOrder`), from the cell after `After` (the top-left
  cell when left out) round to `After` itself, or backwards with `SearchDirection:=xlPrevious`; a single cell is
  searched alone. It finds text that matches `What` whole or in part (`LookAt`), with `*`, `?` and `~`, without regard
  to case unless `MatchCase`; a number is looked for as Excel writes it. Nothing found is `Nothing`; an `After` outside
  the range, or of several cells, is error 13.
- **`LookIn:=xlValues`** reads what each cell shows, as `Text` has it, and passes over hidden rows and columns: a number
  that may show `####` in a narrow column stops the run only where its text and `####` would answer differently.
  **`xlFormulas`** reads what the formula bar shows (a formula, a constant as typed, `50%` for a percentage) and passes
  over only the rows a filter hides; a date there, which the formula bar writes by regional settings, stops the run.
  `""` finds a cell that shows nothing, and `*` never does.
- **`FindNext`** and **`FindPrevious`** go on with the last `Find`'s `What` and settings, from the cell given.
- **What Excel keeps**: `LookIn`, `LookAt` and `SearchOrder` stay from one `Find` to the next, and from `Replace`, which
  sets `LookIn` to formulas; `MatchCase` does not. A `Find` that leaves out one that no `Find` of the run has set (Excel
  would take it from the last `Find`, maybe made at the keyboard) is worked out with every value it may have, and
  answered where they all find the same cell; else the run stops.
- **`Replace`** changes, in each cell's formula-bar text, the parts that match (a `*` taking the shortest it can) or
  the whole that does, and writes the cell again as if typed: `12a` less its `a` is the number 12, `=A4*2` made
  `=C1*2` is that formula. It passes over the rows a filter hides, and gives `True`.

## Ranges of several areas, `Union` and `SpecialCells`

- **Several areas**: `Range("A1:B2,D4")` keeps its areas as written, in order, none joined (a space may follow a comma;
  areas of two sheets are error 1004). `Count` counts every cell, one in two areas twice; `Address`, `Areas` and
  `For Each` (cells, `Rows` or `Columns`) go through every area in turn. `Row`, `Column`, `Rows.Count`,
  `Columns.Count`, `Rows(i)`, `Cells(i)`, `Value`, `Formula`, `Text` and `Hidden` answer for the first area alone;
  `Offset`, `EntireRow` and `EntireColumn` move or widen each area, and `Resize` is error 1004. Writing `Value` or a
  formula, `ClearContents`, `Clear`, `NumberFormat`, `Locked` and `EntireRow.Hidden` reach every area, a formula
  written for the first cell of the first area; `NumberFormat` and `Locked` read `Null` where the areas differ.
  `Range` of a range of several areas alone is error 1004, and with a second cell takes the first area. `Select`
  selects them all, the first cell of the first area active; and the selection is saved so.
- **`Union`** adds the ranges' areas one after another: an area that makes one rectangle with one already there joins
  it, and the two go to the end as one (`Union(Range("A1:A3,C1"), Range("A2"))` is `$C$1,$A$1:$A$3`); areas that
  overlap without making a rectangle stay apart, their shared cells counted twice. Where an area could join either of
  two, Excel takes the one added last: answered only where that makes no difference to the result. `Nothing` among
  the ranges is error 5, ranges of two sheets error 1004. **`Intersect`** meets each area of the first range with each
  of the next, and joins the pieces as `Union` does.
- **`Hidden`** is set only through `Rows`, `Columns`, `EntireRow` or `EntireColumn`: of `Range("7:7")` or of a
  `Union` of rows it is error 1004, and hides nothing.
- **`Copy`** of areas that share their columns pastes them one under another, in the sheet's order; of areas that
  share their rows, side by side; values and formats only, a formula as its value. Any other shape is error 1004; areas
  that overlap or lie in a grid, and hidden rows among them, stop the run.
- **`SpecialCells`** finds `xlCellTypeConstants` and `xlCellTypeFormulas` of the kinds `Value` adds up (numbers,
  dates among them, text, `TRUE`/`FALSE`, errors), `xlCellTypeBlanks`, `xlCellTypeVisible` and `xlCellTypeLastCell`.
  Constants, formulas and blanks are looked for only within the used range (a formula that gives `""` is text, not
  blank), visible cells anywhere. A range of one cell means the whole sheet; for visible cells only where a row or
  column is hidden, else it is the cell itself. The cells found come as the areas Excel makes of them, recorded for
  every shape tried: taken from the last cell back to the first, each joining the area it makes a rectangle with that
  has been there longest, then ordered by their last row. None found is error 1004, as is any `SpecialCells` on a
  protected sheet. **The last cell** is the last row and the last column in use, each on its own; it stays where
  cells were cleared until `UsedRange` is read, and passes over hidden rows and columns to one shown before them
  (after them, where all before are hidden); in a merged area it is the whole area. Comments, validation and
  conditional formats, a `Value` other than those kinds, and blanks while the last cell is still where cleared cells
  were, stop the run; so do merged cells, array formulas and spilled arrays in the range.
- **From VBA**, `SUM`, `COUNT`, `COUNTA`, `AVERAGE`, `MAX` and `MIN` take a range of several areas as its areas given
  one after another; any other function given one stops the run.

## `RemoveDuplicates`

- **Which rows are the same**: those alike in every column given (`Columns:=1`, `Columns:=Array(1, 2)`, or `(v)` for
  an array held in `v`), each column compared on its own; the first of each set is kept, and the first row is left
  out with `Header:=xlYes` (`Header` left out is `xlNo`). Text compares without regard to case, `ß` as `ss`, with
  accents, spaces and every mark counted (`café` is not `cafe`, `co-op` not `coop`); `TRUE` and `FALSE` as that text.
  A number is the same as the same number shown the same way: `2` and `2.00` are two, so are `0.3` and `=0.1+0.2`,
  while `5` shown as `0.00` and as `#,##0.00` is one; a number is never text (`1` and `"1"` are two). A blank cell is
  the same as a blank cell alone (not `""`, `0` or `FALSE`), an error as the same error alone.
- **What moves**: the rows kept are written again from the top of the range, values, formulas and number formats, a
  formula as a copy of it would be (`=A7*2+F9` two rows up is `=A5*2+F7`), while references to the cells from elsewhere
  stay as they were; the rest of the range is cleared as `Clear` clears it, General and locked even in a formatted
  column. Cells outside the range stay. Whole columns stop at the cells in use, and the last cell stays where the
  cleared cells were until `UsedRange` is read.
- **What stops the run**: `Columns` left out, outside the range, given twice, or given as text, as an array of `Long`s
  or as an array variable passed as it stands (`Columns:=v`, which VBA passes by reference: `Columns:=(v)` passes its
  value); `Header:=xlGuess`; one cell, several areas or whole rows; a protected sheet; hidden rows or columns; merged
  cells, tables and spilled arrays; rows formatted whole; whole columns with nothing in their first row, and columns
  formatted whole past the cells in use; text beyond ASCII and Latin-1's letters; one number in two formats of which
  MacroPress cannot write out both.

## How a sheet looks (`--skip-appearance`)

Fonts, fills, borders, alignment, widths and heights, tab colours and the window are not modelled, and by default a
statement that sets one stops the run. Told to (`--skip-appearance`, or `skip_appearance=True`), a run passes over
such statements, and its report counts them under `appearance_skipped`: the copy holds the values, formulas and
number formats, not the look Excel would give it.

- **Passed over**: `Font` (`Bold`, `Italic`, `Underline`, `Name`, `Size`, `Color`, `ColorIndex`, `ThemeColor`,
  `TintAndShade`, `FontStyle`, ...), `Interior` (`Color`, `ColorIndex`, `Pattern`, ...), `Borders` and
  `Borders(xlEdgeBottom)` (`LineStyle`, `Weight` and the colours), `BorderAround`, `HorizontalAlignment`,
  `VerticalAlignment`, `WrapText`, `Orientation`, `IndentLevel`, `AddIndent`, `ShrinkToFit`, `ReadingOrder`,
  `ColumnWidth`, `RowHeight`, a sheet's `Tab` colour, and `ActiveWindow`'s `Zoom`, `DisplayGridlines`,
  `DisplayHeadings`, `FreezePanes`, `Split`, `SplitRow`, `SplitColumn`, `ScrollRow`, `ScrollColumn`, `View` (normal)
  and `SmallScroll`. `With Selection.Font` and `Set f = Range("A1").Font` work as in Excel.
- **Only values Excel was seen to take**: a value it refuses or that was not tried (`Font.Size = 410`,
  `ColorIndex = 57`, `Zoom = 9`, a font name of more than 31 characters, a width or height between 0 and 1) stops
  the run.
- **Reading** any of it (`If c.Interior.Color = vbYellow`) stops the run: colour-coded inputs need the look itself,
  which is group 5 of the [roadmap](roadmap.md).
- **What these statements change that a macro sees is kept**: a protected sheet refuses them with error 1004 unless
  it allows formatting cells (widths: columns; heights: rows), though it lets a tab's colour change; a width or height
  of 0 hides the columns or rows and any other shows them again, but not rows a filter hides; formatted cells and
  whole rows, and rows given a height, count in `UsedRange` (a column formatted whole on its first row; a width, or
  the whole sheet formatted, not at all), and `UsedRange` stops once such a format is cleared, cut or pasted over; and
  `Text` stops for a number whose font, alignment or column width changed, where Excel may show `##`.
- **`AutoFit`**, which needs no switch, is for rows or columns (`Range("A1").AutoFit` is error 1004) and changes no
  width or height, but shows hidden rows and columns again (not rows a filter hides). A row hidden by hand counts in
  `UsedRange`, as in Excel, and so does a column once a macro hides it, shown again or not, where its width is
  another than the sheet's last column's. (With every column given a width, and those to the last hidden, `UsedRange`
  stops in the cases where Excel's answer follows no rule found.)
  `Range("A1:B3").Columns(2)` is one column.

## Formulas

Formulas a macro writes, and formulas already in the workbook, are calculated as Excel would, and recalculated when
the cells they read change: before a macro reads them, and before the copy is saved. Under manual calculation
(`Application.Calculation = xlCalculationManual`, or a workbook saved that way) they keep their values until
`Calculate`, the return to automatic calculation, or the save.

Excel's own habits with numbers are followed: they are compared to 15 significant digits (`=0.1+0.2=0.3` is TRUE), a
formula or a `SUM` that ends on a sum which all but cancels gives 0, text in arithmetic is read as typed text
(`="5%"+1`), and `SUM`, `COUNT` and the like count text and logical values written in the formula but pass over
those read from cells.

Functions: ABS, AGGREGATE, AND, AVERAGE, AVERAGEIF, AVERAGEIFS, BYCOL, BYROW, CEILING, CEILING.MATH, CEILING.PRECISE,
CHAR, CHOOSE, CHOOSECOLS, CHOOSEROWS, CLEAN, CODE, COLUMN, COLUMNS, CONCAT, CONCATENATE, COUNT, COUNTA, COUNTBLANK,
COUNTIF, COUNTIFS, DATE, DATEDIF, DAY, DAYS, DAYS360, DB, DDB, DROP, EDATE, EOMONTH, ERROR.TYPE, EVEN, EXACT, EXP,
EXPAND, FILTER, FIND, FLOOR, FLOOR.MATH, FLOOR.PRECISE, FV, HLOOKUP, HOUR, HSTACK, IF, IFERROR, IFNA, IFS, INDEX,
INDIRECT, INT, IPMT, ISBLANK, ISERR, ISERROR, ISEVEN, ISLOGICAL, ISNA, ISNONTEXT, ISNUMBER, ISO.CEILING, ISODD,
ISOMITTED, ISOWEEKNUM, ISREF, ISTEXT, LAMBDA, LARGE, LEFT, LEN, LET, LN, LOG, LOG10, LOOKUP, LOWER, MAKEARRAY, MAP,
MATCH, MAX, MAXIFS, MEDIAN, MID, MIN, MINIFS, MINUTE, MOD, MODE, MODE.SNGL, MONTH, MROUND, N, NA, NETWORKDAYS,
NETWORKDAYS.INTL, NOT, NOW, NPER, NPV, ODD, OFFSET, OR, PERCENTILE, PERCENTILE.EXC, PERCENTILE.INC, PI, PMT, POWER,
PPMT, PRODUCT, PROPER, PV, QUARTILE, QUARTILE.EXC, QUARTILE.INC, QUOTIENT, RANK, RANK.AVG, RANK.EQ, REDUCE, REPLACE,
REPT, RIGHT, ROUND, ROUNDDOWN, ROUNDUP, ROW, ROWS, SCAN, SEARCH, SECOND, SEQUENCE, SIGN, SLN, SMALL, SORT, SORTBY, SQRT,
STDEV, STDEV.P, STDEV.S, STDEVP, SUBSTITUTE, SUBTOTAL, SUM, SUMIF, SUMIFS, SUMPRODUCT, SWITCH, SYD, T, TAKE, TEXT,
TEXTAFTER, TEXTBEFORE, TEXTJOIN, TEXTSPLIT, TIME, TOCOL, TODAY, TOROW, TRIM, TRUNC, TYPE, UNICHAR, UNICODE, UNIQUE,
UPPER, VALUE, VAR, VAR.P, VAR.S, VARP, VLOOKUP, VSTACK, WEEKDAY, WEEKNUM, WORKDAY, WORKDAY.INTL, WRAPCOLS, WRAPROWS,
XLOOKUP, XMATCH, XNPV, YEAR, YEARFRAC. Arithmetic, comparison and `&` operators, references to other sheets, defined
names, whole rows and columns, ranges that end on a function's cells (`A1:INDEX(A:A,5)`), array constants (`{1,2;3,4}`),
and dynamic arrays that spill (`=A1:A5*2`, `FILTER`, `SORT`, `SEQUENCE`) are all calculated.

**Ranges and arrays** are worked out as Excel works them out:

- In a formula written with `Formula` (or `Value`), a range where one value is wanted (in arithmetic, or given to a
  function such as `ROUND` or `LEN`) gives the cell in the formula's own row, or column, and `#VALUE!` where the range
  passes the formula by: `=SUM(A1:A5*2)` in row 2 is `A2*2`. A range given to a function that takes a reference
  (`SUM`, `MAX`, `COUNT`, `AND`, `CONCAT`) is taken whole; `SUMPRODUCT` works on arrays whatever the formula, but what
  `IF`, `IFS`, `CHOOSE`, `SWITCH`, `IFERROR` and `IFNA` choose by, the value `VLOOKUP`, `HLOOKUP` and `XLOOKUP` look
  up, and `INDEX`'s row and column are one value even there: `=SUMPRODUCT(IF(A1:A5>1,1,0))` in row 2 is 0 or 1. An
  array constant stays an array (`=SUM(A1:A5*{1,2})` in row 3 is 9), but a name that stands for one gives its first
  value where one is wanted (`=SUM(List*2)`), and a formula that ends on an array shows its first value
  (`=ROW(A2:A4)` is 2).
- In a formula written with `Formula2` every range is taken whole, operators and functions work value by value, and
  the result spills; `@` takes one value, as in Excel. A single row or column goes with every row or column of the
  other side, and past the end of a shorter one the value is `#N/A`.
- `IF`, `INDEX`, `CHOOSE`, `XLOOKUP`, `OFFSET` and `INDIRECT` hand back the cells of a range they pick, not their
  values: `=SUM(IF(c, A1:A5))` adds them all up, and `SUM` passes over text it reads that way as it does text in
  cells.
- `SUMPRODUCT` counts what is not a number as 0, takes arrays of one size only (`#VALUE!` otherwise), and does not
  round to 0 a sum that all but cancels, as `SUM` does.
- **Criteria** (`SUMIF`, `COUNTIF`, `AVERAGEIF`, their `S` forms, `MAXIFS`, `MINIFS`) find what Excel finds. A
  number finds the numbers equal to it to 15 digits and the text that reads as one: `5` and `"5"` find `"05"`, `" 5"`
  and `"5.0"`. Text may start with `=`, `<>`, `<`, `>`, `<=` or `>=`; what follows is a number, `TRUE`, `FALSE` or an
  error (`"#N/A"` finds `#N/A` cells) if it reads as one, else text, matched ignoring case with the wildcards `* ? ~`.
  `<>` finds every cell `=` would not, but text that reads as the number (`"<>5"` finds `"5"`); `<` and `>` find only
  cells of their own kind (`">4"` passes over `"5"`). `""` finds blank cells and empty text, `"="` blank cells only,
  `"<>"` every cell that is not blank. A blank criterion is the number 0; `TRUE` never finds 1. A criterion over 255
  characters is `#VALUE!`. Text that Excel reads by regional settings, a date or an amount of money, in a criterion or
  in a cell a number is looked for in, leaves the formula for Excel to calculate, as below.
- `SUMIF` and `AVERAGEIF` read their sum range from its first cell over the criteria range's size, whatever its own
  (`=SUMIF(A1:A5,"x",B1)` adds up B1:B5), and are recalculated when any of those cells change; the `S` forms want
  ranges of one size (`#VALUE!` otherwise). Their sums are the plain ones, not rounded to 0 as `SUM`'s, and an error
  in a cell found is the result. `AVERAGEIF` that finds nothing is `#DIV/0!`, `MAXIFS` and `MINIFS` 0. A range where
  a criterion is wanted gives the formula's own row of it, as any value does; a constant, an operator or a function
  such as `SUM` where a range is wanted is refused as Excel refuses it (error 1004 as the formula is written), as is
  the wrong number of arguments.
- **Lookups** find what Excel finds. An exact match (`VLOOKUP` and `HLOOKUP` with `FALSE`, `MATCH` with 0) ignores
  case and takes the wildcards `* ? ~` for text; a number never finds text that reads as one, numbers are compared in
  full (not to 15 digits), and a value looked up over 255 characters is `#VALUE!` (but in `XLOOKUP`). An approximate
  match finds the last value at or below the one looked up, the last of equal ones, passing over values of other
  kinds; `MATCH` with -1 the first equal value, else the last above. `XLOOKUP` and `XMATCH` take their match and search
  modes; a binary search finds the first equal value (the last, descending). Over values not in order Excel's answer
  is wherever its halving search lands: MacroPress answers only where it cannot land elsewhere, the value looked up
  above or below them all (`LOOKUP(9.99E+307, A:A)`, `LOOKUP(2, 1/(A:A<>""), B:B)`), and otherwise leaves the formula
  for Excel.
- `INDEX`, `LOOKUP`, `XLOOKUP` and `XMATCH` work an expression they are given out whole in any formula
  (`MATCH(1, INDEX((A1:A9="x")*(B1:B9="y"), 0), 0)`); `MATCH` and `VLOOKUP` take one cell of a range there, as Excel
  does without Ctrl+Shift+Enter, and `CHOOSE` with an array (`CHOOSE({1,2}, B:B, A:A)`) puts its ranges side by side.
- `OFFSET` and `INDIRECT` of an array (`INDIRECT("A"&{1,2,3})`), which is cells for each of its values, stop the run.
- `OFFSET` and `INDIRECT` are worked out again on every change, as in Excel; `INDIRECT` reads A1 or R1C1 text, a
  sheet's name and defined names, and its text naming nothing is `#REF!`. `INDIRECT` to another workbook stops the
  run: whether Excel has it open is not known. A wrong number of arguments, or a constant where `OFFSET` wants a
  reference, is refused as Excel refuses it (error 1004 as the formula is written).
- **Defined names that are formulas** (`OFFSET(Data!$A$1,0,0,Data!$C$1,1)`, `Data!$A$1:INDEX(Data!$A:$A,Data!$C$1)`,
  `SUM(...)`, a constant such as `0.2`) are worked out where they are used, as array formulas are, and again on every
  change. One that comes to cells is a range to formulas, `Range("Name")` and `RefersToRange`; any other names no cells
  (error 1004), and to `INDIRECT` neither does. A name with a relative reference, or of several areas, stops the run.
- **The text of a formula** is kept as Excel keeps what is typed: its functions' names and its references in
  capitals, a sheet's name as the sheet has it (quoted where it could be read as a cell, `'AR2'!A1`), numbers as Excel
  writes them, and no space before a comma. `Formula2` shows a formula written with `Formula` with `@` where it takes
  one value (`=SUM(@A1:A5*2)`), and `Formula` shows one written with `Formula2` without them. Where Excel's choice of
  `@` is not known (a function MacroPress does not model, an array where one value is wanted), reading it stops.
- **Saved**, a dynamic-array formula stays one: one that spills, and one of a single value that takes ranges whole
  (`=SUM(A1:A5*2)` from `Formula2`), which read the other way would take one cell of them. A workbook that has no
  dynamic arrays yet is given the part of the file Excel keeps them in. `@` is saved as Excel saves it.

**Rounding, dates, text and the rest** answer as Excel does (group 2.4 of the [roadmap](roadmap.md)):

- **Rounding**: `ROUNDUP`, `ROUNDDOWN`, `TRUNC`, `CEILING`, `FLOOR` and their `.MATH` and `.PRECISE` forms, and
  `MROUND` work on the number to 15 digits (`=ROUNDDOWN(4.35*100,0)` is 435, `=FLOOR(0.3,0.1)` 0.3); `QUOTIENT` and
  `MOD` on the number as it is (`=QUOTIENT(4.35*100,1)` is 434). `MOD` is the remainder itself, and `#NUM!` once the
  quotient passes about 1.1E+12. A number and a step of other signs are `#NUM!` in `MROUND`; in `CEILING` a negative
  number with a positive step goes up, toward 0.
- **Dates** are serial numbers in Excel's 1900 system, whose 29th of February 1900 (serial 60) `DATE`, `YEAR`,
  `MONTH`, `DAY` and `WEEKDAY` keep; `EOMONTH` and `EDATE` count months by the calendar. `DATE` rolls months and days
  over and reads a year below 1900 as that many after it; a date's time of day is rounded to the second
  (`=DAY(59.99999999)` is 29). `DATEDIF`'s `"md"` goes negative as Excel's does (31 January to 1 March 2015 is -2), and
  `"yd"` counts as Excel's counts; `YEARFRAC` takes its five bases, `DAYS360` the US and European rules, `NETWORKDAYS`
  and `WORKDAY` holidays and, in their `.INTL` forms, other weekends. `HOUR`, `MINUTE`, `SECOND`, `TIME`, `WEEKNUM`,
  `ISOWEEKNUM` and `DAYS` too. Text that Excel reads as a date by regional settings (`=YEAR("2024-01-05")`) leaves the
  formula for Excel.
- The functions that came from the Analysis ToolPak (`EOMONTH`, `EDATE`, `WORKDAY`, `NETWORKDAYS` and their `.INTL`
  forms, `YEARFRAC`, `WEEKNUM`, `MROUND`, `QUOTIENT`, `ISEVEN`, `ISODD`) take text that reads as a number but not
  `TRUE`, and are `#VALUE!` given a range of several cells in a formula that is not a dynamic array
  (`=EOMONTH(A1:A3,0)`), where other functions take the formula's own row of it.
- **Text**: `FIND` (case counts, no wildcards), `SEARCH`, `SUBSTITUTE` (the nth searched for from the character after
  each found: `=SUBSTITUTE("aaa","aa","b",2)` is "ab"), `REPLACE`, `REPT`, `TEXT` (the number formats above, a fill
  giving nothing; text that reads as a number is one, so `=TEXT("007","@")` is "7"; more than four sections is
  `#VALUE!`), `EXACT`, `PROPER` (a letter after anything but a letter in
  capitals: "It'S"), `TEXTJOIN`, `CLEAN`, `VALUE`, `N`, `T`, `UNICHAR` and `UNICODE`. `CHAR` and `CODE` read codes 128
  to 255 as Windows does (Windows-1252), where Excel for Mac reads them as Mac Roman. A result of more than 32,767
  characters is `#VALUE!`.
- **Logic and information**: `IFS` (no condition that holds is `#N/A`), `SWITCH` (compared as `=` compares; then the
  default, or `#N/A`), `IFNA`, the `IS` functions, `ERROR.TYPE`, `TYPE` and `NA`.
- **Statistics**: `MEDIAN`, `MODE` (the first value to reach the count), `LARGE` and `SMALL` (a k with a fraction is
  rounded up), `RANK` in its three forms, `PERCENTILE` and `QUARTILE` in theirs, `STDEV` and `VAR` in theirs, and
  `COUNTBLANK` (which counts `""`). A variance has Excel's last digits: from the sum and the sum of squares, unless
  those cancel to nothing; where the two ways part by more than a last digit, the formula is left for Excel.
- **Finance**: `PMT`, `IPMT`, `PPMT`, `PV`, `FV`, `NPER`, `NPV`, `XNPV`, `SLN`, `SYD`, `DB` and `DDB`, worked out with
  Excel's own arithmetic (a whole power by repeated squaring) to the last digit, all but `PPMT`'s 15th. `IRR`, `XIRR`
  and `RATE` are found by trial, and Excel stops within its tolerance of the rate, where its search took it (two
  guesses give two answers that part in the 10th digit): MacroPress leaves them for Excel, but for cash flows that
  never change sign, which are `#NUM!`.
- **`SUBTOTAL` and `AGGREGATE`** pass over the cells whose formulas call either of them. `SUBTOTAL`'s 1 to 11 pass over
  every hidden row while the sheet is filtered, and none while it is not; 101 to 111 pass over hidden rows always;
  hidden columns count. `AGGREGATE` takes its 19 functions and 8 options, and an array it works out
  (`=AGGREGATE(15,6,A1:A9/(B1:B9="x"),1)`). Hiding or showing a row, or filtering, makes them, and what reads them,
  stale, as a change to a cell they read does.
- **A formula's number format.** Entered in a General cell, a formula takes a format from what it reads, as in Excel, so
  that `Value` reads a `Date` or a `Currency`: the first one met, going through the formula from left to right. That is
  the format of a cell (of a range, its first cell), or a function's own: `DATE` and `TODAY` a date, `NOW` a date and
  time, `TIME` a time, `PMT`, `PV`, `FV`, `NPV` and the like a currency, `IRR` and `RATE` a percentage. So `=A1`,
  `=A1+1`, `=1-A1`, `=A1+B1`, `=SUM(A1:A9)` and `=ROUND(A1,2)` take A1's; `+`, `-`, `SUM`, `AVERAGE`, `MAX`, `MIN`,
  `MEDIAN`, `MOD`, `INT`, `TRUNC` and the `ROUND`s are the only ones that keep a format. Two dates make none (`=A1-A2`
  is a count of days). `*`, `/`, `^`, `&`, `%` and a comparison make none either, and take away what stands around them
  (`=A1*2+B1` is General), up to the end of the function they are in (`=SUM(A1*2)+B1` takes B1's). Any other function
  (`IF`, `ABS`, `VLOOKUP`, `SUMIF`) gives none: `=ABS(A1)` is General and `=ABS(A1)+B1` takes B1's. A name and a
  table's column give none, whatever they stand for. A cell that has a format already changes it as it does for a value:
  one of Excel's own percentages, currencies, dates and the like gives way to a format for something else (a date into
  `0%`), a plain number format (`0.00`) or one made by hand does not. A formula written to several cells at once gives
  them all the format it brings to the first.

**The newer functions** answer as Excel does (group 2.6 of the [roadmap](roadmap.md)):

- **`FILTER`** keeps the rows its include (a column as tall as the array) or columns (a row as wide) says: `TRUE` or a
  number other than 0; a blank is `FALSE`, text `#VALUE!`, an error that error, and an include of another size
  `#VALUE!`. Keeping nothing is `if_empty`, or `#CALC!`. **`SORTBY`** sorts by keys as tall or as wide, given in pairs
  of key and order, ties kept as they were; it and `SORT` put blanks last whichever the order. `SORT` sorts columns,
  and `UNIQUE` finds columns, and the values that stand once only (none is `#CALC!`).
- **`SEQUENCE`** adds its step to the number before it (the ninth of `=SEQUENCE(9,1,0,0.1)` is 0.7999999999999999);
  no rows is `#CALC!`. Worked out for each value of a range, as for its size, each shows its first number.
- **Shaping**: `TAKE`, `DROP`, `CHOOSEROWS` and `CHOOSECOLS` (a number below 0 counts from the end; 0 or past it is
  `#VALUE!`, taking or dropping everything `#CALC!`), `VSTACK` and `HSTACK` (padded with `#N/A`), `TOCOL` and `TOROW`
  (passing over blanks, errors or both), `EXPAND`, `WRAPROWS` and `WRAPCOLS` (padded with `#N/A` or what they are
  given).
- **Text**: `TEXTSPLIT` splits into rows, then each into columns, at the longest delimiter where several match, and
  pads with `#N/A`; `TEXTBEFORE` and `TEXTAFTER` find the nth delimiter from either end (with `match_end` the end of
  the text is one more) and are `#N/A` where there is none. A number is made text first (`=TEXTAFTER(5.25,".")` is
  "25").
- **`LET` and `LAMBDA`**: a name `LET` binds stands for its value in what follows it, a reference for its cells
  (`=LET(r,A1:A6,ROW(r))`), and an error only where it is used (`=LET(x,1/0,5)` is 5). A `LAMBDA` is called as
  `=LAMBDA(x,x*2)(5)`, by the name `LET` gives it, or by a defined name (a `LAMBDA` kept in the Name Manager); given too
  many arguments or too few it is `#VALUE!`, a parameter in `[ ]` may be left out (`ISOMITTED`), and a cell that ends
  on one shows `#CALC!`. Its arguments are the cells they name, so `ROW` of one works. One that calls itself more than
  200 deep stops the run, where Excel goes on to some thousands.
- **`MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL` and `MAKEARRAY`** hand their `LAMBDA` the cells (or rows and columns) of
  a range, and want one value back for each, or the whole is `#CALC!`. `MAP` over arrays of different sizes is `#N/A`
  past the end of the shorter, the `LAMBDA` not called.
- Saved, these keep the prefixes Excel's own file has (`_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)`). `#SPILL!` and `#CALC!` read
  from VBA as `Error 2045` and `Error 2050`.

Formulas can be written and read R1C1 style (`FormulaR1C1`, `Formula2R1C1`): one text written to many cells gives
each its own formula, and a relative reference that runs off the sheet comes round from its other edge, as in Excel.
`Formula` reads R1C1 text too where A1 style cannot (`=R1C1`). An A1 reference given to `FormulaR1C1`, which Excel
turns into a name that cannot exist (`='A1'+1`), stops the run.

A formula using any other function (`CELL`, `INFO`, `FORECAST`, ...), or text that Excel would read by regional
settings (a date, a currency sign) does not stop the run. It is saved without a value, for Excel to calculate, and the
report names it (`FORMULA-NOT-EVALUATED`). A macro that then reads that formula's value does stop, since its value is
unknown.

## Regional settings

Excel reads and writes numbers and dates the way the machine's regional settings say. MacroPress follows US
settings: `.` for decimals, `,` between thousands, and dates month first. Where the result would turn on the
settings, MacroPress either stops (a date typed as text into a cell, a currency sign in text read as a number) or
goes by US settings and says so in the report: a date turned into text is `1/31/2024`, text such as `"1/5/2024"`
given to `CDate` is the 5th of January, and Excel's own short date format is named `m/d/yyyy` and shows dates so.

Where Excel for Windows and Excel for Mac differ, MacroPress follows Windows: `#If Mac` is false, and `DateDiff`
counts the hour and day boundaries crossed.

## Event procedures

Event procedures (`Worksheet_Change`, `Worksheet_SelectionChange`, `Workbook_Open`, ...) do not run. In Excel they run
by themselves, when the workbook opens or when a macro changes its cells. When a workbook has any, the report says so
(`EVENTS-NOT-RUN`), so you can check whether they would have mattered.

## Buttons

MacroPress lists form-control buttons and shapes (or pictures) with a macro assigned, with the caption they show.
ActiveX command buttons are not listed. Any public macro can be pressed by its name, whether a button runs it or not.
