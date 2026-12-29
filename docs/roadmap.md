# Roadmap

What MacroPress should model next, in what order, and what to watch for in each piece.

The list comes from what stops buttons in finance workbooks today: formatting, lookup and conditional-sum functions,
rows and sheets that are inserted or deleted, other workbooks and files, and finding or collecting cells. It is
split into eight groups. Each can be built, checked against Excel and released by itself.

## How the order was chosen

1. **How often it stops a macro.** What recorded macros do in their first lines comes first.
2. **What later groups need.** Showing a number as text (group 4) is needed by `Find`, filters on dates, `TEXT` and
   CSV files. Moving references (group 6) is needed by anything that deletes rows.
3. **How surely it can be checked.** Excel's answers are recorded on a Mac ([tests/parity](../tests/parity)). What
   exists only in Excel for Windows (`Scripting.Dictionary`, `FileSystemObject`, Outlook) cannot be recorded there,
   and waits for a Windows recording.

| # | Group | Stops macros today at | Needs | Size |
| --- | --- | --- | --- | --- |
| 1 | [First lines of a recorded macro](#1-the-first-lines-of-a-recorded-macro) | `.Font`, unless told to pass over it (1.1 to 1.5 are done) | nothing | small, five pieces |
| 2 | [Worksheet functions](#2-worksheet-functions) | nothing known (2.1 to 2.6 are done, `TEXT` by 4.1 and 4.2) | nothing | large, ships in slices |
| 3 | [Finding and collecting](#3-finding-and-collecting) | `Scripting.Dictionary` (the rest is done) | nothing (a Windows recording for `Dictionary`) | medium |
| 4 | [Numbers as text](#4-numbers-as-text) | nothing known (4.1 to 4.4 are done) | 1 | medium |
| 5 | [Appearance](#5-appearance) | `Font`, `Interior`, `Borders`, `ColumnWidth`, `Merge` | 1, 4 | large |
| 6 | [Rows, columns and sheets that come and go](#6-rows-columns-and-sheets-that-come-and-go) | `Sheets.Copy` (6.1, `Insert` and `Delete`, and the rest of 6.2 are done) | 3 for filtered deletes, 5 for copies | very large |
| 7 | [Other workbooks and files](#7-other-workbooks-and-files) | `Workbooks.Open`, `SaveAs`, `Open … For Output`, Outlook | 4, 5, 6 | very large |
| 8 | [Left for Excel, or refused on purpose](#8-left-for-excel-or-refused-on-purpose) | `RefreshAll`, `GoalSeek`, PDF, charts | nothing | small |

Formatting is the most common stopper of all, which is why its two cheap halves are in group 1 (number formats, and a
way to carry on past fonts and colours), while writing fonts, fills and borders into the file waits for group 5.

## Rules for every piece

- **Probes first.** Write the probes, record Excel's answers, then model. A case below marked **probe** is one whose
  answer nobody should assume.
- **Refuse what is not settled**, argument by argument if need be: a method can ship with some of its arguments
  refused.
- **Regional settings**: go by US settings and say so in the report, or stop.
- **A dialog is a question.** Where Excel would ask the user, the run takes an answer (`--answer`) or stops. It is
  never assumed away.
- **The saved copy must carry what the model changed, or the save must stop.** Parts of the file MacroPress does not
  read are copied byte for byte, and must not be left pointing at the wrong cells.
- **One push per piece**: probes, model, [supported.md](supported.md), changelog.

## 1. The first lines of a recorded macro

Five small pieces, in this order. None needs new machinery.

**Status**: done, each piece recorded from Excel first; what they still refuse is in [supported.md](supported.md).
Left open, each with Excel's answer recorded in the parity suite: format codes with letters Excel reads its own way (`abc` becomes `\abbc`); `AutoFill` of text that
counts on (`Item 1`, `Q1`, months, weekdays) and into two directions at once; a cut that moves the end of a range
along it (Excel stretches the range) or part of a range to another sheet (Excel shrinks it); a second `Protect` with
other options and another password, whose recorded answers disagree; for 1.2, values Excel refuses (`Font.Size = 410`,
`Zoom = 9`), widths and heights between 0 and 1 (Excel hides a row given 0.8 points, not one given 1), and `PageSetup`,
whose settings turn on the printer and whose buttons go on to print (group 8).

### 1.1 Setting `NumberFormat`

The model already keeps a number format for every cell, row and column, and the writer already saves a cell's.

- A format does not change what a cell holds. `"@"` on a number leaves a number until it is written again (**probe**).
  A date format makes `Value` a `Date` from then on.
- Excel rewrites what it is given (`"0.00 kg"` may come back as `0.00 "kg"`), and macros compare what they read
  back. **Probe** what `NumberFormat` returns after each kind of code, and which codes are error 1004.
- Whole rows, columns and `Cells`: the format goes to the row or column, not to a million cells. The writer must
  learn to save `<col style>` and `<row s>`, which it does not today.
- A range with several formats reads as `Null`, not as its first cell's.
- A code that equals one of Excel's own formats is Excel's own: [`numfmt.after_entry`](../macropress/numfmt.py)
  decides by it what a later write replaces.
- `NumberFormatLocal`: refuse. `Range.Style = "Comma"`, `"Currency"`, `"Percent"` need named cell styles: **probe**
  what `NumberFormat` reads afterwards.

### 1.2 Carrying on past appearance, when asked to

**Status**: done, the maintainers' answer being yes; recorded from Excel first (81 tests). What it settled: Excel takes
every usual value and refuses those out of range (error 1004, or 9 for a colour index or theme colour past the last);
on a protected sheet all of it is error 1004 unless the protection allows formatting, but for the tab's colour; a width
or height of 0 hides, any other (and `AutoFit`) shows again, though not rows a filter hides; formatting a cell or a
whole row, a row's height and hiding a row count in `UsedRange`, while a column's width, hiding a column and
formatting the whole sheet do not, and a row fitted or shown again leaves it; a number's `Text` turns on its font and
its column's width (`##`), text's does not; `AutoFit` is for rows and columns, and `Range("A1:B3").Columns(2)` is one
column. Found on the way and fixed: `AutoFit` showed nothing again, a hidden row did not count in `UsedRange`, and
`Columns(2)` of a range counted its cells.

Until group 5, a switch (`--skip-appearance`) that lets a run pass statements which only change how a sheet looks.
Off by default. *This one is a decision for the maintainers: it trades a faithful-looking copy for a finished run.*

- Appearance only: `Font`, `Interior`, `Borders`, alignment, `WrapText`, `ColumnWidth`, `RowHeight`, `AutoFit`,
  tab colour, `ActiveWindow` zoom, gridlines and frozen panes, `PageSetup`.
- Not appearance: `NumberFormat` (decides what `Value` and `Text` give), `MergeCells` (decides which cells hold
  values), `Hidden` (filters, copies, `End`), `Locked` (which writes fail on a protected sheet).
- A *read* of anything skipped still stops (`If c.Interior.Color = vbYellow`). Colour-coded inputs are common in
  models, and reading them needs group 5.
- `With Selection.Font … End With` and `Set f = c.Font`: the object must take sets and refuse gets.
- The report says what was dropped, by kind and count. The copy must not pass for a formatted one.

### 1.3 `Protect`, `Unprotect` and `Visible`

- The file holds a hash of the password, in one of two forms. `Unprotect` with a wrong password is error 1004; with
  none, on a sheet that has one, Excel asks for it: a question.
- While a sheet is protected, VBA's writes to locked cells fail too, unless it was protected with
  `UserInterfaceOnly:=True`, and that flag is not saved in the file: a workbook just opened never has it.
- `Locked` is part of a cell's style, inherited from rows and columns like a number format. The reader must take it.
- What protection blocks depends on its options (`AllowSorting`, `AllowFiltering`, `AllowInsertingRows`, …): every
  operation in the model has to ask. `Workbook.Protect` blocks adding, deleting, renaming and hiding sheets.
- Saving a new password needs a salt. Excel's is random; derive ours, so that runs stay repeatable.
- `Protect` on a sheet that is already protected: **probe**.
- `Visible` has three states. Hiding the last visible sheet is error 1004. Hiding the active sheet makes another one
  active: **probe** which. A hidden sheet is read and written as usual.

### 1.4 `FormulaR1C1`

- Forms: `RC`, `R[-1]C`, `RC[2]`, `R5C3`, mixed `R5C[1]`, whole rows and columns (`R[-1]`, `C`), ranges, sheet
  names in front, inside functions. Text in quotes is left alone.
- Functions that begin with R or C (`ROUND`, `COUNT`) and defined names such as `RC_Total` are not references.
- Reading gives the A1 formula relative to the cell, with `R[0]C[0]` written `RC`.
- One text written to many cells is the whole point: each cell gets its own A1 formula.
- A reference that leaves the sheet (`R[-1]C` in row 1): **probe** (error 1004, or wrapping round).
- Excel takes some R1C1 text through `Formula` and some A1 text through `FormulaR1C1`: **probe** both.
- `FormulaR1C1Local`, `FormulaArray`: refuse.

### 1.5 Filling

`FillDown`, `FillRight`, a copy onto a range larger than what was copied, `AutoFill`, `Cut`.

- `FillDown` copies the first row into the rest: formulas moved, values copied, number formats too. On one row it
  fills from the row above (**probe**). On a filtered range: **probe** whether hidden rows are filled.
- A copy onto a larger range: one cell fills all of it; a block tiles a range that is a multiple of its size;
  otherwise **probe**. This removes today's refusal ("pasting 1x1 copied cells into …, another size").
- `AutoFill`: the destination must include the source. Formulas always fill as formulas. For values the default
  depends on what is there: one number is copied, two make a series, dates count on, `"Q1"` and `"Item 1"`
  count on, and month and weekday names follow lists kept on the machine. Model copies and formulas; refuse series
  until each kind is probed, and lists for good.
- `Cut` is not a copy and a clear: formulas elsewhere that read the moved cells follow them, and formulas that read
  cells the move overwrote become `#REF!`. Names follow too.
- What `PasteSpecial` still refuses: `Transpose`, `SkipBlanks`, and `Operation` (**probe** what multiplying onto a
  formula leaves).

## 2. Worksheet functions

In formulas, and from VBA. Large, but it ships in slices; each slice is a family of functions and its probes.

### 2.1 Groundwork

**Status**: done, recorded from Excel first. What it settled: a range where one value is wanted gives the formula's
own row or column (in `Formula`), every range is an array (in `Formula2`); array constants stay arrays; `SUMPRODUCT`
works on arrays and does not round a sum that all but cancels; `IF`, `INDEX` and `XLOOKUP` hand back cells, `IFERROR`
values; `Formula2` shows `@` where a `Formula` formula takes one value. Left open: where Excel puts `@` around a
function MacroPress does not model, and arrays of more than two whole columns.

- **Arrays in arithmetic.** `SUMPRODUCT((A1:A9="x")*B1:B9)` needs `=`, `*` and the rest to work cell by cell. Today
  the evaluator refuses a range where one value is wanted.
- **Which functions make their arguments arrays.** Checked already: in a formula that is not a dynamic array,
  `=SUM(F1:F3*2)` and `=MAX(F1:F3*2)` take only the formula's own row of `F1:F3`, while `SUMPRODUCT` takes it all.
  That needs a table, per function and argument, and probes to fill it. `Formula2` evaluates everything as arrays.
- **Array constants** (`{1,2;3,4}`), with text and logical values passed over as they are in a range.
- **The formula's own cell.** `ROW()`, `COLUMN()` and taking one cell of a range need the evaluator to know where
  the formula is. It is told nothing today.
- What is already settled applies everywhere: comparison to 15 digits, the sum that all but cancels, text and
  logical values counted where written and passed over where read, an empty argument as 0.

### 2.2 Conditional sums and counts

`SUMIF(S)`, `COUNTIF(S)`, `AVERAGEIF(S)`, `MAXIFS`, `MINIFS`.

**Status**: done, recorded from Excel first, in formulas and from `WorksheetFunction`. What it settled: `5`, `"5"`
and `"05"` all find the number 5 and the text `"05"`, `" 5"`, `"5.0"`; `"<>5"` finds that text all the same, and
`">4"` passes it over. Text is compared to 15 digits as the number it reads as, so the account numbers
`"1234567890123456"` and `"1234567890123457"` are found by either, as Excel finds them. `"TRUE"` finds `TRUE`, never
the text or 1; `"#N/A"` finds the error; a blank criterion is 0; `"="` finds blank cells, `""` empty text as well.
Sums are not rounded to 0 as `SUM`'s are. A range where a criterion is wanted gives the formula's own row (and
`#VALUE!` outside it, which finds only `#VALUE!` cells). Left open: text that reads as a date or money, in a
criterion or in a cell a number is looked for in, which is read by regional settings.

- A criterion is a value, or an operator and a value: `">5"`, `"<>"` (not blank), `"="` (blank), wildcards
  `* ? ~` for text, no regard to case.
- A number and text that reads as that number count as the same (`5` finds `"5"`). **Probe** the borders: `"05"`,
  `"5.0"`, `" 5"`.
- Numbers longer than 15 digits are compared by their first 15: account numbers held as text can be counted as
  equal when they are not. Reproduce it or refuse it; do not fix it.
- Dates in a criterion's text (`">1/5/2024"`) are read by regional settings: refuse.
- `SUMIF`'s sum range may differ in shape (its top-left cell and the criteria range's size are used). `SUMIFS`
  needs equal shapes, or `#VALUE!`.
- Whether `>` compares numbers with numbers only, as it does in a filter: **probe**. Blank cells, formulas that give
  `""`, errors in the range, criteria over 255 characters, no match in `AVERAGEIF` (`#DIV/0!`).
- Does the total go to 0 where a `SUM` would (the sum that all but cancels)? **Probe**.

### 2.3 Lookups

**Status**: done, recorded from Excel first, in formulas and from `WorksheetFunction`. What it settled: an
approximate match finds the last of equal values, and passes over values of other kinds; `MATCH` with -1 finds the
first equal value, else the last above; a binary `XLOOKUP` the first equal value (the last, descending). Numbers are
matched in full, not to 15 digits. `INDEX`, `LOOKUP`, `XLOOKUP` and `XMATCH` work an expression out whole without
Ctrl+Shift+Enter, `MATCH` and `VLOOKUP` do not; `CHOOSE({1,2}, …)` puts ranges side by side. VBA hands a `Date` to
a lookup as text. Left open: unsorted data, where Excel's answer is wherever its search lands (answered only where it
cannot land elsewhere); which of several equal values a binary search for the next value finds; `INDIRECT` to
another workbook, which may or may not be open.

- **Exact match has wildcards** in `VLOOKUP` and `MATCH` when the value looked up is text (`XLOOKUP` only when
  asked). Today's compare plainly, so `VLOOKUP("a*", …, FALSE)` may already differ from Excel: check that first.
- **Approximate match** bisects, and on data that is not sorted the answer is wherever the bisection lands.
  Recommended: answer when the column is sorted, stop when it is not. Duplicates and mixed types: **probe**.
- A number never matches text that reads as one. A value looked up that is longer than 255 characters is `#VALUE!`.
- `HLOOKUP`, `LOOKUP` in both forms, `MATCH` with -1, the modes of `XLOOKUP` and `XMATCH`, `CHOOSE` and `INDEX`
  handing back cells rather than values (`SUM(INDEX(…):INDEX(…))`).
- `OFFSET` and `INDIRECT` read cells no one can name beforehand: they recalculate on every change, as they do in
  Excel. `INDIRECT` to a closed workbook is `#REF!`.

### 2.4 Rounding, dates, text, the rest

**Status**: done, recorded from Excel first, in formulas (from VBA is 2.5). What it settled: `ROUNDUP`, `FLOOR` and
the like work on the 15-digit number, `QUOTIENT` and `MOD` do not, and `MOD` is the remainder itself, `#NUM!` past a
quotient of 1.1E+12 to 1.2E+12. `DATEDIF`'s `"md"` goes past the end of the month before the end date and comes out
negative, and its `"yd"` moves the start into the end's year, or the end into the year after the start's. A date's time
is rounded to the second. The functions from the Analysis ToolPak refuse `TRUE` and a range of several cells.
`SUBTOTAL`'s 1 to 11 pass over every hidden row while the sheet is filtered, none while it is not. Excel raises to a
whole power by repeated squaring, which its finance functions' last digits show, and works out a variance from the sum
of squares unless that cancels. A formula entered in a General cell takes a format from `DATE`, `PMT`, `IRR` and the
like, through `ROUND`, `SUM` and `+`. The file keeps `_xlfn.` before the 2010 and 2013 names, not before
`ISO.CEILING` or the `.INTL` ones. Left open: `IRR`, `XIRR` and `RATE`, whose answers stop within Excel's tolerance
wherever its search took them (refused, but for cash flows that never change sign); `PPMT`'s 15th digit; the format a
formula takes from the cells it reads (group 4); fractional periods in `DB` and `DDB`; text that reads as a date.

- **Rounding**: `ROUNDUP`, `ROUNDDOWN`, `TRUNC`, `MROUND`, `CEILING`, `FLOOR` and their newer forms work on the
  15-digit number (checked for four of them); `MOD` does not. Signs in `CEILING` and `FLOOR`: **probe**.
- **`SUBTOTAL` and `AGGREGATE`** pass over rows a filter hides, and with 101 to 111 rows hidden by hand; they pass
  over other `SUBTOTAL`s. Hidden rows become an input of a formula: hiding or showing a row must make these
  formulas stale, which the index of readers in [book.py](../macropress/excel/book.py) does not know about yet.
- **Dates**: `DATE` (years below 1900, months that overflow), `EOMONTH`, `EDATE`, `DATEDIF` (its `"md"` is known to
  be wrong: reproduce it), `WEEKDAY`, `WEEKNUM`, `NETWORKDAYS`, `WORKDAY`, `YEARFRAC` and its five bases, `DAYS360`.
  Excel's 1900 has a 29th of February. `DATEVALUE` reads text by regional settings: refuse.
- **Text**: `FIND`, `SEARCH`, `SUBSTITUTE`, `REPLACE`, `TEXTJOIN`, `PROPER`, `EXACT`, `REPT`. `CHAR` and `CODE`
  differ between Windows and Mac: follow Windows, and expect the Mac recording to disagree. `TEXT` is group 4.
- **Logic and information**: `IFS` (no match is `#N/A`), `SWITCH`, `IFNA`, `ISERROR`, `ISNA`, `COUNTBLANK` (counts
  `""`), `LARGE`, `SMALL`, `RANK`, `MEDIAN`. `CELL` and `INFO` depend on the machine: refuse. `RAND`: refuse.
- **Finance**: `PMT`, `IPMT`, `PPMT`, `PV`, `FV`, `NPER` are closed forms (a rate of 0 is its own case). `IRR`,
  `XIRR` and `RATE` are found by trial: Excel's first guess, its number of tries and its tolerance decide which
  answer comes back and when `#NUM!` does. Model what probes pin down, and stop where ours does not settle the way
  Excel's does (cash flows that change sign more than once). `NPV` discounts from the first period, `XNPV` from the
  first date. `DB` rounds its rate to three decimals.

### 2.5 From VBA

**Status**: done, recorded from Excel first. What it settled: of the functions MacroPress calculates, 46 VBA cannot
reach by name (error 438: `Len`, `Year`, `Abs`, `Mod`, `If`, `IfS`, `Switch`...). A wrong number of arguments is error
1004, through `Application` too. `Application.X`, and `WorksheetFunction` held in an `Object`, take VBA's values as a
formula takes them (`TRUE` is 1, a range for one value is gone through value by value); `WorksheetFunction.X` written
out turns them into the types its parameters are declared as first (`TRUE` is -1, a range for one value error 13,
`TextJoin` of several texts the last of them, on the Mac). `Empty` is an argument left empty. A row comes back in one
dimension. `Transpose` reads `Value2` and hands numbers back as `Double`s, text of 300 characters whole. `Evaluate`
works a formula out whole, a reference is a `Range`, text longer than 255 characters `#VALUE!`. Left open: which of
the two a `WorksheetFunction` call is, which the object does not tell (refused where they part); `Transpose` of one
value; Excel for Mac names a Variant array `V()` where Windows names it `Variant()`.

- `WorksheetFunction.X` raises error 1004 where the function gives an error. `Application.X` returns the error
  value, which is what `IsError(Application.Match(…))` relies on. Both are needed.
- Arguments follow the rules checked for `Sum`, `Max` and `Min`: a value alone counts as one written in a formula,
  a range or an array as cells. A VBA array of one dimension is a row.
- Results come back as `Double`, `String`, `Boolean`, or an array that starts at 1 (`Transpose`, `Index(a, 0, 2)`).
  `Application.Transpose` has limits on size and on the length of text on Windows: **probe** on the Mac.
- `WorksheetFunction.Round` is not VBA's `Round`.
- `Evaluate` and `[…]` beyond a plain reference: a formula in text, read against the active sheet.

### 2.6 Newer functions

**Status**: done, recorded from Excel first (42 tests), and a copy MacroPress saved opened in Excel to the same values.
What it settled: `FILTER` takes an include as tall or as wide as the array, a blank in it `FALSE`, text `#VALUE!`;
`SEQUENCE` adds its step; `SORTBY` wants its keys and orders in pairs (one left without its order is refused as it is
entered) and keys all one way; `TEXTSPLIT` splits at the longest delimiter that matches; a name may be bound that is
written like a cell (`=LET(A1,1,A1)` is 1); an error a `LET` name holds counts only where the name is used; `LAMBDA`'s
arguments, and the values `MAP`, `REDUCE`, `SCAN`, `BYROW` and `BYCOL` hand on, are cells where they are given cells;
`MAP` pads with `#N/A` without calling its `LAMBDA`; an optional parameter left empty is omitted, and blank where used;
the file keeps `_xlpm.` before a bound name and `_xlop.` before an optional parameter where it is bound. Left open: a
`LAMBDA` calling itself more than 200 deep (Excel goes on past 5,000 and gives `#NUM!` by 10,000), `RANDARRAY`, an array
given for a count (`=TAKE(A1:B6,{1,2})`), and a delimiter whose matches overlap.

`FILTER`, `SEQUENCE`, `LET`, `LAMBDA` and its helpers (`MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`), and
the functions that shape arrays (`TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `VSTACK`, `HSTACK`, `TOCOL`, `TOROW`,
`TEXTSPLIT`, `TEXTBEFORE`, `TEXTAFTER`). Workbooks made in Excel 365 lean on them. A formula using one is saved
without a value today, for Excel to calculate, so a macro or an agent that reads it cannot see what it gives.

- The file keeps them with prefixes: `_xlfn.`, `_xlfn._xlws.` (`FILTER`, as `SORT` already is), and `_xlpm.` before
  each name `LET` and `LAMBDA` bind. Read and write all three.
- `FILTER` that keeps nothing and has no `if_empty` is `#CALC!`. An `include` of another size than the array:
  **probe**.
- `LET` and `LAMBDA` names belong to the formula, and hide a defined name of the same name. A `LAMBDA` kept as a
  defined name is called like a function and may call itself: how deep before Excel gives up, **probe**.
- All of it is in Excel for Mac, so it can be recorded there.

## 3. Finding and collecting

### 3.1 `Find`, `FindNext`, `Replace`

**Status**: done, recorded from Excel first (19 tests). What it settled: Excel keeps `LookIn`, `LookAt` and
`SearchOrder` (not `MatchCase`), and `Replace` sets them too, `LookIn` to formulas; rather than assume a fresh Excel's,
a `Find` that leaves out one the run has not set is answered where every value finds the same cell. `xlValues` reads
what a cell shows, `####` too (a number or date in a narrow column is not found), and passes over hidden rows and
columns; `xlFormulas` reads the formula bar (`50%`, a date as typed) and passes over only the rows a filter hides. `""`
finds a cell showing nothing, `*` never. A single cell is searched alone; an `After` outside the range or of several
cells is error 13. `Replace`'s `*` takes the shortest match. Left open: a date to find, or in the formula bar; `""`
among empty cells; `Replace` over rows or columns hidden by hand, or of text that may match nothing; comments.

- **Arguments left out are remembered** from the last `Find`, by the macro or by the person at the keyboard:
  `LookIn`, `LookAt`, `SearchOrder`. A run has no keyboard before it. Recommended: use the settings of a fresh Excel
  (**probe** them) and say so in the report whenever a macro leans on them.
- The search starts *after* the `After` cell, which is the top-left cell when left out, so that cell is found last.
  Searching backwards from it reaches the last cell first: this is the usual way to find the last used row
  (`Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious)`).
- `LookIn:=xlFormulas` reads formula text and constants as typed. `xlValues` reads what cells show, which for dates
  and formatted numbers needs group 4: until then, stop at those cells.
- With `xlValues`, cells in hidden rows are reportedly not found; with `xlFormulas` they are. **Probe**: it matters
  after every filter.
- Whole cell or part of it, wildcards, case, a number or a `Date` as the thing to find (**probe**; refuse dates).
- Nothing found gives `Nothing`, and `.Row` on it is error 91, as members of `Nothing` already are.
- `FindNext` goes on from a cell with the same settings; loops stop by comparing addresses.
- `Replace` writes each cell again as if typed, so it can turn text into a number or break a formula (**probe**).

### 3.2 Ranges of several areas, `Union`, `SpecialCells`

**Status**: done, recorded from Excel first (36 tests). What it settled: `Union` joins an area to the one added last
that makes a rectangle with it and moves the two to the end, while `SpecialCells` builds its areas from the last cell
back, joining the area there longest, and orders them by their last row; a copy of several areas, or of a filtered
range, pastes values and formats, never formulas; `Hidden` is set only through `Rows`, `Columns`, `EntireRow` or
`EntireColumn` (`Range("7:7").Hidden` is error 1004); `SpecialCells` on one cell means the whole sheet, but for visible
cells only where something is hidden; the last cell stays where cleared cells were until `UsedRange` is read, and moves
up from a hidden row. Left open: a copy of areas in a grid or that overlap; how Excel picks between two areas to join
where it matters; `SpecialCells` of comments, validation and conditional formats, of a range whose areas overlap where
a cell met twice matters, and of blanks before the used range is settled; `Delete` of what they find (group 6).

- `Areas`, `Count` (cells in two areas count twice), `Address`, the order of `For Each`.
- `Rows.Count`, `Row` and reading `Value` give the *first area only*. Macros lean on this without knowing
  (`visible.Rows.Count`). Writing `Value` reaches every area.
- `Copy` works when the areas share their rows or their columns, and pastes them closed up: that is how visible rows
  of a filtered list are copied. Any other shape is error 1004.
- `Union` of ranges that touch or overlap: **probe** what `Address` and `Count` give.
- `SpecialCells`: visible cells, blanks, constants and formulas by kind of value, the last cell. None found is error
  1004, which macros catch. It looks no further than the used range. On a single cell it means the whole sheet.
  A formula that gives `""` is not blank.

### 3.3 `Collection`, `Dictionary`, `RemoveDuplicates`

**Status**: `Collection` done, recorded from Excel first (15 tests). What it settled: any item asked of an empty
collection, by number or key, is error 5, and so is `Before` or `After` there; a number with a fraction rounds to
even, `True` and `Empty` are numbers (error 9) and `Null` error 13; keys compare as `casefold` does for ASCII and
Latin-1's letters (`É` is `é`, `ß` is `ss`, `æ` is not `ae`, `co-op` is not `coop`); `c(1) = 5` is error 438 even
where the item is a `Range`, while `c.Item(1) = 5` gives a `Range` item the value and is error 451 for any other;
`For Each` takes the item it goes to next before the body runs. Left open: keys with other characters; a `For Each`
that removes the item it goes to next; `Add` with two things wrong at once.

`RemoveDuplicates` done, recorded from Excel first (9 tests). What it settled: rows are the same where each column
given is; text compares as `casefold` does (`ß` is `ss`, accents and marks count), `TRUE` as the text `TRUE`; a number
is the same as the same value shown the same way (`5` as `0.00` and as `#,##0.00`), never as text, `0.3` not as
`=0.1+0.2`; a blank cell as a blank alone, an error as the same error. The rows kept are written again from the top,
formulas moved as copies, references from elsewhere left as they were (as `Sort`, not as `Delete`), and the rest of
the range is cleared as `Clear` clears it, General and locked even in a formatted column; `Header` left out is `xlNo`.
Excel for Mac had quit twice on earlier probes, both times after `Columns` was given an array variable as it stands
(which VBA passes by reference) and an array of `Long`s, among calls no macro makes; with those left out it answered
every call. Left open: the calls it quit on; hidden rows, protection, merged cells and tables; a range of one cell;
one number in two formats not yet written out (dates, group 4); whole columns that start empty or are formatted whole.

- **`Collection`** is VBA's own and can be recorded on a Mac. It counts from 1. Keys are text, compared without
  regard to case. A key used twice is error 457, a key not there error 5, an index out of range error 9: the usual
  way to build a list without repeats is to add under `On Error Resume Next`, so the numbers matter.
  `Dim c As New Collection` comes back to life when used after `Set c = Nothing`.
- **`Scripting.Dictionary`** does not exist on a Mac, so nothing about it can be recorded there. Reading a key that
  is not there *adds* it. `Add` twice is error 457. Keys compare exactly unless `CompareMode` says otherwise, `1`
  and `"1"` are two keys, and a `Range` used as a key is the cell, not its value. `Keys` and `Items` count from 0,
  in the order added. It stays refused until someone records it on Windows.
- **`RemoveDuplicates`**: which columns, whether there is a header (`xlGuess`: refuse, as `Sort` does), the first of
  each kept. **Probe**: no `Columns` given; `a` against `A`; `1` against `"1"`; the same number in two formats;
  hidden rows; formulas whose rows move up. Cells outside the range do not move.

## 4. Numbers as text

One reader of number formats, used by `Range.Text`, filters, `Find` and the `TEXT` function:
[`showing.py`](../macropress/showing.py). VBA's `Format` reads a format string its own way and has its own:
[`vbaformat.py`](../macropress/vbaformat.py). It ships in pieces: 4.1 numbers, 4.2 dates and times, 4.3 VBA's `Format`, and
4.4 the format a formula takes from the cells it reads.

**Status**: 4.1 done, recorded from Excel first (32 tests). What it settled: a number that shows as zero takes no minus
(`-0.001` under `0.00` is `0.00`), but the format's negative section keeps its own (`-0.4` under `0;(0)` is `(0)`); a
section whose condition holds for negative numbers alone (`[<0]`) writes no minus, any other does; a number no
condition covers shows as General when the format has one section; General rounds to 9 decimals from 0.0001 up and
turns to an exponent below it, unless 9 decimals show all of the number; `##0.0E+0` steps its exponent by three;
`TEXT` gives a space for `_x` and nothing for `*x`; a filter's wildcard never finds a number, and its `<>` goes by a
number's value. Left open: fractions, `[Color10]` (`TEXT` refused it on the Mac that recorded, whose region is not
the US), and a filter for an amount with a `$` (found nothing there, where `$` is not the region's sign).

4.2 done, recorded from Excel first (143 tests). What it settled: an hour makes the next `m` minutes whatever stands
between them (`h d/m`), a second the `m` just before it; a time is rounded to the second, or to the decimals shown,
before it is cut off; which way an exact half second goes turns on the number's last binary digits (0.5 s and 1.5 s
go up, 2.5 s down), so those stop; a filter's date after `>`, `<` or `<>` is read month first even where the region
writes days first, but Excel's own `d-mmm-yy` and `d-mmm` are filtered as the region writes them, not as the cell
shows them; a `Date` with a time given to a filter found nothing in any format. Left open: other languages, a date
without its year in a filter (Excel fills in today's), and columns only just wide enough.

4.3 done, recorded from Excel first (72 tests), and compared with its answers to thousands of random format strings
besides. What it settled: the first place, date letter or `@` in a format makes all of it, later sections
included, a format of numbers, of dates or of text, and the marks of the other two kinds stand for themselves; a comma
divides by a thousand only among the whole places, so `0.0,,` does not; a number that rounds to zero is shown by the
zero section, or with no minus; an `E` at the very end shows nothing; an `m` is minutes only straight after an hour,
never before a second (`mm:ss` gives the month); an `AM/PM` changes the hour just before it and those after it, not an
earlier one; half a second is added to a time and the rest cut off, in Double; and with `vbFirstFourDays` the first day
of a leap year's first week, when it falls in December, is said to be in week 53. Left open: places after an exponent,
hours with two `AM/PM`, and text the machine's settings decide (`"$5"`, `"1.2.3"`).

4.4 done, worked out from Excel's formats for some 138,000 formulas. What it settled: Excel goes through a formula in
the order it works it out, carrying one format along, and the first one met stays (`=A1+B1` takes A1's); a date alone
gives way, to a second date, which leaves none; `*`, `/`, `^`, `&`, `%`, `@` and comparisons block it, before and after
them, up to the end of the function they are in; `SUM`, `ROUND` and nine more hand it on, and any other function puts
back the one carried when it began. A format counts as a date when any of its sections shows a day, a month or a year.

- **Sections**: positive; negative; zero; text. Conditions (`[>=100]`). Colours, which text ignores. A format with
  one section adds the minus sign; one with a negative section does not.
- **Digits**: `0`, `#`, `?`; a comma between them for thousands; *a comma after them divides by a thousand*
  (`#,##0,` and `0.0,,"M"` are everywhere in finance); `%` multiplies by 100; `E+00`; fractions.
- Rounding is half away from zero, on the 15-digit number. A small negative under `0.00`: **probe** (`-0.00`).
- **Literals**: `"text"`, `\x`, bare characters, `_x` (a space as wide as x). `*x` fills the cell's width, which
  no text can show: stop.
- **Dates and times**: `m` is minutes straight after `h` or straight before `s`, and months otherwise.
  `mmm`, `mmmm`, `ddd`, `dddd` in English under US settings; a format that names another language (`[$-407]`): stop.
  `AM/PM`, `[h]`, `ss.00`. Day 0 is the 0th of January 1900, day 60 the 29th of February 1900, and a negative day
  shows as `####` whatever the width.
- **General**: at most 11 characters, then rounding or an exponent. Finish the rules that `shown` stops at.
- **Width** still decides `Range.Text` alone: a number that does not fit is rounded or shows `####`. Keep stopping.
- **`TEXT()`** uses the same codes. What it does with `_x` and `*x`: **probe**.
- **`Format()`** is its own dialect: `n` for minutes, named formats (`"Currency"`, `"Percent"`, `"Short Date"`,
  `"Yes/No"`), `q`, `w`, `ww`, `y`, and `<`, `>`, `@`, `&`, `!` for text. Named formats and separators go by US
  settings.

## 5. Appearance

- **A style is a combination** of number format, font, fill, border, alignment and protection, kept once in the
  file. Changing one of them over a range must keep each cell's others. Combinations are counted and shared, or the
  file's table of styles grows without end.
- **Rows, columns and the whole sheet** take their style themselves, as number formats do.
- **Reading comes with writing.** `Interior.Color`, `ColorIndex` and `Font.Color` of cells already in the file need
  the workbook's theme and its tints, and its palette of 56 colours, which a workbook may redefine. A colour is a
  `Long` with blue first. A range of mixed values reads as `Null`.
- Conditional formatting changes what is seen, not what `Interior.Color` returns. `DisplayFormat`: refuse.
- **Borders**: the edges and the inside lines of a range are edges of its cells. Line style and weight together
  pick one of the file's border styles. Two cells share an edge: **probe** what the neighbour reads.
- **Widths**: a column's width is counted in digits of the workbook's default font, and the file stores it with the
  cell's padding. Keep a table for the usual fonts, and stop for others. Row heights are in points.
- **`AutoFit`** needs the width of text in a real font, which is not to be had here. It never changes a value, and
  what it does show (hidden rows and columns shown again) is modelled since 1.2. A column fitted to some of its cells
  may be too narrow for the others, so `Range.Text` there stays unknown.
- **Merged cells**: only the top-left value is kept, and Excel asks first when others hold data: a question.
  `MergeArea`, `UnMerge`, `Merge Across`. Reading the other cells gives `Empty`; writing them: **probe**. Sorting
  over merged cells of different sizes is an error.
- **The view and the page**: frozen panes, zoom, gridlines, tab colour, `PageSetup` (the print area is a defined
  name). All of it is state in the file. `PrintOut`: refuse.
- `ClearFormats`. And everything that moves cells must now carry their look: copy, fill, sort, insert, delete.
- **A copy carries more than the look**: the source's data validation and conditional formats go with it, as in
  Excel. Today a paste brings values, formulas and number formats, and the target keeps the rest of its own.
- **Checking the writer**: besides probes that set and read back, have Excel open MacroPress's saved copy and read
  the same properties.

## 6. Rows, columns and sheets that come and go

The largest piece. Both halves change the saved file's structure, which the writer avoids today.

### 6.1 `Insert` and `Delete`

- **What moves**: values, formulas and formats below or to the right; merged areas; hidden rows and row heights;
  the AutoFilter's range; tables; spills; the selection. Whole rows and columns, or only the cells of a range, with
  `Shift`. With `Shift` left out Excel decides by the range's shape: **probe** the rule.
- **What follows**: references to moved cells, in formulas on every sheet and in defined names. A reference into
  deleted cells becomes `#REF!` in the formula's text. A range loses the rows deleted inside it and gains the rows
  inserted inside it; an insert at its first row moves it; an insert just below its last row does not stretch it.
  `A:A` does not change when rows do. A reference held in text (`INDIRECT("A5")`) does not follow.
- [`shift_formula`](../macropress/excel/addresses.py) moves references as a copy does and refuses one pushed off
  the sheet. This needs the other kind of move, by where the insert is, and `#REF!`.
- **What Excel refuses**: pushing cells that are not empty off the sheet, part of an array formula, part of a merged
  area, a protected sheet.
- **With a filter on**: **probe** `Rows("2:100").Delete` and the delete of visible cells' rows. They differ.
- **Loops**: macros delete from the bottom up. One that goes from the top down skips rows in Excel, and must skip
  the same rows here.
- `Insert` puts in the copied cells when something has been copied, not blank ones. `CopyOrigin` picks the format.
- **The saved copy**: rows are renumbered, and every part that names cells is rewritten or the save stops: merged
  cells, conditional formats, validation, hyperlinks, the filter, tables, names, the anchors of buttons and shapes,
  notes, chart series, pivot sources, anything in an extension list. Start with the known ones and stop when a part
  not understood names the sheet, as the check for renamed sheets does today.
- **Speed**: ten thousand rows deleted one at a time must not rewrite every formula each time.

**Status**: done, recorded from Excel first (222 tests, with defined names that are formulas, what counts in the
used range, and lists in formulas that are not dynamic arrays). What it settled: with
`Shift` left out cells move the way there is something to move, and by the range's shape only where both ways have some;
under a filter a delete of rows, or of cells that others close up from below, takes the whole of each row shown; a
reference only part of whose breadth moves stays as it is; a name's reference without its `$` does not follow; all of a
table's rows deleted leave it one, blank. The saved copy is made by the same changes on every part of the file that
names a cell, and was compared with Excel's own copies after 172 inserts and deletes. A column whose width is not the
sheet's, once hidden, counts in the used range where it was and where it is now. Left open: `Insert` of copied cells, a new
column or a calculated column in a table, cells that move part of a table or, with alerts on, of a merged area, and
rules that read the cell to their left where the change splits them.

### 6.2 Sheets

- `Sheets.Add`: before the active sheet unless told, and it becomes the active one. The name it gets comes from a
  counter Excel keeps while it is open: **probe** what a fresh workbook gives. Excel must still open the copy when
  the VBA project has no module for the new sheet: check by opening it.
- `Copy` inside the workbook: the name `Name (2)`, names that belong to the sheet, tables renamed, buttons with
  their macros, and the sheet's own code. Copying code means rewriting the VBA project: stop when the sheet has
  any. With no destination it makes a new workbook (group 7).
- `Move`: names that belong to a sheet are stored by its position, and must be renumbered.
- `Delete` asks first unless `DisplayAlerts` is off: a question. The last visible sheet cannot go. References to it
  become `#REF!`. Which sheet is active afterwards: **probe**.
- **Names**: `Names.Add`, `Range.Name =`, for the workbook or for one sheet; names that look like cells are
  refused; a formula that was `#NAME?` comes right when its name appears.
- **Tables** afterwards: `ListRows.Add`, `DataBodyRange` (`Nothing` when empty), columns that fill themselves.

**Status**: done but for `Copy`, which waits for group 5; recorded from Excel first (220 tests). What it settled: the number
in a new sheet's name goes up with every sheet added and is not used again; `Count:=3` puts the sheet made last first;
a new sheet is taken by Excel with no module for it in the VBA project; the sheet shown to the right of a deleted one is
active next; `=Gone!A1` becomes `=#REF!A1`, and a name for it `=#REF!$A$1`; a name used before it is made comes right,
also inside `IFERROR` and `INDIRECT`; a workbook's name given again while the active sheet has its own by that name is the
sheet's. A table grows when a macro writes below or beside it, as when a user types there. References that end on its last
row and start on its header or first row take in a new one, in formulas, names, charts and rules, each in its own way; a
formula put alone in an empty column fills it. The saved copies were compared with Excel's own, and opened in it. Left
open: `Resize`, `Unlist`, making a table, adding or deleting its columns by name, and its filter.

## 7. Other workbooks and files

**First decide what a run may touch.** Recommended: nothing, unless a folder is given (`--files DIR`). Paths a macro
names are looked up inside it, `ThisWorkbook.Path` is that folder, and a path that leads out of it stops the run.
Files written go to their own folder and are listed in the report. No network paths, and no file given to a run is
ever changed.

- **Which workbook is active.** Once a second one is open, every `Range` and `Sheets` with no workbook in front
  goes to the active one. Macros rely on what `Open`, `Add`, `Activate` and `Close` leave active: **probe** each.
- **`Workbooks.Open`**: links may be updated (Excel asks unless told: a question), a password, read-only. A `.csv`
  is read as typed text, by regional settings: numbers by the rules already checked, dates refused, which stops most
  CSVs. That needs a rule of its own. `.xls` and `.xlsb`: refuse. A workbook's `Workbook_Open` runs when it is
  opened.
- **`Workbooks.Add`**: how many sheets depends on a setting of the machine. Say which is assumed.
- **`SaveAs`**: the format by number or by extension; saving macros into an `.xlsx` drops them and asks first; a
  CSV is the active sheet only, as its cells *show* (group 4); writing over a file asks. `Close` with changes
  unsaved asks. All questions.
- **A writer for new workbooks.** Today's writer changes a copy of the original. A workbook made by `Add` has no
  original.
- **Between workbooks**: copies carry formats and names across. Formulas that read another workbook are stored with
  the values last seen, and use those while it is closed. `UpdateLinks`, `BreakLink`: refuse at first.
- **VBA's own file statements**: `Open … For Input/Output/Append`, `Print #`, `Write #` (which quotes text and
  writes dates and logical values its own way), `Line Input #`, `EOF`, `FreeFile`, `Dir` in a loop (the order is
  the file system's), `Kill`, `Name`, `MkDir`. Text is in the machine's code page, with Windows line ends.
  `FileSystemObject`: needs a Windows recording.
- **Asking for a file** (`GetOpenFilename`, `FileDialog`): a question, answered with a path.
- **PDF and printing**: drawing a sheet as Excel does is out of reach. Stay refused, and put the request in the
  report (which sheet, which file) for whoever has Excel.
- **Mail**: never sent. Model enough of Outlook's objects to *keep* a message (to, subject, body, attachments) and
  list it in the report as not sent. Windows only, so it cannot be recorded on the Mac.
- **Queries, databases, the web**: refused.

## 8. Left for Excel, or refused on purpose

- **PivotTables** (`RefreshTable`, `PivotCache.Refresh`, `RefreshAll`). Refreshing one here would mean writing
  Excel's pivot engine. Instead: mark the pivot's cache to refresh when the file is opened, say so in the report,
  and from then on treat the pivot's cells as unknown, so that a macro which reads them, or a `GETPIVOTDATA`
  formula, stops. A new source range is written into the cache.
- **`GoalSeek`** leaves the changing cell where Excel's search stopped, not at the exact answer. Where it stops
  depends on Excel's method, on the workbook's iteration settings and on the starting value, and macros paste the
  result as a value. Keep refusing. If it is wanted: solve it exactly, and say in every report that the last digits
  are not Excel's. Solver, data tables and scenarios are of the same kind.
- **Charts**: making or formatting one stays refused. Charts in the file are kept, and group 6 must keep their
  ranges right or stop. A chart also keeps, in the file, the numbers it last drew. Excel draws from the cells when it
  opens the copy, but a preview outside Excel (a file browser, a web viewer) shows the old numbers: write them again
  where a series reads cells that changed.
- **UserForms and range pickers** (`Application.InputBox(Type:=8)`) could take answers as `MsgBox` does.
- **Event procedures** stay as a note in the report. Running `Worksheet_Change` on every write is a decision of its
  own, since it changes results in workbooks that lean on it.
- **Class modules, `Type`, `Property` procedures**: done, recorded from Excel first (54 tests). Left: `Implements`, a class's
  own events, `WithEvents`, and a `Class_Terminate` that does more than let go of what the class holds (Excel runs it the
  moment the last reference goes). All of it can be recorded on a Mac.
- **`Single`**: kept as a Double today, so 0.1 in a Single and then in a cell or a Double is 0.1, where VBA gives
  0.100000001490116. It needs a kind of number of its own, with the rules for what a sum of a Single and another type is.
