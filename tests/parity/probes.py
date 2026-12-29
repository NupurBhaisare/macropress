"""The probes: small VBA macros that MacroPress and Excel both run, each writing what it finds to one row of the
workbook's Out sheet. Excel's answers are recorded in excel.json (see README.md here); the test compares.

A test is T(module, name, *lines). A line is VBA as it stands, or a probe, which writes one answer:
  S: expr   the expression as text         N: expr   as a number        V: expr   its type and value
  E: stmt   run the statement and record Err.Number                     X: expr   as text, Err left as it is
A test runs under On Error Resume Next, so a probe that fails records ERR and the error's number.

SHEETS lists the workbook's sheets as (name, column widths, rows), with {"protection": a <sheetProtection> element,
"state": "hidden"} after it for a sheet the file saves so. A cell is a value or (value, style); the styles are the
number formats in STYLES below.
"""

import base64
import datetime as dt
import hashlib
import re


def q(s):
    return '"' + s.replace('"', '""') + '"'


HELPERS = '''Attribute VB_Name = "H"
Public Sub PutS(ByVal r As Long, ByVal c As Long, ByVal s As String)
    ThisWorkbook.Worksheets("Out").Cells(r, c + 1).Value = "[" & s & "]"
End Sub

Public Sub PutN(ByVal r As Long, ByVal c As Long, ByVal x As Double)
    ThisWorkbook.Worksheets("Out").Cells(r, c + 1).Value = x
End Sub

Public Function Show(ByVal v As Variant) As String
    If IsArray(v) Then
        Show = "Array"
    ElseIf IsError(v) Then
        Show = "Error:" & CStr(v)
    ElseIf IsEmpty(v) Then
        Show = "Empty"
    ElseIf IsNull(v) Then
        Show = "Null"
    ElseIf TypeName(v) = "Date" Then
        Show = "Date:" & CStr(CDbl(v))
    ElseIf TypeName(v) = "String" Then
        Show = "String:" & v
    Else
        Show = TypeName(v) & ":" & CStr(v)
    End If
End Function

Public Sub PutV(ByVal r As Long, ByVal c As Long, ByVal v As Variant)
    PutS r, c, Show(v)
End Sub

Public Function Vis(ByVal ws As Object) As String
    Dim r As Long, s As String
    For r = 2 To 13
        If ws.Rows(r).Hidden Then
            s = s & "0"
        Else
            s = s & "1"
        End If
    Next r
    Vis = s
End Function

Public Function ColJoin(ByVal ws As Object, ByVal col As Long, ByVal n As Long) As String
    Dim r As Long, s As String
    For r = 1 To n
        s = s & Show(ws.Cells(r, col).Value2) & "|"
    Next r
    ColJoin = s
End Function

Public Function RowJoin(ByVal ws As Object, ByVal row As Long, ByVal n As Long) As String
    Dim c As Long, s As String
    For c = 1 To n
        s = s & Show(ws.Cells(row, c).Value2) & "|"
    Next c
    RowJoin = s
End Function

Public Function FJoin(ByVal ws As Object, ByVal col As Long, ByVal n As Long) As String
    Dim r As Long, s As String
    For r = 1 To n
        s = s & ws.Cells(r, col).Formula & "|"
    Next r
    FJoin = s
End Function

Public Function NFJoin(ByVal ws As Object, ByVal col As Long, ByVal n As Long) As String
    Dim r As Long, s As String
    For r = 1 To n
        s = s & ws.Cells(r, col).NumberFormat & "|"
    Next r
    NFJoin = s
End Function

Public Function AddrOf(ByVal rng As Object) As String
    If rng Is Nothing Then
        AddrOf = "Nothing"
    Else
        AddrOf = rng.Address
    End If
End Function

Public Function ShowBlock(ByVal rng As Object) As String
    Dim r As Long, c As Long, s As String
    For r = 1 To rng.Rows.Count
        For c = 1 To rng.Columns.Count
            s = s & Show(rng.Cells(r, c).Value2) & "|"
        Next c
        s = s & ";"
    Next r
    ShowBlock = s
End Function
'''

TESTS = []
SHEETS = []  # (name, column widths, rows of cells), besides the Out sheet


def T(module, name, *lines):
    TESTS.append((module, "T_" + name, list(lines)))


def S(cell, sheet="S"):
    return f'ThisWorkbook.Worksheets("{sheet}").Range("{cell}")'


# --------------------------------------------------------------------------------------------------------------- numbers
T("TNum", "cstr1", "S: CStr(0.1 + 0.2)", "S: CStr(1 / 3)", "S: CStr(1E+20)", "S: CStr(1E+15)", "S: CStr(123456789012345#)",
  "S: CStr(0.00001)", "S: CStr(0.0000001)", "S: CStr(-0.5)", "S: CStr(100)", "S: CStr(1.5E+300)")
T("TNum", "cstr2", "S: CStr(2 / 3)", "S: CStr(1234567.891)", "S: CStr(0.1 * 3)", "S: CStr(1E+16)", "S: CStr(CSng(0.1))",
  "S: CStr(True)", "S: CStr(CCur(1.23456))", "S: CStr(CLng(5))", "S: 0.1 + 0.2 & \"\"", "S: CStr(1E+14 + 0.5)")
T("TNum", "str", "S: Str(5)", "S: Str(-5)", "S: Str(0.5)", "S: Str(1.5)", "S: CStr(0.5)", "S: 5 & \"\"", "S: 0.5 & \"\"",
  "S: -0.5 & \"\"", "S: CStr(-0.25)", "S: Str(100)")
T("TNum", "intdiv", "N: 7 \\ 2", "N: -7 \\ 2", "N: 7 Mod 3", "N: -7 Mod 3", "N: 7.5 Mod 2", "N: 6.5 \\ 2", "N: 7.5 \\ 2",
  "N: -2 ^ 2", "N: 2 ^ -1", "N: 10 / 4")
T("TNum", "round1", "N: Round(2.5)", "N: Round(3.5)", "N: Round(-2.5)", "N: Round(1.005, 2)", "N: Round(2.675, 2)",
  "N: Round(1.45, 1)", "N: Round(0.125, 2)", "N: Round(2.5, 0)", "N: Round(1234.5678, 2)", "N: Round(-0.5)")
T("TNum", "round2", "N: Round(1.015, 2)", "N: Round(1.025, 2)", "N: Round(8.345, 2)", "N: Round(0.285, 2)",
  "N: Round(1.115, 2)", "N: Round(5.055, 2)", "N: Round(2.345, 2)", "N: Round(10.075, 2)", "N: Round(0.5)", "N: Round(1.5)")
T("TNum", "cint", "N: CInt(2.5)", "N: CInt(3.5)", "N: CLng(-2.5)", "N: Int(-1.5)", "N: Fix(-1.5)", 'N: CInt("12.5")',
  'N: CLng("1e3")', 'N: CInt(" 7 ")', 'N: CDbl("1,234.5")', 'N: CInt("&H1F")')
T("TNum", "coerce", 'V: "5" + 5', 'V: "5" & 5', 'V: "5" + "5"', "V: True + 1", "V: CInt(True)", 'V: "abc" = "ABC"',
  'V: 1 = "1"', 'V: "10" > "9"', 'V: "10" > 9', 'V: 2 + 3 & "a"')
T("TNum", "variantcmp", "a = 1", 'b = "1"', "V: a = b", 'c = "10"', "d = 9", "V: c > d", "V: Empty = 0", 'V: Empty = ""',
  'V: u & "x"', "V: u + 1", "V: IsNull(Null + 1)", 'V: Null & "a"', "V: IsEmpty(u)", "V: a < b")
T("TNum", "overflow", "E: x = 32767 + 1", "E: x = 30000 * 2", "N: 30000& * 2", "E: x = 2147483647 + 1",
  "N: 2147483647# + 1", "v = 2147483647", "N: v + 1", "E: x = 1 / 0", "E: x = 0 / 0", "E: x = Sqr(-1)", "E: x = Log(0)")
T("TNum", "typedint", "Dim i As Integer", "i = 32767", "E: i = i + 1", "N: i", "i = 2.5", "N: i", "i = 3.5", "N: i",
  'E: i = "abc"', "E: i = 40000", "Dim y As Byte", "E: y = 256", "E: y = -1")
T("TNum", "typedmisc", "Dim b As Boolean", "b = 5", "V: b", "Dim s As String", "s = 1.5", "S: s", "Dim l As Long",
  "l = True", "N: l", "Dim c As Currency", "c = 1.23456", "S: CStr(c)", "Dim d As Date", "d = 45000.5",
  'S: Format(d, "yyyy-mm-dd hh:nn:ss")', "c = 1.00005", "S: CStr(c)", "c = 1.00015", "S: CStr(c)")
T("TNum", "bitwise", "V: 5 And 3", "V: 5 Or 3", "V: Not 5", "V: True And 5", "V: 5 Xor 1", "V: Not True", "V: 2 And 1",
  "V: 1 < 2 < 3", "V: Not 1 = 2", "V: True Or 1 / 1")
T("TNum", "bitif", "If 2 And 1 Then", 'x = "T"', "Else", 'x = "F"', "End If", "S: x", "If 2 Then", 'y = "T"', "Else", 'y = "F"',
  "End If", "S: y", 'If "abc" = "abc" And 3 Then', 'z = "T"', "Else", 'z = "F"', "End If", "S: z")
T("TNum", "prec", "N: 2 + 3 * 4 ^ 2", "N: -2 ^ 2", "N: 10 Mod 3 * 2", "N: 10 \\ 3 * 2", "N: 7 \\ 2 Mod 2", "N: 2 ^ 3 ^ 2",
  "S: 1 & 2 + 3", "N: 5 - 3 - 1", "N: 100 / 10 / 5", "N: -3 Mod 2")
T("TNum", "val", 'N: Val("12abc")', 'N: Val(" 1 2 3")', 'N: Val("1e2")', 'N: Val("&HFF")', 'N: Val(".5")', 'N: Val("1,234")',
  'N: Val("-")', 'N: Val("1.2.3")', 'N: Val("12e")', 'N: Val("&O17")')
T("TNum", "isnum1", 'V: IsNumeric("1,234")', 'V: IsNumeric("1e5")', 'V: IsNumeric("$5")', 'V: IsNumeric("")',
  'V: IsNumeric(" 5 ")', 'V: IsNumeric("5%")', 'V: IsNumeric("&H1F")', 'V: IsNumeric("1 2")', 'V: IsNumeric("(5)")',
  'V: IsNumeric("5-")')
T("TNum", "isnum2", 'V: IsNumeric("1.")', 'V: IsNumeric(".")', 'V: IsNumeric("1d2")', 'V: IsNumeric("+5")',
  'V: IsNumeric("1,2,3")', "V: IsNumeric(True)", "V: IsNumeric(u)", 'V: IsNumeric("12 ")', 'V: IsNumeric("1e")',
  "V: IsNumeric(#1/1/2024#)")
T("TNum", "cdbl", 'E: x = CDbl("$5")', 'N: CDbl("(5)")', 'E: x = CDbl("5%")', 'N: CDbl("1e3")', 'N: CDbl(" 12 ")',
  'N: CDbl("1,23")', 'E: x = CDbl("")', 'E: x = CDbl("abc")', 'N: CDbl("&H10")', 'N: CDbl("5-")')
T("TNum", "types1", "S: TypeName(1)", "S: TypeName(1.5)", "S: TypeName(100000)", "S: TypeName(1&)", 'S: TypeName("a")',
  "S: TypeName(True)", "S: TypeName(Now)", "S: TypeName(1 / 2)", "S: TypeName(2 * 3)", "S: TypeName(4 / 2)")
T("TNum", "types2", "S: TypeName(5 \\ 2)", "S: TypeName(2 ^ 2)", "S: TypeName(CCur(1))", "S: TypeName(u)", "S: TypeName(Null)",
  "S: TypeName(Nothing)", "S: TypeName(1 + 1.5)", "S: TypeName(1& + 1)", "S: TypeName(1 + True)", "S: TypeName(#1/1/2024# + 1)")
T("TNum", "strnum", 'V: "5" * "2"', 'V: "5" - 1', "V: 5 & 5", 'V: "1e2" + 1', 'V: "&H10" + 1', 'V: " 5 " + 1',
  'E: x = "5%" + 1', 'V: "1,000" + 1', 'V: "$5" + 1', 'E: x = "abc" + 1')

# --------------------------------------------------------------------------------------------------------------- strings
T("TStr", "sub1", 'S: Left("abc", 5)', 'S: Right("abc", 0)', 'S: Mid("abcdef", 2, 3)', 'S: Mid("abc", 5)', 'S: Mid("abc", 2)',
  'N: InStr("hello", "l")', 'N: InStr(4, "hello", "l")', 'N: InStr("hello", "")', 'N: InStr("", "a")', 'N: InStrRev("hello", "l")')
T("TStr", "sub2", 'N: InStr(1, "Hello", "h", vbTextCompare)', 'N: InStr("Hello", "h")', 'N: InStrRev("hello", "l", 3)',
  'E: x = Left("abc", -1)', 'E: x = Mid("abc", 0)', 'N: Len("")', 'N: Len(" a ")', 'S: Left("abc", 0)',
  'N: InStr(10, "hello", "l")', 'E: x = InStr(0, "a", "a")')
T("TStr", "repl", 'S: Replace("aaa", "a", "b", 1, 2)', 'S: Replace("abc", "", "x")', 'S: Replace("ABC", "b", "x")',
  'S: Replace("ABC", "b", "x", , , vbTextCompare)', 'S: Replace("abcabc", "b", "x", 3)', 'S: Replace("abc", "abc", "")',
  'S: Replace("aXbxc", "x", "-", 1, -1, vbTextCompare)', 'S: Replace("", "a", "b")', 'S: Replace("abc", "b", "")',
  'S: Replace("a.b", ".", "..")')
T("TStr", "split", 'N: UBound(Split("a,b,c", ","))', 'S: Split("a,,b", ",")(1)', 'N: UBound(Split("", ","))',
  'S: Split("a b  c")(2)', 'S: Split("a,b,c", ",", 2)(1)', 'S: Join(Split("a-b-c", "-"), "+")', 'S: Join(Array(1, 2, 3), "")',
  'S: Join(Array("a"), ",")', 'N: UBound(Split("a,b", ",,"))', 'S: Join(Array(1.5, True, "x"))')
T("TStr", "trim", 'S: Trim("  a  b  ")', 'N: Len(Trim(vbTab & "a"))', 'N: Len(Trim("   "))', 'S: LTrim("  a ") & "|"',
  'S: RTrim(" a  ") & "|"', 'S: UCase(ThisWorkbook.Worksheets("D").Range("A1").Value)', 'S: LCase(ThisWorkbook.Worksheets("D").Range("A2").Value)', 'S: UCase("abc1")',
  'N: Len(ThisWorkbook.Worksheets("D").Range("A1").Value)', 'S: StrReverse("abc")')
T("TStr", "cmp", 'N: StrComp("a", "B")', 'N: StrComp("a", "B", vbTextCompare)', 'V: "a" < "B"', 'V: "apple" < "Apple"',
  'V: "Z" < "a"', 'V: "a" = "a "', 'V: "" < "a"', 'N: StrComp("abc", "abc")', 'N: Asc("A")',
  'S: Chr(65) & String(3, "ab") & Space(2) & "x"')
T("TStr", "like", 'V: "abc" Like "a*"', 'V: "abc" Like "A*"', 'V: "a1" Like "a#"', 'V: "abc" Like "a?c"', 'V: "b" Like "[a-c]"',
  'V: "d" Like "[!a-c]"', 'V: "a*c" Like "a[*]c"', 'V: "" Like "*"', 'V: "ab" Like "a?c"', 'V: "aBc" Like "a[A-Z]c"')
T("TStr", "fmt1", 'S: Format(1234.5, "#,##0.00")', 'S: Format(1234.567, "0.00")', 'S: Format(-1234.5, "#,##0")',
  'S: Format(0.125, "0.00")', 'S: Format(2.5, "0")', 'S: Format(1.005, "0.00")', 'S: Format("abc", "@")', 'S: Format(0.5, "0.0")',
  'S: Format(3.5, "Standard")', 'S: Format(1234.5, "Fixed")')
T("TStr", "fmt2", "d = DateSerial(2024, 1, 5) + TimeSerial(13, 5, 9)", 'S: Format(d, "yyyy-mm-dd")', 'S: Format(d, "dd/mm/yyyy")',
  'S: Format(d, "mm/dd/yyyy")', 'S: Format(d, "hh:mm:ss")', 'S: Format(d, "hh:nn:ss")', 'S: Format(d, "yyyy-mm-dd hh:mm:ss")',
  'S: Format(d, "yyyymmdd")', 'S: Format(d, "hh:mm")', 'S: Format(d, "yyyy-mm-dd hh:nn:ss")')
T("TStr", "fmt3", "S: Format(1234.5)")
T("TStr", "fmt4", "S: Format(True)")
T("TStr", "fmt5", 'S: Format(45000, "yyyy-mm-dd")')
T("TStr", "cstrdate", "d = DateSerial(2024, 1, 5)", "S: CStr(d)", 'S: d & ""', "S: CStr(d + 0.5)", "S: CStr(TimeSerial(13, 5, 9))",
  "S: CStr(CDate(0))", "S: CStr(CDate(1.5))")

# --------------------------------------------------------------------------------------------------------------- dates
T("TDate", "dser", "N: CDbl(DateSerial(2024, 13, 1))", "N: CDbl(DateSerial(2024, 2, 30))", "N: CDbl(DateSerial(2024, 0, 1))",
  "N: CDbl(DateSerial(24, 1, 1))", "N: CDbl(DateSerial(30, 1, 1))", "N: CDbl(DateSerial(2024, 1, 0))",
  "N: CDbl(DateSerial(1900, 1, 1))", "N: CDbl(DateSerial(1899, 12, 30))", "N: CDbl(DateSerial(100, 1, 1))",
  "N: CDbl(TimeSerial(25, 0, 0))")
T("TDate", "dadd1", "d = DateSerial(2024, 1, 31)", 'N: CDbl(DateAdd("m", 1, d))',
  'N: CDbl(DateAdd("yyyy", 1, DateSerial(2024, 2, 29)))', 'N: CDbl(DateAdd("d", -1, d))', 'N: CDbl(DateAdd("ww", 2, d))',
  'N: CDbl(DateAdd("q", 1, d))')
T("TDate", "dadd2", "d = DateSerial(2024, 1, 31)", 'N: CDbl(DateAdd("h", 25, d))', 'N: CDbl(DateAdd("n", 90, d))',
  'N: CDbl(DateAdd("s", 86400, d))')
T("TDate", "dadd3", "d = DateSerial(2024, 1, 31)", 'N: CDbl(DateAdd("w", 1, d))', 'N: CDbl(DateAdd("y", 1, d))')
T("TDate", "ddiff1", "a = DateSerial(2023, 12, 31)", "b = DateSerial(2024, 1, 1)", 'N: DateDiff("d", a, b)', 'N: DateDiff("m", a, b)',
  'N: DateDiff("yyyy", a, b)', 'N: DateDiff("q", a, b)')
T("TDate", "ddiff2", "a = DateSerial(2023, 12, 30)", "b = DateSerial(2024, 1, 7)", 'N: DateDiff("ww", a, b)', 'N: DateDiff("w", a, b)')
T("TDate", "ddiff3", "a = DateSerial(2024, 1, 1) + TimeSerial(10, 59, 59)", "b = DateSerial(2024, 1, 1) + TimeSerial(11, 0, 0)",
  'N: DateDiff("h", a, b)', 'N: DateDiff("n", a, b)', 'N: DateDiff("s", a, b)', 'N: DateDiff("d", b, a)',
  'N: DateDiff("m", DateSerial(2024, 1, 31), DateSerial(2024, 2, 1))')
T("TDate", "parts", "d = DateSerial(2024, 1, 5) + TimeSerial(13, 5, 9)", "N: Weekday(d)", "N: Weekday(d, vbMonday)", "N: Year(d)",
  "N: Month(d)", "N: Day(d)", "N: Hour(d)", "N: Minute(d)", "N: Second(d)", "N: CDbl(Int(d))", "N: Weekday(DateSerial(2024, 1, 7))")
T("TDate", "cdate1", 'N: CDbl(CDate("1/5/2024"))', 'N: CDbl(CDate("13/5/2024"))')
T("TDate", "cdate2", 'N: CDbl(CDate("2024-01-05"))', 'N: CDbl(DateValue("2024-01-05 13:00"))')
T("TDate", "cdate3", 'N: CDbl(CDate("5 Jan 2024"))', 'N: CDbl(CDate("January 5, 2024"))')
T("TDate", "isdate", 'V: IsDate("1/5/2024")', 'V: IsDate("abc")', 'V: IsDate("13/13/2024")', 'V: IsDate("2024-02-30")',
  "V: IsDate(45000)", "V: IsDate(DateSerial(2024, 1, 1))")
T("TDate", "arith", "d = DateSerial(2024, 1, 5)", "S: TypeName(d + 1)", "N: CDbl(d + 1)", "S: TypeName(d - DateSerial(2024, 1, 1))",
  "N: d - DateSerial(2024, 1, 1)", "N: CLng(d)", "S: TypeName(CDate(45000))", "N: CDbl(#1/31/2024#)",
  "V: d > DateSerial(2023, 1, 1)")
T("TDate", "timeval", 'N: CDbl(TimeValue("13:05"))')

# --------------------------------------------------------------------------------------------------------------- cell writes
WRITES = ["123", "1e3", "TRUE", "true", " 12 ", "00123", "1,234", "50%", "$5", "(5)", "1 1/2", "1/2", "=1+1", "'abc", "abc", "",
          "0x1F", "1.5.2", "-", ".5", "5.", "1 000", "12-13", "Jan 5", "3:30", "1,23", "12:00 AM", "1e", "+5", "5-", "2024-01-05",
          "5 Jan 2024", "1-2-3", "5 %", "1.5e-3", "TRUE ", "#N/A", "#DIV/0!", "1:2:3", "0.5%", "1/2/3", "12/25", "25/12", "3 pm",
          "1.2e400", "-5", "1e5", "1E+5", "12.50", "0", "-0", "1.", "$1,234.50", "1 2", "FALSE", "yes", "1/0", "Feb 2024", "2e3 "]
for k, text in enumerate(WRITES, 1):
    cell = f'ThisWorkbook.Worksheets("S").Cells({k}, 1)'
    T("TCell", f"w{k:02d}", f"{cell}.Value = {q(text)}", f"S: TypeName({cell}.Value)", f"V: {cell}.Value2", f"S: {cell}.NumberFormat")
TEXT_WRITES = ['"00123"', '"123"', '"1/2"', '"TRUE"', '"=1+1"', "5", "True", "DateSerial(2024, 1, 5)", "1.5"]
for k, expr in enumerate(TEXT_WRITES, 1):
    cell = f'ThisWorkbook.Worksheets("TX").Cells({k}, 1)'
    T("TCell", f"wt{k}", f"{cell}.Value = {expr}", f"S: TypeName({cell}.Value)", f"V: {cell}.Value2", f"S: {cell}.NumberFormat")
T("TCell", "wtypes1", f"{S('C1')}.Value = True", f"V: {S('C1')}.Value", f"{S('C2')}.Value = DateSerial(2024, 1, 5)",
  f"S: TypeName({S('C2')}.Value)", f"V: {S('C2')}.Value2", f"{S('C3')}.Value = CVErr(xlErrNA)", f"V: {S('C3')}.Value",
  f"{S('C5')}.Value = CCur(1.5)", f"S: TypeName({S('C5')}.Value)", f"{S('C8')}.Value = CLng(5)", f"S: TypeName({S('C8')}.Value)")
T("TCell", "wtypes2", f"{S('C6')}.Value = 5", f"{S('C6')}.Value = Empty", f"V: {S('C6')}.Value", f"E: {S('C7')}.Value = Null",
  f"V: {S('C7')}.Value", f"{S('C10')}.Value = DateSerial(2024, 1, 5) + TimeSerial(13, 5, 9)", f"V: {S('C10')}.Value2",
  f"S: TypeName({S('C10')}.Value)", f"{S('C11')}.Value = 1E+308", f"V: {S('C11')}.Value")
T("TCell", "formula_r", f"{S('E1')}.Value = 5", f"S: TypeName({S('E1')}.Formula) & \":\" & {S('E1')}.Formula",
  f"{S('E2')}.Value = \"abc\"", f"S: {S('E2')}.Formula", f"S: \"<\" & {S('E3')}.Formula & \">\"", f"{S('E4')}.Value = True",
  f"S: {S('E4')}.Formula", f"{S('E5')}.Value = DateSerial(2024, 1, 5)", f"S: {S('E5')}.Formula")
T("TCell", "formula_w", f"{S('E1')}.Value = 5", f"{S('E6')}.Formula = \"=E1+1\"", f"V: {S('E6')}.Value", f"S: {S('E6')}.Formula",
  f"{S('E7')}.Formula = \"abc\"", f"V: {S('E7')}.Value", f"{S('E8')}.Formula = \"5\"", f"S: TypeName({S('E8')}.Value)",
  f"{S('E9')}.Value = \"=E1*2\"", f"V: {S('E9')}.Value", f"S: {S('E9')}.Formula")
T("TCell", "multi1", f"{S('G1:H2')}.Value = 5", f"N: {S('H2')}.Value", f"arr = {S('G1:H2')}.Value", "N: LBound(arr, 1)",
  "N: UBound(arr, 1)", "N: UBound(arr, 2)", f"{S('J1:K2')}.Value = arr", f"N: {S('K2')}.Value", f"V: IsArray({S('G1')}.Value)",
  f"x = {S('G1')}", "V: x")
T("TCell", "multi2", f"{S('G5:I5')}.Value = Array(1, 2, 3)", f"N: {S('I5')}.Value", f"{S('G6:G8')}.Value = Array(1, 2, 3)",
  f"N: {S('G8')}.Value", f"{S('J5:L6')}.Value = Array(1, 2)", f"V: {S('L5')}.Value", f"V: {S('K6')}.Value")
T("TCell", "val2val", f"{S('M1')}.Value = 2", f"{S('M2')}.Formula = \"=M1*10\"", f"{S('M2')}.Value = {S('M2')}.Value",
  f"S: {S('M2')}.Formula", f"{S('M3')}.Formula = \"=M1+1\"", f"{S('M4')}.Formula = \"=M3+1\"",
  f"{S('M3:M4')}.Value = {S('M3:M4')}.Value", f"S: {S('M4')}.Formula", f"V: {S('M4')}.Value")
T("TCell", "addr1", f"S: {S('A1:C3')}.Address", f"S: {S('A1:C3')}.Address(False, False)", f"N: {S('A1:C3')}.Count",
  f"N: {S('A1:C3')}.Rows.Count", f"N: {S('A1:C3')}.Columns.Count", f"S: {S('B2')}.Offset(1, 2).Address",
  f"S: {S('B2')}.Resize(2, 3).Address", 'S: ThisWorkbook.Worksheets("S").Cells(2, 3).Address',
  'S: ThisWorkbook.Worksheets("S").Range(ThisWorkbook.Worksheets("S").Cells(1, 1), ThisWorkbook.Worksheets("S").Cells(2, 2)).Address', 'S: ThisWorkbook.Worksheets("S").Range("A1", "B2").Address')
T("TCell", "addr2", 'S: ThisWorkbook.Worksheets("S").Columns(2).Address', 'S: ThisWorkbook.Worksheets("S").Rows("2:3").Address', f"N: {S('C5')}.Row", f"N: {S('C5')}.Column",
  f"S: {S('A1:C3')}.Cells(2, 2).Address", f"S: {S('A1:C3')}(5).Address", f"S: {S('B2:C3')}.Range(\"A1\").Address",
  f"S: {S('B2')}.EntireRow.Address", f"S: {S('B2:C3')}.Cells(3, 3).Address", f"N: {S('A:A')}.Count")
T("TCell", "addr3", f"S: Intersect({S('A1:C3')}, {S('B2:D4')}).Address", f"V: Intersect({S('A1')}, {S('B2')}) Is Nothing",
  f"S: {S('A1:B2')}.Offset(1).Address", f"S: {S('A1')}.Resize(, 3).Address", f"S: {S('B2:C3')}.Rows(2).Address",
  f"S: {S('B2:C3')}.Columns(1).Address", 'S: ThisWorkbook.Worksheets("S").Rows(2).Cells(3).Address', f"E: x = {S('A1')}.Offset(-1, 0).Address",
  'E: x = ThisWorkbook.Worksheets("S").Cells(0, 1).Value', 'E: x = ThisWorkbook.Worksheets("S").Range("ZZZZ1").Value')
T("TCell", "end1", 'N: ThisWorkbook.Worksheets("E").Cells(ThisWorkbook.Worksheets("E").Rows.Count, 1).End(xlUp).Row', 'N: ThisWorkbook.Worksheets("E").Range("A1").End(xlDown).Row',
  'N: ThisWorkbook.Worksheets("E").Range("A5").End(xlDown).Row', 'N: ThisWorkbook.Worksheets("E").Range("A8").End(xlDown).Row', 'N: ThisWorkbook.Worksheets("E").Range("A1").End(xlToRight).Column',
  'N: ThisWorkbook.Worksheets("E").Cells(1, ThisWorkbook.Worksheets("E").Columns.Count).End(xlToLeft).Column', 'N: ThisWorkbook.Worksheets("E").Range("B20").End(xlUp).Row',
  'N: ThisWorkbook.Worksheets("E").Range("A6").End(xlUp).Row', 'N: ThisWorkbook.Worksheets("E").Range("A6").End(xlDown).Row', 'N: ThisWorkbook.Worksheets("E").Range("C1").End(xlToRight).Column')
T("TCell", "region", 'S: ThisWorkbook.Worksheets("E").Range("G3").CurrentRegion.Address', 'S: ThisWorkbook.Worksheets("E").Range("A1").CurrentRegion.Address',
  'S: ThisWorkbook.Worksheets("E").UsedRange.Address', 'N: ThisWorkbook.Worksheets("E").UsedRange.Rows.Count', 'S: ThisWorkbook.Worksheets("E").Range("K10").CurrentRegion.Address',
  'S: ThisWorkbook.Worksheets("E").Range("A6").CurrentRegion.Address', 'S: ThisWorkbook.Worksheets("E").Range("I6").CurrentRegion.Address')
T("TCell", "clear", f"{S('O1')}.Value = 5", f"{S('O1')}.ClearContents", f"V: {S('O1')}.Value",
  f"{S('O2')}.Value = DateSerial(2024, 1, 5)", f"{S('O2')}.ClearContents", f"{S('O2')}.Value = 45000", f"S: TypeName({S('O2')}.Value)",
  f"{S('O3')}.Value = DateSerial(2024, 1, 5)", f"{S('O3')}.Clear", f"{S('O3')}.Value = 45000", f"S: TypeName({S('O3')}.Value)",
  f"{S('O4')}.Value = \"x\"", f"{S('O4')}.Value = \"\"", f"V: {S('O4')}.Value", f"{S('O6')}.Formula = \"=\"\"\"\"\"",
  f"V: {S('O6')}.Value", f"V: IsEmpty({S('O6')}.Value)", f"N: Len({S('O6')}.Value)")
T("TCell", "foreach", f"{S('Q1')}.Value = 1", f"{S('R1')}.Value = 2", f"{S('Q2')}.Value = 3", f"{S('R2')}.Value = 4",
  f"For Each c In {S('Q1:R2')}", "s = s & c.Value", "Next", "S: s", f"For Each c In {S('Q1:R2')}.Rows", "n = n + 1", "Next", "N: n",
  f"N: {S('Q1:R2')}.Cells.Count", f"For Each c In {S('Q1:Q2')}", "c.Value = c.Value * 10", "Next", f"N: {S('Q2')}.Value")
T("TCell", "copy1", f"{S('T1')}.Value = 1", f"{S('T2')}.Formula = \"=T1+1\"", f"{S('T1:T2')}.Copy {S('V1')}", f"S: {S('V2')}.Formula",
  f"N: {S('V2')}.Value", f"{S('T1:T2')}.Copy ThisWorkbook.Worksheets(\"TX\").Range(\"C1\")", 'S: ThisWorkbook.Worksheets("TX").Range("C2").Formula',
  'N: ThisWorkbook.Worksheets("TX").Range("C2").Value')
T("TCell", "copydate", f"{S('Y1')}.Value = DateSerial(2024, 1, 5)", f"{S('Y1')}.Copy {S('Z1')}", f"S: TypeName({S('Z1')}.Value)",
  f"{S('Z2')}.Value = {S('Y1')}.Value", f"S: TypeName({S('Z2')}.Value)", f"{S('Z3')}.Value = {S('Y1')}.Value2",
  f"S: TypeName({S('Z3')}.Value)")
T("TCell", "copy1toN", f"{S('AP1')}.Value = 7", f"{S('AP1')}.Copy {S('AQ1:AQ3')}", f"N: {S('AQ3')}.Value")
T("TCell", "hidden", 'ThisWorkbook.Worksheets("S").Rows(40).Hidden = True', 'V: ThisWorkbook.Worksheets("S").Rows(40).Hidden', f"V: {S('A40')}.EntireRow.Hidden",
  'ThisWorkbook.Worksheets("S").Rows("41:42").Hidden = True', 'V: ThisWorkbook.Worksheets("S").Rows(42).Hidden', 'ThisWorkbook.Worksheets("S").Rows(40).Hidden = False', 'V: ThisWorkbook.Worksheets("S").Rows(40).Hidden')
T("TCell", "hiddencol", 'E: ThisWorkbook.Worksheets("S").Columns(30).Hidden = True', 'V: ThisWorkbook.Worksheets("S").Columns(30).Hidden')
T("TCell", "text1", f"{S('AB1')}.Value = 1234.5", f"S: {S('AB1')}.Text", f"{S('AB2')}.Value = 0.1 + 0.2", f"S: {S('AB2')}.Text",
  f"{S('AB4')}.Value = True", f"S: {S('AB4')}.Text", f"{S('AB7')}.Value = \"abc\"", f"S: {S('AB7')}.Text")
T("TCell", "text2", 'S: ThisWorkbook.Worksheets("FX").Range("M1").Text')
T("TCell", "text3", 'S: ThisWorkbook.Worksheets("FX").Range("M2").Text')
T("TCell", "text4", 'S: ThisWorkbook.Worksheets("FX").Range("M3").Text')
T("TCell", "text5", f"{S('AB3')}.Value = DateSerial(2024, 1, 5)", f"S: {S('AB3')}.Text")
T("TCell", "text6", f"{S('AB5')}.Value = 123456789012#", f"S: {S('AB5')}.Text")
T("TCell", "valuetypes", 'S: TypeName(ThisWorkbook.Worksheets("FX").Range("M1").Value)', 'S: TypeName(ThisWorkbook.Worksheets("FX").Range("M2").Value)',
  'S: TypeName(ThisWorkbook.Worksheets("FX").Range("M3").Value)', 'S: TypeName(ThisWorkbook.Worksheets("FX").Range("D3").Value)', 'S: TypeName(ThisWorkbook.Worksheets("FX").Range("D4").Value)',
  'V: ThisWorkbook.Worksheets("FX").Range("M2").Value2', 'V: ThisWorkbook.Worksheets("FX").Range("D4").Value = 0', 'V: ThisWorkbook.Worksheets("FX").Range("D4").Value = ""',
  'N: Len(ThisWorkbook.Worksheets("FX").Range("D4").Value)', 'N: ThisWorkbook.Worksheets("FX").Range("D4").Value + 1')

# --------------------------------------------------------------------------------------------------------------- sheets
T("TSheet", "names", "N: ThisWorkbook.Worksheets.Count", "S: ThisWorkbook.Worksheets(1).Name", 'N: ThisWorkbook.Worksheets("Out").Index',
  "For Each w In ThisWorkbook.Worksheets", "n = n + 1", "Next", "N: n", "S: ThisWorkbook.Name",
  'E: x = ThisWorkbook.Worksheets("NoSuch").Name', "E: x = ThisWorkbook.Worksheets(999).Name",
  'S: TypeName(ThisWorkbook.Worksheets("S"))', 'S: TypeName(ThisWorkbook.Worksheets("S").Range("A1"))', 'S: ThisWorkbook.Worksheets("S").Parent.Name')
T("TSheet", "active", 'ThisWorkbook.Worksheets("S").Activate', "S: ActiveSheet.Name", 'ThisWorkbook.Worksheets("S").Range("B3").Select', "S: Selection.Address",
  "S: ActiveCell.Address", "ActiveCell.Offset(1, 0).Select", "S: ActiveCell.Address", "Selection.Value = 7",
  'N: ThisWorkbook.Worksheets("S").Range("B4").Value', 'Range("AD1").Value = 3', 'N: ThisWorkbook.Worksheets("S").Range("AD1").Value', 'ThisWorkbook.Worksheets("TX").Select', "S: ActiveSheet.Name",
  'E: ThisWorkbook.Worksheets("S").Range("AD2:AE3").Select', "S: Selection.Address")
T("TSheet", "visible", 'ThisWorkbook.Worksheets("CP").Visible = False', 'N: CLng(ThisWorkbook.Worksheets("CP").Visible)', 'ThisWorkbook.Worksheets("CP").Visible = xlSheetVeryHidden',
  'N: CLng(ThisWorkbook.Worksheets("CP").Visible)', 'ThisWorkbook.Worksheets("CP").Visible = True', 'N: CLng(ThisWorkbook.Worksheets("CP").Visible)')
T("TSheet", "rename", 'ThisWorkbook.Worksheets("FX").Range("P1").Formula = "=RN!A1+1"', 'ThisWorkbook.Worksheets("RN").Name = "Renamed"', 'S: ThisWorkbook.Worksheets("FX").Range("P1").Formula',
  'E: ThisWorkbook.Worksheets("Renamed").Name = "S"', 'E: ThisWorkbook.Worksheets("Renamed").Name = ""', 'ThisWorkbook.Worksheets("Renamed").Name = "RN"', 'S: ThisWorkbook.Worksheets("FX").Range("P1").Formula')

# --------------------------------------------------------------------------------------------------------------- formulas
FORMULAS = [
    "=-2^2", "=2^-1", "=1+2*3", '="a"&1', "=1/0", "=0.1+0.2=0.3", "=(0.1+0.2)-0.3", "=0.1+0.2-0.3", '=1="1"', '="a"<"B"',
    '="a"="A"', "=TRUE+1", "=10%", "=1E3", '=--"5"', "=A1", '=A1&""', "=LEN(A1)", "=A1=0", '=A1=""', "=ISBLANK(A1)",
    '=SUM("5",TRUE)', "=SUM(D1:D5)", "=AVERAGE(D1:D5)", "=COUNT(D1:D5)", "=COUNTA(D1:D5)", "=MAX(D1:D5)", "=MIN(D1:D5)",
    "=ROUND(2.5,0)", "=ROUND(-2.5,0)", "=ROUND(1.005,2)", "=ROUND(2.675,2)", "=ROUND(1234.5,-2)", "=INT(-1.5)", '=LEFT("abc")',
    '=LEFT("abc",5)', '=MID("abcdef",2,3)', '=RIGHT("abc",2)', "=LEN(123.5)", '=TRIM("  a   b ")', '=IF(1,"y","n")',
    '=IF("a",1,2)', '=IFERROR(1/0,"e")', "=VLOOKUP(2,F1:G3,2,FALSE)", "=VLOOKUP(9,F1:G3,2,FALSE)", '=MATCH("B",H1:H5,0)',
    '=MATCH("b",H1:H5,0)', "=INDEX(F1:G3,2,2)", "=INDEX(F1:G3,5,1)", "=AND(TRUE,1)", "=OR(FALSE,0)", "=NOT(0)",
    '=ISNUMBER("1")', "=ISTEXT(1)", '=CONCAT("a",1,TRUE)', "=ABS(-1.5)", '=1+"a"', '="5"+1', '="5"*"2"', "=1/3", "=2^3^2",
    "=1>2", '="b">"a"', "=TRUE=1", '=""=0', "=XLOOKUP(2,F1:F3,G1:G3)", '=XLOOKUP(9,F1:F3,G1:G3,"none")', "=UPPER(H2)&LOWER(H1)",
    "=D2&D3", "=D3+1", "=D1>D2", "=D2>D3", "=SUM(D1,D2)", "=D1+D2", "=D1+D4", "=MAX(D2:D3)", "=AVERAGE(D2:D4)", "=COUNT(D:D)",
    "=SUM(D:D)", "=ROUND(0.285,2)", "=ROUND(1.115,2)", "=1.1*3=3.3", "=IF(0.1*3=0.3,1,0)", "=1-0.9=0.1", "=LEN(D4)", "=D4&D4",
    "=IF(D4,1,2)", "=NOT(D4)", "=SUM(F1:F3)/COUNT(F1:F3)", "=MID(G1,1,1)&G2", "=ROUND(-1.005,2)", "=INT(5)", "=5/2", "=2*3.5",
    '=IF(1>2,"a")', "=IF(1>2,)", '=LEFT(12345,2)', "=LEFT(G1,-1)", '=MID("abc",0,1)', "=MAX(F1:F3,10)", "=MIN(F1:F3,-1)",
    '=COUNTA(D1:D5,"x")', "=AVERAGE(F1:F3)", "=AND(D1:D5)", "=OR(D4)", "=SUM(D3)", "=D3*2", "=-D3", '=TRIM(G1)', "=ISNUMBER(D4)",
    "=ISTEXT(D2)", "=ISBLANK(D4)", "=IFERROR(VLOOKUP(9,F1:G3,2,FALSE),\"none\")", "=INDEX(F1:G3,0,2)", "=INDEX(G1:G3,2)",
    '=MATCH(2,F1:F3,0)', '=MATCH("z",H1:H5,0)', "=1E+308*10", "=-1E+308*10", "=2^1024", "=0^0", "=(-8)^(1/3)", "=1/3*3=1",
    "=TRUE&FALSE", "=TRUE>FALSE", '="A"<"a"', '="abc"<"abd"', '="10"<"9"', "=10<\"9\"", "=TRUE>\"z\"", "=D4<1", '=D4<"a"',
]
for k, f in enumerate(FORMULAS, 1):
    cell = f'ThisWorkbook.Worksheets("FX").Range("B{k}")'
    T("TFx", f"f{k:03d}", f"{cell}.Formula = {q(f)}", f"V: {cell}.Value")
T("TFx", "dyn1", 'ThisWorkbook.Worksheets("FX").Range("R1").Formula2 = "=UNIQUE(H1:H5)"', 'V: ThisWorkbook.Worksheets("FX").Range("R1").Value', 'V: ThisWorkbook.Worksheets("FX").Range("R3").Value',
  'V: ThisWorkbook.Worksheets("FX").Range("R4").Value')
T("TFx", "dyn2", 'ThisWorkbook.Worksheets("FX").Range("S1").Formula2 = "=SORT(F1:F3,1,-1)"', 'V: ThisWorkbook.Worksheets("FX").Range("S1").Value',
  'V: ThisWorkbook.Worksheets("FX").Range("S3").Value')
T("TFx", "dyn3", 'ThisWorkbook.Worksheets("FX").Range("U1").Formula2 = "=SORT(H1:H5)"', 'S: ColJoin(ThisWorkbook.Worksheets("FX"), 21, 5)')
T("TFx", "calcmode", "Application.Calculation = xlCalculationManual", 'ThisWorkbook.Worksheets("FX").Range("T1").Value = 1',
  'ThisWorkbook.Worksheets("FX").Range("T2").Formula = "=T1+1"', 'N: ThisWorkbook.Worksheets("FX").Range("T2").Value', 'ThisWorkbook.Worksheets("FX").Range("T1").Value = 10',
  'N: ThisWorkbook.Worksheets("FX").Range("T2").Value', "Application.Calculation = xlCalculationAutomatic", 'N: ThisWorkbook.Worksheets("FX").Range("T2").Value')
T("TFx", "wsfn", "Set wf = Application.WorksheetFunction", 'N: wf.Sum(ThisWorkbook.Worksheets("FX").Range("D1:D5"))', 'N: wf.Max(ThisWorkbook.Worksheets("FX").Range("D1:D5"))',
  'N: wf.Min(ThisWorkbook.Worksheets("FX").Range("F1:F3"))', 'N: wf.CountA(ThisWorkbook.Worksheets("FX").Range("D1:D5"))', 'N: wf.Sum(1, "2", True)', 'N: wf.Find("b", "abc")',
  'E: x = wf.Find("z", "abc")', 'N: wf.Search("B", "abc")', 'N: wf.Sum(ThisWorkbook.Worksheets("FX").Range("M1:M3"))', 'N: wf.Max(ThisWorkbook.Worksheets("FX").Range("M2"))')

# --------------------------------------------------------------------------------------------------------------- sorting
for sheet, name, extra in (("SortT1", "sort_text_asc", "Order1:=xlAscending"), ("SortT2", "sort_text_desc", "Order1:=xlDescending"),
                           ("SortT3", "sort_text_case", "Order1:=xlAscending, MatchCase:=True")):
    T("TSort", name, f'ThisWorkbook.Worksheets("{sheet}").Range("A1:A22").Sort Key1:=ThisWorkbook.Worksheets("{sheet}").Range("A1"), {extra}, Header:=xlNo',
      f'S: ColJoin(ThisWorkbook.Worksheets("{sheet}"), 1, 22)')
for sheet, name, order in (("SortM1", "sort_mixed_asc", "xlAscending"), ("SortM2", "sort_mixed_desc", "xlDescending")):
    T("TSort", name, f'ThisWorkbook.Worksheets("{sheet}").Range("A15").Value = CVErr(xlErrNA)',
      f'ThisWorkbook.Worksheets("{sheet}").Range("A1:A15").Sort Key1:=ThisWorkbook.Worksheets("{sheet}").Range("A1"), Order1:={order}, Header:=xlNo',
      f'S: ColJoin(ThisWorkbook.Worksheets("{sheet}"), 1, 15)')
T("TSort", "sort_multi", 'ThisWorkbook.Worksheets("SortK1").Range("A1:C7").Sort Key1:=ThisWorkbook.Worksheets("SortK1").Range("A1"), Order1:=xlAscending, '
  'Key2:=ThisWorkbook.Worksheets("SortK1").Range("B1"), Order2:=xlDescending, Header:=xlYes', 'S: ColJoin(ThisWorkbook.Worksheets("SortK1"), 3, 7)')
T("TSort", "sort_stable", 'ThisWorkbook.Worksheets("SortK2").Range("A1:C7").Sort Key1:=ThisWorkbook.Worksheets("SortK2").Range("A1"), Order1:=xlAscending, Header:=xlYes',
  'S: ColJoin(ThisWorkbook.Worksheets("SortK2"), 3, 7)')
T("TSort", "sort_obj", 'Set ws = ThisWorkbook.Worksheets("SortK3")', "ws.Sort.SortFields.Clear", 'ws.Sort.SortFields.Add Key:=ws.Range("B2:B7"), Order:=xlDescending',
  'ws.Sort.SortFields.Add Key:=ws.Range("A2:A7"), Order:=xlAscending', 'ws.Sort.SetRange ws.Range("A1:C7")', "ws.Sort.Header = xlYes",
  "ws.Sort.Apply", 'S: ColJoin(ws, 3, 7)')

# --------------------------------------------------------------------------------------------------------------- filters
FILTERS = [
    ("f_eq", 'Field:=2, Criteria1:="North"'), ("f_wild", 'Field:=2, Criteria1:="N*"'), ("f_ne", 'Field:=2, Criteria1:="<>North"'),
    ("f_blank", 'Field:=2, Criteria1:="="'), ("f_nonblank", 'Field:=2, Criteria1:="<>"'), ("f_gt", 'Field:=3, Criteria1:=">500"'),
    ("f_ge", 'Field:=3, Criteria1:=">=1250"'), ("f_numeq", 'Field:=3, Criteria1:="1250"'), ("f_numeq2", 'Field:=3, Criteria1:="=1250"'),
    ("f_between", 'Field:=3, Criteria1:=">500", Operator:=xlAnd, Criteria2:="<1000"'),
    ("f_or", 'Field:=2, Criteria1:="North", Operator:=xlOr, Criteria2:="East"'),
    ("f_values", 'Field:=2, Criteria1:=Array("North", "East"), Operator:=xlFilterValues'),
    ("f_contains", 'Field:=2, Criteria1:="*or*"'), ("f_qmark", 'Field:=2, Criteria1:="?orth"'),
    ("f_trailing", 'Field:=2, Criteria1:="West"'), ("f_numtext", 'Field:=3, Criteria1:="830.5"'),
    ("f_lt0", 'Field:=3, Criteria1:="<0"'), ("f_num_ne", 'Field:=3, Criteria1:="<>1250"'),
    ("f_gt_text", 'Field:=2, Criteria1:=">North"'), ("f_eq_formatted", 'Field:=3, Criteria1:="1,250.00"'),
]
for k, (name, args) in enumerate(FILTERS, 1):
    sheet = f"F{k:02d}"
    T("TFilt", name, f'ThisWorkbook.Worksheets("{sheet}").Range("A1:E13").AutoFilter {args}', f'S: Vis(ThisWorkbook.Worksheets("{sheet}"))', f'V: ThisWorkbook.Worksheets("{sheet}").FilterMode',
      f'V: ThisWorkbook.Worksheets("{sheet}").AutoFilterMode')
T("TFilt", "f_two", 'ThisWorkbook.Worksheets("F21").Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"',
  'ThisWorkbook.Worksheets("F21").Range("A1:E13").AutoFilter Field:=3, Criteria1:=">1000"', 'S: Vis(ThisWorkbook.Worksheets("F21"))')
T("TFilt", "f_copy", 'ThisWorkbook.Worksheets("F22").Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"',
  'ThisWorkbook.Worksheets("F22").Range("A1:E13").Copy ThisWorkbook.Worksheets("CP").Range("A1")', 'N: ThisWorkbook.Worksheets("CP").Cells(ThisWorkbook.Worksheets("CP").Rows.Count, 1).End(xlUp).Row',
  'S: ColJoin(ThisWorkbook.Worksheets("CP"), 1, 13)')
T("TFilt", "f_write", 'ThisWorkbook.Worksheets("F23").Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"', 'ThisWorkbook.Worksheets("F23").Range("E2:E13").Value = "w"',
  'ThisWorkbook.Worksheets("F23").Range("C2:C13").ClearContents', 'ThisWorkbook.Worksheets("F23").ShowAllData', 'S: ColJoin(ThisWorkbook.Worksheets("F23"), 5, 13)', 'S: ColJoin(ThisWorkbook.Worksheets("F23"), 3, 13)')
T("TFilt", "f_end", 'ThisWorkbook.Worksheets("F24").Range("A1:E13").AutoFilter Field:=2, Criteria1:="East"',
  'N: ThisWorkbook.Worksheets("F24").Cells(ThisWorkbook.Worksheets("F24").Rows.Count, 1).End(xlUp).Row', 'N: ThisWorkbook.Worksheets("F24").Range("A1").End(xlDown).Row',
  'N: ThisWorkbook.Worksheets("F24").UsedRange.Rows.Count', 'N: ThisWorkbook.Worksheets("F24").Range("A1").CurrentRegion.Rows.Count')
T("TFilt", "f_toggle", 'ThisWorkbook.Worksheets("F25").Range("A1:E13").AutoFilter', 'V: ThisWorkbook.Worksheets("F25").AutoFilterMode', 'V: ThisWorkbook.Worksheets("F25").FilterMode',
  'E: ThisWorkbook.Worksheets("F25").ShowAllData', 'ThisWorkbook.Worksheets("F25").Range("A1:E13").AutoFilter', 'V: ThisWorkbook.Worksheets("F25").AutoFilterMode',
  'ThisWorkbook.Worksheets("F25").Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"', 'ThisWorkbook.Worksheets("F25").AutoFilterMode = False', 'S: Vis(ThisWorkbook.Worksheets("F25"))',
  'V: ThisWorkbook.Worksheets("F25").AutoFilterMode')
T("TFilt", "f_field_err", 'E: ThisWorkbook.Worksheets("F26").Range("A1:E13").AutoFilter Field:=9, Criteria1:="x"', 'V: ThisWorkbook.Worksheets("F26").AutoFilterMode')
T("TFilt", "f_cell", 'ThisWorkbook.Worksheets("F27").Range("A1").AutoFilter Field:=2, Criteria1:="South"', 'S: Vis(ThisWorkbook.Worksheets("F27"))')
T("TFilt", "f_refilter", 'ThisWorkbook.Worksheets("F28").Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"',
  'ThisWorkbook.Worksheets("F28").Range("A1:E13").AutoFilter Field:=2, Criteria1:="East"', 'S: Vis(ThisWorkbook.Worksheets("F28"))',
  'ThisWorkbook.Worksheets("F28").Range("A1:E13").AutoFilter Field:=2', 'S: Vis(ThisWorkbook.Worksheets("F28"))', 'V: ThisWorkbook.Worksheets("F28").FilterMode')
T("TFilt", "f_sort_filtered", 'ThisWorkbook.Worksheets("F29").Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"',
  'ThisWorkbook.Worksheets("F29").Range("A1:E13").Sort Key1:=ThisWorkbook.Worksheets("F29").Range("C1"), Order1:=xlDescending, Header:=xlYes', 'ThisWorkbook.Worksheets("F29").ShowAllData',
  'S: ColJoin(ThisWorkbook.Worksheets("F29"), 1, 13)')

# --------------------------------------------------------------------------------------------------------------- language
LANG_PROCS = '''
Const K1 = 5
Const K2 = K1 * 2
Public Const KS = "a" & "b"

Sub Inc(x)
    x = x + 1
End Sub

Sub Mut(ByVal arr)
    arr(0) = 99
End Sub

Sub MutR(arr)
    arr(0) = 77
End Sub

Function Counter()
    Static n As Long
    n = n + 1
    Counter = n
End Function

Function Opt(Optional a, Optional b = 5)
    If IsMissing(a) Then
        Opt = "missing" & b
    Else
        Opt = "given" & b
    End If
End Function

Function Rec(n)
    If n <= 1 Then
        Rec = 1
    Else
        Rec = n * Rec(n - 1)
    End If
End Function

Function NoRet()
End Function

Function TypedRet() As Long
End Function

Function Early()
    Early = 1
    Exit Function
    Early = 2
End Function

Function Total(ParamArray xs() As Variant)
    Dim i As Long
    For i = LBound(xs) To UBound(xs)
        Total = Total + xs(i)
    Next i
End Function

Function Handler1() As String
    On Error GoTo Fail
    x = 1 / 0
    Handler1 = Handler1 & "after"
    Exit Function
Fail:
    Handler1 = "caught" & Err.Number & "|"
    Resume Next
End Function

Function Handler2() As String
    On Error GoTo Fail
    Boom
    Handler2 = Handler2 & "after"
    Exit Function
Fail:
    Handler2 = "caught" & Err.Number & "|"
    Resume Done
Done:
    Handler2 = Handler2 & "done" & Err.Number
End Function

Sub Boom()
    Dim a(1 To 2)
    a(5) = 1
End Sub

Function Handler3() As String
    On Error Resume Next
    x = 1 / 0
    Handler3 = "n" & Err.Number
    On Error GoTo 0
    Handler3 = Handler3 & "|z" & Err.Number
End Function
'''
T("TLang", "byref", "n = 1", "Inc n", "N: n", "Inc (n)", "N: n", "Call Inc(n)", "N: n", "a = Array(1, 2)", "Inc a(0)", "N: a(0)",
  f"{S('AJ1')}.Value = 5", f"Inc {S('AJ1')}.Value", f"N: {S('AJ1')}.Value")
T("TLang", "arrays1", "a = Array(1, 2, 3)", "b = a", "b(0) = 9", "N: a(0)", "Dim c(1 To 2)", "c(1) = 5", "d = c", "d(1) = 6", "N: c(1)",
  "Mut a", "N: a(0)", "MutR a", "N: a(0)", "Dim e()", "E: x = UBound(e)", "ReDim e(1 To 2)", "e(2) = 4", "ReDim Preserve e(1 To 3)",
  "N: e(2)", "N: UBound(e)")
T("TLang", "arrays2", "Dim m(1 To 2, 1 To 3)", "For i = 1 To 2", "For j = 1 To 3", "m(i, j) = i * 10 + j", "Next j", "Next i",
  "N: UBound(m, 2)", "For Each x In m", 's = s & x & ","', "Next", "S: s", "N: LBound(Array(1, 2))", "N: UBound(Array())",
  "E: x = m(3, 1)", "Erase m", "N: m(1, 1)")
T("TLang", "loops", "n = 3", "For i = 1 To n", "n = n + 1", "c = c + 1", "Next", "N: c", "N: i", "For i = 1 To 0", "z = z + 1", "Next",
  "N: z", "For i = 1 To 5", "i = i + 1", "k = k + 1", "Next", "N: k", "For x = 0 To 1 Step 0.1", "f = f + 1", "Next", "N: f",
  "For i = 10 To 1 Step -3", "g = g & i", "Next", "S: g", "For q9 = 1 To 3", "hh = hh + 1", "Next", "N: hh")
T("TLang", "ifs1", "x = 0", "E: If x <> 0 And 1 / x > 1 Then y = 1", "If False Then p = 1: q = 2", "V: q",
  "If True Then p2 = 1 Else p2 = 2: q2 = 3", "V: q2", "If False Then p3 = 1 Else p3 = 2: q3 = 3", "V: q3", "V: IIf(True, 1, 2)",
  "E: x = IIf(True, 1, 1 / 0)")
T("TLang", "select1", "Select Case True", "Case 1 > 2", 's1 = "a"', "Case 2 > 1", 's1 = "b"', "End Select", "S: s1",
  'Select Case "b"', 'Case "a" To "c"', 's2 = "in"', "Case Else", 's2 = "out"', "End Select", "S: s2", "Select Case 5",
  "Case 1 To 3, 5", 's3 = "hit"', "Case Else", 's3 = "miss"', "End Select", "S: s3", 'Select Case "B"', 'Case "b"', 's4 = "same"',
  "Case Else", 's4 = "else"', "End Select", "S: s4")
T("TLang", "caseis", "x = 7", "Select Case x", "Case Is > 5", 's = "big"', "Case Else", 's = "else"', "End Select", "S: s")
T("TLang", "errs1", "E: Err.Raise 513, , \"boom\"", "E: Err.Raise vbObjectError + 1", "E: Error 13", 'E: x = CInt("abc")',
  "Dim r As Object", "E: x = r.Value", "E: x = Worksheets(\"NoSuch\").Name", "Dim arr(1 To 2)", "E: arr(3) = 1")
T("TLang", "errdesc", "Err.Clear", 'Err.Raise 513, , "boom"', "X: Err.Description", "Err.Clear", "x = 1 / 0", "X: Err.Description")
T("TLang", "handlers", "S: Handler1()", "S: Handler2()", "S: Handler3()")
T("TLang", "withs", f"With {S('AL1')}", ".Value = 1", "With .Offset(1, 0)", ".Value = 2", "End With", ".Offset(2, 0).Value = .Value + 10",
  "End With", f"N: {S('AL2')}.Value", f"N: {S('AL3')}.Value")
T("TLang", "consts", "N: K2", "S: KS", "N: vbYes", "N: xlUp", "N: Len(vbCrLf)", "N: Asc(vbTab)", "N: xlPasteValues",
  "N: xlCalculationManual", "N: &HFF", "N: &H8000", "N: &H8000&", "N: 1E3", "N: .5")
T("TLang", "procs", "N: Counter() + Counter()", "S: Opt()", "S: Opt(1, 2)", "S: Opt(, 7)", "S: Opt(b:=9)", "N: Rec(5)", "V: NoRet()",
  "V: TypedRet()", "N: Early()")
T("TLang", "paramarray", "N: Total(1, 2, 3)")
T("TLang", "midstmt", 's = "abc"', 'Mid(s, 2, 1) = "X"', "S: s")
T("TLang", "dollar", 'S: Left$("abc", 2) & Trim$(" a ") & UCase$("a") & Mid$("abc", 2) & Chr$(65)')
T("TBase", "optbase", "Dim a(3)", "N: LBound(a)", "x = Array(10, 20)", "N: LBound(x)", "N: x(1)", 'N: LBound(Split("a,b", ","))',
  "Dim m(2, 3)", "N: LBound(m, 2)", "N: UBound(Array(1, 2, 3))")
T("TEnum", "enum1", "N: Green")
T("TEnum", "enum2", "N: Colour.Green")

MODULE_HEADERS = {"TLang": LANG_PROCS, "TBase": "Option Base 1\n", "TEnum": "Enum Colour\n    Red = 1\n    Green\nEnd Enum\n"}


def module_sources():
    """{module name: VBA source}, and [(row, module, test name)] for the Out sheet."""
    by_module, index = {}, []
    for row, (module, name, lines) in enumerate(TESTS, 1):
        out, col = [f"Public Sub {name}()", "    On Error Resume Next", "    Application.DisplayAlerts = False"], 0
        for line in lines:
            kind = line[:3] if line[:3] in ("S: ", "N: ", "V: ", "E: ", "X: ") else None
            if kind is None:
                out.append("    " + line)
                continue
            col += 1
            body = line[3:]
            if kind == "X: ":  # as text, without clearing Err first
                out.append(f"    PutS {row}, {col}, {body}")
            elif kind == "E: ":
                out += ["    Err.Clear", "    " + body, f"    PutN {row}, {col}, Err.Number", "    Err.Clear"]
            else:
                put = {"S: ": "PutS", "N: ": "PutN", "V: ": "PutV"}[kind]
                out += ["    Err.Clear", f"    {put} {row}, {col}, {body}", "    If Err.Number <> 0 Then",
                        f'        PutS {row}, {col}, "ERR" & Err.Number', "    End If"]
        out += ["    Application.DisplayAlerts = True", "End Sub", ""]
        by_module.setdefault(module, []).extend(out)
        index.append((row, module, name))
    sources = {"H": HELPERS, **CLASSES}
    for module, lines in by_module.items():
        sources[module] = f'Attribute VB_Name = "{module}"\n' + MODULE_HEADERS.get(module, "") + "\n" + "\n".join(lines)
    return sources, index


def d(text):
    return dt.date.fromisoformat(text)


SORT_TEXT = ["banana", "Apple", "cherry", "apple", "Banana", "co-op", "coop", "co op", "CO-OP", "it's", "its", "_x", "10", "9",
             "a1", "A2", "éclair", "eclair", "zebra", " lead", "Zebra", "a-1"]
SORT_MIXED = [3, "b", True, 1, "a", False, None, 2.5, "10", (d("2024-01-05"), "date"), "B", 0, -1, ""]
SORT_KEYS = [["grp", "n", "idx"], ["b", 2, 1], ["a", 1, 2], ["b", 1, 3], ["a", 2, 4], ["c", 1, 5], ["a", 1, 6]]
REGIONS = ["North", "south", "NORTH", "East", "West", None, "North East", "north", "South", "East", "West ", "Northern"]
AMOUNTS = [(1250, "money"), 830.5, 412, (2100, "money"), 96.75, 540, 1250, 0, -5, (1000, "money"), 500, 999.99]


FILTER_ROWS = [["Id", "Region", "Amount", "Date", "Note"]] + [
    [100 + i, REGIONS[i], AMOUNTS[i], (d("2026-03-01") + dt.timedelta(days=i), "date"), f"n{i}"] for i in range(12)
]
SHEETS += [("S", [10], []),
           ("TX", [10], [[(None, "text")] for _ in range(20)]),
           ("D", [12], [["straße"], ["ÀÉÎ"], [" lead"]]),
           ("E", [8], [[1, "b1", "c1", None, "e1"], [2, "b2"], [3, None, None, None, None, None, "g3", "h3"],
                       [4, None, None, None, None, None, "g4", "h4"], [5, None, None, None, None, None, "g5", "h5"],
                       [None, None, None, None, None, None, None, None, "diag"], [7], [8]]),
           ("CP", [10], []),
           ("RN", [10], [[1]]),
           ("FX", [10], [[None, None, None, 5, None, 1, "a", "B", None, None, None, None, (1250, "money")],
                         [None, None, None, "x", None, 2, "b", "a", None, None, None, None, (d("2026-03-02"), "date")],
                         [None, None, None, True, None, 3, "c", "b", None, None, None, None, (0.08, "percent")],
                         [None, None, None, None, None, None, None, "A"], [None, None, None, 10, None, None, None, "c"]])]
SHEETS += [(f"SortT{i}", [12], [[v] for v in SORT_TEXT]) for i in (1, 2, 3)]
SHEETS += [(f"SortM{i}", [12], [[v] for v in SORT_MIXED]) for i in (1, 2)]
SHEETS += [(f"SortK{i}", [8, 8, 8], SORT_KEYS) for i in (1, 2, 3)]
SHEETS += [(f"F{i:02d}", [8, 12, 12, 12, 8], FILTER_ROWS) for i in range(1, 30)]


# ------------------------------------------------------------------------------------------------- more of the same
def W(sheet):
    return f'ThisWorkbook.Worksheets("{sheet}")'


D0 = "DateSerial(2024, 1, 1)"
T("TMore", "ddiff_h", f'N: DateDiff("h", {D0} + TimeSerial(10, 0, 0), {D0} + TimeSerial(11, 0, 0))',
  f'N: DateDiff("h", {D0} + TimeSerial(10, 30, 0), {D0} + TimeSerial(11, 29, 0))',
  f'N: DateDiff("h", {D0} + TimeSerial(10, 30, 0), {D0} + TimeSerial(11, 30, 0))',
  f'N: DateDiff("h", {D0} + TimeSerial(10, 59, 0), {D0} + TimeSerial(11, 1, 0))',
  f'N: DateDiff("h", {D0} + TimeSerial(23, 59, 59), {D0} + 1)',
  f'N: DateDiff("h", {D0} + TimeSerial(10, 0, 0), {D0} + TimeSerial(12, 59, 59))',
  f'N: DateDiff("d", {D0} + TimeSerial(23, 59, 59), {D0} + 1)')
T("TMore", "ddiff_n", f'N: DateDiff("n", {D0} + TimeSerial(10, 0, 59), {D0} + TimeSerial(10, 1, 0))',
  f'N: DateDiff("n", {D0} + TimeSerial(10, 0, 30), {D0} + TimeSerial(10, 1, 29))',
  f'N: DateDiff("n", {D0} + TimeSerial(10, 0, 0), {D0} + TimeSerial(10, 0, 59))',
  f'N: DateDiff("s", {D0} + TimeSerial(10, 0, 0), {D0} + TimeSerial(10, 0, 59))',
  f'N: DateDiff("n", {D0} + TimeSerial(10, 0, 0), {D0} + TimeSerial(11, 0, 0))')
T("TMore", "round3", "N: Round(-1.015, 2)", "N: Round(-8.345, 2)", "N: Round(0.045, 2)", "N: Round(1.0005, 3)", "N: Round(123.455, 2)",
  "N: Round(0.615, 2)", "N: Round(1.335, 2)", "N: Round(4.35, 1)", "N: Round(0.15, 1)", "N: Round(0.35, 1)")
T("TMore", "varcmp2", f'{W("S")}.Range("AS1").Value = 5', 'v = "5"', f'V: {W("S")}.Range("AS1").Value = v',
  f'V: {W("S")}.Range("AS1").Value = "5"', "Dim st As String", 'st = "5"', "V: 5 = st", f'V: {W("S")}.Range("AS1").Value = st',
  "Dim nn As Long", "nn = 5", "V: nn = v", "V: v = 5", f'V: {W("S")}.Range("AS1").Value < v')
T("TMore", "textnum", f'V: {W("TXN")}.Range("A1").Value = 10', f'V: {W("TXN")}.Range("A1").Value = {W("TXN")}.Range("A2").Value',
  f'N: {W("TXN")}.Range("A1").Value + {W("TXN")}.Range("A2").Value', f'V: {W("TXN")}.Range("A1").Value & {W("TXN")}.Range("A2").Value',
  f'V: {W("TXN")}.Range("A1").Value > {W("TXN")}.Range("A2").Value', f'S: TypeName({W("TXN")}.Range("A1").Value)',
  f'x = {W("TXN")}.Range("A1").Value', f'y = {W("TXN")}.Range("A2").Value', "V: x = y", "V: x < y")
T("TMore", "prefmt", f'{W("PF")}.Range("A1").Value = 45000', f'S: TypeName({W("PF")}.Range("A1").Value)',
  f'S: {W("PF")}.Range("A1").NumberFormat', f'{W("PF")}.Range("A2").Value = 0.5', f'S: {W("PF")}.Range("A2").NumberFormat',
  f'{W("PF")}.Range("A3").Value = 5', f'S: {W("PF")}.Range("A3").NumberFormat', f'S: {W("PF")}.Range("A4").NumberFormat',
  f'{W("PF")}.Range("A5").Value = "45000"', f'S: TypeName({W("PF")}.Range("A5").Value)')
T("TMore", "hidecopy", f'{W("HC")}.Rows(3).Hidden = True', f'{W("HC")}.Range("A1:A5").Copy {W("HC")}.Range("C1")',
  f'S: ColJoin({W("HC")}, 3, 5)', f'{W("HC")}.Range("A1:A5").Value = 9', f'{W("HC")}.Rows(3).Hidden = False', f'S: ColJoin({W("HC")}, 1, 5)')
T("TMore", "calcmanual2", "Application.Calculation = xlCalculationManual", f'{W("FX")}.Range("W1").Value = 1',
  f'{W("FX")}.Range("W2").Formula = "=W1+1"', f'{W("FX")}.Range("W1").Value = 10', f'N: {W("FX")}.Range("W2").Value',
  "Application.Calculation = xlCalculationAutomatic", f'N: {W("FX")}.Range("W2").Value')
T("TMore", "strmisc", "S: Str(0.25)", "S: Str(-0.5)", "S: CStr(CDate(0.5))", "S: Format(0.5)", "S: CStr(.5)", 'S: "x" & 0.5',
  "S: Trim(Str(12))", "S: CStr(-0.5)", "S: Str(1E+20)", "S: CStr(CDate(0))")
T("TMore", "sorterr", f'{W("SortE")}.Range("A1").Value = 3', f'{W("SortE")}.Range("A2").Value = CVErr(xlErrNA)',
  f'{W("SortE")}.Range("A3").Value = "a"', f'{W("SortE")}.Range("A4").Value = 1', f'{W("SortE")}.Range("A5").Value = CVErr(xlErrDiv0)',
  f'{W("SortE")}.Range("A6").Value = True',
  f'{W("SortE")}.Range("A1:A6").Sort Key1:={W("SortE")}.Range("A1"), Order1:=xlAscending, Header:=xlNo', f'S: ColJoin({W("SortE")}, 1, 6)')
T("TMore", "timecell", f'{W("S")}.Range("AW1").Value = TimeSerial(13, 5, 0)', f'S: TypeName({W("S")}.Range("AW1").Value)',
  f'S: {W("S")}.Range("AW1").NumberFormat', f'V: {W("S")}.Range("AW1").Value2',
  f'{W("S")}.Range("AW2").Value = DateSerial(2024, 1, 5) + TimeSerial(13, 5, 0)', f'S: {W("S")}.Range("AW2").NumberFormat')
T("TMore", "arrbyref2", "Dim q(1 To 2)", "q(1) = 1", "Inc2 q(1)", "N: q(1)")
T("TMore", "defprop", f'Set r = {W("S")}.Range("AX1")', "r = 5", f'N: {W("S")}.Range("AX1").Value', "x = r", "S: TypeName(x)",
  "r.Value = r.Value + 1", "N: r.Value", "If r = 6 Then", 's = "y"', "End If", "S: s", "S: TypeName(r)", "Set r2 = r", "r2.Value = 9",
  "N: r.Value")
T("TMore", "numfmt_read", f'S: {W("FX")}.Range("M1").NumberFormat', f'S: {W("FX")}.Range("M2").NumberFormat',
  f'S: {W("FX")}.Range("M3").NumberFormat', f'S: {W("FX")}.Range("D1").NumberFormat', f'S: {W("TX")}.Range("A12").NumberFormat')
T("TMore", "intlit", "E: x = 200 * 300", "E: x = 100 * 100", "N: 200 * 300&", "E: x = 32000 + 1000", "N: CLng(200) * 300")
T("TMore", "filt_eq2", f'{W("F30")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="=West"', f'S: Vis({W("F30")})',
  f'{W("F30")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="north east"', f'S: Vis({W("F30")})',
  f'{W("F30")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="North*"', f'S: Vis({W("F30")})')
WRITES2 = ["12%", "Jan 2024", "January", "12,5", "1,234,5", "1e-2", "1,000.5", "(1,000)", "-$5", "1,2", "12.5%", "$ 5", "1/2 ", "TRUE", " TRUE",
           "#REF!", "#VALUE!", "1.2.3", "March 5", "5 March 2024", "10:30", "1,000,000", "0,5", "1 %"]
for k, text in enumerate(WRITES2, 1):
    cell = f'{W("S")}.Cells({k}, 60)'
    T("TMore", f"x{k:02d}", f"{cell}.Value = {q(text)}", f"S: TypeName({cell}.Value)", f"V: {cell}.Value2", f"S: {cell}.NumberFormat")

MODULE_HEADERS["TMore"] = "Sub Inc2(x)\n    x = x + 1\nEnd Sub\n"
SHEETS += [("PF", [10], [[(None, "date")], [(None, "percent")], [(None, "money")], [(None, "text")], [(None, "date")]]),
           ("HC", [8], [[1], [2], [3], [4], [5]]), ("TXN", [8], [["10"], [10]]), ("SortE", [8], []),
           ("F30", [8, 12, 12, 12, 8], FILTER_ROWS)]


# ------------------------------------------------------- filtered ranges, hidden rows, text and numbers compared
def flt(sheet):
    return f'{W(sheet)}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"'


T("TModel", "fw_single_hidden", flt("F31"), f'{W("F31")}.Range("E3").Value = "h"', f'{W("F31")}.ShowAllData', f'S: ColJoin({W("F31")}, 5, 13)')
T("TModel", "fw_array", "Dim arr(1 To 12, 1 To 1)", "For i = 1 To 12", 'arr(i, 1) = "a" & i', "Next", flt("F32"),
  f'{W("F32")}.Range("E2:E13").Value = arr', f'{W("F32")}.ShowAllData', f'S: ColJoin({W("F32")}, 5, 13)')
T("TModel", "fw_formula", flt("F33"), f'{W("F33")}.Range("F2:F13").Formula = "=A2*2"', f'{W("F33")}.ShowAllData',
  f'S: ColJoin({W("F33")}, 6, 13)')
T("TModel", "fw_clear", flt("F34"), f'{W("F34")}.Range("E2:E13").Clear', f'{W("F34")}.ShowAllData', f'S: ColJoin({W("F34")}, 5, 13)')
T("TModel", "fw_loop", flt("F35"), f'For Each c In {W("F35")}.Range("E2:E13")', 'c.Value = "L"', "Next", f'{W("F35")}.ShowAllData',
  f'S: ColJoin({W("F35")}, 5, 13)')
T("TModel", "fw_copy_into", flt("F36"), f'{W("HC2")}.Range("A1:A3").Copy {W("F36")}.Range("E2")', f'{W("F36")}.ShowAllData',
  f'S: ColJoin({W("F36")}, 5, 13)')
T("TModel", "fw_value_copy", flt("F37"), f'{W("F37")}.Range("E2:E13").Value = {W("F37")}.Range("A2:A13").Value', f'{W("F37")}.ShowAllData',
  f'S: ColJoin({W("F37")}, 5, 13)')
T("TModel", "fw_multi_col", flt("F38"), f'{W("F38")}.Range("E2:F13").Value = "z"', f'{W("F38")}.ShowAllData', f'S: ColJoin({W("F38")}, 5, 13)',
  f'S: ColJoin({W("F38")}, 6, 13)')
T("TModel", "fw_partial", flt("F39"), f'{W("F39")}.Range("E3:E4").Value = "p"', f'{W("F39")}.Range("E5:E7").Value = "q"',
  f'{W("F39")}.Range("C3").ClearContents', f'{W("F39")}.Range("C5:C6").ClearContents', f'{W("F39")}.ShowAllData',
  f'S: ColJoin({W("F39")}, 5, 13)', f'S: ColJoin({W("F39")}, 3, 13)')
T("TModel", "fw_outside", flt("F40"), f'{W("F40")}.Range("H2:H13").Value = "o"', f'{W("F40")}.Range("H15:H16").Value = "u"',
  f'{W("F40")}.ShowAllData', f'S: ColJoin({W("F40")}, 8, 16)')
T("TModel", "fw_formula_arr", flt("F41"), f'{W("F41")}.Range("F2:F13").Value = "=A2+1"', f'{W("F41")}.ShowAllData',
  f'S: ColJoin({W("F41")}, 6, 13)', f'S: {W("F41")}.Range("F4").Formula')
T("TModel", "fw_read", flt("F42"), f'x = {W("F42")}.Range("A2:A13").Value', "N: UBound(x, 1)", "N: x(2, 1)",
  f'N: Application.WorksheetFunction.Sum({W("F42")}.Range("A2:A13"))', f'N: {W("F42")}.Range("A2:A13").Count',
  f'N: {W("F42")}.Range("A2:A13").Rows.Count')

FS_DATA = ["West", "West ", " West", "West  ", "WEST", "Wes", "West1", None, "west", "Wes t", "EastWest", "W"]
for k, crit in enumerate(['"West"', '"=West"', '"West "', '"W*t"', '"<>West"', '" West"', '"=west*"', '"<>*t"'], 1):
    T("TModel", f"fs{k}", f'{W(f"FS{k}")}.Range("A1:A13").AutoFilter Field:=1, Criteria1:={crit}', f'S: Vis({W(f"FS{k}")})')

T("TModel", "eh1", f'{W("EH1")}.Rows("7:8").Hidden = True', f'N: {W("EH1")}.Cells({W("EH1")}.Rows.Count, 1).End(xlUp).Row',
  f'N: {W("EH1")}.Range("A1").End(xlDown).Row', f'N: {W("EH1")}.Range("A5").End(xlDown).Row')
T("TModel", "eh2", f'{W("EH2")}.Rows("3:4").Hidden = True', f'N: {W("EH2")}.Range("A1").End(xlDown).Row',
  f'N: {W("EH2")}.Range("A2").End(xlDown).Row', f'N: {W("EH2")}.Range("A8").End(xlUp).Row', f'N: {W("EH2")}.Range("A5").End(xlUp).Row')
T("TModel", "eh3", f'{W("EH3")}.Columns("B:C").Hidden = True', f'N: {W("EH3")}.Range("A1").End(xlToRight).Column',
  f'{W("EH3")}.Columns("F").Hidden = True', f'N: {W("EH3")}.Cells(1, {W("EH3")}.Columns.Count).End(xlToLeft).Column',
  f'N: {W("EH3")}.Range("A1").End(xlToRight).Column')

T("TModel", "pow", "E: x = (-8) ^ (1 / 3)", "E: x = 0 ^ 0", "N: 0 ^ 0", "E: x = 0 ^ -1", "E: x = 2 ^ 1024", "N: (-8) ^ 3", "N: (-8) ^ -1",
  "E: x = (-8) ^ 0.5", "N: 4 ^ 0.5", "N: 2 ^ 0.5")
T("TModel", "midstmt2", 's = "abcdef"', 'Mid(s, 2, 1) = "X"', "S: s", 's = "abcdef"', 'Mid(s, 2) = "XY"', "S: s", 's = "abcdef"',
  'Mid(s, 5) = "WXYZ"', "S: s", 's = "abcdef"', 'Mid(s, 2, 3) = "Z"', "S: s", 's = "abcdef"', 'Mid$(s, 1, 1) = "Q"', "S: s",
  's = "abcdef"', 'E: Mid(s, 10) = "x"', 's = "abcdef"', 'Mid(s, 2, 10) = "12"', "S: s")
T("TModel", "switch", 'V: Switch(1 = 2, "a", True, "b")', "V: Switch(False, 1)", 'V: Switch(True, "x", True, "y")', "E: Error 13",
  "V: Choose(2, \"a\", \"b\")", "V: Choose(5, \"a\", \"b\")")
T("TModel", "formula_r2", f'{W("S")}.Range("BA1").Value = CVErr(xlErrNA)', f'S: {W("S")}.Range("BA1").Formula',
  f'{W("S")}.Range("BA2").Value = 0.1 + 0.2', f'S: {W("S")}.Range("BA2").Formula', f'{W("S")}.Range("BA3").Value = 1E+20',
  f'S: {W("S")}.Range("BA3").Formula', f'{W("S")}.Range("BA4").Value = 1 / 3', f'S: {W("S")}.Range("BA4").Formula',
  f'{W("S")}.Range("BA5").Value = False', f'S: {W("S")}.Range("BA5").Formula',
  f'{W("S")}.Range("BA6").Value = DateSerial(2024, 1, 5) + TimeSerial(12, 0, 0)', f'S: {W("S")}.Range("BA6").Formula')
T("TModel", "colstyle", f'{W("CS")}.Range("A1").Value = "00123"', f'S: TypeName({W("CS")}.Range("A1").Value)',
  f'V: {W("CS")}.Range("A1").Value2', f'S: {W("CS")}.Range("A1").NumberFormat', f'{W("CS")}.Range("B1").Value = 45000',
  f'S: TypeName({W("CS")}.Range("B1").Value)', f'{W("CS")}.Range("C1").Value = 5', f'S: {W("CS")}.Range("C1").NumberFormat',
  f'S: {W("CS")}.Range("A5").NumberFormat', f'S: {W("CS")}.Range("D5").NumberFormat', f'S: TypeName({W("CS")}.Range("C1").Value)')
T("TModel", "ccur", "S: CStr(CCur(1.00005))", "S: CStr(CCur(2.00015))", "S: CStr(CCur(0.00005))", "S: CStr(CCur(-1.00005))",
  "S: CStr(CCur(1.23455))", "S: CStr(CCur(1.23465))", "S: CStr(CCur(0.12345))", "S: CStr(CCur(1000000.00005))", "S: CStr(CCur(0.00015))",
  "S: CStr(CCur(123.45675))")
NUMERIC = ["($5)", "$(5)", " ( 5 ) ", "-(5)", "(-5)", "5 -", "- 5", "$-5", "-$5", "5$", "1 1/2", "TRUE", "1e5", "1.5e", "5,", ",5",
           "1,2,3", ".", "&HFF", "&O7", "1D5", "12:30", "1/2", "$", "%5", "5%", "+5", "1,23", "(5)", "5-", " 5 ", "1.2.3", "1e", "0x10",
           "1 000", "$ 5", "-", "+", "5.", ".5"]
for i in range(0, len(NUMERIC), 10):
    chunk = NUMERIC[i : i + 10]
    T("TModel", f"isnumb{i // 10}", *[f"V: IsNumeric({q(x)})" for x in chunk])
    T("TModel", f"cdblb{i // 10}", *[f"N: CDbl({q(x)})" for x in chunk])
T("TModel", "str2", "S: Str(0)", "S: Str(1)", "S: Str(-0.25)", "S: Str(100.5)", "S: Str(0.00001)", "S: Str(1 / 3)", "S: Str(-1.5)",
  "S: Str(0.5) & \"|\"", "S: Str(True)", "S: Str(12345.678)")
DATES = ["5 Jan 2024", "Jan 5, 2024", "5-Jan-2024", "5-Jan-24", "January 2024", "Jan 2024", "2024-01-05", "2024-01-05 13:00", "2024/01/05",
         "13:05", "1:05 PM", "13/5/2024", "5/13/2024", "45000", "20240105", "January 5, 2024 1:05 PM", "5 January 2024", "1 Feb 99",
         "1 Feb 29", "1 Feb 30", "Feb 30 2024", "13:05:09", "24:00", "12 am", "2024-1-5", "05-01-2024 "]
for i in range(0, len(DATES), 2):
    T("TModel", f"cdate{i // 2:02d}", *[f"N: CDbl(CDate({q(x)}))" for x in DATES[i : i + 2]], *[f"V: IsDate({q(x)})" for x in DATES[i : i + 2]])
T("TModel", "manual3", "Application.Calculation = xlCalculationManual", f'{W("FX")}.Range("AF1").Value = 1',
  f'{W("FX")}.Range("AF2").Formula = "=AF1+1"', f'{W("FX")}.Range("AF3").Formula = "=AF2*10"', f'N: {W("FX")}.Range("AF3").Value',
  f'{W("FX")}.Range("AF1").Value = 5', f'N: {W("FX")}.Range("AF2").Value', f'N: {W("FX")}.Range("AF3").Value',
  f'{W("FX")}.Range("AF4").Formula = "=AF2+AF3"', f'N: {W("FX")}.Range("AF4").Value', f'{W("FX")}.Calculate',
  f'N: {W("FX")}.Range("AF3").Value', "Application.Calculation = xlCalculationAutomatic", f'N: {W("FX")}.Range("AF4").Value')
T("TModel", "showall", f'E: {W("F31")}.ShowAllData', f'V: {W("EH1")}.AutoFilterMode', f'E: {W("EH1")}.ShowAllData')
T("TModel", "sortfn", f'{W("FX")}.Range("AC1").Value = 3', f'{W("FX")}.Range("AC2").Value = "b"', f'{W("FX")}.Range("AC3").Value = True',
  f'{W("FX")}.Range("AC4").Value = "a"', f'{W("FX")}.Range("AC5").Value = 1', f'{W("FX")}.Range("AC6").Value = False',
  f'{W("FX")}.Range("AD1").Formula2 = "=SORT(AC1:AC6)"', f'S: ColJoin2({W("FX")}, 30, 6)',
  f'{W("FX")}.Range("AE1").Formula2 = "=SORT(AC1:AC6,1,-1)"', f'S: ColJoin2({W("FX")}, 31, 6)')

VC_SETUP = [f'Set ws = {W("VC")}', "Dim st As String", 'st = "5"', "Dim nn As Long", "nn = 5", "Dim sa As String", 'sa = "abc"', "v5 = 5",
            'vs = "5"', 'va = "abc"']
T("TCompare", "vc1", *VC_SETUP, 'V: ws.Range("A1").Value = ws.Range("A2").Value', 'V: ws.Range("A1").Value = "5"',
  'V: ws.Range("A1").Value = "05"', 'V: ws.Range("A1").Value = "Total"', 'V: ws.Range("A1").Value < "Total"',
  'V: ws.Range("A2").Value = 5', 'V: ws.Range("A3").Value = 5', 'V: ws.Range("A2").Value > 4', 'V: ws.Range("A3").Value > 4',
  'V: ws.Range("A4").Value = ""', 'V: ws.Range("A4").Value = 0')
T("TCompare", "vc2", *VC_SETUP, "V: st = nn", "V: sa = nn", "V: nn = vs", "V: nn = va", "V: st = v5", "V: sa = v5", "V: sa > v5", "V: v5 = vs",
  "V: v5 < va", 'V: 5 = "abc"', 'V: "abc" = 5')
T("TCompare", "vc3", *VC_SETUP, 'V: Trim(ws.Range("A2").Value) = ws.Range("A1").Value', 'V: Trim$(ws.Range("A2").Value) = ws.Range("A1").Value',
  'V: CStr(ws.Range("A1").Value) = ws.Range("A2").Value', 'V: CLng(ws.Range("A2").Value) = ws.Range("A1").Value',
  'V: ws.Range("A1").Value = Val(ws.Range("A2").Value)', 'V: Len(ws.Range("A2").Value) = "1"',
  'V: (ws.Range("A2").Value & "") = ws.Range("A1").Value', 'V: (ws.Range("A1").Value + 0) = ws.Range("A2").Value',
  'V: UCase(ws.Range("A2").Value) = ws.Range("A1").Value', 'V: Left(ws.Range("A2").Value, 1) = ws.Range("A1").Value',
  'V: Left$(ws.Range("A2").Value, 1) = ws.Range("A1").Value')
T("TCompare", "vc4", *VC_SETUP, "V: CStr(5) = 5", "V: Str(5) = 5", "V: RetS() = v5", "V: RetV() = v5", "V: RetN() = vs", "V: RetVn() = vs",
  "Dim sarr(1 To 1) As String", 'sarr(1) = "5"', "V: sarr(1) = v5", 'varr = Array("5")', "V: varr(0) = v5", "V: (st & \"\") = v5",
  "V: (vs & \"\") = v5", "V: (v5 & \"\") = nn")
T("TCompare", "vc5", *VC_SETUP, 'V: ws.Range("A6").Value = "True"', 'V: ws.Range("A6").Value = -1', 'vt = "True"',
  'V: ws.Range("A6").Value = vt', 'V: ws.Range("A4").Value = vs', 'V: ws.Range("A4").Value < vs', 'V: ws.Range("A4").Value = v5',
  'V: ws.Range("A4").Value < v5', 'V: ws.Range("A5").Value = ws.Range("A2").Value', 'V: ws.Range("A5").Value = 5',
  'V: ws.Range("A1").Value = ws.Range("A1").Value', 'V: ws.Range("A2") = ws.Range("A1")', 'V: ws.Cells(1, 1) = ws.Cells(2, 1)',
  'V: ws.Cells(1, 1) = "5"')
T("TCompare", "vc_sel", *VC_SETUP, 'Select Case ws.Range("A1").Value', 'Case "5"', 'r1 = "hit"', "Case Else", 'r1 = "miss"', "End Select",
  "S: r1", "Select Case v5", "Case vs", 'r2 = "hit"', "Case Else", 'r2 = "miss"', "End Select", "S: r2", "Select Case nn", "Case vs",
  'r3 = "hit"', "Case Else", 'r3 = "miss"', "End Select", "S: r3", "Select Case v5", 'Case "4" To "6"', 'r4 = "hit"', "Case Else",
  'r4 = "miss"', "End Select", "S: r4", "Select Case vs", "Case 5", 'r5 = "hit"', "Case Else", 'r5 = "miss"', "End Select", "S: r5",
  "Select Case v5", "Case Is > \"4\"", 'r6 = "hit"', "Case Else", 'r6 = "miss"', "End Select", "S: r6")
T("TEnum2", "enum3", "N: ShRed", "N: ShGreen", "N: ShPurple", "N: ShNeg", "N: ShCalc", "N: ShAfter", "N: BxSmall", "N: BxMedium",
  "N: Shade.ShBlue", "Dim c As Shade", "c = ShGreen", "N: c", "S: TypeName(c)", "S: TypeName(ShGreen)")

WRITES3 = ["1,234.5", "1,2345", "12,345,678", ",5", "1,,000", "1,000,00", "$1,23", "5$", "$-5", "($5)", "(5%)", "5E3", "1.5%", ".5%", "%5",
           "0 1/2", "1 3/8", "2 10/16", "-1 1/2", "False", "tRuE", "#NAME?", "#NUM!", "#NULL!", "#n/a", "N/A", "e5", "--5", "+-5", "5+",
           "$", "%", "()", "(5", "5)", " (5) ", "( 5 )", "- 5", "5 -", "1 e3", "1,000", "1,000.", "1.000,5", "001", "1e+3", "1E-3", "1.e3",
           ".e3", "1e3.5", "$1e3", "1e3%", "(1e3)", "1 / 2", "Mar", "May", "may 5", "5 may", "12 am", "12:30 pm", "1:30", "25:00", "1:60",
           "13:00:00", "2024/01/05", "01.05.2024", "1-Jan", "Jan-24", "Q1 2024", "1st", "10%5", "1,234 ", " 1,234", "1 234", "+1,234",
           "+$5", "$5.555", "3e", "1_000", "5 %%", "$5%", "1.5e3", "12e", "1e1000", "-1e400", "1/2/2024 10:00", "5-", "(5.5)", "$(5)",
           "-(5)", "1,234e2", "TRUE FALSE", "=", "=5", "'5", "''5", "5'", "a=1", "+", "++5", "+5%"]
for k, text in enumerate(WRITES3, 1):
    cell = f'{W("S")}.Cells({k}, 70)'
    T("TWrites", f"y{k:03d}", f"{cell}.Value = {q(text)}", f"S: TypeName({cell}.Value)", f"V: {cell}.Value2", f"S: {cell}.NumberFormat")

F3_SETUP = [f'{W("FX")}.Range("Z1").Value = 0.3', f'{W("FX")}.Range("AA1").Value = "hit"', f'{W("FX")}.Range("Z2").Formula = "=0.1+0.2"',
            f'{W("FX")}.Range("Z3").Value = 0.3']
FORMULAS3 = [
    "=1.1-1=0.1", "=(1.1-1)=0.1", "=4.35*100=435", "=4.1-4=0.1", "=0.1+0.2>0.3", "=0.1+0.2<=0.3", "=0.1+0.2>=0.3", "=0.1+0.2<0.3",
    "=0.1+0.2<>0.3", "=1+1E-15=1", "=1+1E-14=1", "=1+2^-44=1", "=1+2^-45=1", "=1+2^-46=1", "=1+2^-47=1", "=1+2^-48=1", "=1+2^-49=1",
    "=1+2^-50=1", "=1+2^-52=1", "=1000000+2^-28=1000000", "=1000000+2^-30=1000000", "=1E+15+1=1E+15", "=1E+14+1=1E+14",
    '=IF(0.1+0.2=0.3,"eq","ne")', "=(1+2^-44)-1", "=(1+2^-46)-1", "=(1+2^-47)-1", "=(1+2^-48)-1", "=(1+2^-49)-1", "=(1+2^-50)-1",
    "=(1+2^-52)-1", "=(0.1+0.2-0.3)", "=(0.1+0.2-0.3)*1", "=0.1+0.2-0.3+0", "=-0.3+0.1+0.2", "=1-0.9-0.1", "=0.5-0.4-0.1",
    "=1*(0.5-0.4-0.1)", "=0.3-(0.1+0.2)", "=SUM(0.1,0.2,-0.3)", "=SUM(0.1,0.2)-0.3", "=1.1-1-0.1", "=43.1-43.2+1", "=100.1-100",
    "=MATCH(0.1+0.2,Z1:Z1,0)", "=VLOOKUP(0.1+0.2,Z1:AA1,2,FALSE)", "=IF(Z2=Z3,1,0)", "=Z2-Z3", "=(Z2-Z3)", "=Z2=Z3", "=ABS(Z2-Z3)",
    "=MAX(Z2,Z3)=Z3", "=INT(0.1+0.2+0.7)", "=INT(4.35*100)", "=4.35*100", "=IF(4.35*100<435,1,0)", "=ROUND(4.35*100,0)", "=Z2>Z3",
    "=XLOOKUP(0.1+0.2,Z1:Z1,AA1:AA1)", "=(-8)^(2/3)", "=(-32)^(1/5)", "=(-8)^0.5", "=(-27)^(1/3)", "=(-8)^-1", "=(-8)^2", "=(-1)^(1/3)",
    "=0^-1", "=2^1023*2", "=10^308*10", '=SUM("a",1)', '=COUNT("5",TRUE,"a")', '=COUNTA("",1)', '=MAX("5",3)', "=MIN(TRUE,3)",
    '=AVERAGE("5",TRUE)', "=SUM(D2)", '=AND("TRUE",1)', '=AND("x",1)', "=OR(D2:D2)", "=AND(D2,TRUE)", "=AND(D4)", "=NOT(D2)",
    "=AND(1,0)", "=OR(D1:D5)", "=AND(D4,TRUE)", "=OR(D3:D4)", "=0.1+0.2-0.3=0", "=(0.1+0.2-0.3)=0", "=1-0.9=0.1", "=10-9.9", "=10-9.9=0.1",
    "=0.1*3", "=0.1*3-0.3", "=1/3+1/3+1/3-1", "=2^0.5*2^0.5-2", "=2^0.5*2^0.5=2",
]
for k, f in enumerate(FORMULAS3, 1):
    cell = f'{W("FX")}.Range("Y{k}")'
    T("TFloat", f"g{k:03d}", *F3_SETUP, f"{cell}.Formula = {q(f)}", f"V: {cell}.Value")

HELPERS += '''
Public Function ColJoin2(ByVal ws As Object, ByVal col As Long, ByVal n As Long) As String
    Dim r As Long, s As String
    For r = 1 To n
        s = s & Show(ws.Cells(r, col).Value) & "|"
    Next r
    ColJoin2 = s
End Function
'''
MODULE_HEADERS["TCompare"] = ('Function RetS() As String\n    RetS = "5"\nEnd Function\nFunction RetV()\n    RetV = "5"\nEnd Function\n'
                          "Function RetN() As Long\n    RetN = 5\nEnd Function\nFunction RetVn()\n    RetVn = 5\nEnd Function\n")
MODULE_HEADERS["TEnum2"] = ("Enum Shade\n    ShRed = 1\n    ShGreen\n    ShBlue = 10\n    ShPurple\n    ShNeg = -5\n    ShCalc = ShBlue * 2\n"
                          "    ShAfter\nEnd Enum\nPrivate Enum BoxSize\n    BxSmall\n    BxMedium\nEnd Enum\n")
SHEETS += [(f"F{i}", [8, 12, 12, 12, 8], FILTER_ROWS) for i in range(31, 43)]
SHEETS += [(f"FS{i}", [12], [["K"]] + [[v] for v in FS_DATA]) for i in range(1, 9)]
SHEETS += [(f"EH{i}", [8], [[1, 2, 3, 4, 5, 6]] + [[n] for n in range(2, 9)]) for i in (1, 2, 3)]
SHEETS += [("VC", [8], [[5], ["5"], ["abc"], [None], ["05"], [True]]),
           ("CS", [(10, "text"), (10, "date"), (10, "money"), 10], [])]


# ------------------------------------------------------------------------------------ what a number format makes of a cell
# The number formats cells carry in the workbook, by style name: one of Excel's own by its number, or a format code.
# (The builder has "bold", "money" (#,##0.00), "date" (yyyy-mm-dd) and "percent" (0%) already.)
STYLES = [("text", 49), ("t20", 20), ("t19", 19), ("t45", 45), ("t46", 46), ("d16", 16), ("d17", 17), ("d22", 22), ("d14", 14),
                ("yyyy", "yyyy"), ("mmmm", "mmmm"), ("dddd", "dddd"), ("hlit", 'h "hours"'), ("mlit", '"m"0'), ("m1", "m"),
                ("mmss0", "mm:ss.0"), ("c5", 5), ("c7", 7), ("c8", 8), ("c42", 42), ("c44", 44), ("n41", 41), ("n43", 43),
                ("euro", "[$€-407] #,##0.00"), ("euroafter", "#,##0.00 [$€-407]"), ("usdlit", '#,##0.00 "USD"'),
                ("dollarq", '"$"#,##0.00'), ("pound", "£#,##0.00"), ("usdcode", "[$USD] #,##0.00"), ("n2", 2), ("n4", 4),
                ("dollarbare", "$0.00"), ("sci", 11), ("frac", 12), ("yen", "[$¥-411]#,##0"), ("n0000", "0.0000"), ("p2", 10),
          ("d15", 15), ("t18", 18), ("n37", 37), ("f13", 13), ("t21", 21), ("n39", 39), ("s48", 48),
          ("unlocked", 0, {"unlocked": True})]
B4_DATES = ["t20", "t19", "t45", "t46", "d16", "d17", "d22", "d14", "yyyy", "mmmm", "dddd", "hlit", "mlit", "m1", "mmss0", "sci", "frac"]
B4_MONEY = ["c5", "c7", "c8", "c42", "c44", "n41", "n43", "euro", "euroafter", "usdlit", "dollarq", "pound", "usdcode", "n2", "n4",
            "dollarbare", "yen", "money", "percent"]
B4 = W("B4")
for k in range(1, len(B4_DATES) + 1):
    T("TFormat", f"dfmt{k:02d}", f"S: TypeName({B4}.Cells({k}, 1).Value)", f"S: {B4}.Cells({k}, 1).NumberFormat")
for k in range(1, len(B4_MONEY) + 1):
    T("TFormat", f"cfmt{k:02d}", f"S: TypeName({B4}.Cells({k}, 2).Value)", f"V: {B4}.Cells({k}, 2).Value", f"V: {B4}.Cells({k}, 2).Value2",
      f"S: {B4}.Cells({k}, 2).NumberFormat")
CUR = ["Dim c As Currency, d2 As Double, i As Integer, l As Long, sg As Single", "c = 10.5", "d2 = 1.5", "i = 2", "l = 3", "sg = 1.5"]
T("TFormat", "cur1", *CUR, "S: TypeName(c + i)", "S: TypeName(c + l)", "S: TypeName(c + d2)", "S: TypeName(c + sg)", "S: TypeName(c * i)",
  "S: TypeName(c * d2)", "S: TypeName(c * c)", "S: TypeName(c / i)", "S: TypeName(c / c)", "S: TypeName(c \\ i)", "S: TypeName(c Mod i)",
  "S: TypeName(c ^ 2)", "S: TypeName(-c)", "S: TypeName(c - c)")
T("TFormat", "cur2", *CUR, 'S: TypeName(c & "")', "S: TypeName(Abs(c))", "S: TypeName(Int(c))", "S: TypeName(Fix(c))", "S: TypeName(Round(c, 1))",
  "S: TypeName(Sgn(c))", "S: TypeName(c + True)", 'S: TypeName(c + "1")', "S: TypeName(c + Empty)", "S: TypeName(c + CDate(1))",
  "S: TypeName(c * l)", "S: TypeName(c - d2)", "S: TypeName(i * c)", "S: TypeName(d2 * c)")
T("TFormat", "cur3", *CUR, "V: c * 1.00005", "V: CCur(1.2346) * CCur(1.2346)", "V: CCur(0.0001) * CCur(0.5)", "V: CCur(10) / CCur(3)",
  "V: CCur(1.5) + 1.00005", "V: CCur(2.5) * 2", "V: CCur(1.23455)", "V: CCur(1.23445)", "V: c = 10.5", "V: CCur(0.1) + CCur(0.2) = CCur(0.3)",
  "V: CCur(0.0003) * CCur(0.5)", "V: CCur(1.1111) * 3", "V: CCur(10) \\ 3", "V: CCur(10.5) Mod 3")
T("TFormat", "cur4", *CUR, "E: x = CCur(922337203685477) + CCur(1)", "E: x = CCur(922337203685477) * 2", "S: TypeName(c * 2.5)",
  "V: CCur(3.3333) * 3", "V: CCur(0.0001) / 2", "S: CStr(CCur(1234.5))", "S: CStr(CCur(0.1))", "S: Format(CCur(1234.5), \"0.00\")",
  "V: CCur(2.5) > 2.4999", "V: -CCur(1.5)", "V: Abs(CCur(-1.25))", "V: Int(CCur(-1.5))", "V: Round(CCur(2.345), 2)", "V: CCur(1.005) * 100")
T("TFormat", "cur5", f"{B4}.Range(\"D1\").Value = CCur(2.5)", f"S: {B4}.Range(\"D1\").NumberFormat", f"S: TypeName({B4}.Range(\"D1\").Value)",
  f"V: {B4}.Range(\"D1\").Value2", f"{B4}.Range(\"D2\").Value = CCur(1234.5678)", f"V: {B4}.Range(\"D2\").Value2",
  f"S: {B4}.Range(\"D2\").NumberFormat", "Dim cc As Currency", "cc = 7.25", f"{B4}.Range(\"D3\").Value = cc",
  f"S: {B4}.Range(\"D3\").NumberFormat", f"{B4}.Range(\"D4\").Value2 = cc", f"S: {B4}.Range(\"D4\").NumberFormat",
  f"{B4}.Range(\"D5\").Formula = cc", f"S: {B4}.Range(\"D5\").NumberFormat")
T("TFormat", "cur6", f"v = {B4}.Cells(2, 2).Value", "S: TypeName(v)", "S: TypeName(v * 3)", "V: v * 3", "V: v / 3", "V: v * 1.1", "V: v + 0.00004",
  f"arr = {B4}.Range(\"B2:B3\").Value", "S: TypeName(arr(1, 1))", f"V: {B4}.Cells(2, 2).Value + {B4}.Cells(2, 2).Value",
  f"V: {B4}.Cells(2, 2).Value2 + {B4}.Cells(2, 2).Value2", "Dim dd As Double", f"dd = {B4}.Cells(2, 2).Value", "V: dd",
  f"V: Application.WorksheetFunction.Sum({B4}.Range(\"B2:B3\"))", f"V: {B4}.Cells(2, 2).Value = 1.2346", f"V: {B4}.Cells(2, 2).Value = 1.23456")
TEXTS4 = [1234.56789, 123456789, 12345678901, 0.000012345, 1234567.891, -1234567.5, 0.1234567891234, 1e15, 1.5e-10, 99999999999,
          123456.789012, 12345678, 1234567.8, 0.1, 1 / 3, 100000000000, 1e-5, 123456789.5, -12345678901, 0.00001234]
for k, v in enumerate(TEXTS4, 1):
    T("TFormat", f"txt{k:02d}", f"{B4}.Cells({k}, 6).Value = {v!r}", f"S: {B4}.Cells({k}, 6).Text")
T("TFormat", "txtnarrow", f"{B4}.Range(\"E1\").Value = 123456", f"S: {B4}.Range(\"E1\").Text", f"{B4}.Range(\"E2\").Value = 12.3456",
  f"S: {B4}.Range(\"E2\").Text", f"{B4}.Range(\"E3\").Value = \"abcdefghij\"", f"S: {B4}.Range(\"E3\").Text",
  f"{B4}.Range(\"E4\").Value = DateSerial(2024, 1, 5)", f"S: {B4}.Range(\"E4\").Text", f"{B4}.Range(\"E5\").Value = True",
  f"S: {B4}.Range(\"E5\").Text", f"{B4}.Range(\"E6\").Value = 1234", f"S: {B4}.Range(\"E6\").Text")
T("TFormat", "valfill", f"{B4}.Range(\"H1\").Value = 1", f"{B4}.Range(\"H2\").Value = 2", f"{B4}.Range(\"H3\").Value = 3",
  f"{B4}.Range(\"I1:I3\").Value = \"=H1*2\"", f"S: {B4}.Range(\"I2\").Formula", f"S: {B4}.Range(\"I3\").Formula", f"V: {B4}.Range(\"I3\").Value")
T("TFormat", "clearfmt", f"{B4}.Range(\"B1\").Clear", f"S: {B4}.Range(\"B1\").NumberFormat", f"V: {B4}.Range(\"B1\").Value",
  f"{B4}.Range(\"B2\").ClearContents", f"S: {B4}.Range(\"B2\").NumberFormat", f"{B4}.Range(\"B2\").Value = 5",
  f"S: TypeName({B4}.Range(\"B2\").Value)", f"{B4}.Range(\"B1\").Value = 5", f"S: TypeName({B4}.Range(\"B1\").Value)",
  f"{W('CS')}.Range(\"A2\").Clear", f"S: {W('CS')}.Range(\"A2\").NumberFormat", f"S: {W('CS')}.Range(\"A3\").NumberFormat",
  f"{W('CS')}.Range(\"A2\").Value = \"007\"", f"V: {W('CS')}.Range(\"A2\").Value", f"{W('CS')}.Columns(2).Clear",
  f"S: {W('CS')}.Range(\"B5\").NumberFormat")
T("TFormat", "pasteblank", f"{B4}.Range(\"K1\").Copy {B4}.Range(\"A8\")", f"S: {B4}.Range(\"A8\").NumberFormat", f"V: {B4}.Range(\"A8\").Value",
  f"{B4}.Range(\"A8\").Value = 45296", f"S: TypeName({B4}.Range(\"A8\").Value)", f"{W('CS')}.Range(\"D1\").Copy {W('CS')}.Range(\"A4\")",
  f"S: {W('CS')}.Range(\"A4\").NumberFormat", f"{W('CS')}.Rows(6).Copy {W('B4')}.Rows(30)", f"S: {B4}.Range(\"A30\").NumberFormat",
  f"S: {B4}.Range(\"D30\").NumberFormat")
T("TFormat", "wsfn2", "Set wf = Application.WorksheetFunction", 'N: wf.Max("5", 3)', 'N: wf.Count("5", True, "a")', 'E: x = wf.Sum("a", 1)',
  'N: wf.Average("5", True)', 'arr = Array(1, "2", True)', "N: wf.Sum(arr)", "N: wf.Count(arr)", 'N: wf.Min("5", 3)', "N: wf.Sum(True, True)",
  'N: wf.Sum("5%", 1)', 'E: x = wf.Max("a", 1)', "N: wf.CountA(arr)", 'N: wf.Sum(" 5 ", 1)')
T("TFormat", "fvalues", f'{W("FS9")}.Range("A1:A13").AutoFilter Field:=1, Criteria1:=Array("West", "Wes"), Operator:=xlFilterValues',
  f'S: Vis({W("FS9")})', f'{W("FS9")}.Range("A1:A13").AutoFilter Field:=1, Criteria1:=Array("west ", "W"), Operator:=xlFilterValues',
  f'S: Vis({W("FS9")})', f'{W("FS9")}.Range("A1:A13").AutoFilter Field:=1, Criteria1:=">West"', f'S: Vis({W("FS9")})',
  f'{W("FS9")}.Range("A1:A13").AutoFilter Field:=1, Criteria1:="West", Operator:=xlOr, Criteria2:="W "', f'S: Vis({W("FS9")})',
  f'{W("FS9")}.Range("A1:A13").AutoFilter Field:=1, Criteria1:="="', f'S: Vis({W("FS9")})',
  f'{W("FS9")}.Range("A1:A13").AutoFilter Field:=1, Criteria1:="<>"', f'S: Vis({W("FS9")})')
T("TFormat", "manual4", "Application.Calculation = xlCalculationAutomatic", f'{W("FX")}.Range("AR1").Value = 1',
  f'{W("FX")}.Range("AR2").Formula = "=AR1+1"', "Application.Calculation = xlCalculationManual", f'{W("FX")}.Range("AR1").Value = 5',
  f'N: {W("FX")}.Range("AR2").Value', f'{W("FX")}.Range("AR3").Formula = "=AR2*10"', f'N: {W("FX")}.Range("AR3").Value',
  f'{W("FX")}.Range("AR2").Formula = "=AR1+2"', f'N: {W("FX")}.Range("AR2").Value', f'N: {W("FX")}.Range("AR3").Value',
  f'{W("FX")}.Range("AR4").Value = "=AR1*2"', f'N: {W("FX")}.Range("AR4").Value', f'{W("FX")}.Range("AR1").Value = 7',
  f'N: {W("FX")}.Range("AR4").Value', f'{W("FX")}.Range("AR5").Formula = "=SUM(AR1:AR4)"', f'N: {W("FX")}.Range("AR5").Value',
  "Application.Calculate", f'N: {W("FX")}.Range("AR5").Value', f'{W("FX")}.Range("AR1").Value = 9', f'{W("FX")}.Range("AR2").Calculate',
  f'N: {W("FX")}.Range("AR2").Value', f'N: {W("FX")}.Range("AR3").Value', "Application.Calculation = xlCalculationAutomatic",
  f'N: {W("FX")}.Range("AR3").Value')

F4_SETUP = F3_SETUP + [f'{W("FX")}.Range("AC1").Value = 0.1', f'{W("FX")}.Range("AC2").Value = 0.2', f'{W("FX")}.Range("AC3").Value = -0.3']
FORMULAS4 = [
    "=SUM(0.1,0.2,-0.3)*1", "=(SUM(0.1,0.2,-0.3))", "=SUM(0.1,0.2,-0.3)+0", "=SUM(-0.3,0.1,0.2)", "=SUM(0.1,0.2,-0.3,0)", "=SUM(AC1:AC3)",
    "=SUM(AC1:AC3)*1", "=ABS(SUM(AC1:AC3))", "=SUM(1,2^-50,-1)", "=SUM(1,2^-49,-1)", "=AVERAGE(0.1,0.2,-0.3)", "=SUM(0.1,0.2,-0.3)=0",
    "=-(0.1+0.2-0.3)", "=IF(TRUE,0.1+0.2-0.3)", '=0.1+0.2-0.3&""', "=(1.9+2^-49)-1.9", "=(1000+2^-40)-1000", "=(1000+2^-41)-1000",
    "=(1000+2^-42)-1000", "=(0.001+2^-59)-0.001", "=(0.001+2^-60)-0.001", "=(0.001+2^-61)-0.001", "=1+2^-50-1", "=2^-50+1-1",
    "=1-(1-2^-50)", "=1-(1-2^-49)", "=(1.5+2^-49)-1.5", "=(1.1+2^-49)-1.1", "=(4.35*100-435)", "=4.35*100-435", "=TRUNC(4.35*100)",
    "=ROUNDDOWN(4.35*100,0)", "=FLOOR(4.35*100,1)", "=INT(0.29*100)", "=INT((0.1+0.7)*10)", "=ROUNDUP(1.1*3,1)", "=INT(1-2^-50)",
    "=INT(1-2^-53)", "=MOD(4.35*100,1)", "=INT(-4.35*100)", "=2.9999999999999996", "=INT(2.9999999999999996)", '=AND("x")',
    '=AND("FALSE",1)', '=OR("x",0)', '=AND("1")', '=OR("TRUE")', "=AND(D2)", "=AND(D1)", "=OR(D2,D4)", "=AND(TRUE,D2:D2)", '=NOT("x")',
    '=NOT("TRUE")', '=IF("x",1,2)', '=IF("TRUE",1,2)', "=AND(D3,D2)", "=OR(D4,FALSE)", '=AND(0,"x")', "=IF(D2,1,2)", '=MAX("a",1)',
    '=AVERAGE("a",1)', '=MIN("5",3)', '=SUM("5%",1)', '=SUM("$5",1)', '=SUM(" 5 ",1)', '=COUNT("")', '=SUM("",1)', '=SUM({1,2,"3"})',
    "=SUM(TRUE,TRUE)", '=COUNT({1,"2",TRUE})', '=MAX({1,"9"})', '=SUM(D1:D5,"3")', '=PRODUCT("2",3)', '=COUNT(D1:D5,"7",TRUE)',
    '=MAX(TRUE,"x")', '="5%"+1', '="$5"+1', '="1,000"+1', '=" 5 "+1', '="1e3"+1', '="(5)"+1', '="5-"+1', '="1 1/2"+1', '="TRUE"+1',
    '="inf"+1', '="nan"+1', '="0x10"+1', '="1_000"+1', '=VALUE("5%")', '=-"5"', '=""+1', "=1E-20=0", "=0.1+0.2=0.30000000000000004",
    "=1.000000000000001=1", "=123456789012345678", "=(-8)^(-1/3)", "=(-8)^(1/4)", "=(-8)^(3/5)", "=(-8)^0.333333333333333",
    "=(-8)^(2/6)", "=(-1)^0.2", "=(-32)^0.2", "=POWER(-8,1/3)", "=(-8)^(1/3)*1", "=0^0.5", "=(-8)^3", "=(-8)^(1/7)", "=(-8)^(1/9)",
    "=(-8)^(1/15)", "=(-8)^(1/1001)", "=(-0.001)^(1/3)", "=(-8)^-3", '=1&2=12', '=1=1=TRUE', "=0.1+0.2-0.3<1E-16", "=INT(0.1+0.2-0.3)",
    "=ROUND(0.1+0.2-0.3,20)", "=SUM(0.1+0.2,-0.3)", "=SUM(0.1+0.2-0.3)", "=MAX(0.1+0.2-0.3,0)", "=0.3-0.1-0.2", "=0.1+0.2-0.3-0",
    "=SUM(Z2,-Z3)", "=SUM(Z2,-0.3)", "=Z2-Z3+0", "=0+Z2-Z3", "=10.1-10-0.1", "=100.1-100-0.1", "=1000.1-1000-0.1", "=1E+10+0.1-1E+10-0.1",
    "=1/3-0.333333333333333", "=1-1/3-2/3", "=5.1-5.05-0.05", "=SUM(1.1,-1,-0.1)", "=SUM(5.1,-5.05,-0.05)", "=SUM(1E+10,0.1,-1E+10,-0.1)",
]
for k, f in enumerate(FORMULAS4, 1):
    cell = f'{W("FX")}.Range("AH{k}")'
    T("TFormula2", f"h{k:03d}", *F4_SETUP, f"{cell}.Formula = {q(f)}", f"V: {cell}.Value")
II = [("AJ2", "=F1:F3"), ("AJ9", "=F1:F3"), ("AK3", "=INDEX(F1:G3,0,2)"), ("AL2", "=F1:F3+1"), ("AL9", "=F1:F3+1"), ("AM2", "=SUM(F1:F3*2)"),
      ("AM9", "=SUM(F1:F3*2)"), ("AN2", "={1,2,3}"), ("AN3", "=LEN(G1:G3)"), ("AO2", "=F:F"), ("AO3", '=IF(F1:F3>1,"y","n")'),
      ("AP2", "=SUMPRODUCT(F1:F3,F1:F3)"), ("AP3", "=MAX(F1:F3*2)"), ("AP9", "=MAX(F1:F3*2)"), ("AJ3", "=INDEX(F1:F3,0)"),
      ("AK2", "=F1:G1"), ("AK9", "=F1:G3"), ("AL3", "=-F1:F3"), ("AN9", "=SUM(IF(F1:F3>1,F1:F3,0))"), ("AO9", "=F1:F3=2"),
      ("AP1", '=F1:F3&"x"'), ("AJ1", "=COUNTIF(F1:F3,F1:F3)"), ("AK1", "=VLOOKUP(F1:F3,F1:G3,2,FALSE)"), ("AL1", "=ROUND(F1:F3,0)")]
for k, (cell, f) in enumerate(II, 1):
    T("TFormula2", f"ii{k:02d}", f'{W("FX")}.Range("{cell}").Formula = {q(f)}', f'V: {W("FX")}.Range("{cell}").Value',
      f'S: {W("FX")}.Range("{cell}").Formula')
T("TFormula2", "ii_f2", f'{W("FX")}.Range("AT2").Formula2 = "=F1:F3+1"', f'V: {W("FX")}.Range("AT2").Value', f'V: {W("FX")}.Range("AT4").Value',
  f'S: {W("FX")}.Range("AT2").Formula', f'S: {W("FX")}.Range("AT2").Formula2')

_B4_VALUES = {"t20": 0.545138888888889, "t19": 0.545138888888889, "t45": 0.02, "t46": 1.5, "hlit": 0.5, "mlit": 5,
              "mmss0": 0.02, "sci": 12345.678, "frac": 1.5, "d22": 45296.5}
_B4_ROWS = []
for k in range(max(len(B4_DATES), len(B4_MONEY))):
    a = B4_DATES[k] if k < len(B4_DATES) else None
    b = B4_MONEY[k] if k < len(B4_MONEY) else None
    _B4_ROWS.append([(_B4_VALUES.get(a, 45296), a) if a else None, (1.23456, b) if b else None])
_B4_ROWS[7] = [(d("2024-01-05"), "d14"), _B4_ROWS[7][1]]
SHEETS += [("B4", [10, 14, 10, 14, 4, 9.14], _B4_ROWS), ("FS9", [12], [["K"]] + [[v] for v in FS_DATA])]


# ---------------------------------------------------------------------------------- Currency, pasted formats, typed digits
B5 = W("B5")
CUR5 = [0.125, 0.135, 2.345, -0.125, 1.005, 0.0049, 1234.5, 0.995, 2.675, 0.005, 0.015, -2.345, 1e-4, 12345678.905]
for k, v in enumerate(CUR5, 1):
    T("TMoney", f"cw{k:02d}", f"{B5}.Cells({k}, 1).Value = CCur({v!r})", f"V: {B5}.Cells({k}, 1).Value2", f"S: {B5}.Cells({k}, 1).NumberFormat")
# column B of B5 is formatted ahead: 0.0000, currency with cents, text, date, percent, General with a value
for k in range(1, 7):
    T("TMoney", f"cf{k:02d}", f"{B5}.Cells({k}, 2).Value = CCur(1.23456)", f"V: {B5}.Cells({k}, 2).Value2", f"S: {B5}.Cells({k}, 2).NumberFormat",
      f"S: TypeName({B5}.Cells({k}, 2).Value)")
T("TMoney", "curcopy", f"{B5}.Range(\"D1\").Value = {B5}.Range(\"C1\").Value", f"V: {B5}.Range(\"D1\").Value2", f"S: {B5}.Range(\"D1\").NumberFormat",
  f"arr = {B5}.Range(\"C1:C2\").Value", f"{B5}.Range(\"E1:E2\").Value = arr", f"V: {B5}.Range(\"E1\").Value2", f"V: {B5}.Range(\"E2\").Value2",
  f"S: {B5}.Range(\"E1\").NumberFormat", f"{B5}.Range(\"F1\").Value2 = {B5}.Range(\"C1\").Value", f"V: {B5}.Range(\"F1\").Value2",
  f"S: {B5}.Range(\"F1\").NumberFormat", f"{B5}.Range(\"G1\").Value = {B5}.Range(\"C1\").Value2", f"V: {B5}.Range(\"G1\").Value2",
  f"S: {B5}.Range(\"G1\").NumberFormat", f"{B5}.Range(\"H1\").Value = {B5}.Range(\"C1\").Value * 2", f"V: {B5}.Range(\"H1\").Value2",
  f"{B5}.Range(\"H2\").Value = {B5}.Range(\"C1\").Value * 1.5", f"V: {B5}.Range(\"H2\").Value2", f"S: {B5}.Range(\"H2\").NumberFormat",
  f"{B5}.Range(\"H3\").Value = {B5}.Range(\"C1\").Value / 3", f"V: {B5}.Range(\"H3\").Value2")
T("TMoney", "v2date", f"{B5}.Range(\"I1\").Value2 = DateSerial(2024, 1, 5)", f"S: {B5}.Range(\"I1\").NumberFormat",
  f"S: TypeName({B5}.Range(\"I1\").Value)", f"{B5}.Range(\"I2\").Value2 = \"=1+1\"", f"V: {B5}.Range(\"I2\").Value",
  f"{B5}.Range(\"I3\").Value2 = \"5%\"", f"V: {B5}.Range(\"I3\").Value2", f"S: {B5}.Range(\"I3\").NumberFormat",
  f"{B5}.Range(\"I4\").Formula = DateSerial(2024, 1, 5)", f"S: {B5}.Range(\"I4\").NumberFormat", f"V: {B5}.Range(\"I4\").Value2",
  f"{B5}.Range(\"I5\").Formula = 2.5", f"V: {B5}.Range(\"I5\").Value2", f"{B5}.Range(\"I6\").Formula = True", f"V: {B5}.Range(\"I6\").Value2")
CS2 = W("CS2")
T("TMoney", "paste5", f"{CS2}.Range(\"C4\").Copy {CS2}.Range(\"D4\")", f"S: {CS2}.Range(\"D4\").NumberFormat",
  f"{CS2}.Rows(7).Copy {B5}.Rows(31)", f"S: {B5}.Range(\"A31\").NumberFormat", f"S: {B5}.Range(\"B31\").NumberFormat",
  f"S: {B5}.Range(\"C31\").NumberFormat", f"S: {B5}.Range(\"D31\").NumberFormat", f"{CS2}.Range(\"D2\").Value = 5",
  f"{CS2}.Range(\"D2\").Copy {CS2}.Range(\"A9\")", f"S: {CS2}.Range(\"A9\").NumberFormat", f"V: {CS2}.Range(\"A9\").Value",
  f"{CS2}.Range(\"A10\").Value = \"0012\"", f"{CS2}.Range(\"A10\").Copy {CS2}.Range(\"D10\")", f"S: {CS2}.Range(\"D10\").NumberFormat",
  f"V: {CS2}.Range(\"D10\").Value", f"{CS2}.Range(\"A10:B10\").Copy {CS2}.Range(\"D12\")", f"S: {CS2}.Range(\"E12\").NumberFormat",
  f"{CS2}.Range(\"B14\").Value = 45296", f"S: TypeName({CS2}.Range(\"B14\").Value)", f"{CS2}.Range(\"B14\").Copy {CS2}.Range(\"D14\")",
  f"S: TypeName({CS2}.Range(\"D14\").Value)", f"S: {CS2}.Range(\"D14\").NumberFormat")
T("TMoney", "typed15", f"{B5}.Range(\"K1\").Value = \"2.9999999999999996\"", f"V: {B5}.Range(\"K1\").Value2",
  f"{B5}.Range(\"K2\").Value = \"1234567890123456789\"", f"V: {B5}.Range(\"K2\").Value2", f"{B5}.Range(\"K3\").Value = \"0.1234567890123456789\"",
  f"V: {B5}.Range(\"K3\").Value2", f"{B5}.Range(\"K4\").Value = \"0.30000000000000004\"", f"V: {B5}.Range(\"K4\").Value2 = 0.3",
  f"{B5}.Range(\"K5\").Value = 0.30000000000000004", f"V: {B5}.Range(\"K5\").Value2 = 0.3", f"{B5}.Range(\"K6\").Value = \"9999999999999999\"",
  f"V: {B5}.Range(\"K6\").Value2", f"{B5}.Range(\"K7\").Value = \"1.00000000000000049\"", f"V: {B5}.Range(\"K7\").Value2 = 1",
  "V: Val(\"1234567890123456789\")", "V: CDbl(\"1234567890123456789\")", "V: CDbl(\"2.9999999999999996\") = 3")
T("TMoney", "shown", f"{B5}.Range(\"L1\").Value = True", f"S: {B5}.Range(\"L1\").Text", f"{B5}.Range(\"L2\").Value = CVErr(xlErrNA)",
  f"S: {B5}.Range(\"L2\").Text", f"{B5}.Range(\"L3\").Value = 12345678", f"S: {B5}.Range(\"L3\").Text", f"{B5}.Range(\"L4\").Value = -1234567",
  f"S: {B5}.Range(\"L4\").Text", f"{B5}.Range(\"L5\").Value = 1234.567", f"S: {B5}.Range(\"L5\").Text", f"{B5}.Range(\"L6\").Value = -123.4567",
  f"S: {B5}.Range(\"L6\").Text", f"{B5}.Range(\"L7\").Value = 0.5", f"S: {B5}.Range(\"L7\").Text", f"{B5}.Range(\"L8\").Value = 123456789",
  f"S: {B5}.Range(\"L8\").Text", f"{B5}.Range(\"L9\").Value = 1E+20", f"S: {B5}.Range(\"L9\").Text", f"{B5}.Range(\"M1\").Value = 123456789",
  f"S: {B5}.Range(\"M1\").Text", f"{B5}.Range(\"M2\").Value = 1234.56789012", f"S: {B5}.Range(\"M2\").Text",
  f"{B5}.Range(\"M3\").Value = 123456789012", f"S: {B5}.Range(\"M3\").Text", f"{B5}.Range(\"M4\").Value = 1234567890123456",
  f"S: {B5}.Range(\"M4\").Text", f"{B5}.Range(\"M5\").Value = -12345.678", f"S: {B5}.Range(\"M5\").Text")
FORMULAS5 = ["=COUNT(1,,2)", "=AVERAGE(1,,2)", "=MAX(-1,)", "=SUM(1,,2)", "=COUNTA(1,,2)", "=AND(TRUE,)", "=SUM(IF(TRUE,D2,0),1)",
             "=SUM(INDEX(D1:D5,2),1)", "=COUNT(INDEX(D1:D5,3))", '=SUM(IF(TRUE,"5",0),1)', "=AND(IF(TRUE,D2,0),TRUE)", "=ROUND(2.5-2^-51,0)",
             "=ROUND(2.5-2^-50,0)", "=ROUND(1.005-2^-52,2)", "=INT(3-2^-51)", "=MIN(,5)", "=OR(,FALSE)", "=COUNT(D3)", "=COUNT(TRUE)",
             "=SUM(D3,1)", "=SUM((D2),1)", '=COUNTA(D4,"")', "=AVERAGE(D2:D4)", "=MAX(D2:D2)", "=MIN(D4)", "=SUM(XLOOKUP(1,F1:F3,G1:G3),1)",
             "=INDEX(F1:G3,2,2)&1", "=SUM(1E+308,1E+308)", "=ABS(-1E+308*2)", "=1E+308+1E+308", "=5/0+1", '=IF(TRUE,"a")&1',
             "=AVERAGE(0.1,0.2,-0.3,0)", "=SUM(0.1,0.2,-0.3)/1", "=MAX(0.3,0.1+0.2)=0.3", "=MIN(0.3,0.1+0.2)", "=0.1+0.2+0.3-0.6",
             "=COUNT(0.1+0.2=0.3)", "=(0.1+0.2=0.3)+0", "=IF(0.1+0.2>0.3,1,0)", "=MATCH(0.3,Z2:Z2,0)", '=XLOOKUP(0.3,Z2:Z2,AA1:AA1,"none")',
             "=VLOOKUP(0.3,Z2:AA2,1,FALSE)", "=COUNT(Z2:Z3)", "=INT(Z2*10)", "=ROUND(Z2,17)", "=Z2*3=0.9", "=1-0.9-0.1=0", "=(1-0.9-0.1)=0"]
for k, f in enumerate(FORMULAS5, 1):
    cell = f'{W("FX")}.Range("AV{k}")'
    T("TFormula3", f"j{k:03d}", *F4_SETUP, f"{cell}.Formula = {q(f)}", f"V: {cell}.Value")
II5 = [("G9", "=INDEX(F1:G3,2)"), ("G10", "=F1:G1"), ("F11", "=INDEX(F1:G3,3)"), ("AW2", "=INDEX(F1:G3,0,1)"), ("AW9", "=INDEX(F1:G3,0,1)"),
       ("AX2", "=INDEX(F1:F3,2)"), ("AX3", "=INDEX(F1:G1,2)"), ("AX4", "=INDEX(F1:G3,2,0)"), ("AX5", "=INDEX(F1:G3,0,0)"),
       ("AX6", "=INDEX(F1:G3,4,1)"), ("AX7", "=INDEX(F1:G3,1,3)"), ("AX8", "=INDEX(F1:F3,1,1)"), ("AX9", "=INDEX(F1:G3,1)")]
for k, (cell, f) in enumerate(II5, 1):
    T("TFormula3", f"ix{k:02d}", f'{W("FX")}.Range("{cell}").Formula = {q(f)}', f'V: {W("FX")}.Range("{cell}").Value')

SHEETS += [("B5", [10, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 9.14, 20],
            [[None, (None, "n0000"), (1.23456, "c8")], [None, (None, "c8"), (2.5, "c8")], [None, (None, "text")],
             [None, (None, "date")], [None, (None, "percent")], [None, 7]]),
           ("CS2", [(10, "text"), (10, "date"), (10, "money"), 10], [])]


# ---------------------------------------------------------------------------- a write into a cell that has a number format
# What a write leaves in a cell that already has a number format: each entry (a row) into each format (a column).
B6_FORMATS = ["percent", "p2", "n2", "money", "date", "d14", "n0000", "c8", "text", "sci", "frac", "t20"]
B6_ENTRIES = ['"5"', '"5%"', '"$5"', '"1,234"', '"0.5"', "5", "DateSerial(2024, 1, 5)", "CCur(1.239)", "True", '"1 1/2"', '"1e3"',
              "TimeSerial(13, 5, 0)", '"=1+1"', "0.25"]
B6 = W("B6")
for i, entry_ in enumerate(B6_ENTRIES, 1):
    for part in range(2):
        lines = []
        for j in range(part * 6 + 1, part * 6 + 7):
            lines += [f"{B6}.Cells({i}, {j}).Value = {entry_}", f"V: {B6}.Cells({i}, {j}).Value2", f"S: {B6}.Cells({i}, {j}).NumberFormat"]
        T("TKept", f"m{i:02d}{'ab'[part]}", *lines)
T("TKept", "bigformula", f'E: {B6}.Range("N1").Formula = "=1E+308*10"', f'E: {B6}.Range("N2").Formula = "=1E+307*10"',
  f'V: {B6}.Range("N2").Value', f'E: {B6}.Range("N3").Value = "=9.99999999999999E+307"', f'V: {B6}.Range("N3").Value',
  f'E: {B6}.Range("N4").Formula = "=SUM("', f'E: {B6}.Range("N5").Formula = "=1+"', f'E: {B6}.Range("N6").Formula = "=NOSUCHFN(1)"',
  f'V: {B6}.Range("N6").Value', f'E: {B6}.Range("N7").Formula = "=A1:"', f'{B6}.Range("N8").Value = "1E+308"', f'V: {B6}.Range("N8").Value',
  f'{B6}.Range("N9").Value = "9.9E+307"', f'V: {B6}.Range("N9").Value')

SHEETS.append(("B6", [12] * 14, [[(None, style) for style in B6_FORMATS] for _ in B6_ENTRIES]))


B7_FORMATS = ["d22", "d15", "t18", "n37", "n41", "c44", "t45", "t46", "f13", "c7", "d14", "percent", "t21", "n39", "s48"]
B7_ENTRIES = ["DateSerial(2024, 1, 5) + TimeSerial(13, 5, 0)", "DateSerial(2024, 1, 5)", "TimeSerial(13, 5, 0)", '"5%"', '"$5"',
              '"1 1/2"', '"1e3"', "CCur(1.239)"]
B7 = W("B7")
for i, entry_ in enumerate(B7_ENTRIES, 1):
    T("TKept2", f"n{i:02d}", *[x for j in range(1, len(B7_FORMATS) + 1)
                             for x in (f"{B7}.Cells({i}, {j}).Value = {entry_}", f"S: {B7}.Cells({i}, {j}).NumberFormat")])

SHEETS.append(("B7", [12] * 15, [[(None, style) for style in B7_FORMATS] for _ in B7_ENTRIES]))


# ------------------------------------------------------------------------------------------ one of each, left to check
FX, TXS = W("FX"), W("TX")
T("TChecks", "emptystring", f'{S("BX1")}.Value = "x"', f'{S("BX1")}.Value = ""', f'V: IsEmpty({S("BX1")}.Value)',
  f'N: Len({S("BX1")}.Formula)', f'V: {S("BX1")}.Value')
T("TChecks", "textformula", f'{TXS}.Range("A15").Formula = "=1+1"', f'V: {TXS}.Range("A15").Value', f'S: {TXS}.Range("A15").NumberFormat',
  f'{TXS}.Range("A16").Formula2 = "=1+1"', f'V: {TXS}.Range("A16").Value', f'{TXS}.Range("A17").Value = 5', f'V: {TXS}.Range("A17").Value',
  f'S: {TXS}.Range("A17").Text')
T("TChecks", "spillblank", f'{FX}.Range("BA1").Value = 3', f'{FX}.Range("BA3").Value = 1', f'{FX}.Range("BB1").Formula2 = "=SORT(BA1:BA3)"',
  f'V: {FX}.Range("BB1").Value', f'V: {FX}.Range("BB2").Value', f'V: {FX}.Range("BB3").Value',
  f'{FX}.Range("BC1").Formula2 = "=UNIQUE(BA1:BA3)"', f'V: {FX}.Range("BC1").Value', f'V: {FX}.Range("BC2").Value',
  f'V: {FX}.Range("BC3").Value')
T("TChecks", "wfsum", "Set wf = Application.WorksheetFunction", "V: wf.Sum(0.1, 0.2, -0.3)", "V: wf.Sum(0.1, 0.2, -0.3, 0)",
  'V: wf.Max("5", "7")', "V: wf.Min(True, 3)", "V: wf.Sum(5.1, -5.05, -0.05)")
T("TChecks", "index0", f'{FX}.Range("BD2").Formula = "=INDEX(F1:G3,0)"', f'V: {FX}.Range("BD2").Value',
  f'{FX}.Range("BE2").Formula = "=SUM(INDEX(F1:G3,0,1))"', f'V: {FX}.Range("BE2").Value',
  f'{FX}.Range("BF2").Formula = "=SUM(INDEX(F1:G3,2,0))"', f'V: {FX}.Range("BF2").Value',
  f'{FX}.Range("BG2").Formula = "=COUNTA(INDEX(F1:G3,0,0))"', f'V: {FX}.Range("BG2").Value',
  f'{FX}.Range("BH2").Formula = "=INDEX(F1:G3,1,-1)"', f'V: {FX}.Range("BH2").Value')
T("TChecks", "af_header", f'{W("FH1")}.Range("A1:E1").AutoFilter Field:=2, Criteria1:="North"', f'S: Vis({W("FH1")})',
  f'{W("FH2")}.Rows(1).AutoFilter Field:=2, Criteria1:="North"', f'S: Vis({W("FH2")})',
  f'{W("FH5")}.Range("B1").AutoFilter Field:=2, Criteria1:="North"', f'S: Vis({W("FH5")})')
T("TChecks", "af_extend", f'{W("FH3")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"', f'{W("FH3")}.Range("A14").Value = 200',
  f'{W("FH3")}.Range("B14").Value = "North"', f'{W("FH3")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="South"',
  f'V: {W("FH3")}.Rows(14).Hidden', f'S: Vis({W("FH3")})', f'{W("FH3")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"',
  f'V: {W("FH3")}.Rows(14).Hidden')
T("TChecks", "af_unhide", f'{W("FH4")}.Rows(3).Hidden = True', f'{W("FH4")}.Rows(5).Hidden = True',
  f'{W("FH4")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="south"', f'S: Vis({W("FH4")})', f'{W("FH4")}.ShowAllData',
  f'S: Vis({W("FH4")})', f'{W("FH4")}.AutoFilterMode = False', f'S: Vis({W("FH4")})')
T("TChecks", "filter_mixed", f'{W("FM")}.Range("A1:A8").AutoFilter Field:=1, Criteria1:=">500"', f'S: Vis({W("FM")})',
  f'{W("FM")}.Range("A1:A8").AutoFilter Field:=1, Criteria1:="<600"', f'S: Vis({W("FM")})',
  f'{W("FM")}.Range("A1:A8").AutoFilter Field:=1, Criteria1:="<>600"', f'S: Vis({W("FM")})',
  f'{W("FM")}.Range("A1:A8").AutoFilter Field:=1, Criteria1:=">a"', f'S: Vis({W("FM")})',
  f'{W("FM")}.Range("A1:A8").AutoFilter Field:=1, Criteria1:="700"', f'S: Vis({W("FM")})',
  f'{W("FM")}.Range("A1:A8").AutoFilter Field:=1, Criteria1:="TRUE"', f'S: Vis({W("FM")})')
T("TChecks", "af_new", f'{W("FH6")}.Range("A14").Value = 200', f'{W("FH6")}.Range("B14").Value = "North"',
  f'{W("FH6")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="South"', f'V: {W("FH6")}.Rows(14).Hidden', f'S: Vis({W("FH6")})',
  f'{W("FH7")}.Range("A15").Value = 200', f'{W("FH7")}.Range("B15").Value = "North"',
  f'{W("FH7")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"',
  f'{W("FH7")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="South"', f'V: {W("FH7")}.Rows(15).Hidden',
  f'{W("FH7")}.Range("C14").Value = 1', f'{W("FH7")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="South"',
  f'V: {W("FH7")}.Rows(14).Hidden', f'V: {W("FH7")}.Rows(15).Hidden')
# the last test, as it leaves other sheets selected for a moment
T("TChecks", "group", f'{W("Out")}.Activate', 'Sheets(Array("FH1", "FH2")).Select', "S: ActiveSheet.Name",
  'Sheets(Array("FH2", "FH1")).Select', "S: ActiveSheet.Name", 'Sheets("FH1").Select', 'Sheets("FH3").Select False',
  "S: ActiveSheet.Name", 'Sheets("FH3").Select', 'Sheets(Array("FH1", "FH2")).Select False', "S: ActiveSheet.Name",
  f'{W("Out")}.Select')
SHEETS += [(f"FH{i}", [8, 12, 12, 12, 8], FILTER_ROWS) for i in range(1, 8)]
SHEETS.append(("HC2", [8], [[1], [2], [3]]))
SHEETS.append(("FM", [10], [["K"], [5], ["abc"], [600], ["700"], [True], [None], [400]]))


# ------------------------------------------------------------------------------ group 1: the first lines of a recorded macro
def ws_(sheet):
    return f'Set ws = ThisWorkbook.Worksheets("{sheet}")'


# --- setting NumberFormat
NF, NF2, NF3, NF4, NF5, NF6 = (W(f"NF{i}") for i in ("", 2, 3, 4, 5, 6))
T("TNumFmt", "nf_basic", f'{NF}.Range("A1").Value = 1234.5', f'{NF}.Range("A1").NumberFormat = "0.00"', f'S: {NF}.Range("A1").NumberFormat',
  f'S: {NF}.Range("A1").Text', f'S: TypeName({NF}.Range("A1").Value)', f'{NF}.Range("A2").Value = 1234.5',
  f'{NF}.Range("A2").NumberFormat = "#,##0.00"', f'S: {NF}.Range("A2").Text', f'{NF}.Range("A3").Value = 45296',
  f'{NF}.Range("A3").NumberFormat = "yyyy-mm-dd"', f'S: TypeName({NF}.Range("A3").Value)', f'V: {NF}.Range("A3").Value2',
  f'{NF}.Range("A3").NumberFormat = "0.00"', f'S: TypeName({NF}.Range("A3").Value)', f'{NF}.Range("A4").NumberFormat = "0.0"',
  f'{NF}.Range("A4").Value = 2.25', f'S: {NF}.Range("A4").Text', f'{NF}.Range("A4").Value = "5%"', f'S: {NF}.Range("A4").NumberFormat',
  f'V: {NF}.Range("A4").Value')
T("TNumFmt", "nf_text", f'{NF}.Range("B1").Value = 5', f'{NF}.Range("B1").NumberFormat = "@"', f'S: TypeName({NF}.Range("B1").Value)',
  f'S: {NF}.Range("B1").Text', f'{NF}.Range("B1").Value = {NF}.Range("B1").Value', f'S: TypeName({NF}.Range("B1").Value)',
  f'{NF}.Range("B2").Formula = "=1+1"', f'{NF}.Range("B2").NumberFormat = "@"', f'S: {NF}.Range("B2").Formula', f'V: {NF}.Range("B2").Value',
  f'{NF}.Range("B2").Formula = {NF}.Range("B2").Formula', f'V: {NF}.Range("B2").Value', f'{NF}.Range("B4").NumberFormat = "@"',
  f'{NF}.Range("B4").Value = "007"', f'{NF}.Range("B4").NumberFormat = "General"', f'V: {NF}.Range("B4").Value',
  f'S: {NF}.Range("B4").NumberFormat', f'{NF}.Range("B5").NumberFormat = "@"', f'{NF}.Range("B5").Value = 12', f'V: {NF}.Range("B5").Value')
NF_CODES = ["0.00", "#,##0", "#,##0.00", "0%", "0.00%", "General", "@", "0", "0.0", "#,##0.000", "yyyy-mm-dd", "dd/mm/yyyy",
            "mm/dd/yyyy", "dd-mmm-yy", "mmm-yy", "d-mmm-yyyy", "mmmm yyyy", "hh:mm", "h:mm:ss", "[h]:mm", "dd/mm/yyyy hh:mm",
            "#,##0_);(#,##0)", "#,##0.00_);[Red](#,##0.00)", "0.00;[Red]-0.00", '0.00;-0.00;"-"', "#,##0;-#,##0;-", "$#,##0.00",
            "\\$#,##0.00", '"$"#,##0.00', "[$$-409]#,##0.00", "[$€-407] #,##0.00", "£#,##0.00",
            '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', "#,##0,", '#,##0,,"M"', "0.00E+00", "# ?/?", "0.00 kg", '0.00" kg"',
            "0.0x", "general", "GENERAL", "MM/DD/YYYY", "DD-MMM-YY", "[red]0.00", "[RED]0.00", "0.00e+00", "h:mm AM/PM", "h:mm am/pm",
            "[$-409]mmmm d, yyyy;@", "[$-F800]dddd, mmmm dd, yyyy", "m/d/yyyy", "m/d/yy", "d/m/yyyy", "yyyy", "mmm", "0.00.00", "[Red",
            "0;0;0;0;0", '"abc', "", " ", "0.00 ", "Text", "abc", "#", "?", "0 0", "00000", "000-00-0000", '@" text"', "0.00;;", ";;;",
            "[Blue]0;[Red]-0", "[>1000]#,##0;0", '[<0]"neg";"pos"', '#,##0.00 "USD"', "#,##0.00 USD", "0.0 %", "0.0%;-0.0%",
            "#,##0.0_);(#,##0.0)", "#,##0.00;(#,##0.00)", "0.00x", "Standard"]
for k, code in enumerate(NF_CODES, 1):
    cell = f"{W('NFC')}.Cells({(k - 1) % 40 + 1}, {(k - 1) // 40 + 1})"
    T("TNumFmt", f"code{k:02d}", f"E: {cell}.NumberFormat = {q(code)}", f"S: {cell}.NumberFormat")
T("TNumFmt", "nf_mixed", f'{NF}.Range("C1").NumberFormat = "0.00"', f'{NF}.Range("C2").NumberFormat = "0%"', f'V: {NF}.Range("C1:C2").NumberFormat',
  f'{NF}.Range("C3:C4").NumberFormat = "0.0"', f'V: {NF}.Range("C3:C4").NumberFormat', f'V: {NF}.Range("C5:C6").NumberFormat',
  f'V: {NF}.Range("C4:C5").NumberFormat', f'V: {NF}.Range("C3:D4").NumberFormat', f'{NF}.Range("C7").Value = 1',
  f'{NF}.Range("C7:C8").NumberFormat = "0.000"', f'S: {NF}.Range("C8").NumberFormat', f'S: {NF}.Range("C7").Text')
T("TNumFmt", "nf_rowscols", f'{NF2}.Rows(3).NumberFormat = "0%"', f'{NF2}.Columns("C").NumberFormat = "0.00"', f'S: {NF2}.Range("C1").NumberFormat',
  f'S: {NF2}.Range("C3").NumberFormat', f'S: {NF2}.Range("A3").NumberFormat', f'S: {NF2}.Range("C1048576").NumberFormat',
  f'V: {NF2}.Columns("C").NumberFormat', f'V: {NF2}.Rows(3).NumberFormat', f'{NF2}.Rows(5).NumberFormat = "0.000"',
  f'S: {NF2}.Range("C5").NumberFormat', f'V: {NF2}.Columns("C").NumberFormat', f'{NF2}.Range("C7").Value = 1.5', f'S: {NF2}.Range("C7").Text',
  f'{NF2}.Range("C7").ClearContents', f'S: {NF2}.Range("C7").NumberFormat', f'{NF2}.Range("C7").Clear', f'S: {NF2}.Range("C7").NumberFormat',
  f'{NF2}.Columns("C").Clear', f'S: {NF2}.Range("C9").NumberFormat', f'S: {NF2}.Range("C3").NumberFormat', f'S: {NF2}.Range("C5").NumberFormat')
T("TNumFmt", "nf_used", f'S: {NF3}.UsedRange.Address', f'{NF3}.Columns("D").NumberFormat = "0.00"', f'S: {NF3}.UsedRange.Address',
  f'{NF3}.Rows(10).NumberFormat = "0%"', f'S: {NF3}.UsedRange.Address', f'{NF3}.Range("F20").NumberFormat = "0.0"', f'S: {NF3}.UsedRange.Address',
  f'{NF3}.Range("B2").Value = 1', f'S: {NF3}.UsedRange.Address', f'S: {NF3}.Range("D10").NumberFormat', f'S: {NF3}.Cells(10, 4).End(xlUp).Address')
T("TNumFmt", "nf_cells", f'{NF4}.Range("B2").Value = 5', f'{NF4}.Cells.NumberFormat = "@"', f'S: {NF4}.Range("A1").NumberFormat',
  f'S: {NF4}.Range("XFD1048576").NumberFormat', f'V: {NF4}.Range("B2").Value', f'{NF4}.Range("Z100").Value = "007"', f'V: {NF4}.Range("Z100").Value',
  f'{NF4}.Range("Z101").Value = 5', f'V: {NF4}.Range("Z101").Value', f'V: {NF4}.Cells.NumberFormat', f'{NF4}.Cells.NumberFormat = "General"',
  f'S: {NF4}.Range("Z100").NumberFormat', f'V: {NF4}.Range("Z100").Value', f'V: {NF4}.Cells.NumberFormat', f'S: {NF4}.UsedRange.Address')
T("TNumFmt", "nf_tall", f'{NF5}.Range("D2:D1048576").NumberFormat = "0.0"', f'S: {NF5}.Range("D1").NumberFormat', f'S: {NF5}.Range("D2").NumberFormat',
  f'S: {NF5}.Range("D999999").NumberFormat', f'V: {NF5}.Columns("D").NumberFormat',
  f'{NF5}.Range({NF5}.Cells(3, 6), {NF5}.Cells(3, 16384)).NumberFormat = "0%"', f'S: {NF5}.Range("E3").NumberFormat',
  f'S: {NF5}.Range("XFD3").NumberFormat', f'S: {NF5}.Range("F3").NumberFormat', f'V: {NF5}.Rows(3).NumberFormat', f'S: {NF5}.Range("D3").NumberFormat',
  f'{NF5}.Range("A5:C1048576").NumberFormat = "0.000"', f'S: {NF5}.Range("B4").NumberFormat', f'S: {NF5}.Range("B6").NumberFormat',
  f'S: {NF5}.UsedRange.Address')
T("TNumFmt", "nf_filtered", flt("F43"), f'{W("F43")}.Range("E2:E13").NumberFormat = "0.0"', f'{W("F43")}.Columns("F").NumberFormat = "0.00"',
  f'{W("F43")}.Range("G1:G13").Value = 1', f'{W("F43")}.ShowAllData', f'S: NFJoin({W("F43")}, 5, 13)', f'S: NFJoin({W("F43")}, 6, 13)',
  f'S: ColJoin({W("F43")}, 7, 13)')
T("TNumFmt", "nf_date", f'{NF6}.Range("A1").Value = 45296.5', f'{NF6}.Range("A1").NumberFormat = "dd/mm/yyyy hh:mm"', f'S: TypeName({NF6}.Range("A1").Value)',
  f'{NF6}.Range("A1").NumberFormat = "hh:mm"', f'S: TypeName({NF6}.Range("A1").Value)', f'{NF6}.Range("A1").NumberFormat = "mmm"',
  f'S: TypeName({NF6}.Range("A1").Value)', f'{NF6}.Range("A1").NumberFormat = "General"', f'S: TypeName({NF6}.Range("A1").Value)',
  f'{NF6}.Range("A1").NumberFormat = "[$-409]mmmm d, yyyy;@"', f'S: TypeName({NF6}.Range("A1").Value)', f'{NF6}.Range("A2").Formula = "=A1+1"',
  f'{NF6}.Range("A2").NumberFormat = "yyyy-mm-dd"', f'S: TypeName({NF6}.Range("A2").Value)', f'{NF6}.Range("A3").NumberFormat = "dd/mm/yyyy"',
  f'{NF6}.Range("A3").Value = 5', f'S: {NF6}.Range("A3").NumberFormat', f'S: TypeName({NF6}.Range("A3").Value)',
  f'{NF6}.Range("A4").NumberFormat = "0.00"', f'{NF6}.Range("A4").Value = DateSerial(2024, 1, 5)', f'S: {NF6}.Range("A4").NumberFormat',
  f'S: TypeName({NF6}.Range("A4").Value)')
T("TNumFmt", "nf_args", f'E: {NF6}.Range("C1").NumberFormat = 0', f'S: {NF6}.Range("C1").NumberFormat', f'E: {NF6}.Range("C2").NumberFormat = Null',
  f'S: {NF6}.Range("C2").NumberFormat', f'E: {NF6}.Range("C3").NumberFormat = Empty', f'S: {NF6}.Range("C3").NumberFormat',
  f'E: {NF6}.Range("C4").NumberFormat = True', f'S: {NF6}.Range("C4").NumberFormat', f'E: {NF6}.Range("C5").NumberFormat = 0.5',
  f'S: {NF6}.Range("C5").NumberFormat')
T("TNumFmt", "nf_array", f'E: {NF6}.Range("C6:C7").NumberFormat = Array("0.00", "0%")', f'S: {NF6}.Range("C6").NumberFormat')


# --- sheets hidden and shown
T("TSheets", "vis_values", ws_("V1"), "ws.Visible = False", "V: ws.Visible", "ws.Visible = xlSheetVeryHidden", "V: ws.Visible", "ws.Visible = True",
  "V: ws.Visible", "ws.Visible = 0", "V: ws.Visible", "E: ws.Visible = 1", "V: ws.Visible", "E: ws.Visible = 5", "V: ws.Visible",
  'E: ws.Visible = "False"', "V: ws.Visible", "E: ws.Visible = -1", "V: ws.Visible", "ws.Visible = xlSheetVisible")
T("TSheets", "vis_use", ws_("V2"), "ws.Visible = False", 'ws.Range("A1").Value = 7', 'N: ws.Range("A1").Value', "E: ws.Activate", "E: ws.Select",
  'E: ws.Range("A1").Select', "S: ActiveSheet.Name", "V: ws.Index", "S: Sheets(ws.Index).Name", "ws.Visible = True")
T("TSheets", "vis_active", 'Sheets("V4").Activate', 'Sheets("V4").Visible = False', "S: ActiveSheet.Name", 'Sheets("V4").Visible = True',
  'Sheets("V5").Visible = False', 'Sheets("V4").Activate', 'Sheets("V4").Visible = False', "S: ActiveSheet.Name", 'Sheets("V4").Visible = True',
  'Sheets("V5").Visible = True', 'Sheets("V6").Activate', 'Sheets("V6").Visible = False', "S: ActiveSheet.Name", 'Sheets("V6").Visible = True',
  f'{W("Out")}.Activate', "S: ActiveSheet.Name")
T("TSheets", "vis_group", 'Sheets(Array("V3", "V4")).Select', 'Sheets("V3").Visible = False', "S: ActiveSheet.Name", 'Sheets("V3").Visible = True',
  f'{W("Out")}.Select', "S: ActiveSheet.Name")


# --- protection
def legacy_hash(password):
    """The password hash of a sheet protected the old way: 16 bits."""
    h = 0
    for i, ch in enumerate(password, 1):
        v = ord(ch) << i
        h ^= (v & 0x7FFF) | (v >> 15)
    return f"{h ^ len(password) ^ 0xCE4B:04X}"


def sha512_hash(password, salt, spin):
    h = hashlib.sha512(salt + password.encode("utf-16-le")).digest()
    for i in range(spin):
        h = hashlib.sha512(h + i.to_bytes(4, "little")).digest()
    return base64.b64encode(h).decode()


_SALT = b"macropress-probe"
PROTECTED = {
    "PRL": f'<sheetProtection password="{legacy_hash("secret")}" sheet="1" objects="1" scenarios="1"/>',
    "PRS": f'<sheetProtection algorithmName="SHA-512" hashValue="{sha512_hash("secret", _SALT, 100000)}" '
           f'saltValue="{base64.b64encode(_SALT).decode()}" spinCount="100000" sheet="1" objects="1" scenarios="1"/>',
    "PRO": '<sheetProtection sheet="1" objects="1" scenarios="1" formatCells="0"/>',
    "PRO2": '<sheetProtection sheet="1" objects="1" scenarios="1" formatCells="0"/>',
}
PR_ROWS = [[1, (2, "unlocked"), 3, 4], [5], [6], [7], [8]]
T("TProtect", "pr_basic", ws_("PR1"), 'ws.Protect "pw"', "V: ws.ProtectContents", 'E: ws.Range("A1").Value = 5', 'E: ws.Range("B1").Value = 5',
  'V: ws.Range("B1").Value', 'V: ws.Range("A1").Value', 'E: ws.Range("A1:B1").Value = 7', 'V: ws.Range("B1").Value', 'E: ws.Range("A1").ClearContents',
  'E: ws.Range("B1").ClearContents', 'E: ws.Range("A1").NumberFormat = "0.00"', 'E: ws.Range("B1").NumberFormat = "0.00"', 'E: ws.Unprotect "wrong"',
  'E: ws.Unprotect "pw"', "V: ws.ProtectContents")
T("TProtect", "pr_ops", ws_("PR2"), 'ws.Protect "pw"', 'E: ws.Range("A1").Locked = False', 'E: ws.Range("A1").Formula = "=1+1"',
  'E: ws.Range("C1").Copy ws.Range("A2")', 'E: ws.Range("C1").Copy ws.Range("B1")', 'V: ws.Range("B1").Value', "E: ws.Rows(3).Hidden = True",
  'E: ws.Range("A2:A5").Sort Key1:=ws.Range("A2"), Order1:=xlDescending, Header:=xlNo', "S: ColJoin(ws, 1, 5)", 'E: ws.Range("A1:D5").AutoFilter',
  'E: ws.Name = "PR2x"', "S: ws.Name", 'ws.Name = "PR2"', "E: ws.Calculate", 'V: ws.Range("A1").Locked', 'V: ws.Range("B1").Locked',
  'V: ws.Range("A1:B1").Locked', 'ws.Unprotect "pw"')
T("TProtect", "pr_uionly", ws_("PR3"), 'ws.Protect "pw", UserInterfaceOnly:=True', 'E: ws.Range("A1").Value = 5', 'E: ws.Range("A1").NumberFormat = "0.00"',
  "E: ws.Rows(3).Hidden = True", "V: ws.Rows(3).Hidden", 'E: ws.Range("A2:A5").Sort Key1:=ws.Range("A2"), Order1:=xlDescending, Header:=xlNo',
  "S: ColJoin(ws, 1, 5)", 'E: ws.Range("A1").Locked = False', "V: ws.ProtectContents", "V: ws.ProtectionMode",
  'E: ws.Range("A1:D5").AutoFilter Field:=1, Criteria1:="5"', "V: ws.AutoFilterMode", "ws.AutoFilterMode = False", "ws.Rows(3).Hidden = False",
  'ws.Unprotect "pw"', "V: ws.ProtectionMode", "V: ws.ProtectContents")
T("TProtect", "pr_allow", ws_("PR4"), 'ws.Protect "pw", AllowFormattingCells:=True', 'E: ws.Range("A1").NumberFormat = "0.00"',
  'S: ws.Range("A1").NumberFormat', 'E: ws.Range("A1").Value = 9', "V: ws.Protection.AllowFormattingCells", "E: ws.Rows(3).Hidden = True",
  'ws.Unprotect "pw"', 'ws.Protect "pw", AllowFormattingRows:=True, AllowFormattingColumns:=True', "E: ws.Rows(3).Hidden = True",
  "E: ws.Columns(5).Hidden = True", "V: ws.Protection.AllowFormattingCells", 'E: ws.Range("A1").NumberFormat = "0%"', 'ws.Unprotect "pw"',
  "ws.Rows(3).Hidden = False", "ws.Columns(5).Hidden = False")
T("TProtect", "pr_filter", ws_("PR5"), 'ws.Range("A1:E13").AutoFilter', 'ws.Protect "pw", AllowFiltering:=True',
  'E: ws.Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"', "S: Vis(ws)", "E: ws.ShowAllData", "S: Vis(ws)", 'E: ws.Range("A1:E13").AutoFilter',
  "V: ws.AutoFilterMode", 'ws.Unprotect "pw"', 'ws.Protect "pw"', 'E: ws.Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"', "S: Vis(ws)",
  'ws.Unprotect "pw"', "ws.AutoFilterMode = False")
T("TProtect", "pr_twice", ws_("PR6"), 'ws.Protect "pw"', 'E: ws.Protect "other"', 'E: ws.Unprotect "pw"', "V: ws.ProtectContents",
  'E: ws.Unprotect "other"', "V: ws.ProtectContents", "ws.Protect", "E: ws.Unprotect", "V: ws.ProtectContents", 'ws.Protect ""',
  'E: ws.Unprotect ""', "V: ws.ProtectContents", 'ws.Protect "pw"', 'E: ws.Protect "pw", AllowFormattingCells:=True',
  "V: ws.Protection.AllowFormattingCells", 'E: ws.Range("A1").NumberFormat = "0.00"', 'E: ws.Unprotect "pw"', "V: ws.ProtectContents",
  'E: ws.Unprotect "pw"')
for sheet in ("PRL", "PRS"):
    T("TProtect", f"pr_file_{sheet.lower()}", ws_(sheet), "V: ws.ProtectContents", 'E: ws.Range("A1").Value = 1', 'E: ws.Range("B1").Value = 1',
      'V: ws.Range("B1").Locked', 'E: ws.Unprotect "wrong"', "V: ws.ProtectContents", 'E: ws.Unprotect "secret"', "V: ws.ProtectContents",
      'E: ws.Range("A1").Value = 1', 'E: ws.Protect "secret"', "V: ws.ProtectContents", 'E: ws.Unprotect "secret"')
T("TProtect", "pr_file_options", ws_("PRO"), "V: ws.ProtectContents", "V: ws.Protection.AllowFormattingCells", 'E: ws.Range("A1").NumberFormat = "0.00"',
  'E: ws.Range("A1").Value = 1', "V: ws.ProtectDrawingObjects", "E: ws.Unprotect", "V: ws.ProtectContents", 'E: ws.Range("A1").Value = 1')
T("TProtect", "pr_locked", ws_("PR7"), 'V: ws.Range("A1").Locked', 'V: ws.Range("B1").Locked', 'V: ws.Range("A1:B1").Locked',
  'ws.Range("C1").Locked = False', 'V: ws.Range("C1").Locked', 'ws.Columns("F").Locked = False', 'V: ws.Range("F7").Locked',
  'V: ws.Columns("F").Locked', 'ws.Range("C1").Clear', 'V: ws.Range("C1").Locked', 'ws.Range("F7").Value = 1', 'ws.Range("F7").ClearContents',
  'V: ws.Range("F7").Locked', 'ws.Range("B1").Copy ws.Range("G1")', 'V: ws.Range("G1").Locked', 'ws.Range("B1").Copy',
  'ws.Range("G2").PasteSpecial xlPasteValues', 'V: ws.Range("G2").Locked', "Application.CutCopyMode = False", 'ws.Range("A1").Copy ws.Range("F8")',
  'V: ws.Range("F8").Locked', 'ws.Protect "pw"', 'E: ws.Range("F7").Value = 3', 'E: ws.Range("G1").Value = 3', 'E: ws.Range("F9").Value = 3',
  'ws.Unprotect "pw"')
T("TProtect", "pr_book", ws_("PB"), 'ThisWorkbook.Protect "pw", True', "V: ThisWorkbook.ProtectStructure", 'E: ws.Name = "PBx"', "E: ws.Visible = False",
  "V: ws.Visible", 'E: ws.Range("A1").Value = 1', 'E: ws.Protect "x"', "V: ws.ProtectContents", 'ws.Unprotect "x"', 'E: ThisWorkbook.Unprotect "wrong"',
  "V: ThisWorkbook.ProtectStructure", 'E: ThisWorkbook.Unprotect "pw"', "V: ThisWorkbook.ProtectStructure", 'E: ws.Name = "PBx"', "S: ws.Name",
  'ws.Name = "PB"', "ws.Visible = True")


# --- FormulaR1C1
RC, RCE = W("RC"), W("RCE")
T("TR1C1", "rc_read", f'{RC}.Range("D5").Formula = "=A1+B$2+$A1+$C$3"', f'S: {RC}.Range("D5").FormulaR1C1',
  f'{RC}.Range("D6").Formula = "=SUM(A1:B2)+SUM(A:A)+SUM($A:$B)+SUM(1:1)+SUM($2:$3)"', f'S: {RC}.Range("D6").FormulaR1C1',
  f'{RC}.Range("D7").Formula = "=RCData!A1+\'My R1C1\'!$B$2"', f'S: {RC}.Range("D7").FormulaR1C1',
  f'{RC}.Range("D8").Formula = "=ROUND(D5,2)&""RC[1]"""', f'S: {RC}.Range("D8").FormulaR1C1', f'{RC}.Range("D9").Value = 5',
  f'S: {RC}.Range("D9").FormulaR1C1', f'S: {RC}.Range("D10").FormulaR1C1', f'{RC}.Range("D11").Formula = "=SUM(D5:D5)"',
  f'S: {RC}.Range("D11").FormulaR1C1', f'{RC}.Range("D12").Formula = "=D11"', f'S: {RC}.Range("D12").FormulaR1C1', f'{RC}.Range("D13").Value = "abc"',
  f'S: {RC}.Range("D13").FormulaR1C1', f'{RC}.Range("D14").Value = True', f'S: {RC}.Range("D14").FormulaR1C1', f'S: {RC}.Range("D5").Formula2R1C1')
T("TR1C1", "rc_write", f'{RC}.Range("F5").FormulaR1C1 = "=R[-1]C[-1]+R1C1+R[-4]C1+R2C[-2]"', f'S: {RC}.Range("F5").Formula',
  f'{RC}.Range("F6").FormulaR1C1 = "=SUM(R1C1:R[-1]C[-1])"', f'S: {RC}.Range("F6").Formula', f'{RC}.Range("F7").FormulaR1C1 = "=SUM(C[-5])+SUM(R[-6])"',
  f'S: {RC}.Range("F7").Formula', f'{RC}.Range("F8").FormulaR1C1 = "=SUM(C1:C2)+SUM(R1:R2)"', f'S: {RC}.Range("F8").Formula',
  f'{RC}.Range("F9").FormulaR1C1 = "=RCData!RC[-5]+\'My R1C1\'!R1C1"', f'S: {RC}.Range("F9").Formula',
  f'{RC}.Range("F10").FormulaR1C1 = "=ROUND(R[-5]C,2)&""R1C1"""', f'S: {RC}.Range("F10").Formula', f'{RC}.Range("F11").FormulaR1C1 = "=r[-1]c+1"',
  f'S: {RC}.Range("F11").Formula', f'{RC}.Range("F12").FormulaR1C1 = "=COUNT(R[-11]C[-5]:R[-1]C[-5])"', f'S: {RC}.Range("F12").Formula',
  f'V: {RC}.Range("F12").Value', f'V: {RC}.Range("F5").Value', f'S: {RC}.Range("F12").FormulaR1C1')
T("TR1C1", "rc_fill", f'{RC}.Range("H2:H4").FormulaR1C1 = "=RC[-7]*2"', f'S: {RC}.Range("H4").Formula', f'V: {RC}.Range("H4").Value',
  f'{RC}.Range("I2:J3").FormulaR1C1 = "=R1C[-7]+R[-1]C1"', f'S: {RC}.Range("J3").Formula', f'S: {RC}.Range("I2").Formula',
  f'{RC}.Range("K2:K3").Formula2R1C1 = "=R[-1]C[-10]"', f'S: {RC}.Range("K3").Formula', f'V: {RC}.Range("K3").Value')
T("TR1C1", "rc_wrap", f'E: {RCE}.Range("A1").FormulaR1C1 = "=R[-1]C"', f'S: {RCE}.Range("A1").Formula', f'E: {RCE}.Range("A2").FormulaR1C1 = "=RC[-1]"',
  f'S: {RCE}.Range("A2").Formula', f'E: {RCE}.Range("B3").FormulaR1C1 = "=R[1048575]C"', f'S: {RCE}.Range("B3").Formula',
  f'E: {RCE}.Range("B4").FormulaR1C1 = "=R[-5]C[-3]"', f'S: {RCE}.Range("B4").Formula', f'{RCE}.Range("C5").Formula = "=C1048576"',
  f'S: {RCE}.Range("C5").FormulaR1C1', f'{RCE}.Range("C6").Formula = "=XFD6"', f'S: {RCE}.Range("C6").FormulaR1C1')
T("TR1C1", "rc_bad", f'E: {RCE}.Range("D1").FormulaR1C1 = "=R0C1"', f'S: {RCE}.Range("D1").Formula', f'E: {RCE}.Range("D2").FormulaR1C1 = "=R1048577C1"',
  f'S: {RCE}.Range("D2").Formula', f'E: {RCE}.Range("D4").Formula = "=R1C1"',
  f'S: {RCE}.Range("D4").Formula', f'V: {RCE}.Range("D4").Value', f'E: {RCE}.Range("D5").Formula = "=R[-1]C"', f'S: {RCE}.Range("D5").Formula',
  f'E: {RCE}.Range("D6").FormulaR1C1 = "=R1C16385"', f'S: {RCE}.Range("D6").Formula', f'E: {RCE}.Range("D7").FormulaR1C1 = "=SUM(R1C1:R2)"',
  f'S: {RCE}.Range("D7").Formula')
T("TR1C1", "rc_a1", f'E: {RCE}.Range("D3").FormulaR1C1 = "=A1+1"', f'S: {RCE}.Range("D3").Formula')
T("TR1C1", "rc_text", f'{TXS}.Range("A18").FormulaR1C1 = "=R1C1"', f'V: {TXS}.Range("A18").Value', f'S: {TXS}.Range("A18").FormulaR1C1',
  f'{RC}.Range("L1").FormulaR1C1 = 5', f'V: {RC}.Range("L1").Value', f'{RC}.Range("L2").FormulaR1C1 = "abc"', f'V: {RC}.Range("L2").Value',
  f'{RC}.Range("L3").FormulaR1C1 = "5%"', f'V: {RC}.Range("L3").Value', f'S: {RC}.Range("L3").NumberFormat', f'{RC}.Range("L4").FormulaR1C1 = ""',
  f'V: {RC}.Range("L4").Value')
T("TR1C1", "rc_words", f'{RC}.Range("N5").FormulaR1C1 = "=ROUND(RC[-13],0)+COUNT(R1C1:R2C2)"', f'S: {RC}.Range("N5").Formula', f'V: {RC}.Range("N5").Value',
  f'{RC}.Range("N6").Formula = "=ROUND(A6,0)+COUNTA(A1:B2)"', f'S: {RC}.Range("N6").FormulaR1C1', f'{RC}.Range("N7").Formula = "=TRUE"',
  f'S: {RC}.Range("N7").FormulaR1C1', f'{RC}.Range("N8").FormulaR1C1 = "=IF(TRUE,R1C1,R2C2)"', f'S: {RC}.Range("N8").Formula',
  f'{RC}.Range("N9").FormulaR1C1 = "=RCData!R1C1:R2C2"', f'S: {RC}.Range("N9").Formula')


# --- filling
FL1, FL2, FL3, PL, PL2 = W("FL1"), W("FL2"), W("FL3"), W("PL"), W("PL2")
T("TFill", "fill_down", f'{FL1}.Range("A1").Value = 5', f'{FL1}.Range("B1").Formula = "=A1*2"', f'{FL1}.Range("C1").Value = "x"',
  f'{FL1}.Range("A1").NumberFormat = "0.00"', f'{FL1}.Range("A3").NumberFormat = "0%"', f'{FL1}.Range("C3").Value = "old"', f'{FL1}.Range("A1:C4").FillDown',
  f'S: ColJoin({FL1}, 1, 5)', f'S: FJoin({FL1}, 2, 5)', f'V: {FL1}.Range("B4").Value', f'S: ColJoin({FL1}, 3, 5)', f'S: NFJoin({FL1}, 1, 5)',
  f'S: {FL1}.Range("A4").Text')
T("TFill", "fill_one", f'{FL2}.Range("A1").Value = 1', f'{FL2}.Range("A2").Value = 2', f'{FL2}.Range("A2").FillDown', f'V: {FL2}.Range("A2").Value',
  f'{FL2}.Range("B2").Formula = "=A2+1"', f'{FL2}.Range("B3").FillDown', f'S: {FL2}.Range("B3").Formula', f'E: {FL2}.Range("C1").FillDown',
  f'V: {FL2}.Range("C1").Value', f'{FL2}.Range("D1").Value = 4', f'E: {FL2}.Range("D1").FillDown', f'V: {FL2}.Range("D1").Value',
  f'{FL2}.Range("E3").Value = 6', f'{FL2}.Range("F3").FillRight', f'V: {FL2}.Range("F3").Value', f'{FL2}.Range("A5").Value = 8',
  f'E: {FL2}.Range("A5").FillRight', f'V: {FL2}.Range("A5").Value')
T("TFill", "fill_dirs", f'{FL3}.Range("A1").Value = 3', f'{FL3}.Range("A2").Formula = "=A1+1"', f'{FL3}.Range("A1:D2").FillRight', f'S: {FL3}.Range("D2").Formula',
  f'V: {FL3}.Range("D1").Value', f'{FL3}.Range("F5").Formula = "=F6*2"', f'{FL3}.Range("F6").Value = 4', f'{FL3}.Range("F2:F5").FillUp', f'S: FJoin({FL3}, 6, 6)',
  f'V: {FL3}.Range("F2").Value', f'{FL3}.Range("K8").Value = 9', f'{FL3}.Range("H8:K8").FillLeft', f'S: RowJoin({FL3}, 8, 12)')
T("TFill", "fill_filtered", flt("F44"), f'{W("F44")}.Range("E2:E13").FillDown', f'{W("F44")}.ShowAllData', f'S: ColJoin({W("F44")}, 5, 13)')
T("TFill", "paste_tile", f'{PL}.Range("A1").Value = 1', f'{PL}.Range("A1").Copy {PL}.Range("C1:D3")', f'S: ColJoin({PL}, 3, 4)', f'S: ColJoin({PL}, 4, 4)',
  f'{PL}.Range("A2").Formula = "=A1+1"', f'{PL}.Range("A2").Copy {PL}.Range("F2:F4")', f'S: FJoin({PL}, 6, 5)', f'{PL}.Range("H1").Value = "a"',
  f'{PL}.Range("H2").Value = "b"', f'E: {PL}.Range("H1:H2").Copy {PL}.Range("J1:J4")', f'S: ColJoin({PL}, 10, 5)',
  f'E: {PL}.Range("H1:H2").Copy {PL}.Range("K1:K3")', f'S: ColJoin({PL}, 11, 4)', f'E: {PL}.Range("H1:H2").Copy {PL}.Range("L1:N1")',
  f'S: ColJoin({PL}, 12, 3) & ColJoin({PL}, 13, 3)', f'E: {PL}.Range("H1:H2").Copy {PL}.Range("P1:Q4")', f'S: ColJoin({PL}, 17, 5)')
T("TFill", "paste_tile2", f'{PL2}.Range("A1").Value = 1', f'{PL2}.Range("B1").Value = 2', f'{PL2}.Range("A2").Value = 3', f'{PL2}.Range("B2").Value = 4',
  f'E: {PL2}.Range("A1:B2").Copy {PL2}.Range("D1:G3")', f'S: RowJoin({PL2}, 1, 8)', f'S: RowJoin({PL2}, 3, 8)', f'{PL2}.Range("A1:B2").Copy',
  f'E: {PL2}.Range("D6:G9").PasteSpecial xlPasteValues', f'S: RowJoin({PL2}, 9, 8)', f'E: {PL2}.Range("A12:C12").PasteSpecial xlPasteValues',
  f'S: RowJoin({PL2}, 12, 4)', f'S: RowJoin({PL2}, 13, 4)', "Application.CutCopyMode = False", f'{PL2}.Range("A1").Copy', f'{PL2}.Range("Z1").Value = 5',
  "V: Application.CutCopyMode", f'E: {PL2}.Range("A20").PasteSpecial xlPasteValues', f'V: {PL2}.Range("A20").Value', "Application.CutCopyMode = False")
AF1, AF2, AF3 = W("AF1"), W("AF2"), W("AF3")
T("TFill", "af_copy", f'{AF1}.Range("A1").Value = 5', f'{AF1}.Range("A1").NumberFormat = "0.00"', f'{AF1}.Range("A1").AutoFill Destination:={AF1}.Range("A1:A4")',
  f'S: ColJoin({AF1}, 1, 5)', f'S: NFJoin({AF1}, 1, 4)', f'{AF1}.Range("B1").Formula = "=A1*10"', f'{AF1}.Range("B1").AutoFill {AF1}.Range("B1:B4")',
  f'S: FJoin({AF1}, 2, 5)', f'{AF1}.Range("C1").Value = "x"', f'{AF1}.Range("C1").AutoFill {AF1}.Range("C1:C3")', f'S: ColJoin({AF1}, 3, 4)',
  f'{AF1}.Range("D1").Value = True', f'{AF1}.Range("D1").AutoFill {AF1}.Range("D1:D3")', f'S: ColJoin({AF1}, 4, 3)',
  f'{AF1}.Range("E1").Value = CVErr(xlErrNA)', f'{AF1}.Range("E1").AutoFill {AF1}.Range("E1:E3")', f'S: ColJoin({AF1}, 5, 3)',
  f'{AF1}.Range("G3").Value = 2', f'{AF1}.Range("G1").AutoFill {AF1}.Range("G1:G3")', f'S: ColJoin({AF1}, 7, 3)', f'V: {AF1}.Range("A1").AutoFill({AF1}.Range("A1:A2"))')
T("TFill", "af_more", f'{AF2}.Range("A1").Value = 1', f'{AF2}.Range("A2").Value = 10', f'{AF2}.Range("B1").Formula = "=A1+1"', f'{AF2}.Range("B2").Formula = "=A2*2"',
  f'{AF2}.Range("B1:B2").AutoFill {AF2}.Range("B1:B6")', f'S: FJoin({AF2}, 2, 6)', f'{AF2}.Range("D6").Formula = "=D7+1"', f'{AF2}.Range("D7").Value = 1',
  f'{AF2}.Range("D6").AutoFill {AF2}.Range("D3:D6")', f'S: FJoin({AF2}, 4, 7)', f'{AF2}.Range("H2").Formula = "=I2*2"', f'{AF2}.Range("H2").AutoFill {AF2}.Range("F2:H2")',
  f'S: {AF2}.Range("F2").Formula', f'{AF2}.Range("A10").Formula = "=B10"', f'{AF2}.Range("B10").Value = 3', f'{AF2}.Range("A10:B10").AutoFill {AF2}.Range("A10:B12")',
  f'S: FJoin({AF2}, 1, 12)', f'S: ColJoin({AF2}, 2, 12)', f'E: {AF2}.Range("A1").AutoFill {AF2}.Range("C1:C4")',
  f'E: {AF2}.Range("A1").AutoFill {AF2}.Range("A1")', f'V: {AF2}.Range("A1").Value', f'E: {AF2}.Range("A1:B1").AutoFill {AF2}.Range("A1:A5")')
T("TFill", "af_types", f'{AF3}.Range("A1").Value = 1', f'{AF3}.Range("A2").Value = 2', f'{AF3}.Range("A1:A2").AutoFill {AF3}.Range("A1:A6"), xlFillCopy',
  f'S: ColJoin({AF3}, 1, 6)', f'{AF3}.Range("B1").Value = 5', f'{AF3}.Range("B1").NumberFormat = "0.0"', f'{AF3}.Range("B3").Value = 9',
  f'{AF3}.Range("B1").AutoFill {AF3}.Range("B1:B3"), xlFillFormats', f'S: ColJoin({AF3}, 2, 3)', f'S: NFJoin({AF3}, 2, 3)', f'{AF3}.Range("C1").Formula = "=A1*3"',
  f'{AF3}.Range("C1").NumberFormat = "0.0"', f'{AF3}.Range("C1").AutoFill {AF3}.Range("C1:C3"), xlFillValues', f'S: FJoin({AF3}, 3, 3)',
  f'S: NFJoin({AF3}, 3, 3)', f'{AF3}.Range("D1").Value = "Item"', f'{AF3}.Range("D1").AutoFill {AF3}.Range("D1:D3"), xlFillCopy', f'S: ColJoin({AF3}, 4, 3)',
  f'{AF3}.Range("E1").Value = "Item 1"', f'{AF3}.Range("E1").AutoFill {AF3}.Range("E1:E3"), xlFillCopy', f'S: ColJoin({AF3}, 5, 3)')
SERIES = [("numbers", ["1", "2"], "A1:A2", "A1:A5", 5, None), ("trend", ["1", "2", "4"], "A1:A3", "A1:A5", 5, None),
          ("date", ["DateSerial(2024, 1, 30)"], "A1", "A1:A3", 3, None), ("item", ['"Item 1"'], "A1", "A1:A3", 3, None),
          ("month", ['"Jan"'], "A1", "A1:A3", 3, None), ("weekday", ['"Mon"'], "A1", "A1:A3", 3, None),
          ("quarter", ['"Q1"'], "A1", "A1:A5", 5, None), ("fillseries", ["1"], "A1", "A1:A3", 3, "xlFillSeries"),
          ("days", ["DateSerial(2024, 1, 30)"], "A1", "A1:A3", 3, "xlFillDays"), ("text2", ['"a"', '"b"'], "A1:A2", "A1:A5", 5, None)]
for k, (name, values, source, dest, n, kind) in enumerate(SERIES, 1):
    sheet = W(f"AS{k}")
    T("TFill", f"af_s_{name}", *[f"{sheet}.Cells({i}, 1).Value = {v}" for i, v in enumerate(values, 1)],
      f'{sheet}.Range("{source}").AutoFill {sheet}.Range("{dest}")' + (f", {kind}" if kind else ""), f"S: ColJoin({sheet}, 1, {n})")

# --- cut
CT = {i: W(f"CT{i}") for i in range(1, 9)}
T("TCut", "cut_refs", f'{CT[1]}.Range("A1").Value = 1', f'{CT[1]}.Range("A2").Value = 2', f'{CT[1]}.Range("A1").NumberFormat = "0.00"',
  f'{CT[1]}.Range("B1").Formula = "=A1*10"', f'{CT[1]}.Range("B2").Formula = "=SUM(A1:A2)"', f'{CT[1]}.Range("B3").Formula = "=SUM(A1:A5)"',
  f'{CT[1]}.Range("B4").Formula = "=C1"', f'{CT[1]}.Range("B5").Formula = "=SUM(C1:C5)"', f'{CT[1]}.Range("B6").Formula = "=SUM(C1:C2)"',
  f'{CT[1]}.Range("B7").Formula = "=$A$1+A$2"', f'{CT[1]}.Range("C1").Value = 9', f'{CT[1]}.Range("A1:A2").Cut Destination:={CT[1]}.Range("C1")',
  f'S: FJoin({CT[1]}, 2, 7)', f'S: ColJoin({CT[1]}, 1, 2)', f'S: ColJoin({CT[1]}, 3, 2)', f'S: NFJoin({CT[1]}, 1, 2)', f'S: NFJoin({CT[1]}, 3, 2)',
  f'V: {CT[1]}.Range("B1").Value', f'V: {CT[1]}.Range("B2").Value', "V: Application.CutCopyMode")
T("TCut", "cut_inside", f'{CT[2]}.Range("A1").Value = 5', f'{CT[2]}.Range("A2").Formula = "=A1+1"', f'{CT[2]}.Range("A3").Formula = "=B1"',
  f'{CT[2]}.Range("B1").Value = 7', f'{CT[2]}.Range("A4").Formula = "=SUM(A1:A2)"', f'{CT[2]}.Range("A1:A4").Cut {CT[2]}.Range("D4")',
  f'S: FJoin({CT[2]}, 4, 8)', f'S: ColJoin({CT[2]}, 4, 8)', f'S: FJoin({CT[2]}, 1, 4)')
T("TCut", "cut_overlap", f'{CT[3]}.Range("A1").Value = 1', f'{CT[3]}.Range("A2").Value = 2', f'{CT[3]}.Range("A3").Value = 3',
  f'{CT[3]}.Range("B1").Formula = "=SUM(A1:A3)"', f'{CT[3]}.Range("B2").Formula = "=A3"', f'{CT[3]}.Range("B3").Formula = "=A4"',
  f'{CT[3]}.Range("A1:A3").Cut {CT[3]}.Range("A2")', f'S: ColJoin({CT[3]}, 1, 4)', f'S: FJoin({CT[3]}, 2, 3)')
T("TCut", "cut_sheets", f'{CT[4]}.Range("A1").Value = 3', f'{CT[4]}.Range("B1").Formula = "=A1*2"', f'{CT[5]}.Range("A1").Formula = "=CT4!A1+1"',
  f'{CT[4]}.Range("A1").Cut {CT[5]}.Range("C3")', f'S: {CT[4]}.Range("B1").Formula', f'S: FJoin({CT[5]}, 1, 1)', f'V: {CT[5]}.Range("A1").Value',
  f'V: {CT[4]}.Range("B1").Value', f'V: {CT[5]}.Range("C3").Value')
T("TCut", "cut_sheets_range", f'{W("CT11")}.Range("A1").Value = 3', f'{W("CT12")}.Range("A2").Formula = "=SUM(CT11!A1:A2)"',
  f'{W("CT11")}.Range("A1").Cut {W("CT12")}.Range("C3")', f'S: {W("CT12")}.Range("A2").Formula')
T("TCut", "cut_paste", f'{CT[6]}.Range("A1").Value = 4', f'{CT[6]}.Range("A2").Formula = "=A1*2"', f'{CT[6]}.Activate', f'{CT[6]}.Range("A1").Cut',
  "V: Application.CutCopyMode", f'{CT[6]}.Range("D1").Select', "ActiveSheet.Paste", "V: Application.CutCopyMode", f'S: ColJoin({CT[6]}, 4, 1)',
  f'S: {CT[6]}.Range("A2").Formula', f'{CT[6]}.Range("A2").Copy', f'{CT[6]}.Range("F2").Select', "ActiveSheet.Paste", f'S: {CT[6]}.Range("F2").Formula',
  "V: Application.CutCopyMode", f"ActiveSheet.Paste Destination:={CT[6]}.Range(\"G5\")", f'S: {CT[6]}.Range("G5").Formula',
  "Application.CutCopyMode = False", f'E: {CT[6]}.Range("A2").Cut', f'E: {CT[6]}.Range("H1").PasteSpecial xlPasteValues', f'V: {CT[6]}.Range("H1").Value',
  "Application.CutCopyMode = False", f'S: {CT[6]}.Range("A2").Formula', f'{W("Out")}.Activate')
T("TCut", "cut_sizes", f'{CT[7]}.Range("A1").Value = 1', f'{CT[7]}.Range("A2").Value = 2', f'E: {CT[7]}.Range("A1:A2").Cut {CT[7]}.Range("C1:C5")',
  f'S: ColJoin({CT[7]}, 3, 5)', f'S: ColJoin({CT[7]}, 1, 2)', f'E: {CT[7]}.Range("C1:C2").Cut {CT[7]}.Range("E1:F1")', f'S: ColJoin({CT[7]}, 5, 2)',
  f'S: ColJoin({CT[7]}, 3, 2)')
T("TCut", "cut_filtered", flt("F45"), f'E: {W("F45")}.Range("E2:E13").Cut {W("F45")}.Range("G2")', f'{W("F45")}.ShowAllData',
  f'S: ColJoin({W("F45")}, 7, 13)', f'S: ColJoin({W("F45")}, 5, 13)')
T("TCut", "cut_rows", f'{CT[8]}.Range("A1").Value = 1', f'{CT[8]}.Range("B1").Value = 2', f'{CT[8]}.Range("A2").Formula = "=A1+B1"',
  f'{CT[8]}.Rows(1).Cut {CT[8]}.Rows(5)', f'S: RowJoin({CT[8]}, 5, 3)', f'S: {CT[8]}.Range("A2").Formula', f'V: {CT[8]}.Range("A2").Value',
  f'S: RowJoin({CT[8]}, 1, 3)')

# --- what the first answers left open
NF7 = W("NF7")
T("TNumFmt", "nf_money", *[x for k, code in enumerate(["$#,##0.00", "\\$#,##0.00", '"$"#,##0.00', "[$$-409]#,##0.00", "£#,##0.00", "#,##0.00"], 1)
                           for x in (f"{NF7}.Cells({k}, 1).Value = 1.5", f"{NF7}.Cells({k}, 1).NumberFormat = {q(code)}",
                                     f"S: TypeName({NF7}.Cells({k}, 1).Value)")])
T("TProtect", "pr_partial", ws_("PR8"), 'ws.Range("A1").Locked = False', 'ws.Range("B1").Locked = True', 'ws.Protect "pw"',
  'E: ws.Range("A1:B1").Value = 7', 'V: ws.Range("A1").Value', 'E: ws.Range("A2:B2").Value = Array(8, 9)', 'V: ws.Range("A2").Value',
  'ws.Unprotect "pw"', 'ws.Range("A3").Locked = False', 'ws.Range("A3").Value = 3', 'ws.Range("B3").Value = 4', 'ws.Protect "pw"',
  'E: ws.Range("A3:B3").ClearContents', 'V: ws.Range("A3").Value', 'E: ws.Range("A4:B4").Formula = "=1+1"', 'V: ws.Range("A4").Value',
  'ws.Range("D1").Value = 6', 'E: ws.Range("D1").Copy ws.Range("A5:B5")', 'V: ws.Range("A5").Value', 'ws.Unprotect "pw"')
T("TProtect", "pr_paste_unlocked", ws_("PR9"), 'ws.Range("C1").NumberFormat = "0.00"', 'ws.Protect "pw"', 'E: ws.Range("C1").Copy ws.Range("B1")',
  'V: ws.Range("B1").Locked', 'S: ws.Range("B1").NumberFormat', 'E: ws.Range("B1").ClearContents', 'E: ws.Range("C1:D1").Copy ws.Range("B1")',
  'ws.Unprotect "pw"', 'ws.Protect "pw"', 'E: ws.Protect "other", AllowFormattingCells:=True', "V: ws.Protection.AllowFormattingCells",
  'E: ws.Unprotect "other"', "V: ws.ProtectContents", 'E: ws.Unprotect "pw"', "V: ws.ProtectContents", 'ThisWorkbook.Protect "pw"',
  "V: ThisWorkbook.ProtectStructure", "V: ThisWorkbook.ProtectWindows", 'ThisWorkbook.Unprotect "pw"', "V: ThisWorkbook.ProtectStructure")
T("TProtect", "pr_fill", ws_("PR10"), 'ws.Range("B2").Locked = False', 'ws.Range("B3").Locked = False', 'ws.Protect "pw"',
  'E: ws.Range("B1:B3").FillDown', 'V: ws.Range("B3").Value', 'E: ws.Range("A1:A3").FillDown', 'V: ws.Range("A3").Value',
  'E: ws.Range("B1").AutoFill ws.Range("B1:B3")', 'E: ws.Range("B2").Cut ws.Range("B3")', 'V: ws.Range("B3").Value', 'ws.Unprotect "pw"')
CT9, CT10 = W("CT9"), W("CT10")
T("TCut", "cut_partial", *[f'{CT9}.Range("A{i}").Value = {i}' for i in range(1, 6)], f'{CT9}.Range("B1").Formula = "=SUM(A1:A5)"',
  f'{CT9}.Range("B2").Formula = "=SUM(A1:A5)"', f'{CT9}.Range("B3").Formula = "=SUM(A2:A4)"', f'{CT9}.Range("B4").Formula = "=SUM(A1:B1)"',
  f'{CT9}.Range("B5").Formula = "=SUM(A4:A5)"', f'{CT9}.Range("A4:A5").Cut {CT9}.Range("D1")', f'S: FJoin({CT9}, 2, 5)',
  f'{CT9}.Range("A2:A3").Cut {CT9}.Range("D5")', f'S: FJoin({CT9}, 2, 5)')
T("TCut", "cut_edge", f'{CT10}.Range("A1").Value = 1', f'{CT10}.Range("A2").Value = 2',
  f'{CT10}.Range("A3").Value = 3', f'{CT10}.Range("B1").Formula = "=SUM(A1:A3)"', f'{CT10}.Range("B2").Formula = "=SUM(A1:A2)"',
  f'{CT10}.Range("A3").Cut {CT10}.Range("A5")', f'S: FJoin({CT10}, 2, 2)', f'{CT10}.Range("A1").Cut {CT10}.Range("C1")', f'S: FJoin({CT10}, 2, 2)')
T("TFill", "fill_back", f'{W("FL5")}.Range("B5").Value = 3', f'{W("FL5")}.Range("B4").FillUp', f'V: {W("FL5")}.Range("B4").Value',
  f'{W("FL5")}.Range("D2").Value = 4', f'{W("FL5")}.Range("C2").FillLeft', f'V: {W("FL5")}.Range("C2").Value', f'{W("FL5")}.Range("B1048576").Value = 2',
  f'E: {W("FL5")}.Range("B1048576").FillUp', f'{W("FL5")}.Range("XFD3").Value = 2', f'E: {W("FL5")}.Range("XFD3").FillLeft',
  f'V: {W("FL5")}.Range("XFD3").Value')
T("TFill", "fill_hidden", f'{W("FL4")}.Range("A1").Value = 5', f'{W("FL4")}.Rows(3).Hidden = True', f'{W("FL4")}.Range("A1:A4").FillDown',
  f'S: ColJoin({W("FL4")}, 1, 4)', f'{W("FL4")}.Range("B1").Value = 7', f'{W("FL4")}.Range("B1").AutoFill {W("FL4")}.Range("B1:B4")',
  f'S: ColJoin({W("FL4")}, 2, 4)', f'{W("FL4")}.Range("C1").Value = 1', f'{W("FL4")}.Range("C1").Copy {W("FL4")}.Range("C2:C4")',
  f'S: ColJoin({W("FL4")}, 3, 4)', f'{W("FL4")}.Rows(3).Hidden = False')
T("TFill", "af_filtered", flt("F46"), f'{W("F46")}.Range("E2").AutoFill {W("F46")}.Range("E2:E13")', f'{W("F46")}.ShowAllData',
  f'S: ColJoin({W("F46")}, 5, 13)', f'{W("F46")}.Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"',
  f'{W("F46")}.Range("C2").Copy {W("F46")}.Range("F2:F13")', f'{W("F46")}.ShowAllData', f'S: ColJoin({W("F46")}, 6, 13)')
T("TFill", "af_square", f'{W("AF5")}.Range("A1").Value = 1', f'{W("AF5")}.Range("A2").Value = 10',
  f'E: {W("AF5")}.Range("A1:A2").AutoFill {W("AF5")}.Range("A1:C4")', f'S: ColJoin({W("AF5")}, 1, 4)', f'S: ColJoin({W("AF5")}, 2, 4)')
T("TFill", "af_kinds", f'{W("AF4")}.Range("E1").Value = 4', f'{W("AF4")}.Range("E1").AutoFill {W("AF4")}.Range("E1:E3"), xlFillSeries', f'S: ColJoin({W("AF4")}, 5, 3)',
  f'{W("AF4")}.Range("F1").Value = 2', f'{W("AF4")}.Range("F2").Value = 5', f'{W("AF4")}.Range("F1:F2").AutoFill {W("AF4")}.Range("F1:F4"), xlFillValues',
  f'S: ColJoin({W("AF4")}, 6, 4)', f'{W("AF4")}.Range("G4").Value = 3', f'{W("AF4")}.Range("G5").Value = 5',
  f'{W("AF4")}.Range("G4:G5").AutoFill {W("AF4")}.Range("G1:G5")', f'S: ColJoin({W("AF4")}, 7, 5)', f'{W("AF4")}.Range("H1").Value = 2.5',
  f'{W("AF4")}.Range("H2").Formula = "=H1"', f'E: {W("AF4")}.Range("H1:H2").AutoFill {W("AF4")}.Range("H1:H4")', f'S: FJoin({W("AF4")}, 8, 4)')

T("TProtect", "pr_again", ws_("PR11"), 'ws.Protect "pw", AllowFormattingCells:=True', 'ws.Protect "pw"', "V: ws.Protection.AllowFormattingCells",
  'ws.Protect "pw", UserInterfaceOnly:=True', "V: ws.ProtectionMode", 'ws.Protect "pw"', "V: ws.ProtectionMode", 'ws.Protect UserInterfaceOnly:=True',
  'E: ws.Unprotect "x"', "V: ws.ProtectContents", 'E: ws.Unprotect "pw"', "V: ws.ProtectContents", "ws.Protect", 'ws.Protect "pw"',
  'E: ws.Unprotect "x"', "V: ws.ProtectContents", 'E: ws.Unprotect "pw"', 'ws.Protect "pw"', 'ws.Protect "other"', 'E: ws.Unprotect "other"',
  "V: ws.ProtectContents", 'E: ws.Unprotect "pw"', "V: ws.ProtectContents")
T("TProtect", "pr_file_again", ws_("PRO2"), "ws.Protect UserInterfaceOnly:=True", "V: ws.Protection.AllowFormattingCells", "V: ws.ProtectionMode",
  'E: ws.Range("A1").Value = 3', "E: ws.Unprotect", "V: ws.ProtectContents")
T("TProtect", "pr_more_ops", ws_("PR12"), 'ws.Range("B1:B3").Locked = False', 'ws.Range("B1").NumberFormat = "0.00"', 'ws.Range("B2").Value = 9',
  'ws.Protect "pw"', 'E: ws.Range("B1:B2").FillDown', 'S: ws.Range("B2").NumberFormat',
  'V: ws.Range("B2").Value', 'E: ws.Range("B1:B3").Sort Key1:=ws.Range("B1"), Order1:=xlDescending, Header:=xlNo', 'E: ws.Visible = False',
  "V: ws.Visible", "ws.Visible = True", 'E: ws.Range("C1").Locked = False', 'ws.Unprotect "pw"', 'ws.Protect "pw", AllowSorting:=True, AllowFormattingCells:=True',
  'E: ws.Range("B1:B3").Sort Key1:=ws.Range("B1"), Order1:=xlDescending, Header:=xlNo', 'S: ColJoin(ws, 2, 3)', 'E: ws.Range("C1").Locked = False',
  'V: ws.Range("C1").Locked', 'ws.Unprotect "pw"')
T("TProtect", "pr_clear", ws_("PR14"), 'ws.Range("B1:B3").Locked = False', 'ws.Range("B1:B2").NumberFormat = "0.00"', 'ws.Range("B1:B2").Value = 9',
  'ws.Protect "pw"', 'E: ws.Range("B1").Clear', 'S: ws.Range("B1").NumberFormat', 'V: ws.Range("B1").Locked', 'V: ws.Range("B1").Value',
  'E: ws.Range("B2").ClearContents', 'S: ws.Range("B2").NumberFormat', 'E: ws.Range("B3").Clear', 'V: ws.Range("B3").Locked', 'ws.Unprotect "pw"')
T("TProtect", "pr_filtered", ws_("PR13"), 'ws.Range("A1:E13").AutoFilter Field:=2, Criteria1:="North"', 'ws.Protect "pw", AllowFiltering:=True',
  "E: ws.ShowAllData", "S: Vis(ws)", "E: ws.AutoFilterMode = False", "V: ws.AutoFilterMode", 'ws.Unprotect "pw"', "ws.AutoFilterMode = False")

SHEETS += [(name, [10], []) for name in ("NF", "NF2", "NF3", "NF4", "NF5", "NF6", "NFC", "NF7")]
SHEETS += [(f"F{i}", [8, 12, 12, 12, 8], FILTER_ROWS) for i in (43, 44, 45, 46)]
SHEETS += [(f"PR{i}", [8] * 5, PR_ROWS) for i in (1, 2, 3, 6, 7, 8, 9, 10, 11, 12, 14)] + [(f"PR{i}", [8, 12, 12, 12, 8], FILTER_ROWS) for i in (4, 5, 13)]
SHEETS += [(name, [8] * 5, PR_ROWS, {"protection": xml}) for name, xml in PROTECTED.items()] + [("PB", [8], [[1]])]
SHEETS += [("RC", [8] * 5, [[1, 2, 3, 4, 5], [6, 7, 8, 9, 10], [11, 12, 13, 14, 15], [16, 17, 18, 19, 20]]), ("RCData", [8], [[100], [200]]),
           ("My R1C1", [8], [[1000], [2000]]), ("RCE", [8], [])]
SHEETS += [(name, [8] * 12, []) for name in ("FL1", "FL2", "FL3", "FL4", "FL5", "PL", "PL2", "AF1", "AF2", "AF3", "AF4", "AF5")]
SHEETS += [(f"AS{k}", [8], []) for k in range(1, len(SERIES) + 1)] + [(f"CT{i}", [8] * 8, []) for i in range(1, 13)]


# ------------------------------------------------------------------------------- group 2.1: arrays in formulas
# AR and AR2 hold the same data: A 1-5, B text, C 10-50, D mixed, E three numbers whose sum all but cancels. Formulas
# go to columns H on, a test to its own column, and the row a formula is in is the row it takes of A1:A5.
AR_ROWS = [[1, "x", 10, 1, 0.1], [2, "yy", 20, "2", 0.2], [3, "x", 30, True, -0.3], [4, "zzz", 40], [5, "x", 50, 4]]


def FA(sheet, cell, formula, dynamic=False):
    """Write a formula (Formula, or Formula2 with dynamic) and read its value."""
    prop = "Formula2" if dynamic else "Formula"
    return [f'{W(sheet)}.Range("{cell}").{prop} = {q(formula)}', f'V: {W(sheet)}.Range("{cell}").Value']


def TA(name, sheet, column, rows_formulas, dynamic=False, module="TArray"):
    T(module, name, *[x for row, f in rows_formulas for x in FA(sheet, f"{column}{row}", f, dynamic)])


TA("ar_const", "AR", "H", [(1, "={1,2;3,4}"), (2, "=SUM({1,2;3,4})"), (3, "=SUM({1,2,3}*2)"), (4, "=SUM({1,2,3}+{10;20})"),
                          (5, "=SUM({1,2,3}+{10,20})"), (6, '={-1,"a",TRUE,#N/A}'), (7, "=INDEX({1,2;3,4},2,1)"),
                          (8, "=MATCH(2,{1,2,3},0)"), (9, '=COUNTA({1,"",TRUE})'), (10, "=SUM({1,#N/A})"), (11, "=COUNT({1,#N/A})"),
                          (12, "=ROWS({1,2;3,4})"), (13, '=AVERAGE({1,2,"x"})'), (14, '=LEN({"ab","c"})'), (15, '=SUM(LEN({"ab","c"}))')])
T("TArray", "ar_const_bad", *[f'E: {W("AR")}.Range("I{k}").Formula = {q(f)}' for k, f in
                              enumerate(["={A1,2}", "={1+1,2}", "={}", "={1,2;3}", "={1,,2}", "={1;2,3;4}", '={"a";"b"}', "={1,-2.5E+3}"], 1)],
  f'V: {W("AR")}.Range("I7").Value', f'V: {W("AR")}.Range("I8").Value', f'S: {W("AR")}.Range("I8").Formula')
TA("ar_ops", "AR", "J", [(3, "=A1:A5^2"), (2, "=A1:A5%"), (4, "=A1:A5>2"), (1, "=(A1:A5)*2"), (5, "=A2:A4*C2:C4"), (6, "=A2:A4*C2:C4"),
                        (7, "=A1:A5*2"), (8, "=A1:A5*{1,2}"), (9, "=B1:B5&C1:C5"), (10, "=-A1:A5"), (11, "=AR2!A1:A5+1"), (12, '=B1:B5="x"')])
TA("ar_ops2", "AR2", "C", [(9, "=A1:C1*2"), (10, "=SUM(A1:A5*{1,2})"), (11, "=A3:A5*{1;2;3}")])  # AR's column C is read whole
TA("ar_ops3", "AR", "K", [(3, "=SUM(A1:A5*{1,2})"), (2, "=A1:A5*{1;2;3;4;5}"), (4, "=SUM(A1:A5*C1:C5)"), (1, "=E1:E3*10"), (5, "=AR2!C1:C5")])
TA("ar_fns", "AR", "L", [(2, "=LEN(B1:B5)"), (3, "=ROUND(E1:E3*10,0)"), (4, "=UPPER(B1:B5)"), (5, "=ISNUMBER(D1:D5)"), (1, "=ABS(E1:E3)"),
                        (6, '=IF(A1:A5>2,"big","small")'), (7, "=NOT(A1:A5>2)"), (8, "=ISBLANK(D1:D5)")])
TA("ar_aggr", "AR", "M", [(4, "=AND(A1:A5>2)"), (2, "=COUNT(A1:A5*1)"), (3, "=AVERAGE(A1:A5*2)"), (5, '=CONCAT(B1:B5&"!")'),
                         (1, "=OR(A1:A5>4)"), (6, "=SUM(IF(A1:A5>2,C1:C5,0))"), (4, "=SUM(IF(A1:A5>2,C1:C5,0))"), (7, "=MAX(A1:A5)"),
                         (8, '=CONCATENATE(B1:B5,"!")'), (3, '=CONCATENATE(B1:B5,"!")')])
TA("ar_sumproduct", "AR", "N", [(1, "=SUMPRODUCT(A1:A5,C1:C5)"), (2, '=SUMPRODUCT((B1:B5="x")*C1:C5)'), (3, "=SUMPRODUCT(--(A1:A5>2))"),
                               (4, "=SUMPRODUCT(A1:A5)"), (5, "=SUMPRODUCT(A1:A5,{1;1;1;1;1})"), (6, "=SUMPRODUCT(A1:A5,{1,1,1,1,1})"),
                               (7, "=SUMPRODUCT(A1:A5,B1:B5)"), (8, "=SUMPRODUCT(A1:A5*B1:B5)"), (9, "=SUMPRODUCT(D1:D5)"),
                               (10, "=SUMPRODUCT(E1:E3)"), (11, "=SUMPRODUCT({1,#N/A})"), (12, "=SUMPRODUCT(A1:A5,2)"), (13, "=SUMPRODUCT(5)"),
                               (14, "=SUMPRODUCT((A:A>2)*1)"), (15, "=SUMPRODUCT((A1:A5>2)+(C1:C5>40))")])
TA("ar_sumproduct2", "AR", "O", [(1, "=SUMPRODUCT(--(B:B=\"x\"),C:C)"), (2, '=SUMPRODUCT((A1:A5>1)*(A1:A5<5)*C1:C5)'), (3, "=SUMPRODUCT(A1:A5/A1:A5)"),
                                (4, "=SUMPRODUCT(1/A1:A5)"), (5, "=SUMPRODUCT({0.1,0.2,-0.3},{1,1,1})"), (6, "=SUMPRODUCT(--({0.1}+{0.2}={0.3}))"),
                                (7, "=SUMPRODUCT(A1:A5*(D1:D5=1))"), (8, "=SUMPRODUCT(A1:A2,C1:C2,A1:A2)"), (9, "=SUMPRODUCT(TRUE)"),
                                (10, '=SUMPRODUCT("3")'), (11, "=SUMPRODUCT(A1:A5,A1:A4)")])
TA("ar_row", "AR", "P", [(7, "=ROW()"), (8, "=COLUMN()"), (9, "=ROW(C5)"), (10, "=COLUMN(C5)"), (11, "=ROW(A2:A4)"), (3, "=ROW(A2:A4)"),
                        (12, "=COLUMN(A1:C1)"), (13, "=ROWS(A1:C5)"), (14, "=COLUMNS(A1:C5)"), (15, "=ROW(INDEX(A1:A5,3))"),
                        (16, "=SUMPRODUCT((ROW(A1:A5)>2)*A1:A5)"), (17, "=ROW(A:A)"), (18, "=ROWS(A:A)"), (19, "=ROW(AR2!F2)"), (20, "=COLUMNS(1:1)")])
TA("ar_refs", "AR", "Q", [(1, "=SUM(IF(TRUE,B1,0),1)"), (2, "=SUM(IF(FALSE,0,A1:A3))"), (3, "=SUM(INDEX(A1:C5,0,3))"), (4, "=SUM(INDEX(A1:C5,2,0))"),
                         (5, "=COUNT(INDEX(D1:D5,3))"), (6, "=SUM(XLOOKUP(2,A1:A5,B1:B5),1)"), (7, "=SUM(IFERROR(B1,0),1)"),
                         (8, "=SUM(IFERROR(A1:A3,0))"), (9, "=IF(TRUE,A1:A5)"), (3, "=IF(TRUE,A1:A5)"), (10, '=SUM(IF(TRUE,"5"),1)'),
                         (11, "=SUM(INDEX({1,\"2\"},2),1)")])
T("TArray", "ar_formula2", *[x for k, f in enumerate(["=A1:A5*2", "=SUM(A1:A5*2)", "=SUM(A1:A5)", "=INDEX(A1:A5,0)", "=LEN(B1:B5)",
                                                       "=SUMPRODUCT(A1:A5,C1:C5)", "={1,2,3}", "=IF(A1:A5>2,1,0)", "=ROW(A1:A3)",
                                                       "=A1+B1", "=A2:A4", "=MAX(A1:A5)", "=AR2!A1:A5"], 1)
                             for x in (f'{W("AR")}.Range("R{k + 1}").Formula = {q(f)}', f'S: {W("AR")}.Range("R{k + 1}").Formula2')])
T("TArray", "ar_at", f'E: {W("AR")}.Range("S3").Formula2 = "=@A1:A5"', f'V: {W("AR")}.Range("S3").Value', f'S: {W("AR")}.Range("S3").Formula',
  f'E: {W("AR")}.Range("S2").Formula2 = "=SUM(@A1:A5*2)"', f'V: {W("AR")}.Range("S2").Value', f'S: {W("AR")}.Range("S2").Formula',
  f'E: {W("AR")}.Range("S4").Formula = "=@A1:A5*2"', f'V: {W("AR")}.Range("S4").Value', f'S: {W("AR")}.Range("S4").Formula2',
  f'E: {W("AR")}.Range("S5").Formula2 = "=@A1:A5+@C1:C5"', f'V: {W("AR")}.Range("S5").Value', f'S: {W("AR")}.Range("S5").Formula')
T("TArray", "ar_formula2b", *[x for k, f in enumerate(["=INDEX(A1:A5,2)", "=IF(TRUE,A1:A5)", "=VLOOKUP(A1:A5,A1:C5,2,FALSE)", "=A1:A5",
                                                        "=SUM(IF(A1:A5>2,C1:C5))", "=ROUND(A1:A5,0)+1", "=-A1:A5", "=(A1:A5)",
                                                        '=A1:A5&"x"', "=SUM({1,2}*A1:A5)", "=ROW()", "=ROWS(A1:A5)",
                                                        "=XLOOKUP(2,A1:A5,B1:B5)", "=INDEX(A1:C5,2,3)", "=IF(A1>0,A2:A3,A4)"], 1)
                              for x in (f'{W("AR")}.Range("U{k}").Formula = {q(f)}', f'S: {W("AR")}.Range("U{k}").Formula2')])
T("TArray", "ar_text", *[x for k, f in enumerate(["=AR2!A1+1", "=sum(a1:a2)", "=ar2!a1", "= A1 + 1", "=SUM( A1 , 2 )", "='AR2'!B2",
                                                  "=Ar2!A1:A2", "=sumproduct(a1:a2,c1:c2)"], 1)
                          for x in (f'{W("AR")}.Range("V{k}").Formula = {q(f)}', f'S: {W("AR")}.Range("V{k}").Formula')])
# the same in dynamic-array formulas, Formula2: each test spills in its own block of AR2
DY = [("ar_dyn1", "H", 1, "=A1:A5*2", ["H1", "H5"]), ("ar_dyn2", "I", 1, "=SUM(A1:A5*2)", ["I1"]), ("ar_dyn3", "J", 1, "=LEN(B1:B5)", ["J2", "J4"]),
      ("ar_dyn4", "K", 1, "=IF(A1:A5>2,C1:C5,0)", ["K1", "K4"]), ("ar_dyn5", "L", 1, "=SUM(IF(A1:A5>2,C1:C5,0))", ["L1"]),
      ("ar_dyn6", "M", 1, "=AND(A1:A5>2)", ["M1"]), ("ar_dyn7", "N", 1, '=CONCAT(B1:B5&"!")', ["N1"]), ("ar_dyn8", "O", 1, "=A1:A3*{1,2}", ["O1", "P3"]),
      ("ar_dyn9", "R", 1, "={1,2,3}+{10;20}", ["R1", "T2"]), ("ar_dyn10", "V", 1, "={1,2,3}+{10,20}", ["V1", "X1"]),
      ("ar_dyn11", "Z", 1, "=ROW(A1:A3)", ["Z1", "Z3"]), ("ar_dyn12", "AA", 1, "=COUNT(A1:A5*1)", ["AA1"]), ("ar_dyn13", "AB", 7, "=ROW()", ["AB7"]),
      ("ar_dyn14", "AC", 1, "=A1:A5>2", ["AC1", "AC5"]), ("ar_dyn15", "AD", 1, "=-A1:A3", ["AD3"]),
      ("ar_dyn16", "AE", 1, "={0.1;0.4}+{0.2;0.5}-{0.3;0.9}", ["AE1", "AE2"]), ("ar_dyn17", "AF", 1, "=1/{1,0,2}", ["AF1", "AG1", "AH1"]),
      ("ar_dyn18", "AI", 1, "=SUM(IFERROR(1/{1,0,2},0))", ["AI1"]), ("ar_dyn19", "AJ", 1, "=COUNT(1/{1,0,2})", ["AJ1"]),
      ("ar_dyn20", "AK", 1, "=SUM(1/{1,0,2})", ["AK1"]), ("ar_dyn21", "AL", 1, "=E1:E3+0", ["AL3"]), ("ar_dyn22", "AM", 1, "=A1:A5*C1:C3", ["AM3", "AM4"]),
      ("ar_dyn23", "AN", 1, "=INDEX(A1:C5,0,3)", ["AN1", "AN5"]), ("ar_dyn24", "AO", 1, '=IF(D1:D5="",0,1)', ["AO3", "AO4"]),
      ("ar_dyn25", "AP", 1, "=ISNUMBER(D1:D5)", ["AP1", "AP2"]), ("ar_dyn26", "AQ", 1, "=E1:E3*10", ["AQ1"])]
for name, col, row, formula, reads in DY:
    T("TArray", name, f'{W("AR2")}.Range("{col}{row}").Formula2 = {q(formula)}', *[f'V: {W("AR2")}.Range("{cell}").Value' for cell in reads])
T("TArray", "ar_legacy_more", *FA("AR", "T1", "=SUM(F1:F3)"), *FA("AR", "T2", "=SUMPRODUCT((B1:B5=\"x\")*(A1:A5>2))"),
  *FA("AR", "T3", "=SUM((A1:A5>2)*1)"), *FA("AR", "T4", "=SUM(--(A1:A5>2))"), *FA("AR", "T5", "=MAX(E1:E3*10)"), *FA("AR", "T6", "=INDEX(C1:C5,A1:A5)"))
SHEETS += [("AR", [8] * 30, AR_ROWS), ("AR2", [8] * 50, AR_ROWS)]

# ------------------------------------------------------------------- group 2.2: conditional sums and counts
# CI's column A holds values of every kind a criterion meets, and B the powers of 2: a SUMIF of B says which rows of A
# matched. C alternates x and y, D mixes numbers with text and TRUE, E and F hold a sum that all but cancels, G three
# criteria. A test writes its formulas to a column of its own (H on); no test writes to A to G.
CI_A = [5, "5", "05", "5.0", " 5", (10, "n2"), "apple", "Apple pie", True, None, "a*b", "x?", "1234567890123456",
        "1234567890123457", 2.5, -3, (d("2024-01-05"), "d14"), "TRUE", "1,000", 0, " apple", "APPLE", "5 ", 1234567890123456]
CI_D = [1, "2", True, 4, None, 8, "abc", 16, 32, 64]
CI_ROWS = [[a, 2**k, "xy"[k % 2], CI_D[k] if k < len(CI_D) else None, *([(0.1, "k"), (0.2, "k"), (-0.3, "k")][k] if k < 3 else (None, None)),
            [5, "apple", ">4"][k] if k < 3 else None] for k, a in enumerate(CI_A)]
CI = W("CI")


def CS(column, criteria, sum_range="B1:B24"):
    """SUMIF over A1:A24 of each criterion, row by row of a column: which rows of A each matched."""
    return list(enumerate([f"=SUMIF(A1:A24,{c},{sum_range})" for c in criteria], 1))


TA("ci_num", "CI", "H", CS("H", ["5", '"5"', '"=5"', '"05"', '"5.0"', '" 5"', '">4"', '"<5"', '"<>5"', '"> 4"', "0", '"1000"',
                                 '"1234567890123457"', '"10.00"', '">=10"']), module="TCond")
TA("ci_text", "CI", "I", CS("I", ['"apple"', '"apple*"', '"*apple"', '"a*b"', '"a~*b"', '"x~?"', '"?"', '"*"', '"<>apple"', '"<>a*"',
                                  '">a"', '"<b"', '"5*"', '"=apple"', '">=Apple pie"']), module="TCond")
TA("ci_blank", "CI", "J", CS("J", ['""', '"="', '"<>"', "A10", '">"', '"<"', "TRUE", '"TRUE"', '"<>TRUE"', '"true"', "A2", "A17",
                                   '">45000"', "FALSE", '"<=0"']), module="TCond")
TA("ci_crit", "CI", "R", CS("R", ['"=5.0"', '"500%"', '"(3)"', '"1e1"', '"=1,000"', '" >4"', '">=5 "', '"==5"', '"=<5"', '"2.50"',
                                  '"= apple"', '"<>5*"', '">"&"4"']) + [(14, f'=COUNTIF(A1:A24,"{"a" * 255}")'),
                                                                        (15, f'=COUNTIF(A1:A24,"{"a" * 256}")')], module="TCond")
TA("ci_count", "CI", "K", list(enumerate(['=COUNTIF(A1:A24,"*")', '=COUNTIF(A1:A24,"<>")', '=COUNTIF(A1:A24,"")', '=COUNTIF(A:A,"")',
                                          '=COUNTIF(A:A,"<>")', "=COUNTIF(A:A,5)", '=COUNTIFS(A1:A24,">0",C1:C24,"x")',
                                          '=COUNTIFS(A1:A24,"<>",C1:C24,"y",B1:B24,">100")', '=COUNTIF(A1:A24,"<>*")',
                                          '=COUNTIF(B:B,">1000")', '=COUNTIFS(A1:A24,">0",C1:C23,"x")', '=COUNTIF(A1:B24,">100")',
                                          '=COUNTIF(C:C,"x")', '=COUNTIFS(C:C,"x",A:A,"<>")', '=COUNTIF(A1:A24,"<>"&"5")'], 1)), module="TCond")
TA("ci_sum", "CI", "L", list(enumerate(["=SUMIF(A1:A24,5)", '=SUMIF(A1:A5,"<>",B1)', '=SUMIF(A1:A5,"<>",B3:B4)', '=SUMIF(A1:A5,"<>",B2:C9)',
                                        '=SUMIF(A1:B2,"<>",B1)', '=SUMIF(C1:C24,"x",D1:D24)', '=SUMIFS(B1:B24,A1:A24,">0",C1:C24,"x")',
                                        '=SUMIFS(B1:B24,A1:A23,">0")', '=SUMIFS(B1:B24,A1:A24,"<>")', '=SUMIF(F1:F3,"k",E1:E3)',
                                        '=SUMIFS(E1:E3,F1:F3,"k")', '=SUMIF(A:A,">0",B:B)', '=SUMIFS(B:B,C:C,"y",A:A,"")',
                                        '=SUMIF(AR!B1:B5,"x",AR!C1:C5)', '=SUMIF(A1:A5,"<>",B23)'], 1)), module="TCond")
TA("ci_avg", "CI", "M", list(enumerate(['=AVERAGEIF(A1:A24,">0")', '=AVERAGEIF(A1:A24,"nothing")', '=AVERAGEIF(C1:C24,"x",B1:B24)',
                                        '=AVERAGEIF(C1:C24,"x",D1:D24)', '=AVERAGEIFS(B1:B24,A1:A24,"<>",C1:C24,"y")',
                                        '=AVERAGEIF(A1:A5,"<>",B1)', '=AVERAGEIF(F1:F3,"k",E1:E3)', '=MAXIFS(B1:B24,A1:A24,"*")',
                                        '=MINIFS(B1:B24,A1:A24,"*")', '=MAXIFS(B1:B24,A1:A24,"nothing")', '=MINIFS(D1:D24,C1:C24,"x")',
                                        '=MAXIFS(B1:B24,A1:A23,"*")', '=MAXIFS(A1:A24,C1:C24,"x")', '=AVERAGEIFS(B1:B24,A1:A24,"nothing")',
                                        '=AVERAGEIF(C1:C24,"y",A1:A24)'], 1)), module="TCond")
# errors, "" and a number off by its last bit, in a test's own columns: O to look in, P the powers of 2, Q to add up
T("TCond", "ci_err", f'{CI}.Range("O1").Value = 1', f'{CI}.Range("O2").Formula = {q("=" + chr(34) * 2)}', f'{CI}.Range("O4").Value = "x"',
  f"{CI}.Range(\"O5\").Value = CVErr(xlErrNA)", f'{CI}.Range("O6").Formula = "=1/0"', f'{CI}.Range("O7").Value = 0.1 + 0.2',
  f'{CI}.Range("O8").Value = "\'#N/A"', "For k = 1 To 8", f"    {CI}.Cells(k, 16).Value = 2 ^ (k - 1)", "Next k",
  f'{CI}.Range("Q1").Value = CVErr(xlErrDiv0)', f'{CI}.Range("Q2").Value = "7"', f'{CI}.Range("Q4").Value = 5', f'{CI}.Range("Q7").Value = 3',
  *[x for row, f in enumerate(['=SUMIF(O1:O8,"",P1:P8)', '=SUMIF(O1:O8,"=",P1:P8)', '=SUMIF(O1:O8,"<>",P1:P8)', '=SUMIF(O1:O8,"*",P1:P8)',
                               '=SUMIF(O1:O8,"#N/A",P1:P8)', '=SUMIF(O1:O8,"#DIV/0!",P1:P8)', '=SUMIF(O1:O8,"<>x",P1:P8)',
                               "=SUMIF(O1:O8,0.3,P1:P8)", '=SUMIF(O1:O8,"<>1",P1:P8)', "=SUMIF(O1:O8,O5,P1:P8)", '=SUMIF(O1:O8,"x",Q1:Q8)',
                               '=SUMIF(O1:O8,"<>x",Q1:Q8)', '=AVERAGEIF(O1:O8,"x",Q1:Q8)', "=SUMIF(O1:O8,1/0,P1:P8)",
                               '=MAXIFS(Q1:Q8,O1:O8,"<>x")'], 1) for x in FA("CI", f"N{row}", f)])
# a criterion given as a range takes the formula's own row of it; an array is gone through value by value
TA("ci_arr", "CI", "S", [(2, "=SUMIF(A1:A24,G1:G3,B1:B24)"), (4, "=SUMIF(A1:A24,G1:G3,B1:B24)"), (5, '=SUM(COUNTIF(A1:A24,{5,"apple"}))'),
                         (6, "=SUMPRODUCT(COUNTIF(A1:A24,G1:G3))"), (1, "=SUM(COUNTIF(A1:A24,G1:G3))"), (7, "=COUNTIF(INDEX(A1:C24,0,1),5)"),
                         (8, '=SUMIF(A1:A24,"apple",INDEX(B1:B24,1))'), (9, "=COUNTIF(IF(TRUE,A1:A24),5)"), (10, '=SUMIF(A1:A24,"apple",B:B)'),
                         (11, '=COUNTIFS(A1:A24,5,A1:A24,"5")'), (12, '=SUMIF(A1:A24,{5,"apple"},B1:B24)'), (13, "=COUNTIF(A1:A24,G1:G3)")], module="TCond")
T("TCond", "ci_view", *[x for k, f in enumerate(["=SUMIF(A1:A24,G1:G3,B1:B24)", "=COUNTIF(A1:A24,G1:G3)", '=SUMIFS(B1:B24,A1:A24,G1:G3,C1:C24,"x")',
                                                  "=COUNTIF(A1:A24,G1)", "=SUM(COUNTIF(A1:A24,G1:G3))", "=SUMPRODUCT(COUNTIF(A1:A24,G1:G3))",
                                                  "=COUNTIF(A:A,G:G)", "=AVERAGEIF(A1:A24,G1:G3)", "=MAXIFS(B1:B24,A1:A24,G1:G3)",
                                                  '=sumif(a1:a24,"x",b1:b24)', '=COUNTIFS(A1:A24,">0",C1:C24,G1:G3)', "=MINIFS(B1:B24,A1:A24,G1:G3)"], 1)
                        for x in (f'{CI}.Range("T{k}").Formula = {q(f)}', f'S: {CI}.Range("T{k}").Formula2')])
# what a SUMIF reads past the sum range written in it, kept current as cells change
T("TCond", "ci_stale", f'{CI}.Range("U1").Formula = "=SUMIF(A1:A5,""<>"",V1)"', f'V: {CI}.Range("U1").Value', f'{CI}.Range("V3").Value = 7',
  f'V: {CI}.Range("U1").Value', f'{CI}.Range("V5").Value = 1', f'V: {CI}.Range("U1").Value', f'{CI}.Range("V6").Value = 100',
  f'V: {CI}.Range("U1").Value', f'{CI}.Range("U2").Formula = "=COUNTIF(V:V,"">0"")"', f'V: {CI}.Range("U2").Value', f'{CI}.Range("V9").Value = 2',
  f'V: {CI}.Range("U2").Value', f'{CI}.Range("U3").Formula = "=AVERAGEIF(A1:A5,""<>"",V1)"', f'V: {CI}.Range("U3").Value',
  f'{CI}.Range("V1").Value = 4', f'V: {CI}.Range("U3").Value', f'{CI}.Range("U4").Formula = "=SUMIFS(V1:V9,V1:V9,"">1"")"',
  f'V: {CI}.Range("U4").Value', f'{CI}.Range("V2").Value = 9', f'V: {CI}.Range("U4").Value', f'V: {CI}.Range("U1").Value')
T("TCond", "ci_dyn", *[x for cell, f, reads in [("W1", "=COUNTIF(A1:A24,G1:G3)", ["W1", "W3"]), ("X1", '=SUMIFS(B1:B24,C1:C24,{"x","y"})', ["X1", "Y1"]),
                                                ("Z1", "=SUMIF(A1:A24,G1:G3,B1:B24)", ["Z1", "Z3"]), ("AA1", "=SUM(COUNTIF(A1:A24,G1:G3))", ["AA1"]),
                                                ("AB1", "=MAXIFS(B1:B24,A1:A24,G1:G3)", ["AB1", "AB3"]),
                                                ("AC1", '=COUNTIF(A1:A24,{5;"apple"})', ["AC1", "AC2"])]
                       for x in [f'{CI}.Range("{cell}").Formula2 = {q(f)}', *[f'V: {CI}.Range("{r}").Value' for r in reads]]])
# a range argument that is not a reference, and arguments left out
T("TCond", "ci_entry", *[x for k, f in enumerate(['=SUMIF({1,2,3},">1")', '=COUNTIF(A1:A5*1,">1")', '=COUNTIF(IF(TRUE,{1,2,3}),">1")',
                                                   '=SUMIF(A1:A24,"x",{1,2,3})', "=SUMIFS(B1:B24,A1:A24)", '=COUNTIFS(A1:A24,">0",C1:C24)',
                                                   "=COUNTIF(A1:A24)"], 1)
                         for x in (f'E: {CI}.Range("AD{k}").Formula = {q(f)}', f'V: {CI}.Range("AD{k}").Value')])
WF = "WorksheetFunction"
CR = {k: f'{CI}.Range("{k}")' for k in ["A1:A24", "B1:B24", "C1:C24", "D1:D24", "A1:A23", "C1:C23", "A1:A5", "B1", "A2", "A:A", "G1:G3", "E1:E3", "F1:F3"]}
T("TCond", "ci_vba1", f'V: {WF}.CountIf({CR["A1:A24"]}, 5)', f'V: {WF}.CountIf({CR["A1:A24"]}, "5")',
  f'V: {WF}.SumIf({CR["A1:A24"]}, ">4", {CR["B1:B24"]})', f'V: {WF}.SumIfs({CR["B1:B24"]}, {CR["A1:A24"]}, ">0", {CR["C1:C24"]}, "x")',
  f'V: {WF}.CountIfs({CR["A1:A24"]}, "<>", {CR["C1:C24"]}, "y")', f'V: {WF}.AverageIf({CR["C1:C24"]}, "x", {CR["B1:B24"]})',
  f'E: x = {WF}.AverageIf({CR["A1:A24"]}, "nothing")', f'V: {WF}.MaxIfs({CR["B1:B24"]}, {CR["A1:A24"]}, "*")',
  f'V: {WF}.MinIfs({CR["B1:B24"]}, {CR["A1:A24"]}, "*")', f'V: {WF}.SumIf({CR["A1:A24"]}, DateSerial(2024, 1, 5), {CR["B1:B24"]})',
  f'V: {WF}.SumIf({CR["A1:A24"]}, True, {CR["B1:B24"]})', f"E: x = {WF}.CountIf(Array(1, 2, 3), 2)",
  f'V: {WF}.SumIf({CR["A1:A5"]}, "<>", {CR["B1"]})', f'E: x = {WF}.SumIfs({CR["B1:B24"]}, {CR["A1:A23"]}, ">0")',
  f'V: {WF}.SumIf({CR["A1:A24"]}, {CR["A2"]}, {CR["B1:B24"]})')
T("TCond", "ci_vba2", f'V: {WF}.CountIf({CR["A:A"]}, "")', f'V: {WF}.SumIf({CR["A1:A24"]}, Empty, {CR["B1:B24"]})',
  f'V: {WF}.SumIf({CR["A1:A24"]}, "apple*", {CR["B1:B24"]})', f'V: {WF}.AverageIfs({CR["B1:B24"]}, {CR["A1:A24"]}, "<>", {CR["C1:C24"]}, "y")',
  f'V: {WF}.SumIf({CR["A1:A24"]}, "", {CR["B1:B24"]})', f'V: {WF}.SumIf({CR["C1:C24"]}, "x", {CR["D1:D24"]})',
  f'V: {WF}.CountIf({CR["A1:A24"]}, {CR["G1:G3"]})', f'V: {WF}.CountIf({CR["A1:A24"]}, "<>" & 5)', f'V: {WF}.SumIf({CR["F1:F3"]}, "k", {CR["E1:E3"]})',
  f'E: x = {WF}.CountIfs({CR["A1:A24"]}, ">0", {CR["C1:C23"]}, "x")', f'V: Application.{WF}.CountIf({CR["A1:A24"]}, "apple")',
  f'V: {WF}.SumIf({CR["A1:A24"]}, 1234567890123457#, {CR["B1:B24"]})', f'V: {WF}.SumIf({CR["A1:A24"]}, CVErr(xlErrNA), {CR["B1:B24"]})',
  f'V: {WF}.SumIf({CR["A1:A24"]}, "<>", {CR["B1:B24"]})', f'V: {WF}.MaxIfs({CR["B1:B24"]}, {CR["A1:A24"]}, "nothing")')
TA("ci_more", "CI", "AE", CS("AE", ['">="', '"<="', '">a*z"', "1", '">FALSE"', '"<TRUE"', '"<>#N/A"', '"=TRUE"', '">=TRUE"', '"=*"', '"~5"',
                                    '"*5*"', '"<>*5*"', '"FALSE"']) + [(15, f'=COUNTIF(A1:A24,"={"a" * 255}")')], module="TCond")
# booleans and errors, in a test's own columns: AG to look in, AH the powers of 2
T("TCond", "ci_more2", f'{CI}.Range("AG1").Value = "abc"', f'{CI}.Range("AG2").Value = True', f'{CI}.Range("AG3").Value = 1',
  f'{CI}.Range("AG4").Value = "\'TRUE"', f'{CI}.Range("AG5").Value = False', f'{CI}.Range("AG6").Value = "\'#N/A"',
  f'{CI}.Range("AG7").Value = CVErr(xlErrNA)', f'{CI}.Range("AG8").Value = "\'-5"', f'{CI}.Range("AG9").Value = 5', "For k = 1 To 9",
  f"    {CI}.Cells(k, 34).Value = 2 ^ (k - 1)", "Next k",
  *[x for row, f in enumerate(["TRUE", "1", '">FALSE"', '"<>#N/A"', "5", '"<=TRUE"', '"<>TRUE"', "FALSE", '"<2"', '"=#N/A"', '"<>1"',
                               '"0"', '">#N/A"'], 1) for x in FA("CI", f"AF{row}", f"=SUMIF(AG1:AG9,{f},AH1:AH9)")])
# text that reads as a date or an amount of money, which regional settings read: in a cell looked in, in a criterion
T("TCond", "ci_regional", f'{CI}.Range("AJ1").Value = "\'1/2"', f'{CI}.Range("AJ2").Value = "\'$5"', f'{CI}.Range("AJ3").Value = 5',
  *FA("CI", "AK1", "=COUNTIF(AJ1:AJ3,5)"), *FA("CI", "AK2", '=COUNTIF(A1:A24,">1/5/2024")'))
# the range arguments Excel refuses as a formula is entered, and arguments left empty
T("TCond", "ci_entry2", *[x for k, f in enumerate(['=COUNTIF(5,">1")', '=COUNTIF("a","a")', '=COUNTIF(SUM(A1:A3),">1")', '=COUNTIF(-A1:A5,">1")',
                                                    "=COUNTIF(,5)", '=SUMIF(A1:A5,">1",)', "=COUNTIF(A1:A5,)"], 1)
                          for x in (f'E: {CI}.Range("AI{k}").Formula = {q(f)}', f'V: {CI}.Range("AI{k}").Value')])
SHEETS += [("CI", [8] * 30, CI_ROWS)]

# ------------------------------------------------------------------------------------------- group 2.3: lookups
# LK holds lookup tables: A sorted numbers (20 twice), B their names, C row numbers; E unsorted; H text keys (a number
# and TRUE among them); K mixed kinds; M sorted text; P sorted descending (80 twice); B40:K42 the first table lying
# down. A test writes its formulas to a column of its own (S on); a formula in row 13 or below has no row of A1:A10.
_LK = {}
for k in range(10):
    _LK[(k + 1, 1)], _LK[(k + 1, 2)], _LK[(k + 1, 3)] = [10, 20, 20, 30, 40, 50, 60, 70, 80, 90][k], f"{'abcdefghij'[k]}{[10, 20, 20, 30, 40, 50, 60, 70, 80, 90][k]}", k + 1
    _LK[(k + 1, 5)], _LK[(k + 1, 6)] = [30, 10, 50, 20, 40, 60, 5, 70, 15, 25][k], k + 1
    _LK[(k + 1, 11)], _LK[(k + 1, 12)] = [1, "x", 3, True, 5, None, 7, "10", 9, 11][k], k + 1
    _LK[(40, k + 2)], _LK[(41, k + 2)], _LK[(42, k + 2)] = _LK[(k + 1, 1)], _LK[(k + 1, 2)], k + 1
for k, v in enumerate(["apple", "Banana", "cherry", "a*b", "x?", "5", "date", "Apple", "applesauce", 5, True]):
    _LK[(k + 1, 8)], _LK[(k + 1, 9)] = v, k + 1
for k, v in enumerate(["apple", "banana", "cherry", "date", "fig", "grape", "kiwi", "lemon"]):
    _LK[(k + 1, 13)], _LK[(k + 1, 14)] = v, k + 1
for k, v in enumerate([90, 80, 80, 50, 40, 20, 10, 5]):
    _LK[(k + 1, 16)], _LK[(k + 1, 17)] = v, k + 1
LK_ROWS = [[_LK.get((r, c)) for c in range(1, 18)] for r in range(1, 43)]
LK = W("LK")


def TL(name, column, formulas, first=1):
    """Formulas written down a column of LK from row `first`, each value read."""
    TA(name, "LK", column, list(enumerate(formulas, first)), module="TLookup")


TL("lk_vexact", "S", ["=VLOOKUP(30,A1:C10,2,FALSE)", "=VLOOKUP(20,A1:C10,3,FALSE)", "=VLOOKUP(35,A1:C10,2,FALSE)",
                      '=VLOOKUP("banana",H1:I11,2,FALSE)', '=VLOOKUP("app*",H1:I11,2,FALSE)', '=VLOOKUP("a~*b",H1:I11,2,FALSE)',
                      '=VLOOKUP("?",H1:I11,2,FALSE)', "=VLOOKUP(5,H1:I11,2,FALSE)", '=VLOOKUP("5",H1:I11,2,FALSE)',
                      "=VLOOKUP(30,A1:C10,0,FALSE)", "=VLOOKUP(30,A1:C10,4,FALSE)", "=VLOOKUP(30,A1:C10,2,0)",
                      "=VLOOKUP(30,A1:C10,2.9,FALSE)", "=VLOOKUP(Z99,A1:C10,2,FALSE)", "=VLOOKUP(TRUE,H1:I11,2,FALSE)"])
TL("lk_vapprox", "T", ["=VLOOKUP(35,A1:C10,2,TRUE)", "=VLOOKUP(20,A1:C10,3,TRUE)", "=VLOOKUP(5,A1:C10,2,TRUE)", "=VLOOKUP(1000,A1:C10,3)",
                       "=VLOOKUP(35,A1:C10,2,1)", '=VLOOKUP("c",M1:N8,2,TRUE)', '=VLOOKUP("zzz",M1:N8,2)', '=VLOOKUP("Cherry",M1:N8,2)',
                       '=VLOOKUP("a",M1:N8,2)', "=VLOOKUP(90,A1:C10,3)", "=VLOOKUP(35,A1:C10,2,)", '=VLOOKUP("*",M1:N8,2)',
                       "=VLOOKUP(10,A1:C10,3,TRUE)", '=VLOOKUP("d",M1:N8,2,TRUE)', "=VLOOKUP(Z99,A1:C10,2,TRUE)"])
TL("lk_match", "U", ["=MATCH(30,A1:A10,0)", "=MATCH(20,A1:A10,0)", "=MATCH(20,A1:A10,1)", "=MATCH(20,A1:A10)", "=MATCH(35,A1:A10,1)",
                     "=MATCH(5,A1:A10,1)", "=MATCH(50,P1:P8,-1)", "=MATCH(45,P1:P8,-1)", "=MATCH(80,P1:P8,-1)", "=MATCH(100,P1:P8,-1)",
                     '=MATCH("b*",H1:H11,0)', '=MATCH("apple",H1:H11,0)', "=MATCH(30,A1:C10,0)", "=MATCH(30,A1:A10,2)",
                     "=MATCH(30,A1:A10,-0.5)"])
TL("lk_hlookup", "V", ["=HLOOKUP(30,B40:K42,2,FALSE)", "=HLOOKUP(35,B40:K42,3,TRUE)", "=HLOOKUP(30,B40:K42,4,FALSE)",
                       '=HLOOKUP("x",B40:K42,2,FALSE)', "=HLOOKUP(20,B40:K42,3,TRUE)", "=HLOOKUP(1000,B40:K42,3)", "=HLOOKUP(5,B40:K42,3)",
                       "=MATCH(30,B40:K40,0)", "=MATCH(35,B40:K40)", '=HLOOKUP("d*",B41:K42,2,FALSE)'])
TL("lk_xlookup", "W", ['=XLOOKUP(35,A1:A10,B1:B10,"none",-1)', '=XLOOKUP(35,A1:A10,B1:B10,"none",1)', "=XLOOKUP(20,A1:A10,C1:C10,,0,-1)",
                       '=XLOOKUP("app*",H1:H11,I1:I11,,2)', '=XLOOKUP("app*",H1:H11,I1:I11)', '=XLOOKUP(35,E1:E10,F1:F10,"none",-1)',
                       '=XLOOKUP(35,E1:E10,F1:F10,"none",1)', "=XLOOKUP(30,A1:A10,B1:B10,,0,2)", "=XLOOKUP(50,P1:P8,Q1:Q8,,0,-2)",
                       '=XLOOKUP(99,A1:A10,B1:B10,"none")', "=XLOOKUP(30,A1:A10,B1:C10)", "=XLOOKUP(30,A1:A9,B1:B10)",
                       "=XLOOKUP(20,A1:A10,C1:C10,,0,2)", '=XLOOKUP(25,A1:A10,C1:C10,"none",-1,-1)', '=XLOOKUP(20,A1:A10,C1:C10,"none",1,-1)'])
TL("lk_xmatch", "X", ["=XMATCH(30,A1:A10)", "=XMATCH(35,A1:A10,-1)", "=XMATCH(35,A1:A10,1)", "=XMATCH(20,A1:A10,0,-1)", '=XMATCH("b*",H1:H11,2)',
                      "=XMATCH(99,A1:A10)", "=XMATCH(35,E1:E10,1)", "=XMATCH(30,A1:A10,0,2)", "=XMATCH(20,A1:A10,0,2)", "=XMATCH(45,P1:P8,1,-2)",
                      '=XMATCH("APPLE",H1:H11)', "=XMATCH(5,H1:H11)", "=XMATCH(35,E1:E10,-1)", "=XMATCH(20,A1:A10,-1)", "=XMATCH(30,A1:C10)"])
TL("lk_lookup", "Y", ["=LOOKUP(35,A1:A10,B1:B10)", "=LOOKUP(35,A1:B10)", "=LOOKUP(35,B40:K41)", "=LOOKUP(5,A1:A10,B1:B10)", "=LOOKUP(20,A1:A10,C1:C10)",
                      '=LOOKUP("c",M1:M8,N1:N8)', "=LOOKUP(1000,A1:C10)", "=LOOKUP(35,A1:A10,C1:C5)", "=LOOKUP(90,A1:A10,B1:B10)"])
# what a value too long, and numbers off by their last bit, do: in the test's own columns, AL to look in, AM to give back
T("TLookup", "lk_edge", f'{LK}.Range("AL1").Value = 0.1 + 0.2', f'{LK}.Range("AL2").Value = 0.5', f'{LK}.Range("AL3").Value = "\'" & String(256, "a")',
  f'{LK}.Range("AM1").Value = 1', f'{LK}.Range("AM2").Value = 2', f'{LK}.Range("AM3").Value = 3',
  *[x for row, f in enumerate(["=VLOOKUP(0.3,AL1:AM2,2,FALSE)", "=VLOOKUP(0.3,AL1:AM2,2,TRUE)", "=MATCH(0.3,AL1:AL2,0)", "=XMATCH(0.3,AL1:AL2)",
                               f'=VLOOKUP("{"a" * 255}",AL1:AM3,2,FALSE)', f'=MATCH("{"a" * 256}",AL1:AL3,0)', "=VLOOKUP(AL3,AL1:AM3,2,FALSE)",
                               "=XLOOKUP(AL3,AL1:AL3,AM1:AM3)", '=VLOOKUP("",H1:I11,2,FALSE)', '=MATCH("",K1:K10,0)'], 1)
    for x in FA("LK", f"AK{row}", f)])
# approximate matches over unsorted data or mixed kinds: one formula a test, as each may be refused
for k, f in enumerate(["=VLOOKUP(35,E1:F10,2,TRUE)", "=VLOOKUP(1000,E1:F10,2,TRUE)", "=VLOOKUP(6,K1:L10,2,TRUE)", "=VLOOKUP(100,K1:L10,2,TRUE)",
                       "=LOOKUP(9.99E+307,E1:E10)", '=LOOKUP("zzzz",H1:H11)', "=MATCH(1000,E1:E10)", "=XLOOKUP(35,E1:E10,F1:F10,,-1,2)",
                       '=VLOOKUP("x",K1:L10,2,TRUE)', "=MATCH(0,E1:E10,-1)"], 1):
    T("TLookup", f"lk_unsorted{k}", *FA("LK", f"Z{k}", f))
# which functions work an expression out whole in a formula that is not a dynamic array (rows 13 on: no row of A1:A10)
TL("lk_whole", "AA", ["=MATCH(TRUE,A1:A10>25,0)", "=MATCH(1,INDEX((A1:A10=20)*(C1:C10=3),0),0)", "=LOOKUP(2,1/(E1:E10>20),F1:F10)",
                      "=INDEX(A1:A10*2,3)", "=XLOOKUP(TRUE,A1:A10>25,B1:B10)", "=XMATCH(TRUE,A1:A10>25)", "=VLOOKUP(30,A1:C10*1,3,FALSE)",
                      "=LOOKUP(2,1/(K1:K10<>\"\"),L1:L10)"], first=13)
TL("lk_choose", "AB", ['=CHOOSE(2,"a","b","c")', '=CHOOSE(2.9,"a","b","c")', '=CHOOSE(0,"a","b")', '=CHOOSE(4,"a","b")', "=SUM(CHOOSE(2,A1:A3,A4:A6))",
                       "=CHOOSE(1,A1:A10)", '=CHOOSE({1,2},"a","b")', "=SUM(CHOOSE({1,2},10,20))", '=COUNTIF(CHOOSE(1,A1:A10),">25")',
                       '=VLOOKUP("e40",CHOOSE({1,2},B1:B10,A1:A10),2,FALSE)', "=CHOOSE(1,A1:A10)", "=ROWS(CHOOSE(2,A1:A3,A1:A5))"])
TL("lk_range", "AC", ["=SUM(A1:INDEX(A1:A10,3))", "=SUM(INDEX(A1:A10,2):INDEX(A1:A10,4))", "=SUM(A1:INDEX(A:A,MATCH(40,A:A,0)))",
                      "=ROWS(A1:INDEX(A:A,5))", "=SUM(INDEX(A1:C10,2,1):INDEX(A1:C10,3,3))", "=COUNTA(A1:INDEX(B:B,3))",
                      "=SUM(INDEX(A1:A10,4):A2)", "=A1:INDEX(A1:A10,10)", "=SUM(A1:OFFSET(A1,2,0))", '=SUM(A1:INDIRECT("A3"))',
                      "=SUM(C1:INDEX(C1:C10,MATCH(30,A1:A10,0)))", "=SUM(INDEX(A1:A10,2):INDEX(C1:C10,3))"])
TL("lk_offset", "AD", ["=SUM(OFFSET(A1,1,0,3,1))", "=OFFSET(A1,2,1)", "=SUM(OFFSET(A1:A3,1,0))", "=OFFSET(A1,-1,0)", "=SUM(OFFSET(A1,0,0,COUNT(A:A),1))",
                       "=OFFSET(A1,0,0,0,1)", "=SUM(OFFSET(A1:B2,0,0,2))", "=ROWS(OFFSET(A1,0,0,5))", "=OFFSET(A1,1,0,2,1)", "=OFFSET(A1,1.7,0)",
                       "=SUM(OFFSET(A5,0,0,-2,1))", "=OFFSET(C10,1,0)", "=COLUMNS(OFFSET(A1,0,0,1,3))", "=SUM(OFFSET(AR!A1,0,0,3,1))"])
TL("lk_indirect", "AE", ['=INDIRECT("A4")', '=SUM(INDIRECT("A1:A3"))', '=INDIRECT("AR!A2")', '=INDIRECT("R4C1",FALSE)', '=INDIRECT("nosuch!A1")',
                         '=INDIRECT("A"&3)', '=INDIRECT("A1:A3")', '=INDIRECT("ZZZ1")', '=INDIRECT("")', '=INDIRECT("a4")', '=INDIRECT(" A4")',
                         '=COUNTIF(INDIRECT("A1:A10"),">25")', '=INDIRECT("R[1]C[-30]",FALSE)', '=SUM(INDIRECT("A:A"))', "=INDIRECT(B4)"])
T("TLookup", "lk_external", *FA("LK", "AF1", '=INDIRECT("[nosuch.xlsx]Sheet1!A1")'))
# cells OFFSET and INDIRECT read change: they are worked out again (the test's own cells, AH to AI)
T("TLookup", "lk_volatile", f'{LK}.Range("AH1").Value = 1', f'{LK}.Range("AH2").Value = 2', f'{LK}.Range("AH3").Value = 3',
  *FA("LK", "AG1", "=SUM(OFFSET(AH1,0,0,3,1))"), *FA("LK", "AG2", '=INDIRECT("AH"&AI1)'), f'{LK}.Range("AH2").Value = 20',
  f'V: {LK}.Range("AG1").Value', f'{LK}.Range("AI1").Value = 3', f'V: {LK}.Range("AG2").Value', f'{LK}.Range("AH3").Value = 30',
  f'V: {LK}.Range("AG2").Value', *FA("LK", "AG3", "=SUM(AH1:INDEX(AH1:AH5,AI1))"), f'{LK}.Range("AI1").Value = 2', f'V: {LK}.Range("AG3").Value',
  f'{LK}.Range("AH1").Value = 100', f'V: {LK}.Range("AG3").Value')
# what Excel refuses as the formula is entered
T("TLookup", "lk_entry", *[x for k, f in enumerate(["=OFFSET(5,1,1)", '=OFFSET("A1",1,1)', "=OFFSET(A1:A3*1,1,1)", "=VLOOKUP(1)", "=CHOOSE(1)",
                                                     "=XLOOKUP(1,A1:A10)", "=INDIRECT()"], 1)
                           for x in (f'E: {LK}.Range("AJ{k}").Formula = {q(f)}', f'V: {LK}.Range("AJ{k}").Value')])
T("TLookup", "lk_view", *[x for k, f in enumerate(["=HLOOKUP(30,B40:K42,2,FALSE)", "=LOOKUP(35,A1:A10,B1:B10)", "=XMATCH(30,A1:A10)",
                                                    "=CHOOSE(2,A1:A3,B1:B3)", "=OFFSET(A1,0,0,3,1)", "=OFFSET(A1,1,1)", "=SUM(OFFSET(A1,0,0,3,1))",
                                                    '=INDIRECT("A1")', "=A1:INDEX(A1:A10,3)", "=MATCH(TRUE,A1:A10>25,0)", "=INDEX(A1:A10*2,3)",
                                                    "=LOOKUP(2,1/(E1:E10>20),F1:F10)", '=VLOOKUP("e40",CHOOSE({1,2},B1:B10,A1:A10),2,FALSE)',
                                                    "=MATCH(A1:A3,A1:A10,0)", "=CHOOSE(A1:A3,1,2)"], 1)
                          for x in (f'{LK}.Range("AN{k}").Formula = {q(f)}', f'S: {LK}.Range("AN{k}").Formula2')])
T("TLookup", "lk_dyn", *[x for cell, f, reads in [("AO1", "=XLOOKUP(30,A1:A10,B1:C10)", ["AO1", "AP1"]), ("AQ1", "=OFFSET(A1,0,0,3,1)", ["AQ1", "AQ3"]),
                                                  ("AR1", '=INDIRECT("A2:A3")', ["AR1", "AR2"]), ("AS1", "=MATCH(TRUE,A1:A10>25,0)", ["AS1"]),
                                                  ("AT1", "=CHOOSE({1,2},A1:A3,C1:C3)", ["AT1", "AU3"]), ("AV1", "=XLOOKUP({30;50},A1:A10,B1:B10)", ["AV1", "AV2"]),
                                                  ("AW1", "=VLOOKUP(A1:A3,A1:C10,3,FALSE)", ["AW1", "AW3"])]
                         for x in [f'{LK}.Range("{cell}").Formula2 = {q(f)}', *[f'V: {LK}.Range("{r}").Value' for r in reads]]])
LR = {k: f'{LK}.Range("{k}")' for k in ["A1:C10", "A1:A10", "H1:I11", "H1:H11", "B40:K42", "B1:B10", "A4", "E1:E10", "P1:P8"]}
T("TLookup", "lk_vba1", f'V: {WF}.VLookup(30, {LR["A1:C10"]}, 2, False)', f'E: x = {WF}.VLookup(35, {LR["A1:C10"]}, 2, False)',
  f'V: {WF}.Match(35, {LR["A1:A10"]}, 1)', f'V: {WF}.Match("b*", {LR["H1:H11"]}, 0)', f'V: {WF}.Index({LR["A1:C10"]}, 4, 2)',
  f'V: {WF}.HLookup(30, {LR["B40:K42"]}, 2, False)', f'V: {WF}.XMatch(35, {LR["A1:A10"]}, -1)', f'V: {WF}.Lookup(35, {LR["A1:A10"]}, {LR["B1:B10"]})',
  f'V: {WF}.VLookup("banana", {LR["H1:I11"]}, 2, False)', f'V: {WF}.Choose(2, "a", "b")', f'E: x = {WF}.Match(5, {LR["A1:A10"]}, 1)',
  f'V: {WF}.VLookup({LR["A4"]}, {LR["A1:C10"]}, 2, False)', f'S: TypeName({WF}.Index({LR["A1:A10"]}, 3))', f'V: {WF}.Index({LR["A1:A10"]}, 3)',
  f'V: {WF}.XLookup(35, {LR["A1:A10"]}, {LR["B1:B10"]}, "none", 1)')
T("TLookup", "lk_vba2", f'v = {LR["A1:C10"]}.Value', f"V: {WF}.VLookup(30, v, 2, False)", f"V: {WF}.Match(30, Array(10, 20, 30), 0)",
  f"V: {WF}.Index(v, 4, 2)", f"V: {WF}.Match(25, Array(10, 20, 30))", f"E: x = {WF}.VLookup(30, Array(1, 2), 2, False)",
  f'V: {WF}.XMatch("b*", Array("a", "bb", "c"), 2)', f'V: {WF}.Lookup(2, Array(1, 2, 3), Array("x", "y", "z"))',
  f'V: {WF}.VLookup(DateSerial(2024, 1, 5), {LR["A1:C10"]}.Offset(0, 0), 2, True)', f'E: x = {WF}.Choose(3, "a", "b")',
  f'V: {WF}.Match(80, {LR["P1:P8"]}, -1)', f'V: {WF}.Match(True, Array(False, True), 0)')
# which of several equal values an approximate or a binary search lands on, and values of other kinds passed over
TL("lk_dups1", "AX", ["=MATCH(9,{1,9,9},1)", "=MATCH(5,{5,5,5,5,5},1)", "=MATCH(2,{1,2,2,2,2,2,2,2,2,3},1)", "=MATCH(5,{1,5,5,5,9,9,9,9,9,9,9,9},1)",
                      "=LOOKUP(5,{5,5,5,5,5})", "=VLOOKUP(5,{5,1;5,2;5,3},2,TRUE)", "=HLOOKUP(5,{5,5,5;1,2,3},2,TRUE)",
                      '=MATCH(6,{1,"x",3,TRUE,5,"y",7},1)', '=MATCH("c",{"a",1,"b",2,"d"},1)', "=MATCH(7,{1,3,5,7,7,7,7,7,9},1)",
                      "=MATCH(6,{1,3,5,5,5,5,9},1)"])
TL("lk_dups2", "AY", ["=MATCH(9,{9,9,1},-1)", "=MATCH(5,{5,5,5,5,5},-1)", "=MATCH(2,{3,2,2,2,2,2,2,2,2,1},-1)", "=MATCH(4,{9,8,5,5,5,3},-1)",
                      "=MATCH(5,{9,5,5,5,5,5,5,1},-1)", "=MATCH(7,{9,8,8,8,8,8,8,1},-1)", "=MATCH(8,{9,8,8,8,8,8,8,1},-1)",
                      '=MATCH(4,{9,"x",8,5,TRUE,3},-1)', "=MATCH(9,{9,8,7},-1)", "=MATCH(1,{9,8,7},-1)", "=MATCH(8,{9,8,7},-1)"])
TL("lk_dups3", "AZ", ["=XMATCH(5,{5,5,5,5,5},0,2)", "=XMATCH(5,{1,5,5,5,9},0,2)", "=XMATCH(6,{1,5,5,5,9},-1,2)", "=XMATCH(4,{1,5,5,5,9},1,2)",
                      "=XMATCH(5,{9,5,5,5,1},0,-2)", "=XMATCH(6,{9,5,5,5,1},1,-2)", "=XMATCH(4,{9,5,5,5,1},-1,-2)", "=XMATCH(5,{1,5,5,5,9},0,-1)",
                      "=XMATCH(6,{1,5,5,5,9},-1)", "=XMATCH(4,{1,5,5,5,9},1)", "=XMATCH(6,{1,5,5,5,9},-1,-1)", "=XMATCH(5,{1,2,5,5,5,5,5,5,9},0,2)",
                      "=XMATCH(3,{1,2,5,5,5,5,5,5,9},1,2)", "=XMATCH(7,{1,2,5,5,5,5,5,5,9},-1,2)"])
# a blank cell where a 0 or the next larger value is looked for (K6 is blank, K5 5, K7 7)
TL("lk_blank", "BA", ["=MATCH(0,K1:K10,0)", "=XMATCH(0,K1:K10)", "=XMATCH(-5,K5:K7,1)", "=XMATCH(6,K5:K7,-1)", "=VLOOKUP(0,K1:L10,2,FALSE)",
                      "=XLOOKUP(-5,K5:K7,L5:L7,,1)"])
SHEETS += [("LK", [8] * 60, LK_ROWS)]
# ------------------------------------------------------------------- group 2.4: rounding, dates, text, the rest
# Values are read as Value2: Excel gives a cell a date or currency format as some formulas are entered (wd_formats
# checks which), and Value would then hand VBA a Date or a Currency.
def FV(sheet, cell, formula, numbers=False):
    """Write a formula and read its value; with numbers, as a number to the 12 digits a cell shows (an error is
    ERR13), for answers found by trial, whose last digits are Excel's own."""
    return [f'{W(sheet)}.Range("{cell}").Formula = {q(formula)}', f'{"N" if numbers else "V"}: {W(sheet)}.Range("{cell}").Value2']


def TF(module, name, sheet, column, formulas, first=1, numbers=False, setup=()):
    """Formulas written down a column of a sheet from row `first`, each value read."""
    T(module, name, *setup, *[x for row, f in enumerate(formulas, first) for x in FV(sheet, f"{column}{row}", f, numbers)])


EMPTY_TEXT = q("=" + chr(34) * 2)  # ="" in VBA
# --- rounding and arithmetic: RD's A1:A5 hold 2, "3", TRUE, a blank and 5
TF("TRound", "rd_up", "RD", "H", ["=ROUNDUP(3.2,0)", "=ROUNDUP(-3.2,0)", "=ROUNDUP(3.14159,3)", "=ROUNDUP(31415.92654,-2)", "=ROUNDUP(0.1+0.2,1)",
                                  "=ROUNDUP(2.5,)", "=ROUNDUP(1.23,1.9)", "=ROUNDUP(1.23,-0.5)", '=ROUNDUP("2.1",0)', "=ROUNDUP(TRUE,0)",
                                  "=ROUNDUP(123.456,-5)", "=ROUNDUP(4.35*100,0)", "=ROUNDUP(1.005,2)", "=ROUNDUP(-0.0000001,6)", "=ROUNDUP(0.5,-1)"])
TF("TRound", "rd_down", "RD", "I", ["=ROUNDDOWN(3.7,0)", "=ROUNDDOWN(-3.7,0)", "=ROUNDDOWN(3.14159,3)", "=ROUNDDOWN(31415.92654,-2)",
                                    "=ROUNDDOWN(0.3-0.1,1)", "=TRUNC(8.9)", "=TRUNC(-8.9)", "=TRUNC(3.14159,2)", "=TRUNC(1234.5,-2)",
                                    "=ROUNDDOWN(4.35*100,0)", "=TRUNC(0.1*3,1)", "=ROUNDDOWN(3-1E-15,0)", "=TRUNC(-0.5)", '=TRUNC("abc")',
                                    "=ROUNDDOWN(10/3,14)"])
TF("TRound", "rd_mround", "RD", "J", ["=MROUND(10,3)", "=MROUND(-10,-3)", "=MROUND(1.3,0.2)", "=MROUND(5,-2)", "=MROUND(7.5,5)", "=MROUND(2.5,5)",
                                      "=MROUND(5,0)", "=MROUND(0,5)", "=MROUND(1.15,0.1)", "=MROUND(-7.5,-5)", "=MROUND(6.05,0.1)", '=MROUND(10,"3")',
                                      "=MROUND(25,10)", "=MROUND(-25,10)", "=MROUND(0.3,0.1)"])
TF("TRound", "rd_ceiling", "RD", "K", ["=CEILING(2.5,1)", "=CEILING(-2.5,-2)", "=CEILING(-2.5,2)", "=CEILING(1.5,0.1)", "=CEILING(0.234,0.01)",
                                       "=CEILING(2.5,-2)", "=CEILING(2.5,0)", "=CEILING(4.35*100,1)", "=CEILING(-4.1,-1)", "=CEILING(-4.1,1)",
                                       "=CEILING(0,5)", "=CEILING(7,2.5)", "=CEILING(0.3,0.1)", "=CEILING(10,3)", "=CEILING(-10,3)"])
TF("TRound", "rd_floor", "RD", "L", ["=FLOOR(3.7,2)", "=FLOOR(-2.5,-2)", "=FLOOR(-2.5,2)", "=FLOOR(1.58,0.1)", "=FLOOR(0.234,0.01)", "=FLOOR(2.5,-2)",
                                     "=FLOOR(2.5,0)", "=FLOOR(0,0)", "=FLOOR(0.3,0.1)", "=FLOOR(-0.3,-0.1)", "=FLOOR(10,3)", "=FLOOR(-10,3)",
                                     "=FLOOR(7,2.5)", "=FLOOR(4.35*100,1)", "=FLOOR(-10,-3)"])
TF("TRound", "rd_math", "RD", "M", ["=CEILING.MATH(24.3,5)", "=CEILING.MATH(6.7)", "=CEILING.MATH(-8.1,2)", "=CEILING.MATH(-5.5,2,-1)",
                                    "=CEILING.MATH(5.5,-2)", "=FLOOR.MATH(24.3,5)", "=FLOOR.MATH(6.7)", "=FLOOR.MATH(-8.1,2)", "=FLOOR.MATH(-5.5,2,-1)",
                                    "=CEILING.PRECISE(-4.1,-2)", "=FLOOR.PRECISE(-3.2,-1)", "=ISO.CEILING(-4.6)", "=CEILING.MATH(0.3,0.1)",
                                    "=FLOOR.MATH(5,0)", "=CEILING.PRECISE(4.3,0)"])
TF("TRound", "rd_mod", "RD", "N", ["=MOD(3,2)", "=MOD(-3,2)", "=MOD(3,-2)", "=MOD(-3,-2)", "=MOD(5,0)", "=MOD(0.3,0.1)", "=MOD(5.1,1)", "=MOD(2^50,3)",
                                   "=MOD(1E+15,7)", "=MOD(-0.5,1)", "=MOD(10,2.5)", "=QUOTIENT(5,2)", "=QUOTIENT(-5,2)", "=QUOTIENT(5,0)",
                                   "=QUOTIENT(4.35*100,1)"])
TF("TRound", "rd_math2", "RD", "O", ["=SIGN(-2.5)", "=SIGN(0)", "=POWER(2,10)", "=POWER(-8,1/3)", "=POWER(0,0)", "=SQRT(16)", "=SQRT(-1)", "=EXP(1)",
                                     "=LN(0)", "=LOG(100)", "=LOG(8,2)", "=LOG10(0.001)", "=PI()", "=EVEN(1.5)", "=ODD(2)"])
TF("TRound", "rd_math3", "RD", "P", ["=PRODUCT(2,3,4)", "=PRODUCT(A1:A5)", '=PRODUCT("2",3)', "=PRODUCT(A4)", "=EVEN(-1.5)", "=ODD(-2)", "=ODD(0)",
                                     "=EVEN(0)", "=LN(EXP(2))", "=LOG(10,1)", "=LOG(-1)", "=POWER(0,-1)", "=EXP(710)", "=SQRT(0.1+0.2)", '=SIGN("x")'])
TF("TRound", "rd_more", "RD", "Q", ["=MOD(-7,2.5)", "=MOD(7,-2.5)", "=MOD(1E+20,3)", "=QUOTIENT(7.9,2.1)", "=MROUND(1E+15+1,2)", "=ROUNDUP(1E+300,-299)",
                                    "=CEILING(1E+300,1E+299)", "=FLOOR(-7,-2)", "=CEILING(-7,-2)", "=EVEN(1E+300)", "=PRODUCT(1E+200,1E+200)",
                                    "=TRUNC(1E+16+1)", "=MOD(10,1E-300)", "=ODD(2.0000001)", "=CEILING.MATH(-5.5,-2,1)"])

# --- dates: DT's A1:A3 hold holidays, 1, 15 and 6 January 2024 (a Monday, a Monday, a Saturday)
TF("TWDate", "wd_date", "DT", "H", ["=DATE(2024,1,5)", "=DATE(2024,13,1)", "=DATE(2024,1,0)", "=DATE(2024,-1,1)", "=DATE(1900,2,29)", "=DATE(1900,3,1)",
                                    "=DATE(1900,1,0)", "=DATE(1900,1,-1)", "=DATE(0,1,1)", "=DATE(99,1,1)", "=DATE(1899,12,31)", "=DATE(10000,1,1)",
                                    "=DATE(-1,1,1)", "=DATE(2024.9,1.9,5.9)", "=DATE(2024,1,-0.5)"])
TF("TWDate", "wd_parts", "DT", "I", ["=YEAR(45296)", "=MONTH(45296)", "=DAY(45296.9)", "=YEAR(60)", "=MONTH(60)", "=DAY(60)", "=DAY(0)", "=MONTH(0)",
                                     "=YEAR(0)", "=YEAR(-1)", "=YEAR(2958466)", '=DAY("x")', "=YEAR(TRUE)", "=DAY(59.99999999)", "=MONTH(61)"])
TF("TWDate", "wd_weekday", "DT", "J", ["=WEEKDAY(45296)", "=WEEKDAY(45296,2)", "=WEEKDAY(45296,3)", "=WEEKDAY(45296,11)", "=WEEKDAY(45296,12)",
                                       "=WEEKDAY(45296,13)", "=WEEKDAY(45296,14)", "=WEEKDAY(45296,15)", "=WEEKDAY(45296,16)", "=WEEKDAY(45296,17)",
                                       "=WEEKDAY(45296,4)", "=WEEKDAY(0)", "=WEEKDAY(1)", "=WEEKDAY(60)", "=WEEKDAY(-1)"])
TF("TWDate", "wd_eomonth", "DT", "K", ["=EOMONTH(DATE(2024,1,31),1)", "=EOMONTH(DATE(2024,1,15),0)", "=EOMONTH(DATE(2024,1,15),-1)",
                                       "=EOMONTH(DATE(2024,1,15),1.9)", "=EOMONTH(DATE(2024,1,15),-1.9)", "=EOMONTH(45296.7,0)", "=EOMONTH(1,1)",
                                       "=EOMONTH(0,0)", "=EOMONTH(DATE(1900,1,1),-1)", "=EDATE(DATE(2024,1,31),1)", "=EDATE(DATE(2024,3,31),-1)",
                                       "=EDATE(DATE(2024,2,29),12)", "=EDATE(45296.5,1)", "=EDATE(-1,1)", "=EDATE(DATE(1900,1,31),1)"])
TF("TWDate", "wd_datedif", "DT", "L", ['=DATEDIF(DATE(2020,1,15),DATE(2024,1,14),"y")', '=DATEDIF(DATE(2020,1,15),DATE(2024,1,14),"m")',
                                       '=DATEDIF(DATE(2020,1,15),DATE(2024,1,14),"d")', '=DATEDIF(DATE(2024,1,31),DATE(2024,3,1),"md")',
                                       '=DATEDIF(DATE(2015,1,31),DATE(2015,3,1),"md")', '=DATEDIF(DATE(2020,5,15),DATE(2024,2,10),"ym")',
                                       '=DATEDIF(DATE(2020,5,15),DATE(2024,2,10),"yd")', '=DATEDIF(DATE(2024,3,1),DATE(2024,1,1),"d")',
                                       '=DATEDIF(DATE(2024,1,1),DATE(2024,1,1),"m")', '=DATEDIF(DATE(2024,1,1),DATE(2024,3,1),"x")',
                                       '=DATEDIF(DATE(2024,1,1),DATE(2024,3,1),"M")', '=DATEDIF(DATE(2023,2,28),DATE(2024,2,29),"y")',
                                       '=DATEDIF(DATE(2024,2,29),DATE(2025,2,28),"y")', '=DATEDIF(DATE(2024,1,31),DATE(2024,2,29),"m")',
                                       '=DATEDIF(DATE(2023,12,25),DATE(2024,1,5),"yd")'])
TF("TWDate", "wd_datedif2", "DT", "M", ['=DATEDIF(DATE(1988,6,22),DATE(2012,5,11),"yd")', '=DATEDIF(DATE(2023,3,1),DATE(2024,2,29),"yd")',
                                        '=DATEDIF(DATE(2024,3,15),DATE(2025,3,10),"yd")', '=DATEDIF(DATE(2023,3,15),DATE(2024,3,10),"yd")',
                                        '=DATEDIF(DATE(2024,2,29),DATE(2025,2,28),"yd")', '=DATEDIF(DATE(2024,2,29),DATE(2025,3,1),"yd")',
                                        '=DATEDIF(DATE(2023,1,31),DATE(2023,3,1),"md")', '=DATEDIF(DATE(2024,1,30),DATE(2024,3,1),"md")',
                                        '=DATEDIF(DATE(2024,5,31),DATE(2024,7,1),"md")', '=DATEDIF(DATE(2024,1,15),DATE(2024,2,10),"md")',
                                        '=DATEDIF(45296.9,45297.1,"d")', '=DATEDIF(DATE(2024,12,31),DATE(2025,1,1),"md")',
                                        '=DATEDIF(DATE(2023,12,31),DATE(2024,3,1),"md")', '=DATEDIF(DATE(2024,1,31),DATE(2025,3,1),"ym")',
                                        '=DATEDIF(DATE(2023,2,28),DATE(2024,2,28),"yd")'])
TF("TWDate", "wd_workday", "DT", "N", ["=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31))", "=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31),A1:A3)",
                                       "=NETWORKDAYS(DATE(2024,1,31),DATE(2024,1,1))", "=NETWORKDAYS(DATE(2024,1,6),DATE(2024,1,7))",
                                       "=WORKDAY(DATE(2024,1,5),1)", "=WORKDAY(DATE(2024,1,5),-1)", "=WORKDAY(DATE(2024,1,6),0)",
                                       "=WORKDAY(DATE(2024,1,1),10,A1:A3)", "=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),7)",
                                       '=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),"0000011")', "=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),11)",
                                       '=WORKDAY.INTL(DATE(2024,1,5),1,"1111111")', '=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),"000001")',
                                       "=WORKDAY(DATE(2024,1,5),1.9)", "=NETWORKDAYS(DATE(2024,1,1)+0.5,DATE(2024,1,2))"])
TF("TWDate", "wd_workday2", "DT", "O", ["=WORKDAY(DATE(2024,1,5),-5,A1:A3)", "=WORKDAY.INTL(DATE(2024,1,5),3,7)", '=WORKDAY.INTL(DATE(2024,1,5),3,"0000110")',
                                        "=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,1),A1:A3)", "=WORKDAY(DATE(2024,1,5),0,A1:A3)",
                                        "=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31),{45292,45306})", "=WORKDAY(DATE(2024,1,5),1,B1)",
                                        "=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),1,A1:A3)", "=WORKDAY.INTL(DATE(2024,1,5),-3,2)",
                                        "=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),18)", "=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),8)",
                                        '=WORKDAY("x",1)', "=NETWORKDAYS(-1,5)", "=WORKDAY(DATE(2024,1,5),100000000)",
                                        "=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31),A1:A4)"])
TF("TWDate", "wd_yearfrac", "DT", "P", ["=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1))", "=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),1)",
                                        "=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),2)", "=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),3)",
                                        "=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),4)", "=YEARFRAC(DATE(2023,1,31),DATE(2023,2,28),0)",
                                        "=YEARFRAC(DATE(2023,1,31),DATE(2023,2,28),4)", "=YEARFRAC(DATE(2023,6,15),DATE(2025,3,10),1)",
                                        "=YEARFRAC(DATE(2024,7,1),DATE(2024,1,1))", "=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),5)",
                                        "=YEARFRAC(DATE(2023,12,31),DATE(2024,12,31),1)", "=YEARFRAC(DATE(2024,2,29),DATE(2025,2,28),0)",
                                        "=YEARFRAC(DATE(2023,3,1),DATE(2024,2,29),1)", "=YEARFRAC(DATE(2023,2,28),DATE(2024,2,29),0)",
                                        "=YEARFRAC(DATE(2024,1,31),DATE(2024,3,31),0)"])
TF("TWDate", "wd_yearfrac2", "DT", "Q", ["=YEARFRAC(DATE(2023,1,1),DATE(2024,1,1),1)", "=YEARFRAC(DATE(2024,1,1),DATE(2025,1,1),1)",
                                         "=YEARFRAC(DATE(2023,3,1),DATE(2024,3,1),1)", "=YEARFRAC(DATE(2024,3,1),DATE(2025,3,1),1)",
                                         "=YEARFRAC(DATE(2023,6,1),DATE(2024,5,31),1)", "=YEARFRAC(DATE(2020,2,29),DATE(2024,2,29),1)",
                                         "=YEARFRAC(DATE(2023,2,1),DATE(2023,3,1),1)", "=YEARFRAC(DATE(2024,2,1),DATE(2024,3,1),1)",
                                         "=YEARFRAC(DATE(2023,12,1),DATE(2024,3,1),1)", "=YEARFRAC(DATE(2024,1,1),DATE(2024,1,1),1)",
                                         "=YEARFRAC(DATE(2023,6,15),DATE(2024,6,15),1)", "=YEARFRAC(DATE(2024,2,28),DATE(2024,3,1),0)",
                                         "=YEARFRAC(DATE(2024,2,29),DATE(2024,3,31),0)", "=YEARFRAC(DATE(2023,2,28),DATE(2023,3,31),0)",
                                         "=YEARFRAC(DATE(2024,1,30),DATE(2024,2,29),0)"])
TF("TWDate", "wd_days360", "DT", "R", ["=DAYS360(DATE(2024,1,30),DATE(2024,2,1))", "=DAYS360(DATE(2024,1,31),DATE(2024,3,31))",
                                       "=DAYS360(DATE(2024,2,29),DATE(2024,3,31))", "=DAYS360(DATE(2024,1,31),DATE(2024,3,31),TRUE)",
                                       "=DAYS360(DATE(2024,3,31),DATE(2024,1,31))", "=DAYS360(DATE(2023,2,28),DATE(2023,3,31))",
                                       "=DAYS360(DATE(2024,1,15),DATE(2024,2,29))", "=DAYS(DATE(2024,3,1),DATE(2024,1,1))", "=DAYS(45296.9,45290.1)",
                                       "=DAYS(1,0)", '=DAYS("x",1)', "=DAYS360(DATE(2024,2,28),DATE(2024,2,29))", "=DAYS360(DATE(2023,1,31),DATE(2023,2,28),FALSE)",
                                       "=DAYS360(DATE(2023,1,31),DATE(2023,2,28),TRUE)", "=DAYS360(DATE(2024,1,1),DATE(2024,12,31))"])
TF("TWDate", "wd_time", "DT", "S", ["=TIME(12,0,0)", "=TIME(25,0,0)", "=TIME(0,90,0)", "=TIME(0,0,-1)", "=TIME(-1,0,0)", "=TIME(12,-30,0)", "=HOUR(0.75)",
                                    "=MINUTE(0.75+1/1440)", "=SECOND(TIME(1,2,3))", "=HOUR(45296.999999)", "=SECOND(0.5+0.4/86400)",
                                    "=SECOND(0.5+0.6/86400)", "=HOUR(-0.5)", '=MINUTE("x")', "=TIME(32768,0,0)"])
TF("TWDate", "wd_week", "DT", "T", ["=WEEKNUM(DATE(2024,1,1))", "=WEEKNUM(DATE(2024,1,6))", "=WEEKNUM(DATE(2024,1,7))", "=WEEKNUM(DATE(2024,1,7),2)",
                                    "=WEEKNUM(DATE(2024,12,31),21)", "=ISOWEEKNUM(DATE(2024,12,30))", "=ISOWEEKNUM(DATE(2021,1,3))",
                                    "=WEEKNUM(DATE(2024,1,1),11)", "=WEEKNUM(DATE(2024,1,1),3)", "=WEEKNUM(DATE(2023,1,1),2)", "=WEEKNUM(DATE(2023,1,2),2)",
                                    "=WEEKNUM(0)", "=WEEKNUM(DATE(2024,12,31))", "=WEEKNUM(DATE(2024,1,5),15)", "=ISOWEEKNUM(DATE(2024,1,1))"])
# the number format Excel gives a General cell as a formula is entered
T("TWDate", "wd_formats", *[x for k, f in enumerate(["=DATE(2024,1,5)", "=TODAY()", "=NOW()", "=TIME(12,0,0)", "=EDATE(45296,1)", "=EOMONTH(45296,0)",
                                                      "=WORKDAY(45296,1)", "=DATE(2024,1,5)+1", "=YEAR(45296)", "=A1", "=A1+1", "=PMT(0.05,10,1000)",
                                                      "=DATE(2024,1,5)-DATE(2024,1,1)", "=DAYS(45296,45290)", "=MAX(A1:A3)"], 1)
                            for x in (f'{W("DT")}.Range("G{k}").Formula = {q(f)}', f'S: {W("DT")}.Range("G{k}").NumberFormat')])
T("TWDate", "wd_text", *FV("DT", "G20", '=YEAR("2024-01-05")'))

# --- text: TT's A1:A4 hold "a", a blank, "c" and 5, B1:C2 "x", "y", "z" and ="", D1:D4 letters outside ASCII
TT_SET = [f'{W("TT")}.Range("C2").Formula = {EMPTY_TEXT}']
TF("TWText", "tx_find", "TT", "H", ['=FIND("b","abcb")', '=FIND("B","abcb")', '=FIND("b","abcb",3)', '=FIND("","abc")', '=FIND("","abc",4)',
                                    '=FIND("","abc",5)', '=FIND("a","abc",0)', '=FIND("*","a*b")', '=SEARCH("B","abcb")', '=SEARCH("b?","abcb")',
                                    '=SEARCH("c*","abcb")', '=SEARCH("~*","a*b")', '=SEARCH("x","abc")', '=SEARCH("","abc",3)', "=FIND(1,12)"])
TF("TWText", "tx_subst", "TT", "I", ['=SUBSTITUTE("a-b-c","-","+")', '=SUBSTITUTE("a-b-c","-","+",2)', '=SUBSTITUTE("a-b-c","-","+",3)',
                                     '=SUBSTITUTE("a-b-c","-","+",0)', '=SUBSTITUTE("aaa","aa","b")', '=SUBSTITUTE("aaa","aa","b",2)',
                                     '=SUBSTITUTE("abc","","x")', '=SUBSTITUTE("ABC","b","x")', "=SUBSTITUTE(12345,3,9)", '=REPLACE("abcdef",2,3,"X")',
                                     '=REPLACE("abc",5,1,"X")', '=REPLACE("abc",0,1,"X")', '=REPLACE("abc",2,-1,"X")', '=REPLACE("abc",2,0,"X")',
                                     '=SUBSTITUTE("a-b-c","-","+",1.9)'])
TF("TWText", "tx_join", "TT", "J", ['=TEXTJOIN(",",TRUE,A1:A4)', '=TEXTJOIN(",",FALSE,A1:A4)', '=TEXTJOIN({"-","+"},TRUE,"a","b","c")',
                                    '=TEXTJOIN("",TRUE,B1:C2)', '=TEXTJOIN(", ",TRUE,"",1,TRUE)', '=REPT("ab",3)', '=REPT("ab",0)', '=REPT("ab",-1)',
                                    '=REPT("ab",2.9)', '=EXACT("abc","ABC")', '=EXACT(1,"1")', '=PROPER("hello wORLD")',
                                    "=PROPER(\"it's 2nd-hand o'neil\")", "=PROPER(TRUE)", '=TEXTJOIN(",",TRUE,#N/A)'], setup=TT_SET)
TF("TWText", "tx_code", "TT", "K", ["=CHAR(65)", '=CODE("A")', '=CODE("abc")', '=CODE("")', "=CHAR(0)", "=CHAR(256)", "=CHAR(233)", "=CODE(D1)",
                                    "=UNICHAR(8364)", "=UNICODE(D2)", '=CLEAN("a"&CHAR(9)&"b")', '=T("abc")', "=T(5)", "=N(TRUE)", '=N("5")'])
TF("TWText", "tx_misc", "TT", "L", ['=VALUE("1,234.5")', '=VALUE("abc")', '=VALUE("50%")', '=VALUE(" 12 ")', "=T(A2)", "=N(A1)", "=CHAR(65.9)",
                                    "=UNICHAR(0)", '=UNICODE("")', "=LEN(1/3)", '=EXACT("","")', '=CLEAN(CHAR(31)&"x")', "=LOWER(TRUE)", "=PROPER(D3)",
                                    "=N(A4)"])
TF("TWText", "tx_more", "TT", "M", ['=TEXTJOIN(",",FALSE,B1:C2)', '=TEXTJOIN(",",TRUE)', "=TEXTJOIN(A1,TRUE,B1:C1)", '=SEARCH("a","Banana",3)',
                                    '=FIND("na","banana",-1)', '=SUBSTITUTE("banana","a","o",3)', '=REPLACE(12345,2,2,"")', '=REPT("-",32768)',
                                    '=LEN(REPT("ab",16000))', "=UNICODE(D4)", "=UNICHAR(65.5)", '=PROPER("ABC-DEF")', "=CHAR(10)=CHAR(10)",
                                    '=SEARCH("?","")'], setup=TT_SET)
T("TWText", "tx_code2", *FV("TT", "N1", "=CODE(D4)"))
T("TWText", "tx_clean", *FV("TT", "N2", "=CLEAN(CHAR(127))"))

# --- logic, information, statistics: IN's A1:A10 hold 10, 20, 20, 30, "x", TRUE, a blank, 40, 5 and =""; B1:B3 1, #N/A, 3
IN_SET = [f'{W("IN")}.Range("A10").Formula = {EMPTY_TEXT}', f'{W("IN")}.Range("B2").Value = CVErr(xlErrNA)']
TF("TInfo", "in_ifs", "IN", "H", ["=IFS(FALSE,1,TRUE,2)", "=IFS(FALSE,1)", '=IFS(1,"a")', '=IFS("x",1)', '=IFS(0,1,"TRUE",2)', '=SWITCH(2,1,"a",2,"b")',
                                  '=SWITCH(3,1,"a",2,"b")', '=SWITCH(3,1,"a",2,"b","other")', '=SWITCH("A","a",1,2)', '=SWITCH(1,"1",1,2)',
                                  '=IFNA(#N/A,"none")', '=IFNA(1/0,"none")', "=IFNA(5,0)", "=IFS(#N/A,1,TRUE,2)", "=SWITCH(#N/A,1,2,3)"])
TF("TInfo", "in_is", "IN", "I", ["=ISERROR(1/0)", "=ISERR(NA())", "=ISNA(NA())", "=ISLOGICAL(TRUE)", "=ISNONTEXT(A7)", "=ISEVEN(2.5)", "=ISODD(-3)",
                                 '=ISEVEN("x")', "=ISREF(A1)", "=ISREF(1)", "=ERROR.TYPE(1/0)", "=ERROR.TYPE(5)", '=TYPE("x")', "=TYPE(A7)",
                                 "=TYPE({1,2})"], setup=IN_SET)
TF("TInfo", "in_large", "IN", "J", ["=COUNTBLANK(A1:A10)", "=COUNTBLANK(A1:B3)", "=LARGE(A1:A10,1)", "=LARGE(A1:A10,2)", "=LARGE(A1:A10,4)",
                                    "=SMALL(A1:A10,1)", "=LARGE(A1:A10,0)", "=LARGE(A1:A10,7)", "=LARGE(A1:A10,1.5)", "=SMALL({3,1,2},2)",
                                    "=LARGE(B1:B3,1)", "=LARGE(5,1)", '=LARGE("5",1)', '=SMALL(A1:A10,"2")', "=COUNTBLANK(A7)"], setup=IN_SET)
TF("TInfo", "in_rank", "IN", "K", ["=RANK(20,A1:A10)", "=RANK(20,A1:A10,1)", "=RANK.EQ(30,A1:A10)", "=RANK.AVG(20,A1:A10)", "=RANK(25,A1:A10)",
                                   '=RANK("20",A1:A10)', "=RANK(TRUE,A1:A10)", "=MEDIAN(A1:A10)", "=MEDIAN(1,2,3,4)", "=MEDIAN(B1:B3)",
                                   '=MEDIAN("3",TRUE)', "=MEDIAN(A5)", "=RANK(5,A1:A10,-1)", "=RANK.AVG(10,A1:A10,1)", '=MEDIAN({1,2,"3"})'],
   setup=IN_SET)
TF("TInfo", "in_stat", "IN", "L", ["=STDEV(A1:A10)", "=STDEV.S(A1:A10)", "=STDEVP(A1:A10)", "=STDEV.P(A1:A10)", "=VAR(A1:A10)", "=VAR.P(A1:A10)",
                                   "=STDEV(5)", "=MODE(A1:A10)", "=MODE(1,2,3)", "=PERCENTILE(A1:A10,0.25)", "=PERCENTILE.EXC(A1:A10,0.25)",
                                   "=QUARTILE(A1:A10,1)", "=QUARTILE.EXC(A1:A10,3)", "=PERCENTILE(A1:A10,1.5)", "=VAR.S({0.1,0.2,0.3})"], setup=IN_SET)
TF("TInfo", "in_stat2", "IN", "M", ["=MODE(3,1,1,3)", "=MODE.SNGL(A1:A10)", "=PERCENTILE.INC(A1:A10,0)", "=PERCENTILE.INC(A1:A10,1)",
                                    "=PERCENTILE.EXC(A1:A10,0.1)", "=QUARTILE.INC(A1:A10,4)", "=QUARTILE(A1:A10,5)", "=QUARTILE.EXC(A1:A10,0)", "=VAR(1)",
                                    '=STDEV(1,2,"3")', "=STDEV(A5,1,2)", "=VAR.P(5)", "=STDEVP({1,2,3,4})", "=PERCENTILE(A1:A10,0.4)", "=MODE(B1:B3)"],
   setup=IN_SET)
# which functions work an expression out whole in a formula that is not a dynamic array (rows 13 on: no row of A1:A10)
TF("TInfo", "in_whole", "IN", "N", ["=LARGE(A1:A4*2,1)", "=SMALL(A1:A4*2,1)", "=MEDIAN(A1:A4*2)", "=STDEV(A1:A4*2)", "=PERCENTILE(A1:A4*2,0.5)",
                                    "=MODE(A1:A4*2)", "=PRODUCT(A1:A4*2)", '=TEXTJOIN(",",TRUE,A1:A4&"x")', "=TYPE(A1:A2)", "=NPV(0.1,A1:A4*2)",
                                    "=VAR(A1:A4*2)", "=QUARTILE(A1:A4*2,1)", "=RANK(40,A1:A4)", "=ISREF(A1:A4)"], first=13)
T("TInfo", "in_whole_irr", *FV("IN", "N30", "=IRR(A1:A4-25)"))
# the variance, from a sum of squares or from the mean: where the two part
TF("TInfo", "in_var", "IN", "R", ["=STDEV({0.1,0.2,0.3})", "=VAR.P({0.1,0.2,0.3})", "=STDEV.P({0.1,0.2,0.3})", "=VAR({100000001,100000002,100000003})",
                                  "=VAR({1.1,2.2,3.3})", "=STDEV({1E+15,1E+15,1E+15+2})", "=VAR({0.3,0.1,0.2})", "=STDEV({1,2,3,4,5,6,7,8,9,10.1})",
                                  "=VAR.P({1E+8,1E+8+1})", "=STDEV({123456789.123,123456789.456})"])

# --- finance: FI's A1:A6 hold -1000, 300, 400, 500, a blank and "x"; B1:B4 dates, C1:C4 the amounts on them
TF("TFin", "fi_pmt", "FI", "H", ["=PMT(0.05/12,360,200000)", "=PMT(0,12,1200)", "=PMT(0.05/12,360,200000,0,1)", "=PMT(0.05,10,-1000,500)",
                                 "=PMT(0.05,0,1000)", "=IPMT(0.05/12,1,360,200000)", "=PPMT(0.05/12,1,360,200000)", "=IPMT(0.05/12,1,360,200000,0,1)",
                                 "=IPMT(0.05/12,361,360,200000)", "=PPMT(0,3,12,1200)", "=IPMT(0,3,12,1200)", "=PMT(-1,10,100)", "=PMT(0.05,10.5,1000)",
                                 "=PPMT(0.05/12,2.5,360,200000)", "=IPMT(0.1,2,3,1000,0,1)"])
TF("TFin", "fi_pv", "FI", "I", ["=PV(0.05/12,360,-1073.64)", "=PV(0,10,-100)", "=FV(0.05/12,120,-100)", "=FV(0,10,-100,-1000)", "=FV(0.05,10,-100,-1000,1)",
                                "=NPER(0.05/12,-1073.64,200000)", "=NPER(0,-100,1000)", "=NPER(0.05,-10,1000)", "=NPER(0.05,-100,1000,0,1)",
                                "=PV(0.05,10,-100,0,1)", "=FV(-0.5,2,0,-100)", "=NPER(0,0,1000)", "=PV(0.05,0,-100)", '=FV(0.05,10,-100,"x")',
                                "=PV(-1,10,100)"])
TF("TFin", "fi_npv", "FI", "J", ["=NPV(0.1,A1:A4)", "=NPV(0.1,-1000,300,400,500)", "=NPV(0,1,2,3)", "=NPV(0.1,A1:A6)", "=NPV(-1,1,2)", '=NPV(0.1,"5",1)',
                                 "=XNPV(0.1,C1:C4,B1:B4)", "=XNPV(0.1,C1:C3,B1:B4)", "=XNPV(0,C1:C4,B1:B4)", "=XNPV(0.1,{-1000,500},{45292,45000})",
                                 "=XNPV(-1,C1:C4,B1:B4)", "=NPV(0.1,TRUE,1)", "=XNPV(0.1,C1:C4,B1:B4+0.5)", "=NPV(0.1,{1,2,3})",
                                 "=XNPV(0.1,{100},{45292})"])
TF("TFin", "fi_irr", "FI", "K", ["=IRR(A1:A4)", "=IRR(A1:A4,0.5)", "=IRR({-100,110})", "=IRR({-1000,100,100,100,100,1100},-0.5)", "=IRR(A1:A6)",
                                 "=IRR({-1,0,0,0,1.5})", "=IRR({-500,100,200,300})", "=IRR({-100,10,10,110},0.5)", "=IRR({-50,-50,30,30,60})"], numbers=True)
TF("TFin", "fi_irr_err", "FI", "L", ["=IRR({100,110})", "=IRR({-100})", "=IRR(B1:B4)", "=IRR({0,0})", '=IRR({100,"x",0})'])
# found by trial: Excel stops within its tolerance, and its digits depend on its search (one each, as MacroPress stops at them)
for k, f in enumerate(["=IRR({-100,230,-132},0.25)", "=IRR({-100,230,-132})", "=IRR({-100,110},-1)", "=XIRR(C1:C4,B1:B4)", "=XIRR(C1:C4,B1:B4,0.5)", "=XIRR({-100,110},{45292,45658})",
                       "=RATE(360,-1073.64,200000)", "=RATE(10,-100,1000)", "=RATE(10,-120,1000)", "=RATE(10,-120,1000,0,1)", "=RATE(48,-200,8000)",
                       "=XIRR({100,110},{45292,45658})", "=RATE(4,-100,1000)", "=XIRR({-100,110},{45658,45292})", "=XIRR(C1:C3,B1:B4)",
                       "=RATE(0,-100,1000)", "=XIRR({-100,110},{45292,45292})"], 1):
    T("TFin", f"fi_trial{k}", *FV("FI", f"O{k}", f, numbers=True))
TF("TFin", "fi_dep", "FI", "M", ["=DB(1000000,100000,6,1,7)", "=DB(1000000,100000,6,2,7)", "=DB(1000000,100000,6,7,7)", "=DB(1000000,100000,6,8,7)",
                                 "=DB(10000,1000,5,1)", "=DDB(2400,300,10,1)", "=DDB(2400,300,10,10)", "=DDB(2400,300,10,1,1.5)", "=SLN(30000,7500,10)",
                                 "=SLN(30000,7500,0)", "=SYD(30000,7500,10,1)", "=SYD(30000,7500,10,11)", "=DB(1000,0,5,1)", "=DDB(2400,3000,10,1)",
                                 "=DB(1000,100,0.5,1)"])

# --- SUBTOTAL and AGGREGATE: each test its own sheet, as rows are hidden. A2:A9 hold the powers of 2 (which rows
# counted shows in the sum), B2:B9 x and y in turn, D1:D6 3, "x", TRUE, a blank, 5 and 1
def SB(k):
    return W(f"SB{k}")


def sb_read(k, *cells):
    return [f'V: {SB(k)}.Range("{c}").Value2' for c in cells]


def sb_write(k, *formulas, column="H"):
    return [f'{SB(k)}.Range("{column}{row}").Formula = {q(f)}' for row, f in enumerate(formulas, 1)]


T("TSub", "sb_manual", *sb_write(1, "=SUBTOTAL(9,A2:A9)", "=SUBTOTAL(109,A2:A9)", "=SUBTOTAL(2,A2:A9)", "=SUBTOTAL(103,A1:A9)", "=SUBTOTAL(104,A2:A9)",
                                 "=SUM(H1:H2)"),
  *sb_read(1, "H1", "H2", "H3", "H4"), f'{SB(1)}.Rows("3:4").Hidden = True', *sb_read(1, "H1", "H2", "H3", "H4", "H5", "H6"),
  f'{SB(1)}.Rows("9:9").Hidden = True', *sb_read(1, "H5"), f'{SB(1)}.Rows("3:9").Hidden = False', *sb_read(1, "H2", "H5"))
T("TSub", "sb_filter", *sb_write(2, "=SUBTOTAL(9,A2:A9)", "=SUBTOTAL(109,A2:A9)", "=SUM(A2:A9)", "=SUBTOTAL(3,B2:B9)"),
  f'{SB(2)}.Range("A1:B9").AutoFilter 2, "x"', *sb_read(2, "H1", "H2", "H3", "H4"), f'{SB(2)}.Rows("4:4").Hidden = True', *sb_read(2, "H1", "H2"),
  f"{SB(2)}.ShowAllData", *sb_read(2, "H1", "H2"), f'S: {SB(2)}.Rows(4).Hidden', f'{SB(2)}.Rows("6:6").Hidden = True', *sb_read(2, "H1", "H2"))
T("TSub", "sb_filter2", f'{SB(3)}.Range("A12").Value = 1000', *sb_write(3, "=SUBTOTAL(9,A2:A12)", "=SUBTOTAL(109,A2:A12)"),
  f'{SB(3)}.Rows("4:4").Hidden = True', f'{SB(3)}.Rows("12:12").Hidden = True', *sb_read(3, "H1", "H2"), f'{SB(3)}.Range("A1:B9").AutoFilter 2, "x"',
  f'S: {SB(3)}.Rows(4).Hidden', f'S: {SB(3)}.Rows(12).Hidden', *sb_read(3, "H1", "H2"), f'{SB(3)}.Rows("5:5").Hidden = False', *sb_read(3, "H1", "H2"),
  f'{SB(3)}.Rows("12:12").Hidden = False', *sb_read(3, "H1"), f'{SB(3)}.AutoFilterMode = False', *sb_read(3, "H1", "H2"))
T("TSub", "sb_nested", *sb_write(4, "=SUBTOTAL(9,A2:A5)", "=SUBTOTAL(9,A2:A5)*2", "=AGGREGATE(9,0,A2:A5)", "=SUM(A2:A5)", "=1+SUBTOTAL(109,A6:A9)",
                                 column="C"),
  *sb_write(4, "=SUBTOTAL(9,C1:C5)", "=SUBTOTAL(9,C1)", "=SUBTOTAL(9,C2)", "=SUBTOTAL(9,C3)", "=SUBTOTAL(9,C5)", "=AGGREGATE(9,0,C1:C5)",
            "=AGGREGATE(9,4,C1:C5)", "=SUM(C1:C5)", "=SUBTOTAL(9,C4,C1)", "=SUBTOTAL(9,H1)", '=SUBTOTAL(9,IF(TRUE,C1:C5))', "=SUBTOTAL(9,C1:C5,C1:C5)"),
  *sb_read(4, *[f"H{k}" for k in range(1, 13)]))
T("TSub", "sb_fns", *sb_write(5, *[f"=SUBTOTAL({n},D1:D6)" for n in range(1, 12)], "=SUBTOTAL(0,D1:D6)", "=SUBTOTAL(12,D1:D6)", "=SUBTOTAL(9.7,D1:D6)",
                              "=SUBTOTAL(9,D1:D6,A2:A3)"),
  *sb_read(5, *[f"H{k}" for k in range(1, 16)]))
T("TSub", "sb_agg", f'{SB(6)}.Range("A10").Formula = "=1/0"', f'{SB(6)}.Range("A11").Formula = "=SUBTOTAL(9,A2:A3)"', f'{SB(6)}.Rows("3:3").Hidden = True',
  *sb_write(6, "=AGGREGATE(9,0,A2:A11)", "=AGGREGATE(9,2,A2:A11)", "=AGGREGATE(9,3,A2:A11)", "=AGGREGATE(9,6,A2:A11)", "=AGGREGATE(9,7,A2:A11)",
            "=AGGREGATE(9,5,A2:A9)", "=AGGREGATE(14,6,A2:A11,2)", '=AGGREGATE(15,6,A2:A9/(B2:B9="x"),1)', '=AGGREGATE(15,6,A2:A9/(B2:B9="y"),2)',
            "=AGGREGATE(12,6,A2:A11)", "=AGGREGATE(16,6,A2:A9,0.5)", "=AGGREGATE(9,8,A2:A9)", "=AGGREGATE(20,0,A2:A9)", "=AGGREGATE(4,1,A2:A9)",
            "=AGGREGATE(14,6,A2:A9,0)"),
  *sb_read(6, *[f"H{k}" for k in range(1, 16)]))
T("TSub", "sb_agg2", f'{SB(7)}.Rows("3:3").Hidden = True',
  *sb_write(7, "=AGGREGATE(14,5,A2:A9,8)", "=AGGREGATE(14,1,A2:A9*1,8)", "=AGGREGATE(14,4,A2:A9*1,8)", "=AGGREGATE(1,0,A2:A9)", "=AGGREGATE(2,0,D1:D6)",
            "=AGGREGATE(3,0,D1:D6)", "=AGGREGATE(6,0,D1:D6)", "=AGGREGATE(13,0,A2:A9)", "=AGGREGATE(17,0,A2:A9,1)", "=AGGREGATE(18,0,A2:A9,0.5)",
            "=AGGREGATE(19,0,A2:A9,3)", "=AGGREGATE(7,0,A2:A9)", "=AGGREGATE(14,6,{1,5,3},1)", "=AGGREGATE(9,1,A2:A9,D1:D6)", "=AGGREGATE(14,6,A2:A9,{1,2})"),
  *sb_read(7, *[f"H{k}" for k in range(1, 16)]))
T("TSub", "sb_cols", f'{SB(8)}.Range("A12:H12").Value = Array(1, 2, 4, 8, 16, 32, 64, 128)', f'{SB(8)}.Columns("C:C").Hidden = True',
  *sb_write(8, "=SUBTOTAL(109,A12:H12)", "=AGGREGATE(9,5,A12:H12)", "=SUBTOTAL(9,A2:A9)", column="J"), *[f'V: {SB(8)}.Range("J{k}").Value2' for k in (1, 2, 3)])
T("TSub", "sb_entry", *[x for k, f in enumerate(["=SUBTOTAL(9,{1,2})", "=SUBTOTAL(9,1)", "=SUBTOTAL(9)", "=AGGREGATE(9,0,{1,2})", "=AGGREGATE(14,6,{1,2,3},1)",
                                                  "=SUBTOTAL(9,A2:A9*1)", "=SUBTOTAL(A1,A2:A9)"], 1)
                        for x in (f'E: {SB(9)}.Range("H{k}").Formula = {q(f)}', f'V: {SB(9)}.Range("H{k}").Value2')])
T("TSub", "sb_view", *[x for k, f in enumerate(["=SUBTOTAL(9,A2:A9)", '=AGGREGATE(15,6,A2:A9/(B2:B9="x"),1)', "=ROUNDUP(A2:A9,0)", "=LARGE(A2:A9*2,1)",
                                                 "=MEDIAN(A2:A9*2)", '=TEXTJOIN(",",TRUE,A2:A9&"x")', "=NPV(0.1,A2:A9*2)", "=DATE(2024,A2:A9,1)",
                                                 "=EOMONTH(A2:A9,0)", "=IRR(A2:A9-25)", "=SMALL(A2:A9,{1,2})", "=COUNTBLANK(A2:A9)"], 1)
                       for x in (f'{SB(10)}.Range("H{k}").Formula = {q(f)}', f'S: {SB(10)}.Range("H{k}").Formula2')])
# what the first answers left open
TF("TRound", "rd_modlimit", "RD", "R", ["=MOD(1E+8,1)", "=MOD(2^27,1)", "=MOD(2^27+0.5,1)", "=MOD(1E+9,1)", "=MOD(2^31,1)", "=MOD(1E+10,3)",
                                        "=MOD(1E+11,3)", "=MOD(1E+12,3)", "=MOD(1E+13,3)", "=MOD(1E+14,3)", "=MOD(2^40,3)", "=MOD(2^46,3)",
                                        "=MOD(2^47,3)", "=MOD(2^48,3)", "=MOD(2^49,3)"])
TF("TRound", "rd_modlimit2", "RD", "S", ["=MOD(2^48,1)", "=MOD(2^48-1,1)", "=MOD(2^48+0.5,1)", "=MOD(2^49-1,2)", "=MOD(5,2^-30)", "=MOD(1,1E-14)",
                                         "=MOD(1,2^-48)", "=MOD(1,2^-47)", "=MOD(-(2^48),1)", "=MOD(2^48,-1)", "=MOD(1E+300,1E+290)",
                                         "=MOD(2^47*3+1,3)", "=MOD(2^48*3-1,3)", "=MOD(2^48*3,3)", "=MOD(2^48*3+1,3)"])
TF("TWDate", "wd_datedif3", "DT", "U", ['=DATEDIF(DATE(1989,6,22),DATE(2012,5,11),"yd")', '=DATEDIF(DATE(2024,2,29),DATE(2028,2,28),"yd")',
                                        '=DATEDIF(DATE(2024,2,29),DATE(2028,3,1),"yd")', '=DATEDIF(DATE(2023,6,22),DATE(2024,5,11),"yd")',
                                        '=DATEDIF(DATE(2020,3,1),DATE(2023,2,28),"yd")', '=DATEDIF(DATE(2019,3,1),DATE(2024,2,29),"yd")',
                                        '=DATEDIF(DATE(2020,1,31),DATE(2023,3,1),"md")', '=DATEDIF(DATE(2020,2,29),DATE(2021,2,28),"y")',
                                        '=DATEDIF(DATE(2020,2,29),DATE(2021,3,1),"y")', '=DATEDIF(DATE(2020,2,29),DATE(2021,2,28),"md")',
                                        '=DATEDIF(DATE(2024,1,31),DATE(2024,3,30),"ym")', '=DATEDIF(DATE(2024,3,31),DATE(2024,4,30),"m")',
                                        '=DATEDIF(DATE(1990,6,22),DATE(2012,5,11),"yd")', '=DATEDIF(DATE(2023,1,15),DATE(2024,3,10),"yd")',
                                        '=DATEDIF(DATE(2024,1,15),DATE(2025,3,10),"yd")'])
TF("TWDate", "wd_datedif4", "DT", "V", ['=DATEDIF(DATE(2020,2,29),DATE(2024,2,28),"yd")', '=DATEDIF(DATE(2020,2,29),DATE(2023,3,1),"yd")',
                                        '=DATEDIF(DATE(2021,3,1),DATE(2024,2,29),"yd")', '=DATEDIF(DATE(2021,12,31),DATE(2024,12,30),"yd")',
                                        '=DATEDIF(DATE(2024,12,31),DATE(2026,12,30),"yd")', '=DATEDIF(DATE(2023,3,1),DATE(2024,3,1),"yd")',
                                        '=DATEDIF(DATE(2024,2,28),DATE(2025,2,27),"yd")', '=DATEDIF(DATE(2023,2,28),DATE(2024,2,27),"yd")',
                                        '=DATEDIF(DATE(2024,3,1),DATE(2025,2,28),"yd")', '=DATEDIF(DATE(2022,3,1),DATE(2024,2,29),"md")',
                                        '=DATEDIF(DATE(2024,3,31),DATE(2024,5,1),"md")', '=DATEDIF(DATE(2024,1,29),DATE(2024,3,1),"md")',
                                        '=DATEDIF(DATE(2023,1,29),DATE(2023,3,1),"md")', '=DATEDIF(DATE(2023,1,29),DATE(2023,3,1),"m")',
                                        '=DATEDIF(1,60,"d")'])
# the functions that came from the Analysis ToolPak, given a range in a formula that is not a dynamic array (row 2 of A1:A3)
T("TWDate", "wd_atp1", *[x for f in ["=EOMONTH(A1:A3,0)", "=EDATE(A1:A3,1)", "=WORKDAY(A1:A3,1)", "=NETWORKDAYS(A1:A3,A2)", "=YEARFRAC(A1:A3,A2)",
                                      "=WEEKNUM(A1:A3)", "=DATEDIF(A1:A3,A3,\"d\")"]
                         for x in (f'{W("DT")}.Range("W2").Formula = {q(f)}', f'V: {W("DT")}.Range("W2").Value2', f'S: {W("DT")}.Range("W2").Formula2')])
T("TWDate", "wd_atp2", *[x for f in ["=DAYS(A1:A3,A2)", "=ISOWEEKNUM(A1:A3)", "=YEAR(A1:A3)", "=EOMONTH(A1:A3+0,0)", "=SUM(EOMONTH(A1:A3,0))",
                                      "=EOMONTH({45292,45306},0)", "=NETWORKDAYS(A2,A3,A1:A3)"]
                         for x in (f'{W("DT")}.Range("X2").Formula = {q(f)}', f'V: {W("DT")}.Range("X2").Value2', f'S: {W("DT")}.Range("X2").Formula2')])
T("TRound", "rd_atp", *[x for f in ["=MROUND(A1:A5,2)", "=QUOTIENT(A1:A5,2)", "=ISEVEN(A1:A5)", "=ISODD(A1:A5)", "=ROUND({1.5,2.5},0)", "=LEN({\"ab\",\"c\"})",
                                     "=SUM(MROUND(A1:A5,2))"]
                        for x in (f'{W("RD")}.Range("T5").Formula = {q(f)}', f'V: {W("RD")}.Range("T5").Value2', f'S: {W("RD")}.Range("T5").Formula2')])
TF("TInfo", "in_more", "IN", "O", ["=ISEVEN(TRUE)", "=ISODD(TRUE)", "=ISEVEN(A7)", '=ISEVEN("2")', "=ISODD(-2.5)", "=N(A1:A3)", '=T(A5:A6)',
                                   "=ERROR.TYPE(#NULL!)", "=ERROR.TYPE(#SPILL!)", "=TYPE(#N/A)", "=TYPE(TRUE)", "=ISNONTEXT(#N/A)", "=ISLOGICAL(A6)",
                                   "=ISERR(1/0)", '=IFNA("",1)'], setup=IN_SET)
T("TInfo", "in_entry", *[x for k, f in enumerate(["=IFS(TRUE)", "=SWITCH(1,2)", "=ROUNDUP(1)", "=DATE(1,2)", "=COUNTBLANK({1,2})", "=RANK(1,{1,2})",
                                                  "=LARGE({1,2})"], 1)
                         for x in (f'E: {W("IN")}.Range("P{k}").Formula = {q(f)}', f'V: {W("IN")}.Range("P{k}").Value2')])
T("TInfo", "in_entry2", *[x for k, f in enumerate(["=NPV(0.1)", "=PMT(0.1,2)", "=COUNTBLANK(A1:A2*1)", "=RANK(1,A1:A2*1)", "=XNPV(0.1,{1,2},{1;2})",
                                                   "=TEXTJOIN(\",\",TRUE)", "=AGGREGATE(9,0)"], 1)
                          for x in (f'E: {W("IN")}.Range("Q{k}").Formula = {q(f)}', f'V: {W("IN")}.Range("Q{k}").Value2')])
TF("TFin", "fi_more", "FI", "N", ["=XNPV(-0.5,C1:C4,B1:B4)", "=XNPV(0.0001,C1:C4,B1:B4)", "=XNPV(1E-10,C1:C4,B1:B4)", '=XNPV(0.1,{100,"x"},{45292,45300})',
                                  "=XNPV(0.1,C1:C4,B1:B4)-C1", "=NPV(0.1,A5)", "=NPV(0.1,{-1,0,0,0,1.5})", "=PMT(0.1,10,0)", "=PV(0.1,10,0,1000)", "=NPER(-0.1,-100,1000)",
                                  "=FV(0.05,-1,100)", "=PMT(0.05,-10,1000)", "=PV(1E-20,10,-100)", "=PMT(1E-300,10,1000)", "=DB(1000,100,5,6,6)"])
TF("TRound", "rd_modlimit3", "RD", "U", ["=MOD(1E+12,1)", "=MOD(2^40,1)", "=MOD(2^40-1,1)", "=MOD(2^40+1,1)", "=MOD(1.1E+12,1)", "=MOD(2E+12,1)",
                                         "=MOD(5E+11,1)", "=MOD(2^41,1)", "=MOD(2^39,1)", "=MOD(-(2^40),1)", "=MOD(3*2^40-3,3)", "=MOD(3*2^40,3)",
                                         "=MOD(2^40-0.5,1)", "=MOD(1,1/(2^40-1))", "=MOD(1,2^-40)"])
TF("TWDate", "wd_atp3", "DT", "Y", ["=EOMONTH(TRUE,0)", "=EDATE(TRUE,1)", "=WEEKNUM(TRUE)", "=YEARFRAC(TRUE,2)", "=NETWORKDAYS(TRUE,10)", "=WORKDAY(TRUE,1)",
                                    "=EOMONTH(45296,TRUE)", "=MROUND(TRUE,1)", "=QUOTIENT(TRUE,1)", "=ISOWEEKNUM(TRUE)", '=DATEDIF(TRUE,2,"d")', "=DAYS(TRUE,0)",
                                    '=EOMONTH("45296",0)', "=EOMONTH(B1,0)", "=WEEKDAY(TRUE)"])
T("TWDate", "wd_atp4", *[x for f in ["=NETWORKDAYS.INTL(A1:A3,A2)", "=WORKDAY.INTL(A1:A3,1)", "=DAYS360(A1:A3,A2)", "=N(A1:A3)", "=T(A1:A3)", "=TYPE(A1:A2)",
                                      "=ERROR.TYPE(A1:A3)"]
                         for x in (f'{W("DT")}.Range("Z2").Formula = {q(f)}', f'V: {W("DT")}.Range("Z2").Value2', f'S: {W("DT")}.Range("Z2").Formula2')])
# the format Excel gives a General cell as a formula is entered, in the shapes formulas take (A1:A3 hold dates)
T("TWDate", "wd_formats2", *[x for k, f in enumerate(["=IPMT(0.1,1,10,1000)", "=PPMT(0.1,1,10,1000)", "=PV(0.1,10,-100)", "=FV(0.1,10,-100)", "=NPV(0.1,1,2)",
                                                       "=NPER(0.1,-100,1000)", "=IRR({-100,110})", "=XNPV(0.1,{1,2},{45292,45300})", "=DATE(2024,1,5)*1",
                                                       "=1+DATE(2024,1,5)", "=IF(TRUE,DATE(2024,1,5),0)", "=TODAY()-A1", "=DATE(2024,1,5)+TIME(1,0,0)",
                                                       "=TIME(1,0,0)+1", "=DATE(2024,1,5)-1"], 1)
                             for x in (f'{W("DT")}.Range("AA{k}").Formula = {q(f)}', f'S: {W("DT")}.Range("AA{k}").NumberFormat')])
T("TWDate", "wd_formats3", *[x for k, f in enumerate(["=ROUND(DATE(2024,1,5),0)", "=MAX(DATE(2024,1,5),1)", '=DATE(2024,1,5)&""', "=-DATE(2024,1,5)",
                                                       "=(DATE(2024,1,5))", "=DATE(2024,1,5)+A1", "=A1-A2", "=A1+A2", "=SUM(A1:A3)", "=A1*1",
                                                       "=IFERROR(DATE(2024,1,5),0)", "=TODAY()+1", "=NOW()-TODAY()", "=DATE(2024,1,5)+B1", "=PMT(0.1,10,1000)*2"], 1)
                             for x in (f'{W("DT")}.Range("AB{k}").Formula = {q(f)}', f'S: {W("DT")}.Range("AB{k}").NumberFormat')])
T("TWDate", "wd_formats4", f'{W("DT")}.Range("AC1:AC4").NumberFormat = "0.00"', f'{W("DT")}.Range("AC5").NumberFormat = "@"',
  *[x for k, f in enumerate(["=DATE(2024,1,5)", "=PMT(0.1,10,1000)", "=TIME(1,0,0)", "=A1", "=DATE(2024,1,5)"], 1)
    for x in (f'{W("DT")}.Range("AC{k}").Formula = {q(f)}', f'S: {W("DT")}.Range("AC{k}").NumberFormat')],
  f'V: {W("DT")}.Range("AC5").Value', f'{W("DT")}.Range("AC6").Formula2 = "=DATE(2024,1,5)"', f'S: {W("DT")}.Range("AC6").NumberFormat',
  f'{W("DT")}.Range("AC7").FormulaR1C1 = "=DATE(2024,1,5)"', f'S: {W("DT")}.Range("AC7").NumberFormat', f'{W("DT")}.Range("AC8").Value = "=DATE(2024,1,5)"',
  f'S: {W("DT")}.Range("AC8").NumberFormat')
TF("TRound", "rd_modlimit4", "RD", "V", ["=MOD(1.2E+12,1)", "=MOD(1.3E+12,1)", "=MOD(1.4E+12,1)", "=MOD(1.5E+12,1)", "=MOD(1.6E+12,1)",
                                         "=MOD(1.7E+12,1)", "=MOD(1.8E+12,1)", "=MOD(1.9E+12,1)", "=MOD(1.65E+12,1)", "=MOD(1.75E+12,1)",
                                         "=MOD(1.85E+12,1)", "=MOD(1.95E+12,1)", "=MOD(1.5*2^40,1)", "=MOD(1.25E+12,1)", "=MOD(1.45E+12,1)"])
FMT5 = ["=SLN(30000,7500,10)", "=SYD(30000,7500,10,1)", "=DB(10000,1000,5,1)", "=DDB(2400,300,10,1)", "=RATE(10,-120,1000)",
        "=XIRR({-100,110},{45292,45658})", "=PMT(0.1,10,1000)+1", "=-PMT(0.1,10,1000)", "=ROUND(PMT(0.1,10,1000),2)", "=IRR({-100,110})*100",
        "=MIN(DATE(2024,1,5),45300)", "=AVERAGE(A1:A3)", "=ABS(DATE(2024,1,5))", "=INT(NOW())", "=CHOOSE(1,DATE(2024,1,5))"]
FMT6 = ["=MAX(1,DATE(2024,1,5))", "=SUM(DATE(2024,1,5),1)", "=DATE(2024,1,5)+0.5", "=TIME(1,0,0)+TIME(2,0,0)", "=NOW()+1", "=TODAY()-1",
        "=DATE(2024,1,5)/1", '=DATEDIF(A1,TODAY(),"d")', '=TEXT(TODAY(),"yyyy")', "=ROUNDUP(DATE(2024,1,5),0)", "=EDATE(TODAY(),1)",
        "=DATE(2024,1,5)-TIME(1,0,0)", "=TIME(1,0,0)-DATE(2024,1,5)", "=1-DATE(2024,1,5)", "=DATE(YEAR(A1),MONTH(A1)+1,1)"]
FMT7 = ["=NPV(0.1,1,2)+0", "=FV(0.1,10,-100)*1", "=PV(0.1,10,-100)-1", "=IFNA(DATE(2024,1,5),0)", "=MEDIAN(DATE(2024,1,5))", "=ROUND(TODAY(),0)",
        "=TRUNC(NOW())", "=MOD(NOW(),1)", "=NOW()-INT(NOW())", "=TIME(1,0,0)*24", "=HOUR(NOW())", "=IRR({-100,110})+0", "=-IRR({-100,110})",
        "=ROUND(IRR({-100,110}),2)", "=PMT(0.1,10,1000)/12"]
FMT8 = ["=YEAR(TODAY())", "=MONTH(TODAY())", "=DAY(TODAY())", "=WEEKDAY(TODAY())", "=EOMONTH(TODAY(),0)", "=NETWORKDAYS(A1,TODAY())",
        "=WORKDAY(TODAY(),5)", "=WEEKNUM(TODAY())", "=YEARFRAC(A1,TODAY())", "=DAYS(TODAY(),A1)", "=ROUNDDOWN(NOW(),0)", "=ISOWEEKNUM(TODAY())",
        "=MINUTE(NOW())", "=CEILING(DATE(2024,1,5),1)", "=EOMONTH(A1,0)"]
for name, column, formulas in [("wd_formats5", "AD", FMT5), ("wd_formats6", "AE", FMT6), ("wd_formats7", "AF", FMT7), ("wd_formats8", "AG", FMT8)]:
    T("TWDate", name, *[x for k, f in enumerate(formulas, 1)
                        for x in (f'{W("DT")}.Range("{column}{k}").Formula = {q(f)}', f'S: {W("DT")}.Range("{column}{k}").NumberFormat')])
SHEETS += [("RD", [8] * 22, [[2], ["3"], [True], [None], [5]]),
           ("DT", [10] * 36, [[(d("2024-01-01"), "date")], [(d("2024-01-15"), "date")], [(d("2024-01-06"), "date")]]),
           ("TT", [10] * 16, [["a", "x", "y", "é"], [None, "z", None, "€"], ["c", None, None, "ÉCOLE élève"], [5, None, None, "ā"]]),
           ("IN", [8] * 16, [[10, 1], [20, None], [20, 3], [30], ["x"], [True], [None], [40], [5]]),
           ("FI", [10] * 16, [[-1000, (d("2024-01-01"), "date"), -1000], [300, (d("2024-06-01"), "date"), 300],
                              [400, (d("2025-01-01"), "date"), 400], [500, (d("2025-07-01"), "date"), 500], [], ["x"]])]
SB_ROWS = [["K", "G", None, 3]] + [[2**k, "xy"[k % 2], None, ["x", True, None, 5, 1][k] if k < 5 else None] for k in range(8)]
SHEETS += [(f"SB{k}", [8] * 12, SB_ROWS) for k in range(1, 11)]
# ------------------------------------------------------------------------------------- group 2.5: from VBA
# VB's A1:A5 hold 1 to 5, B1:B5 a to e, C1:C3 dates, D1:D2 1.25 and 2.5; VB2's A1 100. Which names VBA reaches is
# asked late-bound (an Object), where a name Excel does not have is error 438, not a compile error that would stop
# the module.
VB_NAMES = """ABS AGGREGATE AND AVERAGE AVERAGEIF AVERAGEIFS CEILING CEILING.MATH CEILING.PRECISE CHAR CHOOSE CLEAN CODE
    COLUMN COLUMNS CONCAT CONCATENATE COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS DATE DATEDIF DAY DAYS DAYS360 DB DDB EDATE
    EOMONTH ERROR.TYPE EVEN EXACT EXP FIND FLOOR FLOOR.MATH FLOOR.PRECISE FV HLOOKUP HOUR IF IFERROR IFNA IFS INDEX
    INDIRECT INT IPMT IRR ISBLANK ISERR ISERROR ISEVEN ISLOGICAL ISNA ISNONTEXT ISNUMBER ISO.CEILING ISODD ISOWEEKNUM
    ISREF ISTEXT LARGE LEFT LEN LN LOG LOG10 LOOKUP LOWER MATCH MAX MAXIFS MEDIAN MID MIN MINIFS MINUTE MOD MODE
    MODE.SNGL MONTH MROUND N NA NETWORKDAYS NETWORKDAYS.INTL NOT NOW NPER NPV ODD OFFSET OR PERCENTILE PERCENTILE.EXC
    PERCENTILE.INC PI PMT POWER PPMT PRODUCT PROPER PV QUARTILE QUARTILE.EXC QUARTILE.INC QUOTIENT RANK RANK.AVG RANK.EQ
    RATE REPLACE REPT RIGHT ROUND ROUNDDOWN ROUNDUP ROW ROWS SEARCH SECOND SIGN SLN SMALL SORT SQRT STDEV STDEV.P STDEV.S
    STDEVP SUBSTITUTE SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SWITCH SYD T TEXTJOIN TIME TODAY TRIM TRUNC TYPE UNICHAR
    UNICODE UNIQUE UPPER VALUE VAR VAR.P VAR.S VARP VLOOKUP WEEKDAY WEEKNUM WORKDAY WORKDAY.INTL XIRR XLOOKUP XMATCH XNPV
    YEAR YEARFRAC TRANSPOSE TEXT""".split()


def vb_member(name):
    return name.replace(".", "_")


# Asked by calling each with one argument, late-bound: an Object, which compiles whatever the name, and errs with 438
# at run time where Excel has none. A probe VBA might not compile (an early-bound call with the wrong number of
# arguments, indexing what a call returns, a variable named as a module is) stops Excel at a dialog: none here.
# COUNTBLANK, TRANSPOSE and TEXT given 1 are each a test of their own, as MacroPress stops at them.
ALONE = ("COUNTBLANK", "TRANSPOSE", "TEXT")
GROUPED = [n for n in VB_NAMES if n not in ALONE]
for k in range(0, len(GROUPED), 15):
    chunk = GROUPED[k : k + 15]
    T("TFromVBA", f"vb_wf{k // 15 + 1:02d}", "Dim wf As Object", "Set wf = Application.WorksheetFunction",
      *[x for n in chunk for x in ("Err.Clear", f"x = wf.{vb_member(n)}(1)", "X: (Err.Number = 438)")])
    # Application's own Rows, Columns, Left and Value answer before the worksheet functions do
    app_chunk = [n for n in chunk if n not in ("ROWS", "COLUMNS", "LEFT", "VALUE")]
    T("TFromVBA", f"vb_app{k // 15 + 1:02d}", "Dim app As Object", "Set app = Application",
      *[x for n in app_chunk for x in ("Err.Clear", f"x = app.{vb_member(n)}(1)", "X: (Err.Number = 438)")])
for n in ALONE:
    T("TFromVBA", f"vb_wf_{n.lower()}", "Dim wf As Object", "Set wf = Application.WorksheetFunction", "Err.Clear", f"x = wf.{vb_member(n)}(1)",
      "X: (Err.Number = 438)")
    T("TFromVBA", f"vb_app_{n.lower()}", "Dim app As Object", "Set app = Application", "Err.Clear", f"x = app.{vb_member(n)}(1)",
      "X: (Err.Number = 438)")
VB = W("VB")
VBR = {k: f'{VB}.Range("{k}")' for k in ["A1:A5", "A1:A3", "B1:B5", "B1:B3", "A1:B5", "A1:B2", "C1:C3", "A1", "D1:D2", "A2"]}
WSF = "Application.WorksheetFunction"
# what a function is given: VBA's values as a formula has them
T("TFromVBA", "vb_args", f"V: {WSF}.Sum(Empty, 1)", f"V: {WSF}.Max(DateSerial(2024, 1, 5), 1)", f"V: {WSF}.Sum(CCur(1.5), 1)",
  f'V: {WSF}.Sum(Array(1, "2", True))', f'V: {WSF}.RoundUp("1.2", 0)', f"V: {WSF}.Days360(DateSerial(2024, 1, 31), DateSerial(2024, 3, 31))",
  f"V: {WSF}.EoMonth(DateSerial(2024, 1, 15), 0)", f"S: TypeName({WSF}.EoMonth(DateSerial(2024, 1, 15), 0))", f'V: {WSF}.Proper("it\'s")',
  f"V: {WSF}.IsNumber({VBR['A1']})", f"V: {WSF}.Large({VBR['A1:A5']}, 2)", f"V: {WSF}.Median(Array(3, 1, 2))",
  f"V: {WSF}.Weekday(DateSerial(2024, 1, 5))", f"V: {WSF}.Pmt(0.05 / 12, 360, 200000)")
T("TFromVBA", "vb_args2", f"V: {WSF}.Sum({VBR['A1:A5']}, 10)", f'V: {WSF}.CountBlank({VBR["A1:B5"]})', f"V: {WSF}.Subtotal(9, {VBR['A1:A5']})",
  f"V: {WSF}.Product(Array(2, 3), 4)",
  f'V: {WSF}.Substitute("a-b", "-", "+")', f"V: {WSF}.NetworkDays(DateSerial(2024, 1, 1), DateSerial(2024, 1, 31))",
  f"V: {WSF}.Rank_Eq(2, {VBR['A1:A5']})", f"V: {WSF}.StDev_S(Array(1, 2, 3, 4))", f"V: {WSF}.Floor_Math(-5.5, 2)", f"V: {WSF}.Quotient(7, 2)",
  f"V: {WSF}.IsEven(4)", f"V: {WSF}.Ln(1)", f"V: {WSF}.Power(2, 10)")
T("TFromVBA", "vb_args3", f"S: TypeName(Application.RoundUp({VBR['D1:D2']}, 0))",
  "S: TypeName(Application.RoundUp(Array(1.2, 2.5), 0))", "v = Application.RoundUp(Array(1.2, 2.5), 0)", "N: LBound(v)", "N: UBound(v)",
  "V: v(LBound(v))", f"V: {WSF}.Sum(Null, 1)", f"E: x = {WSF}.Sum(Null, 1)", f'V: {WSF}.Max("5", 3)', f'V: {WSF}.Count("5", True, "a")',
  f'V: {WSF}.Max(Array("5", 3))', f"V: {WSF}.Average({VBR['A1:A5']}, Empty)", f"V: {WSF}.CountA(Empty, 1)", f"V: {WSF}.Min(CVErr(xlErrNA), 1)")
# what goes wrong: WorksheetFunction raises 1004, Application hands the error back
T("TFromVBA", "vb_errors", "Dim wf As Object", f"Set wf = {WSF}", f"E: x = {WSF}.Match(99, Array(1, 2), 0)", "V: Application.Match(99, Array(1, 2), 0)",
  "V: IsError(Application.Match(99, Array(1, 2), 0))", 'V: Application.RoundUp("a", 0)',
  'V: Application.Sum("a", 1)', f"V: Application.VLookup(35, {VBR['A1:B5']}, 2, False)", f"V: Application.VLookup(3, {VBR['A1:B5']}, 2, False)",
  "V: Application.Index(Array(1, 2), 3)", "V: Application.EoMonth(-1, 0)", "V: Application.Large(Array(1, 2), 5)",
  "V: Application.Ln(0)", "Err.Clear", "x = wf.Proper(1, 2, 3)", "X: Err.Description")
T("TFromVBA", "vb_errors2", "Dim wf As Object", f"Set wf = {WSF}", "E: x = wf.Round(1)", "E: x = Application.Round(1)", "V: Application.Round(1)",
  "E: x = wf.VLookup(1)", "E: x = wf.Sum()", "V: Application.Sum()", "E: x = wf.Proper(1, 2)", "V: Application.Proper(1, 2)",
  "E: x = wf.Year(1)", "E: x = Application.Year(1)", "E: x = wf.Len(\"ab\")", "E: x = Application.Len(\"ab\")")
# what comes back: Double, String, Boolean, a Range for cells, an array from 1
T("TFromVBA", "vb_results", f"S: TypeName({WSF}.Proper(\"ab\"))", f"S: TypeName({WSF}.IsNumber(1))", f"S: TypeName({WSF}.Sum(1))",
  f"S: TypeName({WSF}.Index({VBR['A1:A5']}, 2))", f"S: TypeName(Application.Index({VBR['A1:A5']}, 2))", f"V: Application.Index({VBR['A1:A5']}, 2)",
  f"S: TypeName(Application.Match(2, {VBR['A1:A5']}, 0))", f"S: TypeName(Application.CountIf({VBR['A1:A5']}, \">2\"))",
  f"S: TypeName(Application.Choose(2, {VBR['A1']}, {VBR['A2']}))", f"S: TypeName(Application.XLookup(2, {VBR['A1:A5']}, {VBR['B1:B5']}))",
  "S: TypeName(Application.Pmt(0.05, 10, 1000))", "S: TypeName(Application.Date(2024, 1, 5))", "S: TypeName(Application.Weekday(45296))",
  "S: TypeName(Application.Trim(\" a \"))", "S: TypeName(Application.And(True, 1))")
# arrays: Transpose, and Index given 0 for a row or a column
T("TFromVBA", "vb_transpose", "v = Application.Transpose(Array(1, 2, 3))", "N: LBound(v, 1)", "N: UBound(v, 1)", "E: n = UBound(v, 2)", "V: v(2, 1)",
  f"w = Application.Transpose({VBR['A1:A5']})", "N: LBound(w)", "N: UBound(w)", "E: n = UBound(w, 2)", "V: w(2)",
  f"t = Application.Transpose({VBR['A1:B2']})", "N: UBound(t, 1)", "N: UBound(t, 2)", "V: t(1, 2)", f"S: TypeName({WSF}.Transpose(Array(1, 2)))")
T("TFromVBA", "vb_index", f"a = {VBR['A1:B5']}.Value", "i = Application.Index(a, 0, 2)", "N: LBound(i, 1)", "N: UBound(i, 1)", "N: UBound(i, 2)",
  "V: i(2, 1)", "j = Application.Index(a, 2, 0)", "N: LBound(j)", "N: UBound(j)", "E: n = UBound(j, 2)", "V: j(2)", "V: Application.Index(a, 3, 1)",
  "k = Application.Index(Array(10, 20, 30), 0, 2)", "V: k", "V: Application.Index(Array(10, 20, 30), 2)")
T("TFromVBA", "vb_transpose2", f"c = Application.Transpose({VBR['C1:C3']})", "S: TypeName(c(1))", "V: c(1)",
  f'{VB}.Range("F1").Value = "\'" & String(300, "x")', f'u = Application.Transpose({VB}.Range("F1:F2"))', "N: Len(u(1))", "S: TypeName(u(2))",
  "m = Application.Transpose(Application.Transpose(Array(1, 2, 3)))", "N: LBound(m)", "N: UBound(m)", "E: n = UBound(m, 2)",
  'e = Application.Transpose(Array(1, "a", True, Empty))', "S: TypeName(e(4, 1))", "S: TypeName(e(3, 1))", "S: TypeName(e(2, 1))")
# WorksheetFunction.Round is Excel's, not VBA's
T("TFromVBA", "vb_round", f"N: {WSF}.Round(2.5, 0)", "N: Round(2.5, 0)", f"N: {WSF}.Round(-2.5, 0)", f"N: {WSF}.Round(1.005, 2)",
  f"N: {WSF}.Round(2.675, 2)", f"N: {WSF}.Round(1234.5, -2)", "N: Application.Round(0.125, 2)", "N: Round(0.125, 2)", f"N: {WSF}.RoundUp(1.21, 1)",
  f"N: {WSF}.RoundDown(-1.29, 1)", f"N: {WSF}.Round(4.35 * 100, 0)", f"N: {WSF}.MRound(7.5, 5)", f"V: {WSF}.Round(\"2.5\", 0)")
# Evaluate and [ ], against the active sheet
EV = [f'{VB}.Activate']
T("TFromVBA", "vb_eval", *EV, 'S: TypeName(Evaluate("1+1"))', 'V: Evaluate("1+1")', 'V: Evaluate("=1+1")', 'S: TypeName(Evaluate("A1"))',
  'V: Evaluate("SUM(A1:A3)")', 'V: Evaluate("SUM(A1:A3*2)")', 'S: TypeName(Evaluate("A1:A3*2"))', 'V: Evaluate("1/0")', 'V: Evaluate("nosuch(")',
  'V: Evaluate("""abc""")', 'S: TypeName(Evaluate("DATE(2024,1,5)"))', 'V: Evaluate("COUNTIF(B1:B5,""a"")")', 'V: Evaluate("")',
  'V: Evaluate("MAX(A1:A5)")', 'S: TypeName(Evaluate("INDEX(A1:A5,2)"))')
# [ ] in a module of its own: MacroPress reads VBA with a grammar of its own for them
T("TBracket", "vb_eval2", *EV, "V: [1+1]", "V: [SUM(A1:A3)]", "S: TypeName([A1])", "V: [A1:A3].Count", 'V: Application.Evaluate("A2")',
  f'V: {W("VB2")}.Evaluate("A1")', 'V: Evaluate("VB2!A1")', 'V: Evaluate("1" & String(300, "0"))', 'V: [A2+A3]', 'V: [INDEX(A1:A5,4)]',
  'V: Evaluate("A1:A5")(2)', 'V: Evaluate("SUMPRODUCT((B1:B5=""a"")*A1:A5)")', 'V: Evaluate("{1,2,3}")(3)', 'V: [TRUE]', 'V: [A1].Value')
T("TFromVBA", "vb_eval3", *EV, 'e = Evaluate("{1,2,3}")', "N: LBound(e)", "N: UBound(e)", "E: n = UBound(e, 2)", 'f = Evaluate("{1;2;3}")',
  "N: UBound(f, 1)", "N: UBound(f, 2)", 'g = Evaluate("A1:A3*2")', "N: UBound(g, 1)", "N: UBound(g, 2)", "V: g(3, 1)", 'r3 = Evaluate("ROW(1:3)")',
  "V: r3(2, 1)", 'V: Evaluate("A1:B2").Address', 'V: Evaluate("TODAY()") > 40000')
T("TFromVBA", "vb_eval4", *EV, 'V: Evaluate("NOW()-TODAY()") < 1', 'V: Evaluate("A1+")', 'V: Evaluate("=")', 'V: Evaluate("1+""a""")',
  'V: Evaluate("ISNUMBER(A1)")', 'V: Evaluate("UPPER(B1)")', 'V: Evaluate("EOMONTH(C1,0)")', 'V: Evaluate("NA()")',
  'V: Evaluate("IFERROR(1/0,""x"")")', 'S: TypeName(Evaluate("{1,2;3,4}"))', 'V: Evaluate("SUM({1,2;3,4})")', 'V: Evaluate("A1&B1")',
  'V: Evaluate("TRUE")', 'V: Evaluate(" 1 + 1 ")', 'V: Evaluate("-A2")')
# what the first answers left open: Application given TRUE, an INDEX of one value, TEXTJOIN given a range
T("TFromVBA2", "vb_more", "V: Application.RoundUp(True, 0)", "V: Application.Sum(True, 1)", f'V: Application.TextJoin("-", True, {VBR["B1:B3"]})',
  "k = Application.Index(Array(10, 20, 30), 0, 2)", "E: n = UBound(k, 1)", "E: n = UBound(k, 2)", "N: UBound(k, 1)",
  f"S: Application.Index({VBR['A1:B5']}, 0, 2).Address", 'V: Application.IsNumber("1")', "V: Application.Weekday(True)",
  "V: Application.Max(Empty, -1)", "V: Application.Sum(Null, 1)", "S: TypeName(Application.RoundUp(Empty, 0))",
  f"V: {WSF}.Sum({VBR['A1:A5']}, Array(10, 20))", 'V: Application.Average(Array(1, "x", True))')
T("TFromVBA2", "vb_more2", "Dim wf As Object", f"Set wf = {WSF}", 'V: Application.Substitute(True, "R", "x")', "V: wf.IsNumber(\"1\")",
  f"V: wf.CountBlank({VBR['A1:B5']})", "V: wf.Median(Array(1, 2), 3)", "V: wf.Large(Array(5, 3, 9), 1)", "S: TypeName(Array(1, 2))", "Dim dd(1) As Double", "S: TypeName(dd)",
  "vdate = Application.Transpose(Array(DateSerial(2024, 1, 5)))", "S: TypeName(vdate(1, 1))", "V: vdate(1, 1)",
  "vcur = Application.Transpose(Array(CCur(1.5)))", "S: TypeName(vcur(1, 1))", "S: TypeName(Application.Index(Array(1, 2), 0, 1))")
# one each: what early-bound WorksheetFunction.X does with values it turns into its parameters' types first, and what
# late-bound and Application.X do with them, where MacroPress does not answer which
ONE_EACH = [f"V: {WSF}.RoundUp(True, 0)", f'V: {WSF}.TextJoin("-", True, {VBR["B1:B3"]})', f'V: {WSF}.TextJoin("-", True, Array("x", "", "y"))',
            f"V: {WSF}.RoundUp({VBR['D1:D2']}, 0)", f'E: x = {WSF}.RoundUp("a", 0)', f"V: {WSF}.Large({VBR['A1:A5']}, True)",
            "V: Application.CountBlank(Array(1, Empty))", "V: Application.Rank(2, Array(1, 2, 3))",
            f'V: {WSF}.TextJoin("-", True, "a", "", "b")']
for k, probe in enumerate(ONE_EACH, 1):
    T("TFromVBA2", f"vb_one{k}", probe)
for k, probe in enumerate([f"E: x = wf.RoundUp({VBR['D1:D2']}, 0)", "V: wf.RoundUp(True, 0)", 'V: wf.Substitute(True, "r", "x")',
                           "E: x = wf.CountBlank(Array(1, Empty))", "E: x = wf.Rank(2, Array(1, 2, 3))", f"E: x = wf.Large({VBR['A1:A5']}, True)",
                           'E: x = wf.TextJoin("-", True, "a", "b")', 'V: wf.TextJoin("-", True, "a", "b")'], 1):
    T("TFromVBA2", f"vb_late{k}", "Dim wf As Object", f"Set wf = {WSF}", probe)
SHEETS += [("VB", [8] * 8, [[1, "a", (d("2024-01-05"), "date"), 1.25], [2, "b", (d("2024-02-29"), "date"), 2.5], [3, "c", (d("2024-12-31"), "date")],
                            [4, "d"], [5, "e"]]),
           ("VB2", [8], [[100]])]

# ------------------------------------------------------------------------------------------------------------ appearance
# 1.2: told to (--skip-appearance), MacroPress passes over what only changes how a sheet looks. What Excel answers here
# is what those statements leave that a macro can see: their errors, the rows and columns they hide or show, the used
# range, and the text a cell shows. MacroPress runs these modules with the switch on.
SKIP_APPEARANCE = {"TAppear"}
APPEAR_CONSTANTS = (
    "xlThin xlMedium xlThick xlHairline xlContinuous xlDash xlDot xlDouble xlDashDot xlDashDotDot xlSlantDashDot xlLineStyleNone "
    "xlEdgeLeft xlEdgeTop xlEdgeBottom xlEdgeRight xlInsideVertical xlInsideHorizontal xlDiagonalDown xlDiagonalUp xlAutomatic "
    "xlSolid xlColorIndexNone xlColorIndexAutomatic xlLeft xlRight xlCenter xlGeneral xlTop xlBottom xlJustify xlDistributed "
    "xlFill xlCenterAcrossSelection xlContext xlLTR xlRTL xlUpward xlDownward xlVertical xlHorizontal xlUnderlineStyleNone "
    "xlUnderlineStyleSingle xlUnderlineStyleDouble xlUnderlineStyleSingleAccounting xlUnderlineStyleDoubleAccounting "
    "xlThemeColorDark1 xlThemeColorLight1 xlThemeColorDark2 xlThemeColorLight2 xlThemeColorAccent1 xlThemeColorAccent2 "
    "xlThemeColorAccent3 xlThemeColorAccent4 xlThemeColorAccent5 xlThemeColorAccent6 xlThemeColorHyperlink "
    "xlThemeColorFollowedHyperlink xlThemeFontNone xlThemeFontMajor xlThemeFontMinor xlPatternAutomatic xlPatternNone "
    "xlPatternSolid xlGray8 xlGray16 xlGray25 xlGray50 xlGray75 xlNormalView xlPageBreakPreview xlPageLayoutView"
).split()
for k in range(0, len(APPEAR_CONSTANTS), 15):
    T("TAppear", f"ap_const{k // 15 + 1}", *(f"V: {name}" for name in APPEAR_CONSTANTS[k:k + 15]))
T("TAppear", "ap_font", ws_("AP1"), 'Set r = ws.Range("A1:B2")', "E: r.Font.Bold = True", "E: r.Font.Italic = True",
  "E: r.Font.Underline = xlUnderlineStyleSingle", "E: r.Font.Strikethrough = False", "E: r.Font.Superscript = False", "E: r.Font.Subscript = False",
  "E: r.Font.OutlineFont = False", "E: r.Font.Shadow = False", 'E: r.Font.Name = "Arial"', "E: r.Font.Size = 14", "E: r.Font.Color = -16776961",
  "E: r.Font.ThemeColor = xlThemeColorLight1", "E: r.Font.TintAndShade = 0", "E: r.Font.ThemeFont = xlThemeFontMinor",
  'E: r.Font.FontStyle = "Bold Italic"')
T("TAppear", "ap_font2", ws_("AP1"), 'With ws.Range("A3").Font', "E: .Bold = True", "E: .Size = 12", "End With", 'Set f = ws.Range("A4").Font',
  "S: TypeName(f)", "E: f.Size = 9", "E: f.Color = RGB(1, 2, 3)", 'E: ws.Range("A5").Font.ColorIndex = 3',
  'E: ws.Range("A5").Font.ColorIndex = xlColorIndexAutomatic', 'E: ws.Range("A5").Font.Underline = xlUnderlineStyleDouble',
  'E: ws.Range("A5").Font.Size = 1', 'E: ws.Range("A5").Font.Size = 409', 'E: ws.Range("A5").Font.Size = 10.5', 'V: ws.Range("A1").Value',
  'S: ws.Range("A1").NumberFormat', 'E: ws.Range("A5").Font.ColorIndex = 56')
T("TAppear", "ap_interior", ws_("AP2"), 'Set r = ws.Range("A1:B2")', "E: r.Interior.Pattern = xlSolid", "E: r.Interior.PatternColorIndex = xlAutomatic",
  "E: r.Interior.Color = 65535", "E: r.Interior.TintAndShade = 0", "E: r.Interior.PatternTintAndShade = 0",
  "E: r.Interior.ThemeColor = xlThemeColorAccent1", "E: r.Interior.TintAndShade = 0.799981688894314", "E: r.Interior.ColorIndex = 6",
  "E: r.Interior.Pattern = xlNone", "E: r.Interior.ColorIndex = xlNone", "E: r.Interior.PatternColor = RGB(0, 0, 0)",
  "E: r.Interior.PatternThemeColor = xlThemeColorDark1", "E: r.Interior.Pattern = xlGray50", "E: r.Interior.Color = RGB(255, 255, 0)",
  "E: r.Interior.ColorIndex = xlColorIndexNone")
T("TAppear", "ap_borders", ws_("AP3"), 'Set r = ws.Range("A1:C3")', "E: r.Borders(xlEdgeBottom).LineStyle = xlContinuous",
  "E: r.Borders(xlEdgeBottom).Weight = xlThin", "E: r.Borders(xlEdgeLeft).ColorIndex = 0", "E: r.Borders(xlEdgeLeft).TintAndShade = 0",
  "E: r.Borders(xlEdgeTop).Color = RGB(0, 0, 0)", "E: r.Borders(xlEdgeRight).ThemeColor = 1", "E: r.Borders(xlInsideVertical).LineStyle = xlNone",
  "E: r.Borders(xlInsideHorizontal).LineStyle = xlDash", "E: r.Borders(xlDiagonalDown).LineStyle = xlNone",
  "E: r.Borders(xlDiagonalUp).LineStyle = xlNone", "E: r.Borders.LineStyle = xlContinuous", "E: r.Borders.Weight = xlMedium",
  "E: r.Borders.Color = RGB(9, 9, 9)", "E: r.BorderAround xlContinuous, xlThick", "E: r.BorderAround Weight:=xlHairline")
T("TAppear", "ap_borders2", ws_("AP3"), 'Set r = ws.Range("E1:F2")', "E: r.Borders(xlEdgeBottom).LineStyle = xlDouble",
  "E: r.Borders(xlEdgeBottom).Weight = xlThick", "E: r.Borders(xlEdgeBottom).LineStyle = xlDot", "E: r.Borders(xlEdgeBottom).LineStyle = xlDashDot",
  "E: r.Borders(xlEdgeBottom).LineStyle = xlDashDotDot", "E: r.Borders(xlEdgeBottom).LineStyle = xlSlantDashDot",
  "E: r.Borders(xlEdgeBottom).LineStyle = xlLineStyleNone", "E: r.Borders(xlEdgeBottom).Weight = xlHairline",
  "E: r.Borders(xlEdgeTop).ColorIndex = 56", "E: r.Borders(xlEdgeTop).ColorIndex = xlColorIndexAutomatic", "E: r.Borders(xlEdgeTop).LineStyle = xlNone",
  "E: r.Borders(xlEdgeLeft).Weight = xlMedium", "E: r.BorderAround xlDouble", "E: r.BorderAround xlContinuous, xlThin, , RGB(1, 2, 3)",
  "E: r.BorderAround xlContinuous, xlThin, 3")
T("TAppear", "ap_align", ws_("AP4"), 'Set r = ws.Range("A1:B2")', "E: r.HorizontalAlignment = xlCenter", "E: r.HorizontalAlignment = xlLeft",
  "E: r.HorizontalAlignment = xlRight", "E: r.HorizontalAlignment = xlGeneral", "E: r.HorizontalAlignment = xlCenterAcrossSelection",
  "E: r.HorizontalAlignment = xlJustify", "E: r.HorizontalAlignment = xlDistributed", "E: r.VerticalAlignment = xlTop",
  "E: r.VerticalAlignment = xlBottom", "E: r.VerticalAlignment = xlCenter", "E: r.VerticalAlignment = xlJustify",
  "E: r.VerticalAlignment = xlDistributed", "E: r.WrapText = True", "E: r.WrapText = False", "E: r.ShrinkToFit = True")
T("TAppear", "ap_align2", ws_("AP4"), 'Set r = ws.Range("D1:E2")', "r.HorizontalAlignment = xlLeft", "E: r.Orientation = 45", "E: r.Orientation = 90",
  "E: r.Orientation = -90", "E: r.Orientation = xlUpward", "E: r.Orientation = xlDownward", "E: r.Orientation = xlHorizontal",
  "E: r.Orientation = xlVertical", "E: r.Orientation = 0", "E: r.IndentLevel = 2", "E: r.IndentLevel = 15", "E: r.IndentLevel = 0",
  "E: r.AddIndent = False", "E: r.ReadingOrder = xlContext", "E: r.ReadingOrder = xlLTR", "E: r.ReadingOrder = xlRTL")
T("TAppear", "ap_sizes", ws_("AP5"), "E: ws.Columns(1).ColumnWidth = 20", 'E: ws.Columns("B:C").ColumnWidth = 255',
  'E: ws.Range("E1:F1").EntireColumn.ColumnWidth = 12.75', 'E: ws.Range("G5").ColumnWidth = 3', "E: ws.Rows(1).RowHeight = 30",
  'E: ws.Rows("2:3").RowHeight = 409.5', 'E: ws.Range("A5").EntireRow.RowHeight = 409', 'E: ws.Range("B6:C7").RowHeight = 21',
  "V: ws.Columns(7).Hidden", "V: ws.Rows(6).Hidden", "E: ws.Cells.ColumnWidth = 9", "E: ws.Cells.RowHeight = 16", "V: ws.Rows(2).Hidden",
  'V: ws.Range("A1").Value', 'V: ws.Range("A2").Value')
# a height or width of 0 hides; what shows a row or column again
T("TAppear", "ap_hide_rows", ws_("AP6"), "ws.Rows(3).RowHeight = 0", "V: ws.Rows(3).Hidden", "ws.Rows(3).RowHeight = 15", "V: ws.Rows(3).Hidden",
  "ws.Rows(4).Hidden = True", "ws.Rows(4).RowHeight = 20", "V: ws.Rows(4).Hidden", "ws.Rows(5).Hidden = True", "ws.Rows(5).AutoFit",
  "V: ws.Rows(5).Hidden", "ws.Rows(6).Hidden = True", 'ws.Range("A1:A8").Rows.AutoFit', "V: ws.Rows(6).Hidden", "ws.Rows(7).Hidden = True",
  'ws.Rows("7:8").RowHeight = 12', "V: ws.Rows(7).Hidden", "ws.Rows(9).Hidden = True", "ws.Cells.RowHeight = 15", "V: ws.Rows(9).Hidden",
  "ws.Rows(10).RowHeight = 0", "ws.Rows(10).Hidden = False", "V: ws.Rows(10).Hidden", "ws.Rows(11).RowHeight = 0", "ws.Rows(11).AutoFit",
  "V: ws.Rows(11).Hidden")
T("TAppear", "ap_hide_cols", ws_("AP7"), "ws.Columns(3).ColumnWidth = 0", "V: ws.Columns(3).Hidden", "ws.Columns(3).ColumnWidth = 10",
  "V: ws.Columns(3).Hidden", "ws.Columns(4).Hidden = True", "ws.Columns(4).ColumnWidth = 12", "V: ws.Columns(4).Hidden",
  "ws.Columns(5).Hidden = True", "ws.Columns(5).AutoFit", "V: ws.Columns(5).Hidden", "ws.Columns(6).Hidden = True",
  'ws.Range("A1:H1").Columns.AutoFit', "V: ws.Columns(6).Hidden", "ws.Columns(7).Hidden = True", "ws.Cells.EntireColumn.AutoFit",
  "V: ws.Columns(7).Hidden", "ws.Columns(8).Hidden = True", 'ws.Columns("H:I").ColumnWidth = 5', "V: ws.Columns(8).Hidden",
  "ws.Columns(10).ColumnWidth = 0", "ws.Columns(10).AutoFit", "V: ws.Columns(10).Hidden", "ws.Columns(11).Hidden = True",
  "ws.Cells.ColumnWidth = 8", "V: ws.Columns(11).Hidden")
T("TAppear", "ap_tiny", ws_("AP25"), "ws.Columns(2).ColumnWidth = 0.5", "V: ws.Columns(2).Hidden", "ws.Rows(2).RowHeight = 0.75",
  "V: ws.Rows(2).Hidden", "ws.Columns(3).ColumnWidth = 0.1", "V: ws.Columns(3).Hidden", "ws.Rows(3).RowHeight = 0.1", "V: ws.Rows(3).Hidden")
T("TAppear", "ap_filter_autofit", ws_("AP8"), 'ws.Range("A1:E13").AutoFilter 2, "North"', "S: Vis(ws)", 'ws.Rows("1:13").AutoFit', "S: Vis(ws)",
  'ws.Range("A1:E13").Rows.AutoFit', "S: Vis(ws)", "ws.Cells.EntireRow.AutoFit", "S: Vis(ws)", "ws.Columns(2).AutoFit", "S: Vis(ws)")
T("TAppear", "ap_filter_height", ws_("AP9"), 'ws.Range("A1:E13").AutoFilter 2, "North"', "S: Vis(ws)", 'ws.Rows("1:13").RowHeight = 15',
  "S: Vis(ws)", "V: ws.FilterMode", 'ws.Range("A1:E13").AutoFilter 2, "North"', "S: Vis(ws)")
# AutoFit is for rows or columns
T("TAppear", "ap_autofit_kinds", ws_("AP10"), 'E: ws.Range("A1").AutoFit', 'E: ws.Range("A1:B2").AutoFit', 'E: ws.Range("A1:B2").Columns.AutoFit',
  'E: ws.Range("A1:B2").Rows.AutoFit', 'E: ws.Columns("A:B").AutoFit', "E: ws.Rows(1).AutoFit", 'E: ws.Range("A:A").AutoFit',
  'E: ws.Range("1:1").AutoFit', "E: ws.Cells.AutoFit", 'E: ws.Range("A1").EntireColumn.AutoFit', 'E: ws.Range("A1").EntireRow.AutoFit',
  "E: ws.UsedRange.Columns.AutoFit", 'E: ws.Range("A1:B2").Columns(1).AutoFit', 'E: ws.Range("A1:B2").Rows(2).AutoFit',
  'E: ws.Range("A1:B2").Cells.AutoFit')
PROT = ['E: ws.Range("A1").Font.Bold = True', 'E: ws.Range("B1").Font.Bold = True', 'E: ws.Range("A1").Interior.Color = 255',
        'E: ws.Range("B1").Borders.LineStyle = xlContinuous', 'E: ws.Range("A1").HorizontalAlignment = xlCenter', "E: ws.Columns(1).ColumnWidth = 12",
        "E: ws.Rows(1).RowHeight = 20", "E: ws.Columns(1).AutoFit", "E: ws.Rows(1).AutoFit", "E: ws.Tab.Color = 255", 'E: ws.Range("B1").WrapText = True']
T("TAppear", "ap_protect", ws_("AP11"), "ws.Protect", *PROT, "ws.Unprotect")
T("TAppear", "ap_protect2", ws_("AP12"), "ws.Protect AllowFormattingCells:=True, AllowFormattingColumns:=True, AllowFormattingRows:=True", *PROT,
  "ws.Unprotect")
AW = ["Dim aw As Object", "Set aw = ActiveWindow"]
T("TAppear", "ap_window", *AW, "E: aw.Zoom = 85", "E: aw.Zoom = 10", "E: aw.Zoom = 400", "E: aw.DisplayGridlines = False",
  "E: aw.DisplayHeadings = False", "E: aw.SplitRow = 1", "E: aw.SplitColumn = 1", "E: aw.FreezePanes = True", "E: aw.FreezePanes = False",
  "E: aw.SplitRow = 0", "E: aw.SplitColumn = 0", "E: aw.ScrollRow = 1", "E: aw.ScrollColumn = 1", "E: aw.SmallScroll Down:=-12",
  "E: aw.View = xlNormalView", "aw.Zoom = 100", "aw.DisplayGridlines = True", "aw.DisplayHeadings = True")
T("TAppear", "ap_window2", *AW, "E: aw.SmallScroll ToRight:=3", "E: aw.SmallScroll Up:=2", "E: aw.SmallScroll Down:=500",
  "E: aw.ScrollRow = 1000", "E: aw.ScrollColumn = 30", "E: ActiveWindow.Zoom = 100", "E: ActiveWindow.DisplayGridlines = True",
  "E: aw.ScrollRow = 1", "E: aw.ScrollColumn = 1", "E: aw.Split = False", "E: aw.SmallScroll 1, 1, 1, 1")
T("TAppear", "ap_tab", ws_("AP13"), "E: ws.Tab.Color = 255", "E: ws.Tab.ColorIndex = 3", "E: ws.Tab.ThemeColor = xlThemeColorAccent1",
  "E: ws.Tab.TintAndShade = 0.4", "E: ws.Tab.Color = False", "E: ws.Tab.ColorIndex = xlColorIndexNone", "E: ws.Tab.Color = RGB(0, 176, 80)",
  'E: ThisWorkbook.Worksheets("AP13").Tab.ColorIndex = 56')
# what a macro reads afterwards: values, formulas and number formats stay as they were
T("TAppear", "ap_values", ws_("AP14"), 'ws.Range("D1").Formula = "=A1*2"', 'ws.Range("A1:D4").Font.Bold = True', 'ws.Range("A1:D4").Interior.Color = 255',
  'ws.Range("A1:D4").HorizontalAlignment = xlCenter', 'ws.Columns("A:D").ColumnWidth = 30', 'ws.Rows("1:4").RowHeight = 25',
  'ws.Range("A1:D4").Borders.LineStyle = xlContinuous', 'ws.Range("A1:D4").WrapText = True', 'V: ws.Range("A1").Value', 'V: ws.Range("B1").Value',
  'S: ws.Range("B1").NumberFormat', 'V: ws.Range("C1").Value', 'S: ws.Range("C1").Text', 'V: ws.Range("D1").Formula', 'V: ws.Range("D1").Value',
  'S: ws.Range("A1").NumberFormat')
# the used range: what formatting a cell, a row or a column adds to it
USED = [("ap_used_cell", 'ws.Range("D6").Font.Bold = True'), ("ap_used_default", 'ws.Range("D6").Font.Bold = False'),
        ("ap_used_fill", 'ws.Range("E7").Interior.Color = 255'), ("ap_used_border", 'ws.Range("C4").Borders(xlEdgeBottom).LineStyle = xlContinuous'),
        ("ap_used_row", "ws.Rows(9).Font.Bold = True"), ("ap_used_col", "ws.Columns(6).Interior.Color = 255"),
        ("ap_used_width", "ws.Columns(7).ColumnWidth = 20"), ("ap_used_height", "ws.Rows(12).RowHeight = 30"),
        ("ap_used_align", 'ws.Range("D6").HorizontalAlignment = xlCenter')]
for k, (name, line) in enumerate(USED, 15):
    T("TAppear", name, ws_(f"AP{k}"), line, "S: ws.UsedRange.Address")
# the text a cell shows turns on its font and its column's width; text shows whole
T("TAppear", "ap_text_font", ws_("AP24"), 'ws.Range("A1").Value = 1234567', 'ws.Range("A1").Font.Size = 36', 'S: ws.Range("A1").Text')
T("TAppear", "ap_text_width", ws_("AP24"), "ws.Columns(2).ColumnWidth = 3", 'ws.Range("B1").Value = 12345', 'S: ws.Range("B1").Text')
T("TAppear", "ap_text_autofit", ws_("AP24"), 'ws.Range("C1").Value = 5', 'ws.Range("C2").Value = 12345', 'ws.Range("C1").Columns.AutoFit',
  'S: ws.Range("C2").Text')
T("TAppear", "ap_text_string", ws_("AP24"), 'ws.Range("D1").Value = "a long piece of text"', 'ws.Range("D1").Font.Size = 30',
  "ws.Columns(4).ColumnWidth = 2", 'S: ws.Range("D1").Text')
T("TAppear", "ap_text_fill", ws_("AP24"), 'ws.Range("E1").Value = "ab"', 'ws.Range("E1").HorizontalAlignment = xlFill', 'S: ws.Range("E1").Text')
# one each: values Excel may refuse
ONE_LOOK = ['E: ws.Range("A1").Font.Color = -1', 'E: ws.Range("A1").Font.Color = 16777216', 'E: ws.Range("A1").Interior.Color = 2147483647',
            'E: ws.Range("A1").Font.ColorIndex = 0', 'E: ws.Range("A1").Font.Name = ""', 'E: ws.Range("A1").Font.Name = String(31, "a")',
            'E: ws.Range("A1").Font.Name = String(40, "a")', 'E: ws.Range("A1").Font.FontStyle = "Nonsense"', 'E: ws.Range("A1").Font.Underline = True',
            'E: ws.Range("A1").IndentLevel = 250', 'E: ws.Range("A1").IndentLevel = 251',
            'E: ws.Range("A1").Borders(xlInsideVertical).LineStyle = xlContinuous', 'E: ws.Range("A1").Interior.Color = xlNone',
            "E: ws.Columns(1).ColumnWidth = 256", "E: ws.Rows(1).RowHeight = 410", 'E: ws.Range("A1").Font.Size = 410',
            'E: ws.Range("A1").Font.Size = 0.5', 'E: ws.Range("A1").Font.TintAndShade = 1.5', 'E: ws.Range("A1").Font.ThemeColor = 13',
            'E: ws.Range("A1").Font.ColorIndex = 57', 'E: ws.Range("A1").Font.Bold = 1', 'E: ws.Range("A1").Orientation = 91',
            'E: ws.Range("A1").HorizontalAlignment = xlFill']
for k, probe in enumerate(ONE_LOOK, 1):
    T("TAppear", f"ap_one{k}", ws_("AP26"), probe)
for k, probe in enumerate(["E: aw.SplitRow = 30", "E: aw.SplitColumn = 20", "E: aw.Zoom = 9", "E: aw.Zoom = 401", "E: aw.View = 4"], 1):
    T("TAppear", f"ap_win{k}", *AW, probe, "aw.SplitRow = 0", "aw.SplitColumn = 0", "aw.Zoom = 100")
# how small a height or width still hides; what Rows(2) and Columns(2) of a range count and go through
HEIGHTS = (0.8, 1, 1.5, 2, 3, 5)
T("TAppear", "ap_heights", ws_("AP27"), *[line for k, h in enumerate(HEIGHTS, 2) for line in (f"ws.Rows({k}).RowHeight = {h}", f"V: ws.Rows({k}).Hidden")],
  "ws.Columns(2).ColumnWidth = 0.05", "V: ws.Columns(2).Hidden", "ws.Columns(3).ColumnWidth = 0.01", "V: ws.Columns(3).Hidden")
T("TAppear", "ap_views", ws_("AP27"), 'N: ws.Range("A1:B3").Columns(2).Count', 'N: ws.Range("A1:B3").Rows(2).Count',
  'N: ws.Range("A1:B3").Columns(2).Cells.Count', 'S: ws.Range("A1:B3").Columns(2).Address', 'N: ws.Range("A1:B3").Columns(1).Rows.Count',
  "N: ws.Columns(2).Count", "N: ws.Rows(2).Count", 'N: ws.Range("A1:C3").Rows(2).Columns.Count', "n = 0", 'For Each c In ws.Range("A1:B3").Columns(2)',
  "n = n + 1", "Next c", "N: n")
USED2 = [("ap_used_autofit_row", "ws.Rows(12).AutoFit"), ("ap_used_autofit_col", "ws.Columns(7).AutoFit"),
         ("ap_used_height0", "ws.Rows(12).RowHeight = 0"), ("ap_used_hidden", "ws.Rows(12).Hidden = True"),
         ("ap_used_hidden_col", "ws.Columns(7).Hidden = True"), ("ap_used_sheet", "ws.Cells.Font.Bold = True"),
         ("ap_used_width0", "ws.Columns(7).ColumnWidth = 0"), ("ap_used_rows_in", 'ws.Range("A1:B2").Rows.AutoFit')]
for k, (name, line) in enumerate(USED2, 28):
    T("TAppear", name, ws_(f"AP{k}"), line, "S: ws.UsedRange.Address")
T("TAppear", "ap_used_clear", ws_("AP36"), 'ws.Range("D6").Font.Bold = True', 'ws.Range("D6").Clear', "S: ws.UsedRange.Address")
USED3 = [("ap_used_unhide", "ws.Rows(12).Hidden = True", "ws.Rows(12).Hidden = False"),
         ("ap_used_unhide_fit", "ws.Rows(12).Hidden = True", "ws.Rows(12).AutoFit"),
         ("ap_used_height_fit", "ws.Rows(12).RowHeight = 30", "ws.Rows(12).AutoFit")]
for k, (name, *lines) in enumerate(USED3, 37):
    T("TAppear", name, ws_(f"AP{k}"), *lines, "S: ws.UsedRange.Address")
SHEETS += [("AP1", [8] * 4, [[1, 2], [3, 4], ["x"], [5], [6]])] + [(f"AP{k}", [8] * 6, [[1, 2], [3, 4]]) for k in (2, 3, 4, 5)]
SHEETS += [("AP6", [8], [[k] for k in range(1, 13)]), ("AP7", [8] * 11, [list(range(1, 12))])]
SHEETS += [(f"AP{k}", [8, 12, 12, 12, 8], FILTER_ROWS) for k in (8, 9)] + [("AP10", [8] * 3, [[1, 2], [3, 4], [5, 6]])]
SHEETS += [(f"AP{k}", [8] * 5, PR_ROWS) for k in (11, 12)] + [("AP13", [8], [[1]])]
SHEETS += [("AP14", [8] * 4, [[5, (d("2024-01-05"), "date"), "text"]])] + [(f"AP{k}", [8] * 4, [[1, 2], [3, 4]]) for k in range(15, 24)]
SHEETS += [("AP24", [8] * 6, []), ("AP25", [8] * 4, [[1, 2, 3], [4, 5, 6], [7, 8, 9]]), ("AP26", [8] * 3, [[1]])]
SHEETS += [("AP27", [8] * 4, [[1, 2], [3, 4], [5, 6]])] + [(f"AP{k}", [8] * 4, [[1, 2], [3, 4]]) for k in range(28, 40)]

# --------------------------------------------------------------------------------------------------- newer functions
# 2.6: FILTER, SEQUENCE, SORTBY, the functions that shape arrays and split text, LET, LAMBDA and its helpers. Each test
# writes its formulas to a sheet of its own, from the data on ND, and reads what they spill.
def f2(cell, formula, prop="Formula2"):
    return f'ws.Range("{cell}").{prop} = {q(formula)}'


def blk(area):
    return f'S: ShowBlock(ws.Range("{area}"))'


def val(cell):
    return f'V: ws.Range("{cell}").Value'


def entered(cell, formula):
    return f"E: {f2(cell, formula)}"


ND_ROWS = [[3, "c", True, 10], [1, "a", False, 20], [4, "d", True, None], [1, "a", False, 40], [5, "e", True, "x"],
           [9, "i", False, 60]]
T("TNew", "nf_filter", ws_("NX1"), f2("A1", "=FILTER(ND!A1:A6,ND!A1:A6>2)"), blk("A1:A5"),
  f2("C1", "=FILTER(ND!A1:B6,ND!C1:C6)"), blk("C1:D4"), f2("F1", "=FILTER(ND!A1:A6,ND!A1:A6>100)"), val("F1"),
  f2("G1", '=FILTER(ND!A1:A6,ND!A1:A6>100,"none")'), val("G1"), f2("H1", "=FILTER(ND!A1:A6,ND!A1:A6>100,{1,2})"), blk("H1:I1"),
  f2("K1", "=FILTER(ND!A1:D1,{1,0,1,0})"), blk("K1:M1"), f2("A10", "=FILTER(ND!A1:A6,ND!A1:A3>2)"), val("A10"),
  f2("B10", "=FILTER(ND!A1:A6,{1;0;1;0;1;0})"), blk("B10:B13"))
T("TNew", "nf_filter2", ws_("NX2"), f2("A1", "=FILTER(ND!A1:A6,ND!B1:B6)"), val("A1"), f2("B1", "=FILTER(ND!A1:A6,ND!D1:D6)"), val("B1"),
  f2("C1", "=FILTER(ND!A1:A6,{2;0;-1;0;0.5;0})"), blk("C1:C4"), f2("D1", "=FILTER(ND!A1:B6,ND!A1:A6=1)"), blk("D1:E3"),
  f2("G1", "=FILTER(ND!D1:D6,ND!A1:A6>0)"), blk("G1:G6"), f2("H1", "=FILTER(ND!A1:A6,(ND!A1:A6>1)*(ND!A1:A6<9))"), blk("H1:H4"),
  f2("I1", "=FILTER(ND!A1:A3,{TRUE;#N/A;FALSE})"), val("I1"), f2("J1", "=FILTER(ND!A1:A6,ND!A1:B6>2)"), val("J1"),
  f2("K1", "=FILTER(5,TRUE)"), val("K1"), f2("L1", "=FILTER(ND!A1:A6,ND!A1:A6>2)", "Formula"), val("L1"), 'S: ws.Range("L1").Formula2')
T("TNew", "nf_sequence", ws_("NX3"), f2("A1", "=SEQUENCE(3)"), blk("A1:A4"), f2("C1", "=SEQUENCE(2,3)"), blk("C1:E2"),
  f2("G1", "=SEQUENCE(3,1,10,-2.5)"), blk("G1:G3"), f2("I1", "=SEQUENCE(2.9)"), blk("I1:I3"), f2("K1", "=SEQUENCE(0)"), val("K1"),
  f2("L1", "=SEQUENCE(-1)"), val("L1"), f2("M1", "=SEQUENCE(1,0)"), val("M1"), f2("N1", "=SEQUENCE(3,,5)"), blk("N1:N3"),
  f2("P1", "=SEQUENCE(1,3,,)"), blk("P1:R1"), f2("S1", '=SEQUENCE("2")'), blk("S1:S2"), f2("U1", "=SEQUENCE(11,1,0,0.1)"),
  'N: (ws.Range("U7").Value2 - 0.6) * 1E+16', 'N: (ws.Range("U9").Value2 - 0.8) * 1E+16', f2("W1", "=SEQUENCE(ND!A1:A2)"), blk("W1:W3"))
T("TNew", "nf_sortby", ws_("NX4"), f2("A1", "=SORTBY(ND!B1:B6,ND!A1:A6)"), blk("A1:A6"), f2("B1", "=SORTBY(ND!B1:B6,ND!A1:A6,-1)"), blk("B1:B6"),
  f2("C1", "=SORTBY(ND!A1:B6,ND!B1:B6,1,ND!A1:A6,-1)"), blk("C1:D6"), f2("F1", "=SORTBY(ND!B1:B6,ND!C1:C6)"), blk("F1:F6"),
  f2("G1", "=SORTBY(ND!A1:A6,ND!D1:D6)"), blk("G1:G6"), f2("H1", "=SORTBY(ND!A1:A6,ND!A1:A5)"), val("H1"),
  f2("I1", "=SORTBY(ND!A1:A6,ND!A1:A6,0)"), val("I1"), f2("J1", "=SORTBY(ND!A1:D1,ND!A1:D1)"), blk("J1:M1"),
  f2("N1", "=SORTBY(ND!A1:A6,ND!A1:A6,-1,ND!B1:B6)"), blk("N1:N6"))
T("TNew", "nf_sort_more", ws_("NX5"), f2("A1", "=SORT(ND!A1:D2,1,1,TRUE)"), blk("A1:D2"), f2("A4", "=SORT(ND!A1:D2,2,-1,TRUE)"), blk("A4:D5"),
  f2("F1", "=UNIQUE(ND!A1:A6,,TRUE)"), blk("F1:F5"), f2("G1", "=UNIQUE(ND!A1:B6,,TRUE)"), blk("G1:H5"),
  f2("J1", "=UNIQUE({1,2,1;3,4,3},TRUE)"), blk("J1:L2"), f2("N1", "=UNIQUE(ND!A1:A6,FALSE,TRUE)"), blk("N1:N5"),
  f2("O1", "=UNIQUE({1;1},,TRUE)"), val("O1"))
T("TNew", "nf_take", ws_("NX6"), f2("A1", "=TAKE(ND!A1:B6,2)"), blk("A1:B3"), f2("D1", "=TAKE(ND!A1:B6,-2)"), blk("D1:E2"),
  f2("G1", "=TAKE(ND!A1:B6,,1)"), blk("G1:H6"), f2("J1", "=TAKE(ND!A1:B6,2,-1)"), blk("J1:J2"), f2("L1", "=TAKE(ND!A1:B6,10)"), blk("L1:M7"),
  f2("O1", "=TAKE(ND!A1:B6,0)"), val("O1"), f2("P1", "=TAKE(5,1)"), val("P1"), f2("Q1", "=TAKE(ND!A1:B6,1.9)"), blk("Q1:R2"),
  f2("T1", "=TAKE(ND!A1:B6,-10,-10)"), blk("T1:U6"))
T("TNew", "nf_drop", ws_("NX7"), f2("A1", "=DROP(ND!A1:B6,4)"), blk("A1:B3"), f2("D1", "=DROP(ND!A1:B6,-4)"), blk("D1:E3"),
  f2("G1", "=DROP(ND!A1:B6,,1)"), blk("G1:G6"), f2("I1", "=DROP(ND!A1:B6,6)"), val("I1"), f2("J1", "=DROP(ND!A1:B6,10)"), val("J1"),
  f2("K1", "=DROP(ND!A1:B6,0,0)"), blk("K1:L6"), f2("N1", "=DROP(ND!A1:B6,-5,1)"), blk("N1:N2"))
T("TNew", "nf_choose", ws_("NX8"), f2("A1", "=CHOOSECOLS(ND!A1:D2,1,3)"), blk("A1:B2"), f2("D1", "=CHOOSECOLS(ND!A1:D2,-1)"), blk("D1:D2"),
  f2("F1", "=CHOOSECOLS(ND!A1:D2,{2,1})"), blk("F1:G2"), f2("I1", "=CHOOSECOLS(ND!A1:D2,0)"), val("I1"),
  f2("J1", "=CHOOSECOLS(ND!A1:D2,5)"), val("J1"), f2("K1", "=CHOOSEROWS(ND!A1:B6,2,2,1)"), blk("K1:L3"),
  f2("N1", "=CHOOSEROWS(ND!A1:B6,-1)"), blk("N1:O1"), f2("Q1", "=CHOOSEROWS(ND!A1:B6,7)"), val("Q1"),
  f2("R1", "=CHOOSECOLS(ND!A1:D2,1.9)"), blk("R1:R2"), f2("S1", "=CHOOSEROWS(ND!A1:B6,{1;3})"), blk("S1:T2"))
T("TNew", "nf_stack", ws_("NX9"), f2("A1", "=VSTACK(ND!A1:B2,ND!A5:A6)"), blk("A1:B4"), f2("D1", "=HSTACK(ND!A1:A2,ND!B1:B3)"), blk("D1:E3"),
  f2("G1", '=VSTACK(1,"a",TRUE)'), blk("G1:G3"), f2("H1", "=HSTACK(ND!A1:A2,5)"), blk("H1:I2"), f2("K1", "=VSTACK(ND!D3:D4,ND!A1)"), blk("K1:K3"),
  f2("M1", "=VSTACK(ND!A1:A2,{1,2,3})"), blk("M1:O3"), f2("Q1", "=HSTACK(1)"), val("Q1"))
T("TNew", "nf_tocol", ws_("NX10"), f2("A1", "=TOCOL(ND!A1:B3)"), blk("A1:A6"), f2("B1", "=TOCOL(ND!A1:B3,,TRUE)"), blk("B1:B6"),
  f2("C1", "=TOCOL(ND!D1:D6,1)"), blk("C1:C6"), f2("D1", "=TOCOL({1,#N/A;2,3},2)"), blk("D1:D4"), f2("E1", '=TOCOL({1,#N/A;"",3},3)'), blk("E1:E4"),
  f2("F1", "=TOROW(ND!A1:B2)"), blk("F1:I1"), f2("F3", "=TOROW(ND!A1:B2,,TRUE)"), blk("F3:I3"), f2("K1", "=TOCOL(ND!D1:D6)"), blk("K1:K6"),
  f2("L1", "=TOCOL(ND!A1:B2,4)"), val("L1"), f2("M1", "=TOCOL(ND!D3:D3,1)"), val("M1"))
T("TNew", "nf_expand", ws_("NX11"), f2("A1", "=EXPAND(ND!A1:A2,3,2)"), blk("A1:B3"), f2("D1", "=EXPAND(ND!A1:A2,3,2,0)"), blk("D1:E3"),
  f2("G1", "=EXPAND(ND!A1:B2,1)"), val("G1"), f2("H1", "=EXPAND(ND!A1:A2,,2)"), blk("H1:I2"), f2("K1", "=WRAPROWS(ND!A1:A6,4)"), blk("K1:N2"),
  f2("K4", '=WRAPROWS(ND!A1:A6,4,"-")'), blk("K4:N5"), f2("P1", "=WRAPCOLS(ND!A1:A6,4)"), blk("P1:Q4"), f2("S1", "=WRAPROWS(ND!A1:B6,2)"), val("S1"),
  f2("T1", "=WRAPROWS(ND!A1:A6,0)"), val("T1"), f2("U1", "=WRAPCOLS({1,2,3},2)"), blk("U1:V2"))
T("TNew", "nf_textsplit", ws_("NX12"), f2("A1", '=TEXTSPLIT("a,b,,c",",")'), blk("A1:D1"), f2("A2", '=TEXTSPLIT("a,b,,c",",",,TRUE)'), blk("A2:C2"),
  f2("A4", '=TEXTSPLIT("a,b;c,d",",",";")'), blk("A4:B5"), f2("A7", '=TEXTSPLIT("a,b;c",",",";")'), blk("A7:B8"),
  f2("A10", '=TEXTSPLIT("a,b;c",",",";",,,"-")'), blk("A10:B11"), f2("A13", '=TEXTSPLIT("aXbxc","x")'), blk("A13:B13"),
  f2("A14", '=TEXTSPLIT("aXbxc","x",,,1)'), blk("A14:C14"), f2("A15", '=TEXTSPLIT("a-b_c",{"-","_"})'), blk("A15:C15"),
  f2("A16", '=TEXTSPLIT("abc","")'), val("A16"), f2("A17", '=TEXTSPLIT("",",")'), val("A17"), f2("A18", '=TEXTSPLIT(123.5,".")'), blk("A18:B18"),
  f2("A19", '=TEXTSPLIT("a,b",,",")'), blk("A19:A20"), f2("A22", '=TEXTSPLIT(",a,",",")'), blk("A22:C22"))
T("TNew", "nf_textbefore", ws_("NX13"), f2("A1", '=TEXTBEFORE("a-b-c","-")'), val("A1"), f2("A2", '=TEXTBEFORE("a-b-c","-",2)'), val("A2"),
  f2("A3", '=TEXTBEFORE("a-b-c","-",-1)'), val("A3"), f2("A4", '=TEXTBEFORE("a-b-c","x")'), val("A4"),
  f2("A5", '=TEXTBEFORE("a-b-c","x",,,,"none")'), val("A5"), f2("A6", '=TEXTBEFORE("a-b-c","-",3)'), val("A6"),
  f2("A7", '=TEXTBEFORE("a-b-c","-",0)'), val("A7"), f2("A8", '=TEXTBEFORE("aXb","x",,1)'), val("A8"), f2("A9", '=TEXTBEFORE("a-b","x",,,1)'), val("A9"),
  f2("A10", '=TEXTBEFORE("abc","")'), val("A10"), f2("A11", '=TEXTBEFORE("abc","",-1)'), val("A11"),
  f2("A12", '=TEXTBEFORE("a-b-c",{"-","b"},2)'), val("A12"), f2("A13", '=TEXTBEFORE(ND!B1:B2,"x",,,,"n")'), blk("A13:A14"),
  f2("A15", '=TEXTBEFORE("a-b-c","-",-3)'), val("A15"), f2("A16", '=TEXTBEFORE("a-b-c","-",-4)'), val("A16"))
T("TNew", "nf_textafter", ws_("NX14"), f2("A1", '=TEXTAFTER("a-b-c","-")'), val("A1"), f2("A2", '=TEXTAFTER("a-b-c","-",2)'), val("A2"),
  f2("A3", '=TEXTAFTER("a-b-c","-",-1)'), val("A3"), f2("A4", '=TEXTAFTER("a-b-c","x")'), val("A4"), f2("A5", '=TEXTAFTER("a-b","x",,,1)'), val("A5"),
  f2("A6", '=TEXTAFTER("a-b","x",-1,,1)'), val("A6"), f2("A7", '=TEXTAFTER("abc","")'), val("A7"), f2("A8", '=TEXTAFTER("abc","",-1)'), val("A8"),
  f2("A9", '=TEXTAFTER("aXbXc","x",,1)'), val("A9"), f2("A10", '=TEXTAFTER("a-b-c","-",3)'), val("A10"), f2("A11", '=TEXTAFTER(5.25,".")'), val("A11"),
  f2("A12", '=TEXTAFTER("a--b","-",2)'), val("A12"), f2("A13", '=TEXTBEFORE("a-b","-",,,1)'), val("A13"))
T("TNew", "nf_let", ws_("NX15"), f2("A1", "=LET(x,2,x*3)"), val("A1"), f2("A2", "=LET(x,2,y,x+1,x*y)"), val("A2"),
  f2("A3", "=LET(r,ND!A1:A6,SUM(r))"), val("A3"), f2("A4", "=LET(r,ND!A1:A6,ROWS(r))"), val("A4"), f2("B1", "=LET(x,ND!A1:A3,x*2)"), blk("B1:B3"),
  f2("A5", "=LET(x,1,LET(x,2,x)+x)"), val("A5"), f2("A6", "=LET(x,2,x*3)"), 'S: ws.Range("A6").Formula', 'S: ws.Range("A6").Formula2',
  f2("A7", "=LET(c,ND!A1,c)"), val("A7"), f2("A8", "=LET(r,ND!A1:A6,INDEX(r,2))"), val("A8"),
  f2("A9", "=LET(total,SUM(ND!A1:A6),n,COUNT(ND!A1:A6),total/n)"), val("A9"), entered("C1", "=LET(x,1)"), entered("C2", "=LET(A1,1,A1)"),
  entered("C3", "=LET(x,1,x,2,x)"))
T("TNew", "nf_lambda", ws_("NX16"), f2("A1", "=LAMBDA(x,x*2)(5)"), val("A1"), f2("A2", "=LAMBDA(x,y,x+y)(1,2)"), val("A2"),
  f2("A3", "=LET(f,LAMBDA(x,x+1),f(1))"), val("A3"), f2("A4", "=LAMBDA(x,x*2)"), val("A4"), f2("A5", "=LAMBDA(x,x*2)(1,2)"), val("A5"),
  f2("A6", "=LAMBDA(x,y,x)(1)"), val("A6"), f2("A7", "=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1)"), val("A7"),
  f2("A8", "=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1,2)"), val("A8"), f2("B1", "=LAMBDA(x,x*2)(ND!A1:A3)"), blk("B1:B3"),
  f2("A9", "=LET(x,5,LAMBDA(y,x+y))(1)"), val("A9"), f2("A10", "=LAMBDA(x,x)()"), val("A10"), f2("A11", "=(LAMBDA(x,x*3))(2)"), val("A11"),
  f2("A12", "=LAMBDA(x,y,x)(1,)"), val("A12"), f2("A13", "=LAMBDA(x,x)(ND!A1)"), val("A13"), 'S: ws.Range("A1").Formula')
T("TNew", "nf_helpers", ws_("NX17"), f2("A1", "=MAP(ND!A1:A3,LAMBDA(x,x*10))"), blk("A1:A3"), f2("B1", "=MAP(ND!A1:A3,ND!B1:B3,LAMBDA(a,b,a&b))"),
  blk("B1:B3"), f2("C1", "=REDUCE(0,ND!A1:A6,LAMBDA(a,v,a+v))"), val("C1"), f2("D1", "=SCAN(0,ND!A1:A4,LAMBDA(a,v,a+v))"), blk("D1:D4"),
  f2("E1", "=BYROW(ND!A1:B3,LAMBDA(r,COUNTA(r)))"), blk("E1:E3"), f2("F1", "=BYCOL(ND!A1:B3,LAMBDA(c,ROWS(c)))"), blk("F1:G1"),
  f2("F3", "=MAKEARRAY(2,3,LAMBDA(r,c,r*10+c))"), blk("F3:H4"), f2("J1", "=BYROW(ND!A1:B3,LAMBDA(r,r))"), val("J1"),
  f2("K1", "=MAP(ND!A1:A3,LAMBDA(x,{1,2}))"), val("K1"), f2("L1", "=REDUCE(,ND!A1:A3,LAMBDA(a,v,a+v))"), val("L1"),
  f2("M1", "=REDUCE(0,{1,2},LAMBDA(a,v,VSTACK(a,v)))"), blk("M1:M3"), f2("N1", "=MAP(ND!A1:A3,LAMBDA(x,y,x))"), val("N1"),
  f2("O1", '=SCAN("",ND!B1:B3,LAMBDA(a,v,a&v))'), blk("O1:O3"), f2("P1", "=MAP(ND!A1:A2,ND!A1:A3,LAMBDA(a,b,a+b))"), blk("P1:P3"),
  f2("Q1", "=MAKEARRAY(0,1,LAMBDA(r,c,1))"), val("Q1"))
T("TNew", "nf_names", ws_("NX18"), f2("A1", "=Twice(21)"), val("A1"), f2("A2", "=Fact(5)"), val("A2"), f2("A3", "=CountDown(100)"), val("A3"),
  f2("A4", "=Twice"), val("A4"), f2("B1", "=Twice(ND!A1:A3)"), blk("B1:B3"), f2("A5", "=LET(Twice,5,Twice+1)"), val("A5"),
  'S: ThisWorkbook.Names("Twice").RefersTo', f2("A6", "=MAP(ND!A1:A3,Twice)"), blk("A6:A8"), f2("A9", "=Twice(1,2)"), val("A9"))
for k, depth in enumerate((1000, 2000, 5000, 10000), 1):
    T("TNew", f"nf_deep{k}", ws_("NX18"), f2(f"C{k}", f"=CountDown({depth})"), val(f"C{k}"))
T("TNew", "nf_codes", ws_("NX19"), f2("A1", "=FILTER(ND!A1:A2,ND!A1:A2>100)"), val("A1"), 'S: CStr(ws.Range("A1").Value)', 'S: ws.Range("A1").Text',
  'V: IsError(ws.Range("A1").Value)', f2("C1", "=SEQUENCE(3)"), 'ws.Range("C2").Value = 1', val("C1"), 'S: CStr(ws.Range("C1").Value)',
  'S: ws.Range("C1").Text', "V: CVErr(2050)", "V: CVErr(2045)", f2("E1", "=ERROR.TYPE(A1)"), val("E1"), f2("E2", "=ERROR.TYPE(C1)"), val("E2"))
T("TNew", "nf_display", ws_("NX20"), f2("A1", "=FILTER(ND!A1:A6,ND!A1:A6>2)"), 'S: ws.Range("A1").Formula', f2("B1", "=TAKE(ND!A1:A6,2)"),
  'S: ws.Range("B1").Formula', f2("C1", "=MAP(ND!A1:A3,LAMBDA(x,x*10))"), 'S: ws.Range("C1").Formula', f2("D1", '=TEXTBEFORE("a-b","-")'),
  'S: ws.Range("D1").Formula', f2("E1", "=SEQUENCE(2)"), 'S: ws.Range("E1").Formula', f2("F1", "=LET(x,ND!A1:A3,x)"), 'S: ws.Range("F1").Formula',
  f2("G1", "=TAKE(ND!A1:A6,2)", "Formula"), 'S: ws.Range("G1").Formula2', val("G1"), f2("H1", "=SEQUENCE(2)", "Formula"),
  'S: ws.Range("H1").Formula2', val("H1"), f2("I1", '=TEXTSPLIT("a,b",",")', "Formula"), 'S: ws.Range("I1").Formula2', val("I1"))
T("TNew", "nf_entry", ws_("NX21"), *(entered(f"A{k}", formula) for k, formula in enumerate(
    ["=TAKE(ND!A1:A6)", "=SEQUENCE()", "=FILTER(ND!A1:A6)", '=TEXTSPLIT("a")', "=MAKEARRAY(1,1)", "=MAP(ND!A1:A3)", "=VSTACK()",
     "=CHOOSECOLS(ND!A1:A3)", "=LAMBDA()", "=EXPAND(ND!A1)", "=SORTBY(ND!A1:A3)", "=TOCOL()", '=TEXTBEFORE("a")', "=REDUCE(0,ND!A1:A3)",
     "=BYROW(ND!A1:A3)"], 1)))
# one each: what the first answers left open
NF_MORE = [[f2("A1", "=MAP(ND!A1:A2,ND!A1:A3,LAMBDA(a,b,IFERROR(a,100)+b))"), blk("A1:A3")],
           [f2("C1", "=LAMBDA(x,[y],ISOMITTED(y))(1,)"), val("C1")], [f2("D1", "=LAMBDA(x,[y],y)(1)"), val("D1")],
           [f2("E1", "=BYROW(ND!A1:A3)"), val("E1")], [f2("F1", "=LET(A1,1,A1)"), val("F1")],
           [entered("G1", "=SORTBY(ND!A1:A6,ND!A1:A6,-1,ND!B1:B6)"), entered("G2", "=SORTBY(ND!A1:A6,ND!A1:A6,-1,ND!B1:B6,1)")],
           [entered("H1", "=LAMBDA(x,x,x)(1)")], [f2("I1", "=MAP(ND!A1:A3,5)"), val("I1")],
           [f2("J1", '=TEXTSPLIT(ND!B1:B2,",")'), blk("J1:K2")], [f2("M1", '=TEXTBEFORE("a-b","-",4)'), val("M1")],
           [f2("N1", '=TEXTSPLIT("a;;b",",",";",TRUE)'), blk("N1:N3")], [f2("P1", "=SORTBY(ND!A1:A6,ND!D1:D6,-1)"), blk("P1:P6")],
           [f2("Q1", "=FILTER(ND!A1:A3,ND!D1:D3)"), blk("Q1:Q3")], [f2("R1", '=TEXTSPLIT("a-b_c",{"-","-b"})'), blk("R1:T1")],
           [f2("U1", "=SCAN(0,ND!A1:A2,LAMBDA(a,v,{1,2}))"), val("U1")], [f2("V1", "=REDUCE(0,ND!A1:A3,LAMBDA(a,v,{1,2}))"), blk("V1:W1")]]
for k, lines in enumerate(NF_MORE, 1):
    T("TNew", f"nf_more{k}", ws_("NX22"), *lines)
NF_LAST = [[f2("A10", "=LET(x,1/0,5)"), val("A10")], [f2("B10", '=TEXTSPLIT("a-b_c",{"-b","-"})'), blk("B10:D10")],
           [f2("E10", "=MAP(ND!A1:A3,ND!A1,LAMBDA(a,b,a+b))"), blk("E10:E12")], [f2("F10", "=MAP(ND!A1:A3,LAMBDA(c,ROW(c)))"), blk("F10:F12")],
           [f2("G10", "=BYROW(ND!A1:B3,LAMBDA(r,ROW(r)))"), blk("G10:G12")], [f2("H10", "=REDUCE(0,ND!A1:A3,LAMBDA(a,v,a+ROW(v)))"), val("H10")],
           [f2("I10", "=LET(x,ND!A1:A3,ROW(x))"), blk("I10:I12")], [f2("J10", "=LAMBDA(r,ROW(r))(ND!A2)"), val("J10")],
           [f2("K10", "=SORTBY(ND!A1:A3,ND!A1:A3,1,{1,2,3},1)"), val("K10")], [f2("L10", "=FILTER(ND!A1:A6,TRUE)"), blk("L10:L12")]]
for k, lines in enumerate(NF_LAST, 1):
    T("TNew", f"nf_last{k}", ws_("NX22"), *lines)
# how the file keeps them: read from a copy Excel saves (not in the suite's answers but the formulas' text)
PREFIXED = ["=FILTER(ND!A1:A6,ND!A1:A6>2)", "=SEQUENCE(2)", "=SORTBY(ND!A1:A6,ND!A1:A6)", "=TAKE(ND!A1:A6,2)", "=DROP(ND!A1:A6,2)",
            "=CHOOSECOLS(ND!A1:B2,1)", "=CHOOSEROWS(ND!A1:B2,1)", "=VSTACK(1,2)", "=HSTACK(1,2)", "=TOCOL(ND!A1:B2)", "=TOROW(ND!A1:B2)",
            "=EXPAND(1,2)", "=WRAPROWS(ND!A1:A6,2)", "=WRAPCOLS(ND!A1:A6,2)", '=TEXTSPLIT("a,b",",")', '=TEXTBEFORE("a-b","-")',
            '=TEXTAFTER("a-b","-")', "=LET(x,1,x+1)", "=LAMBDA(x,x*2)(3)", "=LET(f,LAMBDA(x,[y],IF(ISOMITTED(y),x,y)),f(1))",
            "=MAP(ND!A1:A3,LAMBDA(v,v*2))", "=REDUCE(0,ND!A1:A3,LAMBDA(a,v,a+v))", "=SCAN(0,ND!A1:A3,LAMBDA(a,v,a+v))",
            "=BYROW(ND!A1:B3,LAMBDA(r,SUM(r)))", "=BYCOL(ND!A1:B3,LAMBDA(c,SUM(c)))", "=MAKEARRAY(2,2,LAMBDA(r,c,r+c))", "=SORT(ND!A1:A6)",
            "=UNIQUE(ND!A1:A6)"]
T("TNew", "nf_prefix", ws_("NXP"), *(f2(f"A{10 * k + 1}", formula) for k, formula in enumerate(PREFIXED)),
  *(f'S: ws.Range("A{10 * k + 1}").Formula2' for k in (17, 18, 19, 20, 22, 25, 14, 0)))
# LAMBDAs kept as defined names, as Excel keeps them, with the hidden names it adds for their parameters
NAMES = [("_xlpm.n", "#NAME?", True), ("_xlpm.x", "#NAME?", True),
         ("CountDown", "_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n<=0,0,1+CountDown(_xlpm.n-1)))", False),
         ("Fact", "_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n<=1,1,_xlpm.n*Fact(_xlpm.n-1)))", False),
         ("Twice", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)", False)]
SHEETS += [("ND", [8] * 4, ND_ROWS)] + [(f"NX{k}", [8] * 22, []) for k in range(1, 23)] + [("NXP", [8] * 4, [])]

# ---------------------------------------------------------------------------------------------------- Find and Replace
# 3.1: Find, FindNext, FindPrevious and Replace, on sheets of their own (FD rows below) whose formulas each test writes.
# Every Find here names LookIn, LookAt and SearchOrder, which Excel remembers from the last Find, by a macro or at the
# keyboard; fd_remember alone leaves them out, after setting them.
FD_ROWS = [["Total", "Sub", 5], ["total", "Total", "Subtotal"], ["Subtotal", 123, "a*b"], [123, None, "x?y"],
           [(1234.5, "money"), (0.5, "percent"), True], ["Total ", None, None], [(d("2024-01-05"), "date"), "12a", "total total"]]
FD_FORMULAS = ['ws.Range("B4").Formula = "=A4*2"', 'ws.Range("B6").Formula = "=NA()"', 'ws.Range("C6").Formula = "="""""']


def fd(sheet):
    return [ws_(sheet), *FD_FORMULAS, 'Set r = ws.Range("A1:C6")']


def fnd(what, on="r", lookin="xlValues", lookat="xlWhole", order="xlByRows", direction="xlNext", case="False", after=None):
    where = f"After:={after}, " if after else ""
    return (f"{on}.Find(What:={what}, {where}LookIn:={lookin}, LookAt:={lookat}, SearchOrder:={order}, "
            f"SearchDirection:={direction}, MatchCase:={case})")


def found(what, **kw):
    return f"S: AddrOf({fnd(what, **kw)})"


def rep(on, what, replacement, lookat="xlPart", case="False"):
    return (f"{on}.Replace What:={what}, Replacement:={replacement}, LookAt:={lookat}, SearchOrder:=xlByRows, "
            f"MatchCase:={case}")


T("TFind", "fd_whole", *fd("FD1"), found('"total"'), found('"Total"', case="True"), found('"total"', lookat="xlPart"),
  found('"Subtotal"'), found('"Subtotal"', order="xlByColumns"), found('"Subtotal"', direction="xlPrevious"),
  found('"Subtotal"', order="xlByColumns", direction="xlPrevious"), found('"total"', after='ws.Range("B2")'),
  found('"Sub"', after='ws.Range("B1")'), found('"zzz"'), "E: x = " + fnd('"zzz"') + ".Row", found('"total"', after='ws.Range("C6")'),
  found('"Total "'))
T("TFind", "fd_lookin", *fd("FD2"), found('"246"'), found('"246"', lookin="xlFormulas"), found('"A4"', lookin="xlFormulas", lookat="xlPart"),
  found('"=A4*2"', lookin="xlFormulas"), found('"1234.5"', lookin="xlFormulas"), found('"1234.5"'), found('"1,234.50"'), found('"50%"'),
  found('"0.5"', lookin="xlFormulas"), found('"TRUE"'), found('"TRUE"', lookin="xlFormulas"), found('"#N/A"'),
  found('"NA()"', lookin="xlFormulas", lookat="xlPart"), found("123"), found("True"))
T("TFind", "fd_empty", *fd("FD3"), found('""'), found('""', lookin="xlFormulas"), found('"*"'), found('"*"', direction="xlPrevious"),
  found('"*"', lookin="xlFormulas", direction="xlPrevious"), found('"*"', lookat="xlPart", direction="xlPrevious"),
  "N: " + fnd('"*"', on="ws.Cells", lookin="xlFormulas", lookat="xlPart", direction="xlPrevious", after="ws.Cells(1, 1)") + ".Row",
  "N: " + fnd('"*"', on="ws.Cells", lookin="xlFormulas", lookat="xlPart", order="xlByColumns", direction="xlPrevious",
              after="ws.Cells(1, 1)") + ".Column",
  found('"*"', on='ws.Range("D1:E3")'))
T("TFind", "fd_wild", *fd("FD4"), found('"T*l"'), found('"?otal"'), found('"a~*b"'), found('"a*b"'), found('"x~?y"'), found('"x?y"'),
  found('"*total"', case="True"), found('"Total"', lookat="xlPart", case="True"), found('"S?b"'), found('"*"', lookat="xlPart"),
  found('"?"'), found('"1*"'), found('"12?"'), found('"~~"'), found('"Sub*"', lookat="xlPart"))
T("TFind", "fd_scope", *fd("FD5"), found('"Total"', on='ws.Range("A3")'), found('"Total"', on="ws.Columns(2)"),
  found('"Subtotal"', on="ws.Rows(2)"), found('"Subtotal"', on="ws.Cells"), found('"Sub"', on='ws.Range("B1:C2")'),
  found('"Total"', on='ws.Range("B2")'), found('"zzz"', on='ws.Range("A3")'))
FH_FIND = 'ws.Range("A1:E13").AutoFilter 2, "North"'
T("TFind", "fd_hidden", ws_("FDH1"), FH_FIND, "S: Vis(ws)", found('"South"', on='ws.Range("B1:B13")'),
  found('"South"', on='ws.Range("B1:B13")', lookin="xlFormulas"), "ws.AutoFilterMode = False", "ws.Rows(3).Hidden = True",
  found('"south"', on='ws.Range("B1:B13")'), found('"south"', on='ws.Range("B1:B13")', lookin="xlFormulas"), "ws.Rows(3).Hidden = False",
  "ws.Columns(2).Hidden = True", found('"East"', on='ws.Range("A1:C13")'), found('"East"', on='ws.Range("A1:C13")', lookin="xlFormulas"),
  "ws.Columns(2).Hidden = False")
T("TFind", "fd_next", *fd("FD6"), "Set c = " + fnd('"total"', lookat="xlPart"), 's = ""', "If Not c Is Nothing Then", "first = c.Address",
  "For k = 1 To 10", 's = s & c.Address & ";"', "Set c = r.FindNext(c)", "If c.Address = first Then Exit For", "Next k", "End If", "S: s",
  'S: AddrOf(r.FindPrevious(ws.Range("B2")))', "S: AddrOf(r.FindNext())", 'S: AddrOf(r.FindNext(ws.Range("A6")))',
  "Set c = " + fnd('"Subtotal"', order="xlByColumns"), "S: AddrOf(c)", "S: AddrOf(r.FindNext(c))", "S: AddrOf(r.FindPrevious(c))",
  'S: AddrOf(ws.Range("A1:A6").FindNext(ws.Range("A1")))')
T("TFind", "fd_remember", *fd("FD7"), "Set c = " + fnd('"total"', lookat="xlWhole", order="xlByColumns", case="True"),
  'S: AddrOf(r.Find("Subtot"))', 'S: AddrOf(r.Find("Subtotal"))', 'S: AddrOf(r.Find("246"))', 'S: AddrOf(r.Find("TOTAL"))',
  'ws.Range("E1").Value = "zzz"', rep('ws.Range("E1:E2")', '"zzz"', '"y"'), 'S: AddrOf(r.Find("Subtot"))', 'S: AddrOf(r.Find("Subtotal"))',
  'S: AddrOf(r.Find("TOTAL"))', 'S: AddrOf(r.Find("246"))', 'ws.Range("E1").Value = "ZZZ"', rep('ws.Range("E1:E2")', '"ZZZ"', '"y"', case="True"),
  'V: ws.Range("E1").Value', 'S: AddrOf(r.Find("TOTAL"))')
T("TFind", "fd_replace", *fd("FD8"), "V: " + rep("r", '"total"', '"sum"', lookat="xlWhole").replace(".Replace ", ".Replace(") + ")",
  'S: ShowBlock(ws.Range("A1:C2"))', 'V: ws.Range("A6").Value', rep('ws.Range("A3:C3")', '"total"', '"X"'), 'V: ws.Range("A3").Value',
  rep('ws.Range("A4")', '"2"', '"9"'), 'V: ws.Range("A4").Value', 'V: ws.Range("B4").Value', rep('ws.Range("B4")', '"A4"', '"C1"'),
  'S: ws.Range("B4").Formula', 'V: ws.Range("B4").Value', rep('ws.Range("B7")', '"a"', '""'), 'V: ws.Range("B7").Value',
  rep('ws.Range("C7")', '"t*l"', '"Q"'), 'V: ws.Range("C7").Value', rep('ws.Range("C2")', '"S*l"', '"W"', lookat="xlWhole"),
  'V: ws.Range("C2").Value', rep('ws.Range("A5")', '"1234.5"', '"99"', lookat="xlWhole"), 'V: ws.Range("A5").Value',
  'S: ws.Range("A5").Text')
T("TFind", "fd_replace2", *fd("FD9"), rep('ws.Range("A1:C2")', '"Total"', '"T"', lookat="xlWhole", case="True"),
  'S: ShowBlock(ws.Range("A1:C2"))', rep('ws.Range("A1")', '"T"', '"Z"', lookat="xlWhole"), 'V: ws.Range("A1").Value',
  'V: ws.Range("B2").Value', rep('ws.Range("C3")', '"~*"', '"+"'), 'V: ws.Range("C3").Value', rep('ws.Range("A2")', '"TOTAL"', '"Big"'),
  'V: ws.Range("A2").Value')
# a filter shows rows 2, 4 and 9 (North); North is in rows 8 and 13 too, which it hides
T("TFind", "fd_replace3", ws_("FDH2"), FH_FIND, rep('ws.Range("B1:B13")', '"North"', '"N"'), 'V: ws.Range("B2").Value',
  'V: ws.Range("B8").Value', 'V: ws.Range("B13").Value', "S: Vis(ws)")
# one each: what Excel may refuse, or answer otherwise than the rest
FD_ONE = [["E: Set c = " + fnd('"Total"', on='ws.Range("A1:A3")', after='ws.Range("C5")')],
          ["E: Set c = " + fnd('"Total"', after='ws.Range("A1:B2")')],
          [found("DateSerial(2024, 1, 5)", on='ws.Range("A1:C7")')], [found('"2024"', on='ws.Range("A7:C7")', lookin="xlFormulas", lookat="xlPart")],
          [found('"2024"', on='ws.Range("A7:C7")', lookat="xlPart")], [found('"12345"', on='ws.Range("A1:A2")')],
          [found('"12,345.00"', on='ws.Range("A1:A2")')],
          [rep('ws.Range("B3")', '"123"', '"1/2"'), 'S: TypeName(ws.Range("B3").Value)']]
for k, lines in enumerate(FD_ONE, 1):
    T("TFind", f"fd_one{k}", *fd("FDN" if k in (6, 7) else "FD10"), *lines)
SHEETS += [(f"FD{k}", [12] * 5, FD_ROWS) for k in range(1, 11)] + [(f"FDH{k}", [8, 12, 12, 12, 8], FILTER_ROWS) for k in (1, 2)]
SHEETS += [("FDN", [3], [[(12345, "money")], ["x"]])]
# -------------------------------------------------------------------------------------------- ranges of several areas
# 3.2: ranges of several areas (typed with commas, Union, Intersect, Areas) and SpecialCells, on sheets of their own
# (Area and Spec rows below). Their names are not cell addresses, so that a sheet can be named in a range's text.
def each(expr, var="x", shown="x.Address(False, False)"):
    """What For Each goes through, one after another."""
    return ['s = ""', f"For Each {var} In {expr}", f's = s & {shown} & ";"', f"Next {var}", "S: s"]


def united(loop, cell):
    """A Union built up in a loop, as macros build one: the first cell, then Union with each next one."""
    ends = ["Next" if line.startswith("For ") else "End If" for line in reversed(loop)]
    return ["Set u = Nothing", *loop, "If u Is Nothing Then", f"Set u = {cell}", "Else", f"Set u = Union(u, {cell})", "End If", *ends]


T("TAreas", "ma_text", ws_("Area1"), 'S: ws.Range("A1:B2,D4").Address', 'N: ws.Range("A1:B2,B2:C3").Count',
  'N: ws.Range("A1:B2,B2:C3").Areas.Count', 'S: ws.Range("A1:B2,B2:C3").Areas(2).Address', 'S: ws.Range("C1,A1").Address',
  'S: ws.Range("A1,A2").Address', 'S: ws.Range("A1:B2,D4").Address(False, False)', 'S: ws.Range("A1,A1").Address',
  'N: ws.Range("A1,A1").Count', 'S: ws.Range("A:A,C:C").Address', 'N: ws.Range("A:A,C:C").Count', 'S: ws.Range("1:2,5:5").Address',
  'N: ws.Range("A1:B2,D4").Cells.Count', 'S: ws.Range("$A$1:$B$2,d4").Address', 'S: ws.Range(ws.Range("A1,C3")).Address')
T("TAreas", "ma_text2", ws_("Area1"), 'S: ws.Range("A1, B2").Address', 'E: Set x = ws.Range("Area1!A1,Area2!A1")',
  'S: ws.Range("Area1!A1,B2").Address', 'S: ws.Range("A1,Area1!B2").Address', 'N: ws.Range("A1").Areas.Count',
  'S: ws.Range("A1:B2").Areas(1).Address', 'E: Set x = ws.Range("A1,C3").Areas(3)', 'E: Set x = ws.Range("A1,C3").Areas(0)',
  'S: TypeName(ws.Range("A1,C3").Areas)', 'S: TypeName(ws.Range("A1,C3"))', 'N: ws.Range("A1,C3").Areas.Item(2).Row',
  'S: ws.Range("A1,C3").Areas(1).Parent.Name', *each('ws.Range("A1:B2,D4,C3").Areas', "a", "a.Address"),
  'S: ws.Range(ws.Range("A1,C3"), ws.Range("B2")).Address')
# what a range of several areas answers from its first area, and what from all of them
T("TAreas", "ma_first", ws_("Area1"), 'Set r = ws.Range("D4:E9,A1:B2")', "N: r.Rows.Count", "N: r.Columns.Count", "N: r.Row",
  "N: r.Column", "S: r.Rows(2).Address", "S: r.Columns(2).Address", "S: r.Cells(3).Address", "S: r.Cells(13).Address",
  "S: r.Cells(2, 1).Address", "S: r.Item(1).Address", "S: r.Offset(1, 1).Address", "S: r.Resize(1, 1).Address",
  "S: r.EntireRow.Address", "S: r.EntireColumn.Address", "S: r.Cells.Address")
T("TAreas", "ma_first2", ws_("Area1"), 'S: ws.Range("A1,B1").EntireRow.Address', 'S: ws.Range("A1,A2").EntireRow.Address',
  'S: ws.Range("A1,A2").EntireColumn.Address', 'N: ws.Range("A1,B1").EntireRow.Count', 'S: ws.Range("A1:B2,D4:E5").Rows(3).Address',
  'N: ws.Range("A1:B2,D4:E5").Rows(1).Count', *each('ws.Range("A1:B2,D4:E5").Rows'), *each('ws.Range("A1:B2,D4:E5").Columns'),
  *each('ws.Range("A1:B2,B2:C3")'), *each('ws.Range("C3,A1:B1")'), 'N: ws.Range("A1:B2,D4:E5").Cells(5).Row',
  'E: Set x = ws.Range("C3,A1").Offset(-1, 0)', 'S: ws.Range("A1:B2,D4:E5").Rows.Address')
T("TAreas", "ma_values", ws_("Area2"), 'V: ws.Range("A1,C3").Value', 'S: TypeName(ws.Range("A1:B2,C3").Value)',
  'N: UBound(ws.Range("A1:B2,C3").Value, 1)', 'V: ws.Range("C3,A1:B2").Value', 'V: ws.Range("A1,C3").Value2',
  'ws.Range("E1:E2,F3").Value = 7', 'S: ShowBlock(ws.Range("E1:F3"))', 'ws.Range("H1:I2,K4:L4").Value = ws.Range("A1:B2").Value',
  'S: ShowBlock(ws.Range("H1:L4"))', 'ws.Range("N1:N2,P3:P4").Formula = "=A1*10"', "S: FJoin(ws, 14, 2) & FJoin(ws, 16, 4)",
  'ws.Range("R2,T5").FormulaR1C1 = "=R[-1]C"', 'S: ws.Range("R2").Formula & "|" & ws.Range("T5").Formula',
  'S: TypeName(ws.Range("N1:N2,P3").Formula)', 'V: ws.Range("N1,P3").Formula', 'V: ws.Range("A1,C3").Text',
  'ws.Range("V1:V3,X1").Value = Array(1, 2)', 'S: ShowBlock(ws.Range("V1:X3"))')
T("TAreas", "ma_clear", ws_("Area3"), 'ws.Range("A1,C3").NumberFormat = "0.00"', "S: NFJoin(ws, 1, 3) & NFJoin(ws, 3, 3)",
  'V: ws.Range("A1,C3").NumberFormat', 'ws.Range("C3").NumberFormat = "0%"', 'V: ws.Range("A1,C3").NumberFormat',
  'V: ws.Range("C3,A1").NumberFormat', 'V: ws.Range("A1:A2,C3").Locked', 'ws.Range("C3").Locked = False',
  'V: ws.Range("A1,C3").Locked', 'V: ws.Range("C3,A1").Locked', 'ws.Range("A1,C3").Locked = False', 'V: ws.Range("A1").Locked',
  'ws.Range("A2:A3,C1").ClearContents', "S: ColJoin(ws, 1, 3) & ColJoin(ws, 3, 3)", 'ws.Range("B1:B3").NumberFormat = "0.0"',
  'ws.Range("B1,B3").Clear', "S: ColJoin(ws, 2, 3) & NFJoin(ws, 2, 3)")
# Union: when it joins areas into one, and in what order it keeps them
T("TAreas", "ma_union", ws_("Area4"), 'S: Union(ws.Range("A1"), ws.Range("A2")).Address',
  'S: Union(ws.Range("A1"), ws.Range("B1")).Address', 'S: Union(ws.Range("A2"), ws.Range("A1")).Address',
  'S: Union(ws.Range("A1"), ws.Range("A3")).Address', 'S: Union(ws.Range("A1"), ws.Range("A3"), ws.Range("A2")).Address',
  'S: Union(ws.Range("A1:A2"), ws.Range("A2:A3")).Address', 'N: Union(ws.Range("A1:A2"), ws.Range("A2:A3")).Count',
  'S: Union(ws.Range("A1:B2"), ws.Range("B2:C3")).Address', 'N: Union(ws.Range("A1:B2"), ws.Range("B2:C3")).Count',
  'S: Union(ws.Range("A1:C3"), ws.Range("B2")).Address', 'S: Union(ws.Range("B2"), ws.Range("A1:C3")).Address',
  'S: Union(ws.Range("A1"), ws.Range("A1")).Address', 'S: Union(ws.Range("A5"), ws.Range("A1")).Address',
  'S: Union(ws.Range("A1:A2"), ws.Range("B1:B3")).Address', 'S: Union(ws.Range("A1:B1"), ws.Range("A2:B2")).Address')
T("TAreas", "ma_union2", ws_("Area4"), 'E: Set u = Union(ws.Range("A1"), ThisWorkbook.Worksheets("Area1").Range("A1"))',
  "S: Union(ws.Rows(2), ws.Rows(3)).Address", "S: Union(ws.Rows(2), ws.Rows(4)).Address",
  'S: Union(ws.Range("A1,C1"), ws.Range("B1")).Address', 'S: Union(ws.Range("A1:A3"), ws.Range("A2")).Address',
  'S: Union(ws.Range("A1,A1"), ws.Range("B5")).Address', 'S: Union(ws.Range("B1"), ws.Range("A1"), ws.Range("C1")).Address',
  'S: Union(ws.Range("A1:B2"), ws.Range("C1:C2")).Address', 'S: Union(ws.Range("A1:B2"), ws.Range("A3:B3")).Address',
  'S: Union(ws.Range("A1:B2"), ws.Range("A1:B3")).Address', 'S: Union(ws.Range("A1:B3"), ws.Range("A2:B4")).Address',
  'E: Set u = Union(Nothing, ws.Range("A1"))', "S: Union(ws.Columns(1), ws.Columns(2)).Address",
  'S: Union(ws.Range("C3"), ws.Range("A1"), ws.Range("B2")).Address', 'S: Union(ws.Range("A1:A2,C1"), ws.Range("A3")).Address')
T("TAreas", "ma_union3", ws_("Area4"), *united(["For i = 1 To 6", "If i <> 3 Then"], "ws.Cells(i, 1)"), "S: u.Address",
  "N: u.Areas.Count", "N: u.Count", *united(["For i = 6 To 1 Step -1", "If i <> 3 Then"], "ws.Cells(i, 1)"), "S: u.Address", *united(["For Each k In Array(2, 3, 5, 6, 8)"], "ws.Rows(k)"), "S: u.Address",
  *united(["For i = 1 To 4"], "ws.Cells(1, i)"), "S: u.Address", *united(["For i = 1 To 2", "For j = 1 To 2"], "ws.Cells(i, j)"),
  "S: u.Address", "N: u.Areas.Count", *united(["For j = 1 To 2", "For i = 1 To 2"], "ws.Cells(i, j)"), "S: u.Address",
  *united(["For i = 1 To 3", "For j = 1 To 3"], "ws.Cells(i, j)"), "S: u.Address",
  *united(["For j = 1 To 3", "For i = 1 To 3"], "ws.Cells(i, j)"), "S: u.Address")
T("TAreas", "ma_intersect", ws_("Area4"), 'S: AddrOf(Intersect(ws.Range("A1:A10,C1:C10"), ws.Rows(2)))',
  'S: AddrOf(Intersect(ws.Range("A1:B2,B2:C3"), ws.Range("B1:B3")))', 'S: AddrOf(Intersect(ws.Range("A1:A10,C1:C10"), ws.Range("B1:B5")))',
  'S: AddrOf(Intersect(ws.Range("B1:B5"), ws.Range("A1:A10,C1:C10")))', 'S: AddrOf(Intersect(ws.Range("A1:C3"), ws.Range("B2:D4,A3:A9")))',
  'S: AddrOf(Intersect(ws.Range("A1:A2,A2:A3"), ws.Range("A2")))', 'S: AddrOf(Intersect(ws.Range("A1:C3,E1:G3"), ws.Range("B1:F1")))',
  'S: AddrOf(Intersect(ws.Range("A1:C3,E1:G3"), ws.Range("B1:F2,B3")))', 'S: AddrOf(Intersect(ws.Range("A1:B2,C3"), ws.Range("A1:B2,C3")))',
  'S: AddrOf(Intersect(ws.Range("A1:A5"), ws.Range("A2,A4"), ws.Range("A4:A5")))',
  'S: AddrOf(Intersect(ws.Range("A1:A3,A5"), ws.Range("A1:A5")))', 'S: AddrOf(Intersect(ws.Rows(2), ws.Range("A1:A10,C1:C10")))')
T("TAreas", "ma_select", ws_("Area5"), "ws.Activate", 'ws.Range("A1:A2,C3").Select', "S: Selection.Address", "S: ActiveCell.Address",
  "N: Selection.Areas.Count", "N: Selection.Count", 'ws.Range("C3").Activate', "S: Selection.Address", "S: ActiveCell.Address",
  'ws.Range("C3,A1:A2").Select', "S: ActiveCell.Address", 'ws.Range("A1:A3").Value = 1', 'ws.Range("C3").Value = 2',
  'ws.Range("A1,C3").Select', "Selection.ClearContents", "S: ColJoin(ws, 1, 3) & ColJoin(ws, 3, 3)", 'ws.Range("A1").Select',
  f'{W("Out")}.Activate')
T("TAreas", "ma_hidden", ws_("Area6"), "Set u = Union(ws.Rows(3), ws.Rows(5))", "u.Hidden = True", "S: Vis(ws)",
  'ws.Range("A2,A4").EntireRow.Hidden = True', "S: Vis(ws)", 'V: ws.Range("A3,A5").EntireRow.Hidden',
  'V: ws.Range("A3,A6").EntireRow.Hidden', 'V: ws.Range("A6,A3").EntireRow.Hidden', 'V: ws.Range("A3:A6").EntireRow.Hidden',
  'ws.Range("A1:A20").EntireRow.Hidden = False', "S: Vis(ws)", "Set u = Union(ws.Columns(2), ws.Columns(4))", "u.Hidden = True",
  "V: ws.Columns(2).Hidden", "V: ws.Columns(3).Hidden", "V: ws.Columns(4).Hidden", 'E: ws.Range("A1,C3").Hidden = True',
  'V: ws.Range("B1,D1").EntireColumn.Hidden', 'ws.Columns("A:F").Hidden = False')
# Copy: areas that share their columns (or rows) are pasted closed up; any other shape is refused
T("TAreas", "ma_copy", ws_("Area7"), 'Set ws2 = ThisWorkbook.Worksheets("Area8")', 'ws.Range("C5").Formula = "=A4*2"',
  'ws.Range("A1:B2,A4:B5").Copy ws2.Range("A1")', 'S: ShowBlock(ws2.Range("A1:B5"))', 'ws.Range("A1:A3,C1:C3").Copy ws2.Range("E1")',
  'S: ShowBlock(ws2.Range("E1:G3"))', 'E: ws.Range("A1:A2,C3:C5").Copy ws2.Range("I1")', 'S: ShowBlock(ws2.Range("I1:K3"))',
  'E: ws.Range("A1:B2,B2:C3").Copy ws2.Range("I5")', 'E: ws.Range("A1:B2,A4:A5").Copy ws2.Range("I9")',
  'E: ws.Range("A1,B2").Copy ws2.Range("I12")', 'ws.Range("A4:C5,A1:C1").Copy ws2.Range("A10")', 'S: ShowBlock(ws2.Range("A10:C12"))',
  'S: ws2.Range("C11").Formula & "|" & ws2.Range("C12").Formula', 'ws.Range("C1,A1").Copy ws2.Range("E10")',
  'S: ShowBlock(ws2.Range("E10:G10"))', 'ws.Range("A1:A2,B1:B2").Copy ws2.Range("E14")', 'S: ShowBlock(ws2.Range("E14:G15"))',
  "Set u = Union(ws.Rows(1), ws.Rows(3))", 'u.Copy ws2.Range("A20")', 'S: ShowBlock(ws2.Range("A20:C22"))')
# the visible cells of a filtered list, as macros copy them: a filter on Region shows rows 2, 4 and 9 (North)
T("TAreas", "ma_copyf", ws_("Area9"), 'Set ws2 = ThisWorkbook.Worksheets("Area10")', 'ws.Range("A1:E13").AutoFilter 2, "North"',
  'Set r = ws.Range("A1:E13").SpecialCells(xlCellTypeVisible)', "S: r.Address", "N: r.Count", "N: r.Rows.Count", "N: r.Areas.Count",
  "N: r.Areas(3).Row", 'r.Copy ws2.Range("A1")', "S: ColJoin(ws2, 1, 5) & ColJoin(ws2, 3, 5)", 'r.EntireRow.Copy ws2.Range("A20")',
  'S: ShowBlock(ws2.Range("A20:B24"))',
  'N: ws.Range("B2:B13").SpecialCells(xlCellTypeVisible).Count', 'S: ws.Range("B1").SpecialCells(xlCellTypeVisible).Address',
  "S: ws.Columns(2).SpecialCells(xlCellTypeVisible).Address", "S: AddrOf(ws.AutoFilter.Range.SpecialCells(xlCellTypeVisible))",
  "N: ws.AutoFilter.Range.Columns(1).SpecialCells(xlCellTypeVisible).Count",
  'S: ws.Range("B1:B13").SpecialCells(xlCellTypeConstants).Address', 'E: Set r = ws.Range("A3:E3").SpecialCells(xlCellTypeVisible)',
  'S: AddrOf(ws.Range("B3").SpecialCells(xlCellTypeVisible))')
T("TAreas", "ma_funcs", ws_("Area2"), 'V: Application.WorksheetFunction.Sum(ws.Range("A1:A2,C3"))', 'V: Application.Sum(ws.Range("A1,A1"))',
  'V: Application.WorksheetFunction.CountA(ws.Range("A1:B2,C3"))',
  'V: Application.WorksheetFunction.Max(Union(ws.Range("A1"), ws.Range("C3")))', 'V: Application.Sum(ws.Range("A1:A2,C3"), 1)',
  'V: Application.WorksheetFunction.Average(ws.Range("A1,C3"))', 'V: Application.Count(ws.Range("A1:C1,A3"))')
# SpecialCells: Spec1 holds constants and formulas of each kind; the formulas are written by the tests
SC_F = ['ws.Range("B2").Formula = "=A1*2"', 'ws.Range("C2").Formula = "=""x"""', 'ws.Range("D2").Formula = "="""""',
        'ws.Range("C3").Formula = "=NA()"', 'ws.Range("D3").Formula = "=A1>0"', 'ws.Range("B5").Value = CVErr(2007)']
T("TSpecial", "sc_kinds", ws_("Spec1"), *SC_F, 'Set r = ws.Range("A1:D6")', "S: r.SpecialCells(xlCellTypeConstants).Address",
  "S: r.SpecialCells(xlCellTypeConstants, xlNumbers).Address", "S: r.SpecialCells(xlCellTypeConstants, xlTextValues).Address",
  "S: r.SpecialCells(xlCellTypeConstants, xlLogical).Address", "S: r.SpecialCells(xlCellTypeConstants, xlErrors).Address",
  "S: r.SpecialCells(xlCellTypeConstants, xlNumbers + xlTextValues).Address", "S: r.SpecialCells(xlCellTypeFormulas).Address",
  "S: r.SpecialCells(xlCellTypeFormulas, xlNumbers).Address", "S: r.SpecialCells(xlCellTypeFormulas, xlTextValues).Address",
  "S: r.SpecialCells(xlCellTypeFormulas, xlErrors).Address", "S: r.SpecialCells(xlCellTypeFormulas, xlLogical).Address",
  "S: r.SpecialCells(xlCellTypeBlanks).Address", "N: r.SpecialCells(xlCellTypeBlanks).Count",
  'E: Set x = ws.Range("B3:B4").SpecialCells(xlCellTypeConstants)')
T("TSpecial", "sc_where", ws_("Spec1"), *SC_F, "S: ws.Columns(1).SpecialCells(xlCellTypeBlanks).Address",
  'S: ws.Range("A1:F8").SpecialCells(xlCellTypeBlanks).Address', 'S: ws.Range("A1").SpecialCells(xlCellTypeConstants).Address',
  'S: ws.Range("E9").SpecialCells(xlCellTypeConstants).Address', 'S: ws.Range("A1").SpecialCells(xlCellTypeBlanks).Address',
  'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address', "S: ws.Cells.SpecialCells(xlCellTypeLastCell).Address",
  'S: ws.Range("B2:C3").SpecialCells(xlCellTypeLastCell).Address', "S: ws.Rows(1).SpecialCells(xlCellTypeConstants).Address",
  'S: AddrOf(ws.Range("E1:F2").SpecialCells(xlCellTypeBlanks))', 'S: ws.Range("A1:A2").SpecialCells(xlCellTypeVisible).Address',
  'S: ws.Range("A1:D6").SpecialCells(xlCellTypeFormulas, 23).Address', 'S: ws.Range("A2").SpecialCells(xlCellTypeVisible).Address',
  'S: ws.Range("D1").SpecialCells(xlCellTypeBlanks).Address')
# the areas SpecialCells makes of cells scattered about: each shape (x a constant) on three rows of its own, then a big one
SHAPES = ["xx./x../...", "xxx/xx./...", "x../xx./x..", ".x./xx./...", "x.x/.x./x.x", "xxx/.x./.x.", "x../xx./.xx", "xxx/x.x/xxx",
          "xx./xx./..x", ".xx/xx./xx."]
BIG_SHAPE = "x.xx./xx.x./..xxx/x...x/xxxx./.x.xx"
SHAPE_ROWS = [row for shape in SHAPES for row in [["x" if ch == "x" else None for ch in line] for line in shape.split("/")] + [[]]]
SHAPE_ROWS += [["x" if ch == "x" else None for ch in line] for line in BIG_SHAPE.split("/")]
SHAPE_BLOCKS = [f"A{4 * k + 1}:C{4 * k + 3}" for k in range(len(SHAPES))] + ["A41:E46"]
T("TSpecial", "sc_shapes1", ws_("Spec2"), *(f'S: ws.Range("{b}").SpecialCells(xlCellTypeConstants).Address' for b in SHAPE_BLOCKS))
T("TSpecial", "sc_shapes2", ws_("Spec2"), *(f'S: ws.Range("{b}").SpecialCells(xlCellTypeBlanks).Address' for b in SHAPE_BLOCKS))
T("TSpecial", "sc_each", ws_("Spec2"), *each('ws.Range("A1:C3").SpecialCells(xlCellTypeConstants)'),
  *each('ws.Range("A41:E46").SpecialCells(xlCellTypeBlanks).Areas'), 'N: ws.Range("A41:E46").SpecialCells(xlCellTypeConstants).Rows.Count',
  'N: ws.Range("A41:E46").SpecialCells(xlCellTypeConstants).Row', 'N: ws.Range("A41:E46").SpecialCells(xlCellTypeConstants).Column',
  'S: ws.Range("A41:E46").SpecialCells(xlCellTypeConstants).Cells(2).Address')
T("TSpecial", "sc_visible", ws_("Spec3"), "ws.Rows(3).Hidden = True", "ws.Columns(3).Hidden = True",
  'S: ws.Range("A1:E6").SpecialCells(xlCellTypeVisible).Address', 'N: ws.Range("A1:E6").SpecialCells(xlCellTypeVisible).Count',
  'S: ws.Range("B2:D4").SpecialCells(xlCellTypeVisible).Address', "ws.Rows(5).Hidden = True",
  'S: ws.Range("A1:E6").SpecialCells(xlCellTypeVisible).Address', "ws.Columns(1).Hidden = True",
  'S: ws.Range("A1:E6").SpecialCells(xlCellTypeVisible).Address', 'S: ws.Range("A1:E6").SpecialCells(xlCellTypeConstants).Address',
  'S: AddrOf(ws.Range("C1:C6").SpecialCells(xlCellTypeVisible))', *each('ws.Range("A1:E4").SpecialCells(xlCellTypeVisible)'),
  'S: ws.Range("A1").SpecialCells(xlCellTypeVisible).Address', 'S: AddrOf(ws.Range("A1:E6").SpecialCells(xlCellTypeBlanks))',
  'ws.Rows("1:10").Hidden = False', 'ws.Columns("A:F").Hidden = False')
# the usual ways macros fill or clear what SpecialCells finds
T("TSpecial", "sc_write", ws_("Spec4"), 'ws.Range("C2").Formula = "=C1+1"', 'ws.Range("C4").Formula = "=C3*2"',
  'ws.Range("A2:A7").SpecialCells(xlCellTypeBlanks).FormulaR1C1 = "=R[-1]C"', "S: FJoin(ws, 1, 7)", "S: ColJoin(ws, 1, 7)",
  'ws.Range("B1:B7").SpecialCells(xlCellTypeBlanks).Value = 0', "S: ColJoin(ws, 2, 7)",
  'ws.Range("C1:C5").SpecialCells(xlCellTypeConstants).ClearContents', "S: FJoin(ws, 3, 5)",
  'ws.Range("D2:D6").SpecialCells(xlCellTypeBlanks).Formula = "=C1"', "S: FJoin(ws, 4, 6)",
  'ws.Range("C1:C5").SpecialCells(xlCellTypeFormulas).NumberFormat = "0.0"', "S: NFJoin(ws, 3, 5)")
LAST_ROWS = [[1, 2, 3], [4, 5, 6], [7, 8, 9], [], [None, None, None, None, 10]]
T("TSpecial", "sc_last1", ws_("Spec5"), 'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address',
  "S: ws.Cells.SpecialCells(xlCellTypeLastCell).Address", 'S: ws.Range("C2:D3").SpecialCells(xlCellTypeLastCell).Address',
  'ws.Range("G2").Value = 1', 'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address',
  "N: ws.Cells.SpecialCells(xlCellTypeLastCell).Row")
T("TSpecial", "sc_last2", ws_("Spec6"), 'ws.Range("E5").ClearContents', 'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address',
  "S: ws.UsedRange.Address", 'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address', 'ws.Range("A1:G5").ClearContents',
  'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address', "S: ws.UsedRange.Address",
  'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address')
T("TSpecial", "sc_protect", ws_("Spec7"), "Set x = Nothing", "ws.Protect", 'E: Set x = ws.Range("A1:B3").SpecialCells(xlCellTypeConstants)',
  "S: AddrOf(x)", 'E: Set x = ws.Range("A1:B3").SpecialCells(xlCellTypeVisible)', 'E: Set x = ws.Range("A1:B3").SpecialCells(xlCellTypeBlanks)',
  'E: Set x = ws.Range("A1").SpecialCells(xlCellTypeLastCell)', "ws.Unprotect")
# on a filtered list: what SpecialCells finds in rows the filter hides, and what a write to it reaches
T("TSpecial", "sc_filtered", ws_("Spec8"), 'ws.Range("A1:E13").AutoFilter 2, "North"',
  'S: ws.Range("B1:B13").SpecialCells(xlCellTypeConstants).Address', 'S: ws.Range("B1:B13").SpecialCells(xlCellTypeBlanks).Address',
  'ws.Range("B2:B13").SpecialCells(xlCellTypeBlanks).Value = "?"', "S: ColJoin(ws, 2, 13)",
  'ws.Range("E2:E13").SpecialCells(xlCellTypeVisible).Value = "v"', "S: ColJoin(ws, 5, 13)")
SHEETS += [("Area1", [8] * 6, [[r * 10 + c for c in range(1, 6)] for r in range(1, 10)]), ("Area2", [8] * 24, [[1, 2, 3], [4, 5, 6], [7, 8, 9]]),
           ("Area3", [8] * 3, [[1, 2, 3], [4, 5, 6], [7, 8, 9]]), ("Area4", [8], []), ("Area5", [8] * 3, []), ("Area6", [8] * 6, []),
           ("Area7", [8] * 3, [[1, "a", 10], [2, "b", 20], [3, "c", 30], [4, "d", 40], [5, "e"]]), ("Area8", [8] * 12, []),
           ("Area9", [8, 12, 12, 12, 8], FILTER_ROWS), ("Area10", [8, 12, 12, 12, 8], [])]
SHEETS += [("Spec1", [8] * 4, [[1, "a", True], [], [2.5], ["b", None, (d("2024-01-05"), "date"), 5], [], [7]]),
           ("Spec2", [8] * 5, SHAPE_ROWS), ("Spec3", [8] * 5, [[r * 5 + c for c in range(1, 6)] for r in range(6)]),
           ("Spec4", [8] * 4, [["H", 10, 1, "k"], [1, None, 2], [None, 20, 3, 5], [None, None, 4], [2, None, 5, 6], [None, 30], [3]]),
           ("Spec5", [8] * 7, LAST_ROWS), ("Spec6", [8] * 7, LAST_ROWS), ("Spec7", [8] * 2, [[1, 2], [None, 3]]),
           ("Spec8", [8, 12, 12, 12, 8], FILTER_ROWS)]

# what the first recording left open: which area a Union joins first, and where an area it takes in ends up
T("TAreas", "ma_union4", ws_("Area4"), 'S: Union(ws.Range("A1:A3,C1"), ws.Range("A2")).Address',
  'S: Union(ws.Range("A1,C1"), ws.Range("A1:A3")).Address', 'S: Union(ws.Range("A2,B1"), ws.Range("B2")).Address',
  'S: Union(ws.Range("B1,A2"), ws.Range("B2")).Address', 'S: Union(ws.Range("A1,C1"), ws.Range("A1")).Address',
  'S: Union(ws.Range("A1,C1,B2"), ws.Range("B1")).Address', 'S: Union(ws.Range("B2,E5,A1:C3"), ws.Range("G7")).Address',
  'S: Union(ws.Range("A1:C3,E5,B2"), ws.Range("G7")).Address')
# hiding rows through a Union of rows, or through rows named in text; and what Count gives for whole rows
T("TAreas", "ma_hidden2", ws_("Area15"), "Set u = Union(ws.Rows(3), ws.Rows(5))", "E: u.Hidden = True", "S: Vis(ws)",
  'E: ws.Range("3:3,5:5").Hidden = True', "S: Vis(ws)", 'E: ws.Range("7:7").Hidden = True', "S: Vis(ws)", "E: u.EntireRow.Hidden = True",
  "S: Vis(ws)", 'ws.Rows("1:20").Hidden = False', "N: u.Count", "N: Union(ws.Rows(2), ws.Rows(3)).Count",
  'N: ws.Range("A1,A3").EntireRow.Count', 'N: ws.Range("3:3,5:5").Count', "ws.Rows(2).Hidden = True",
  'V: ws.Range("A2,A3").EntireRow.Hidden', 'V: ws.Range("A3,A2").EntireRow.Hidden', "ws.Rows(3).Hidden = True",
  'V: ws.Range("A2,A3").EntireRow.Hidden', 'ws.Rows("1:20").Hidden = False')
# what a copy of several areas brings besides values: number formats, locks, formulas
T("TAreas", "ma_copy2", ws_("Area11"), 'Set ws2 = ThisWorkbook.Worksheets("Area12")', 'ws.Range("D1:D3").Formula = "=C1*2"',
  'ws.Range("D1:D3").NumberFormat = "0.0"', 'ws.Range("A1:D1,A3:D3").Copy ws2.Range("A1")',
  "S: NFJoin(ws2, 1, 2) & NFJoin(ws2, 2, 2) & NFJoin(ws2, 3, 2) & NFJoin(ws2, 4, 2)", "S: FJoin(ws2, 4, 2)",
  'S: ShowBlock(ws2.Range("A1:D2"))', 'ws.Range("A1:A3,C1:D3").Copy ws2.Range("F1")', "S: NFJoin(ws2, 6, 3) & NFJoin(ws2, 7, 3) & NFJoin(ws2, 8, 3)",
  "S: FJoin(ws2, 8, 3)", 'ws.Range("B2").Locked = False', 'ws.Range("A2:B2,A3:B3").Copy ws2.Range("J1")', 'V: ws2.Range("K1").Locked')
T("TAreas", "ma_copyf2", ws_("Area13"), 'Set ws2 = ThisWorkbook.Worksheets("Area12")', 'ws.Range("F1").Value = "Twice"',
  'ws.Range("F2:F13").Formula = "=C2*2"', 'ws.Range("A1:F13").AutoFilter 2, "North"',
  'ws.Range("A1:F13").SpecialCells(xlCellTypeVisible).Copy ws2.Range("A10")',
  'S: ws2.Range("F11").Formula & "|" & ws2.Range("F12").Formula & "|" & ws2.Range("F13").Formula',
  'S: ws2.Range("C11").NumberFormat & "|" & ws2.Range("D11").NumberFormat & "|" & ws2.Range("C12").NumberFormat',
  'S: ShowBlock(ws2.Range("C10:F13"))')
T("TAreas", "ma_copyf3", ws_("Area16"), 'Set ws2 = ThisWorkbook.Worksheets("Area12")', 'ws.Range("F2:F13").Formula = "=C2*2"',
  'ws.Range("A1:F13").AutoFilter 2, "North"', 'ws.Range("A1:F13").Copy ws2.Range("A20")',
  'S: ws2.Range("F21").Formula & "|" & ws2.Range("F22").Formula & "|" & ws2.Range("F23").Formula',
  'S: ws2.Range("C21").NumberFormat & "|" & ws2.Range("D21").NumberFormat')
# Formula of several cells: what each element is
T("TAreas", "ma_formula", ws_("Area14"), 'ws.Range("G1").Formula = "=A1*2"', 'ws.Range("H1").Value = CVErr(2042)',
  'f = ws.Range("A1:H1").Formula', "V: f(1, 1)", "V: f(1, 2)", "V: f(1, 3)", "V: f(1, 4)", "V: f(1, 5)", "V: f(1, 6)", "V: f(1, 7)",
  "V: f(1, 8)", 'g = ws.Range("F1:G1").FormulaR1C1', "V: g(1, 2)", 'ws.Range("N1:N2,P3").Value = "=A1*10"',
  "S: FJoin(ws, 14, 2) & FJoin(ws, 16, 3)", 'S: ws.Range(ws.Range("B2"), ws.Range("A1,C3")).Address',
  'S: TypeName(ws.Range("A1:B1").Formula)')
T("TSpecial", "sc_more1", ws_("Spec9"), "ws.Columns(2).Hidden = True", 'S: ws.Range("A1").SpecialCells(xlCellTypeVisible).Address',
  'S: ws.Range("A1:C2,A5:C6").SpecialCells(xlCellTypeVisible).Address', "ws.Columns(2).Hidden = False")
T("TSpecial", "sc_more2", ws_("Spec11"), 'ws.Range("B2,C4,D3").ClearContents',
  'S: ws.Range("A1:C3,B2:D4").SpecialCells(xlCellTypeBlanks).Address', 'S: ws.Range("A1:B3,C1:D4").SpecialCells(xlCellTypeConstants).Address',
  'S: ws.Range("C1:D4,A1:B3").SpecialCells(xlCellTypeConstants).Address', 'N: ws.Range("A1:C3,B2:D4").SpecialCells(xlCellTypeConstants).Count')
T("TSpecial", "sc_last3", ws_("Spec12"), 'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address', 'ws.Range("H9").Value = 1',
  'ws.Range("H9").ClearContents', 'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address', "S: ws.UsedRange.Address",
  'ws.Range("J3").NumberFormat = "0.0"', 'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address', "ws.Rows(12).Hidden = True",
  'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address', "S: ws.UsedRange.Address", "ws.Rows(12).Hidden = False")
T("TSpecial", "sc_last4", ws_("Spec10"), 'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address',
  'S: AddrOf(ws.Range("A1:B2").SpecialCells(xlCellTypeBlanks))', 'S: AddrOf(ws.Range("A1").SpecialCells(xlCellTypeConstants))')
SHEETS += [("Area11", [10] * 4, [[(d("2024-01-05"), "date"), (1250, "money"), 5], [(d("2024-02-29"), "date"), (2100, "money"), 6],
                                  [(d("2024-03-01"), "date"), (99, "money"), 7]]), ("Area12", [10] * 12, []),
           ("Area13", [8, 12, 12, 12, 8, 8], FILTER_ROWS), ("Area14", [10] * 16, [[5, "txt", None, (d("2024-01-05"), "date"), True, 1.5]]),
           ("Area15", [8] * 3, []), ("Area16", [8, 12, 12, 12, 8, 8], FILTER_ROWS)]
SHEETS += [("Spec9", [8] * 5, [[r * 5 + c for c in range(1, 6)] for r in range(6)]), ("Spec10", [8], []),
           ("Spec11", [8] * 5, [[r * 5 + c for c in range(1, 6)] for r in range(6)]), ("Spec12", [8] * 10, [[1, 2, 3], [4, 5, 6], [7, 8, 9]])]
# ---------------------------------------------------------------------------------------------------------- collections
# VBA's own Collection; CollData holds the cells its tests read
MODULE_HEADERS["TColl"] = '''
Function CollItems(ByVal c As Collection) As String
    Dim x As Variant, s As String
    For Each x In c
        If IsObject(x) Then
            s = s & "Obj:" & TypeName(x) & ";"
        Else
            s = s & Show(x) & ";"
        End If
    Next x
    CollItems = s
End Function

Function Tens(ByVal n As Long) As Collection
    Dim c As New Collection, i As Long
    For i = 1 To n
        c.Add i * 10
    Next i
    Set Tens = c
End Function
'''


def told(statement):
    """A statement, then the error it raised: its number and description."""
    return ["Err.Clear", statement, 'X: Err.Number & "|" & Err.Description', "Err.Clear"]


T("TColl", "co_basic", "Set c = New Collection", 'c.Add "a"', 'c.Add "b", "kb"', 'c.Add 3, "k3"', "N: c.Count", "V: c(1)", "V: c.Item(2)",
  'V: c("kb")', 'V: c("KB")', 'V: c.Item("K3")', 'E: x = c("nope")', "E: x = c(0)", "E: x = c(4)", 'E: c.Add "dup", "KB"', "N: c.Count",
  "S: TypeName(c)", "S: CollItems(c)")
T("TColl", "co_errors", "Set c = New Collection", 'c.Add 1, "a"', *told('c.Add 2, "A"'), *told('x = c("zz")'), *told("x = c(5)"),
  *told("x = c"), *told("c(1) = 5"), *told("c.Add 3, 5"), *told("c.Remove 9"), *told("c.Item(1) = 5"), "N: c.Count", "V: c(1)")
T("TColl", "co_index", "Set c = New Collection", 'c.Add "a"', 'c.Add "b"', 'c.Add "c"', 'c.Add "k", "2"', "V: c(1.5)", "V: c(2.5)",
  "V: c(1.4)", 'V: c("2")', "x = 2", "V: c(x)", 'y = "3"', "E: z = c(y)", "V: c(CDbl(3))", "E: z = c(True)", "E: z = c(Empty)",
  "E: z = c(Null)", "E: z = c(-1)", 'V: c(ThisWorkbook.Worksheets("CollData").Range("D2"))',
  'V: c(ThisWorkbook.Worksheets("CollData").Range("D3"))', 'V: c(" 2")')
T("TColl", "co_place", "Set c = New Collection", 'c.Add "a"', 'c.Add "b"', 'c.Add "c", Before:=1', 'c.Add "d", After:=3',
  'c.Add "e", "ke", 2', 'c.Add "f", , , "ke"', "S: CollItems(c)", 'E: c.Add "g", , 0', 'E: c.Add "g", , 99', 'E: c.Add "g", , 1, 1',
  'E: c.Add "g", , "nokey"', 'E: c.Add "g", , , "nokey"', 'E: c.Add "g", , , 0', 'c.Add "h", After:=c.Count',
  'c.Add "i", Before:=c.Count', 'E: c.Add "j", Before:=c.Count + 1', 'E: c.Add "j", After:=c.Count + 1', 'E: c.Add "k", "KE", 1',
  'c.Add "l", , "KE"', "S: CollItems(c)", "N: c.Count", 'c.Add "m", , , "kE"', "S: CollItems(c)")
T("TColl", "co_remove", "Set c = New Collection", 'c.Add "a", "ka"', 'c.Add "b", "kb"', 'c.Add "c", "kc"', 'c.Add "d"', "c.Remove 2",
  "S: CollItems(c)", 'E: c.Remove "kb"', 'c.Remove "KA"', "S: CollItems(c)", "E: c.Remove 5", "E: c.Remove 0", 'E: c.Remove "1"',
  "E: c.Remove 1.5", "S: CollItems(c)", "c.Remove 1", "N: c.Count", "E: x = c(1)", 'c.Add "z", "ka"', 'V: c("ka")', 'E: c.Add "y", "kc"')
# Dim As New: the variable makes a new collection whenever it is used holding none
T("TColl", "co_new", "Dim c As New Collection", "N: c.Count", "c.Add 1", "Set c = Nothing", "N: c.Count", "V: c Is Nothing",
  "S: TypeName(c)", "Set d = c", "d.Add 5", "N: c.Count", "Set c = Nothing", "N: d.Count", "N: c.Count", "V: d Is c",
  "Dim e As Collection", "E: e.Add 1", "V: e Is Nothing", "Set e = New Collection", "N: e.Count", "Set e = d", "N: e.Count",
  "S: TypeName(e)")
# what a collection keeps: a Range itself, a value as it was, an array as it was when added
T("TColl", "co_value", ws_("CollData"), "Set c = New Collection", 'c.Add ws.Range("B1")', 'c.Add ws.Range("B1").Value',
  'ws.Range("B1").Value = 99', "V: c(1)", "V: c(2)", "S: TypeName(c(1))", "S: c(1).Address", "a = Array(1, 2, 3)", "c.Add a", "a(0) = 9",
  "V: c(3)(0)", "S: TypeName(c(3))", "Set inner = New Collection", 'inner.Add "x"', "c.Add inner", "V: c(4)(1)", 'inner.Add "y"',
  "N: c(4).Count", "E: c(3)(0) = 7", "V: c(3)(0)", "V: c(1) + 1", "x = c(3)", "x(1) = 8", "V: c(3)(1)", "S: CollItems(c)",
  "c(1).Value = 5", 'V: ws.Range("B1").Value')
T("TColl", "co_keys", ws_("CollData"), "Set c = New Collection", 'E: c.Add "a", 5', 'E: c.Add "b", 5.5', 'E: c.Add "c", True',
  'E: c.Add "d", Empty', 'E: c.Add "e", Null', 'E: c.Add "f", ws.Range("D1")', 'E: c.Add "g", ws.Range("D2")', 'E: c.Add "h", ""',
  "N: c.Count", "S: CollItems(c)", 'V: c("key1")', 'V: c("2")', 'V: c("5")', 'V: c("")', 'E: c.Add "i", "x" & 5')
# the usual way to a list without repeats: add each value under its own text, and let a repeat fail
T("TColl", "co_unique", ws_("CollData"), "Set c = New Collection", "For r = 1 To 11",
  "c.Add ws.Cells(r, 3).Value, CStr(ws.Cells(r, 3).Value)", "Next r", "N: c.Count", "S: CollItems(c)", 'V: c("APPLE")', 'V: c("É")')
# For Each over a collection that the loop changes
T("TColl", "co_each", "Set c = Tens(5)", 's = ""', "For Each x In c", 's = s & x & ","', "If x = 20 Then c.Remove 2", "Next", "S: s",
  "N: c.Count", "Set c = Tens(5)", 's = ""', "For Each x In c", 's = s & x & ","', "If x = 20 Then c.Remove 4", "Next", "S: s",
  "Set c = Tens(5)", 's = ""', "For Each x In c", 's = s & x & ","', "If x = 50 Then c.Add 60", "If x = 30 Then c.Add 5, Before:=1",
  "Next", "S: s", "S: CollItems(c)", "Set c = Tens(5)", 's = ""', "For Each x In c", 's = s & x & ","', "If x = 30 Then c.Remove 1",
  "Next", "S: s", "Set c = Tens(3)", 's = ""', "For Each x In c", 's = s & x & ","', "c.Remove 1", "Next", "S: s", "N: c.Count",
  "Set c = New Collection", 's = "none"', "For Each x In c", "s = s & x", "Next", "S: s")
T("TColl", "co_misc", ws_("CollData"), "Set c = New Collection", "c.Add 1", "N: VarType(c)", "V: IsObject(c)", "E: x = c", "Set d = c",
  "V: d Is c", "Set c = New Collection", "V: d Is c", "N: d.Count", "With d", ".Add 2", "N: .Count", "End With", "E: d(1) = 5",
  "V: d(1)", "S: TypeName(d(1))", "d.Add CLng(7)", "S: TypeName(d(3))", "d.Add 2.5", "S: TypeName(d(4))",
  'd.Add ws.Range("D1:D3")', "S: TypeName(d(5))", 's = ""', "For Each x In d", 's = s & TypeName(x) & ";"', "Next", "S: s",
  "S: CollItems(d)")
# an empty collection, never filled and emptied
T("TColl", "co_empty", "Set c = New Collection", "E: x = c(1)", "E: x = c(0)", "E: x = c(2)", 'E: x = c("k")', "E: c.Remove 1",
  'E: c.Remove "k"', "c.Add 5", "c.Remove 1", "E: x = c(0)", "E: x = c(2)", "E: c.Remove 1", "E: c.Add 6, , 1", "N: c.Count",
  "Set c = New Collection", "E: c.Add 7, , , 1", "N: c.Count")
# For Each over a collection that the loop adds to: right after the item it is on, at the end, and further on
T("TColl", "co_each2", "Set c = Tens(5)", 's = ""', "For Each x In c", 's = s & x & ","', "If x = 20 Then c.Add 25, After:=2", "Next",
  "S: s", "Set c = Tens(3)", 's = ""', "For Each x In c", 's = s & x & ","', "If x = 10 Then c.Add 40", "Next", "S: s",
  "Set c = Tens(5)", 's = ""', "For Each x In c", 's = s & x & ","', "If x = 20 Then c.Add 35, After:=3", "Next", "S: s")
# which keys are one: punctuation, letters that may stand for two, accents, and each letter against its capital
FOLD_PAIRS = [('"co-op"', '"coop"'), ('"O\'Brien"', '"OBrien"'), ('"a.b"', '"ab"'), ("ChrW(230)", '"ae"'), ("ChrW(223)", '"ss"'),
              ("ChrW(254)", '"th"'), ('"a"', "ChrW(224)")]
T("TColl", "co_fold", *[x for a, b in FOLD_PAIRS for x in ("Set c = New Collection", f"c.Add 1, {a}", f"E: c.Add 2, {b}")],
  *[x for lo, hi in ((65, 90), (192, 222)) for x in (
      's = ""', f"For i = {lo} To {hi}", "Set c = New Collection", "c.Add 1, ChrW(i + 32)", "Err.Clear", "c.Add 2, ChrW(i)",
      's = s & Err.Number & ","', "Next i", "S: s")])
# a Range kept in a collection, given a value through Item and through the collection itself
T("TColl", "co_objlet", ws_("CollData"), "Set c = New Collection", 'c.Add ws.Range("E1")', "E: c.Item(1) = 7",
  'V: ws.Range("E1").Value', "E: c(1) = 8", 'V: ws.Range("E1").Value', "V: c(1)")
COLL_DATA = [[None, 10, "apple", "key1"], [None, None, "Apple", 2], [None, None, "apple ", "2"]] + [
    [None, None, v] for v in (1, "1", 1.5, True, "True", None, "é", "É")]

SHEETS += [("CollData", [8] * 4, COLL_DATA)]

# ----------------------------------------------------------------------------------------------------- RemoveDuplicates
# Range.RemoveDuplicates as macros call it (Dupes1 to Dupes6): what counts as the same, which columns, the header, what
# moves. Excel for Mac 16.115 quit twice on earlier probes, both times after Columns was given an array variable as it
# stands (VBA passes it by reference) and an array of Longs, among calls with columns outside the range, as text,
# repeated or left out, Header:=xlGuess and hidden rows. None of those is tried here (MacroPress refuses them), and each
# module is recorded apart, so that a crash keeps the others' answers.
RD_KINDS = ["K", "apple", "Apple", "apple ", "APPLE", 1, "1", 2, (2, "n2"), 1.23, (1.234, "n2"), True, "TRUE", 0.3, None, None,
            None, None, None, None, (45296, "date"), 45296, "2024-01-05", "café", "CAFÉ", "cafe", "straße", "STRASSE", "x"]
T("TRemDup", "rd_kinds", ws_("Dupes1"), 'ws.Range("A15").Formula = "=0.1+0.2"', 'ws.Range("A18").Formula = "="""""',
  'ws.Range("A19:A20").Value = CVErr(xlErrNA)', 'E: ws.Range("A1:A29").RemoveDuplicates Columns:=1, Header:=xlYes',
  "S: ColJoin(ws, 1, 31)", "S: FJoin(ws, 1, 29)", "S: NFJoin(ws, 1, 29)", "S: ColJoin(ws, 2, 29)")
# both columns must match, each compared apart ("ab" and "c" is not "a" and "bc"); a column outside the range stays
RD_COLS = [["Name", "Region", "Amt", "out"], ["a", "N", 1, "o2"], ["a", "S", 2, "o3"], ["A", "n", 3, "o4"], ["b", "N", 4, "o5"],
           ["a", "S", 5, "o6"], ["b", "N", 6, "o7"], ["c", None, 7, "o8"], ["c", None, 8, "o9"], ["ab", "c", 9, "o10"],
           ["a", "bc", 10, "o11"]]
T("TRemDup", "rd_cols", ws_("Dupes2"), 'E: ws.Range("A1:C11").RemoveDuplicates Columns:=Array(1, 2), Header:=xlYes',
  "S: ColJoin(ws, 1, 11)", "S: ColJoin(ws, 2, 11)", "S: ColJoin(ws, 3, 11)", "S: ColJoin(ws, 4, 11)",
  'E: ws.Range("F1:H11").RemoveDuplicates Columns:=Array(2), Header:=xlNo', "S: ColJoin(ws, 6, 11)", "S: ColJoin(ws, 7, 11)",
  "S: ColJoin(ws, 8, 11)", "S: ColJoin(ws, 9, 11)")
RD_HEAD = [["x", None, "x", None, "x"], ["x", None, "x", None, "x"], ["y", None, "y", None, "y"], ["x", None, "x", None, "x"]]
T("TRemDup", "rd_header", ws_("Dupes3"), 'E: ws.Range("A1:A4").RemoveDuplicates Columns:=1',
  'E: ws.Range("C1:C4").RemoveDuplicates Columns:=1, Header:=xlNo', 'E: ws.Range("E1:E4").RemoveDuplicates Columns:=1, Header:=xlYes',
  "S: ColJoin(ws, 1, 4)", "S: ColJoin(ws, 3, 4)", "S: ColJoin(ws, 5, 4)")
# Columns as macros give it, each on a block of its own (A:B, D:E, G:H, J:K): an array held in a variable, in
# parentheses; the second column of the range; both columns, the second first; a number held in a variable
RD_ARGS = [sum(([*row, None] for _ in range(4)), []) for row in [["h1", "h2"], [1, "a"], [1, "a"], [2, "b"], [1, "c"]]]
T("TRemDup2", "rd_args", ws_("Dupes4"), "v = Array(1)", 'E: ws.Range("A1:B5").RemoveDuplicates Columns:=(v), Header:=xlYes',
  'E: ws.Range("D1:E5").RemoveDuplicates Columns:=2, Header:=xlYes', 'E: ws.Range("G1:H5").RemoveDuplicates Columns:=Array(2, 1), Header:=xlYes',
  "Dim colNo As Long", "colNo = 1", 'E: ws.Range("J1:K5").RemoveDuplicates Columns:=colNo, Header:=xlYes', 'S: ShowBlock(ws.Range("A1:B5"))',
  'S: ShowBlock(ws.Range("D1:E5"))', 'S: ShowBlock(ws.Range("G1:H5"))', 'S: ShowBlock(ws.Range("J1:K5"))')
# which text is the same: Latin-1's capital letters, each before its small one, then pairs that may or may not be one;
# FALSE and "false", 1 and TRUE, an error and its text
RD_FOLD = ["K", *(ch for i in range(192, 223) if i != 215 for ch in (chr(i), chr(i + 32))), "ß", "ss", "ae", "th", "a", "co-op",
           "coop", "o'brien", "obrien", False, "false", 1, True, None, "#DIV/0!"]
T("TRemDup2", "rd_fold", ws_("Dupes7"), f'ws.Range("A{len(RD_FOLD) - 1}").Value = CVErr(xlErrDiv0)',
  f'E: ws.Range("A1:A{len(RD_FOLD)}").RemoveDuplicates Columns:=1, Header:=xlYes', f"S: ColJoin(ws, 1, {len(RD_FOLD)})")
# formulas in the rows that move up (B7 points outside the range), formulas elsewhere that point into them (D), and a
# cell below the range (A9)
T("TRemDup3", "rd_formulas", ws_("Dupes5"), 'ws.Range("B2:B4").Formula = "=A2*2"', 'ws.Range("B5").Formula = "=$A$5*2"',
  'ws.Range("B6").Formula = "=A6*2"', 'ws.Range("B7").Formula = "=A7*2+F9"', 'ws.Range("D2").Formula = "=A5"',
  'ws.Range("D3").Formula = "=SUM(A2:A7)"', 'ws.Range("D4").Formula = "=B7"', 'ws.Range("D5").Formula = "=A4"',
  'ws.Range("D6").Formula = "=A2"', 'ws.Range("D7").Formula = "=A9"', 'E: ws.Range("A1:B7").RemoveDuplicates Columns:=1, Header:=xlYes',
  "S: FJoin(ws, 2, 7)", "S: FJoin(ws, 4, 7)", "S: ColJoin(ws, 1, 9)", "S: ColJoin(ws, 2, 7)", "S: ColJoin(ws, 4, 7)")
# more of what is the same: a blank cell, 0 and FALSE; two errors; one number in two formats that show it alike (0.00
# and #,##0.00), and in #,##0.00 written as a format of the workbook's own and as Excel's built-in one
RD_KINDS2 = ["K", None, 0, False, None, None, (5, "money"), (5, "n2"), (6, "money"), (6, "n4"), "x"]
T("TRemDup3", "rd_kinds2", ws_("Dupes8"), 'ws.Range("A5").Value = CVErr(xlErrNA)', 'ws.Range("A6").Value = CVErr(xlErrDiv0)',
  'E: ws.Range("A1:A11").RemoveDuplicates Columns:=1, Header:=xlYes', "S: ColJoin(ws, 1, 11)", "S: NFJoin(ws, 1, 11)")
# whole columns: the number formats that move, and the last cell afterwards
RD_WHOLE = [["K", None, "K2", "x"], [(5, "money"), None, "a", "x"], [7, None, "b", "x"], [(5, "money"), None, "a", "x"],
            [(8, "date"), None, "c", "x"], [7, None, "b"]]
T("TRemDup3", "rd_whole", ws_("Dupes6"), 'E: ws.Columns("A:A").RemoveDuplicates Columns:=1, Header:=xlYes', "S: ColJoin(ws, 1, 7)",
  "S: NFJoin(ws, 1, 7)", 'E: ws.Range("C:D").RemoveDuplicates Columns:=1, Header:=xlYes', "S: ColJoin(ws, 3, 7)", "S: ColJoin(ws, 4, 7)",
  'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address', "S: ws.UsedRange.Address",
  'S: ws.Range("A1").SpecialCells(xlCellTypeLastCell).Address')
# columns with formats of their own (A #,##0.00, B unlocked), their cells too: what the cells left empty become
T("TRemDup4", "rd_styles", ws_("Dupes9"), 'E: ws.Range("A1:B5").RemoveDuplicates Columns:=1, Header:=xlYes', "S: ColJoin(ws, 1, 6)",
  "S: NFJoin(ws, 1, 6)", 'V: ws.Range("B2").Locked', 'V: ws.Range("B4").Locked', 'V: ws.Range("B5").Locked', 'V: ws.Range("B6").Locked')
SHEETS += [("Dupes1", [16, 8], [[v, f"b{i}"] for i, v in enumerate(RD_KINDS, 1)] + [[], ["below"]]),
           ("Dupes2", [8] * 9, [r + [None] + r for r in RD_COLS]), ("Dupes3", [8] * 5, RD_HEAD), ("Dupes4", [8] * 12, RD_ARGS),
           ("Dupes5", [8] * 6, [["K", "Twice", None, "ref"], [1], [2], [1], [3], [2], [4], [], [100]]),
           ("Dupes6", [12, 8, 8, 8], RD_WHOLE), ("Dupes7", [10], [[v] for v in RD_FOLD]), ("Dupes8", [12], [[v] for v in RD_KINDS2]),
           ("Dupes9", [(10, "money"), (10, "unlocked")], [[(k, "money"), (n, "unlocked")] for k, n in
                                                         [("K", "h"), ("a", 1), ("b", 2), ("a", 3), ("b", 4)]])]

# ------------------------------------------------------------------------------------------------ numbers shown as text
# 4.1: what a number format shows of a number, through TEXT (from VBA, so that no column's width comes into it) and
# through Text (of a cell in a column wide enough for all of it, Shown!A1). Dates and times are 4.2's.
SHOW_TEXT = [
    # digits, rounding (half away from 0, on the 15-digit number) and a negative that rounds to nothing
    ("1234.5", "0"), ("-1234.5", "0"), ("2.5", "0"), ("-0.4", "0"), ("-0.001", "0.00"), ("1.005", "0.00"), ("0", "0.00"),
    ("1234567.891", "#,##0.00"), ("-1234567", "#,##0"), ("999999.5", "#,##0"), ("123", "00000"), ("0.25", "0.0#"), ("1.5", "0.0#"),
    ("0", "#"), ("0.5", "#.##"), ("5", "#.##"), ("1.5", "0.0?"), ("5", "??0.00"), ("12345", "000-00"), ("1234.5678", "#,##0.000"),
    # thousands dropped by trailing commas, and percentages
    ("1234567", "#,"), ("1234567", "0.0,,"), ("123456789", '#,##0,,"M"'), ("500", "0,"), ("499", "0,"), ("0.125", "0%"),
    ("0.12345", "0.00%"), ("-0.5", "0%"), ("1234567", "#,##0.0,"),
    # what stands as it is: quoted, escaped, bare, a space as wide as a character, a currency
    ("1234.5", '"$"#,##0.00'), ("1234.5", "$#,##0.00"), ("-1234.5", '"$"#,##0.00'), ("-5", "$0"), ("1234.5", '#,##0.00 "USD"'),
    ("5", "\\#0"), ("5", "0\\%"), ("-5", '0" kg"'), ("5", "+0;-0;0"), ("-5", "+0;-0;0"), ("5", "(0)"), ("5", "0_)"), ("-5", "0_);(0)"),
    ("1234.5", "[$€-407] #,##0.00"), ("1234.5", "#,##0.00 [$€-407]"), ("1234.5", "[$USD] #,##0.00"), ("1234.5", "£#,##0.00"),
    ("1234.5", "[$¥-411]#,##0"), ("5", "[$-409]0.00"),
    # sections, colours and conditions
    ("-5", "0;(0)"), ("0", '0;-0;"zero"'), ("-5", "0;;"), ("0", "0;;"), ("5", ";;;"), ('"abc"', '0;0;0;"text: "@'), ('"abc"', "0.00"),
    ("-5", "[Red]0;[Blue]-0"), ("5", "[Red]0.00"), ("-5", "#,##0.00_);[Red](#,##0.00)"), ("0", "0;-0"), ("-0.4", "0;(0)"),
    ("-0.4", '0;-0;"zero"'), ("-5", "0.0;"), ("5", "0.0;"), ("-5", "0;0"), ("1500", '[>=1000]#,##0,"K";0'), ("999", '[>=1000]#,##0,"K";0'),
    ("-5", '[>=1000]#,##0,"K";0'), ("2500000", '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0'), ("2500", '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0'),
    ("5", '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0'), ("-2500", '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0'), ("-5", '[<0]"neg";0'),
    # scientific
    ("12345.678", "0.00E+00"), ("0.00012345", "0.00E+00"), ("-12345", "0.00E+00"), ("0", "0.00E+00"), ("12345", "##0.0E+0"),
    ("5", "0E+0"), ("12345", "0.0E-00"), ("0.00012345", "0.0E-00"),
    # General, at most 11 characters
    ("1 / 3", "General"), ("2 / 3", "General"), ("-1 / 3", "General"), ("123.456789012", "General"), ("1234567.891234", "General"),
    ("12345678.9", "General"), ("12345678901#", "General"), ("123456789012#", "General"), ("-12345678901#", "General"),
    ("1E+15", "General"), ("1.5E-10", "General"), ("0.000012345", "General"), ("0.0001234567", "General"), ("0.00001", "General"),
    ("0.000001", "General"), ("0.0000001", "General"), ("12345.6789012345", "General"), ("0.1 + 0.2", "General"), ("1E+100", "General"),
    ("99999999999.5", "General"), ("999999999999#", "General"), ("-0.5", "General"), ("1E-20", "General"), ("5", '"x"General'),
    # what TEXT makes of values other than numbers, and of codes with fills and spaces
    ("True", "0"), ("Empty", "0"), ('"123"', "0.00"), ('"1,234"', "0"), ('""', "0"), ("1234.5", '""'), ("5", "@"), ('"abc"', "@"),
    ("1234.5", '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'), ("0", '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'),
    ('"abc"', '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'), ("5", "general"), ("5", "**0"), ("-1234.5", "$#,##0.00_);($#,##0.00)"),
    # where General turns to an exponent, and rounding that carries
    ("0.0000123456", "General"), ("0.00009999999", "General"), ("1E-9", "General"), ("1.5E-9", "General"), ("1E-10", "General"),
    ("1.23E-7", "General"), ("1.234567E-7", "General"), ("1.23456789E-10", "General"), ("1.23456789E+100", "General"),
    ("-123456789012#", "General"), ("99999999999.4", "General"), ("1234567890.5", "General"), ("0.99999999999", "General"),
    ("9999999.9999", "General"), ("9.999996E+20", "General"), ("-5", 'General" kg"'), ("-0.5", "General;(General)"),
    # the sign where a format is text alone, and under conditions
    ("-5", '""'), ("-5", '"abc"'), ("-5", "[<0]0.0;0"), ("-5", "[<=0]0.0;0"), ("-5", "[<100]0.0;0"), ("5", "[<100]0.0;0"),
    ("-200", "[>100]0;[<-100]0.0;0"), ("-50", "[>100]0;[<-100]0.0;0"), ("-0.4", "[>=1000]0;0"), ("-5", "[>100]0;0.0"),
    ("-5", "[>-10]0.0;0"), ("-5", "[>=1000]0;[>=100]0.0;0.00"), ("-1", "[=-1]0.0;0"),
    # what stands between and after digits, and a few codes met in finance
    ("5551234567#", "(000) 000-0000"), ("5", "0.0x"), ("-5", "0.0 x"), ("5", '0.0"x"'), ("5", "0,000"),
    ("-1234.5", "#,##0.00;[Red]-#,##0.00"), ("-0.285", "0%;(0%)"), ("1.23456789012345E+20", "0"), ("0.1 + 0.2", "0.00000000000000000"),
    # scientific: rounding that carries, and exponents in steps of the digits before the point
    ("9.999", "0.00E+00"), ("999.96", "##0.0E+0"), ("0.00012", "##0.0E+0"), ("1234567", "##0.0E+0"), ("1E+100", "0.00E+00"),
    ("-0.00012", "0E+00;(0E+00)"), ("0", "##0.0E+0"), ("123456", "##0.0E+0"),
    # numbers as text, and text through a format
    ("1 / 3", "@"), ("123456789012#", "@"), ("5", '"pre "@'), ("-5", "0;0;0;@"), ('"5%"', "0.00"), ('"abc"', ";;;"), ('"abc"', "0;-0;;@"),
    ('"abc"', '"x"0'), ("False", "0.00"), ('"abc"', '"pre "@'), ("-5", ""),
    # a condition that leaves the next section the negatives, and one condition before three sections
    ("-5", "[>=0]0;0.0"), ("-5", "[>0]0;0.0"), ("-5", '[>=1000]0.0,"K";0.0;0'), ("0", '[>=1000]0.0,"K";0.0;0'), ("5", '[>=1000]0.0,"K";0.0;0'),
    # a minus with no digit to go by, text that reads as a number, and the rarer places of digits and commas
    ("-0.4", "#"), ("-0.4", '"abc"'), ("-20", "[>-10]0;0.0"), ("-5", "_(0_)"), ('"007"', "@"), ('"123"', '"t: "@'), ("True", "@"),
    ("1234567", "#,##0,.0"), ("5.25", ".00"), ("5", "###-####"), ("5", "?,??0"), ("12345", "00.0E+0"), ("12345", "#.##E+0"),
    ("5", "0;@"), ("-5", "0;@"), ('"abc"', "0;@"), ('"abc"', "0;-0;@"), ("0", "0;-0;@"), ("-5", "[<-10]0;[<0]0.0;0"), ("5", "[<0]0.00"), ("-5", "[>0]0.00"),
]
for k in range(0, len(SHOW_TEXT), 15):
    T("TShow1", f"sh_text{k // 15 + 1:02d}", *[f"S: Application.WorksheetFunction.Text({v}, {q(c)})" for v, c in SHOW_TEXT[k : k + 15]])
# Text of a cell, in a column wide enough: the codes a macro gives NumberFormat, and text in a cell of one
SHOW_CELL = [
    ("1234.5", "0"), ("-0.4", "0"), ("-0.001", "0.00"), ("1.005", "0.00"), ("1234567.891", "#,##0.00"), ("0", "#"), ("0.5", "#.##"),
    ("1.5", "0.0?"), ("5", "??0.00"), ("12345", "000-00"), ("123456789", '#,##0,,"M"'), ("0.125", "0%"), ("-1234.5", '"$"#,##0.00'),
    ("1234.5", '#,##0.00 "USD"'), ("5", "0_)"), ("-5", "0_);(0)"), ("1234.5", "[$€-407] #,##0.00"), ("1234.5", "[$USD] #,##0.00"),
    ("-5", "0;(0)"), ("0", '0;-0;"zero"'), ("-5", "0;;"), ('"abc"', '0;0;0;"text: "@'), ('"abc"', "0.00"), ("-5", "#,##0.00_);[Red](#,##0.00)"),
    ("-0.4", "0;(0)"), ("1500", '[>=1000]#,##0,"K";0'), ("-5", '[>=1000]#,##0,"K";0'), ("12345.678", "0.00E+00"), ("12345", "##0.0E+0"),
    ("1 / 3", "General"), ("123456789012#", "General"), ("0.000012345", "General"), ("0.0000001", "General"), ("1E-20", "General"),
    ("True", "0.00"), ("1234.5", "$#,##0.00_);($#,##0.00)"), ("-1234.5", "$#,##0.00_);($#,##0.00)"), ("0.0000123456", "General"),
    ("1234567890.5", "General"), ("-123456789012#", "General"), ("5", '0.0"x"'), ('"abc"', ";;;"), ('"abc"', "0;-0;;@"),
    ("-5", '"abc"'), ("-5", "[<0]0.0;0"), ("5551234567#", "(000) 000-0000"), ("-0.00012", "0.0E+00"),
]
for k in range(0, len(SHOW_CELL), 5):
    T("TShow2", f"sh_cell{k // 5 + 1:02d}", ws_("Shown"),
      *[x for v, c in SHOW_CELL[k : k + 5] for x in (f'ws.Range("A1").NumberFormat = {q(c)}', f'ws.Range("A1").Value = {v}',
                                                     'S: ws.Range("A1").Text')])
# TEXT in formulas, over cells: C1:C7 of Shown2 hold 1234.5, text, TRUE, a blank, an error, "12" and -0.4
TF("TShow3", "sh_formula", "Shown2", "E", ['=TEXT(C1,"#,##0.00")', '=TEXT(C2,"0.00")', '=TEXT(C3,"0.00")', '=TEXT(C4,"0.00")', '=TEXT(C5,"0.00")',
                                           '=TEXT(C6,"0.00")', '=TEXT(C7,"0;(0)")', '=TEXT(C1,)', "=TEXT(C1,0)", '=TEXT(,"0.0")', '=TEXT(C1,C4)',
                                           '="Total: "&TEXT(C1*2,"$#,##0")', '=TEXT(C1,"0;0;0;0;0")', '=TEXT(1/3,"0.0%")', '=TEXT(-C1,"#,##0.0_);(#,##0.0)")'],
   setup=['ThisWorkbook.Worksheets("Shown2").Range("C5").Formula = "=NA()"'])
T("TShow3", "sh_spill", ws_("Shown2"), 'ws.Range("G1").Formula2 = "=TEXT(C1:C3,""0.0"")"', 'S: ws.Range("G1").Value', 'S: ws.Range("G2").Value',
  'S: ws.Range("G3").Value')
T("TShow3", "sh_colour", 'S: Application.WorksheetFunction.Text(5, "[Color10]0")')
# What Find and a filter match is what the cells show: J2:J6 of Shown3 hold 5, -5, 1234.5, 5 and 0.05. An amount with a $
# a filter does not find by its text, and a number it never finds by a wildcard.
SHOWN_SETUP = [ws_("Shown3"), 'ws.Range("J2:J3").NumberFormat = "$#,##0.00_);($#,##0.00)"', 'ws.Range("J4").NumberFormat = "0.0,""K"""',
               'ws.Range("J5").NumberFormat = "0.00"', 'ws.Range("J6").NumberFormat = "0.0%"']
T("TShow3", "sh_filter", *SHOWN_SETUP,
  *[x for f in ('"1.2K"', '"5.0%"', '"=*K"', '"5"', '"<>1.2K"', 'Array("5.0%", "1.2K"), xlFilterValues')
    for x in (f'ws.Range("J1:J6").AutoFilter 1, {f}', "S: Vis(ws)")], "ws.AutoFilterMode = False")
SHOWN_KINDS = [("0.000", "5.000"), ("0.00_)", "6.00"), ("(0.00)", "(7.00)"), ('0"" kg""', "8 kg"), ("£0.00", "£9.00")]  # 5 to 9 in L2:L6
T("TShow3", "sh_filter2", ws_("Shown3"), *[f'ws.Range("L{r}").NumberFormat = "{c}"' for r, (c, _t) in enumerate(SHOWN_KINDS, 2)],
  *[x for _c, t in SHOWN_KINDS for x in (f'ws.Range("L1:L6").AutoFilter 1, "{t}"', "S: Vis(ws)")], "ws.AutoFilterMode = False")
T("TShow3", "sh_filter3", *SHOWN_SETUP, *[x for f in ("$5.00", "($5.00)") for x in (f'ws.Range("J1:J6").AutoFilter 1, "{f}"', "S: Vis(ws)")],
  "ws.AutoFilterMode = False")
T("TShow3", "sh_filter4", ws_("Shown3"), 'ws.Range("N2").Formula = "=1/3"', 'ws.Range("N3").Value = 123456789012#', 'ws.Range("N4").Formula = "=0.1+0.2"',
  *[x for f in ("0.333333333", "0.333333333333333", "1.23457E+11", "123456789012", "0.3", "<>0.333333333")
    for x in (f'ws.Range("N1:N6").AutoFilter 1, "{f}"', "S: Vis(ws)")], "ws.AutoFilterMode = False")
T("TShow3", "sh_find", *SHOWN_SETUP, *[f'S: AddrOf(ws.Range("J2:J6").Find({q(w)}, LookIn:=xlValues, LookAt:=xlPart))' for w in ("($5", "1.2K", "5.0%", "$5.00")])
SHEETS += [("Shown", [40], []), ("Shown2", [10] * 8, [[None, None, v] for v in (1234.5, "abc", True, None, None, "12", -0.4)]),
           ("Shown3", [16] * 14, [[None] * 9 + [v, None, w, None, w] for v, w in zip(("K", 5, -5, 1234.5, 5, 0.05), ("L", 5, 6, 7, 8, 9), strict=True)])]

# --- dates and times shown as text (4.2), the same way: TEXT, a cell's text, then filters, Find and duplicates over dates
SHOW_DATE = [  # 45296 is Friday 5 January 2024
    ("45296", "d"), ("45296", "dd"), ("45296", "ddd"), ("45296", "dddd"), ("45296", "ddddd"), ("45296", "m"), ("45296", "mm"),
    ("45296", "mmm"), ("45296", "mmmm"), ("45296", "mmmmm"), ("45296", "mmmmmm"), ("45296", "y"), ("45296", "yy"), ("45296", "yyy"),
    ("45296", "yyyy"), ("45296", "yyyyy"), 
    *[(str(n), "ddd dddd, mmm mmmm") for n in (45323, 45353, 45386, 45418, 45448, 45480, 45512, 45544, 45567, 45599, 45651)],
    # the usual codes
    ("45296", "m/d/yyyy"), ("45296", "mm/dd/yyyy"), ("45296", "dd/mm/yyyy"), ("45296", "yyyy-mm-dd"), ("45296", "d-mmm-yy"),
    ("45296", "dd-mmm-yyyy"), ("45296", "mmm-yy"), ("45296", "mmmm yyyy"), ("45296", "mmm d, yyyy"), ("45296", "dddd, mmmm d, yyyy"),
    ("45296", "yyyymmdd"), ("45296", "yymm"), ("45296", "dd.mm.yyyy"), ("45296", "yyyy/mm/dd"), ("45296", "MMM-YY"), ("45296", "YYYY-MM-DD"),
    ("45296", 'd "of" mmmm'), ("45296", "d\\-mmm"), ("45296", 'mmm"-"yy'), ("45296", "_(d_)"), ("45296", "* d"), ("45296", "[Red]d-mmm"),
    ("45296", "m/d/yy;@"), ("45296", "[$-409]mmmm d, yyyy;@"), ("45296", "[$-en-US]mmmm d, yyyy"), ("45296", "[$-809]d mmmm yyyy"),
    ("45544", "[$-809]mmm"), ("DateSerial(2024, 1, 5)", "yyyy-mm-dd"),
    # times: 0.546886574074074 is 13:07:31
    ("0.546886574074074", "h:mm"), ("0.546886574074074", "hh:mm"), ("0.546886574074074", "h:mm:ss"), ("0.546886574074074", "hh:mm:ss"),
    ("0.546886574074074", "h:mm AM/PM"), ("0.546886574074074", "h:mm:ss AM/PM"), ("0.546886574074074", "hh:mm am/pm"),
    ("0.546886574074074", "h AM/PM"), ("0.546886574074074", "h:mm A/P"), ("0.546886574074074", "h:mm a/p"), ("0.546886574074074", "AM/PM"),
    ("0.546886574074074", "AM/PM h:mm"), ("0.25", "h:mm AM/PM"), ("0.5", "h:mm AM/PM"), ("0", "h:mm AM/PM"), ("0", "hh:mm A/P"),
    ("0.546886574074074", "h"), ("0.546886574074074", "hhh"), ("0.546886574074074", "s"), ("0.546886574074074", "sss"),
    ("0.546886574074074", "mm:ss"), ("0.546886574074074", "m:ss"), ("0.546886574074074", "mm:ss.0"), ("0.546886574074074", "ss.00"),
    ("0.54688712345", "h:mm:ss.000"), ("0.54688712345", "mm:ss.0"), ("0.54688712345", "s.0"),
    ("0.54688712345", "h:mm:ss"), ("45296.546886574074", "yyyy-mm-dd hh:mm:ss"), ("45296.546886574074", "m/d/yyyy h:mm"),
    ("45296.546886574074", "yyyymmddhhmmss"), ("45296.546886574074", "yyyymmdd_hhmm"), ("45296.546886574074", "yyyymmdd-hhmmss"),
    ("DateSerial(2024, 1, 5) + TimeSerial(13, 7, 31)", "dd-mmm-yy h:mm AM/PM"), ("0.546886574074074", "[$-409]h:mm:ss AM/PM;@"),
    
    # m: a month, or minutes
    ("45296.546886574074", "h m"), ("45296.546886574074", "m h"), ("45296.546886574074", "m s"), ("45296.546886574074", "s m"),
    ("45296.546886574074", 'h "x" mm'), ("45296.546886574074", 'hh"h"mm'), ("45296.546886574074", "h d m"), ("45296.546886574074", "h:m:m"),
    ("45296.546886574074", "m:m:s"), ("45296.546886574074", "hh:mm mm/dd"), ("45296.546886574074", "h:mmm"), ("45296.546886574074", "mmm:ss"),
    ("45296.546886574074", "h AM/PM mm"), ("45296.546886574074", "mm AM/PM"), ("45296.546886574074", "h:mm:ss mm"), ("45296.546886574074", "[h] m"),
    ("45296.546886574074", "h/m"), ("45296.546886574074", "h.mm"), ("45296.546886574074", "ss mm hh"),
    # hours, minutes and seconds beyond a day
    ("1.5", "[h]:mm"), ("1.546886574074074", "[h]:mm:ss"), ("1.546886574074074", "[hh]:mm"), ("0.1", "[hh]:mm"), ("0.1", "[hhh]:mm"),
    ("1.546886574074074", "[m]"), ("1.546886574074074", "[mm]:ss"), ("0.001", "[mm]:ss"), ("1.546886574074074", "[s]"), ("0.00001", "[ss]"),
    ("1.54688712345", "[s].00"), ("1.546886574074074", "h:mm"), ("1.546886574074074", "d h:mm"), 
    ("100000.5", "[h]:mm"), ("0", "[h]:mm:ss"), ("45296", "[h]"), ("1.5", "[H]:MM"), ("1.5", '[h]"h "mm"m"'),
    # where a time is rounded, and what carries
    ("0.5208217592", "h:mm"), ("0.5208333333", "h:mm"), ("0.520833333", "h:mm"), ("0.52083333", "h:mm"), ("0.5208333", "h:mm:ss"),
    ("0.520833", "h:mm:ss"), ("0.52083", "h:mm"), ("0.520828", "h:mm:ss"), ("0.520828", "h:mm"), ("0.999999", "h:mm:ss"), ("0.999999", "h:mm"),
    ("0.99999999", "h:mm:ss"), ("0.99999999", "h:mm"), ("0.99999999", "h"), ("45296.999999", "yyyy-mm-dd"), ("45296.999999", "yyyy-mm-dd h:mm:ss"),
    ("45296.999999", "yyyy-mm-dd h:mm"), ("45296.99999999", "yyyy-mm-dd"), ("45296.99999999", "d h"), ("0.999999", "[h]:mm:ss"),
    ("0.999999", "[h]:mm"), ("0.999999", "[h]"), ("0.0416666", "[h]"), ("1 / 24", "[h]"), ("7 / 24", "h:mm"), ("0.1 + 0.2", "h:mm:ss"),
    ("0.0006944", "[m]"), ("0.0006944", "m:ss"), ("0.000005", "h:mm:ss"), ("0.000006", "h:mm:ss"), ("0.0000058", "s.0"), ("0.0000058", "ss.00"),
    ("0.99999999", "h:mm:ss.000"), ("0.999999999", "h:mm:ss.000"), ("0.5208217592", "h AM/PM"), ("0.499999", "h:mm:ss AM/PM"), ("0.499999", "h:mm AM/PM"),
    # the ends of the calendar, and what is no date
    ("0", "yyyy-mm-dd"), ("0", "ddd d mmm yyyy"), ("0.5", "m/d/yyyy h:mm"), ("1", "yyyy-mm-dd ddd"), ("59", "yyyy-mm-dd ddd"),
    ("60", "yyyy-mm-dd ddd"), ("61", "yyyy-mm-dd ddd"), ("366", "yyyy-mm-dd"), ("367", "yyyy-mm-dd"), ("2958465", "yyyy-mm-dd dddd"),
    ("2958466", "yyyy-mm-dd"), ("2958465.99999999", "yyyy-mm-dd h:mm:ss"), ("-1", "yyyy-mm-dd"), ("-0.5", "h:mm"), ("-0.5", "[h]:mm"),
    ("2958466", "h:mm"), ("2958466", "[h]:mm"), ("-0.000001", "h:mm:ss"),
    # sections
    ("-5", 'yyyy-mm-dd;"neg"'), ("0", 'd-mmm-yy;;"-"'), ("45296", "d-mmm-yy;;"), ("-45296", "yyyy;yyyy"), ("-45296", "0;yyyy"), ("45296", "0;yyyy"),
    ("1.5", '[>=1]d "days";h:mm'), ("0.25", '[>=1]d "days";h:mm'), ("0.25", "[<1]h:mm;yyyy-mm-dd"), ("45296", "[<1]h:mm;yyyy-mm-dd"),
    ("0", "h:mm;@"), ("-0.25", "[<0]h:mm;0"), ("45296", "[>100]yyyy"), ("5", "[>100]yyyy"),
    # with digits, and values that are no number
    ("45296", "d,mmm"), 
    ('"abc"', "yyyy-mm-dd"), ('"abc"', "h:mm;@"), ("True", "yyyy"), ("Empty", "yyyy-mm-dd"), ('"45296"', "yyyy-mm-dd"), ('"45296"', "m/d/yy;@"),
]
for k in range(0, len(SHOW_DATE), 15):
    T("TShow4", f"sd_text{k // 15 + 1:02d}", *[f"S: Application.WorksheetFunction.Text({v}, {q(c)})" for v, c in SHOW_DATE[k : k + 15]])
# A cell's text: Excel's own formats of dates and times first, under what the region makes of the short date
SHOW_DATE_CELL = [
    ("45296", "m/d/yyyy"), ("45296.546886574074", "m/d/yyyy h:mm"), ("45296", "d-mmm-yy"), ("45296", "d-mmm"), ("45296", "mmm-yy"),
    ("0.546886574074074", "h:mm AM/PM"), ("0.546886574074074", "h:mm:ss AM/PM"), ("0.546886574074074", "h:mm"), ("0.546886574074074", "h:mm:ss"),
    ("0.546886574074074", "mm:ss"), ("1.546886574074074", "[h]:mm:ss"), ("0.54688712345", "mm:ss.0"), ("45296", "yyyy-mm-dd"), ("45296", "dd/mm/yyyy"),
    ("45296", "mm/dd/yyyy"), ("45296", "dddd, mmmm d, yyyy"), ("45296", "[$-409]mmmm d, yyyy;@"), ("45296", "m/d/yy;@"), ("45296.5", "yyyy-mm-dd hh:mm"),
    ("DateSerial(2024, 1, 5)", "mmm d, yyyy"), ("0", "yyyy-mm-dd"), ("60", "d-mmm-yy"), ("0", 'd-mmm-yy;;"-"'), ("-5", 'yyyy;"neg"'), ('"abc"', "yyyy-mm-dd"),
    ("45296.999999", "yyyy-mm-dd hh:mm:ss"), ("45296.999999", "yyyy-mm-dd hh:mm"), ("0.999999", "h:mm:ss"), ("0.99999999", "h:mm"), ("45296.99999999", "yyyy-mm-dd"),
    ("1.5", "[h]:mm"), ("True", "yyyy-mm-dd"),
]
for k in range(0, len(SHOW_DATE_CELL), 5):
    T("TShow5", f"sd_cell{k // 5 + 1:02d}", ws_("Shown"),
      *[x for v, c in SHOW_DATE_CELL[k : k + 5] for x in (f'ws.Range("A1").NumberFormat = {q(c)}', f'ws.Range("A1").Value = {v}',
                                                          'S: ws.Range("A1").Text')])
TF("TShow5", "sd_formula", "Shown4", "J", ['=TEXT(A2,"mmm-yy")', '=TEXT(A2,"yyyymmdd")&"-"&TEXT(A6,"hhmm")', '=TEXT(DATE(2024,12,25),"dddd")', '="As of "&TEXT(A3,"d mmm yyyy")',
                                           '=TEXT(A8,"yyyy")', '=TEXT(A20,"yyyy-mm-dd")', '=TEXT(TIME(13,5,0),"h:mm AM/PM")', '=TEXT(A3-A2,"[h]")',
                                           '=TEXT(A2-A3,"d")', '=TEXT(EOMONTH(A2,0),"d mmm")', '=TEXT(A2:A3,"mmm")', '=TEXT(WEEKDAY(A2),"ddd")', '=TEXT(A2,"mmm")="Jan"'])
# What VBA reads a cell of time beyond a day as: a Date or a Double
T("TShow5", "sd_elapsed", ws_("Shown5"), *[x for c in ("[h]:mm", "[h]:mm:ss", "[mm]:ss", "[h]", "[m]", "[ss]", "h:mm", "[h]:mm;@", "[Red]h:mm", "[$-409]h:mm AM/PM")
  for x in (f'ws.Range("L9").NumberFormat = "{c}"', 'ws.Range("L9").Value2 = 45296.5', 'S: TypeName(ws.Range("L9").Value)')])
T("TShow5", "sd_elapsed_fill", ws_("Shown5"), *[x for c in ("[h]:mm", "[h]:mm:ss", "[h]", "[mm]:ss", "h:mm") for x in ('ws.Range("L9:L11").Clear', f'ws.Range("L9").NumberFormat = "{c}"',
  'ws.Range("L9").Value2 = 1.5', 'ws.Range("L9").AutoFill ws.Range("L9:L11")', 'S: ws.Range("L10").Value2 & "|" & ws.Range("L11").Value2')])
# The room a date needs: columns of Shown5 that show it whole, and columns too narrow or, for 2024-12-25 at 10, only just wide enough
ROOM = [6, 7, 8, 9, 10, 11, 12, 14, 24, 27, 30, 34]
for n, (v, c, wide, narrow) in enumerate([("45651", "dddd, mmmm d, yyyy", 11, (9, 10)), ("0.520833333333333", "h:mm AM/PM", 4, (3,)),
                                          ("45651", "yyyy-mm-dd", 6, (4, 5))], 1):
    T("TShow5", f"sd_room{n}", ws_("Shown5"), *[x for i in range(wide, 13) for x in (f"ws.Cells({n}, {i}).NumberFormat = {q(c)}", f"ws.Cells({n}, {i}).Value = {v}",
                                                                                    f"S: ws.Cells({n}, {i}).Text")])
    for i in narrow:
        T("TShow8", f"sd_narrow{n}_{ROOM[i - 1]}", ws_("Shown5"), f"ws.Cells({n}, {i}).NumberFormat = {q(c)}", f"ws.Cells({n}, {i}).Value = {v}", f"S: ws.Cells({n}, {i}).Text")
# Filters over dates. Rows 2 to 9 of Shown4 hold 5 Jan 2024, 25 Jan, 1 May, 31 Dec 2023, 5 Jan 12:00, the text 1/25/2024, 5 and 25 Jan 2025,
# as numbers: A shown as yyyy-mm-dd, B as Excel's short date, C as d-mmm-yy, D as mmm-yy, E in General, F as times
SHOWN_DATES = [45296, 45316, 45413, 45291, 45296.5, "1/25/2024", 5, 45682]
SHOWN_DATE_SETUP = [ws_("Shown4"), *[f'ws.Range("{c}2:{c}9").NumberFormat = "{f}"' for c, f in (("A", "yyyy-mm-dd"), ("B", "m/d/yyyy"), ("C", "d-mmm-yy"), ("D", "mmm-yy"))]]


def filter_dates(name, column, *criteria):
    T("TShow6", name, *SHOWN_DATE_SETUP, *[x for f in criteria for x in (f'ws.Range("{column}1:{column}9").AutoFilter 1, {f}', "S: Vis(ws)")], "ws.AutoFilterMode = False")


for k, col in enumerate("ABCDE", 1):
    filter_dates(f"sd_more{k}", col, '">=1/25/2024"', '">=25/1/2024"', '">1/25/2024"', '"<1/25/2024"', '"<=1/5/2024"', '">=1/5/2024"', '"<5/1/2024"', '">=45316"', '"<45316"',
                 '">=2024-01-25"', '">=25-Jan-2024"', '">=25-Jan-24"', '">=1/25/24"', '">=Jan 25, 2024"')
    filter_dates(f"sd_is{k}", col, '"1/25/2024"', '"=1/25/2024"', '"25/1/2024"', '"2024-01-25"', '"=2024-01-25"', '"25-Jan-24"', '"Jan-24"', '"45316"', '"=45316"', '"1/25/24"',
                 '"1/5/2024"', '"5/1/2024"', '"25-Jan-2024"', '"=*2024*"', '"=2024*"')
    filter_dates(f"sd_not{k}", col, '"<>1/25/2024"', '"<>2024-01-25"', '"<>25-Jan-24"', '"<>45316"', '"<>25/1/2024"', '"<>1/5/2024"', '"<>*2024*"')
    filter_dates(f"sd_given{k}", col, "DateSerial(2024, 1, 25)", "CLng(DateSerial(2024, 1, 25))", "CDbl(DateSerial(2024, 1, 25))", '">=" & DateSerial(2024, 1, 25)',
                 '">=" & CLng(DateSerial(2024, 1, 25))', '">=" & Format(DateSerial(2024, 1, 25), "mm/dd/yyyy")', '">=" & Format(DateSerial(2024, 1, 5), "mm/dd/yyyy")',
                 '"<" & Format(DateSerial(2024, 5, 1), "mm/dd/yyyy")', "DateSerial(2024, 1, 5)")
    filter_dates(f"sd_list{k}", col, 'Array("2024-01-25", "2024-01-05"), xlFilterValues', 'Array("25-Jan-24", "5-Jan-24"), xlFilterValues', 'Array("1/25/2024", "1/5/2024"), xlFilterValues',
                 'Array("Jan-24"), xlFilterValues', 'Array("45316", "5"), xlFilterValues', 'Array("1/25/24", "25/1/2024"), xlFilterValues',
                 '">=1/1/2024", xlAnd, "<=1/31/2024"', '">=45292", xlAnd, "<=45322"', '"<1/1/2024", xlOr, ">=5/1/2024"')
    T("TShow6", f"sd_find{k}", *SHOWN_DATE_SETUP, *[f'S: AddrOf(ws.Range("{col}1:{col}9").Find({q(w)}, LookIn:=xlValues, LookAt:={at}))' for w, at in (
        ("2024-01-25", "xlWhole"), ("25-Jan-24", "xlWhole"), ("Jan", "xlPart"), ("2024", "xlPart"), ("1/25/2024", "xlWhole"), ("1/25/24", "xlWhole"), ("45316", "xlWhole"),
        ("Jan-24", "xlWhole"), ("2023", "xlPart"), ("*-01-*", "xlWhole"))])
filter_dates("sd_times", "F", '">=12:00"', '">=0.5"', '"12:00"', '"12:00 PM"', '"12:00:00"', '"<>12:00"', '">=1/25/2024 12:00"', '">1/5/2024 11:59"')
# One number in two formats of dates, for RemoveDuplicates: G holds 45296 six times and 45316
SHOWN_DUP = ["yyyy-mm-dd", "d-mmm-yy", "yyyy-mm-dd;@", "0", "mmm-yy", "yyyy-mm-dd", "mmm-yy"]
T("TShow6", "sd_dup", ws_("Shown4"), *[f'ws.Range("G{r}").NumberFormat = "{f}"' for r, f in enumerate(SHOWN_DUP, 2)], 'ws.Range("G1:G8").RemoveDuplicates 1, xlYes',
  *[x for r in range(2, 9) for x in (f'S: ws.Range("G{r}").Value2', f'S: ws.Range("G{r}").NumberFormat')])
SHEETS += [("Shown4", [16] * 9 + [24], [["K"] * 7] + [[v, v, v, v, v, t, d] for v, t, d in zip(
               [*SHOWN_DATES, None], [0.5, 0.25, 0.75, "12:00", 45316.5, 45316, 45296.5, 0, None], [45296] * 6 + [45316, None, None], strict=True)][:8]),
           ("Shown5", ROOM, [])]

# seconds that round at a half, which m is minutes, and codes longer than their digits
SHOW_DATE2 = [
    ("59.49 / 86400", "h:mm"), 
    ("45296.546886574074", "m d s"), ("45296.546886574074", "m s m"), ("45296.546886574074", "h s m"), ("45296.546886574074", "s h m"), ("45296.546886574074", "h m h m"),
    ("45296.546886574074", "h d/m/yyyy"), ("45296.546886574074", "h AM/PM, d/m/yyyy"), ("45296.546886574074", "h mmm m"), 
    ("45296.546886574074", "s d m"), ("45296.546886574074", "m h s"), ("45296.546886574074", "h m s m"), ("45296.546886574074", "d/m h:m"),
    ("45296.546886574074", "m mmm s"), ("45296.546886574074", 'm "x" s'), ("45296.546886574074", "m AM/PM s"), ("45296.546886574074", "h h m"), ("45296.546886574074", "s s m"),
    ("45296.546886574074", "h m d m"), ("45296.546886574074", "yyyy-mm-dd-hh-mm-ss"), ("45296.546886574074", "m m h"), ("45296.546886574074", "m m s s"), ("0.20005", "hhh"), ("0.20005", "hhhh:mm"),
    ("0.20005", "sss"), ("0.20005", "[m]:s"), ("0.20005", "h AM/PM:mm"), ("0", "mmm-yy"), ("38353", "y"), ("38353", "dddd"), ("0.25", "[h]:mm;@"), ("45296", "yyyy.mm.dd."),
    ("45296", "h:mm;yyyy"), ("0.20005", "h.mm.ss"), ("0.20005", "ss.0 h"), ("0.20005", "h:mm:ss.0 AM/PM"), ("0.20005", "[ss].0"), ("0.20005", "[m]:ss.00"), ("-0.25", '0;"-"h:mm'),
    ("45296", "[$-409]dddd, mmm d;@"), ("45296", "[$-409]d-mmm-yy"), ("45296", "[$-809]dddd dd mmmm"), 
    ("45296", "mmmm d', yyyy"), ("45296", "yyyy!"), ("45296", "yyyy-mm-dd "), ("45296", "$yyyy"), ("45296", "(yyyy)"), ("45296", "d&m"), 
]
for k in range(0, len(SHOW_DATE2), 15):
    T("TShow4", f"sd_more_text{k // 15 + 1:02d}", *[f"S: Application.WorksheetFunction.Text({v}, {q(c)})" for v, c in SHOW_DATE2[k : k + 15]])
# Codes and times MacroPress leaves for Excel, one to a test: codes Excel refuses or shows oddly, another language, the region's own
# date and time, a time within a hair of half a second (which way it rounds turns on the number's last binary digits)
SHOW_DATE_LEFT = [
    ("45296", "e"), ("45296", "[$-407]mmmm"), ("45296", "[$-F800]dddd, mmmm dd, yyyy"), ("0.54688712345", "h:mm:ss.0000"), ("0.54688712345", "ss.0#"),
    ("0.546886574074074", "[$-F400]h:mm:ss AM/PM"), ("45296.546886574074", "m [s]"), ("1.5", "[h]:mm AM/PM"), ("1.5", "d [h]:mm"), ("1.5", "[h] h"),
    ("1.5", "[h]:[mm]"), ("45296", "yyyy0"), ("45296", "0 yyyy"), ("45296", "yyyy.0"), ("45296", "yyyy%"), ("45296", "yyyy General"),
    ("0.5", "h:mm 0"), ("0.5", "h.0"), ("0.5 / 86400", "h:mm:ss"), ("1.5 / 86400", "h:mm:ss"), ("2.5 / 86400", "h:mm:ss"),
    ("47251.5 / 86400", "h:mm:ss"), ("47250.5 / 86400", "h:mm:ss"), ("86399.5 / 86400", "h:mm:ss"), ("45296 + 0.5 / 86400", "h:mm:ss"),
    ("45296 + 47251.5 / 86400", "h:mm:ss"), ("45296 + 47250.5 / 86400", "h:mm:ss"), ("59.5 / 86400", "h:mm"), ("0.25 / 86400", "s.0"),
    ("0.35 / 86400", "s.0"), ("0.125 / 86400", "s.00"), ("45296 + 0.25 / 86400", "s.0"), ("45296.546886574074", "[s] m"),
    ("45296.546886574074", "[h]:mm mm"), ("45296", "[$-407]dd.mm.yyyy"), ("45296", "[$-409]ddd [$-407]ddd"), ("45296", "yyyy#"), ("45296", "yyyy?"),
    ("45296", "@yyyy"),
]
for k, (v, c) in enumerate(SHOW_DATE_LEFT, 1):
    T("TShow8", f"sd_left{k:02d}", f"S: Application.WorksheetFunction.Text({v}, {q(c)})")
for k, (v, c) in enumerate((("-0.5", "[h]:mm"), ("-1", "yyyy-mm-dd"), ("2958466", "yyyy-mm-dd")), 1):  # # to the column's full width
    T("TShow8", f"sd_no_date{k}", ws_("Shown"), f'ws.Range("A1").NumberFormat = {q(c)}', f'ws.Range("A1").Value = {v}', 'S: ws.Range("A1").Text')
# What a filter reads as a date after > and <>, over A2:A9 of Shown6: 45316 (25 Jan 2024), that number as text, 5, "5", "1/25/2024", "abc", TRUE and 45316.5;
# and a Date with a time, over B: 5 Jan 2024, 12:00, in the formats of a date with its time
SHOWN6 = ws_("Shown6")
for k, criteria in enumerate((
    ('"<>45316"', '"<>5"', '"<>1/25/2024"', '"<>1/25/24"', '"5"', '"45316"', '">5"', '">=5"', '"<=1/25/2024"', '"<>abc"', '"<>TRUE"', '"<>2/30/2024"', '"<2/30/2024"', '"<>1/25/2024 12:00"', '"<>1/25/2024 12:00 PM"'),
    ('">=1-25-2024"', '">=2024/1/25"', '">=25 Jan 2024"', '">=25 January 2024"', '">=January 25, 2024"', '">=1.25.2024"', '">=20240125"', '">=Jan 2024"', '">=Jan-2024"', '">=1/2024"',
     '">=25-JAN-2024"', '">=1/25/2024 0:00"', '">1/25/2024 11:59 AM"', '">=01/25/2024 00:00:00"'),
    ('"<1/25/29"', '"<1/25/30"', '"<1/25/49"', '"<1/25/50"', '"<1/25/99"', '">=1/25/00"', '"<1/25/1900"', '"<1/25/1899"', '"<1/25/9999"', '"<1/25/10000"', '">=1/25/024"', '">=2024-1-5"', 
     '">=2024-01-25T00:00:00"'),
), 1):
    T("TShow6", f"sd_reads{k}", SHOWN6, *[x for f in criteria for x in (f'ws.Range("A1:A9").AutoFilter 1, {f}', "S: Vis(ws)")], "ws.AutoFilterMode = False")
T("TShow6", "sd_reads4", SHOWN6, *[f'ws.Range("B{r}").NumberFormat = "{f}"' for r, f in enumerate(("m/d/yyyy h:mm", "m/d/yyyy", "yyyy-mm-dd hh:mm", "m/d/yyyy h:mm:ss AM/PM", "General", "h:mm"), 2)],
  *[x for f in ('"1/5/2024 12:00"', '"1/5/2024 12:00:00 PM"', '">=" & Format(DateSerial(2024, 1, 5), "yyyy-mm-dd")', '"<>" & Format(DateSerial(2024, 1, 5), "mm/dd/yyyy")')
    for x in (f'ws.Range("B1:B9").AutoFilter 1, {f}', "S: Vis(ws)")], "ws.AutoFilterMode = False")
SHEETS += [("Shown6", [16, 24], [["K", "L"], *[[a, b] for a, b in zip((45316, "45316", 5, "5", "1/25/2024", "abc", True, 45316.5), (45296.5,) * 6 + (45296, None), strict=True)]])]

# A filter for a date's text, alone and in a list: the dates of Shown7's A2:A9, 5 Jan 2024, 25 Jan, 1 May, 31 Dec 2023, 5 Feb 2024, 12 Nov, 5 Jan 2025, 6 Sep 2024
SHOWN7 = [45296, 45316, 45413, 45291, 45327, 45608, 45662, 45541]
SHOWN7_TEXTS = [
    ("d-mmm-yy", "5-Jan-24", "1-May-24", "31-Dec-23", "12-Nov-24"), ("dd-mmm-yy", "05-Jan-24", "01-May-24", "31-Dec-23", "12-Nov-24"),
    ("dd-mmm-yyyy", "05-Jan-2024", "01-May-2024", "31-Dec-2023", "12-Nov-2024"), ("d-mmm", "5-Jan", "1-May", "31-Dec", "12-Nov"),
    ("mmm-yy", "Jan-24", "May-24", "Dec-23", "Nov-24"), ("dd/mm/yyyy", "05/01/2024", "01/05/2024", "31/12/2023", "12/11/2024"),
    ("d/m/yyyy", "5/1/2024", "1/5/2024", "31/12/2023", "12/11/2024"), ("mm/dd/yyyy", "01/05/2024", "05/01/2024", "12/31/2023", "11/12/2024"),
    ("m/d/yy;@", "1/5/24", "5/1/24", "12/31/23", "11/12/24"), ("mmm d, yyyy", "Jan 5, 2024", "May 1, 2024", "Dec 31, 2023", "Nov 12, 2024"),
    ("d mmm yyyy", "5 Jan 2024", "1 May 2024", "31 Dec 2023", "12 Nov 2024"), ("mmmm yyyy", "January 2024", "May 2024", "December 2023", "November 2024"),
    ("yyyy-mm-dd", "2024-01-05", "2024-05-01", "2023-12-31", "2024-11-12"), ("yyyymmdd", "20240105", "20240501", "20231231", "20241112"),
    ("dddd", "Friday", "Wednesday", "Sunday", "Tuesday"), ("yyyy", "2024", "2023", "2025", "24"), ("dd.mm.yyyy", "05.01.2024", "01.05.2024", "31.12.2023", "12.11.2024"),
    ("d", "5", "1", "31", "12"), ("mm/dd/yyyy hh:mm", "01/05/2024 00:00", "05/01/2024 00:00", "12/31/2023 00:00", "11/12/2024 00:00"),
]
for k, (code, a, b, c, d) in enumerate(SHOWN7_TEXTS, 1):
    T("TShow7", f"sd_text_of{k:02d}", ws_("Shown7"), f'ws.Range("A2:A9").NumberFormat = "{code}"',
      *[x for f in (f'"{a}"', f'"={a}"', f'"{b}"', f'"{c}"', f'"{d}"', *[f"Array({', '.join(map(q, t))}), xlFilterValues" for t in ((a,), (b,), (c,), (d,), (a, b), (b, a), (c, d), (a, b, c, d))],
                    f'"{a}", xlOr, "{b}"', f'"<>{c}"' if k not in (4, 5) else '"<>5"')
        for x in (f'ws.Range("A1:A9").AutoFilter 1, {f}', "S: Vis(ws)")], "ws.AutoFilterMode = False")
# The day of Excel's own d-mmm-yy and d-mmm: a filter shows it as the region writes it, 05 on the Mac that recorded, where the cell shows 5
T("TShow7", "sd_region", ws_("Shown7"), *[x for code, texts in (("d-mmm-yy", ("5-Jan-24", "05-Jan-24")), ("d-mmm", ("5-Jan", "05-Jan")), ("d-mmm-yy;@", ("5-Jan-24", "05-Jan-24")), ("d-mmm;@", ("5-Jan", "05-Jan")))
  for x in (f'ws.Range("A2:A9").NumberFormat = "{code}"', 'S: ws.Range("A2").Text', *[y for t in texts for y in (f'ws.Range("A1:A9").AutoFilter 1, "{t}"', "S: Vis(ws)")])], "ws.AutoFilterMode = False")
# Dates a filter is given that MacroPress leaves for Excel: without a year, spelled otherwise, past 23:59, a Date with a time or in a list
for k, (code, f) in enumerate((("mmm-yy", '"<>Jan-24"'), ("m/d/yyyy", '">=1/25"'), ("m/d/yyyy", '">=jan 25 2024"'), ("m/d/yyyy", '">=24-1-5"'), ("m/d/yyyy", '">=1/5/2024 24:00"'),
                               ("m/d/yyyy h:mm", "DateSerial(2024, 1, 5) + TimeSerial(12, 0, 0)"), ("h:mm", "TimeSerial(0, 0, 1)"), ("m/d/yyyy", "Array(DateSerial(2024, 1, 5)), xlFilterValues"),
                               ("d-mmm-yy", "Array(DateSerial(2024, 1, 5), DateSerial(2024, 1, 25)), xlFilterValues")), 1):
    T("TShow8", f"sd_filter_left{k}", ws_("Shown7"), f'ws.Range("A2:A9").NumberFormat = "{code}"', f'ws.Range("A1:A9").AutoFilter 1, {f}', "S: Vis(ws)", "ws.AutoFilterMode = False")
SHEETS += [("Shown7", [30], [["K"], *[[v] for v in SHOWN7]])]

# --------------------------------------------------------------------------------------------------------------- VBA's Format
def fmt_(module, name, *pairs):
    """Format(value, code) for each pair of a VBA value and a format, 15 to a test."""
    for k in range(0, len(pairs), 15):
        T(module, f"{name}{k // 15 + 1}", *[f"S: Format({v}, {q(c)})" for v, c in pairs[k : k + 15]])

def grid_(values, codes):
    return [(v, c) for c in codes for v in values]

# Numbers: places, commas, literals among them, percents, exponents
fmt_("TFmt1", "fm_num", *grid_(("0", "1234.5", "-0.4"), ("0", "0.00", "#", "#.##", "#,##0", "#,##0.00", "0,000", "00000", ".00", "#0#", "0.#0")),
     *grid_(("1234567.891", "-1234.567", "0.5"), ("#,##0,", "0.0,,", "0,.0", "0,,.00", "#,##0,\"K\"", "0.0,", "0.0,,\"M\"", "0, 0", "0,x0", "#,##0 ,")))
fmt_("TFmt1", "fm_lit", *grid_(("1235", "-5", "0.04"), ("000-00-0000", "0 0", "(000) 000-0000", "$#,##0.00", "0.0\"x\"0", "0..0", "0 units", "\\x0", "\"a;b\"0", "0* ", "[Red]0", "[>100]0", "_(0_)", "0\\", "\"abc", "0 0/0")))
fmt_("TFmt1", "fm_pct", *grid_(("0.1256", "-0.004", "12"), ("0%", "0.0%", "0%%", "%0", "#%", "0 %", "\"%\"0", "0;%0")))
fmt_("TFmt1", "fm_exp", *grid_(("12345.678", "0.000123", "-9.996", "0"), ("0.00E+00", "0.00E-00", "0.0e+0", "#.##E+0", "##0.0E+0", "00.00E+00", "0,000E+0", "0E+0", "0 E+0", "0%E+0", "0.0E", "0E0", "0E+0000", "0E+#")))
fmt_("TFmt1", "fm_round", *grid_(("1.005", "0.285", "1.00499999999999", "1.004999999999999", "-0.005"), ("0.00",)), *grid_(("1E+20", "123456789012345680#", "0.1234567890123456"), ("0", "0.0000000000000000", "#,##0")),
     *[(v, c) for v in ("CCur(1234.5678)", "CCur(-0.0049)", "CLng(-7)", "2147483647") for c in ("0.00", "0.00000", "0%", "General Number")])
# Sections: below zero, zero, Empty and Null
fmt_("TFmt2", "fm_sec", *grid_(("5", "-5", "0", "-0.04", "0.04"), ("0.0;(0.0)", "0.0;(0.0);zero", "0.0;(0.00);-", "0;;zero", ";-0;z", ";;;", "0;", "+0.0;-0.0;0", "0;-0;;@")))
fmt_("TFmt2", "fm_none", *grid_(("Empty", "Null", '""'), ("0.00", "0;0;0;none", "0;0;0;0", "0;0;0;", "yyyy", "x", "", "@", "@@;none", "Fixed", "Yes/No", "General Number")))
fmt_("TFmt2", "fm_named", *grid_(("1234.567", "-0.004", "0", "True"), ("General Number", "Fixed", "Standard", "Percent", "Scientific", "Yes/No", "True/False", "on/off", "FIXED", " Fixed")))
fmt_("TFmt2", "fm_money", *grid_(("1234.567", "-1234.567", "-0.004", "0"), ("Currency", "currency")))
# Dates: every letter, minutes or months, the half of the day
D = "DateSerial(2024, 2, 9) + TimeSerial(14, 7, 5)"
fmt_("TFmt3", "fm_date", *[(D, c) for c in ("d", "dd", "ddd", "dddd", "ddddddd"[5:] + "/", "m", "mm", "mmm", "mmmm", "mmmmm", "y", "yy", "yyy", "yyyy", "yyyyy", "q", "w", "ww", "www", "h", "hh", "hhh", "n", "nn", "s", "ss", "tttt", "yyyy-mm-dd",
     "d-mmm-yy", "mmm-yy", "mmmm d, yyyy", "dddd, mmmm dd, yyyy", "yyyymmddhhnnss", "yyyymmdd_hhmmss", "yyyy-mm-dd\\Thh:nn:ss", "\"Week \"ww", "Week ww", "\"Q\"q yyyy", "Q", "d of mmmm", "dd.mm.yyyy", "dd/mm/yyyy hh:mm", "General", "hello")])
fmt_("TFmt3", "fm_min", *[(D, c) for c in ("h:mm", "hh:mm:ss", "mm:ss", "m:ss", "h m", "h \"x\" mm", "h d mm", "m h", "h m m", "h s m", "h:mmm", "h AM/PM:mm", "yyyy-mm-dd-hh-mm-ss", "hhmmss", "[h]:mm")])
fmt_("TFmt3", "fm_half", *[(v, c) for v in (D, "TimeSerial(0, 30, 0)", "0.5") for c in ("h:mm AM/PM", "hh:mm am/pm", "h:mm A/P", "ha/p", "h AMPM", "ampm", "AM/PM", "Am/Pm", "AM/PM h", "h h AM/PM", "h:mm;AM/PM", "h:mm tt")])
fmt_("TFmt3", "fm_lits", *[(D, c) for c in ("yyyy 0", "d#", "yyyy @", "d <", "yyyy;mm", "d%", "d,", "d* x", "\\d d", "d\"th\"", "x d", "/", ":", "ss.00", "yyyy e")])
fmt_("TFmt3", "fm_when", *[(v, "yyyy-mm-dd hh:nn:ss") for v in ("0", "-1.25", "-657434", "2958465.5", "45296.999995", "0.5 / 86400", "1.5 / 86400", "45296 + 47250.5 / 86400", "45296 + 47251.5 / 86400", "97409 + 85463.5 / 86400", "True", "60", "CCur(1.5)", "CDate(-1.5)", "DateSerial(1899, 12, 29) - 0.25")])
T("TFmt3", "fm_range1", *[x for v in ("2958466", "-657435", "1E+20") for x in (f'E: s = Format({v}, "yyyy")', f'E: s = Format({v}, "x:")')], 'E: s = Format(CVErr(2042), "0")', 'E: s = Format(Array(1, 2), "0")')
# The machine's own formats
fmt_("TFmt4", "fm_own", *[(v, c) for v in (D, "DateSerial(2024, 2, 9)", "0.25") for c in ("ddddd", "dddddd", "ttttt", "c", "General Date", "Long Date", "Short Date", "Long Time", "", "@")])
fmt_("TFmt4", "fm_set", *[(v, c) for v in (D, "0.25") for c in ("Medium Date", "Medium Time", "Short Time", "medium date", "ttttt", "Long Time")])
# The week, by the first day of a week and the first week of a year
WEEKS = [f"DateSerial({y}, {m}, {d})" for y, m, d in ((2024, 1, 1), (2024, 12, 30), (2023, 1, 1), (2023, 12, 31), (2021, 1, 3), (2020, 12, 31), (2003, 12, 29), (2025, 6, 15))]
for k, v in enumerate(WEEKS, 1):
    T("TFmt4", f"fm_week{k}", *[f'S: Format({v}, "w ww", {a}, {b})' for a, b in ((0, 0), (1, 1), (1, 2), (1, 3), (2, 1), (2, 2), (2, 3), (4, 2), (5, 3), (7, 2))],
      f'S: Format({v}, "w ww", vbMonday)', f'S: Format({v}, "w ww", FirstWeekOfYear:=vbFirstFullWeek)', f'S: Format({v}, "ww", FirstDayOfWeek:=vbSaturday)')
T("TFmt4", "fm_args", 'S: Format(Expression:=5, Format:="0.0")', 'S: Format(5, Format:="0.00")', "S: Format(5, 0)", 'S: Format(#1/5/2024#, "w", 2.4)', 'S: Format$(5, "0.0")', 'S: VBA.Format(5, "0.0")',
  'E: s = Format(5, "0", 8)', 'E: s = Format(5, "0", -1)', 'E: s = Format(5, "0", 1, 4)', 'E: s = Format(5, "0", 1, -1)', "E: s = Format(5, Null)", 'S: Format(ThisWorkbook.Worksheets("D").Range("A1"), ">")')
T("TFmt4", "fm_type", 'V: Format(5, "0")', 'V: Format(Null, "0")', "V: Format(Empty)", "V: Format(Null)", "V: Format(5)", "V: Format(1 / 3)", 'V: Format(" 12 ")', 'V: Format("5%")', 'V: Format("abc")', 'V: Format("True")', "V: Format(CCur(1.5))", "V: Format(1E+20)")
# Text: places, case, the last characters
fmt_("TFmt5", "fm_text", *grid_(('"abc"', '"Hello World"', "12", "True"), ("@", "@@@@@", "!@@@@@", "&&&&&", "!&&&&&", "<", ">", ">@@@@@", "><", "@@-@@", "(@@@) @@@", "!(@@@) @@@", "x@y", "x@", "@ yyyy", "@0", "\"a\"@\"b\"", "@&", "!", "!x", "[Red]@", "0@", "\"@\"")))
fmt_("TFmt5", "fm_text2_", *grid_(('""', "Empty", '"x"'), ("@;none", "@;", "@@;@@", ">;<x", "@;0;z", "!@@;-")))
# Text given to a format of numbers or dates: read as a number or a date where it is one
fmt_("TFmt6", "fm_read", *grid_(('"12"', '" 12 "', '"1,234.5"', '"5%"', '"1e3"', '"(5)"', '"&H10"', '"True"', '"abc"', '"12abc"'), ("0.00", "", "x", "General Number")),
     *grid_(('"2024-01-25"', '"25-Jan-2024"', '"13:05"', '"Jan 25, 2024 1:05 PM"', '"abc"', '"45000"'), ("yyyy-mm-dd hh:nn", "0", "Yes/No")))
# What MacroPress leaves to Excel, and two texts of a percentage it was not sure of before this was recorded
for k, (v, c) in enumerate((("0.125", "0E+0 0"), ("5", "0E+0.0"), ("-5", "0;E+0"), (D, "h AM/PM AM/PM"), ('"$5"', "0.00"), ('"1.2.3"', "0.00"), ('"1.30"', "hh:nn"), ('"5 %"', "0.00"), ('"-5%"', "0.00")), 1):
    T("TFmt7", f"fm_left{k}", f"S: Format({v}, {q(c)})")

# ------------------------------------------------------------------------- the format a formula takes from what it reads
# TK's row 1 is given these formats, and rows 1 to 3 the numbers 5 to 7: A General, B 0.00, C 0.0%, D a currency,
# E and F dates, G a time, H a date in its second section. Each formula goes into a cell of the test's own column.
TAKE_SET = [f'{W("TK")}.Range("{c}1:{c}3").NumberFormat = {q(f)}' for c, f in (
    ("B", "0.00"), ("C", "0.0%"), ("D", "$#,##0.00"), ("E", "yyyy-mm-dd"), ("F", "d-mmm-yy"), ("G", "h:mm"), ("H", "0;d/m/yy"))]
TAKE = {
    "one": ["=B1", "=-C1", "=(E1)", "=D1+1", "=1+C1", "=1-E1", "=G1-1", "=A1", "=H1", "=B1*2", "=C1/2", "=E1^2", '=B1&""', "=C1%", "=E1>1"],
    "two": ["=A1+B1", "=B1+A1", "=B1+C1", "=C1-B1", "=D1+E1", "=E1+D1", "=E1-F1", "=F1+E1", "=E1+G1", "=G1-E1", "=E1-F1+B1", "=B1+E1-F1", "=H1-E1", "=E1-H1", "=B1*C1"],
    "range": ["=SUM(B1:D3)", "=MAX(A1:D3)", "=AVERAGE(D3:C1)", "=MIN(E:E)", "=SUM(B1:B3,C1)", "=SUM(A1,C1)", "=SUM(E1,F1)", "=MEDIAN(C1:C3)", "=SUM(TK!C1:C3)", "=SUM(A4,D1)", "=SUM(B3:B5)", "=SUM(B4:B5)"],
    "keep": ["=ROUND(C1,0)", "=ROUND(1.5,B1)", "=ROUNDUP(D1,0)", "=ROUNDDOWN(D1,0)", "=INT(E1)", "=TRUNC(G1)", "=MOD(E1,2)", "=MOD(7,B1)", "=SUM(ROUND(C1,2),1)", "=ROUND(B1*2,1)", "=ROUND(B1+1,1)", "=-SUM(C1:C3)", "=SUM(B1:B3)/2"],
    "none": ["=ABS(B1)", "=IF(TRUE,C1)", "=IFERROR(D1,0)", "=INDEX(C1:C3,2)", "=VLOOKUP(5,C1:D3,2,FALSE)", '=SUMIF(C1:C3,">0")', "=SUMPRODUCT(D1:D3)", "=CHOOSE(1,E1)", "=LARGE(C1:C3,1)", "=PRODUCT(B1:B3)", "=SUBTOTAL(9,D1:D3)", "=COUNT(C1:C3)", "=YEAR(E1)", "=N(E1)", "=OFFSET(C1,0,0)"],
    "block": ["=B1*2+C1", "=C1+B1*2", "=SUM(B1*2)+C1", "=C1+SUM(B1*2)", "=E1+SUM(B1*2)", "=C1+ABS(B1*2)", "=E1+ABS(B1*2)", "=E1+ABS(B1*2)+C1", "=C1+ABS(B1*2)+D1", "=IF(B1>1,2,3)+C1", "=C1+IF(B1>1,2,3)", "=E1+IF(B1>1,2,3)", "=E1-F1+SUM(2*3)", "=5%+C1", "=SUM(5%)+C1"],
    "after": ["=ABS(C1)+D1", "=D1+ABS(C1)", "=ABS(E1-F1)+B1", "=SUM(E1-F1)+B1", "=B1+ABS(SUM(2*3)+C1)", "=E1+ABS(SUM(2*3)+C1)", "=ABS(SUM(2*3)+C1)+D1", "=E1+F1+ABS(2*3)+B1", "=2*3+SUM(2*3)+B1", "=E1+ABS(F1)", "=E1+ABS(F1)-F1"],
    "own": ["=DATE(2024,1,5)+PMT(0.1,2,3)", "=B1+PMT(0.1,2,3)", "=PMT(0.1,2,3)+C1", "=E1-TODAY()", "=C1+DATE(2024,1,2*2)", "=E1+PMT(0.1,2*2,3)", "=A1+PMT(0.1,2*2,3)", "=TIME(1,0,0)+B1", "=PMT(0.1,2,D1)*12", "=C1+NOW()"],
}
for n, (name, formulas) in enumerate(TAKE.items()):
    column = "KLMNOPQRS"[n]
    T("TTake", f"tk_{name}", *TAKE_SET, f'{W("TK")}.Range("A1:H3").Value2 = 5',
      *[x for k, f in enumerate(formulas, 1) for x in (f'{W("TK")}.Range("{column}{k}").Formula = {q(f)}', f'S: {W("TK")}.Range("{column}{k}").NumberFormat')])
# What the format makes of the value, and the ways a formula is written
T("TTake", "tk_value", *TAKE_SET, f'{W("TK")}.Range("A1:H3").Value2 = 5',
  *[x for k, f in enumerate(["=E1+1", "=D1+1", "=C1+1", "=D1*1", "=E1-F1", "=SUM(D1:D3)"], 1) for x in (f'{W("TK")}.Range("T{k}").Formula = {q(f)}', f'V: {W("TK")}.Range("T{k}").Value', f'S: {W("TK")}.Range("T{k}").Text')])
T("TTake", "tk_ways", *TAKE_SET, f'{W("TK")}.Range("A1:H3").Value2 = 5', f'{W("TK")}.Range("U1:W2").Formula = "=B1"',
  *[f'S: {W("TK")}.Range("{c}").NumberFormat' for c in ("U1", "V1", "W1", "W2")], f'{W("TK")}.Range("U4").FormulaR1C1 = "=R1C5"', f'S: {W("TK")}.Range("U4").NumberFormat',
  f'{W("TK")}.Range("U5").Value = "=C1+1"', f'S: {W("TK")}.Range("U5").NumberFormat', f'{W("TK")}.Range("U6").Formula2 = "=D1"', f'S: {W("TK")}.Range("U6").NumberFormat',
  f'{W("TK")}.Range("U7").Formula = "=C1"', f'{W("TK")}.Range("U7").Formula = "=B1"', f'S: {W("TK")}.Range("U7").NumberFormat',
  f'{W("TK")}.Range("U8").NumberFormat = "0.000"', f'{W("TK")}.Range("U8").Formula = "=E1"', f'S: {W("TK")}.Range("U8").NumberFormat')
TK = W("TK")
FILL = f'{TK}.Range("A1:H3").Value2 = 5'
T("TTake", "tk_corner", *[f'{TK}.Range("X{i}").Value2 = {i}' for i in range(1, 6)],
  *[x for k, f in enumerate(["=SUM(X5:X1)", "=ROWS(X5:X1)", "=INDEX(X5:X1,1)", "=SUM($Y$2:X1)", "=SUM($Y1:X$2)", "=SUM(Y:X)", "=SUM(TK!Y5:X4)"], 1)
    for x in (f'{TK}.Range("Z{k}").Formula = {q(f)}', f'V: {TK}.Range("Z{k}").Value2', f'S: {TK}.Range("Z{k}").Formula')])
T("TTake", "tk_cross", *[f'{TK}.Range("X{i}").Value2 = {i}' for i in range(1, 6)],
  f'{TK}.Range("Y1:Y5").Formula = "=SUM(X1:X$3)"', *[f'S: {TK}.Range("Y{i}").Formula' for i in (1, 3, 4, 5)], f'S: {TK}.Range("Y5").Value2',
  f'{TK}.Range("Y1").Copy {TK}.Range("Z5")', f'S: {TK}.Range("Z5").Formula', f'{TK}.Range("Z1").Formula = "=SUM(X$3:X1)"',
  f'{TK}.Range("Z1:Z4").FillDown', *[f'S: {TK}.Range("Z{i}").Formula' for i in (1, 4)],
  f'{TK}.Range("W1").FormulaR1C1 = "=SUM(R3C24:RC24)"', f'S: {TK}.Range("W1").Formula', f'S: {TK}.Range("W1").FormulaR1C1')
# A cell that has a format already: Excel's own formats for something else give way, a number's or one made by hand not
OVER = {"0%": "D1 E1 B1 C1", "0.00%": "C1 F1 G1", "$#,##0.00_);[Red]($#,##0.00)": "D1 C1 F1 A1", "d-mmm-yy": "E1 F1 G1 D1", "h:mm": "G1 E1 C1", "0.00": "E1 D1", "0.0%": "E1 D1", "0.00E+00": "E1 B1", "# ?/?": "C1", "yyyy": "D1"}
OVER = [(code, c) for code, cells in OVER.items() for c in cells.split()]
for n in (0, 1):
    T("TTake", f"tk_over{n + 1}", *TAKE_SET, FILL, *[x for k, (code, c) in enumerate(OVER[n * 13:n * 13 + 13], 20 + n * 15) for x in (
        f'{TK}.Range("K{k}").NumberFormat = {q(code)}', f'{TK}.Range("K{k}").Formula = "={c}"', f'S: {TK}.Range("K{k}").NumberFormat')])
# What a format is for, by the cell of Excel's own that it takes the place of: a percentage's (M) and a date's (N)
KINDS = ["$0.00", "[$USD] #,##0.00", "0.0", "0%;0.00", "0.00;0%", "_(* #,##0.0_)", "0.0E+0", "# ?/2", "@", '"x"', '0.0"x"', "d/m;0", "0;d/m", "[h]:mm", "$0%", "[Red]0.0%", ";;;", "* 0%", "0.00_)"]
for n in (0, 1, 2):
    T("TTake", f"tk_kind{n + 1}", *[x for k, code in enumerate(KINDS[n * 7:n * 7 + 7], 20 + n * 7) for x in (
        f'{TK}.Range("L{k}").NumberFormat = {q(code)}', f'{TK}.Range("L{k}").Value2 = 5', f'{TK}.Range("M{k}").NumberFormat = "0%"', f'{TK}.Range("N{k}").NumberFormat = "d-mmm-yy"',
        f'{TK}.Range("M{k}:M{k}").Formula = "=L{k}"', f'{TK}.Range("N{k}").Formula = "=L{k}"', f'S: {TK}.Range("M{k}").NumberFormat', f'S: {TK}.Range("N{k}").NumberFormat')])
# Several cells at once: the first one decides, for the format brought and for whether it all stays text
def shown(*cells): return [x for c in cells for x in (f'S: {TK}.Range("{c}").Formula & " " & TypeName({TK}.Range("{c}").Value) & " " & {TK}.Range("{c}").NumberFormat',)]
T("TTake", "tk_first", *TAKE_SET, FILL, f'{TK}.Range("P20:R20").Formula = "=D1"', *shown("P20", "Q20", "R20"), f'{TK}.Range("P21:R21").Value = "=A1"', *shown("P21", "Q21"),
  f'{TK}.Range("Q22").NumberFormat = "0.000"', f'{TK}.Range("R22").NumberFormat = "0%"', f'{TK}.Range("P22:R22").Formula = "=F1"', *shown("P22", "Q22", "R22"),
  f'{TK}.Range("P23,R23").Formula = "=C1"', *shown("P23", "R23"), f'{TK}.Range("P24:R24").FormulaR1C1 = "=R1C[-11]"', *shown("P24", "R24"))
T("TTake", "tk_text1", *TAKE_SET, FILL, *[f'{TK}.Range("{c}").NumberFormat = "@"' for c in ("P30", "Q31", "P32", "Q33", "P34", "R35")],
  f'{TK}.Range("P30:R30").Formula = "=F1"', *shown("P30", "Q30"), f'{TK}.Range("P31:R31").Formula = "=F1"', *shown("P31", "Q31"),
  f'{TK}.Range("P32:R32").Value = "=F1"', *shown("Q32"), f'{TK}.Range("P33:R33").Value = "=B1"', *shown("P33", "Q33"),
  f'{TK}.Range("P34,R34").Formula = "=F1"', *shown("P34", "R34"), f'{TK}.Range("P35,R35").Formula = "=F1"', *shown("P35", "R35"))
T("TTake", "tk_text2", *[f'{TK}.Range("{c}").NumberFormat = "@"' for c in ("P40", "Q41", "Q42", "Q43", "P44", "Q45", "Q46", "P47", "Q48")],
  f'{TK}.Range("P40:R40").Value = "5"', *shown("P40", "Q40"), f'{TK}.Range("P41:R41").Value = "5"', *shown("P41", "Q41"), f'{TK}.Range("P42:R42").Value = "5%"', *shown("Q42"),
  f'{TK}.Range("P43:R43").Value = "1,234"', *shown("P43", "Q43"), f'{TK}.Range("P44:R44").Value = 5', *shown("P44"), f'{TK}.Range("P45:R45").Value = CCur(5)', *shown("Q45"),
  f'{TK}.Range("P46:R46").Value = Array("5", "5", "5")', *shown("P46", "Q46"), f'{TK}.Range("P47:R47").Formula = "=SUM("', *shown("P47", "Q47"), f'{TK}.Range("P48:R48").Value = "abc"', *shown("Q48"))
# Ranges a function makes, LET and LAMBDA
T("TTake", "tk_made", *TAKE_SET, FILL,
  *[x for k, f in enumerate(["=SUM(E1:INDEX(E1:E3,2))", "=C1+SUM(E1:INDEX(E1:E3,2))", "=SUM(E1:OFFSET(E1,1,0))+B1", "=C1+SUM(OFFSET(E1,0,0,2,1))", "=C1+SUM(TK!E1:TK!E3)"], 50)
    for x in (f'{TK}.Range("K{k}").Formula = {q(f)}', f'S: {TK}.Range("K{k}").NumberFormat')])
T("TTake", "tk_let", *TAKE_SET, FILL, *[x for k, f in enumerate(["=LET(a,B1,a)+C1", "=LET(a,B1,a)", "=C1+LET(a,B1*2,a+D1)", "=C1+LAMBDA(a,a*2)(E1)", "=E1+LAMBDA(a,a*2)(C1)", "=LAMBDA(a,a+1)(E1)+C1", "=C1+LAMBDA(a,a+1)(E1)", "=C1+LAMBDA(a,a*2)(E1)+B1"], 65)
    for x in (f'{TK}.Range("K{k}").Formula2 = {q(f)}', f'S: {TK}.Range("K{k}").NumberFormat')])
SHEETS += [("TK", [10] * 19 + [20] + [10] * 6, [])]

# ------------------------------------------------------------------------- cells, rows and columns put in and taken out
HELPERS += '''
Public Function Marks(ByVal rng As Object) As String
    Dim r As Long, c As Long, s As String
    For r = 1 To rng.Rows.Count
        For c = 1 To rng.Columns.Count
            If IsError(rng.Cells(r, c).Value2) Then
                s = s & CStr(rng.Cells(r, c).Text)
            ElseIf IsEmpty(rng.Cells(r, c).Value2) Then
                s = s & "."
            Else
                s = s & CStr(rng.Cells(r, c).Value2)
            End If
            If c < rng.Columns.Count Then s = s & " "
        Next c
        If r < rng.Rows.Count Then s = s & "/"
    Next r
    Marks = s
End Function

Public Function Fmts(ByVal rng As Object) As String
    Dim r As Long, c As Long, s As String
    For r = 1 To rng.Rows.Count
        For c = 1 To rng.Columns.Count
            s = s & rng.Cells(r, c).NumberFormat & " "
        Next c
        s = s & "/"
    Next r
    Fmts = s
End Function

Public Function Frms(ByVal rng As Object) As String
    Dim r As Long, c As Long, s As String
    For r = 1 To rng.Rows.Count
        For c = 1 To rng.Columns.Count
            s = s & rng.Cells(r, c).Formula & " "
        Next c
        s = s & "/"
    Next r
    Frms = s
End Function
'''
CELLS = ('w.Cells.Delete', 'w.Range("A1:F8").Formula = "=CHAR(64+COLUMN())&ROW()"', 'w.Range("A1:F8").Value = w.Range("A1:F8").Value')  # each cell its own address
RISING = ('w.Range("A1:C1").Value = "h"', 'w.Range("A2:C6").Formula = "=ROW()"', 'w.Range("A2:C6").Value = w.Range("A2:C6").Value')
ONES = ('w.Range("A1:F8").Value = 1', 's = w.UsedRange.Address')
LSHAPE = ('w.Range("A1:A8").Value = 1', 'w.Range("B1:C2").Value = 1', 'w.Range("A1:F1").Value = 1')
GRID, GRID2 = 'S: Marks(w.Range("A1:G9"))', 'S: Marks(w.Range("A1:B9"))'
USED, LAST, USE = 'S: w.UsedRange.Address', 'S: w.Cells.SpecialCells(11).Address', 's = w.UsedRange.Address'
FHIDE, FPART = 'w.Range("A1:C8").AutoFilter 1, "<>A4", 1, "<>A6"', 'w.Range("B2:C6").AutoFilter'
FSEE, FAT = 'S: w.AutoFilter.Range.Address & w.FilterMode & " " & Vis(w)', 'S: w.AutoFilter.Range.Address'
SEEN = ('s = ""', 'For i = 2 To 12: s = s & IIf(w.Rows(i).Hidden, "0", "1"): Next i', 'S: s')
OWNED = []  # the sheets of the tests that need one never used before: what was formatted or in use on it would show


def TR(module, name, *lines, fill=CELLS, own=False):
    """A test on cells that say where they were: ShiftA, emptied first, or with own=True a sheet of its own."""
    if own:
        OWNED.append(f"ShiftO{len(OWNED) + 1}")
    sheet, start = (OWNED[-1], fill[1:] if fill is CELLS else fill) if own else ("ShiftA", ("w.AutoFilterMode = False", "w.Cells.Delete", *fill))
    T(module, name, "Dim w As Object, r As Object, i As Long, s As String, m As Object, dn As Object, sd As Object", f"Set w = {W(sheet)}", f'Set m = {W("ShiftB")}',
      *start, *[line.replace("%S", sheet) for line in lines])


# What goes, what closes up, what is given back
TR("TShift", "sh_ret2", 'w.Range("B2").Delete 1', GRID, 'w.Range("B2").Delete 2', GRID, 'w.Range("B2").Insert 1', GRID, 'w.Range("B2").Insert 2', GRID, 'w.Rows(2).Delete -4159', GRID, 'w.Columns(2).Delete -4162', GRID, 'E: w.Range("B2").Insert 0', 'E: w.Range("B2").Insert "x"', 'E: w.Range("B2").Delete 0', GRID)
TR("TShift", "sh_ret3", 'w.Rows(2).Insert -4161', GRID, 'w.Columns(2).Insert -4121', GRID, 'w.Range("B2").Insert -4159', GRID, 'w.Range("B2").Insert -4162', GRID, 'w.Range("B2").Delete -4121', GRID, 'w.Range("B2").Delete -4161', GRID)
TR("TShift", "sh_fmt_row", 'w.Range("A2").NumberFormat = "0.00"', 'w.Range("A3").NumberFormat = "0%"', 'w.Range("B2").NumberFormat = "@"', 'w.Range("C3").NumberFormat = "0.000"', 'S: Fmts(w.Range("A1:C4"))', 'w.Rows(3).Insert', 'S: Fmts(w.Range("A1:C5"))', 'w.Rows(4).Insert CopyOrigin:=1', 'S: Fmts(w.Range("A1:C6"))', 'w.Rows(1).NumberFormat = "0.0"', 'w.Rows(1).Insert', 'S: Fmts(w.Range("A1:C3"))', 'S: w.Rows(1).NumberFormat', 'w.Rows(2).Insert CopyOrigin:=0', 'S: Fmts(w.Range("A1:C4"))', 'S: w.Range("A1:XFD1").NumberFormat', 'w.Rows("3:5").Insert', 'S: Fmts(w.Range("A1:C8"))', 'S: w.Rows(4).NumberFormat', 'S: w.UsedRange.Address', own=True)
TR("TShift", "sh_fmt_col", 'w.Range("B1").NumberFormat = "0.00"', 'w.Range("C1").NumberFormat = "0%"', 'w.Columns(2).NumberFormat = "@"', 'w.Columns(3).Insert', 'S: Fmts(w.Range("A1:E2"))', 'S: w.Columns(3).NumberFormat', 'w.Columns(4).Insert CopyOrigin:=1', 'S: Fmts(w.Range("A1:F2"))', 'w.Columns(1).NumberFormat = "0.0"', 'w.Columns(1).Insert', 'S: Fmts(w.Range("A1:F2"))', 'S: w.UsedRange.Address', 'w.Columns("B:C").Delete', 'S: Fmts(w.Range("A1:F2"))', own=True)
TR("TShift", "sh_fmt_cell", 'w.Range("B2").NumberFormat = "0.00"', 'w.Range("A3").NumberFormat = "0%"', 'w.Range("B3").NumberFormat = "0.0"', 'w.Range("B3").Insert -4121', 'S: Fmts(w.Range("A1:C5"))', 'w.Range("B3").Insert -4161', 'S: Fmts(w.Range("A1:C5"))', 'w.Range("B4").Insert -4121, 1', 'S: Fmts(w.Range("A1:C6"))', 'w.Range("A1").NumberFormat = "@"', 'w.Range("A1").Insert -4121', 'S: Fmts(w.Range("A1:C3"))', 'w.Range("A2").Insert -4161', 'S: Fmts(w.Range("A1:C3"))', 'w.Range("B2:B4").Delete -4162', 'S: Fmts(w.Range("A1:C6"))', 'w.Range("A3:B3").Delete -4159', 'S: Fmts(w.Range("A1:C6"))', own=True)
TR("TShift", "sh_lock2", 'w.Rows(3).Hidden = True', 'w.Rows(3).Insert', 'S: w.Rows(3).Hidden & w.Rows(4).Hidden & w.Rows(5).Hidden', 'w.Rows(4).Hidden = True', 'w.Rows(5).Insert CopyOrigin:=1', 'S: w.Rows(4).Hidden & w.Rows(5).Hidden & w.Rows(6).Hidden', 'w.Rows("2:9").Hidden = False', 'w.Rows(3).Hidden = True', 'w.Range("A2:A4").Delete -4162', 'S: Vis(w)', 'w.Range("A2:A4").Insert -4121', 'S: Vis(w)', 'w.Rows("2:4").Delete', 'S: Vis(w)', 'w.Columns(3).Hidden = True', 'w.Columns(3).Insert', 'S: w.Columns(3).Hidden & w.Columns(4).Hidden', 'w.Columns(2).Delete', 'S: w.Columns(2).Hidden & w.Columns(3).Hidden')
TR("TShift", "sh_obj", 'Set r = w.Range("A5")', 'w.Rows(3).Delete', 'S: r.Address & r.Value', 'w.Rows(2).Insert', 'S: r.Address & r.Value', 'w.Rows(5).Delete', 'E: s = r.Address', 'S: TypeName(r)', 'S: r Is Nothing', 'E: s = r.Value', 'E: r.Value = 5', 'Set r = w.Range("B2:C6")', 'w.Rows("3:4").Delete', 'S: r.Address', 'w.Range("B3").Delete -4162', 'S: r.Address', 'w.Range("B3:C3").Delete -4162', 'S: r.Address', 'w.Range("B1:C1").Insert -4121', 'S: r.Address', 'w.Columns(3).Insert', 'S: r.Address')
TR("TShift", "sh_obj2", 'Set r = w.Rows(3)', 'r.Insert', 'S: r.Address', 'r.Delete', 'E: s = r.Address', 'Set r = w.Range("A3")', 'r.EntireRow.Insert', 'S: r.Address & r.Offset(-1).Address', 'Set r = w.Range("A2:A4")', 'r.Insert', 'S: r.Address', 'Set r = w.Range("A2:B3,D5:E6")', 'w.Rows(3).Delete', 'S: r.Address', 'w.Rows(2).Delete', 'S: r.Address', 'E: s = r.Areas.Count', 'Set r = w.Rows(4).Cells(2)', 'w.Rows(1).Delete', 'S: r.Address', 'Set r = w.Range("A1:C3").Rows(2)', 'w.Rows(1).Delete', 'S: r.Address', 'Set r = w.Range("B:B")', 'w.Columns(1).Insert', 'S: r.Address', 'w.Rows(3).Delete', 'S: r.Address', 'Set r = w.UsedRange', 'w.Rows(3).Insert', 'S: r.Address')
TR("TShift", "sh_each", 'For Each r In w.Range("A1:A8")', 's = s & r.Value', 'If r.Row = 2 Or r.Row = 3 Then r.EntireRow.Delete', 'Next', 'S: s', GRID, *CELLS, 's = ""', 'For Each r In w.Range("A1:A8").Rows', 's = s & r.Cells(1, 1).Value & ","', 'If r.Cells(1, 1).Value = "A3" Then r.EntireRow.Delete', 'Next', 'S: s', GRID, *CELLS, 's = ""', 'For Each r In w.Range("A1:A6")', 's = s & r.Value & ","', 'If r.Value = "A2" Then r.EntireRow.Insert', 'If Len(s) > 60 Then Exit For', 'Next', 'S: s', GRID, *CELLS, 's = ""', 'For i = 2 To 8', 'If w.Cells(i, 1).Value = "A3" Or w.Cells(i, 1).Value = "A4" Then w.Rows(i).Delete', 'Next', GRID, 'For i = 5 To 2 Step -1', 'w.Rows(i).Insert', 'Next', GRID)
TR("TShift", "sh_multi", 'w.Range("A2,A4:A5,A7").EntireRow.Delete', GRID, *CELLS, 'Application.Union(w.Rows(6), w.Rows(2)).Delete', GRID, *CELLS, 'w.Range("A2,C3").Delete', GRID, *CELLS, 'w.Range("A2,C3").Delete -4159', GRID, *CELLS, 'E: w.Range("A2:B3,B3:C4").Delete', GRID, 'E: w.Range("A2:B3,B3:C4").EntireRow.Delete', GRID, *CELLS, 'E: w.Range("A2,A4:A5").EntireRow.Insert', GRID, *CELLS, 'E: w.Range("A2,A4").Insert', GRID, *CELLS, 'E: w.Range("B2,D2").EntireColumn.Delete', GRID)
TR("TShift", "sh_multi2", 'E: w.Range("A2:A3,B2:B3").Delete -4162', GRID, *CELLS, 'E: w.Range("A2,A4,A2").EntireRow.Delete', GRID, *CELLS, 'E: w.Range("A2,B4:C5,D1").Delete', GRID, *CELLS, 'E: w.Range("A5,A2").Insert -4121', GRID, *CELLS, 'E: w.Range("A2:B2,D2").Insert -4161', GRID, *CELLS, 'E: w.Range("B:B,D:D").Insert', GRID)
TR("TShift", "sh_sel", 'w.Activate', 'w.Range("C5").Select', 'w.Rows(3).Delete', 'S: Selection.Address & ActiveCell.Address', 'w.Rows(5).Delete', 'S: Selection.Address', 'w.Rows(2).Insert', 'S: Selection.Address', 'w.Range("B2:D6").Select', 'w.Range("C4").Activate', 'w.Rows(4).Delete', 'S: Selection.Address & ActiveCell.Address', 'w.Rows(3).Insert', 'S: Selection.Address & ActiveCell.Address', 'w.Columns(3).Delete', 'S: Selection.Address & ActiveCell.Address', 'w.Rows(4).Select', 'Selection.Delete', 'S: Selection.Address & ActiveCell.Address', 'Selection.Insert', 'S: Selection.Address & ActiveCell.Address', 'w.Range("C5").Select', 'Selection.Delete -4159', 'S: Selection.Address & ActiveCell.Address', 'Selection.EntireRow.Insert', 'S: Selection.Address & ActiveCell.Address')
TR("TShift", "sh_used1", USED, 'w.Rows("5:8").Delete', LAST, USED, LAST, 'w.Rows(2).Insert', LAST, USED, 'w.Columns(1).Insert', USED, 'w.Range("A1").Insert -4121', USED, 'w.Rows(12).Insert', USED, 'w.Range("K12").NumberFormat = "0.00"', USED, 'w.Rows(5).Insert', USED, 'w.Rows(13).Delete', USED, own=True)
TR("TShift", "sh_used2", 'w.Range("A5:F8").Delete -4162', LAST, USED, 'w.Range("E1:F4").Delete -4159', LAST, USED, 'w.Columns(1).Delete', LAST, USED, 'w.Rows(1).Insert', LAST, USED, 'w.Rows(1).Insert', USED, 'w.Rows("1:2").Delete', USED, 'w.Cells.Delete', USED, LAST, own=True)
TR("TShift", "sh_edge3", 'w.Columns(3).NumberFormat = "0.0"', 'E: w.Rows(1).Insert', 'E: w.Range("C5").Insert -4121', 'E: w.Range("A5:F5").Insert -4121', own=True)
TR("TShift", "sh_edge4", 'w.Range("C1048576").Formula = "=1"', 'E: w.Rows("2:3").Insert', 'w.Range("C1048576").Value = ""', 'E: w.Rows("2:3").Insert', 'w.Range("C1048576").Value = Chr(39)', 'E: w.Rows("2:3").Insert', 'w.Range("C1048576").ClearContents', 'E: w.Rows("2:3").Insert', 'w.Range("C1048575").Value = 1', 'E: w.Rows("2:3").Insert', 'E: w.Rows("2").Insert', 'S: w.Range("C1048576").Value', own=True)
TR("TShift", "sh_prot1", 'w.Protect "x"', 'E: w.Rows(3).Delete', 'E: w.Rows(3).Insert', 'E: w.Range("A3").Delete', 'E: w.Columns(3).Insert', 'w.Unprotect "x"', 'w.Protect "x", UserInterfaceOnly:=True', 'E: w.Rows(3).Delete', 'E: w.Rows(3).Insert', 'E: w.Range("A3").Delete', 'w.Unprotect "x"', 'w.Protect "x", AllowDeletingRows:=True, AllowInsertingRows:=True', 'E: w.Rows(3).Delete', 'E: w.Rows(3).Insert', 'E: w.Range("A3").Insert', 'E: w.Columns(3).Delete', 'w.Unprotect "x"', 'w.Rows(4).Locked = False', 'w.Protect "x", AllowDeletingRows:=True, AllowInsertingRows:=True', 'E: w.Rows(4).Delete', 'E: w.Rows("4:5").Delete', 'S: w.Range("A3").Locked', 'w.Unprotect "x"', own=True)
TR("TShift", "sh_prot2", 'w.Columns(2).Locked = False', 'w.Protect "x", AllowDeletingColumns:=True, AllowInsertingColumns:=True', 'E: w.Columns(2).Insert', 'E: w.Columns(3).Delete', 'E: w.Columns(4).Delete', 'E: w.Rows(3).Delete', 'E: w.Rows(3).Insert', 'E: w.Range("B2").Insert', 'S: w.Columns(3).Locked & w.Columns(2).Locked', 'w.Unprotect "x"', GRID, own=True)
# What follows: formulas, here and on another sheet; loops; several areas; protection
TR("TShift2", "sh_val", 'w.Range("H1:H8").Formula = "=ROW()"', 'w.Range("I1:I8").Formula = "=ROW(H1)*10"', 'w.Range("J1").Formula = "=SUM(H1:H8)"', 'w.Range("J2").Formula = "=INDIRECT(""A5"")"', 'w.Range("J3").Formula = "=COUNTA(A1:A8)&ROWS(A2:A6)"', 'w.Range("J5").Formula = "=A6&A7"', 'w.Rows(4).Delete', 'S: Marks(w.Range("H1:J8"))', 'S: Frms(w.Range("H3:J4"))', 'w.Rows(6).Delete', 'S: Marks(w.Range("H1:J8"))', 'S: Frms(w.Range("J1:J4"))', 'w.Rows(3).Insert', 'S: Marks(w.Range("H1:J8"))', 'S: Frms(w.Range("J1:J5"))', 'w.Columns(1).Insert', 'S: Marks(w.Range("I1:K4"))', 'w.Columns(2).Delete', 'S: Marks(w.Range("H1:J8"))')
TR("TShift2", "sh_man", 'w.Range("H1:H8").Formula = "=ROW()"', 'w.Range("I1").Formula = "=SUM(H1:H8)"', 'w.Range("I2").Formula = "=COUNTA(A1:A8)"', 'Application.Calculation = -4135', 'w.Rows(4).Delete', 'S: Marks(w.Range("H1:I8"))', 'S: Frms(w.Range("I1:I2"))', 'w.Rows(5).Delete', 'S: Marks(w.Range("H1:I8"))', 'w.Range("A2").Delete -4162', 'S: Marks(w.Range("H1:I8"))', 'w.Rows(4).Insert', 'S: Marks(w.Range("H1:I8"))', 'w.Calculate', 'S: Marks(w.Range("H1:I8"))', 'Application.Calculation = -4105', 'S: Marks(w.Range("H1:I8"))')
TR("TShift2", "sh_other", 'm.Range("A1").Formula = "=%S!A5"', 'm.Range("A2").Formula = "=SUM(%S!A2:A6)"', 'm.Range("A3").Formula = "=%S!A5&%S!$B$6&A1"', 'm.Range("A4").Formula = "=COUNTA(%S!A:A)"', 'm.Range("A5").Formula = "=COUNTA(%S!3:4)"', 'w.Rows(5).Delete', 'S: Frms(m.Range("A1:A5"))', 'S: Marks(m.Range("A1:A5"))', 'w.Rows(4).Insert', 'S: Frms(m.Range("A1:A5"))', 'S: Marks(m.Range("A1:A5"))', 'w.Range("A2:A8").Delete -4159', 'S: Frms(m.Range("A1:A5"))', 'S: Marks(m.Range("A1:A5"))', 'w.Range("H5").FormulaR1C1 = "=R[-2]C[-7]&R1C1"', 'w.Rows(4).Delete', 'S: w.Range("H4").FormulaR1C1', 'w.Rows(3).Delete', 'S: w.Range("H3").FormulaR1C1 & w.Range("H3").Formula')
TR("TShift2", "sh_first", 'w.Columns(3).NumberFormat = "0.0"', 'w.Rows(5).NumberFormat = "0%"', 'w.Rows(1).Insert', 'S: w.Range("C1").NumberFormat & w.Range("B1").NumberFormat', 'w.Range("C1").NumberFormat = "@"', 'w.Range("C1").Insert -4121', 'S: w.Range("C1").NumberFormat & w.Range("C2").NumberFormat', 'w.Columns(1).Insert', 'S: w.Range("A6").NumberFormat & w.Range("A5").NumberFormat', 'w.Range("A6").NumberFormat = "@"', 'w.Range("A6").Insert -4161', 'S: w.Range("A6").NumberFormat & w.Range("B6").NumberFormat', 'w.Range("D4:D9").Delete -4162', 'S: Fmts(w.Range("D1:D9"))', 'w.Rows(7).Insert', 'S: w.Rows(7).NumberFormat', 'w.Range("B7").NumberFormat = "@"', 'w.Rows(8).Insert', 'S: w.Range("A8").NumberFormat & w.Range("B8").NumberFormat & w.Range("XFD8").NumberFormat', own=True)
TR("TShift2", "sh_mixed", 'E: w.Range("A2:A3,C2").Delete', GRID, *CELLS, 'E: w.Range("C2,A2:A3").Delete', GRID, *CELLS, 'E: w.Range("A2:A3,C2").Insert', GRID, *CELLS, 'E: w.Range("C2,A2:A3").Insert', GRID, *CELLS, 'E: w.Range("A2:B3,B3:C4").Insert', 'E: w.Range("A2,A2").Insert', 'E: w.Range("A2,A3").EntireRow.Insert', GRID)
TR("TShift2", "sh_mixed2", 'E: w.Range("2:2,B:B").Delete', GRID, *CELLS, 'E: w.Range("2:2,B4").Delete', GRID, *CELLS, 'E: w.Range("A2,A3").EntireRow.Delete', GRID, *CELLS, 'E: w.Range("A2,C2").EntireRow.Delete', GRID, *CELLS, 'E: w.Range("A3:A8").SpecialCells(4).EntireRow.Delete', 'w.Range("A3,A5,B6").ClearContents', 'E: w.Range("A2:A8").SpecialCells(4).EntireRow.Delete', GRID)
TR("TShift2", "sh_each2", 'For Each r In w.Range("A1:C2")', 's = s & r.Value & ","', 'If r.Value = "B1" Then r.EntireColumn.Delete', 'Next', 'S: s', GRID, *CELLS, 's = ""', 'For Each r In w.Range("A1:A3,B5:B7")', 's = s & r.Value & ","', 'If r.Value = "A2" Then r.EntireRow.Delete', 'Next', 'S: s', *CELLS, 's = ""', 'For Each r In w.Range("A2:A4")', 's = s & r.Value & ","', 'r.EntireRow.Delete', 'Next', 'S: s', GRID2, *CELLS, 's = ""', 'For Each r In w.Range("A1:A20")', 's = s & r.Row & ","', 'If IsEmpty(r.Value) Then Exit For', 'If r.Row Mod 2 = 0 Then r.Delete', 'Next', 'S: s', GRID2, 'With w.Rows(3)', '.Delete', 'E: s = .Address', 'End With', 'With w.Range("A3")', '.EntireRow.Insert', 'S: .Address', 'End With')
TR("TShift2", "sh_spill1", 'w.Range("H2").Formula2 = "=A2:A5"', 'S: Marks(w.Range("H1:H9"))', 'E: w.Rows(3).Delete', 'S: Marks(w.Range("H1:H9"))', 'E: w.Rows(3).Insert', 'S: Marks(w.Range("H1:H9")) & w.Range("H2").Formula2', 'E: w.Range("H3").Insert -4121', 'S: Marks(w.Range("H1:H9"))', 'E: w.Range("H4").Delete -4162', 'S: Marks(w.Range("H1:H9"))', 'E: w.Rows(2).Delete', 'S: Marks(w.Range("H1:H9"))')
TR("TShift2", "sh_prot", 'w.Protect "x", AllowDeletingRows:=True, AllowInsertingRows:=True', 'E: w.Rows(3).Delete', 'E: w.Rows(3).Insert', 'E: w.Range("A3").Insert', 'E: w.Range("A3").Delete', 'E: w.Columns(3).Delete', 'E: w.Columns(3).Insert', 'w.Unprotect "x"', 'w.Rows(4).Locked = False', 'w.Protect "x", AllowDeletingRows:=True, AllowInsertingRows:=True', 'E: w.Rows("4:5").Delete', 'E: w.Rows(4).Delete', 'E: w.Rows(4).Insert', 'S: w.Range("A4").Locked', GRID2, own=True)
TR("TShift2", "sh_prot2_5", 'w.Range("A4:F4").Locked = False', 'w.Protect "x", AllowDeletingRows:=True', 'E: w.Rows(4).Delete', 'E: w.Rows(4).Insert', 'E: w.Rows(12).Delete', 'w.Unprotect "x"', 'w.Cells.Locked = False', 'w.Protect "x"', 'E: w.Range("A3").Delete', 'E: w.Range("A3").Insert', 'E: w.Rows(3).Delete', 'E: w.Rows(3).Insert', GRID2, own=True)
TR("TShift2", "sh_cells", 'E: w.Cells.Insert', 'S: w.Range("A1").Value', 'Set r = w.Range("C3")', 'E: w.Cells.Delete', 'S: w.UsedRange.Address & w.Range("A1").Value', 'E: s = r.Address', *CELLS, 'E: w.UsedRange.Delete', GRID, *CELLS, 'E: w.UsedRange.EntireRow.Delete', GRID)
# While a filter hides rows, and where the filter's range ends
TR("TShift3", "sh_fi_rows", FHIDE, 'E: w.Rows("3:5").Delete', GRID2, FSEE, 'E: w.Rows(3).Insert', GRID2, FSEE, 'E: w.Rows(5).Delete', GRID2, FSEE, 'w.AutoFilterMode = False', GRID2, 'S: Vis(w)', own=True)
TR("TShift3", "sh_fi_cells", FHIDE, 'E: w.Range("A3:C5").Delete -4162', GRID2, FSEE, 'E: w.Range("A3:C3").Insert -4121', GRID2, FSEE, 'E: w.Range("A3").Delete -4162', GRID2, FSEE, 'E: w.Range("E3").Delete -4162', 'E: w.Range("A3:F3").Insert -4121', 'w.AutoFilterMode = False', GRID)
TR("TShift3", "sh_fi_vis", FHIDE, 'E: w.Range("A2:C8").SpecialCells(12).EntireRow.Delete', FSEE, GRID2, 'w.AutoFilterMode = False', GRID2, 'S: Vis(w)', own=True)
TR("TShift3", "sh_fi_vis2", FHIDE, 'E: w.Range("A2:C8").EntireRow.Delete', FSEE, GRID2, 'w.AutoFilterMode = False', GRID2, 'S: Vis(w)', own=True)
TR("TShift3", "sh_fi_vis3", 'w.Range("A1:C8").AutoFilter 1, "=A4", 2, "=A6"', FSEE, 'E: w.Range("A1:C8").Offset(1).SpecialCells(12).EntireRow.Delete', FSEE, 'w.ShowAllData', GRID2, FSEE, own=True)
TR("TShift3", "sh_fi_hid", FHIDE, 'E: w.Rows(4).Delete', GRID2, FSEE, 'E: w.Rows(6).Insert', GRID2, FSEE, 'E: w.Range("A5").EntireRow.Delete', GRID2, FSEE, 'E: w.Rows("4:6").Insert', GRID2, FSEE)
TR("TShift3", "sh_fi_head", FHIDE, 'E: w.Rows(1).Delete', 'S: w.AutoFilterMode & Vis(w)', GRID2)
TR("TShift3", "sh_fi_head2", 'w.Range("A1:C8").AutoFilter', 'E: w.Rows(1).Insert', FSEE, 'E: w.Rows(4).Delete', FSEE, 'E: w.Rows(9).Insert', FSEE, 'E: w.Rows(8).Insert', FSEE, 'E: w.Range("A3:C3").Delete -4162', FSEE, 'E: w.Rows(2).Delete', 'S: w.AutoFilterMode & Vis(w)', GRID)
TR("TShift3", "sh_fi_cols", FHIDE, 'E: w.Columns(1).Insert', FSEE, 'E: w.Columns(3).Delete', FSEE, 'E: w.Columns(3).Insert', FSEE, 'E: w.Columns(2).Delete', 'S: w.AutoFilterMode & w.FilterMode & Vis(w)', 'S: w.AutoFilter.Range.Address')
TR("TShift3", "sh_fi_man", 'w.Range("A1:C8").AutoFilter', 'w.Rows(4).Hidden = True', 'E: w.Rows("3:5").Delete', GRID2, 'S: Vis(w)', 'w.Rows(4).Hidden = True', 'w.AutoFilterMode = False', 'E: w.Rows("3:5").Delete', GRID2, 'S: Vis(w)')
TR("TShift3", "sh_fi_loop", FHIDE, 'For i = 8 To 2 Step -1', 'If w.Rows(i).Hidden Then w.Rows(i).Delete', 'Next', GRID2, FSEE, 'w.ShowAllData', FSEE)
TR("TShift3", "sh_fi_loop2", FHIDE, 'For i = 8 To 2 Step -1', 'If Not w.Rows(i).Hidden Then w.Rows(i).Delete', 'Next', GRID2, FSEE, 'w.ShowAllData', GRID2, FSEE)
TR("TShift3", "sh_fi_out", FHIDE, 'E: w.Rows(10).Delete', 'E: w.Rows("7:12").Delete', GRID2, FSEE, 'E: w.Rows(12).Insert', 'E: w.Columns(6).Delete', 'E: w.Range("E2:F2").Delete -4162', GRID)
TR("TShift3", "sh_fr_cell", FPART, 'E: w.Range("B3:C3").Delete -4162', FAT, 'E: w.Range("A3:F4").Insert -4121', FAT, 'E: w.Range("B2:C2").Insert -4121', FAT, 'E: w.Range("A1:F1").Delete -4162', FAT, 'E: w.Range("A2:A20").Insert -4161', FAT, 'E: w.Range("A1:A20").Delete -4159', FAT, 'E: w.Range("B2:C2").Delete -4162', 'S: w.AutoFilterMode')
TR("TShift3", "sh_fr_cell2", FPART, 'E: w.Range("A1:A8").Insert -4161', FAT, 'E: w.Range("A8:F8").Insert -4121', FAT, 'E: w.Range("C3").Insert -4121', FAT, 'E: w.Range("E3").Delete -4162', FAT, 'E: w.Range("A1:F20").Delete -4162', 'S: w.AutoFilterMode', GRID)
TR("TShift3", "sh_fm_left", FHIDE, 'E: w.Range("E3").Delete -4159', GRID, 'E: w.Range("E3").Insert -4161', GRID, 'E: w.Range("E3").Insert -4121', 'E: w.Range("E12").Insert -4121', 'E: w.Range("E12").Delete -4162', GRID, 'E: w.Range("B3").Delete', 'w.AutoFilterMode = False', GRID)
TR("TShift3", "sh_fm_left2", FHIDE, 'E: w.Range("B3").Delete -4159', 'E: w.Range("B3").Insert -4161', 'w.Range("H12").Value = 1', 'w.Range("H13").Value = 2', 'w.Range("G12").Value = 3', 'E: w.Range("H12").Delete', 'w.AutoFilterMode = False', 'S: Marks(w.Range("G11:H13"))', GRID)
TR("TShift3", "sh_fm_multi", FHIDE, 'E: w.Range("A3,A5").EntireRow.Delete', GRID2, 'S: Vis(w)', 'E: w.Range("A2:A4,A6").EntireRow.Delete', GRID2, 'S: Vis(w)', 'E: w.Columns("D:E").Delete', 'E: w.Range("A2:C3").Rows(1).Delete', GRID2, 'w.AutoFilterMode = False', GRID)
TR("TShift3", "sh_fm_multi2", FHIDE, 'E: w.Range("A3:A5,A7:A8").EntireRow.Delete', GRID2, 'S: Vis(w) & w.AutoFilter.Range.Address', 'E: w.Range("A2,A3").EntireRow.Insert', GRID2, 'S: Vis(w) & w.AutoFilter.Range.Address')
TR("TShift3", "sh_ext", 'w.Range("B2:C5").AutoFilter', FAT, 'w.Range("H1").Value = 1', FAT, 'w.Rows(20).Insert', FAT, 'w.Range("B9").Value = 1', FAT, 'w.Range("D10").Value = 1', FAT, 'w.Rows(30).Delete', FAT, 'w.Range("B2:C5").AutoFilter 1, "B4"', FAT, 'S: Vis(w)', 'w.Range("C10").Value = 1', FAT, 'w.Rows(30).Delete', FAT, 'S: Vis(w)', 'w.Range("B12").Value = 1', 'w.Rows(11).Delete', FAT, own=True)
TR("TShift3", "sh_ext2", 'w.Range("A1:C5").AutoFilter 1, "A4"', FAT, 'S: Vis(w)', 'w.Rows(3).Delete', FAT, 'S: Vis(w)', 'w.Range("A1:C5").AutoFilter 1, "A6"', FAT, 'S: Vis(w)')
TR("TShift3", "sh_ext3", 'w.Rows(7).ClearContents', 'w.Range("A1:C4").AutoFilter', 'w.Rows(3).Insert', FAT, 'w.Rows(8).Delete', FAT, 'w.Rows(3).Delete', FAT, 'w.Rows(4).Insert', FAT, 'w.Columns(2).Insert', FAT)
TR("TShift3", "sh_crit", 'w.Range("A1:C8").AutoFilter 1, "<>A4"', 'w.Range("A1:C8").AutoFilter 2, "<>B6"', 'S: Vis(w)', 'w.Columns(1).Delete', 'S: Vis(w) & w.FilterMode & w.AutoFilter.Range.Address', 'w.Columns(1).Insert', 'S: Vis(w) & w.FilterMode & w.AutoFilter.Range.Address', 'w.Columns(3).Delete', 'S: Vis(w) & w.FilterMode & w.AutoFilter.Range.Address', 'w.Columns(2).Delete', 'S: w.AutoFilterMode & Vis(w)')
TR("TShift3", "sh_multi_5", FHIDE, 'E: w.Range("A2,A7").EntireRow.Insert', 'E: w.Range("A2,A12").EntireRow.Insert', 'E: w.Range("A20,A22").EntireRow.Insert', 'E: w.Range("F1,H1").EntireColumn.Insert', 'E: w.Range("F1,H1").EntireColumn.Delete', 'E: w.Range("A2:A3").EntireRow.Insert', 'S: Vis(w)', GRID2, 'E: w.Cells.Delete', 'S: w.AutoFilterMode & Vis(w)')
TR("TShift3", "sh_man_5", FHIDE, 'w.Rows(3).Hidden = True', 'S: Vis(w)', 'E: w.Rows("2:5").Delete', GRID2, 'S: Vis(w)', 'w.Rows(12).Hidden = True', 'w.Range("A11:A13").Value = "z"', 'E: w.Rows("11:13").Delete', 'S: Marks(w.Range("A9:A14"))', 'S: Vis(w)')
TR("TShift3", "sh_areas", FHIDE, 'E: w.Range("A3,A4").EntireRow.Delete', GRID2, 'S: Vis(w)')
TR("TShift3", "sh_areas2", FHIDE, 'E: w.Range("A4,A6").EntireRow.Delete', GRID2, 'S: Vis(w)')
TR("TShift3", "sh_areas3", FHIDE, 'E: w.Range("A3:B3,C5").Delete', GRID, 'S: Vis(w)', 'E: w.Range("A2:B2,E2").Delete -4162', GRID)
TR("TShift3", "sh_low1", 'w.Range("A1:C4").AutoFilter', FAT, 'w.Range("A1:C4").AutoFilter 1, ">3"', FAT, *SEEN, 'w.Range("A5:C6").ClearContents', FAT, *SEEN, 'w.Range("A5:C8").Value = 9', FAT, *SEEN, 'w.Range("A1:C4").AutoFilter 1, "<4"', FAT, *SEEN, 'w.Range("A5:C8").ClearContents', FAT, 'w.ShowAllData', FAT, *SEEN, fill=RISING, own=True)
TR("TShift3", "sh_low2", 'w.Range("A1:C4").AutoFilter 1, "2"', FAT, 'w.Range("A5:C6").ClearContents', FAT, 'w.AutoFilterMode = False', *SEEN, fill=RISING, own=True)
# Where the last cell is afterwards
TR("TShift4", "sh_lc1", 'w.Rows("5:8").Delete', 'w.Rows(2).Insert', LAST, 'w.Rows(2).Insert', LAST, 'w.Rows(2).Delete', LAST, 'w.Columns(2).Insert', LAST, USED, LAST, fill=ONES, own=True)
TR("TShift4", "sh_lc2", 'w.Range("A7:F8").ClearContents', 'w.Rows(2).Insert', LAST, 'w.Rows(2).Delete', LAST, USE, 'w.Range("F1:F8").ClearContents', 'w.Columns(2).Insert', LAST, 'w.Columns(2).Delete', LAST, USED, fill=ONES, own=True)
TR("TShift4", "sh_lc3", 'w.Range("A7:F8").ClearContents', 'w.Range("B2").Insert -4121', LAST, USE, 'w.Range("B9").ClearContents', 'w.Range("A1:F1").Insert -4121', LAST, 'w.Rows(20).Insert', LAST, 'w.Rows(3).Delete', LAST, 'w.Range("H12").Value = 1', LAST, 'w.Rows(12).Delete', LAST, USED, fill=ONES, own=True)
TR("TShift4", "sh_lc4", 'w.Rows(8).Delete', LAST, 'w.Rows(7).Delete', LAST, 'w.Rows(1).Delete', LAST, 'w.Range("H9").Value = 1', 'w.Rows(9).ClearContents', LAST, 'w.Rows(2).Delete', LAST, 'w.Rows(2).Insert', LAST, 'w.Range("A1").Value = 2', LAST, 'w.Columns(8).Delete', LAST, 'w.Columns(9).Insert', LAST, fill=ONES, own=True)
TR("TShift4", "sh_lc5", 'w.Columns("E:F").Delete', LAST, 'w.Rows(2).Insert', LAST, USED, 'w.Rows("8:9").Delete', LAST, 'w.Range("A1").Insert -4121', LAST, USED, fill=ONES, own=True)
TR("TShift4", "sh_a", USE, 'w.Range("B1").Insert -4121', LAST, USE, 'w.Range("H1").Insert -4121', LAST, USE, 'w.Range("A5").Insert -4161', LAST, USE, 'w.Range("A12").Insert -4161', LAST, USE, 'w.Range("B5").Insert -4161', LAST, USE, 'w.Range("G1").Insert -4161', LAST, USE, 'w.Range("H1").Insert -4161', LAST, fill=LSHAPE, own=True)
# Which way they close up when the macro does not say: from below, unless nothing is there and something is beside them
def TW(name, *cases):
    TR("TShift4", name, *[x for setup, act in cases for x in ("w.Cells.Clear", *setup, 'Set dn = w.Range("C20")', 'Set sd = w.Range("K5")', f"w.{act}", 'S: dn.Address(False, False) & " " & sd.Address(False, False)')], fill=(), own=True)
def ones(*cells): return [f'w.Range("{a}").Value = 1' for a in cells]
def shown_as(*cells): return [f'w.Range("{a}").NumberFormat = "0.00"' for a in cells]
CELL1, TALL2, WIDE2 = 'Range("C5")', 'Range("C5:C6")', 'Range("C5:D5")'
TW("sh_way_none", *[(ones(*c), f"{a}.{k}") for c, a, k in (((), CELL1, "Delete"), ((), CELL1, "Insert"), ((), TALL2, "Delete"), ((), TALL2, "Insert"), ((), WIDE2, "Delete"), ((), WIDE2, "Insert"), (("C5",), CELL1, "Delete"),
   (("C5",), TALL2, "Delete"), (("C5",), TALL2, "Insert"), (("A1:B9",), CELL1, "Delete"), (("A1:B9",), TALL2, "Delete"), (("C9",), TALL2, "Insert"), (("C9",), TALL2, "Delete"))])
TW("sh_way_fmt", (shown_as("F5"), CELL1 + ".Delete"), (shown_as("F5"), CELL1 + ".Insert"), (shown_as("C9"), TALL2 + ".Delete"), (shown_as("C9"), TALL2 + ".Insert"), (shown_as("F5") + ones("C9"), TALL2 + ".Delete"),
   (shown_as("C9") + ones("F5"), CELL1 + ".Delete"), (shown_as("C9") + ones("F5"), CELL1 + ".Insert"), (['w.Rows(5).NumberFormat = "0.00"'], CELL1 + ".Delete"), (['w.Columns(3).NumberFormat = "0.00"'], TALL2 + ".Delete"))
TW("sh_way_kind", (['w.Range("F5").Formula = "="""""'], CELL1 + ".Delete"), (['w.Range("F5").Value = Chr(39)'], CELL1 + ".Delete"), (['w.Range("F5").Value = ""'], CELL1 + ".Delete"), (ones("C300"), TALL2 + ".Delete"), (ones("ZZ5"), CELL1 + ".Delete"),
   (ones("F6"), TALL2 + ".Delete"), (ones("D9"), 'Range("C5:D7").Delete'), (ones("F5", "C9"), CELL1 + ".Delete"), (ones("F5", "C9"), TALL2 + ".Delete"))
TW("sh_way_areas", *[(ones(*c), f"Range({q(a)}).{k}") for c, a, k in ((("F5",), "C5,C8", "Delete"), (("F8",), "C5,C8", "Delete"), (("F5", "C9"), "C5,H8", "Delete"), (("F5", "H9"), "C5,H8", "Delete"), (("C9",), "C5:C6,H8", "Delete"),
   (("F5", "C9"), "C5:C6,H8", "Delete"), (("H9",), "C5:C6,H8", "Delete"), (("F5",), "C5,H8", "Insert"), (("C9",), "C5:C6,H8", "Insert"), (("J8",), "C5,H8", "Insert"))])
TW("sh_way_areas2", *[(ones(*c), f"Range({q(a)}).Delete") for c, a in ((("J8",), "H8,C5"), (("F5",), "H8,C5"), (("F5", "H9"), "H8,C5"), (("F5", "C9"), "H8,C5"), (("F5", "C9"), "H8:H9,C5"), (("J8", "H12", "F5"), "H8:H9,C5"), (("J8", "H12", "C9"), "H8,C5:C6"), (("J8", "C9"), "H8,C5:C6"))])
for n, areas in enumerate([["B2", "B2:B3", "B2:C2", "B2:C3", "B2:C4", "B2:D3", "B2:E3"], ["B2:B5", "B2:E2", "B2:D4", "B2:C5", "B2:E4", "B2:F3", "B2:C6"]], 1):
    TR("TShift4", f"sh_shape{n}", *[x for a in areas for x in (*CELLS, f'w.Range("{a}").Delete', 'S: Marks(w.Range("B2:C2"))', *CELLS, f'w.Range("{a}").Insert', GRID)])
# The whole sheet: its columns keep their formats, and are shown again
for n, act in enumerate(("w.Cells.Delete", "w.Cells.Delete -4159", 'w.Columns("A:XFD").Delete', "w.UsedRange.EntireRow.Delete", "w.UsedRange.Delete"), 1):
    TR("TShift4", f"sh_all{n}", 'w.Columns(2).NumberFormat = "0.00"', 'w.Rows(5).NumberFormat = "0.0"', 'w.Range("F7").NumberFormat = "0%"', "w.Rows(3).Hidden = True", act,
       'S: w.Range("B1").NumberFormat & " " & w.Range("B5").NumberFormat & " " & w.Range("A5").NumberFormat & " " & w.Range("F7").NumberFormat & " " & w.Range("XFD5").NumberFormat',
       "S: w.Rows(3).Hidden", USED, LAST, "N: Application.WorksheetFunction.CountA(w.Cells)", fill=ONES[:1], own=True)
TR("TShift4", "sh_hidden", "w.Columns(3).Hidden = True", "w.Columns(5).Hidden = True", 'w.Rows("1:8").Delete', "S: w.Columns(3).Hidden & w.Columns(5).Hidden", 'w.Columns("A:F").Delete', "S: w.Columns(3).Hidden & w.Columns(5).Hidden",
   "w.Columns(3).Hidden = True", 'w.Range("A1:XFD8").Delete -4162', "S: w.Columns(3).Hidden", 'w.Range("A1:C1048576").Delete -4159', "S: w.Columns(3).Hidden", "w.Columns(3).Hidden = True", 'w.Columns("B:XFD").Delete', "S: w.Columns(3).Hidden",
   "w.Columns(3).Hidden = True", "w.Columns(4).Insert", "S: w.Columns(3).Hidden & w.Columns(4).Hidden & w.Columns(5).Hidden", "w.Cells.Delete", "S: w.Columns(3).Hidden")
# Names of the workbook, on a sheet of their own (NAMES)
NAMES += [("shCell", "ShiftN!$B$5", False), ("shRng", "ShiftN!$A$2:$A$6", False), ("shSum", "SUM(ShiftN!$A$2:$A$6)+1", False)]
def refers(*names): return [f'S: ThisWorkbook.Names("{n}").RefersTo' for n in names]
T("TShift2", "sh_names", "Dim w As Object, s As String", f'Set w = {W("ShiftN")}', *CELLS[1:], 'w.Range("H1").Formula = "=shCell"', "w.Rows(3).Delete", *refers("shCell", "shRng", "shSum"), 'S: w.Range("H1").Value & w.Range("shRng").Address',
  "w.Rows(4).Delete", *refers("shCell", "shRng"), 'S: w.Range("H1").Text', "w.Rows(2).Insert", *refers("shRng"), 'E: s = w.Range("shCell").Address', "w.Columns(1).Delete", *refers("shRng", "shSum"))
# Columns.Hidden and Rows.Hidden of the whole sheet
for n, (act, back) in enumerate((("w.Columns.Hidden = False", "w.Rows.Hidden = False"), ("w.Cells.EntireColumn.Hidden = False", "w.Cells.EntireRow.Hidden = False")), 1):
    TR("TShift4", f"sh_show{n}", "w.Columns(3).Hidden = True", "w.Rows(4).Hidden = True", f"E: {act}", "S: w.Columns(3).Hidden & w.Rows(4).Hidden", "w.Columns(3).Hidden = True", f"E: {back}", "S: w.Columns(3).Hidden & w.Rows(4).Hidden", fill=ONES[:1], own=True)
# A column with a width of its own, once hidden, is in use, shown again or not; Clear takes whole formats with it
UR, LC = "S: w.UsedRange.Address", "S: w.Cells.SpecialCells(11).Address"
def TH(name, *lines, module="TShift4"):
    SHEETS.append((f"ShiftH{sum(s[0].startswith('ShiftH') for s in SHEETS) + 1}", [10] * 6, []))
    T(module, name, "Dim w As Object", f"Set w = {W(SHEETS[-1][0])}", *lines)
TH("sh_hid1", 'w.Range("A1:B2").Value = 1', "w.Columns(6).Hidden = True", UR, LC, 'w.Range("A1:B2").ClearContents', UR, LC, "w.Columns(6).Hidden = False", UR, 'w.Range("A1").Value = 1', UR, "w.Columns(6).Hidden = True", UR, 'w.Range("A1").Delete', UR)
TH("sh_hid2", "w.Columns(4).Hidden = True", UR, LC, "w.Rows(3).Hidden = True", UR, LC, 'w.Range("A1").Value = 1', UR, 'w.Range("A1").ClearContents', UR, "w.Columns(4).Hidden = False", UR, "w.Rows(3).Hidden = False", UR)
TH("sh_hid3", 'w.Columns(2).NumberFormat = "0.0"', UR, "w.Columns(4).Hidden = True", UR, 'w.Range("B7").Value = 1', UR, 'w.Range("B7").ClearContents', UR, 'w.Rows(9).NumberFormat = "0.0"', UR, "w.Columns(4).Hidden = False", UR)
TH("sh_hid4", 'w.Range("A1:F8").Value = 1', "w.Columns(4).Hidden = True", "w.Columns(9).Hidden = True", UR, "w.Cells.ClearContents", UR, "w.Cells.Clear", UR, "w.Cells.Delete", UR, 'w.Range("A1").Value = 1', UR, "w.Rows(1).Delete", UR, 'w.Columns("A:C").Delete', UR)
TH("sh_hid5", 'w.Range("A1:F8").Value = 1', "w.Columns(3).Hidden = True", "w.Columns(5).Hidden = True", 'w.Rows("1:8").Delete', UR, 'w.Range("A1:F8").Value = 1', 'w.Columns("A:F").Delete', "S: w.Columns(3).Hidden & w.Columns(5).Hidden", UR)
TH("sh_hid6", 'w.Range("A1:B2").Value = 1', 'w.Columns("D:XFD").Hidden = True', UR, LC, 'w.Columns("D:XFD").Hidden = False', UR)
for n, act in enumerate(("w.Cells.Clear", "w.UsedRange.EntireRow.Delete", "w.UsedRange.Delete", "w.UsedRange.Clear"), 1):
    TH(f"sh_clear{n}", 'w.Range("A1:F8").Value = 1', 'w.Columns(2).NumberFormat = "0.00"', 'w.Rows(5).NumberFormat = "0.0"', 'w.Range("F7").NumberFormat = "0%"', UR, act, UR, LC, 'S: w.Range("B1").NumberFormat & " " & w.Range("A5").NumberFormat & " " & w.Range("F7").NumberFormat')
# What is in use once formats are given, taken back, copied, moved or cleared, columns hidden, cells merged: Excel
# compares a cell's whole format, whether General or a lock was given to it included, with its row's or column's
def TU(name, *lines, fill=True, module="TUsed"):
    SHEETS.append((f"Used{sum(s[0].startswith('Used') for s in SHEETS) + 1}", [10] * 6, []))
    T(module, name, "Dim w As Object", f"Set w = {W(SHEETS[-1][0])}", *(['w.Range("A1:C3").Value = 1'] if fill else []), *lines)
TU("us_ins", 'w.Range("A1").Value = 1', 'w.Columns(4).Hidden = True', UR, 'w.Columns(2).Insert', UR, 'w.Columns(9).Insert', UR, 'w.Columns(5).Insert', UR, 'w.Columns(5).Insert CopyOrigin:=1', UR, fill=False)
TU("us_del", 'w.Range("A1").Value = 1', 'w.Columns(5).Hidden = True', UR, 'w.Columns(2).Delete', UR, 'w.Columns(2).Delete', UR, 'w.Columns(9).Delete', UR, 'w.Columns("A:J").Delete', UR, fill=False)
TU("us_two", 'w.Range("A1").Value = 1', 'w.Columns("D:E").Hidden = True', UR, LC, 'w.Columns(5).Hidden = False', UR, LC, fill=False)
TU("us_gen", 'w.Range("H9").NumberFormat = "0.0"', UR, 'w.Range("H9").NumberFormat = "General"', LC, UR, LC, 'w.Range("H9").Clear', LC, UR, LC)
TU("us_gen3", 'w.Rows(9).NumberFormat = "0.0"', UR, 'w.Rows(9).NumberFormat = "General"', UR, 'w.Columns(8).NumberFormat = "0.0"', UR, 'w.Columns(8).NumberFormat = "General"', UR)
TU("us_gen4", 'w.Range("H9").Locked = False', UR, 'w.Range("H9").Locked = True', UR, 'w.Range("H9").Value = 5', 'w.Range("H9").ClearContents', UR, 'w.Range("H9").Value = "5%"', 'w.Range("H9").ClearContents', UR)
TU("us_imin", 'w.Columns(4).Hidden = True', UR, 'w.Columns(2).Insert', UR, 'w.Columns(2).Insert', UR, 'w.Columns(9).Insert', UR, 'w.Columns(2).Delete', UR, fill=False)
TU("us_iat", 'w.Columns(4).Hidden = True', 'w.Columns(4).Insert', UR, 'S: w.Columns(4).Hidden & w.Columns(5).Hidden', fill=False)
TU("us_iat2", 'w.Columns(4).Hidden = True', 'w.Columns(5).Insert', UR, 'S: w.Columns(4).Hidden & w.Columns(5).Hidden', fill=False)
TU("us_lrow", 'w.Range("A1:F9").Value = 1', 'w.Rows("8:9").Hidden = True', LC, 'w.Rows("6:9").Hidden = True', LC, 'w.Columns("E:F").Hidden = True', LC, 'w.Rows("1:9").Hidden = True', LC, UR, fill=False)
TU("us_lcol", 'w.Range("A1:F9").Value = 1', 'w.Columns("B:F").Hidden = True', LC, 'w.Columns("A:F").Hidden = True', LC, UR, fill=False)
TU("us_lall", 'w.Range("A1:F9").Value = 1', 'w.Columns("A:F").Hidden = True', 'w.Rows("1:9").Hidden = True', LC, 'w.Columns("A:F").Hidden = False', LC, fill=False)
TU("us_lgap", 'w.Range("A1:F9").Value = 1', 'w.Rows(9).Hidden = True', 'w.Rows(7).Hidden = True', LC, 'w.Columns(6).Hidden = True', 'w.Columns(4).Hidden = True', LC, fill=False)
TU("us_in", 'w.Range("B2").NumberFormat = "0.0"', 'w.Range("B2").NumberFormat = "General"', 'w.Range("A1:C3").ClearContents', UR, LC)
TU("us_typed", 'w.Range("H9").Value = "5%"', 'w.Range("H9").NumberFormat = "General"', 'w.Range("H9").ClearContents', UR, 'w.Range("H9").Clear', UR)
TU("us_rowcell", 'w.Rows(9).NumberFormat = "0.0"', 'w.Range("H9").NumberFormat = "General"', UR, 'w.Rows(9).NumberFormat = "General"', UR)
TU("us_many", 'w.Range("E5:H9").NumberFormat = "0.0"', 'w.Range("E5:H9").NumberFormat = "General"', UR, 'w.Rows(9).Delete', UR, 'w.Columns(8).Delete', UR, 'w.Range("A5").EntireRow.Insert', UR)
TU("us_copy", 'w.Range("H9").NumberFormat = "0.0"', 'w.Range("H9").NumberFormat = "General"', 'w.Range("H9").Copy w.Range("J12")', UR, 'w.Range("E15").Copy w.Range("K13")', UR)
TU("us_flt", 'w.Range("A1:F9").Formula = "=ROW()"', 'w.Range("A1:F9").AutoFilter 1, "<8"', LC, 'w.Range("A1:F9").AutoFilter 1, "<4"', LC, 'w.Range("A1:F9").AutoFilter 1, "99"', LC, UR, fill=False)
TU("us_wc", 'w.Range("H9").NumberFormat = "General"', 'w.Columns(8).NumberFormat = "0.0"', UR, 'w.Columns(8).NumberFormat = "General"', UR, 'w.Columns(8).Clear', UR)
TU("us_wr3", 'w.Range("H9").Locked = False', 'w.Rows(9).NumberFormat = "0%"', UR, 'w.Rows(9).Locked = True', UR)
TU("us_cross", 'w.Columns(8).NumberFormat = "0.0"', 'w.Range("H9").NumberFormat = "General"', UR, 'w.Range("H9").NumberFormat = "0.0"', UR, 'w.Range("H9").ClearContents', UR, 'w.Range("H9").Clear', UR)
TU("us_cc", 'w.Range("H9").Value = 1', 'w.Range("H9").ClearContents', UR, 'w.Range("H9").Value = #1/5/2024#', 'w.Range("H9").ClearContents', UR, 'w.Range("H9").Clear', UR)
TU("us_cpin", 'w.Range("H9").NumberFormat = "General"', 'w.Range("H9").Value = 4', 'w.Range("A2").Copy w.Range("H9")', 'w.Range("H9").ClearContents', UR, 'w.Range("E15").Copy w.Range("H9")', UR)
TU("us_cpin2", 'w.Range("H9").NumberFormat = "General"', 'w.Range("E15:F16").Copy w.Range("H9")', UR, 'w.Range("H9").Cut w.Range("K12")', UR)
TU("us_cut", 'w.Range("H9").NumberFormat = "General"', 'w.Range("H9").Cut w.Range("K12")', UR)
TU("us_big", 'w.Range("A1:XFD1").NumberFormat = "General"', UR, 'w.Range("H1:H1048576").NumberFormat = "General"', UR)
TU("us_sheet", 'w.Range("H9").NumberFormat = "General"', 'w.Cells.NumberFormat = "General"', UR, 'w.Range("H9").NumberFormat = "General"', UR, 'w.Cells.NumberFormat = "0.0"', UR, 'w.Range("H9").NumberFormat = "General"', UR, 'w.Cells.NumberFormat = "General"', UR, 'w.Range("H9").NumberFormat = "General"', UR)
TU("us_sheet2", 'w.Range("H9").NumberFormat = "General"', 'w.Cells.Locked = True', UR, 'w.Cells.Locked = False', UR)
TU("us_insr", 'w.Range("H9").NumberFormat = "General"', 'w.Rows(10).Insert', UR, 'w.Rows(9).Insert', UR)
TU("us_insc", 'w.Range("H9").NumberFormat = "General"', 'w.Columns(9).Insert', UR, 'w.Columns(8).Insert', UR)
TU("us_insd", 'w.Range("H9").NumberFormat = "General"', 'w.Range("H10").Insert -4121', UR, 'w.Range("I9").Insert -4161', UR, 'w.Range("H9").Insert -4121', UR)
TU("us_insv", 'w.Range("H9").Value = 1', 'w.Range("H9").NumberFormat = "General"', 'w.Rows(10).Insert', UR, 'w.Rows("9:10").ClearContents', UR)
TU("us_spil", 'w.Range("H11").NumberFormat = "General"', 'w.Range("H9").Formula2 = "=SEQUENCE(A1+4)"', UR, 'w.Range("A1").Value = 0', UR, 'w.Range("H9").ClearContents', UR)
TU("us_spcf", 'w.Range("H9").NumberFormat = "General"', 'w.Range("H9").Copy', 'w.Range("J12").PasteSpecial -4122', UR, 'w.Range("E15").Copy', 'w.Range("J12").PasteSpecial -4122', UR, 'w.Range("L14").PasteSpecial -4122', UR)
TU("us_spcv", 'w.Range("H9").NumberFormat = "General"', 'w.Range("E15").Copy', 'w.Range("H9").PasteSpecial -4163', UR, 'w.Range("H9").Copy', 'w.Range("J12").PasteSpecial -4163', UR)
TU("us_rowcp", 'w.Range("H9").NumberFormat = "General"', 'w.Rows(9).Copy w.Rows(12)', UR, 'w.Rows(15).Copy w.Rows(12)', UR)
TU("us_srt", 'w.Range("A6").Value = 1', 'w.Range("A5").Value = 2', 'w.Range("B5").NumberFormat = "General"', 'w.Range("A5:B6").Sort w.Range("A5"), 1', 'w.Range("A5:B6").ClearContents', UR)
TU("us_fill", 'w.Range("H9").Value = 1', 'w.Range("H9").NumberFormat = "General"', 'w.Range("H9:H12").FillDown', 'w.Range("H9:H12").ClearContents', UR)
TU("us_sc", 'w.Cells.NumberFormat = "0.0"', UR, 'w.Columns(8).NumberFormat = "0%"', UR, 'w.Columns(8).NumberFormat = "0.0"', UR, 'w.Columns(10).NumberFormat = "0.0"', UR)
TU("us_sr", 'w.Cells.NumberFormat = "0.0"', 'w.Rows(9).NumberFormat = "0%"', UR, 'w.Rows(12).NumberFormat = "0.0"', UR, 'w.Cells.NumberFormat = "0.0"', UR)
TU("us_lk", 'w.Cells.Locked = False', UR, 'w.Range("H9").NumberFormat = "General"', UR, 'w.Range("J11").Locked = True', UR, 'w.Range("J11").Locked = False', UR, 'w.Columns(12).Locked = True', UR)
TU("us_lk5", 'w.Columns(8).Locked = False', 'w.Cells.Locked = True', UR, 'w.Rows(9).Locked = False', 'w.Cells.Locked = True', UR)
TU("us_lk7", 'w.Range("H9").Locked = False', 'w.Cells.Locked = False', UR, 'w.Cells.Locked = True', UR, 'w.Cells.Locked = True', UR)
TU("us_tail", 'w.Columns("H:XFD").NumberFormat = "0.0"', UR, 'w.Columns("A:XFD").NumberFormat = "0.0"', UR)
TU("us_cc2", 'w.Rows(9).NumberFormat = "0.0"', 'w.Columns(8).NumberFormat = "0.0"', UR, 'w.Rows(9).NumberFormat = "General"', UR, 'w.Rows(9).Clear', UR, 'w.Columns(8).Clear', UR)
TU("us_cc3", 'w.Columns(8).NumberFormat = "0.0"', 'w.Rows(9).NumberFormat = "0.0"', UR, 'w.Columns(8).Clear', UR, 'w.Rows(9).Clear', UR)
TU("us_part", 'w.Range("H5:H1048576").NumberFormat = "General"', UR, 'w.Range("E9:XFD9").NumberFormat = "General"', UR)
TU("us_cl1", 'w.Cells.NumberFormat = "0.0"', 'w.Cells.Clear', UR, 'w.Range("B2").Value = 1', UR)
TU("us_cl2", 'w.Cells.NumberFormat = "0.0"', 'w.Cells.ClearContents', UR, 'w.Range("A1:C3").Clear', UR)
TU("us_cl10", 'w.Range("E6").NumberFormat = "0%"', 'w.Cells.NumberFormat = "0.0"', 'w.Cells.Clear', UR)
TU("us_t1", 'w.Columns("H:XFD").NumberFormat = "0.0"', 'w.Range("A1:C3").Clear', UR)
TU("us_t3", 'w.Columns("A:G").NumberFormat = "0.0"', 'w.Range("A1:C3").Clear', UR, 'w.Columns("H:XFD").NumberFormat = "0.0"', UR, 'w.Columns("B:C").NumberFormat = "0%"', UR)
TU("us_t4", 'w.Cells.NumberFormat = "0.0"', 'w.Rows(9).NumberFormat = "0%"', 'w.Range("H9").NumberFormat = "0.0"', UR, 'w.Rows(9).Insert', UR, 'w.Columns(8).Insert', UR)
TU("us_x2", 'w.Cells.NumberFormat = "0.0"', LC, 'w.Cells.Clear', LC, UR)
TU("us_z1", 'w.Cells.Locked = False', 'w.Rows(9).NumberFormat = "0%"', UR, 'S: w.Range("H9").Locked & w.Range("XFD9").Locked & w.Range("H9").NumberFormat', 'w.Range("H9").Value = 1', 'w.Range("H9").ClearContents', UR, 'w.Rows(9).Clear', UR)
TU("us_z2", 'w.Columns("H:XFD").NumberFormat = "0.0"', 'w.Rows(9).Locked = False', UR, 'S: w.Range("A9").NumberFormat & w.Range("H9").NumberFormat & w.Range("A9").Locked & w.Range("H9").Locked')
TU("us_d1", 'w.Cells.NumberFormat = "0.0"', 'w.Columns(2).Delete', UR, 'S: w.Range("XFD1").NumberFormat & w.Range("XFC1").NumberFormat', LC)
TU("us_d2", 'w.Cells.Locked = False', 'w.Columns("F:G").Delete', UR, 'S: w.Range("XFD1").Locked & w.Range("XFB1").Locked')
TU("us_p1", 'w.Cells.Locked = False', 'w.Range("H9").Copy w.Range("J11")', UR, 'w.Rows(9).Copy w.Rows(12)', UR, 'w.Range("H9").Cut w.Range("J11")', UR)
TU("us_p3", 'w.Cells.Locked = False', 'w.Columns(8).Copy w.Columns(10)', UR, 'w.Columns(8).Clear', UR, 'w.Columns(8).Copy w.Columns(12)', UR)
TU("us_p4", 'w.Range("H9").NumberFormat = "General"', 'w.Cells.Locked = False', 'w.Range("H9").Value = 5', 'w.Range("H9").ClearContents', UR, 'w.Range("H9").Clear', UR)
TU("us_cp", 'w.Columns(8).NumberFormat = "0.0"', 'w.Columns(8).Copy w.Columns(10)', UR, 'S: w.Range("J5").NumberFormat & w.Range("J5").Locked', 'w.Columns(5).Copy w.Columns(10)', UR, 'S: w.Range("J5").NumberFormat & w.Range("J5").Locked')
TU("us_cp2", 'w.Rows(9).NumberFormat = "0.0"', 'w.Columns(8).NumberFormat = "0%"', 'w.Columns(8).Copy w.Columns(10)', UR, 'S: w.Range("J9").NumberFormat & w.Range("J9").Locked & " " & w.Range("J5").NumberFormat & w.Range("J5").Locked & " " & w.Range("H9").NumberFormat & w.Range("H9").Locked', 'w.Columns(8).Copy w.Columns("L:M")', UR, 'S: w.Range("L9").NumberFormat & w.Range("L9").Locked & " " & w.Range("M5").NumberFormat & w.Range("M5").Locked')
TU("us_cp3", 'w.Columns(8).NumberFormat = "0%"', 'w.Range("H4").Value = 3', 'w.Columns("H:I").Copy w.Columns("I:J")', UR, 'S: w.Range("H4").NumberFormat & w.Range("H4").Locked & " " & w.Range("I4").NumberFormat & w.Range("I4").Locked & " " & w.Range("J4").NumberFormat & w.Range("J4").Locked')
TU("us_ct", 'w.Columns(8).NumberFormat = "0.0"', 'w.Range("H9").Value = 5', 'w.Range("H9").Cut w.Range("K12")', 'S: w.Range("H9").NumberFormat & w.Range("H9").Locked & " " & w.Range("K12").NumberFormat & w.Range("K12").Locked', UR)
TU("us_ct2", 'w.Cells.Locked = False', 'w.Range("H9").Value = 5', 'w.Range("H9").Cut w.Range("K12")', 'S: w.Range("H9").NumberFormat & w.Range("H9").Locked & " " & w.Range("K12").NumberFormat & w.Range("K12").Locked', UR)
TU("us_ct3", 'w.Rows(9).NumberFormat = "0.0"', 'w.Range("H9").Value = 5', 'w.Range("H9").Cut w.Range("K12")', 'S: w.Range("H9").NumberFormat & w.Range("H9").Locked & " " & w.Range("K12").NumberFormat & w.Range("K12").Locked', UR)
TU("us_ct4", 'w.Columns(8).NumberFormat = "0.0"', 'w.Range("H9").NumberFormat = "0%"', 'w.Range("H9").Cut w.Range("K12")', 'S: w.Range("H9").NumberFormat & w.Range("H9").Locked & " " & w.Range("K12").NumberFormat & w.Range("K12").Locked', UR)
TU("us_w0", 'w.Range("A1").Value = 1', 'w.Columns(4).ColumnWidth = 0', UR, LC, 'w.Columns(9).ColumnWidth = 0', UR, 'w.Columns(9).ColumnWidth = 12', UR, fill=False, module="TAppear")
TU("us_own", 'w.Range("A1").Value = 1', 'w.Columns(9).ColumnWidth = 20', UR, 'w.Columns(9).Hidden = True', UR, LC, 'w.Columns(9).Hidden = False', UR, fill=False, module="TAppear")
TU("us_wmin", 'w.Columns(4).ColumnWidth = 0', UR, 'w.Columns(2).Insert', UR, 'w.Columns(2).Delete', UR, 'w.Columns(4).ColumnWidth = 9', UR, fill=False, module="TAppear")
TU("us_wd", 'w.Columns("A:XFD").ColumnWidth = 12', 'w.Columns("D:XFD").Hidden = True', UR, LC, 'w.Columns("D:XFD").Hidden = False', UR, module="TAppear")
TU("us_wd2", 'w.Columns("H:XFD").ColumnWidth = 12', UR, 'w.Columns("J:XFD").Hidden = True', UR, LC, module="TAppear")
# Columns with a width of their own, unlike the last column's, are in use once hidden
TU("uw_fit", 'w.Columns(9).AutoFit', 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_fit2", 'w.Range("I2").Value = "a long text in here"', 'w.Columns(9).AutoFit', 'w.Range("I2").ClearContents', UR, 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_fit3", 'w.Columns(9).ColumnWidth = 12', 'w.Columns(9).AutoFit', 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_cw", 'w.Columns(2).Copy w.Columns(9)', UR, 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_wi", 'w.Columns(9).ColumnWidth = 12', 'w.Columns(9).Insert', 'w.Columns(9).Hidden = True', UR, 'w.Columns(10).Hidden = True', UR, module="TAppear")
TU("uw_wi2", 'w.Columns(9).ColumnWidth = 12', 'w.Columns(10).Insert', 'w.Columns(10).Hidden = True', UR, module="TAppear")
TU("uw_wd", 'w.Columns(9).ColumnWidth = 12', 'w.Columns(2).Delete', 'w.Columns(8).Hidden = True', UR, 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_c1", 'w.Columns(12).ColumnWidth = 12', 'w.Columns(12).Copy w.Columns(9)', UR, 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_c2", 'w.Columns(9).ColumnWidth = 12', 'w.Columns(12).Copy w.Columns(9)', 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_c3", 'w.Columns(12).ColumnWidth = 12', 'w.Columns(12).Cut w.Columns(9)', 'w.Columns(9).Hidden = True', UR, 'w.Columns(12).Hidden = True', UR, module="TAppear")
TU("uw_c4", 'w.Columns(12).ColumnWidth = 12', 'w.Range("L1:L5").Copy w.Range("I1")', 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_x2", 'w.Columns("A:XFD").ColumnWidth = 12', 'w.Columns(2).Insert', 'w.Columns("F:XFD").Hidden = True', UR, module="TAppear")
TU("uw_k1", 'w.Columns(9).ColumnWidth = 12', 'w.Columns(9).Clear', 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_k2", 'w.Columns(9).ColumnWidth = 12', 'w.Cells.Clear', 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_k3", 'w.Columns(9).Hidden = True', 'w.Columns(9).ColumnWidth = 12', UR, 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_k4", 'w.Range("I2").Value = "a long text in here"', 'w.Columns(9).Hidden = True', 'w.Columns(9).AutoFit', 'w.Range("I2").ClearContents', UR, 'w.Columns(9).Hidden = True', UR, module="TAppear")
TU("uw_y2", 'w.Columns("A:XFD").ColumnWidth = 12', 'w.Columns("F:XFD").Hidden = True', UR, module="TAppear")
TU("uw_y3", 'w.Columns("A:XFD").ColumnWidth = 12', 'w.Columns("E:E").Hidden = True', UR, 'w.Columns("G:G").Hidden = True', UR, 'w.Columns("I:XFD").Hidden = True', UR, module="TAppear")
TU("uw_y4", 'w.Columns("H:XFD").ColumnWidth = 12', 'w.Columns("J:XFD").Hidden = True', UR, 'w.Columns("E:E").Hidden = True', UR, 'w.Columns("H:H").Hidden = True', UR, module="TAppear")
TU("uw_y5", 'w.Columns("A:XFD").ColumnWidth = 12', 'w.Columns("E:E").Hidden = True', 'w.Columns(5).ColumnWidth = 14', UR, 'w.Columns("E:E").Hidden = True', UR, module="TAppear")
TU("uw_y7", 'w.Columns("H:XFD").Hidden = True', UR, 'w.Columns(7).ColumnWidth = 12', UR, 'w.Columns("G:G").Hidden = True', UR, module="TAppear")
TU("uw_y8", 'w.Columns(7).ColumnWidth = 12', 'w.Columns("H:XFD").Hidden = True', UR, 'w.Columns("H:XFD").Hidden = False', UR, module="TAppear")
TU("uw_y10", 'w.Columns("A:XFC").ColumnWidth = 12', 'w.Columns("I:I").Hidden = True', UR, 'w.Columns("K:XFD").Hidden = True', UR, module="TAppear")
TU("uw_y11", 'w.Columns("A:XFD").ColumnWidth = 12', 'w.Columns("H:XFD").Hidden = True', UR, 'w.Columns("H:XFD").Hidden = False', 'w.Columns("I:I").Hidden = True', UR, module="TAppear")
TU("uw_y12", 'w.Columns("H:XFD").ColumnWidth = 12', 'w.Columns("I:I").Hidden = True', UR, 'w.Columns("L:M").Hidden = True', UR, module="TAppear")
# Names that are formulas, and constants kept as names: worked out where they are used, as array formulas are
NAMES += [(f"nf{k}", v, False) for k, v in dict(Block="OFFSET(NamF!$A$1,0,0,NamF!$B$1,1)", Upto="NamF!$A$1:INDEX(NamF!$A$1:$A$5,NamF!$B$1)", Rate="0.2", Neg="-1.5", Word='"b"', Numeral='"5"', Yes="TRUE", List="{1,2,3}",
   Total="SUM(NamF!$A$1:$A$3)", Twice="NamF!$A$1:$A$5*2", Again="nfBlock", One="OFFSET(NamF!$A$1,1,0)", Plus="nfRate+1", Cells="NamF!$A$1:$A$5", Err="1/0").items()]
def named(name, *formulas, prop="Formula", at="E"):
    T("TNamed", name, ws_("NamF"), 'ws.Range("E1:P20").Clear', "ws.Range(\"B1\").Value = 3", *[x for k, f in enumerate(formulas, 2) for x in (f'ws.Range("{at}{k}").{prop} = {q(f)}', f'S: ws.Range("{at}{k}").Text')])
named("nm_sum", "=SUM(nfBlock)", "=SUM(nfUpto)", "=SUM(nfTwice)", "=SUM(nfAgain)", "=SUM(nfList)", "=nfTotal", "=nfTotal+nfRate", "=nfPlus", "=nfNeg*2", "=SUM(nfBlock,nfRate)", "=AVERAGE(nfBlock)", "=COUNT(nfUpto)", "=MAX(nfTwice)", "=nfErr", "=IFERROR(nfErr,7)")
named("nm_one", "=nfBlock", "=nfBlock", "=nfBlock", "=nfTwice", "=nfList", "=nfOne", "=nfOne+1", "=nfBlock+1", "=nfUpto*2", "=nfWord", "=nfYes", "=nfNumeral", "=nfNumeral+1", "=nfWord&nfRate", "=nfUpto&\"x\"")
named("nm_text", "=SUM(nfNumeral)", "=SUM(nfYes)", "=COUNT(nfNumeral)", "=COUNT(nfYes)", "=COUNTA(nfWord)", "=AND(nfYes)", "=MAX(nfNumeral,1)", "=SUM(nfRate,1)", "=IF(nfYes,1,2)", "=LEN(nfWord)", "=ISNUMBER(nfRate)", "=ISTEXT(nfWord)", "=TYPE(nfList)", "=TYPE(nfBlock)", "=SUM(nfWord)")
named("nm_look", "=INDEX(nfBlock,2)", "=MATCH(20,nfBlock,0)", "=VLOOKUP(20,nfBlock,1,FALSE)", "=SUMIF(nfBlock,\">10\")", "=COUNTIF(nfUpto,\">10\")", "=SUMIF(nfBlock,\">10\",NamF!D1:D5)", "=INDEX(nfList,2)", "=INDEX(nfTwice,3)", "=MATCH(40,nfTwice,0)", "=LOOKUP(25,nfBlock)", "=SUMPRODUCT(nfBlock,nfUpto)", "=SUMPRODUCT(nfTwice*nfRate)", "=INDEX(nfRate,1)", "=SMALL(nfTwice,2)", "=COUNTIF(nfTwice,\">10\")")
named("nm_cells", "=ROWS(nfBlock)", "=COLUMNS(nfBlock)", "=ROWS(nfTwice)", "=ROWS(nfList)", "=COLUMNS(nfList)", "=ROW(nfOne)", "=ROW(nfRate)", "=ISREF(nfBlock)", "=ISREF(nfRate)", "=ISREF(nfTwice)", "=SUM(OFFSET(nfBlock,1,0))", "=SUM(nfBlock:NamF!A5)", "=SUM(INDIRECT(\"nfBlock\"))", "=INDIRECT(\"nfRate\")", "=SUM(INDIRECT(\"nfCells\"))")
named("nm_spill", "=nfRate", "=nfOne", "=SUM(nfBlock*nfUpto)", "=SUM((nfBlock>10)*1)", "=MAX(nfBlock)", "=TEXTJOIN(\"-\",TRUE,nfBlock)", "=SUM(FILTER(nfBlock,nfBlock>10))", "=XLOOKUP(20,nfBlock,nfUpto)", "=TEXTJOIN(\"-\",TRUE,nfTwice)", "=LET(nfRate,3,nfRate+1)", "=SUM(nfList*nfRate)", prop="Formula2")
T("TNamed", "nm_change", ws_("NamF"), 'ws.Range("E1:P20").Clear', 'ws.Range("B1").Value = 3', 'ws.Range("E2").Formula = "=SUM(nfBlock)"', 'ws.Range("E3").Formula = "=nfTotal"', 'ws.Range("E4").Formula2 = "=nfBlock"', blk("E2:E8"), 'ws.Range("B1").Value = 2', blk("E2:E8"),
  'ws.Range("A1").Value = 11', blk("E2:E8"), 'ws.Range("B1").Value = 4', blk("E2:E8"), 'ws.Range("A1").Value = 10', 'ws.Range("B1").Value = 3', 'S: ws.Range("E2").Formula & ws.Range("E4").Formula2')
T("TNamed", "nm_vba", ws_("NamF"), 'ws.Range("B1").Value = 3', 'S: ws.Range("nfBlock").Address', 'S: ws.Range("nfUpto").Address', 'E: s = ws.Range("nfRate").Address', 'E: s = ws.Range("nfTwice").Address', 'S: ThisWorkbook.Names("nfBlock").RefersToRange.Address', 'E: s = ThisWorkbook.Names("nfRate").RefersToRange.Address',
  'V: ws.Evaluate("nfRate")', 'V: ws.Evaluate("nfTotal")', 'S: ws.Evaluate("nfOne").Address', 'V: ws.Evaluate("SUM(nfBlock)")', 'V: ws.Evaluate("nfRate*2")', 'S: UBound(ws.Evaluate("nfTwice"), 1)', 'S: ws.Range("nfAgain").Address', 'S: ThisWorkbook.Names("nfBlock").RefersTo', 'S: ThisWorkbook.Names("nfRate").RefersTo')
T("TNamed", "nm_shift", ws_("NamG"), 'ws.Range("A1").Value = 1', 'ws.Range("A2").Value = 2', 'ws.Range("A3").Value = 4', 'ws.Range("A4").Value = 8', 'ws.Range("B1").Value = 3', 'ws.Range("E9").Formula = "=SUM(ngBlock)"', 'ws.Range("E10").Formula = "=ngAll"', blk("E9:E10"), "ws.Rows(2).Delete",
  blk("E8:E9"), 'S: ThisWorkbook.Names("ngBlock").RefersTo & ThisWorkbook.Names("ngAll").RefersTo', "ws.Rows(1).Insert", blk("E9:E10"), 'S: ThisWorkbook.Names("ngBlock").RefersTo & ThisWorkbook.Names("ngAll").RefersTo', "ws.Rows(2).Delete", 'S: ws.Range("E8").Text & ws.Range("E9").Text')
NAMES += [("ngBlock", "OFFSET(NamG!$A$1,0,0,NamG!$B$1,1)", False), ("ngAll", "SUM(NamG!$A$1:$A$4)", False)]
SHEETS += [("NamF", [8] * 4, [[10, 3, "a", 1]] + [[10 * k, None, "abcde"[k - 1], k] for k in range(2, 6)]), ("NamG", [8], [])]
# An error written in a formula, as a deleted reference leaves one: the operator reads its left side first
BROKEN = ["=A1*#REF!", "=#REF!*A1", "=A1*A2", "=A2*A1", "=A1+#N/A", "=-A1+#REF!", "=A1&#REF!", "=A1>#REF!", '="a"*NA()', "=A1/0+A2", "=A1^#REF!", "=#REF!-A1", "=(A1*1)+A2"]
TR("TShift2", "sh_broken", 'w.Range("A1").Value = "a"', 'w.Range("A2").Formula = "=NA()"', *[x for k, f in enumerate(BROKEN, 1) for x in (f'w.Range("H{k}").Formula = {q(f)}', f'S: w.Range("H{k}").Text')], fill=())
# Lists in formulas that are not dynamic arrays (.Formula), beside the same as one (.Formula2): a name that stands for a
# list, lists worked out on the way, and what still reads one value inside SUMPRODUCT, on the list's rows and below them
NAMES += [("nlRow", "{1,2,3}", False), ("nlCol", "{1;2;3}", False), ("nlMix", '{"a",22}', False), ("nlExp", "{1,2,3}*2", False), ("nlTwice", "Arr1!$A$1:$A$3*2", False)]
LISTS = [
    '=SUM(nlRow*2)', '=SUM({1,2,3}*2)', '=nlRow*2', '=SUM(LARGE(A1:C1,nlRow))',
    '=SUM(IF(nlRow>1,1,0))', '=MAX(nlRow+1)', '=SUMPRODUCT(nlRow*2)', '=COUNT(nlRow*1)',
    '=SUM(nlTwice*1)', '=INDEX(nlRow*2,2)', '=SUM(ABS(nlRow))', '=SUM(-nlRow)',
    '=AND(nlRow>1)', '=SUM(ABS({1,-2}))', '=SUM(nlRow)', '=SUM(nlTwice)',
    '=MAX(nlRow)', '=SUM(ROUND(nlRow,0))', '=SUM(nlRow*{1,2,3})', '=SUM(nlCol*A1:A3)',
    '=SUMPRODUCT(nlCol*A1:A3)', '=SUM(nlRow*A1:C1)', '=SUM((nlRow)*1)', '=SUM(nlRow^2)',
    '=SUM(LEN(nlMix))', '=SUM(IF(1,nlRow))', '=SUM(IF({1,0,1},nlRow))', '=ABS(nlRow)',
    '=SUM(CHOOSE(nlRow,5,6,7))', '=SUM(CHOOSE({1,2,3},5,6,7))', '=SUM(INDEX(nlRow,2),1)', '=MATCH(2,nlRow*1,0)',
    '=SUM(COUNTIF(A1:C3,nlRow))', '=SUM(COUNTIF(A1:C3,{1,2}))', '=SUM(MOD(nlRow,2))', '=SUM(nlExp)',
    '=SUM(nlExp*1)', '=ROWS(nlCol*1)', '=COLUMNS(nlRow*1)', '=SUM(LEFT(nlMix,1)*1)',
    '=SUM(IFERROR(nlRow,0))', '=SUM(VLOOKUP(nlRow,A1:B3,2,0))', '=SUM(SUMIF(A1:A3,nlRow))', '=SUM(nlRow>1)',
    '=ROWS(A1:A3*1)', '=COLUMNS(A1:C1*1)', '=ROWS(ABS(nlCol))', '=ROWS(ABS(A1:A3))',
    '=SUM(N({1,2,3}))', '=SUM(N(A1:C1))', '=SUM(N(nlRow*1))', '=MATCH(2,{1,2,3}*1,0)',
    '=MATCH(2,A1:C1*1,0)', '=MATCH(2,ABS(nlRow),0)', '=MATCH(2,nlRow,0)', '=INDEX(ABS(nlRow),2)',
    '=INDEX(ABS(A1:C1),2)', '=SUM(ROWS(nlCol)*nlRow)', '=LOOKUP(2,nlRow*1)', '=LOOKUP(2,1/(nlRow=2),nlRow)',
    '=SUMPRODUCT((nlCol>1)*1)', '=SUMPRODUCT(IF(nlCol>1,1,0))', '=SUMPRODUCT(ABS(nlCol))', '=HLOOKUP(2,nlRow*1,1,0)',
    '=XLOOKUP(2,nlRow*1,nlRow)', '=XMATCH(2,nlRow*1)', '=TEXTJOIN("-",TRUE,nlRow*1)', '=LARGE(nlRow*1,1)',
    '=RANK(2,A1:C1)', '=PERCENTILE(nlRow*1,1)', '=AND(nlRow*1)', '=OR(nlRow>1)',
    '=PRODUCT(nlRow*1)', '=MEDIAN(nlRow*1)', '=COUNTA(nlRow*1)', '=AVERAGE(nlRow*1)',
    '=STDEV(nlRow*1)', '=SUM(MATCH(nlRow,nlRow*1,0))',
]
CHOSEN = [
    '=SUMPRODUCT(IF(A1:A3>1,1,0))', '=SUMPRODUCT(IF(A1:A3>1,B1:B3,0))', '=SUMPRODUCT((IF(A1:A3>1,1,0)=1)*1)', '=INDEX(IF(A1:A3>1,1,0),3)',
    '=SUMPRODUCT(IFERROR(A1:A3/0,1))', '=SUMPRODUCT(CHOOSE(A1:A3,5,6,7))', '=LOOKUP(2,IF(A1:A3>1,A1:A3))', '=MATCH(TRUE,INDEX(A1:A3>1,0),0)',
    '=SUMPRODUCT(IFNA(A1:A3,1))', '=SUMPRODUCT(ABS(IF(A1:A3>1,2,0)))', '=SUMPRODUCT(IF({1,0,1},A1:C1))', '=SUMPRODUCT(SUMIF(A1:A3,A1:A3))',
    '=SUMPRODUCT(IF(1,A1:A3))', '=SUMPRODUCT(IF(A1,A1:A3,B1:B3))', '=SUMPRODUCT(SWITCH(A1:A3,1,5,2,6,7))', '=SUMPRODUCT(IFS(A1:A3>1,1,TRUE,0))',
    '=SUMPRODUCT(AND(A1:A3>1)*1)', '=SUMPRODUCT(IF(A1:A3=2,1,0)*B1:B3)', '=SUMPRODUCT(IF(A1:A3>1,1,0),B1:B3)', '=SUMPRODUCT(IF(ISNUMBER(A1:A3),1,0))',
    '=SUMPRODUCT(IF(A1:A3>B1:B3,1,2))', '=SUMPRODUCT(IFERROR(A1:A3,0)*B1:B3)', '=SUMPRODUCT(IF(A2>1,1,0)*A1:A3)', '=ROWS(IF(A1:A3>1,1,0))',
    '=XLOOKUP(2,IF(A1:A3>1,A1:A3),B1:B3)', '=SUMPRODUCT(LEN(IF(A1:A3>1,A1:A3,33)))', '=SUMPRODUCT(SUM(A1:A3*1))', '=SUMPRODUCT(MAX((A1:A3>1)*B1:B3))',
    '=SUMPRODUCT(CHOOSE({1,2},A1:A3,B1:B3))', '=SUMPRODUCT(INDEX(A1:A3*2,0))', '=SUM(INDEX(IF(A1:A3>1,B1:B3),0))', '=SUM(INDEX(IF(A1:A3>1,B1:B3,0)*1,0))',
    '=SUMPRODUCT(MATCH(A1:A3,A1:A3,0))', '=SUMPRODUCT(VLOOKUP(A1:A3,A1:C3,2,0))', '=SUMPRODUCT(ROUND(IF(A1:A3>1,1,0),0))', '=SUMPRODUCT(IF(IF(A1:A3>1,1,0)=1,1,0))',
    '=SUMPRODUCT(MOD(A1:A3,2)*IF(A1:A3>1,1,5))', '=SUMPRODUCT(N(A1:A3>1))', '=SUMPRODUCT(N(IF(A1:A3>1,1,0)))', '=SUMPRODUCT(COUNTIF(A1:C3,IF(A1:A3>1,2,1)))',
    '=LOOKUP(2,1/(IF(A1:A3=2,1,0)=1),B1:B3)', '=SUMPRODUCT(IFERROR(1/(A1:A3-2),0))', '=SUMPRODUCT(LARGE(IF(A1:A3>1,A1:A3,0),1))', '=SUMPRODUCT(AVERAGE(IF(A1:A3>1,A1:A3)))',
    '=AND(INDEX(A1:A3>0,0))',
]
INSIDE = [
    '=SUMPRODUCT(LEFT("abc",A1:A3))', '=SUMPRODUCT(RIGHT("abc",A1:A3))', '=SUMPRODUCT(MID("abcd",A1:A3,1))', '=SUMPRODUCT(LEN(A1:A3))',
    '=SUMPRODUCT(TRIM(A1:A3)*1)', '=SUMPRODUCT(SUBSTITUTE(A1:A3,1,5)*1)', '=SUMPRODUCT(REPLACE("1234",A1:A3,1,"")*1)', '=SUMPRODUCT(FIND(A1:A3,"0123"))',
    '=SUMPRODUCT(SEARCH(A1:A3,"0123"))', '=SUMPRODUCT(TEXT(A1:A3,"0")*1)', '=SUMPRODUCT(VALUE(A1:A3))', '=SUMPRODUCT(UPPER(A1:A3)*1)',
    '=SUMPRODUCT(LOWER(A1:A3)*1)', '=SUMPRODUCT(PROPER(A1:A3)*1)', '=SUMPRODUCT(CODE(A1:A3))', '=SUMPRODUCT(LEN(CHAR(A1:A3+64)))',
    '=SUMPRODUCT(EXACT(A1:A3,2)*1)', '=SUMPRODUCT(LEN(REPT("a",A1:A3)))', '=SUMPRODUCT(CONCATENATE(A1:A3,1)*1)', '=SUMPRODUCT(YEAR(A1:A3*400))',
    '=SUMPRODUCT(MONTH(A1:A3*40))', '=SUMPRODUCT(DAY(A1:A3))', '=SUMPRODUCT(DATE(2020,A1:A3,1))', '=SUMPRODUCT(TIME(A1:A3,0,0)*24)',
    '=SUMPRODUCT(WEEKDAY(A1:A3))', '=SUMPRODUCT(HOUR(A1:A3/24))', '=SUMPRODUCT(MINUTE(A1:A3/99))', '=SUMPRODUCT(DAYS(A1:A3,1))',
    '=SUMPRODUCT(ROUND(A1:A3/3,1))', '=SUMPRODUCT(ROUNDUP(A1:A3/3,1))', '=SUMPRODUCT(INT(A1:A3/2))', '=SUMPRODUCT(MOD(A1:A3,2))',
    '=SUMPRODUCT(POWER(A1:A3,2))', '=SUMPRODUCT(CEILING(A1:A3,2))', '=SUMPRODUCT(FLOOR(A1:A3+2,2))', '=SUMPRODUCT(SIGN(A1:A3))',
    '=SUMPRODUCT(TRUNC(A1:A3/2))', '=SUMPRODUCT(ABS(A1:A3))', '=SUMPRODUCT(SLN(A1:A3,0,1))', '=SUMPRODUCT(HLOOKUP(A1:A3,A1:C3,2,0))',
    '=SUMPRODUCT(VLOOKUP(2,A1:C3,A1:A3,0))', '=SUMPRODUCT(LOOKUP(A1:A3,A1:A3,B1:B3))', '=SUMPRODUCT(XLOOKUP(A1:A3,A1:A3,B1:B3))', '=SUMPRODUCT(MATCH(A1:A3,A1:A3,0))',
    '=SUMPRODUCT(XMATCH(A1:A3,A1:A3))', '=SUMPRODUCT(INDEX(A1:A3,A1:A3))', '=SUMPRODUCT(LARGE(A1:C3,A1:A3))', '=SUMPRODUCT(SMALL(A1:C3,A1:A3))',
    '=SUMPRODUCT(PERCENTILE(A1:C3,A1:A3/4))', '=SUMPRODUCT(RANK(A1:A3,A1:C3))', '=SUMPRODUCT(COUNTIF(A1:C3,A1:A3))', '=SUMPRODUCT(COUNTIFS(A1:C3,A1:A3))',
    '=SUMPRODUCT(SUMIFS(A1:A3,B1:B3,A1:A3))', '=SUMPRODUCT(AVERAGEIF(A1:C3,A1:A3))', '=SUMPRODUCT(SUMIF(A1:C3,A1:A3))', '=SUMPRODUCT(NOT(A1:A3>1)*1)',
    '=SUMPRODUCT(ISERROR(A1:A3)*1)', '=SUMPRODUCT(ISNUMBER(A1:A3)*1)', '=SUMPRODUCT(ISTEXT(A1:A3)*1)', '=SUMPRODUCT(ISBLANK(A1:A3)*1)',
    '=SUMPRODUCT(ISODD(A1:A3)*1)', '=SUMPRODUCT(TYPE(A1:A3))', '=SUMPRODUCT(ERROR.TYPE(A1:A3/0))', '=SUMPRODUCT(ROW(A1:A3))',
    '=SUMPRODUCT(SUBTOTAL(A1:A3,A1:A3))', '=SUMPRODUCT(SUMPRODUCT(A1:A3*1))', '=SUMPRODUCT(SUM(IF(1,A1:A3)))', '=SUMPRODUCT(EDATE(A1:A3,1))',
    '=SUMPRODUCT(WEEKNUM(A1:A3))', '=SUMPRODUCT(QUOTIENT(A1:A3,2))', '=SUMPRODUCT(ISEVEN(A1:A3)*1)', '=SUMPRODUCT(HLOOKUP(2,A1:C3,A1:A3,0))',
    '=SUMPRODUCT(LEN(TEXTJOIN("",TRUE,A1:A3)))',
]
VIEWED = [
    '=SUM({1,2,3}*2)', '=SUMPRODUCT(nlRow*2)', '=INDEX(nlRow*2,2)', '=SUM(ABS({1,-2}))',
    '=SUMPRODUCT(nlCol*A1:A3)', '=SUM(IF(1,nlRow))', '=SUM(IF({1,0,1},nlRow))', '=SUM(CHOOSE({1,2,3},5,6,7))',
    '=SUM(INDEX(nlRow,2),1)', '=SUM(COUNTIF(A1:C3,{1,2}))', '=ROWS(nlCol*1)', '=COLUMNS(nlRow*1)',
    '=ROWS(A1:A3*1)', '=COLUMNS(A1:C1*1)', '=ROWS(ABS(nlCol))', '=ROWS(ABS(A1:A3))',
    '=SUM(N({1,2,3}))', '=SUM(N(A1:C1))', '=MATCH(2,{1,2,3}*1,0)', '=MATCH(2,A1:C1*1,0)',
    '=MATCH(2,nlRow,0)', '=INDEX(ABS(nlRow),2)', '=INDEX(ABS(A1:C1),2)', '=LOOKUP(2,nlRow*1)',
    '=LOOKUP(2,1/(nlRow=2),nlRow)', '=SUMPRODUCT((nlCol>1)*1)', '=SUMPRODUCT(ABS(nlCol))', '=XMATCH(2,nlRow*1)',
    '=RANK(2,A1:C1)', '=SUMPRODUCT(IF(A1:A3>1,1,0))', '=SUMPRODUCT(IF(A1:A3>1,B1:B3,0))', '=SUMPRODUCT((IF(A1:A3>1,1,0)=1)*1)',
    '=SUMPRODUCT(IFERROR(A1:A3/0,1))', '=SUMPRODUCT(CHOOSE(A1:A3,5,6,7))', '=LOOKUP(2,IF(A1:A3>1,A1:A3))', '=MATCH(TRUE,INDEX(A1:A3>1,0),0)',
    '=SUMPRODUCT(IFNA(A1:A3,1))', '=SUMPRODUCT(ABS(IF(A1:A3>1,2,0)))', '=SUMPRODUCT(IF({1,0,1},A1:C1))', '=SUMPRODUCT(SUMIF(A1:A3,A1:A3))',
    '=SUMPRODUCT(IF(1,A1:A3))', '=SUMPRODUCT(IF(A1,A1:A3,B1:B3))', '=SUMPRODUCT(SWITCH(A1:A3,1,5,2,6,7))', '=SUMPRODUCT(IFS(A1:A3>1,1,TRUE,0))',
    '=SUMPRODUCT(AND(A1:A3>1)*1)', '=SUMPRODUCT(IF(A1:A3=2,1,0)*B1:B3)', '=SUMPRODUCT(IF(A1:A3>1,1,0),B1:B3)', '=SUMPRODUCT(IF(ISNUMBER(A1:A3),1,0))',
    '=SUMPRODUCT(IF(A1:A3>B1:B3,1,2))', '=SUMPRODUCT(IFERROR(A1:A3,0)*B1:B3)', '=SUMPRODUCT(IF(A2>1,1,0)*A1:A3)', '=ROWS(IF(A1:A3>1,1,0))',
    '=SUMPRODUCT(LEN(IF(A1:A3>1,A1:A3,33)))', '=SUMPRODUCT(SUM(A1:A3*1))', '=SUMPRODUCT(MAX((A1:A3>1)*B1:B3))', '=SUMPRODUCT(CHOOSE({1,2},A1:A3,B1:B3))',
    '=SUMPRODUCT(INDEX(A1:A3*2,0))', '=SUM(INDEX(IF(A1:A3>1,B1:B3),0))', '=SUM(INDEX(IF(A1:A3>1,B1:B3,0)*1,0))', '=SUMPRODUCT(MATCH(A1:A3,A1:A3,0))',
    '=SUMPRODUCT(VLOOKUP(A1:A3,A1:C3,2,0))', '=SUMPRODUCT(ROUND(IF(A1:A3>1,1,0),0))', '=SUMPRODUCT(IF(IF(A1:A3>1,1,0)=1,1,0))', '=SUMPRODUCT(MOD(A1:A3,2)*IF(A1:A3>1,1,5))',
    '=SUMPRODUCT(N(A1:A3>1))', '=SUMPRODUCT(N(IF(A1:A3>1,1,0)))', '=SUMPRODUCT(COUNTIF(A1:C3,IF(A1:A3>1,2,1)))', '=LOOKUP(2,1/(IF(A1:A3=2,1,0)=1),B1:B3)',
    '=SUMPRODUCT(IFERROR(1/(A1:A3-2),0))', '=SUMPRODUCT(LARGE(IF(A1:A3>1,A1:A3,0),1))', '=SUMPRODUCT(AVERAGE(IF(A1:A3>1,A1:A3)))', '=SUMPRODUCT(VLOOKUP(2,A1:C3,A1:A3,0))',
]
def TL(prefix, formulas, low=0, view=False):
    for n in range(0, len(formulas), 15):
        SHEETS.append((f"Arr{sum(s[0].startswith('Arr') for s in SHEETS) + 1}", [12] * 8, [[1, 2, 3], [2, 3, 4], [3, 4, 5]]))
        T("TLists", f"{prefix}{n // 15 + 1}", "Dim w As Object", f"Set w = {W(SHEETS[-1][0])}", *[x for k, f in enumerate(formulas[n : n + 15], 1 + low) for x in (
          (f'w.Range("E{k}").Formula = {q(f)}', f'S: w.Range("E{k}").Formula2') if view else (f'w.Range("E{k}").Formula = {q(f)}', f'w.Range("G{k}").Formula2 = {q(f)}', f'S: w.Range("E{k}").Text & " " & w.Range("G{k}").Text'))])
TL("li_name", LISTS)
TL("li_one", CHOSEN)
TL("li_below", CHOSEN, low=20)
TL("li_in", INSIDE, low=20)
TL("li_view", VIEWED, view=True)
SHEETS += [("ShiftA", [8], []), ("ShiftB", [8], []), ("ShiftN", [8], [])] + [(name, [8], []) for name in OWNED]

# ------------------------------------------------------------------------------- sheets put in, moved and taken out
HELPERS += '''
Public Function Near(ByVal first As String, ByVal last As String) As String
    Dim i As Long, s As String, x As Object
    For i = ThisWorkbook.Sheets(first).Index - 3 To ThisWorkbook.Sheets(last).Index + 3
        Set x = ThisWorkbook.Sheets(i)
        If x.Name Like "Sheet#*" Then
            s = s & "+"
        ElseIf x.Name Like "Sh[A-C]" Or x.Name Like "zz*" Then
            s = s & x.Name
        Else
            s = s & "."
        End If
        If x Is ActiveSheet Then s = s & "*"
        If x.Visible <> -1 Then s = s & "(" & CStr(x.Visible) & ")"
        s = s & " "
    Next i
    Near = Trim(s)
End Function

Public Function Picked() As String
    Dim x As Object, s As String
    For Each x In ActiveWindow.SelectedSheets
        If x.Name Like "Sheet#*" Then
            s = s & "+ "
        Else
            s = s & x.Name & " "
        End If
    Next x
    Picked = Trim(s)
End Function

Public Sub Tidy()
    Dim i As Long, was As String
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Out").Select
    For i = ThisWorkbook.Sheets.Count To 1 Step -1
        was = ThisWorkbook.Sheets(i).Name
        If was Like "Sheet#*" Or was Like "zz*" Then ThisWorkbook.Sheets(i).Delete
    Next i
End Sub

Public Function Got(ByVal c As Object, ByVal f As String) As String
    On Error GoTo bad
    c.Formula = f
    Got = c.Formula & " -> " & c.Text
    Exit Function
bad:
    Got = "ERR " & Err.Number
End Function
'''
def TS(module, name, *lines):
    """A test with sheets of its own to work on, ShA, ShB and ShC, that takes out again what it put in."""
    T(module, name, "Dim a As Object, b As Object, c As Object, n As Object, m As Object, r As Object, i As Long, k As Long, s As String", "Application.DisplayAlerts = False", 'Set a = Sheets("ShA")', 'Set b = Sheets("ShB")', 'Set c = Sheets("ShC")', "b.Select", *lines, "Tidy")
NEAR, PICKED = 'S: Near("ShA", "ShC")', "S: Picked()"
TS("TShAdd", "sa_new", "Set n = Sheets.Add", "S: TypeName(n)", 'S: "<" & n.CodeName & ">"', NEAR, PICKED, "S: ActiveCell.Address & Selection.Address", "S: n.UsedRange.Address", "N: b.Index - n.Index", "N: n.Visible", "S: n Is ActiveSheet", "N: n.Type", "S: TypeName(n.Parent)", 'S: n.Range("A1").NumberFormat & n.Range("A1").Locked & n.ProtectContents', 'S: n.Range("B2").Value & "|"')
TS("TShAdd", "sa_where", "Set n = Sheets.Add(After:=c)", NEAR, "Set n = Sheets.Add(Before:=a)", NEAR, "Set n = Worksheets.Add(b)", NEAR, "Set n = Worksheets.Add(, b)", NEAR, "Set n = Sheets.Add(After:=Sheets(Sheets.Count))", "N: Sheets.Count - n.Index", "Set n = Sheets.Add(Sheets(1))", "N: n.Index")
TS("TShAdd", "sa_count", "Set n = Sheets.Add(After:=a, Count:=2)", NEAR, PICKED, "N: n.Index - a.Index", "Tidy", "b.Select", "Set n = Sheets.Add(Before:=b, Count:=3)", NEAR, PICKED, "N: n.Index - a.Index", "Tidy", 'E: Sheets.Add Before:=b, Count:="2"', NEAR, "Tidy", "E: Sheets.Add Before:=b, Count:=1.5", NEAR)
TS("TShAdd", "sa_args", "E: Sheets.Add Before:=b, After:=a", 'E: Sheets.Add Before:="ShB"', "E: Sheets.Add Before:=1", "E: Sheets.Add Before:=b, Count:=0", "E: Sheets.Add Before:=b, Count:=-1", "E: Sheets.Add Before:=b, Type:=99", "E: Sheets.Add Before:=Nothing", "E: Sheets.Add After:=Nothing", NEAR, "E: Sheets.Add b, , , xlWorksheet", NEAR, "E: Sheets.Add Before:=b, Type:=-4167", NEAR)
TS("TShAdd", "sa_group", 'Sheets(Array("ShA", "ShB")).Select', "Set n = Sheets.Add", NEAR, PICKED, "N: a.Index - n.Index", "Tidy", 'Sheets(Array("ShA", "ShB")).Select', "Set n = Sheets.Add(After:=c)", NEAR, PICKED, "N: n.Index - c.Index", "Tidy", 'Sheets(Array("ShA", "ShB")).Select', "Set n = Sheets.Add(Count:=1)", NEAR, PICKED, "Tidy", 'Sheets(Array("ShB", "ShC")).Select', "c.Activate", "Set n = Sheets.Add", NEAR)
TS("TShAdd", "sa_hidden", "b.Visible = False", "Set n = Sheets.Add(After:=b)", NEAR, "a.Select", "Set n = Sheets.Add(Before:=b)", NEAR, "b.Visible = True", "b.Select", 'b.Range("C4").Select', "Set n = Sheets.Add", 'n.Range("B2").Select', "b.Select", "S: ActiveCell.Address", "n.Select", "S: ActiveCell.Address", "n.Visible = False", NEAR)
TS("TShAdd", "sa_name", "Set n = Sheets.Add", 'n.Name = "zzOne"', "S: ActiveSheet.Name", "Set m = Sheets.Add", 'E: m.Name = "ZZONE"', 'm.Name = "zzTwo"', 'E: m.Name = "zzTwo"', 'S: Sheets("zztwo").Name', 'n.Range("A1").Value = 5', 'm.Range("A1").Formula = "=zzOne!A1*2"', 'N: m.Range("A1").Value', 'Range("B2").Value = 7', 'S: m.Range("B2").Value', "S: Worksheets.Count - Sheets.Count", 'n.Name = "zz new"', 'S: m.Range("A1").Formula & Sheets("zz new").Range("A1").Value')
TS("TShAdd", "sa_locked", "ThisWorkbook.Protect Structure:=True", "E: Set n = Sheets.Add", "E: c.Delete", "E: c.Move Before:=a", NEAR, "ThisWorkbook.Unprotect", "E: Set n = Sheets.Add", "S: n Is ActiveSheet", NEAR)
TS("TShAdd", "sa_copying", 'a.Range("A1").Value = 1', 'a.Range("A1").Copy', "N: Application.CutCopyMode", "Set m = Sheets.Add", "N: Application.CutCopyMode", 'm.Name = "zzM"', "E: ActiveSheet.Paste", 'S: m.Range("A1").Value', "N: Application.CutCopyMode", "c.Move Before:=b", "N: Application.CutCopyMode", 'a.Range("A1").Copy', "m.Delete", "N: Application.CutCopyMode", "c.Move After:=b", 'a.Range("A1").ClearContents')
TS("TShMove", "sm_move", "c.Move Before:=a", NEAR, PICKED, "c.Move After:=b", NEAR, "a.Move After:=c", NEAR, "a.Move b", NEAR, "E: a.Move Before:=a", "E: a.Move After:=a", "E: a.Move Before:=b, After:=c", 'E: a.Move Before:="ShB"', "E: a.Move Before:=2", NEAR, "S: ActiveSheet.Name")
TS("TShMove", "sm_ends", "b.Move Before:=Sheets(1)", "N: b.Index", "b.Move After:=Sheets(Sheets.Count)", "N: Sheets.Count - b.Index", "b.Move After:=a", NEAR, "b.Visible = False", "E: b.Move Before:=a", 'S: Near("ShA", "ShC")', "b.Visible = True", "E: b.Move After:=a", NEAR, 'E: Sheets("ShC").Move After:=Sheets("nope")')
TS("TShMove", "sm_several", 'E: Sheets(Array("ShA", "ShC")).Move After:=b', NEAR, PICKED, 'E: Sheets(Array("ShA", "ShC")).Move Before:=b', NEAR, PICKED, 'E: Sheets(Array("ShC", "ShA")).Move After:=b', NEAR, PICKED, "a.Move Before:=b", "c.Move After:=b", NEAR)
TS("TShMove", "sm_read", 'a.Range("A1").Value = 3', 'b.Range("A1").Formula = "=ShA!A1*2"', 'ThisWorkbook.Names.Add "ShB!qnOwn", "=ShA!$A$1"', "b.Move After:=c", 'S: b.Range("A1").Value & b.Range("A1").Formula', 'b.Range("A2").Formula = "=qnOwn+1"', 'S: b.Range("A2").Text', 'S: b.Names("qnOwn").RefersTo', "b.Move Before:=c", 'S: b.Range("A2").Text', 'b.Names("qnOwn").Delete', 'a.Range("A1").ClearContents', 'b.Range("A1:A2").ClearContents')
TS("TShDel", "sd_delete", "Set n = Sheets.Add", 'n.Name = "zzA"', "Set m = Sheets.Add(After:=c)", 'm.Name = "zzB"', 'n.Range("A1").Value = 5', "b.Select", "S: n.Delete", NEAR, "S: m.Delete", NEAR, "E: s = n.Name", 'E: s = n.Range("A1").Value', "S: TypeName(n)", "S: n Is Nothing", "E: n.Delete", "E: n.Select", 'E: Set r = Sheets("zzA")')
TS("TShDel", "sd_next", "Set n = Sheets.Add(After:=a)", "n.Delete", NEAR, "Set n = Sheets.Add(Before:=a)", "n.Delete", NEAR, "Set n = Sheets.Add(After:=b)", "c.Visible = False", "n.Delete", NEAR, "c.Visible = True", "c.Select", "Set n = Sheets.Add(After:=Sheets(Sheets.Count))", "n.Delete", "N: Sheets.Count - ActiveSheet.Index")
TS("TShDel", "sd_ranges", "Set n = Sheets.Add(After:=a)", 'Set r = n.Range("B2:C3")', 'Set m = n.Range("D4")', "n.Delete", "E: s = r.Address", "E: s = r.Cells(1).Value", "E: r.Value = 1", "S: TypeName(r)", "S: r Is Nothing", "E: s = r.Row", "E: s = r.Worksheet.Name", "E: r.Clear", "E: s = m.Count")
TS("TShDel", "sd_several", "Set n = Sheets.Add", 'n.Name = "zzA"', "Set m = Sheets.Add", 'm.Name = "zzB"', 'E: Sheets(Array("zzA", "zzB")).Delete', NEAR, "Set n = Sheets.Add", 'n.Name = "zzA"', "Set m = Sheets.Add", 'm.Name = "zzB"', 'Sheets(Array("zzA", "zzB")).Select', "S: TypeName(ActiveWindow.SelectedSheets)", "E: ActiveWindow.SelectedSheets.Delete", NEAR, "Set n = Sheets.Add", "n.Protect", "E: n.Delete", NEAR, "Set n = Sheets.Add", "n.Visible = xlSheetVeryHidden", "E: n.Delete", "n.Visible = True", "n.Delete", "Set n = Sheets.Add", "n.Visible = False", "E: n.Delete", NEAR)
AWAY = ["Set n = Sheets.Add(After:=a)", 'n.Name = "zz A"', 'n.Range("A1").Value = 5', 'n.Range("A2").Value = 6', "b.Cells.Clear"]
def LOST(*cells): return "S: " + ' & " | " & '.join(f'b.Range("{x}").Formula & " " & b.Range("{x}").Text' for x in cells)
def INB(cell, f): return f'b.Range("{cell}").Formula = {q(f)}'
TS("TShLost", "sl_formulas", *AWAY, *[INB(f"A{i}", f) for i, f in enumerate(("='zz A'!A1", "=SUM('zz A'!A1:A2)", "='zz A'!A1+B1", "=SUM('zz A'!A:A)", "=SUM('zz A'!$1:$2)", "=IFERROR('zz A'!$A$1,7)", "=ISERROR('zz A'!A1)", "=ROW('zz A'!A3)", "=COUNTIF('zz A'!A1:A2,5)", "=INDIRECT(\"'zz A'!A1\")", "=A1", "=IF(TRUE,1,'zz A'!A1)"), 1)],
  LOST("A1", "A6"), "n.Delete", *[LOST(f"A{i}") for i in range(1, 13)], 'S: b.Range("A1").FormulaR1C1', "b.Cells.Clear")
TS("TShLost", "sl_again", *AWAY, INB("A1", "='zz A'!A1"), INB("A10", "=INDIRECT(\"'zz A'!A1\")"), "n.Delete", "Set n = Sheets.Add", 'n.Name = "zz A"', 'n.Range("A1").Value = 9', LOST("A1"), LOST("A10"), 'E: b.Range("A3").Formula = "=#REF!A1"', LOST("A3"), 'E: b.Range("A4").Formula = "=SUM(#REF!A1:B2)"', LOST("A4"), 'E: b.Range("A5").Formula = "=#REF!$A$1+1"', LOST("A5"),
  'b.Range("A1").Copy b.Range("B2")', LOST("B2"), "b.Rows(1).Insert", LOST("A2", "B3"), "b.Cells.Clear")
TS("TShLost", "sl_names", *AWAY, 'ThisWorkbook.Names.Add Name:="qnA", RefersTo:="=\'zz A\'!$A$1"', 'ThisWorkbook.Names.Add Name:="qnF", RefersTo:="=SUM(\'zz A\'!$A$1:$A$2)*2"', "n.Names.Add Name:=\"qnL\", RefersTo:=\"='zz A'!$A$2\"", INB("A1", "=qnA"), INB("A2", "=qnF"), 'S: n.Range("qnL").Address(External:=False)', LOST("A1", "A2"), "n.Delete", LOST("A1", "A2"), 'S: ThisWorkbook.Names("qnA").RefersTo', 'S: ThisWorkbook.Names("qnF").RefersTo',
  'E: Set r = ThisWorkbook.Names("qnA").RefersToRange', 'E: Set r = b.Range("qnA")', 'ThisWorkbook.Names("qnA").Delete', 'ThisWorkbook.Names("qnF").Delete', LOST("A1", "A2"), "b.Cells.Clear")
TS("TShLost", "sl_manual", *AWAY, 'n.Range("B1").Formula = "=ShB!A1*2"', 'b.Range("A1").Value = 4', INB("A2", "='zz A'!B1"), "Application.Calculation = xlCalculationManual", LOST("A2"), "n.Delete", LOST("A2"), "Application.Calculation = xlCalculationAutomatic", LOST("A2"), 'S: IsError(b.Range("A2").Value)', 'S: CStr(b.Range("A2").Value)', "b.Cells.Clear")

# ------------------------------------------------------------------------------------------------- names a macro makes
def TN(name, *lines, module="TNames"):
    """A test of names that all begin with qn, and that it deletes in the end."""
    made = sorted({m for x in lines for m in re.findall(r"\bqn\w+", x)}, key=str.lower)
    T(module, "na_" + name, "Dim a As Object, b As Object, n As Object, nms As Object, r As Object, s As String", 'Set a = Sheets("ShA")', 'Set b = Sheets("ShB")', "Set nms = ThisWorkbook.Names", "a.Cells.Clear", "b.Cells.Clear", 'a.Range("A1").Value = 5', 'a.Range("A2").Value = 6', 'b.Range("A1").Value = 50', "a.Select", *lines,
      *[f'nms("{x}").Delete' for x in made], *[f'nms("ShA!{x}").Delete' for x in made], "a.Cells.Clear", "b.Cells.Clear", 'Sheets("Out").Select')
def REF(*names): return "S: " + ' & " " & '.join(f'nms("{x}").RefersTo' for x in names)
def ATEXT(*cells): return "S: " + ' & " | " & '.join(f'a.Range("{x}").Formula & " " & a.Range("{x}").Text' for x in cells)
TN("add", 'Set n = nms.Add(Name:="qnOne", RefersTo:="=ShA!$A$1")', "S: TypeName(n)", "S: n.Name", "S: n.RefersTo", "S: n.Value", "S: n.RefersToRange.Address(External:=False)", "S: n.Visible", "S: n.RefersToR1C1", "S: n", "S: n.NameLocal", 'S: "<" & n.Comment & ">"', "S: TypeName(nms)", 'S: nms("QNONE").Name', 'S: a.Range("qnOne").Value & Range("qnOne").Address')
TN("given", 'nms.Add "qn1x", "ShA!$A$1"', 'nms.Add "qn2x", 5', 'nms.Add "qn3x", "=5"', 'nms.Add "qn4x", a.Range("A1:B2")', 'nms.Add "qn5x", "text"', 'nms.Add "qn6x", True', 'nms.Add "qn7x", 1.5', REF("qn1x", "qn2x", "qn3x", "qn4x", "qn5x", "qn6x", "qn7x"), 'E: nms.Add "qn8x"', 'E: nms.Add Name:="qn9x", RefersToR1C1:="=ShA!R1C1:R2C2"', REF("qn9x"), 'E: nms.Add "qn1y", ""', 'E: nms.Add "qn2y", Array(1, 2, 3)', REF("qn2y"), 'E: nms.Add "qn3y", "=SUM("', 'E: nms.Add "qn5y", #1/2/2024#', REF("qn5y"), 'E: nms.Add "qn6y", "a""b"', REF("qn6y"))
TN("refused", *[f'E: nms.Add "{x}", 1' for x in ("A1", "R1C1", "R", "c", "1ab", "a b", "a-b", "", "TRUE", "RC", "r2c", ".ab", "ab$", "ab!", "XFD1")])
TN("taken", *[x for k in ("qn_1", "qnA.b", "qnQ?", "qnXFE1", "qn\\b") for x in (f'E: nms.Add "{k}", 1', f'S: nms("{k}").Name')], 'E: nms.Add "XFE1", 1', 'nms("XFE1").Delete', 'E: nms.Add "ABC1048577", 1', 'nms("ABC1048577").Delete', 'E: nms.Add "_x1y", 1', 'nms("_x1y").Delete')
TN("twice", 'nms.Add "qnDup", "=ShA!$A$1"', 'nms.Add "QNDUP", "=ShA!$A$2"', REF("qnDup"), 'a.Range("C1").Formula = "=qndup"', ATEXT("C1"), 'nms.Add "qnDup", "=ShA!$A$1"', 'S: a.Range("C1").Text', 'nms("qnDup").Delete', ATEXT("C1"), 'nms.Add "qnDup", "=ShA!$A$2"', ATEXT("C1"), 'E: nms("qnNope").Delete', 'E: s = nms("qnNope").Name', "E: s = nms(99999).Name", 'E: Set n = nms.Item("qnDup")')
TN("local", 'nms.Add "ShA!qnLa", "=ShA!$A$1"', 'a.Names.Add "qnLb", "=ShA!$A$2"', 'nms.Add "qnLg", "=ShB!$A$1"', 'S: a.Range("qnLa").Address(External:=False) & a.Range("qnLa").Value', 'a.Range("C1").Formula = "=qnLa"', 'b.Range("C1").Formula = "=qnLa"', ATEXT("C1"), 'S: b.Range("C1").Formula & " " & b.Range("C1").Text', 'S: nms("ShA!qnLa").RefersTo', 'S: a.Names("qnLa").Name & a.Names("qnLa").RefersTo', 'E: Set n = a.Names("qnLb")', 'E: Set n = b.Names("qnLb")', 'E: Set n = a.Names("qnLg")', 'S: a.Names("qnLb").Parent.Name', 'E: a.Names.Add "ShB!qnLz", 1')
TN("both", 'nms.Add "qnBo", "=ShB!$A$1"', 'a.Range("C1").Formula = "=qnBo"', 'b.Range("C1").Formula = "=qnBo"', ATEXT("C1"), 'a.Names.Add "qnBo", "=ShA!$A$2"', ATEXT("C1"), 'S: b.Range("C1").Text', 'S: a.Range("qnBo").Address(External:=False) & a.Range("qnBo").Value', 'S: b.Range("qnBo").Value', 'nms("ShA!qnBo").Delete', ATEXT("C1"))
TN("range", 'a.Range("A1:B2").Name = "qnRa"', REF("qnRa"), 'S: TypeName(a.Range("A1:B2").Name)', 'S: a.Range("A1:B2").Name.Name', 'S: a.Range("A1:B2").Name', 'E: s = a.Range("A1").Name.Name', 'E: s = a.Range("A1").Name', 'a.Range("A1").Name = "ShA!qnRb"', REF("ShA!qnRb"), 'S: a.Range("A1").Name.Name', 'S: a.Range("qnRa").Address', 'a.Range("A2").Name = "qnRz"', 'a.Range("A2").Name = "qnRc"', 'S: a.Range("A2").Name.Name', "Set r = Selection", 'a.Range("B2:B3").Select', 'Selection.Name = "qnRs"', REF("qnRs"))
TN("change", 'nms.Add "qnOa", "=ShA!$A$1"', 'Set n = nms("qnOa")', 'a.Range("C1").Formula = "=qnOa+1"', 'n.RefersTo = "=ShA!$A$2"', 'S: a.Range("C1").Text & n.RefersTo', 'n.Name = "qnOb"', ATEXT("C1"), "n.Visible = False", "S: n.Visible", 'n.RefersTo = a.Range("A1:A2")', "S: n.RefersTo", 'n.RefersToR1C1 = "=ShA!R2C1"', "S: n.RefersTo", 'n.Value = "=7"', "S: n.RefersTo & a.Range(\"C1\").Text", "n.RefersTo = 7", "S: n.RefersTo", 'n.Comment = "note"', "S: n.Comment", 'E: n.RefersTo = "=SUM("')
TN("on_sheet", 'a.Names.Add "qnSh", "=ShA!$A$2"', 'b.Range("C2").Formula = "=ShA!qnSh"', 'S: b.Range("C2").Formula & " " & b.Range("C2").Text')
TN("number", 'Set n = nms.Add("qnNu", "=ShA!$A$1")', 'n.RefersTo = "7"', "S: n.RefersTo")
TN("written", 'nms.Add "qnWa", "=$A$1"', REF("qnWa"), 'nms.Add "qnWb", "=SUM($A$1:$A$2)"', REF("qnWb"), 'nms.Add "qnWc", "=qnLater+1"', REF("qnWc"), 'nms.Add "qnWd", "=sum( sha!$a$1 , 2 )"', REF("qnWd"), 'a.Range("D1").Formula = "=qnWb"', 'S: a.Range("D1").Text', 'E: Set r = nms("qnWb").RefersToRange', 'nms.Add "qnWe", "=qnwa*2"', REF("qnWe"), 'a.Range("D2").Formula = "=qnwe"', ATEXT("D2"), 'nms("qnWa").Name = "qnWn"', REF("qnWe"), 'S: a.Range("D2").Text')
TN("late", 'a.Range("C1").Formula = "=IFERROR(qnLt,-1)"', 'S: a.Range("C1").Text', 'a.Range("C2").Formula = "=INDIRECT(""qnLt"")"', 'S: a.Range("C2").Text', 'b.Range("A1").Name = "qnLt"', 'S: a.Range("C1").Text', 'S: a.Range("C2").Text', 'b.Range("A1").Value = 51', 'S: a.Range("C1").Text & a.Range("C2").Text', 'nms("qnLt").Delete', ATEXT("C1"), 'S: a.Range("C2").Text')
TN("follow", 'nms.Add "qnHd", "=ShA!$A$2", False', 'S: nms("qnHd").Visible', 'nms.Add Name:="qnHd", RefersTo:="=ShA!$A$2"', 'S: nms("qnHd").Visible', 'Range("qnHd").Value = 77', 'S: a.Range("A2").Value', "S: [qnHd].Address", 'S: Evaluate("qnHd").Value', 'S: Application.Range("qnHd").Address', "a.Rows(1).Insert", REF("qnHd"), "a.Rows(3).Delete", REF("qnHd"), 'E: a.Range("qnHd").Value = 1')
TN("gone", 'Set n = nms.Add("qnGo", "=ShA!$A$1")', "n.Delete", "E: s = n.Name", "E: s = n.RefersTo", "E: n.Delete", "S: TypeName(n)", "S: n Is Nothing", 'Set n = nms.Add("qnOf", "=OFFSET(ShA!$A$1,1,0)")', "S: n.RefersToRange.Address", 'S: a.Range("qnOf").Value')
SHEETS += [(name, [8] * 5, []) for name in ("ShA", "ShB", "ShC")]

# ------------------------------------------------------------------------- tables that grow, and rows put in and taken out
TABLES = []
def TB(module, name, *lines, rows=3, totals=False, calc=True, at=0, below=()):
    """A test on a sheet w of its own (WS in its lines) with one table L (TB) from A1, or `at` rows lower: Item, Qty and
    Twice, which is calculated or not, so many rows, a total row or none, and these rows of cells below it."""
    TABLES.append(name)
    sheet, table = f"tt{len(TABLES)}s", f"Tb{len(TABLES)}t"
    twice = f"{table}[[#This Row],[Qty]]*2"
    body = [[None] * 5 for _ in range(at)] + [["Item", "Qty", "Twice"]]
    body += [[f"i{k}", k * 10, {"f": twice, "v": k * 20} if calc else k] for k in range(1, rows + 1)] or [[None]]
    if totals:
        body.append(["Total", {"f": f"SUBTOTAL(109,{table}[Qty])", "v": 5 * rows * (rows + 1)}])
    columns = ["Item", "Qty", ("Twice", twice) if calc else "Twice"]
    area = f"A{at + 1}:C{at + 1 + max(rows, 1) + totals}"
    SHEETS.append((sheet, [10] * 5, body + [list(x) for x in below], {"tables": [(table, area, columns, ("Total", "=sum", None) if totals else ())]}))
    T(module, "tb_" + name, "Dim w As Object, L As Object, r As Object, x As Object, i As Long, s As String", f'Set w = Worksheets("{sheet}")', "Set L = w.ListObjects(1)", *[x.replace("TB", table).replace("tb[", table.lower() + "[").replace("WS", sheet) for x in lines],
      *[f'ThisWorkbook.Names("{m}").Delete' for x in lines for m in re.findall(r'Names\.Add "(\w+)"', x.replace("WS", sheet))])
SIZE = "S: L.Range.Address"
def VALS(area): return f'S: Marks(w.Range("{area}"))'
def FORMS(area): return f'S: Frms(w.Range("{area}"))'
def PUT(area, v): return f'w.Range("{area}").Value = {v}'
def PUTF(area, f): return f'w.Range("{area}").Formula = "{f}"'
# TTbObj
TB("TTbObj", "p1_43", 'N: w.ListObjects.Count', 'S: L.Name', SIZE, 'S: L.DataBodyRange.Address', 'S: L.HeaderRowRange.Address', 'N: L.ListRows.Count', 'N: L.ListColumns.Count', 'S: L.ListColumns(2).Name', 'N: L.ListColumns("qty").Index', 'S: L.ListColumns("Qty").DataBodyRange.Address', 'S: L.ListColumns(2).Range.Address', 'S: L.TotalsRowRange Is Nothing', 'S: L.ShowTotals', 'S: L.ListRows(2).Range.Address', 'N: L.ListRows(2).Index')
TB("TTbObj", "p2_43", 'S: L', 'S: L.DisplayName', 'S: L.Parent.Name', 'S: TypeName(L)', 'S: TypeName(L.ListRows)', 'S: TypeName(L.ListRows(1))', 'S: TypeName(L.ListColumns)', 'S: w.Range("B2").ListObject.Name', 'S: w.Range("E2").ListObject Is Nothing', 'S: L.ShowHeaders', 'S: L.ShowAutoFilter', 'E: Set r = L.ListRows(0)', 'E: Set r = L.ListRows(4)', 'E: Set r = L.ListColumns("no")', 'E: Set r = w.ListObjects("no")')
TB("TTbObj", "e1_43", 'S: L.DataBodyRange Is Nothing', 'N: L.ListRows.Count', SIZE, 'Set r = L.ListRows.Add', 'S: r.Range.Address', SIZE, 'Set r = L.ListRows.Add', 'S: r.Range.Address', SIZE, FORMS("A1:C4"), calc=False, rows=0)
TB("TTbObj", "w1_54", 'Dim lr As Object, l2 As Object', 'Set lr = L.ListRows.Add', 'Set l2 = L.ListRows(1)', 'S: lr.Index & lr.Range.Address & l2.Index & l2.Range.Address', 'L.ListRows.Add 1', 'S: lr.Index & lr.Range.Address & l2.Index & l2.Range.Address', 'L.ListRows(1).Delete', 'S: lr.Index & lr.Range.Address & l2.Index & l2.Range.Address', 'l2.Delete', 'E: x = lr.Index', 'E: x = l2.Index', 'E: x = l2.Range.Address', 'S: L.ListRows.Count')
TB("TTbObj", "w4_54", 'L.ListRows.Add.Range.Value = Array("n1", 7, 9)', SIZE, FORMS("A5:C5"), 'L.ListRows.Add.Range.Resize(1, 2).Value = Array("n2", 8)', FORMS("A6:C6"), 'L.ListRows.Add.Range.Resize(1, 2).Value = Array("n3", 8)', FORMS("A5:C7"))
TB("TTbObj", "w5_54", 'L.DataBodyRange.Rows(1).Delete', SIZE, 'L.DataBodyRange.Cells(1, 1).Delete', SIZE, FORMS("A1:C4"), below=[['under', 5]])
TB("TTbObj", "w6_54", 'E: w.Range("A2:C2").Delete', SIZE, 'E: w.Range("A2:C2").Delete xlUp', SIZE, 'E: w.Range("A2:C2").Insert xlDown', SIZE, FORMS("A1:C4"), 'E: w.Range("A2:B2").Delete xlUp', SIZE, FORMS("A1:C4"), 'E: L.ListRows(1).Range.EntireRow.Delete', SIZE, 'E: w.Range("A2").EntireRow.Insert', SIZE, FORMS("A1:C5"), rows=5)
# TTbRows
TB("TTbRows", "a1_43", 'Set r = L.ListRows.Add', 'S: r.Range.Address', 'N: r.Index', SIZE, 'N: L.ListRows.Count', VALS("A1:E7"), FORMS("A5:C5"), 'r.Range.Cells(1, 2).Value = 7', 'N: w.Range("C5").Value', 'r.Range(1).Value = "new"', VALS("A5:E6"), 'S: ActiveSheet.Name', below=[[None, None, None, None, None], ['b1', 'b2', 'b3', 'b4', 'b5']])
TB("TTbRows", "a2_43", 'Set r = L.ListRows.Add(1)', 'S: r.Range.Address', SIZE, VALS("A1:E7"), FORMS("A2:C3"), 'Set r = L.ListRows.Add(Position:=3)', 'S: r.Range.Address', VALS("A1:E8"), 'Set r = L.ListRows.Add(6)', 'S: r.Range.Address', SIZE, 'E: Set r = L.ListRows.Add(8)', 'E: Set r = L.ListRows.Add(0)', 'E: Set r = L.ListRows.Add(-1)', 'E: Set r = L.ListRows.Add("2")', SIZE)
TB("TTbRows", "a3_43", 'Set r = L.ListRows.Add(AlwaysInsert:=True)', VALS("A1:E8"), SIZE, 'Set r = L.ListRows.Add(, False)', VALS("A1:E9"), SIZE, 'Set r = L.ListRows.Add(, True)', VALS("A1:E10"), SIZE, below=[['b1', 'b2', 'b3', 'b4', 'b5'], [None, None, None, None, None], ['c1', 'c2', 'c3', 'c4', 'c5']])
TB("TTbRows", "d1_43", 'L.ListRows(1).Delete', SIZE, VALS("A1:E6"), 'L.ListRows(2).Range.Delete', SIZE, VALS("A1:E6"), 'L.ListRows(1).Delete', SIZE, VALS("A1:E6"), 'N: L.ListRows.Count', 'S: L.DataBodyRange Is Nothing', 'E: L.ListRows(1).Delete', 'S: L.ListColumns(1).DataBodyRange Is Nothing', 'Set r = L.ListRows.Add', 'S: r.Range.Address', VALS("A1:E6"), below=[['b1', 'b2', 'b3', 'b4', 'b5']])
TB("TTbRows", "d2_43", 'L.DataBodyRange.Delete', SIZE, 'S: L.DataBodyRange Is Nothing', VALS("A1:E6"), 'N: L.ListRows.Count', 'Set r = L.ListRows.Add', 'S: r.Range.Address', SIZE, FORMS("A2:C3"), 'Set r = L.ListRows.Add', 'S: r.Range.Address', SIZE, FORMS("A2:C3"))
TB("TTbRows", "d3_43", 'L.DataBodyRange.ClearContents', SIZE, 'S: L.DataBodyRange Is Nothing', VALS("A1:E5"), 'N: L.ListRows.Count', 'Set r = L.ListRows.Add', 'S: r.Range.Address', SIZE, FORMS("A4:C5"), 'L.DataBodyRange.Rows(1).Delete', SIZE, 'w.Range("A2").EntireRow.Delete', SIZE, VALS("A1:E5"))
TB("TTbRows", "f1_43", 'w.Range("A4").NumberFormat = "0.0"', 'w.Range("B2").NumberFormat = "0.00"', 'w.Range("A5").NumberFormat = "0%"', 'Set r = L.ListRows.Add', 'S: Fmts(w.Range("A4:C5"))', 'Set r = L.ListRows.Add(1)', 'S: Fmts(w.Range("A2:C3"))', 'Set r = L.ListRows.Add(3)', 'S: Fmts(w.Range("A3:C5"))', 'N: r.Range.Count', 'S: r.Range.Cells(1, 1).Address', 'S: r.Parent.Name', 'S: L.ListRows(L.ListRows.Count).Range.Address')
TB("TTbRows", "a5_44", 'S: L.TotalsRowRange.Address', 'S: L.DataBodyRange.Address', 'S: L.ShowTotals', 'Set r = L.ListRows.Add', 'S: r.Range.Address', SIZE, VALS("A1:E8"), FORMS("A5:C6"), 'Set r = L.ListRows.Add(1)', SIZE, VALS("A1:E8"), 'S: L.TotalsRowRange.Address', PUT("A8", '1'), SIZE, 'N: L.ListRows.Count', PUT("D1", '"x"'), SIZE, 'S: L.HeaderRowRange.Address', totals=True, below=[['b1', 'b2', 'b3', 'b4', 'b5']])
TB("TTbRows", "t1_45", PUT("A5", '1'), SIZE, FORMS("A5:C5"), PUT("A7", '1'), SIZE, PUT("D2", '1'), SIZE, FORMS("A1:D5"), 'L.ListRows(1).Delete', SIZE, FORMS("A1:D5"), 'L.TotalsRowRange.Cells(1, 1).Value = "Sum"', FORMS("A4:C4"), 'L.ListColumns(2).DataBodyRange.Value = 1', VALS("A1:D5"), totals=True)
TB("TTbRows", "t2_45", 'w.Range("A1").NumberFormat = "0.0"', 'w.Range("B2").NumberFormat = "0.00"', 'w.Range("A2").Locked = False', 'Set r = L.ListRows.Add(1)', 'S: Fmts(w.Range("A1:C3"))', 'S: w.Range("A2").Locked & w.Range("A3").Locked', 'L.ListRows.Add', 'S: w.Range("A6").Locked & w.Range("A5").Locked', 'w.Range("A6").Locked = False', 'w.Range("A6").NumberFormat = "0%"', 'L.ListRows.Add', 'S: w.Range("A7").Locked & Fmts(w.Range("A7:C7"))', PUT("A8", '1'), 'S: w.Range("A8").Locked & Fmts(w.Range("A8:C8"))')
TB("TTbRows", "d5_47", PUT("A5", '1'), 'w.Range("A5").ClearContents', SIZE, PUT("A5", '1'), SIZE, 'w.Range("A5:C5").Clear', SIZE, 'w.Range("A5:C5").Delete xlUp', SIZE, 'w.Range("A4:C4").ClearContents', SIZE, PUT("A5", '2'), SIZE)
# TTbGrow
TB("TTbGrow", "g1_43", PUT("A5", '"new"'), SIZE, FORMS("A5:C5"), PUT("B6", '5'), SIZE, VALS("A1:E7"), PUT("A8", '1'), SIZE, PUT("D1", '"Fourth"'), SIZE, 'S: L.ListColumns.Count', PUT("E9", '1'), SIZE, 'S: Application.AutoCorrect.AutoExpandListRange')
TB("TTbGrow", "g2_43", PUT("A5:C6", '3'), SIZE, FORMS("A5:C6"), PUT("A7:B7", 'Array(1, 2)'), SIZE, FORMS("A7:C7"), PUTF("A8", '=1+1'), SIZE, 'w.Range("A2:C2").Copy w.Range("A9")', SIZE, FORMS("A9:C9"), 'w.Cells(10, 1) = "z"', SIZE, PUT("A11:E11", '1'), SIZE)
TB("TTbGrow", "x1_44", PUT("A5", '1'), SIZE, below=[[None, 'in']])
TB("TTbGrow", "x2_44", PUT("B5", '1'), SIZE, VALS("A5:C5"), PUT("A6", '""'), SIZE, PUT("A6", 'Empty'), SIZE, PUT("A6", 'CVErr(2042)'), SIZE, PUT("A7", 'True'), SIZE, PUT("A8", '"\'"'), SIZE, PUT("A8", '"  "'), SIZE, 'w.Range("A9").Value2 = 4', SIZE, 'w.Range("A10") = 4', SIZE)
TB("TTbGrow", "x3_44", PUT("A5", '1'), SIZE, below=[['was']])
TB("TTbGrow", "x4_44", PUT("A4:A5", '1'), SIZE, PUT("A5:A6", '1'), SIZE, VALS("A1:C7"), PUT("A5:C7", '2'), SIZE)
TB("TTbGrow", "x5_44", PUT("A5:D5", '1'), SIZE, PUT("C5:D5", '1'), SIZE, PUT("D5", '1'), SIZE, PUT("A5", '1'), SIZE, VALS("A1:E6"))
TB("TTbGrow", "x6_44", PUT("D2", '7'), SIZE, VALS("A1:E4"), PUT("E1:F1", '"hh"'), SIZE, VALS("A1:G4"), PUT("F2:F3", '5'), SIZE, VALS("A1:H4"), PUT("G3:G5", '5'), SIZE, PUT("H2:I3", '1'), SIZE, VALS("A1:J4"))
TB("TTbGrow", "x7_44", PUT("D5", '1'), SIZE, PUT("E2", '1'), SIZE, PUT("D2:D4", '3'), SIZE, VALS("A1:E5"), PUT("D1", '"nn"'), VALS("A1:E5"))
TB("TTbGrow", "x8_44", PUTF("A5", '=B4'), SIZE, FORMS("A2:C6"), 'w.Range("D3").FormulaR1C1 = "=RC[-1]"', SIZE, FORMS("A1:D6"), PUTF("A6:C6", '=1'), SIZE, FORMS("A5:D6"))
TB("TTbGrow", "y1_44", 'w.Range("A5").NumberFormat = "0%"', 'w.Range("A4").NumberFormat = "0.0"', 'w.Range("B3").NumberFormat = "0.00"', PUT("A5", '1'), 'S: Fmts(w.Range("A4:C6"))', PUT("A6", '1'), 'S: Fmts(w.Range("A4:C6"))', 'S: w.Range("A6").Text', PUT("D3", '1'), 'w.Range("C3").NumberFormat = "0.000"', PUT("E3", '1'), 'S: Fmts(w.Range("C1:F4"))', 'w.Range("A1").NumberFormat = "0"')
TB("TTbGrow", "y2_44", 'Application.AutoCorrect.AutoExpandListRange = False', PUT("A5", '1'), SIZE, 'Application.AutoCorrect.AutoExpandListRange = True', PUT("A6", '1'), SIZE, PUT("A5", '1'), SIZE, 'Application.AutoCorrect.AutoFillFormulasInLists = False', PUTF("D2", '=1'), SIZE, FORMS("A1:D4"), 'Application.AutoCorrect.AutoFillFormulasInLists = True', PUTF("D3", '=2'), FORMS("A1:D4"))
TB("TTbGrow", "y3_44", 'w.Protect UserInterfaceOnly:=True', PUT("A5", '1'), SIZE, 'w.Unprotect', 'w.Cells.Locked = False', 'w.Protect', PUT("A5", '2'), SIZE, 'w.Unprotect', PUT("A6", '2'), SIZE)
TB("TTbGrow", "s1_46", PUTF("A5", '=1'), SIZE, PUT("A6", '1'), SIZE, PUT("A7", '2'), SIZE, FORMS("A4:C8"), PUT("C5", '1'), PUT("A8", '5'), SIZE)
TB("TTbGrow", "s4_46", PUTF("A5", '=1'), SIZE, PUT("B5", '1'), SIZE, PUT("C5", '1'), SIZE, PUT("A6", '1'), SIZE, PUTF("A7:C7", '=1'), SIZE, PUT("A8", '1'), SIZE, PUTF("A9", '=1'), SIZE, FORMS("A4:C9"))
TB("TTbGrow", "s5_46", PUT("A5", '1'), SIZE, PUTF("A6", '=1'), SIZE, PUTF("C6", '=2'), SIZE, PUT("A7", '1'), SIZE, FORMS("A4:C9"))
TB("TTbGrow", "s7_46", 'For i = 5 To 8', 'w.Cells(i, 1).Value = "n" & i', 'w.Cells(i, 2).Value = i', 'w.Cells(i, 3).Formula = "=B" & i & "*2"', 'Next i', SIZE, FORMS("A1:C9"), calc=False)
TB("TTbGrow", "s9_46", 'For i = 5 To 7', 'w.Cells(i, 3).Formula = "=B" & i & "*3"', 'w.Cells(i, 2).Value = i', 'w.Cells(i, 1).Value = i', 'Next i', SIZE, FORMS("A1:C9"))
TB("TTbGrow", "b3_47", PUTF("A5", '=1'), 'L.ListRows.Add', SIZE, PUT("A7", '1'), SIZE)
TB("TTbGrow", "b4_47", PUTF("A5", '=1'), 'L.ListRows(1).Delete', PUT("A5", '1'), SIZE)
TB("TTbGrow", "b5_47", PUTF("A5", '=1'), 'w.Rows(1).Insert', PUT("A7", '1'), SIZE, 'w.Range("G1").Select', 'ActiveCell.Value = 1', PUT("A8", '1'), SIZE)
TB("TTbGrow", "b6_47", PUTF("A5", '=1'), PUT("A5", '3'), PUT("A6", '1'), SIZE, 'w.Range("A6").ClearContents', PUT("A6", '1'), SIZE)
TB("TTbGrow", "b7_47", PUTF("D2", '=1'), SIZE, PUT("A5", '1'), SIZE, PUTF("E2", '=1'), SIZE, PUT("F2", '1'), SIZE, PUT("A6", '1'), SIZE)
TB("TTbGrow", "b8_47", PUTF("A5:A6", '=1'), SIZE, PUT("A7", '1'), SIZE, PUT("A8", '"=1"'), SIZE, PUT("A9", '1'), SIZE)
TB("TTbGrow", "e1_45", 'L.DataBodyRange.Delete', PUT("A2", '1'), 'S: L.DataBodyRange Is Nothing', SIZE, FORMS("A2:C3"), 'L.DataBodyRange.Delete', PUTF("B2", '=1'), 'S: L.DataBodyRange Is Nothing', SIZE, FORMS("A2:C3"), 'L.DataBodyRange.Delete', PUT("A2:C2", 'Array(1, 2, 3)'), FORMS("A2:C3"), 'N: L.ListRows.Count', 'L.DataBodyRange.Delete', PUT("A3", '1'), SIZE, 'N: L.ListRows.Count', 'S: Range("TB").Address')
TB("TTbGrow", "k9_45", PUT("E2", '1'), SIZE, PUT("D3", '1'), SIZE, FORMS("A1:F5"))
TB("TTbGrow", "k10_45", PUT("D2:E2", 'Array(1, "=B2")'), SIZE, FORMS("A1:F5"))
TB("TTbGrow", "a1_51", 'Dim arr(1 To 2, 1 To 3) As Variant', 'arr(1, 1) = 1', PUT("A5:C6", 'arr'), SIZE, FORMS("A5:C6"))
TB("TTbGrow", "a2_51", 'Dim arr(1 To 2, 1 To 3) As Variant', PUT("A5:C6", 'arr'), SIZE)
TB("TTbGrow", "a4_51", 'Dim arr(1 To 2, 1 To 3) As Variant', 'arr(1, 1) = "z"', 'arr(2, 1) = ""', PUT("A4:C5", 'arr'), SIZE, FORMS("A4:C5"))
TB("TTbGrow", "a6_51", 'Dim ar3(1 To 1, 1 To 2) As Variant', 'ar3(1, 1) = "h"', PUT("D2:E2", 'ar3'), SIZE, FORMS("A1:E1"))
TB("TTbGrow", "g2_56", PUTF("A5", '=1'), PUT("D2", '1'), SIZE, PUT("D5", '1'), SIZE)
TB("TTbGrow", "d1_56", 'Dim arr(1 To 5, 1 To 3) As Variant', 'For i = 1 To 5', 'arr(i, 1) = "n" & i', 'arr(i, 2) = i', 'arr(i, 3) = i * 100', 'Next i', 'w.Range("A2").Resize(5, 3).Value = arr', SIZE, FORMS("A2:C6"), PUT("A7", '1'), SIZE, FORMS("A7:C7"))
TB("TTbGrow", "d4_56", 'Dim arr(1 To 5, 1 To 3) As Variant', 'For i = 1 To 5', 'arr(i, 1) = "n" & i', 'arr(i, 2) = i', 'arr(i, 3) = i * 100', 'Next i', 'w.Range("A2").Resize(5, 2).Value = arr', SIZE, FORMS("A2:C6"))
TB("TTbGrow", "d5_56", 'Dim arr(1 To 5, 1 To 3) As Variant', 'For i = 1 To 5', 'arr(i, 1) = "n" & i', 'arr(i, 2) = i', 'arr(i, 3) = i * 100', 'Next i', 'L.DataBodyRange.Delete', 'w.Range("A2").Resize(5, 3).Value = arr', SIZE, FORMS("A2:C6"), PUT("A7", '1'), FORMS("A7:C7"))
TB("TTbGrow", "d7_56", 'Dim arr(1 To 5, 1 To 3) As Variant', 'For i = 1 To 5', 'arr(i, 1) = "n" & i', 'arr(i, 2) = i', 'arr(i, 3) = i * 100', 'Next i', 'L.DataBodyRange.Delete', 'w.Range("A2").Resize(5, 2).Value = arr', SIZE, FORMS("A2:C6"))
TB("TTbGrow", "d8_56", 'w.Range("G2").Resize(3, 3).Value = 4', 'w.Range("G2:I4").Copy w.Range("A3")', SIZE, FORMS("A2:C5"), PUT("A6", '1'), FORMS("A6:C6"))
TB("TTbGrow", "p3_55", 'w.Range("A4:C5").FillDown', SIZE, PUT("A6", '1'), SIZE, FORMS("A5:C6"))
TB("TTbGrow", "p9_55", PUTF("G1", '=1'), 'w.Range("G1").Cut w.Range("A5")', SIZE, PUT("A6", '1'), SIZE, FORMS("A5:C6"))
# TTbHead
TB("TTbHead", "g3_43", PUTF("D2", '=B2+1'), SIZE, FORMS("A1:D4"), PUTF("C3", '=B3*5'), FORMS("C2:C4"), PUT("B1", '"Many"'), 'S: L.ListColumns(2).Name', FORMS("C1:C4"), 'w.Range("A1").ClearContents', 'S: L.ListColumns(1).Name & w.Range("A1").Value', PUT("A1", '"Many"'), 'S: L.ListColumns(1).Name & w.Range("A1").Value', PUT("A1", '5'), 'S: L.ListColumns(1).Name & TypeName(w.Range("A1").Value)')
TB("TTbHead", "h1_46", PUT("C1", '"Q1"'), PUT("D2", '1'), PUT("E2:F2", '1'), FORMS("A1:F1"))
TB("TTbHead", "h2_46", PUT("C1", '2023'), PUT("D2", '1'), FORMS("A1:F1"))
TB("TTbHead", "h3_46", PUT("C1", '"Jan"'), PUT("D2", '1'), FORMS("A1:F1"))
TB("TTbHead", "h4_46", PUT("C1", '"Item 9"'), PUT("D2:E2", '1'), FORMS("A1:F1"))
TB("TTbHead", "h8_46", PUT("B1", '"Column5"'), PUT("D2:E2", '1'), FORMS("A1:F1"))
TB("TTbHead", "h9_46", PUT("B1", '"Q2"'), PUT("C1", '"Q1"'), PUT("D2:E2", '1'), FORMS("A1:F1"))
TB("TTbHead", "h10_46", PUT("D1", '"Item"'), PUT("E1", '"item"'), PUT("F1", '"Item2"'), FORMS("A1:F1"))
TB("TTbHead", "h11_46", PUT("C1", '"Monday"'), PUT("D2", '1'), FORMS("A1:F1"))
TB("TTbHead", "a1_47", PUT("A1", '"Qty"'), FORMS("A1:C1"), PUT("C1", '"Qty"'), FORMS("A1:C1"), PUT("B1", '"QTY"'), FORMS("A1:C2"), 'L.ListColumns(3).Name = "Zed"', FORMS("A1:C2"), PUT("B1:C1", '"m"'), FORMS("A1:C2"))
TB("TTbHead", "k3_45", PUT("D1", '""'), SIZE, PUT("D1", 'Empty'), SIZE, PUT("D1", '5'), SIZE, FORMS("A1:F5"))
TB("TTbHead", "k6_45", PUT("D1:D5", '1'), SIZE, PUT("C2:D3", '1'), SIZE, FORMS("A1:F5"))
TB("TTbHead", "k8_45", PUT("D1", '"Qty"'), SIZE, PUT("E2:F2", '1'), SIZE, FORMS("A1:F5"))
TB("TTbHead", "g1_56", PUT("D2", '1'), SIZE, PUT("D1", '"zz"'), SIZE, PUTF("E2", '=[@Qty]'), SIZE, FORMS("A1:E5"), totals=True)
# TTbCol
TB("TTbCol", "g4_43", 'w.Range("A2:A4").ClearContents', PUTF("A2", '=B2+1'), FORMS("A1:C4"), PUT("A3", '9'), PUTF("A4", '=B4+2'), FORMS("A1:C4"), 'w.Range("B2:B4").ClearContents', PUTF("B3", '=ROW()'), FORMS("A1:C4"), 'w.Range("B4").FormulaR1C1 = "=RC[-1]+1"', FORMS("A1:C4"), 'S: Application.AutoCorrect.AutoFillFormulasInLists', calc=False)
TB("TTbCol", "y7_44", PUTF("A2", '=1'), FORMS("A2:C4"), 'w.Range("A2:A4").ClearContents', PUTF("A3:A4", '=ROW()'), FORMS("A2:C4"), 'w.Range("A2:A4").ClearContents', PUTF("A2:B2", '=ROW()'), FORMS("A2:C4"), 'w.Range("A2:B4").ClearContents', PUT("A3", '"=ROW()"'), FORMS("A2:C4"), PUT("C2", '5'), PUTF("C3", '=9'), FORMS("A2:C4"), PUTF("C2:C4", '=8'), PUTF("C2", '=7'), FORMS("A2:C4"), calc=False)
TB("TTbCol", "y8_44", PUTF("C3", '=[@Qty]*2'), FORMS("A2:C4"), PUT("C3", '1'), PUTF("C3", '=[@Qty]*3'), FORMS("A2:C4"), 'L.ListRows.Add', FORMS("A2:C5"), PUTF("C2:C5", '=[@Qty]*4'), 'L.ListRows.Add', FORMS("A2:C6"), PUT("C2", '1'), 'L.ListRows.Add', FORMS("A2:C7"), PUT("C2:C7", '1'), 'L.ListRows.Add', FORMS("A2:C8"), PUTF("C5", '=B5'), FORMS("A2:C8"))
TB("TTbCol", "c1_46", 'w.Range("C3").ClearContents', PUTF("C2", '=9'), FORMS("C2:C4"), 'L.ListRows.Add', FORMS("C2:C5"))
TB("TTbCol", "c4_46", PUTF("C2:C3", '=9'), FORMS("C2:C4"), 'L.ListRows.Add', FORMS("C2:C5"), PUTF("C5", '=8'), FORMS("C2:C5"))
TB("TTbCol", "c5_46", PUTF("C2:C4", '=B2'), 'L.ListRows.Add', FORMS("C2:C5"), calc=False)
TB("TTbCol", "c7_46", PUTF("C2", '=9'), 'w.Range("C2:C4").ClearContents', 'L.ListRows.Add', FORMS("C2:C5"), PUTF("C3", '=9'), FORMS("C2:C5"), 'L.ListRows.Add', FORMS("C2:C6"))
TB("TTbCol", "c8_46", 'w.Range("C2:C4").Copy', 'w.Range("C2").PasteSpecial xlPasteValues', 'Application.CutCopyMode = False', 'L.ListRows.Add', FORMS("C2:C5"))
TB("TTbCol", "c10_46", PUT("D1", '"n"'), PUTF("D2", '=1'), PUTF("D3", '=2'), FORMS("D2:D4"), 'L.ListRows.Add', FORMS("D2:D5"), PUTF("D5", '=[@Qty]'), FORMS("D2:D5"))
TB("TTbCol", "c12_46", PUT("C2:C3", '1'), 'L.ListRows(3).Delete', 'L.ListRows.Add', FORMS("A2:C5"))
TB("TTbCol", "c13_46", 'w.Range("C2").Copy w.Range("C3")', 'w.Range("B2").Copy w.Range("C4")', FORMS("C2:C4"), 'L.ListRows.Add', FORMS("C2:C5"), 'w.Range("C5").Copy w.Range("B2")', FORMS("B2:B5"))
TB("TTbCol", "c15_46", PUT("D2", '5'), PUTF("D3", '=B3'), FORMS("D1:D4"), PUTF("E3", '=B3'), FORMS("D1:E4"), PUTF("E2", '=C2'), FORMS("D1:E4"))
TB("TTbCol", "d2_47", PUTF("C2", '=B2*7'), PUT("C2:C4", '1'), PUTF("C2:C2", '=B2*5'), FORMS("C2:C4"), 'w.Range("C2").AutoFill w.Range("C2:C4")', FORMS("C2:C4"), 'L.ListRows.Add', FORMS("C2:C5"), 'w.Range("C2:C5").FillDown', 'L.ListRows.Add', FORMS("C2:C6"), calc=False)
TB("TTbCol", "c1_55", PUTF("D2", '=B2+1'), FORMS("D1:D4"), SIZE)
TB("TTbCol", "c2_55", 'L.ListColumns(3).DataBodyRange.Formula = "=[@Qty]*5"', 'L.ListRows.Add', FORMS("C2:C5"))
TB("TTbCol", "c3_55", 'w.Range("C3").ClearContents', 'L.ListRows.Add', FORMS("C2:C5"), PUTF("C3", '=[@Qty]*7'), FORMS("C2:C5"))
TB("TTbCol", "c5_55", PUT("D1", '"Net"'), PUTF("D2", '=[@Qty]-[@Twice]'), FORMS("D1:D4"), 'L.ListRows.Add', FORMS("D1:D5"))
TB("TTbCol", "c6_55", PUT("D1:D4", '4'), FORMS("D1:D4"), PUT("E1", '"e"'), PUTF("E2:E4", '=[@Qty]'), 'L.ListRows.Add 1', FORMS("D1:E5"))
TB("TTbCol", "p8_55", PUT("A5", '"x"'), PUT("B5", '2'), PUTF("C5", '=B5*3'), FORMS("A2:C5"), PUT("A6", '1'), SIZE, FORMS("A5:C6"))
TB("TTbCol", "p12_55", 'w.Range("C5").FormulaR1C1 = "=RC[-1]*4"', SIZE, FORMS("C2:C5"), PUT("A6", '1'), SIZE, FORMS("A5:C6"))
TB("TTbCol", "p13_55", 'w.Range("A5").Formula2 = "=1"', SIZE, FORMS("A5:C5"), PUT("A6", '1'), SIZE, FORMS("A5:C6"), 'w.Range("C2").Formula2 = "=B2*9"', FORMS("C2:C6"))
TB("TTbCol", "p14_55", 'Dim ar(1 To 2, 1 To 3) As Variant', 'ar(1, 1) = "x"', 'ar(1, 2) = 2', 'ar(1, 3) = "=B5*2"', 'ar(2, 1) = "y"', PUT("A5:C6", 'ar'), SIZE, FORMS("A5:C6"), PUT("A7", '1'), SIZE, FORMS("A7:C7"))
TB("TTbCol", "a1_56", 'w.Range("C2").ClearContents', PUTF("C4", '=[@Qty]*7'), FORMS("C2:C5"), 'w.Range("C3").ClearContents', PUTF("C4", '=[@Qty]*8'), FORMS("C2:C5"), 'w.Range("C2:C3").ClearContents', PUTF("C4", '=[@Qty]*9'), FORMS("C2:C5"), PUT("C3", '5'), PUTF("C2", '=[@Qty]*6'), FORMS("C2:C5"))
TB("TTbCol", "a2_56", 'w.Range("C2").ClearContents', 'w.Range("C3").ClearContents', 'w.Range("C4").ClearContents', 'L.ListRows.Add', FORMS("C2:C5"), PUTF("C3", '=[@Qty]*7'), FORMS("C2:C5"))
TB("TTbCol", "b1_56", 'w.Range("A5:C5").Formula = Array("=1", "=2", "=3")', SIZE, PUT("A6", '1'), SIZE, FORMS("A5:C6"))
TB("TTbCol", "b3_56", 'Dim fa(1 To 3, 1 To 1) As Variant', 'fa(1, 1) = "=B2*4"', 'fa(2, 1) = "=B3*4"', 'fa(3, 1) = "=B4*4"', 'w.Range("C2:C4").Formula = fa', FORMS("C2:C5"), 'L.ListRows.Add', FORMS("C2:C5"))
TB("TTbCol", "b4_56", PUTF("C2:C4", '=[@Qty]*4'), PUT("A5", '1'), FORMS("C2:C5"))
TB("TTbCol", "f1_56", PUT("C2", '1'), PUT("A3", '1'), FORMS("A3:C3"), rows=1)
TB("TTbCol", "f3_56", 'w.Range("C2").ClearContents', PUT("A3", '1'), FORMS("A2:C3"), rows=1)
TB("TTbCol", "k1_56", PUT("C1:C4", '4'), PUT("A5", '1'), FORMS("A1:C5"))
TB("TTbCol", "k3_56", 'w.Range("A2:C4").ClearContents', PUT("A5", '1'), FORMS("A1:C5"))
TB("TTbCol", "m1_57", 'Dim fa(1 To 3, 1 To 1) As Variant', 'fa(1, 1) = "=B2*4"', 'fa(2, 1) = "=B3*5"', 'fa(3, 1) = "=B4*4"', 'w.Range("C2:C4").Formula = fa', FORMS("C2:C4"), 'L.ListRows.Add', FORMS("C2:C5"))
TB("TTbCol", "m2_57", 'Dim fa(1 To 3, 1 To 1) As Variant', 'fa(1, 1) = "=B2*4"', 'fa(2, 1) = 5', 'fa(3, 1) = "=B4*4"', 'w.Range("C2:C4").Formula = fa', FORMS("C2:C4"), 'L.ListRows.Add', FORMS("C2:C5"))
TB("TTbCol", "m3_57", 'Dim fa(1 To 3, 1 To 1) As Variant', 'fa(1, 1) = 1', 'fa(2, 1) = 5', 'fa(3, 1) = "=B4*4"', 'w.Range("C2:C4").Formula = fa', FORMS("C2:C4"), 'L.ListRows.Add', FORMS("C2:C5"))
# TTbRefs
TB("TTbRefs", "r1_46", PUTF("H1", '=SUM(A2:C4)'), PUTF("H2", '=SUM(A1:C4)'), PUTF("H3", '=SUM(A2:B4)'), PUTF("H4", '=SUM(B2:D4)'), PUTF("H5", '=SUM(B$2:B$4)'), PUTF("H6", '=SUM($B$2:$B4)'), PUTF("H7", '=COUNTA(A1:A4)'), PUTF("H8", '=SUM(B2:B4,B4)'), PUTF("H9", '=SUM(C2:C4)+B2'), PUTF("H10", '=SUM(A2:F4)'), 'Worksheets("MV").Range("A1").Formula = "=SUM(WS!B2:B4)"', 'ThisWorkbook.Names.Add "gn_WS", "=WS!$B$2:$B$4"', PUT("A5", '1'), SIZE, FORMS("H1:H10"), 'S: Worksheets("MV").Range("A1").Formula', 'S: ThisWorkbook.Names("gn_WS").RefersTo', 'ThisWorkbook.Names("gn_WS").Delete', 'Worksheets("MV").Range("A1").ClearContents')
TB("TTbRefs", "r2_46", PUTF("H1", '=SUM(A2:C4)'), PUTF("H2", '=SUM(A1:C4)'), PUTF("H3", '=SUM(A2:B4)'), PUTF("H4", '=SUM(B2:D4)'), PUTF("H5", '=SUM(B$2:B$4)'), PUTF("H6", '=SUM($B$2:$B4)'), PUTF("H7", '=COUNTA(A1:A4)'), PUTF("H8", '=SUM(B2:B4,B4)'), PUTF("H9", '=SUM(C2:C4)+B2'), PUTF("H10", '=SUM(A2:F4)'), 'Worksheets("MV").Range("A1").Formula = "=SUM(WS!B2:B4)"', 'ThisWorkbook.Names.Add "gn_WS", "=WS!$B$2:$B$4"', 'L.ListRows.Add', SIZE, FORMS("H1:H10"), 'S: Worksheets("MV").Range("A1").Formula', 'S: ThisWorkbook.Names("gn_WS").RefersTo', 'ThisWorkbook.Names("gn_WS").Delete', 'Worksheets("MV").Range("A1").ClearContents')
TB("TTbRefs", "r3_46", PUTF("H1", '=SUM(A2:C4)'), PUTF("H2", '=SUM(A1:C4)'), PUTF("H3", '=SUM(A2:B4)'), PUTF("H4", '=SUM(B2:D4)'), PUTF("H5", '=SUM(B$2:B$4)'), PUTF("H6", '=SUM($B$2:$B4)'), PUTF("H7", '=COUNTA(A1:A4)'), PUTF("H8", '=SUM(B2:B4,B4)'), PUTF("H9", '=SUM(C2:C4)+B2'), PUTF("H10", '=SUM(A2:F4)'), 'Worksheets("MV").Range("A1").Formula = "=SUM(WS!B2:B4)"', 'ThisWorkbook.Names.Add "gn_WS", "=WS!$B$2:$B$4"', PUT("D1", '1'), SIZE, FORMS("H1:H10"), 'S: Worksheets("MV").Range("A1").Formula', 'S: ThisWorkbook.Names("gn_WS").RefersTo', 'ThisWorkbook.Names("gn_WS").Delete', 'Worksheets("MV").Range("A1").ClearContents')
TB("TTbRefs", "r5_46", PUTF("H1", '=SUM(A2:C4)'), PUTF("H2", '=SUM(A1:C4)'), PUTF("H3", '=SUM(A2:B4)'), PUTF("H4", '=SUM(B2:D4)'), PUTF("H5", '=SUM(B$2:B$4)'), PUTF("H6", '=SUM($B$2:$B4)'), PUTF("H7", '=COUNTA(A1:A4)'), PUTF("H8", '=SUM(B2:B4,B4)'), PUTF("H9", '=SUM(C2:C4)+B2'), PUTF("H10", '=SUM(A2:F4)'), 'Worksheets("MV").Range("A1").Formula = "=SUM(WS!B2:B4)"', 'ThisWorkbook.Names.Add "gn_WS", "=WS!$B$2:$B$4"', 'L.ListRows.Add', SIZE, FORMS("H1:H10"), 'S: Worksheets("MV").Range("A1").Formula', 'S: ThisWorkbook.Names("gn_WS").RefersTo', 'ThisWorkbook.Names("gn_WS").Delete', 'Worksheets("MV").Range("A1").ClearContents', totals=True)
TB("TTbRefs", "r7_46", PUTF("C2", '=SUM(B$2:B2)'), FORMS("C2:C4"), PUT("A5", '1'), FORMS("C2:C5"), 'L.ListRows.Add', FORMS("C2:C6"), calc=False)
TB("TTbRefs", "r8_46", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B$2:B2)'), FORMS("C2:C4"), PUT("A5", '1'), FORMS("C2:C5"), 'L.ListRows.Add', FORMS("C2:C6"), calc=False)
TB("TTbRefs", "c1_47", PUTF("H1", '=SUM(B1:B6)'), PUTF("H2", '=SUM(B2:B6)'), PUTF("H3", '=SUM(B3:B6)'), PUTF("H4", '=SUM(B4:B6)'), PUTF("H5", '=SUM(B4:B7)'), PUTF("H6", '=SUM(A3:B6)'), PUT("A7", '1'), SIZE, FORMS("H1:H6"), at=2)
TB("TTbRefs", "r1_51", PUTF("H1", '=SUM(B2:B4)'), PUTF("H2", '=SUM(B2:B3)'), PUTF("H3", '=SUM(B3:B4)'), PUTF("H4", '=SUM(B1:B4)'), PUTF("H5", '=SUM(B2)'), PUTF("H6", '=SUM(B4)'), PUTF("H7", '=SUM(A2:C4)'), PUTF("H8", '=SUM(B2:B5)'), PUTF("H9", '=SUM(A2:D4)'), PUTF("H10", '=SUM(B:B)'), PUTF("H11", '=SUM(B5:B6)'), 'ThisWorkbook.Names.Add "nmWSa", "=WS!$A$1:$C$4"', 'ThisWorkbook.Names.Add "nmWSb", "=WS!$B$2:$B$4"', 'L.ListRows.Add 1', FORMS("H1:H11"), 'S: ThisWorkbook.Names("nmWSa").RefersTo & ThisWorkbook.Names("nmWSb").RefersTo')
TB("TTbRefs", "r2_51", PUTF("H1", '=SUM(B2:B4)'), PUTF("H2", '=SUM(B2:B3)'), PUTF("H3", '=SUM(B3:B4)'), PUTF("H4", '=SUM(B1:B4)'), PUTF("H5", '=SUM(B2)'), PUTF("H6", '=SUM(B4)'), PUTF("H7", '=SUM(A2:C4)'), PUTF("H8", '=SUM(B2:B5)'), PUTF("H9", '=SUM(A2:D4)'), PUTF("H10", '=SUM(B:B)'), PUTF("H11", '=SUM(B5:B6)'), 'ThisWorkbook.Names.Add "nmWSa", "=WS!$A$1:$C$4"', 'ThisWorkbook.Names.Add "nmWSb", "=WS!$B$2:$B$4"', 'L.ListRows.Add 2', FORMS("H1:H11"), 'S: ThisWorkbook.Names("nmWSa").RefersTo & ThisWorkbook.Names("nmWSb").RefersTo')
TB("TTbRefs", "r6_51", PUTF("H1", '=SUM(B2:B4)'), PUTF("H2", '=SUM(B2:B3)'), PUTF("H3", '=SUM(B3:B4)'), PUTF("H4", '=SUM(B1:B4)'), PUTF("H5", '=SUM(B2)'), PUTF("H6", '=SUM(B4)'), PUTF("H7", '=SUM(A2:C4)'), PUTF("H8", '=SUM(B2:B5)'), PUTF("H9", '=SUM(A2:D4)'), PUTF("H10", '=SUM(B:B)'), PUTF("H11", '=SUM(B5:B6)'), 'ThisWorkbook.Names.Add "nmWSa", "=WS!$A$1:$C$4"', 'ThisWorkbook.Names.Add "nmWSb", "=WS!$B$2:$B$4"', 'L.ListRows(1).Delete', FORMS("H1:H11"), 'S: ThisWorkbook.Names("nmWSa").RefersTo & ThisWorkbook.Names("nmWSb").RefersTo')
TB("TTbRefs", "r7_51", PUTF("H1", '=SUM(B2:B4)'), PUTF("H2", '=SUM(B2:B3)'), PUTF("H3", '=SUM(B3:B4)'), PUTF("H4", '=SUM(B1:B4)'), PUTF("H5", '=SUM(B2)'), PUTF("H6", '=SUM(B4)'), PUTF("H7", '=SUM(A2:C4)'), PUTF("H8", '=SUM(B2:B5)'), PUTF("H9", '=SUM(A2:D4)'), PUTF("H10", '=SUM(B:B)'), PUTF("H11", '=SUM(B5:B6)'), 'ThisWorkbook.Names.Add "nmWSa", "=WS!$A$1:$C$4"', 'ThisWorkbook.Names.Add "nmWSb", "=WS!$B$2:$B$4"', 'L.ListRows(3).Delete', FORMS("H1:H11"), 'S: ThisWorkbook.Names("nmWSa").RefersTo & ThisWorkbook.Names("nmWSb").RefersTo')
TB("TTbRefs", "a1_52", PUTF("H1", '=SUM(B2)'), PUTF("H2", '=SUM(B2:B2)'), PUTF("H3", '=SUM(A2:C2)'), PUTF("H4", '=SUM(B1:B2)'), PUTF("H5", '=B2+1'), PUTF("H6", '=SUM($B$2)'), PUTF("H7", '=SUM(B2:B3)'), 'ThisWorkbook.Names.Add "nnWSa", "=WS!$B$2"', 'ThisWorkbook.Names.Add "nnWSb", "=WS!$A$2:$C$2"', 'L.ListRows.Add 1', FORMS("H1:H7"), 'S: ThisWorkbook.Names("nnWSa").RefersTo & ThisWorkbook.Names("nnWSb").RefersTo', SIZE, rows=1)
TB("TTbRefs", "a3_52", PUTF("H1", '=SUM(B2)'), PUTF("H2", '=SUM(B2:B2)'), PUTF("H3", '=SUM(A2:C2)'), PUTF("H4", '=SUM(B1:B2)'), PUTF("H5", '=B2+1'), PUTF("H6", '=SUM($B$2)'), PUTF("H7", '=SUM(B2:B3)'), 'ThisWorkbook.Names.Add "nnWSa", "=WS!$B$2"', 'ThisWorkbook.Names.Add "nnWSb", "=WS!$A$2:$C$2"', PUT("A3", '1'), FORMS("H1:H7"), 'S: ThisWorkbook.Names("nnWSa").RefersTo & ThisWorkbook.Names("nnWSb").RefersTo', SIZE, rows=1)
TB("TTbRefs", "a4_52", 'L.ListRows(1).Delete', PUTF("H1", '=SUM(B2)'), PUTF("H2", '=SUM(B2:B2)'), PUTF("H3", '=SUM(A2:C2)'), PUTF("H4", '=SUM(B1:B2)'), PUTF("H5", '=B2+1'), PUTF("H6", '=SUM($B$2)'), PUTF("H7", '=SUM(B2:B3)'), 'ThisWorkbook.Names.Add "nnWSa", "=WS!$B$2"', 'ThisWorkbook.Names.Add "nnWSb", "=WS!$A$2:$C$2"', 'L.ListRows.Add', FORMS("H1:H7"), 'S: ThisWorkbook.Names("nnWSa").RefersTo & ThisWorkbook.Names("nnWSb").RefersTo', SIZE, 'L.ListRows.Add', FORMS("H1:H7"), 'S: ThisWorkbook.Names("nnWSa").RefersTo & ThisWorkbook.Names("nnWSb").RefersTo', SIZE, rows=1)
TB("TTbRefs", "a5_52", PUTF("H1", '=SUM(B2)'), PUTF("H2", '=SUM(B2:B2)'), PUTF("H3", '=SUM(A2:C2)'), PUTF("H4", '=SUM(B1:B2)'), PUTF("H5", '=B2+1'), PUTF("H6", '=SUM($B$2)'), PUTF("H7", '=SUM(B2:B3)'), 'ThisWorkbook.Names.Add "nnWSa", "=WS!$B$2"', 'ThisWorkbook.Names.Add "nnWSb", "=WS!$A$2:$C$2"', 'L.ListRows(1).Delete', FORMS("H1:H7"), 'S: ThisWorkbook.Names("nnWSa").RefersTo & ThisWorkbook.Names("nnWSb").RefersTo', SIZE, PUT("A2", '3'), FORMS("H1:H7"), 'S: ThisWorkbook.Names("nnWSa").RefersTo & ThisWorkbook.Names("nnWSb").RefersTo', SIZE, FORMS("A2:C2"), rows=1)
TB("TTbRefs", "v1_54", 'Dim ra As Object, rb As Object, rc As Object, rd As Object, re As Object, rf As Object', 'Set ra = w.Range("A2:C4")', 'Set rb = L.DataBodyRange', 'Set rc = w.Range("B1:B4")', 'Set rd = w.Range("B4")', 'Set re = L.Range', 'Set rf = w.Range("B2:B6")', PUT("A5", '1'), 'S: ra.Address & rb.Address & rc.Address', 'S: rd.Address & re.Address & rf.Address')
TB("TTbRefs", "v2_54", 'Dim ra As Object, rb As Object, rc As Object, rd As Object, re As Object, rf As Object', 'Set ra = w.Range("A2:C4")', 'Set rb = L.DataBodyRange', 'Set rc = w.Range("B1:B4")', 'Set rd = w.Range("B4")', 'Set re = L.Range', 'Set rf = w.Range("B2:B6")', 'L.ListRows.Add', 'S: ra.Address & rb.Address & rc.Address', 'S: rd.Address & re.Address & rf.Address')
TB("TTbRefs", "v3_54", 'Dim ra As Object, rb As Object, rc As Object, rd As Object, re As Object, rf As Object', 'Set ra = w.Range("A2:C4")', 'Set rb = L.DataBodyRange', 'Set rc = w.Range("B1:B4")', 'Set rd = w.Range("B4")', 'Set re = L.Range', 'Set rf = w.Range("B2:B6")', 'L.ListRows.Add 1', 'S: ra.Address & rb.Address & rc.Address', 'S: rd.Address & re.Address & rf.Address')
TB("TTbRefs", "v4_54", 'Dim ra As Object, rb As Object, rc As Object, rd As Object, re As Object, rf As Object', 'Set ra = w.Range("A2:C4")', 'Set rb = L.DataBodyRange', 'Set rc = w.Range("B1:B4")', 'Set rd = w.Range("B4")', 'Set re = L.Range', 'Set rf = w.Range("B2:B6")', 'L.ListRows.Add 2', 'S: ra.Address & rb.Address & rc.Address', 'S: rd.Address & re.Address & rf.Address')
TB("TTbRefs", "v5_54", 'Dim ra As Object, rb As Object, rc As Object, rd As Object, re As Object, rf As Object', 'Set ra = w.Range("A2:C4")', 'Set rb = L.DataBodyRange', 'Set rc = w.Range("B1:B4")', 'Set rd = w.Range("B4")', 'Set re = L.Range', 'Set rf = w.Range("B2:B6")', 'L.ListRows(1).Delete', 'S: ra.Address & rb.Address & rc.Address', 'S: rd.Address & re.Address & rf.Address')
TB("TTbRefs", "v6_54", 'Dim ra As Object, rb As Object, rc As Object, rd As Object, re As Object, rf As Object', 'Set ra = w.Range("A2:C4")', 'Set rb = L.DataBodyRange', 'Set rc = w.Range("B1:B4")', 'Set rd = w.Range("B4")', 'Set re = L.Range', 'Set rf = w.Range("B2:B6")', PUT("D1", '"x"'), 'S: ra.Address & rb.Address & rc.Address', 'S: rd.Address & re.Address & rf.Address')
# TTbSide
TB("TTbSide", "r1_55", PUTF("H20", '=SUM(B2:B4)'), PUTF("H21", '=SUM(B2:B3)'), PUTF("H22", '=SUM(B1:B4)'), PUTF("H23", '=SUM(B2:B5)'), PUTF("H24", '=SUM(A2:C4)'), 'w.Rows(2).Insert', FORMS("H21:H25"), FORMS("A1:C3"), SIZE)
TB("TTbSide", "r2_55", PUTF("H20", '=SUM(B2:B4)'), PUTF("H21", '=SUM(B2:B3)'), PUTF("H22", '=SUM(B1:B4)'), PUTF("H23", '=SUM(B2:B5)'), PUTF("H24", '=SUM(A2:C4)'), 'w.Rows(3).Insert', FORMS("H21:H25"), FORMS("A1:C3"), SIZE)
TB("TTbSide", "r3_55", PUTF("H20", '=SUM(B2:B4)'), PUTF("H21", '=SUM(B2:B3)'), PUTF("H22", '=SUM(B1:B4)'), PUTF("H23", '=SUM(B2:B5)'), PUTF("H24", '=SUM(A2:C4)'), 'w.Rows(5).Insert', FORMS("H21:H25"), SIZE, PUT("A5", '1'), SIZE)
TB("TTbSide", "r4_55", PUTF("H20", '=SUM(B2:B4)'), PUTF("H21", '=SUM(B2:B3)'), PUTF("H22", '=SUM(B1:B4)'), PUTF("H23", '=SUM(B2:B5)'), PUTF("H24", '=SUM(A2:C4)'), 'w.Rows("2:3").Insert', FORMS("H22:H26"), FORMS("A1:C4"), SIZE)
TB("TTbSide", "r5_55", PUTF("H20", '=SUM(B2:B4)'), PUTF("H21", '=SUM(B2:B3)'), PUTF("H22", '=SUM(B1:B4)'), PUTF("H23", '=SUM(B2:B5)'), PUTF("H24", '=SUM(A2:C4)'), 'w.Range("A2:C2").Insert xlDown', FORMS("H20:H24"), FORMS("A1:C3"), SIZE)
TB("TTbSide", "r6_55", PUTF("H20", '=SUM(B2:B4)'), PUTF("H21", '=SUM(B2:B3)'), PUTF("H22", '=SUM(B1:B4)'), PUTF("H23", '=SUM(B2:B5)'), PUTF("H24", '=SUM(A2:C4)'), 'w.Range("A3:C4").Insert xlDown', FORMS("H20:H24"), FORMS("A1:C6"), SIZE)
TB("TTbSide", "r7_55", PUTF("H20", '=SUM(B2:B4)'), PUTF("H21", '=SUM(B2:B3)'), PUTF("H22", '=SUM(B1:B4)'), PUTF("H23", '=SUM(B2:B5)'), PUTF("H24", '=SUM(A2:C4)'), 'w.Range("A5:C5").Insert xlDown', FORMS("H20:H24"), SIZE)
TB("TTbSide", "r8_55", PUTF("H20", '=SUM(B2:B4)'), PUTF("H21", '=SUM(B2:B3)'), PUTF("H22", '=SUM(B1:B4)'), PUTF("H23", '=SUM(B2:B5)'), PUTF("H24", '=SUM(A2:C4)'), 'E: w.Range("A3:B3").Insert xlDown', FORMS("H20:H24"), SIZE, FORMS("A1:C6"))
TB("TTbSide", "r9_55", PUTF("H20", '=SUM(B2:B4)'), PUTF("H21", '=SUM(B2:B3)'), PUTF("H22", '=SUM(B1:B4)'), PUTF("H23", '=SUM(B2:B5)'), PUTF("H24", '=SUM(A2:C4)'), 'E: w.Range("B3").Insert', FORMS("H20:H24"), SIZE, FORMS("A1:C6"))
TB("TTbSide", "d1_55", 'E: w.Range("A2").Delete xlToLeft', SIZE, FORMS("A1:C3"), 'E: w.Range("A3").Delete', SIZE, FORMS("A1:C3"), 'E: w.Range("A2:C3").Delete', SIZE)
TB("TTbSide", "d2_55", 'E: w.Range("A3:C6").Delete xlUp', SIZE, 'E: w.Range("A1:C1").Delete', 'E: w.Range("A1:C2").Delete xlUp', SIZE, FORMS("A1:C3"), rows=5, below=[['u', 1], ['v', 2]])
TB("TTbSide", "d3_55", 'E: w.Range("A3:E3").Delete xlUp', SIZE, FORMS("A1:E4"), rows=4)
TB("TTbSide", "h1_56", 'w.Range("B3").Insert xlDown', SIZE, FORMS("A1:C5"))
TB("TTbSide", "h2_56", 'w.Range("B3:B4").Insert xlDown', SIZE, FORMS("A1:C6"))
TB("TTbSide", "h3_56", 'w.Range("A3").Insert xlDown', SIZE, FORMS("A1:C5"), 'E: w.Range("B2:C2").Insert xlDown', SIZE)
TB("TTbSide", "h4_56", 'w.Range("A2:C2").NumberFormat = "0.0"', 'w.Range("A1:C1").NumberFormat = "0"', 'w.Range("A2:C2").Insert xlDown', 'S: Fmts(w.Range("A1:C3"))', 'L.ListRows.Add 1', 'S: Fmts(w.Range("A1:C3"))', 'w.Rows(2).Insert', 'S: Fmts(w.Range("A1:C3"))')
TB("TTbSide", "j1_56", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2*$F$1+F$2'), 'w.Rows(2).Insert', FORMS("C2:C5"), 'w.Rows(1).Insert', 'L.ListRows.Add', FORMS("C3:C7"), 'w.Columns(1).Insert', 'L.ListRows.Add', FORMS("D3:D8"), calc=False)
TB("TTbSide", "j2_56", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2+E2'), 'w.Range("E1").Insert xlDown', FORMS("C2:C4"), 'L.ListRows.Add', FORMS("C2:C5"), calc=False)
TB("TTbSide", "j3_56", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B$2:B2)'), 'L.ListRows.Add', FORMS("C2:C5"), PUT("A6", '1'), FORMS("C2:C6"), calc=False)
# TTbLine
TB("TTbLine", "i1_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2+$F$1+$F$2+$F$3+$F$4+$F$9'), 'w.Rows(2).Insert', FORMS("C2:C6"), 'L.ListRows.Add', FORMS("C2:C7"), calc=False)
TB("TTbLine", "i2_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2+$F$1+$F$2+$F$3+$F$4+$F$9'), 'w.Rows(3).Insert', FORMS("C2:C6"), 'L.ListRows.Add', FORMS("C2:C7"), calc=False)
TB("TTbLine", "d1_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2+$F$1+$F$2+$F$3+$F$4+$F$9'), 'w.Rows(2).Delete', FORMS("C2:C6"), 'L.ListRows.Add', FORMS("C2:C6"), calc=False)
TB("TTbLine", "d2_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2+$F$1+$F$2+$F$3+$F$4+$F$9'), 'w.Rows(3).Delete', FORMS("C2:C6"), 'L.ListRows.Add', FORMS("C2:C6"), calc=False)
TB("TTbLine", "a2_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=$A$1+$A$2+$A$3+$A$4+$A$9'), 'L.ListRows.Add 1', FORMS("C2:C6"), 'L.ListRows.Add', FORMS("C2:C7"), calc=False)
TB("TTbLine", "r1_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=$A$1+$A$2+$A$3+$A$4+$A$9'), 'L.ListRows(1).Delete', FORMS("C2:C6"), 'L.ListRows.Add', FORMS("C2:C6"), calc=False)
TB("TTbLine", "s1_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2/SUM($B$2:$B$4)'), 'L.ListRows.Add', FORMS("C2:C6"), 'L.ListRows.Add', FORMS("C2:C7"), calc=False)
TB("TTbLine", "s2_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2/SUM($B$2:$B$4)'), PUT("A5", '1'), FORMS("C2:C6"), PUT("A6", '1'), FORMS("C2:C7"), calc=False)
TB("TTbLine", "s3_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2/SUM($B$2:$B$4)'), 'L.ListRows.Add 1', FORMS("C2:C6"), 'L.ListRows.Add 2', FORMS("C2:C7"), calc=False)
TB("TTbLine", "s4_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2/SUM($B$2:$B$4)'), 'L.ListRows(1).Delete', FORMS("C2:C6"), 'L.ListRows.Add', FORMS("C2:C6"), calc=False)
TB("TTbLine", "s6_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2/SUM($B$2:$B$4)'), 'w.Rows(3).Insert', FORMS("C2:C6"), 'w.Rows(2).Insert', FORMS("C2:C7"), calc=False)
TB("TTbLine", "s9_58", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B$2:B2)/SUM($B$1:$B$4)'), 'L.ListRows.Add', FORMS("C2:C6"), PUT("A6", '1'), FORMS("C2:C7"), calc=False)
TB("TTbLine", "m1_59", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B2:B$4)'), PUT("A5", '1'), FORMS("C2:C5"), 'w.Range("A5:C5").Delete xlUp', 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B2:B$2)'), PUT("A5", '1'), FORMS("C2:C5"), 'w.Range("A5:C5").Delete xlUp', 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B1:B$2)'), PUT("A5", '1'), FORMS("C2:C5"), calc=False)
TB("TTbLine", "m4_59", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B$2:B4)'), PUT("A5", '1'), FORMS("C2:C5"), 'w.Range("A5:C5").Delete xlUp', 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B$2:B2)'), PUT("A5", '1'), FORMS("C2:C5"), 'w.Range("A5:C5").Delete xlUp', 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B$1:B2)'), PUT("A5", '1'), FORMS("C2:C5"), calc=False)
TB("TTbLine", "m7_59", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B$2:$B$4)'), PUT("A5", '1'), FORMS("C2:C5"), 'w.Range("A5:C5").Delete xlUp', 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B$2:$B$2)'), PUT("A5", '1'), FORMS("C2:C5"), 'w.Range("A5:C5").Delete xlUp', 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B$1:$B$2)'), PUT("A5", '1'), FORMS("C2:C5"), calc=False)
TB("TTbLine", "m12_59", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM($B$2:B4)'), PUT("A5", '1'), FORMS("C2:C5"), 'w.Range("A5:C5").Delete xlUp', 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM($B$2:B2)'), PUT("A5", '1'), FORMS("C2:C5"), 'w.Range("A5:C5").Delete xlUp', 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM($B$1:B2)'), PUT("A5", '1'), FORMS("C2:C5"), calc=False)
TB("TTbLine", "m15_59", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM($B$2:$B$4)'), PUT("A5", '1'), FORMS("C2:C5"), 'w.Range("A5:C5").Delete xlUp', 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM($B$2:$B$2)'), PUT("A5", '1'), FORMS("C2:C5"), 'w.Range("A5:C5").Delete xlUp', 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM($B$1:$B$2)'), PUT("A5", '1'), FORMS("C2:C5"), calc=False)
TB("TTbLine", "n2_59", PUTF("C2", '=SUM($B2:$B4)'), PUTF("C4", '=SUM(B2:B4)'), PUT("A5", '1'), FORMS("C2:C5"), 'L.ListRows.Add', FORMS("C2:C6"), calc=False)
TB("TTbLine", "n3_59", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2+B3'), 'w.Rows(3).Insert', FORMS("C2:C5"), 'L.ListRows.Add', FORMS("C2:C6"), 'L.ListRows(2).Delete', FORMS("C2:C5"), 'w.Rows(5).Insert', FORMS("C2:C7"), calc=False)
TB("TTbLine", "n5_59", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=B2+B1'), 'w.Rows(3).Insert', FORMS("C2:C5"), 'w.Rows(2).Insert', FORMS("C2:C6"), 'L.ListRows.Add', FORMS("C2:C7"), calc=False)
TB("TTbLine", "n8_59", 'w.Range("C2:C4").ClearContents', PUTF("C2", '=SUM(B$2:B2)'), 'L.ListRows.Add 1', FORMS("C2:C5"), 'L.ListRows.Add 2', FORMS("C2:C6"), calc=False)
TB("TTbLine", "o1_59", 'w.Range("C2").ClearContents', PUTF("C2", '=SUM($B$2:$B$2)'), PUT("A3", '1'), FORMS("C2:C5"), calc=False, rows=1)
TB("TTbLine", "o2_59", 'w.Range("C2").ClearContents', PUTF("C2", '=SUM(B$2:B2)'), PUT("A3", '1'), FORMS("C2:C5"), 'L.ListRows.Add', FORMS("C2:C5"), calc=False, rows=1)
# TTbText
TB("TTbText", "b1_52", PUTF("C2", '=SUM(TB)'), PUTF("C3", '=COUNTA(TB[#All])'), PUTF("C4", '=TB[[#Headers],[Qty]]'), FORMS("C2:C4"), PUTF("C2", '=COUNTA(TB[#Headers])'), PUTF("C3", '=COUNTA(TB[@])'), PUTF("C4", '=SUM(TB[@[Qty]:[Qty]])'), FORMS("C2:C4"), PUTF("C2", '=SUM(TB[[Item]:[Qty]])'), PUTF("C3", '=COUNTA(TB[[#All],[Qty]])'), PUTF("C4", '=SUM(tbsx7T[qty])'), FORMS("C2:C4"), calc=False)
TB("TTbText", "b2_52", 'E: w.Range("C2").Formula = "=[@qty]*2"', FORMS("C2:C2"), 'E: w.Range("C3").Formula = "=SUM([ Qty ])"', FORMS("C3:C3"), 'E: w.Range("C4").Formula = "=[[#Headers],[Qty]]"', FORMS("C4:C4"), 'E: w.Range("C2").Formula = "=COUNTA([#Headers])"', FORMS("C2:C2"), 'E: w.Range("C3").Formula = "=COUNTA([@])"', FORMS("C3:C3"), 'E: w.Range("C4").Formula = "=[Qty]"', 'S: w.Range("C4").Formula & w.Range("C4").Text', 'E: w.Range("C4").Formula = "=[[#This Row],[Qty]]"', FORMS("C4:C4"), calc=False)
TB("TTbText", "n1_52", PUT("A1", '"Q1"'), PUT("B1", '"2023"'), PUT("C1", '"Été"'), PUTF("E2", '=TB[@[Q1]]'), PUTF("E3", '=TB[@[2023]]'), PUTF("E4", '=TB[@[Été]]'), PUTF("F2", '=COUNTA(TB[[Q1]])'), PUTF("F3", '=COUNTA(TB[[2023]])'), PUTF("F4", '=COUNTA(TB[[Été]])'), FORMS("E2:F4"), calc=False)
TB("TTbText", "n2_52", PUT("A1", '"a.b"'), PUT("B1", '"a-b"'), PUT("C1", '"a(b"'), PUTF("E2", '=TB[@[a.b]]'), PUTF("E3", '=TB[@[a-b]]'), PUTF("E4", '=TB[@[a(b]]'), PUTF("F2", '=COUNTA(TB[[a.b]])'), PUTF("F3", '=COUNTA(TB[[a-b]])'), PUTF("F4", '=COUNTA(TB[[a(b]])'), FORMS("E2:F4"), calc=False)
TB("TTbText", "n3_52", PUT("A1", '"a:b"'), PUT("B1", '"a,b"'), PUT("C1", '"a&b"'), PUTF("E2", '=TB[@[a:b]]'), PUTF("E3", '=TB[@[a,b]]'), PUTF("E4", '=TB[@[a&b]]'), PUTF("F2", '=COUNTA(TB[[a:b]])'), PUTF("F3", '=COUNTA(TB[[a,b]])'), PUTF("F4", '=COUNTA(TB[[a&b]])'), FORMS("E2:F4"), calc=False)
TB("TTbText", "n4_52", PUT("A1", '"x1y"'), PUT("B1", '"a\'b"'), PUT("C1", '"a]b"'), PUTF("E2", '=TB[@[x1y]]'), PUTF("E3", "=TB[@[a''b]]"), PUTF("E4", "=TB[@[a']b]]"), PUTF("F2", '=COUNTA(TB[[x1y]])'), PUTF("F3", "=COUNTA(TB[[a''b]])"), PUTF("F4", "=COUNTA(TB[[a']b]])"), FORMS("E2:F4"), calc=False)
TB("TTbText", "n5_52", PUT("A1", '"a/b"'), PUT("B1", '"a%b"'), PUT("C1", '"a$b"'), PUTF("E2", '=TB[@[a/b]]'), PUTF("E3", '=TB[@[a%b]]'), PUTF("E4", '=TB[@[a$b]]'), PUTF("F2", '=COUNTA(TB[[a/b]])'), PUTF("F3", '=COUNTA(TB[[a%b]])'), PUTF("F4", '=COUNTA(TB[[a$b]])'), FORMS("E2:F4"), calc=False)
TB("TTbText", "e1_52", 'E: Set x = Range("TB[@Qty]")', 'S: Range("TB[[#Headers],[Qty]]").Address & Range("TB[]").Address & Range("TB[[Item]:[Qty]]").Address & Range("TB[[#All],[Qty]]").Address & Range("tb[qty]").Address', 'S: w.Range("TB[#Headers]").Address', 'S: TypeName(Evaluate("SUM(TB[Qty])")) & Evaluate("SUM(TB[Qty])")', 'S: w.Range("C2").FormulaR1C1', 'w.Range("G2").FormulaR1C1 = "=SUM(TB[Qty])+R1C9"', FORMS("G2:G2"), 'w.Range("C3").Copy w.Range("G3")', FORMS("G3:G3"), 'S: w.Range("G3").Text', 'w.Range("C2").Copy Worksheets("MW").Range("G9")', 'S: Worksheets("MW").Range("G9").Formula & Worksheets("MW").Range("G9").Text', 'Worksheets("MW").Range("G9").Clear')
TB("TTbText", "a2_53", 'S: Got(w.Range("G2"), "=SUM(TB[Qty]*2)")', 'S: Got(w.Range("G2"), "=SUMPRODUCT(TB[Qty]*TB[Twice])")', 'S: Got(w.Range("G2"), "=SUMPRODUCT(TB[Qty],TB[Twice])")', 'S: Got(w.Range("G2"), "=TB[Qty]*2")', 'S: Got(w.Range("G2"), "=IF(TB[Qty]>1,1,0)")', 'S: Got(w.Range("G2"), "=TB")', 'S: Got(w.Range("G2"), "=INDEX(TB,2,3)")', 'S: Got(w.Range("G2"), "=VLOOKUP(""i2"",TB,2,FALSE)")', 'S: Got(w.Range("G2"), "=VLOOKUP(""i2"",TB[#All],3,0)")', 'S: Got(w.Range("G2"), "=TB[#Headers]")', 'S: Got(w.Range("G2"), "=TB[[Item]:[Qty]]")', 'S: Got(w.Range("G2"), "=TB[#All]")', 'S: Got(w.Range("G2"), "=-TB[Qty]")', 'S: Got(w.Range("G2"), "=(TB[Qty])")')
TB("TTbText", "a6_53", 'S: Got(w.Range("G1"), "=TB[@Qty]")', 'S: Got(w.Range("G1"), "=TB[Qty]")', 'S: Got(w.Range("G1"), "=TB[@]")', 'S: Got(w.Range("G1"), "=SUM(TB[@])")', 'S: Got(w.Range("B7"), "=TB[Qty]")', 'S: Got(w.Range("B7"), "=TB[@Qty]")', 'S: Got(w.Range("B7"), "=B2:B4")', 'S: Got(w.Range("B7"), "=TB[[#All],[Qty]]")', 'S: Got(w.Range("B7"), "=TB[#Headers]")', 'S: Got(w.Range("B12"), "=TB")', 'S: Got(w.Range("B12"), "=TB[#Headers]")', 'S: Got(w.Range("B12"), "=TB[[#Headers],[Qty]]")')
TB("TTbText", "q1_50", PUTF("E1", '=SUM(TB[Qty])'), PUTF("C2", '=SUM(TB[Qty])'), PUTF("C3", '=SUM([Qty])+[@Qty]'), PUTF("C4", '=TB[@Qty]'), FORMS("C2:C4"), 'E: w.Range("G2").Formula = "=[@Qty]"', PUTF("G2", '=TB[@Qty]'), PUTF("G6", '=TB[@Qty]'), 'S: w.Range("G2").Formula & w.Range("G2").Text & w.Range("G6").Formula & w.Range("G6").Text', PUTF("G3", '=TB[[#Headers],[Qty]]'), 'S: w.Range("G3").Formula & w.Range("G3").Text', PUTF("G4", '=COUNTA(TB[[Item]:[Qty]])'), 'S: w.Range("G4").Formula & w.Range("G4").Text', PUTF("I1", '=COUNTA(TB[#All])'), 'S: w.Range("I1").Formula & w.Range("I1").Text', PUTF("I2", '=COUNTA(TB[@])'), 'S: w.Range("I2").Formula & w.Range("I2").Text', PUTF("I3", '=SUM(TB[@[Qty]:[Twice]])'), 'S: w.Range("I3").Formula & w.Range("I3").Text', calc=False)
TB("TTbText", "q3_50", 'S: L.Range(2, 1).Value & L.DataBodyRange.Cells(1, 2).Value & L.ListRows.Count & L.ListColumns.Count', 'S: TypeName(L.ListRows.Add) & TypeName(L.ListRows) & TypeName(L.ListColumns) & TypeName(w.ListObjects) & TypeName(L.ListColumns(1)) & TypeName(L)', 'S: w.ListObjects("TB").Name & w.ListObjects.Count & L.ListColumns("QTY").Index', 'S: L.ListRows(1).Range.Address & L.ListColumns(2).Range.Address & L.ListColumns(2).DataBodyRange.Address', 'S: L.DataBodyRange.Rows.Count & L.HeaderRowRange.Address & (L.TotalsRowRange Is Nothing) & L.ShowTotals & L.ShowHeaders', 'L.DataBodyRange.Rows(1).Delete', SIZE, 'L.DataBodyRange.Rows("1:2").Delete', SIZE, 'w.Range("B2").Delete xlUp', SIZE, FORMS("A1:C3"), 'E: w.Range("A2:B2").Insert xlDown', SIZE, 'L.ListRows(1).Range.Insert', SIZE, FORMS("A1:C4"))
# TTbTotal
TB("TTbTotal", "k1_57", PUT("A5", '"Sum"'), PUT("B5", '"none"'), 'S: Frms(L.TotalsRowRange)', totals=True)
TB("TTbTotal", "k2_57", PUT("A5", '7'), 'w.Range("B5").ClearContents', 'S: Frms(L.TotalsRowRange)', totals=True)
TB("TTbTotal", "k3_57", PUTF("A5", '=SUM(TB[Qty])'), PUTF("B5", '=MAX(TB[Qty])'), PUTF("C5", '=SUBTOTAL(109,TB[Twice])'), 'S: Frms(L.TotalsRowRange)', totals=True)
TB("TTbTotal", "k4_57", 'w.Range("A5:C5").ClearContents', 'S: Frms(L.TotalsRowRange)', 'S: L.ShowTotals', totals=True)

# ------------------------------------------------------------------- Nothing where a value is wanted, and lines by text
def NT(name, *lines):
    T("TNothing", "no_" + name, "Dim w As Object, x As Object, v As Variant, i As Long, s As String, d As Double, g As Range, b As Boolean", 'Set w = Sheets("ShA")', "Set x = Nothing", "Set v = Nothing", *lines, "w.Cells.Clear")
NT("operators", 'S: x & "a"', 'S: "a" & v', "N: x + 1", "V: x = 1", "V: v = Empty", "V: Not x", "V: x And True", 'V: x Like "a"', "N: -v", "S: x & Null", "V: 1 < x", "N: 2 ^ x", "V: x Is Nothing", "V: v Is Nothing", "V: x = x")
NT("functions", "S: CStr(x)", "N: Len(x)", "N: CLng(x)", "S: UCase(x)", "S: Left(x, 1)", "S: Format(x)", "N: Val(v)", "S: Trim(x)", 'N: InStr(x, "a")', 'S: Replace(v, "a", "b")', "N: Abs(x)", "N: Int(x)", "V: CBool(x)", "V: CDate(x)", "V: CVar(x)")
NT("asked", "V: IsNumeric(x)", "V: IsEmpty(x)", "V: IsNull(x)", "V: IsError(x)", "V: IsDate(x)", "V: IsObject(x)", "V: IsArray(x)", "S: TypeName(x)", "N: VarType(x)", "S: TypeName(IIf(True, x, 1))", "S: TypeName(Array(x)(0))", "S: TypeName(v)", "V: IsNumeric(v)", "V: IsMissing(v)")
NT("assigned", "i = 4", "E: i = x", "N: i", "E: s = x", "E: d = v", "E: b = x", "E: v = x", "E: x = 1", "E: x = x.Value", "E: g = 5", "E: s = g", "S: g & 1", "E: g.Value = 1", "E: v = Array(1, 2)", "E: v(0) = x", "S: TypeName(v(0))")
NT("cells", 'w.Range("A1").Value = 3', 'E: w.Range("A1").Value = x', 'E: w.Range("A1").Value2 = x', 'E: w.Range("A1") = v', 'E: w.Range("A1").Formula = x', 'E: w.Range("A1:B2").Value = x', 'S: w.Range("A1").Value & w.Range("B2").Value', 'E: w.Range("A1").Offset(x, 0).Value = 1', "E: w.Cells(1, x).Value = 1", "E: Set g = w.Range(x)", 'E: w.Range("A1").NumberFormat = x', "E: Set g = w.Cells(x)", "E: w.Name = x", "S: w.Name")
NT("tests", "i = 1", "If x Then i = 2", "S: i", "If Not x Then i = 3", "S: i", "If x And True Then", "i = 4", "Else", "i = 5", "End If", "S: i", "If Not x Is Nothing Then i = 6", "S: i", "If x Is Nothing And v Is Nothing Then i = 7", "S: i")
NT("headers", "i = 3", "Err.Clear", "Select Case x", "Case 1", "i = 5", "Case Else", "i = 6", "End Select", "X: Err.Number & i", "Err.Clear", "For i = 1 To x", "s = s & i", "Next i", "X: Err.Number & s", "Err.Clear", "For Each v In x", "s = s & 7", "Next v", "X: Err.Number & s")
NT("sums", "V: Application.Sum(x)", "V: WorksheetFunction.Max(x, 1)", "V: Application.Count(x)", "V: Application.Sum(Array(x, 1))", 'V: Application.IsError(x)', 'V: Application.Match(x, Array(1, 2), 0)', "V: WorksheetFunction.Round(x, 1)", "S: Join(Array(1, 2), x)", "N: UBound(Array(x, x))")
def GL(e): return f'S: w.Range("C3:F9").{e}.Address(False, False)'
T("TLineText", "lt_named", "Dim w As Object", 'Set w = Sheets("ShA")', *[GL(e) for e in ('Rows("1:2")', 'Rows("2")', 'Rows("3:2")', 'Columns("A")', 'Columns("B:C")', 'Columns("C:B")', 'Columns("1")', 'Columns("1:2")', 'Rows("A")', 'Rows("$1:$2")', 'Columns("$A:$B")', 'Rows(" 2 ")', 'Rows("0")', 'Columns("a")', 'Rows("2:20")')])
T("TLineText", "lt_items", "Dim w As Object", 'Set w = Sheets("ShA")', GL('Rows("1:2").Rows(2)'), 'N: w.Range("C3:F9").Rows("1:2").Count', 'N: w.Range("C3:F9").Columns("B:C").Count', GL('Rows("2:3").Cells(1, 1)'), GL('EntireRow.Rows("1:2")'), GL('Rows.Item("1:2")'), GL('Columns.Item("B")'), GL("Rows.Item(2)"), GL("Columns.Item(3)"), GL("Rows(2).Item(1)"), GL("Item(2)"), GL("Item(2, 3)"), GL('Item(2, "B")'), 'S: w.Range("A1:B2,D4:E9").Rows("1:2").Address(False, False)', 'S: w.Range("A1:B2,D4:E9").Columns("B").Address(False, False)')
T("TLineText", "lt_sheet", "Dim w As Object", 'Set w = Sheets("ShA")', *[f"S: w.{e}.Address(False, False)" for e in ('Rows("2")', 'Rows("3:2")', 'Columns("C:B")', 'Columns("2")', 'Rows.Rows("2:3")', 'Columns.Columns("B")', "Rows.Item(3)", 'Columns.Item("C:D")', 'Rows("A")', 'Rows("1048577")', 'Columns("XFE")', 'Columns("")', 'Rows("2:4").Columns("B")', "Cells.Rows(2)", 'Cells.Item(2, "C")')])
T("TLineText", "lt_outside", "Dim w As Object, x As Object", 'Set w = Sheets("ShA")', *[f"S: w.{e}.Address(False, False)" for e in ('Rows("")', 'Columns("XFE:XFF")', 'Columns("A:XFE")', 'Columns("AAAA")', 'Range("C3:F9").Columns("XFE")', 'Range("C3:F9").Columns("")', 'Range("C3:F9").Rows("")', 'Columns(" B ")', 'Rows(x)', 'Columns(x)', 'Cells(x)', 'Range("C3:F9").Rows(x)', 'Range("C3:F9").Cells(x)', 'Cells(1, "XFE")', 'Cells(1, "")')])
T("TLineText", "lt_cells", "Dim w As Object", 'Set w = Sheets("ShA")', *[f"S: w.{e}.Address(False, False)" for e in ('Cells(1, "2")', 'Cells("2", 1)', 'Cells("A", 1)', 'Cells("3")', 'Cells(1, "$B")', 'Cells(1, " B")', 'Cells(1, "b")', "Cells(1, 2.5)", "Cells(1.5, 1)", 'Range("C3:F9").Cells(1, "2")', 'Cells(1, "AAAA")', 'Cells("", 1)', 'Rows("ABCD")', 'Rows(" 1:2 ")', 'Rows("A:B")')])


# ------------------------------------------------------------------------------- class modules, properties and own types
# The probe workbook's class modules, and the code of its first sheet (Out) and of ThisWorkbook. A module that Excel
# does not compile stops the recording at a dialog, so what VBA might not compile has a module of its own (at the end),
# and a mistake VBA tells while compiling is left to run time: the variable is declared As Object.
CLASSES = {}


def class_module(name, source, base="FCFB3D2A-A0FA-1068-A738-08002B3371B5", predeclared=False, exposed=False):
    CLASSES[name] = (f'Attribute VB_Name = "{name}"\nAttribute VB_Base = "0{{{base}}}"\nAttribute VB_GlobalNameSpace = False\n'
                     f"Attribute VB_Creatable = False\nAttribute VB_PredeclaredId = {predeclared}\nAttribute VB_Exposed = {exposed}\n"
                     f"Attribute VB_TemplateDerived = False\nAttribute VB_Customizable = {exposed}\n" + source)


class_module("KPerson", '''Option Explicit
Private mName As String
Public Age As Long
Public Boss As KPerson
Private mKids As Collection
Private mPal As KPerson
Private Sub Class_Initialize()
    mName = "nobody"
    Age = 1
    Set mKids = New Collection
End Sub
Public Property Get Name() As String
Attribute Name.VB_UserMemId = 0
    Name = mName
End Property
Public Property Let Name(ByVal newName As String)
    mName = newName
End Property
Public Property Get Upper() As String
    Upper = UCase(Me.Name)
End Property
Public Property Get Kids() As Collection
    Set Kids = mKids
End Property
Public Property Get Pal() As KPerson
    Set Pal = mPal
End Property
Public Property Set Pal(ByVal other As KPerson)
    Set mPal = other
End Property
Public Sub AddKid(ByVal who As String, Optional ByVal howOld As Long = 3)
    Dim kid As New KPerson
    kid.Name = who
    kid.Age = howOld
    Set kid.Boss = Me
    mKids.Add kid, who
End Sub
Public Function Greet(ByRef count As Long, Optional ByVal greeting As String = "Hello") As String
    count = count + 1
    Greet = greeting & " " & mName & count
End Function
Public Function Self() As KPerson
    Set Self = Me
End Function
Public Function Peek(ByVal other As KPerson) As String
    Peek = other.Whisper() & other.Upper
End Function
Friend Function Whisper() As String
    Whisper = "psst " & mName
End Function
Private Function Inner() As Long
    Inner = 5
End Function
''')
# no default member
class_module("KNode", '''Option Explicit
Public Value As Variant
Public NextOne As KNode
Public Data As Variant
Public Tag As String
Private hidden As Long
Public Sub Swap(lhs As Variant, rhs As Variant)
    Dim held As Variant
    held = lhs
    lhs = rhs
    rhs = held
End Sub
Public Sub AddTo(ByRef total As Long)
    total = total + 10
End Sub
Public Sub Renew(ByRef node As KNode)
    Set node = New KNode
    node.Tag = "renewed"
End Sub
Public Sub Lose(ByVal node As KNode)
    node.Tag = "seen"
    Set node = New KNode
    node.Tag = "lost"
End Sub
Public Function Divide(ByVal top As Double, ByVal below As Double) As Double
    Divide = -1
    Divide = top / below
End Function
Public Function Safe(ByVal below As Double) As String
    On Error GoTo Failed
    Safe = "ok" & 10 / below
    Exit Function
Failed:
    Safe = "err" & Err.Number
End Function
Public Sub Raise(ByVal code As Long)
    Err.Raise code, "KNode", "raised " & code
End Sub
Public Function Tally() As Long
    Static calls As Long
    calls = calls + 1
    Tally = calls
End Function
Public Function Bump() As Long
    hidden = hidden + 1
    Bump = hidden
End Function
Public Function CountOf(ParamArray items() As Variant) As Long
    CountOf = UBound(items) + 1
End Function
Public Function Pair(ByVal one As Long, Optional ByVal two As Variant) As String
    Pair = one & "/" & IIf(IsMissing(two), "none", two)
End Function
''')
class_module("KMade", '''Option Explicit
Public Number As Long
Private Sub Class_Initialize()
    MadeCount = MadeCount + 1
    Number = MadeCount
End Sub
Public Property Get Fixed() As Long
    Fixed = 7
End Property
''')
class_module("KFussy", '''Option Explicit
Public Size As Long
Private Sub Class_Initialize()
    Size = 5
    Err.Raise 1234, "KFussy", "will not start"
End Sub
''')
class_module("KShared", '''Option Explicit
Public Hits As Long
Private Sub Class_Initialize()
    Hits = 100
End Sub
Public Function Hit() As Long
    Hits = Hits + 1
    Hit = Hits
End Function
''', predeclared=True)
class_module("KRoster", '''Option Explicit
Private nodes As Collection
Private notes As String
Private Sub Class_Initialize()
    Set nodes = New Collection
End Sub
Private Sub Class_Terminate()
    Set nodes = Nothing
End Sub
Public Property Get Item(ByVal key As Variant) As KNode
Attribute Item.VB_UserMemId = 0
    Set Item = nodes(key)
End Property
Public Property Set Item(ByVal key As Variant, ByVal node As KNode)
    nodes.Add node, CStr(key)
End Property
Public Property Get Count() As Long
    Count = nodes.Count
End Property
Public Property Get Note(ByVal para As Long, ByVal part As Long) As String
    Note = para & "." & part & notes
End Property
Public Property Let Note(ByVal para As Long, ByVal part As Long, ByVal text As String)
    notes = notes & "[" & para & "." & part & text & "]"
End Property
''')
class_module("KNotes", '''Option Explicit
Private notes As String
Public Property Get Note(ByVal para As Long, Optional ByVal part As Long = 1) As String
    Note = para & "." & part & notes
End Property
Public Property Let Note(ByVal para As Long, Optional ByVal part As Long = 1, ByVal text As String)
    notes = notes & "[" & para & "." & part & text & "]"
End Property
''')
# one property of each kind of value, for what an assignment to it runs
class_module("KBox", '''Option Explicit
Public Trace As String
Public Plain As Variant
Private held As Variant
Private limited As Long
Public Property Get Content() As Variant
    Trace = Trace & "G"
    If IsObject(held) Then Set Content = held Else Content = held
End Property
Public Property Let Content(ByVal given As Variant)
    Trace = Trace & "L"
    held = given
End Property
Public Property Set Content(ByVal given As Variant)
    Trace = Trace & "S"
    Set held = given
End Property
Public Property Get Limit() As Long
    Limit = limited
End Property
Public Property Let Limit(ByVal given As Long)
    limited = 1
    If given < 0 Then Err.Raise 1001, "KBox", "negative"
    limited = given
End Property
Public Property Let Secret(ByVal given As Long)
    limited = given * 2
End Property
Public Property Get Twice(ByVal n As Long) As Long
    Twice = n * 2
End Property
Public Property Get Cell() As Range
    Set Cell = ThisWorkbook.Worksheets("CollData").Range("G1")
End Property
Public Property Let Doubled(given As Long)
    given = given * 2
    limited = given
End Property
Public Property Get Early() As String
    Early = "before"
    Exit Property
    Early = "after"
End Property
''')
# a class that keeps its values in a Type of its own
class_module("KState", '''Option Explicit
Private Type TState
    Title As String
    Marks(1 To 3) As Long
    Total As Long
End Type
Private this As TState
Private before As TState
Public Sub Mark(ByVal place As Long, ByVal points As Long)
    before = this
    this.Marks(place) = points
    this.Total = this.Total + points
End Sub
Public Sub Undo()
    this = before
End Sub
Public Property Get Report() As String
    With this
        Report = .Title & ":" & .Marks(1) & "," & .Marks(2) & "," & .Marks(3) & "=" & .Total
    End With
End Property
Public Property Let Title(ByVal text As String)
    this.Title = text
End Property
''')
class_module("Sheet1", '''Option Explicit
Private mArea As Long
Public Property Get Area() As Long
    Area = mArea + 1
End Property
Public Property Let Area(ByVal given As Long)
    mArea = given
End Property
Public Property Get Title() As String
    Title = Me.Name & "!"
End Property
Public Function Grown(ByRef given As Long) As Long
    given = given + 1
    Grown = given * 2
End Function
Public Sub SetArea(ByVal given As Long, Optional ByVal more As Long = 1)
    mArea = given + more
End Sub
''', base="00020820-0000-0000-C000-000000000046", predeclared=True, exposed=True)
class_module("ThisWorkbook", '''Option Explicit
Private mTotal As Long
Public Property Get Total() As Long
    Total = mTotal
End Property
Public Property Let Total(ByVal given As Long)
    mTotal = given * 2
End Property
''', base="00020819-0000-0000-C000-000000000046", predeclared=True, exposed=True)

MODULE_HEADERS["TClass"] = '''Option Explicit
Public MadeCount As Long
Private keeper As KNode

Function NewNode(ByVal tagged As String) As KNode
    Set NewNode = New KNode
    NewNode.Tag = tagged
End Function

Sub RetagIt(ByVal node As KNode, ByVal tagged As String)
    node.Tag = tagged
End Sub

Sub SwapNodes(ByRef one As KNode, ByRef two As KNode)
    Dim held As KNode
    Set held = one
    Set one = two
    Set two = held
End Sub

Function Kept() As KNode
    If keeper Is Nothing Then Set keeper = NewNode("kept")
    Set Kept = keeper
End Function

Function Tried(ByVal node As KNode) As String
    On Error GoTo Failed
    Tried = "x" & node.Divide(1, 0)
    Exit Function
Failed:
    Tried = "caught" & Err.Number
End Function

Sub AddOne(ByRef n As Long)
    n = n + 1
End Sub
'''
T("TClass", "cl_basic", "Dim p As KPerson, q As KPerson, n As Long", "Set p = New KPerson", "S: p.Name & p.Age", 'p.Name = "Ann"', "p.Age = 41",
  "S: p.Name & p.Age & p.Upper", "n = 10", "S: p.Greet(n)", "N: n", 'S: p.Greet(n, "Hi")', 'S: p.Greet(greeting:="Yo", count:=n)', "N: n",
  "p.AddKid \"Bo\"", 'p.AddKid "Cy", 7', "N: p.Kids.Count", "S: p.Kids(2).Name & p.Kids(\"Bo\").Age & p.Kids(1).Boss.Name", "Set q = p",
  'q.Name = "Zed"', "S: p.Name", "Set q = New KPerson", "S: p.Name & q.Name", "S: p.Peek(q)", "S: p.Self.Self.Name", 'S: p.Whisper()')
T("TClass", "cl_ident", "Dim p As KPerson, q As KPerson, o As Object, v As Variant", "V: p Is Nothing", "Set p = New KPerson", "Set q = p", "V: p Is q",
  "Set o = New KPerson", "V: o Is p", "S: TypeName(p) & TypeName(o) & TypeName(v)", "V: TypeOf o Is KPerson", "V: TypeOf o Is KNode", "V: TypeOf p Is Object",
  "Set v = p", "V: IsObject(v)", "S: TypeName(v)", "Set o = New Collection", "V: TypeOf o Is KPerson", "V: TypeOf o Is Collection", "Set q = Nothing",
  "V: q Is Nothing", "V: p Is Nothing", "S: TypeName(q)", 'Set o = ThisWorkbook.Worksheets(1)', "V: TypeOf o Is Worksheet")
# Dim As New: made when it is used, and again after Set ... = Nothing
T("TClass", "cl_new", "Dim m As New KMade, i As Long, held As KMade, text As String", "MadeCount = 0", "N: MadeCount", "V: m Is Nothing", "N: MadeCount",
  "N: m.Number", "Set m = Nothing", "N: MadeCount", "N: m.Number", "Set held = m", "Set m = Nothing", "N: held.Number + m.Number", "For i = 1 To 3",
  "Dim each1 As New KMade", "text = text & each1.Number", "Next i", "S: text", "With New KMade", "N: .Number", "N: .Fixed + .Number", "End With", "N: MadeCount")
T("TClass", "cl_late", 'Dim o As Object, x As Variant', "Set o = New KPerson", *told("x = o.Missing"), *told("o.Missing 5"), *told("o.Missing = 5"),
  *told("x = o.Inner"), *told("x = o.mName"), *told("x = o.Whisper"), *told('o.Upper = "x"'), *told("Set o.Upper = o"), *told("Set o.Missing = o"),
  'o.Name = "late"', "S: o.Name & o.UPPER & o.age", "x = o.AddKid(\"Bo\")", "S: TypeName(x)", "N: o.Kids.Count")
T("TClass", "cl_args", "Dim o As Object, x As Variant, n As Long", "Set o = New KNode", *told("x = o.Divide(1)"), *told("x = o.Divide()"),
  *told("x = o.Divide(1, 2, 3)"), *told("x = o.Divide(1, wrong:=2)"), *told('x = o.Divide("a", 2)'), "V: o.Divide(below:=4, top:=1)",
  "S: o.Pair(1)", "S: o.Pair(1, 2)", 'S: o.Pair(two:="b", one:=3)', "N: o.CountOf()", "N: o.CountOf(1, 2, 3)", *told("x = o.Pair(, 2)"))
# an argument for a member that takes none: is it for what the member gives?
T("TClass", "cl_extra", "Dim o As Object, x As Variant, p As New KPerson", "Set o = p", 'p.AddKid "Bo"', "S: p.Kids(1).Name", "S: p.Kids.Item(1).Name", *told("x = o.Kids(1).Name"), "V: x", "S: o.Kids.Item(1).Name",
  "x = 5", *told('x = o.Kids("Bo").Age'), "S: x", "Set o = New KNode", *told("x = o.Bump(1)"), *told("x = o.Tag(1)"), *told("o.Tally 1"), "o.Data = Array(1, 2, 3)", *told("x = o.Data(1)"), "V: x", "x = o.Data", "V: x(1)")
T("TClass", "cl_byref", "Dim node As New KNode, o As Object, x As Variant, y As Variant, n As Long, list(1 To 2) As Variant", "x = 1", "y = 2",
  "node.Swap x, y", 'S: x & y', "node.Swap x, (y)", 'S: x & y', "x = 3", "y = 4", "Set o = node", "o.Swap x, y", "S: x & y", "Call o.Swap(x, (y))", "S: x & y",
  "node.AddTo n", "N: n", "o.AddTo n", "N: n", "node.AddTo (n)", "N: n", "list(1) = 5", "list(2) = 6", "node.Swap list(1), list(2)", "S: list(1) & list(2)",
  "o.Swap list(1), list(2)", "S: list(1) & list(2)", 'node.Value = "v"', "x = 9", "node.Swap node.Value, x", "S: node.Value & x",
  "o.Swap rhs:=x, lhs:=y", "S: x & y")
T("TClass", "cl_objarg", "Dim one As KNode, two As KNode, o As Object, held As KNode, n As Long", 'Set one = NewNode("one")', 'Set two = NewNode("two")',
  'RetagIt one, "changed"', "S: one.Tag", "SwapNodes one, two", "S: one.Tag & two.Tag", "one.Lose two", "S: two.Tag", "Set held = two", "one.Renew two",
  "S: two.Tag & held.Tag", "Set o = one", "o.Renew held", "S: held.Tag", "o.Lose held", "S: held.Tag", "SwapNodes one.NextOne, two", "V: one.NextOne Is Nothing",
  "S: two Is Nothing", "S: Kept().Tag", 'Kept.Tag = "again"', "S: Kept.Tag", "Set o = New Collection", *told('RetagIt o, "x"'), "n = 5", "AddOne n",
  "one.AddTo n", "N: n")
# an error that leaves a method unhandled reaches whoever called it
T("TClass", "cl_errs", "Dim node As New KNode, x As Variant, o As Object", "x = 5", *told("x = node.Divide(1, 0)"), "V: x", *told("node.Raise 1000"),
  *told("node.Raise vbObjectError + 7"), "S: node.Safe(0) & node.Safe(5)", "N: Err.Number", "X: Tried(node)", *told("x = o.Tag"), *told("x = Tried(Nothing)"),
  *told('node.Value = 1 / 0'), "V: node.Value", *told("node.NextOne.Tag = 5"), "Err.Clear", "node.Raise 13", "X: Err.Number", "X: node.Safe(0) & Err.Number")
T("TClass", "cl_default", "Dim p As New KPerson, o As Object, x As Variant, c As New Collection", 'p.Name = "Ann"', "Set o = p", 'S: p & "!"', "x = p", "V: x",
  'V: p = "Ann"', 'o = "Bea"', "S: p.Name", "S: UCase(o)", "c.Add p", "S: c(1)", "S: TypeName(c(1))", "N: VarType(o)", "V: IsEmpty(o)", "V: IsNumeric(o)",
  f"{S('G1', 'CollData')}.Value = p", f"V: {S('G1', 'CollData')}.Value", "Set x = p", "S: x", 'x = "text"', "V: x", "S: p.Name")
T("TClass", "cl_nodefault", "Dim o As Object, x As Variant, r As New KRoster", "Set o = New KNode", *told("x = o"), *told("o = 5"), *told("x = o(1)"),
  *told("o(1) = 5"), *told('x = o & "a"'), *told("x = (o = 5)"), "N: VarType(o)", "V: IsEmpty(o)", *told("x = CStr(o)"), *told(f"{S('G2', 'CollData')}.Value = o"),
  "Set o = r", *told("x = o"), *told("o = 5"), "N: VarType(o)")
T("TClass", "cl_array", "Dim team(1 To 3) As KPerson, more() As KPerson, i As Long, o As Object, x As Variant", "V: team(1) Is Nothing",
  "For i = 1 To 3", "Set team(i) = New KPerson", 'team(i).Name = "T" & i', "Next i", "S: team(1) & team(2).Name & team(3).Upper", "S: TypeName(team)",
  "ReDim more(1)", "Set more(0) = team(2)", "ReDim Preserve more(2)", "S: more(0).Name", "V: more(2) Is Nothing", *told('more(1).Name = "x"'),
  "Set o = New KNode", *told("Set more(1) = o"), "x = team", 'x(1).Name = "shared"', "S: team(1).Name",
  "Erase team", "V: team(1) Is Nothing", 'more(0) = "let"', "S: more(0).Name", "N: UBound(more)")
T("TClass", "cl_arraynew", "Dim crew(1 To 2) As New KMade", "MadeCount = 0", "N: crew(2).Number", "N: crew(1).Number", "N: crew(2).Number")
T("TClass", "cl_coll", "Dim c As New Collection, node As KNode, v As Variant, i As Long, text As String", f"{S('G3', 'CollData')}.Value = 12", "For i = 1 To 3", "Set node = New KNode", "node.Value = i * 10",
  "c.Add node, CStr(i)", "Next i", "N: c(2).Value", 'c("3").Value = 99', "N: node.Value", "For Each node In c", "text = text & node.Value & \",\"", "Next node", "S: text",
  "V: node Is Nothing", "For Each v In c", "v.Tag = \"t\" & v.Value", "Next v", "S: c(1).Tag & c(3).Tag", "Set c(1).NextOne = c(2)", "S: c(1).NextOne.Tag",
  "Set c(1).NextOne.NextOne = c(1)", "V: c(1).NextOne.NextOne Is c(1)", "c.Remove 1", "S: c(1).NextOne.Tag", 'c(1).Data = Array(1, 2, 3)', "N: c(1).Data(1)",
  "N: UBound(c(1).Data)", f"Set c(1).Data = {S('G3', 'CollData')}", "S: TypeName(c(1).Data)", f"c(1).Data = {S('G3', 'CollData')}", "S: TypeName(c(1).Data)")
T("TClass", "cl_init", "Dim f As KFussy, g As New KFussy, x As Variant", *told("Set f = New KFussy"), "V: f Is Nothing", *told("x = g.Size"), *told("x = g.Size"),
  *told("x = f.Size"), "S: KShared.Hit & KShared.Hits & KShared.Hit")
T("TClass", "cl_shared", "Dim s As KShared", "KShared.Hits = 5", "N: KShared.Hit", "Set s = New KShared", "N: s.Hits", "Set s = KShared", "s.Hits = 50", "N: KShared.Hits",
  "V: s Is KShared", "S: TypeName(KShared)", "V: KShared Is Nothing")
T("TClass", "cl_own", "Dim one As New KNode, two As New KNode, r As New KRoster, state As New KState", "S: one.Bump & one.Bump & two.Bump & one.Bump",
  "S: one.Tally & one.Tally & two.Tally & one.Tally", "Set one = Nothing", "S: one.Bump & one.Tally", 'state.Title = "T"', "state.Mark 1, 5", "state.Mark 3, 7", "S: state.Report",
  "state.Undo", "S: state.Report", 'Set r("a") = NewNode("first")', 'Set r.Item("b") = NewNode("second")', "N: r.Count", 'S: r("b").Tag & r(1).Tag & r.Item(2).Tag',
  'r("a").Tag = "new"', "S: r(1).Tag", "E: state.Mark 4, 1", "S: state.Report")
T("TClass", "cl_wrong", "Dim p As KPerson, node As KNode, o As Object, v As Variant", "Set o = New KNode", *told("Set p = o"), "V: p Is Nothing", "Set v = o", *told("Set p = v"), "Set node = v",
  "V: node Is o", "Set o = Nothing", *told("Set p = o"), "v = 5", *told("Set p = v"), *told("Set o = v"), "Set o = New KPerson", *told("Set node.NextOne = o"), *told("Set o.Boss = v"),
  "Set v = New KNode", *told("Set o.Boss = v"), "V: o.Boss Is Nothing", *told("V = TypeOf node Is KNode And TypeOf p Is KPerson"), "Set v = Nothing", *told("v = v.Tag"))
# a public variable that holds an array, and an element of it given a value from outside
T("TClass", "cl_inside", "Dim o As Object", "Set o = New KNode", "o.Data = Array(1, 2, 3)", *told("o.Data(0) = 9"), "V: o.Data(0)", "V: o.Data(2)")
T("TClass", "cl_settext", "Dim o As Object", "Set o = New KNode", 'o.Tag = "t"', *told("Set o.Tag = o"), "S: o.Tag")

MODULE_HEADERS["TProp"] = '''Option Explicit
Private mSpeed As Double
Private slots(1 To 3) As Variant
Private trace As String

Public Property Get Speed() As Double
    Speed = mSpeed
    If mSpeed > 5 Then Exit Property
    Speed = Speed + 0.5
End Property
Public Property Let Speed(ByVal given As Double)
    mSpeed = given
End Property
Property Get Slot(ByVal i As Long) As Variant
    If IsObject(slots(i)) Then Set Slot = slots(i) Else Slot = slots(i)
End Property
Property Let Slot(ByVal i As Long, ByVal given As Variant)
    trace = trace & "L" & i
    slots(i) = given
End Property
Property Set Slot(ByVal i As Long, ByVal given As Variant)
    trace = trace & "S" & i
    Set slots(i) = given
End Property
Property Get Letters() As String()
    Letters = Split("a,b,c", ",")
End Property
Private Property Get Hidden() As Long
    Static calls As Long
    calls = calls + 1
    Hidden = calls
End Property
Property Let Raised(given As Long)
    given = given + 100
    trace = trace & "R" & given
End Property
Function Told(ByVal n As Long) As Long
    trace = trace & n
    Told = n
End Function
'''
T("TProp", "po_basic", "Speed = 2", "N: Speed", "N: Speed * 2", "Speed = 8", "N: Speed", "TProp.Speed = Speed + 1", "N: TProp.Speed", "E: Speed = \"x\"", "N: Speed", "N: Hidden + Hidden",
  "N: UBound(Letters)", "S: Join(Letters, \"-\")", "S: Letters()(1)")
T("TProp", "po_slots", "Dim x As Variant", f"{S('G3', 'CollData')}.Value = 12", 'trace = ""', 'Slot(1) = "one"', "Set Slot(2) = New Collection", "Slot(2).Add 5", "S: Slot(1)", "N: Slot(2).Count", "V: Slot(3)", "S: trace",
  f"Set Slot(3) = {S('G3', 'CollData')}", "S: TypeName(Slot(3))", "S: Slot(3).Address", "E: Slot(4) = 1", "E: x = Slot(0)",
  "S: trace", "TProp.Slot(1) = 7", "N: TProp.Slot(1) + 1")
# the value is worked out before what stands left of the =
T("TProp", "po_order", "Dim list(1 To 3) As Variant, n As Long, o As Object", 'trace = ""', "Slot(Told(1)) = Told(2)", "S: trace", 'trace = ""', "list(Told(1)) = Told(2)", "S: trace", 'trace = ""',
  "Set o = New KRoster", 'o.Note(Told(1), Told(3)) = Told(2)', "S: trace", 'trace = ""', "n = 5", "Raised = n", "N: n", "S: trace", "Dim box As New KBox", "box.Doubled = n", "N: n", "N: box.Limit",
  "Set o = box", "o.Doubled = n", "N: n")
T("TProp", "po_modules", "Dim o As Object", "ThisWorkbook.Total = 5", "N: ThisWorkbook.Total", "Sheet1.Area = 3", "N: Sheet1.Area", "S: Sheet1.Title", "Sheet1.Area = Sheet1.Area + ThisWorkbook.Total",
  "N: Sheet1.Area")
T("TProp", "po_kinds", "Dim box As New KBox, x As Variant", f"{S('G3', 'CollData')}.Value = 12", 'box.Trace = ""', "box.Content = 5", "x = box.Content", "S: box.Trace", "Set box.Content = New Collection", "S: TypeName(box.Content)",
  "S: box.Trace", "box.Content.Add 3", "N: box.Content.Count", "S: box.Trace", f"box.Content = {S('G3', 'CollData')}.Value", "V: box.Content", "Set box.Plain = New Collection", "S: TypeName(box.Plain)",
  "box.Plain = 4", "V: box.Plain", "S: box.Early", "box.Secret = 4", "N: box.Limit", "N: box.Twice(6)")
T("TProp", "po_errs", "Dim box As New KBox, o As Object, x As Variant", "Set o = box", "box.Limit = 9", *told("box.Limit = -1"), "N: box.Limit", *told('o.Limit = "abc"'), *told("o.Twice = 5"), *told("o.Twice(1) = 5"),
  *told("x = o.Twice"), *told("x = o.Secret"), *told("Set o.Limit = o"), *told("Set o.Early = o"), *told('o.Early = "x"'), *told("x = o.Limit(1)"), *told("o.Limit(1) = 5"), "o.Cell = 77",
  f"N: {S('G1', 'CollData')}.Value")
T("TProp", "po_args", "Dim r As New KRoster, o As Object", 'r.Note(5, 6) = "y"', "S: r.Note(8, 9)", "Set o = r", 'o.Note(2, 3) = "w"',
  "S: o.Note(2, 3)", *told('o.Note = "v"'), *told('o.Note(1) = "v"'), *told('o.Note(1, 2, 3) = "v"'), "S: r.Note(part:=2, para:=1)",
  "Set o(\"k\") = New KNode", 'o("k").Tag = "t"', "S: o(\"k\").Tag & o.Item(1).Tag & o.Count", *told('o("k") = 5'))
# an object given to a Property Let without Set, where the parameter is a Variant; and what a sheet's own property is
# through a variable that holds the sheet
T("TProp", "po_object", "Dim o As Object, box As New KBox", f"{S('G3', 'CollData')}.Value = 12", "Set o = New KBox", f"o.Content = {S('G3', 'CollData')}", "S: o.Trace", "S: TypeName(o.Content)", f"box.Content = {S('G3', 'CollData')}",
  "S: box.Trace", "S: TypeName(box.Content)", 'trace = ""', f"Slot(3) = {S('G3', 'CollData')}", "S: TypeName(Slot(3))", "S: trace")
T("TProp", "po_nodefault", "Dim o As Object", "Set o = New KBox", *told("o.Content = New KNode"), "S: o.Trace")
T("TProp", "po_sheet", "Dim o As Object", "Sheet1.Area = 3", "Set o = ThisWorkbook.Worksheets(1)", *told("o.Area = 8"), "N: Sheet1.Area", "N: o.Area")

MODULE_HEADERS["TType"] = '''Option Explicit
Public Const WIDE As Long = 4
Public Type TPoint
    X As Double
    Y As Double
End Type
Public Type TShape
    Label As String
    Code As String * 5
    Pad As String * WIDE
    Corners(1 To 3) As TPoint
    Tags() As String
    Centre As TPoint
    Made As Date
    Ready As Boolean
    Extra As Variant
    Parts As Collection
    Count As Integer
End Type
Private kept As TPoint
Private seenText As String
Private grid(1 To 2, 1 To 2) As TPoint

Function MakePoint(ByVal across As Double, ByVal down As Double) As TPoint
    MakePoint.X = across
    MakePoint.Y = down
End Function
Function MakeList(ByVal n As Long) As TPoint()
    Dim list() As TPoint, i As Long
    ReDim list(1 To n)
    For i = 1 To n
        list(i).X = i
    Next i
    MakeList = list
End Function
Sub ShiftIt(p As TPoint, ByVal by As Double)
    p.X = p.X + by
End Sub
Sub TwiceIt(ByRef n As Double)
    n = n * 2
End Sub
Sub GrowIt(list() As TPoint)
    ReDim Preserve list(1 To UBound(list) + 1)
    list(UBound(list)).X = 99
End Sub
Sub FillIt(list() As String)
    list(0) = "filled"
End Sub
Function Steps() As Double
    Static at As TPoint
    at.X = at.X + 1
    Steps = at.X
End Function
Sub Lengthen(ByRef text As String)
    text = text & "xyz"
    seenText = text
End Sub
Function Told2(ByVal n As Long) As Long
    seenText = seenText & n
    Told2 = n
End Function
'''
T("TType", "ty_basic", "Dim a As TPoint, b As TPoint", "N: a.X", "a.X = 1.5", "a.Y = 2", "b = a", "b.X = 7", 'S: a.X & "," & b.X & "," & b.Y', "kept.X = 3", "a = kept", "kept.X = 4", 'S: a.X & "," & kept.X',
  "b = MakePoint(5, 6)", 'S: b.X & "," & b.Y', "ShiftIt a, 10", "N: a.X", "TwiceIt a.X", "N: a.X", "TwiceIt (a.X)", "N: a.X", "S: Steps & Steps & Steps", "a = a", "N: a.X")
T("TType", "ty_fields", "Dim s As TShape", "S: s.Label", "V: s.Made", "V: s.Ready", "V: s.Extra", "V: s.Parts Is Nothing", "V: s.Count", 'S: TypeName(s.Tags) & TypeName(s.Count)', "s.Count = 2.5", "N: s.Count",
  "E: s.Count = 40000", 'E: s.Count = "abc"', "N: s.Count", 's.Made = "2024-01-05"', "V: s.Made", "E: s.Parts.Add 1", "N: UBound(s.Corners)")
T("TType", "ty_nested", "Dim s As TShape, t As TShape, a As TPoint, i As Long", "a.X = 1", "a.Y = 2", "s.Corners(2) = a", "s.Corners(2).Y = 5", "s.Centre = MakePoint(3, 4)", "ReDim s.Tags(2)", 's.Tags(1) = "one"', "t = s",
  "t.Corners(2).X = 100", 't.Tags(1) = "changed"', "t.Centre.X = 200", 'S: s.Corners(2).X & "," & s.Corners(2).Y & "," & a.Y & "," & s.Tags(1) & "," & s.Centre.X',
  'S: t.Corners(2).X & "," & t.Tags(1) & "," & t.Centre.X', "ShiftIt s.Corners(2), 10", "TwiceIt s.Corners(2).Y", 'S: s.Corners(2).X & "," & s.Corners(2).Y', "FillIt s.Tags", "S: s.Tags(0) & t.Tags(0)",
  "ReDim Preserve s.Tags(4)", 'S: UBound(s.Tags) & s.Tags(1) & UBound(t.Tags)', "Erase s.Tags", "E: i = UBound(s.Tags)", "Erase s.Corners", "N: s.Corners(2).X", "E: s.Corners(4).X = 1", "a = s.Corners(1)", "a.X = 6",
  "N: s.Corners(1).X", "N: t.Corners(2).X")
T("TType", "ty_lists", "Dim list() As TPoint, other() As TPoint, i As Long, total As Double", "ReDim list(1 To 2)", "list(1) = MakePoint(1, 2)", "list(2).X = 4", "GrowIt list", 'S: UBound(list) & "," & list(1).Y & "," & list(3).X',
  "other = list", "other(1).X = 50", 'S: list(1).X & "," & other(1).X & "," & UBound(other)', "other = MakeList(4)", 'S: UBound(other) & "," & other(4).X', "list(2) = other(4)", "other(4).X = 0", "N: list(2).X", "ReDim Preserve list(1 To 5)",
  'S: list(3).X & "," & list(5).X', "ReDim list(1 To 2)", "N: list(1).X", "For i = LBound(other) To UBound(other)", "total = total + other(i).X", "Next i", "N: total", "grid(1, 2).X = 8", "grid(2, 1) = grid(1, 2)",
  'S: grid(2, 1).X & "," & grid(2, 2).X', "E: list(3).X = 1", "Erase list", "E: i = UBound(list)", "Erase grid", "N: grid(1, 2).X")
T("TType", "ty_with", "Dim s As TShape, list(1 To 2) As TPoint, i As Long", "i = 1", "With list(i)", ".X = 8", "i = 2", ".Y = .X + 1", "ShiftIt list(1), 1", 'S: .X & "," & .Y', "End With", 'S: list(1).X & "," & list(1).Y & "," & list(2).Y', "With s",
  '.Label = "L"', '.Code = "abc"', "With .Centre", ".X = .X + 1", "End With", ".Corners(2).X = 3", "ReDim .Tags(1)", '.Tags(1) = "t"', "S: .Label & .Code & .Centre.X & .Corners(2).X & .Tags(1)", ".Label = .Label & .Code", "S: .Label & \"|\"", "End With",
  "With list(2)", "list(2) = list(1)", "N: .X", "End With")
T("TType", "ty_objects", "Dim s As TShape, t As TShape", f"{S('G3', 'CollData')}.Value = 12", "Set s.Parts = New Collection", "s.Parts.Add 5", "t = s", "t.Parts.Add 6", "N: s.Parts.Count", "V: s.Parts Is t.Parts", "Set t.Parts = Nothing", "N: s.Parts.Count", "s.Extra = Array(1, 2)",
  "s.Extra(0) = 9", "t = s", "t.Extra(0) = 10", 'S: s.Extra(0) & "," & t.Extra(0)', "Set s.Extra = New KNode", 's.Extra.Tag = "node"', "t = s", 't.Extra.Tag = "both"', "S: s.Extra.Tag", "S: TypeName(s.Extra)", "E: Set s.Parts = s.Extra",
  f"s.Extra = {S('G3', 'CollData')}", "S: TypeName(s.Extra)", f"Set s.Extra = {S('G3', 'CollData')}", "S: TypeName(s.Extra)", "N: t.Parts.Count")
# String * n: always n characters, cut or filled up
T("TType", "ty_text", "Dim s As TShape, word As String * 4, u As String", "N: Len(word)", "N: Asc(word)", "N: Len(s.Code) + Len(s.Pad)", "N: Asc(s.Pad)", 'word = "ab"', 'S: word & "|"', 'V: word = "ab"', 'V: word = "ab  "', 'word = "abcdefgh"', "S: word", "u = word",
  "N: Len(u)", 'word = ""', 'S: word & "|"', "s.Code = 12", 'S: s.Code & "|"', "S: TypeName(word) & VarType(s.Code)", 'S: Trim(s.Code) & "|" & UCase(word) & "|"', 'V: word = ""')
T("TType", "ty_textref", "Dim word As String * 4, s As TShape, words(1 To 2) As String * 3", 'word = "ab"', "Lengthen word", "S: seenText & \"|\"", 'S: word & "|"', 's.Code = "a"', "Lengthen s.Code", 'S: seenText & "|" & s.Code & "|"', 'Mid(word, 2, 1) = "Q"', 'S: word & "|"',
  "N: Len(words(1))", 'words(1) = "q"', 'S: words(1) & "|"', 'words(2) = "qwerty"', "S: words(2)")
T("TType", "ty_errors", "Dim a As TPoint, list(1 To 2) As TPoint, x As Variant", "a.X = 5", *told('a.X = "abc"'), "N: a.X", *told("a.X = 1 / 0"), "N: a.X", *told("x = list(3).X"), *told("list(0) = a"), 'a.Y = "2.5"', "N: a.Y", *told("a.X = Null"), 'seenText = ""',
  "list(Told2(1)).X = Told2(2)", "S: seenText")

# Not here, for Excel does not compile them: a module with MakePoint(5, 6).Y and With MakePoint(5, 6), one with
# (New KMade).Number, and a class whose NewEnum is As IUnknown, a type of a library this workbook does not refer to.
MODULE_HEADERS["TOptional"] = "Option Explicit\n"
T("TOptional", "po_optional", "Dim r As New KNotes, o As Object", 'r.Note(4) = "x"', "S: r.Note(4)", 'r.Note(5, 6) = "y"', "S: r.Note(8, 9)", "Set o = r", 'o.Note(1) = "z"', "S: o.Note(1)", 'o.Note(2, 3) = "w"', "S: o.Note(2, 3)")
T("TOptional", "po_named", "Dim r As New KNotes, o As Object", "Set o = r", 'r.Note(part:=2, para:=1) = "n"', "S: r.Note(1)", 'o.Note(part:=5, para:=6) = "m"', "S: o.Note(part:=3, para:=4)")
class_module("KWords", '''Option Explicit
Private words As Collection
Private Sub Class_Initialize()
    Set words = New Collection
    words.Add "one"
    words.Add "two"
End Sub
Public Property Get NewEnum() As Variant
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = words.[_NewEnum]
End Property
Public Sub Add(ByVal word As String)
    words.Add word
End Sub
''')
MODULE_HEADERS["TEach"] = "Option Explicit\n"
T("TEach", "ea_words", "Dim w As New KWords, x As Variant, y As Variant, text As String, o As Object", "For Each x In w", 'text = text & x & ","', "Next x", "S: text", 'w.Add "three"', 'text = ""',
  "For Each x In w", "For Each y In w", 'If x = y Then text = text & x & ","', "Next y", "Next x", "S: text", "Set o = w", 'text = ""', "For Each x In o", "text = text & x", "Next x", "S: text")
MODULE_HEADERS["TEach"] += '''
Function Walked(ByVal o As Object) As String
    Dim x As Variant
    On Error GoTo Failed
    For Each x In o
        Walked = Walked & "in"
    Next x
    Exit Function
Failed:
    Walked = Walked & Err.Number & "|" & Err.Description
    Resume Done
Done:
End Function
'''
T("TEach", "ea_none", "S: Walked(New KNode)", "S: Walked(New KRoster)", "S: Walked(New KWords)", "S: Walked(Nothing)")

# which comes first, the value or what stands left of the =, where a procedure runs on both sides
MODULE_HEADERS["TOrder"] = '''Option Explicit
Private seen As String
Function Noted(ByVal n As Long) As Long
    seen = seen & n
    Noted = n
End Function
Function NodeOf(ByVal n As Long) As KNode
    seen = seen & n
    Set NodeOf = New KNode
End Function
Function PointOf(ByVal n As Long) As TPoint
    seen = seen & n
    PointOf.X = n
End Function
'''
T("TOrder", "or_members", "Dim r As New KRoster, team(1 To 3) As New KNode, late(1 To 3) As Object, o As Object, c As New Collection", "Set late(1) = New KNode", "Set o = r", "r.Note(Noted(1), Noted(3)) = Noted(2)", "S: seen", 'seen = ""',
  "team(Noted(1)).Tag = Noted(2)", "S: seen", 'seen = ""', "late(Noted(1)).Tag = Noted(2)", "S: seen", 'seen = ""', "Set r.Item(Noted(1)) = NodeOf(2)", "S: seen", 'seen = ""', "Set o.Item(Noted(3)) = NodeOf(2)", "S: seen", 'seen = ""',
  "Set team(Noted(1)).NextOne = NodeOf(2)", "S: seen", 'seen = ""', "c.Add r", "c(Noted(1)).Note(Noted(3), Noted(4)) = Noted(2)", "S: seen")
T("TOrder", "or_lists", "Dim loose(1 To 3) As Variant, held As Variant, nodes(1 To 3) As KNode, spots(1 To 3) As TPoint, whole(1 To 3) As Long", "held = Array(5, 6, 7)", "held(Noted(1)) = Noted(2)", "S: seen", 'seen = ""',
  "Set loose(Noted(1)) = NodeOf(2)", "S: seen", 'seen = ""', "Set nodes(Noted(1)) = NodeOf(2)", "S: seen", 'seen = ""', "spots(Noted(1)) = PointOf(2)", "S: seen", 'seen = ""', "whole(Noted(1)) = Noted(2)", "S: seen", 'seen = ""',
  f"{S('G1', 'CollData').rpartition('.')[0]}.Cells(Noted(1), Noted(7)).Value = Noted(2)", "S: seen", 'seen = ""', f"{S('G1', 'CollData').rpartition('.')[0]}.Cells(Noted(1), Noted(7)) = Noted(2)", "S: seen", 'seen = ""')
# what a For Each leaves in its variable
MODULE_HEADERS["TLoopVar"] = "Option Explicit\n"
T("TLoopVar", "lv_after", "Dim cell As Range, ws As Worksheet, o As Object, v As Variant, node As KNode, c As New Collection, none As New Collection", f"For Each cell In {S('G1:G3', 'CollData')}", "Next cell", "V: cell Is Nothing",
  "For Each ws In ThisWorkbook.Worksheets", 'If ws.Name = "CollData" Then Exit For', "Next ws", "S: ws.Name", "For Each ws In ThisWorkbook.Worksheets", "Next ws", "V: ws Is Nothing", "For Each o In ThisWorkbook.Worksheets", "Next o", "V: o Is Nothing",
  "c.Add New KNode", "c.Add New KNode", "For Each v In c", "Next v", "S: TypeName(v)", "For Each v In Array(5, 6)", "Next v", "S: TypeName(v)", f"For Each v In {S('G1:G3', 'CollData')}", "Next v", "S: TypeName(v)", "For Each node In c", "Exit For", "Next node",
  "V: node Is c(1)", "For Each node In none", "Next node", "V: node Is Nothing", "v = 7", "For Each v In none", "Next v", "S: TypeName(v)", "For Each v In c", "Exit For", "Next v", "S: TypeName(v)")
T("TLoopVar", "lv_new", "Dim crew(1 To 2) As New KMade, more() As New KMade, kits(1) As New Collection", "MadeCount = 0", "V: crew(1) Is Nothing", "N: MadeCount",
  "ReDim more(1 To 2)", "N: more(2).Number", "ReDim Preserve more(1 To 3)", "N: more(2).Number", "N: more(3).Number", "Set more(2) = Nothing", "N: more(2).Number", "Erase crew", "N: crew(1).Number", "kits(1).Add 5", "N: kits(1).Count + kits(0).Count", "N: UBound(crew)")
T("TLoopVar", "lv_newall", "Dim crew(1 To 2) As New KMade, v As Variant, text As String", "MadeCount = 0", "For Each v In crew", "text = text & TypeName(v)", "Next v", "S: text", "N: MadeCount", "v = crew", "S: TypeName(v(1))", "N: MadeCount")
# an object given to a Property Let without Set, as the property finds it
class_module("KTaker", '''Option Explicit
Public Report As String
Public Data As Variant
Public Property Let Thing(ByVal given As Variant)
    Report = Report & "[" & IsObject(given) & TypeName(given) & "]"
End Property
''')
MODULE_HEADERS["TGiven"] = '''Option Explicit
Private report As String
Property Let Taken(ByVal given As Variant)
    report = report & "[" & IsObject(given) & TypeName(given) & "]"
End Property
'''
T("TGiven", "gi_object", "Dim t As New KTaker, o As Object, node As Object", f"{S('G3', 'CollData')}.Value = 12", "Set o = t", "Set node = New KNode", f"t.Thing = {S('G3', 'CollData')}", "S: t.Report", *told("t.Thing = node"), "S: t.Report", f"o.Thing = {S('G3', 'CollData')}", "S: t.Report",
  f"Taken = {S('G3', 'CollData')}", "S: report", *told("Taken = node"), "S: report")
# more of what an object found at run time answers, and one that no default member gives a value
T("TGiven", "gi_late", "Dim o As Object, x As Variant", "Set o = New KNode", *told("o.Bump = 5"), *told("Set o.Bump = o"), *told("o.Tag"), *told("x = IsNull(o)"), "V: x", *told("x = IsNumeric(o)"), "V: x", *told("x = IsDate(o)"), "V: x", *told("x = IsError(o)"), "V: x",
  "Set o = New KBox", *told("x = o.Secret(1)"), *told("o.Twice(1, 2) = 5"))
# an item of the array a public variable holds, in a module of its own should Excel not compile it
MODULE_HEADERS["TItem"] = "Option Explicit\n"
T("TItem", "it_public", "Dim t As New KTaker, x As Variant", "t.Data = Array(1, 2, 3)", *told("x = t.Data(1)"), "V: x", f"Set t.Data = {S('G3', 'CollData')}", "S: t.Data(1, 1).Address")
# Err once a procedure that dealt with an error is over
MODULE_HEADERS["TLeft"] = '''Option Explicit
Private zero As Long
Function Shrug() As Long
    On Error Resume Next
    Shrug = 1 / zero
End Function
Sub Calm()
    zero = 0
End Sub
Sub Ready()
    On Error GoTo Failed
    zero = 0
    Exit Sub
Failed:
    zero = 0
End Sub
Sub Ended()
    On Error GoTo Failed
    zero = 1 / zero
Failed:
End Sub
Sub Left1st()
    On Error GoTo Failed
    zero = 1 / zero
Failed:
    Exit Sub
End Sub
Sub Resumed()
    On Error GoTo Failed
    zero = 1 / zero
    Exit Sub
Failed:
    Resume Next
End Sub
Property Let Eased(ByVal given As Long)
    On Error GoTo Failed
    zero = 1 / zero
Failed:
End Property
'''
T("TLeft", "le_err", "Dim n As Long, x As Variant", "n = Shrug()", "X: Err.Number", "Err.Clear", "x = 1 / n", "Calm", "X: Err.Number", "x = 1 / n", "Ready", "X: Err.Number", "x = 1 / n", "Ended", "X: Err.Number", "x = 1 / n", "Left1st", "X: Err.Number",
  "x = 1 / n", "Resumed", "X: Err.Number", "x = 1 / n", "Eased = 5", "X: Err.Number", "x = 1 / n", "n = Shrug()", "X: Err.Number")
# a sheet's own procedures through a variable that holds the sheet
MODULE_HEADERS["TSheetOwn"] = "Option Explicit\n"
T("TSheetOwn", "so_late", "Dim o As Object, n As Long, x As Variant", "Set o = ThisWorkbook.Worksheets(1)", "n = 4", "N: o.Grown(n)", "N: n", "o.SetArea 5", "N: Sheet1.Area", "o.SetArea more:=3, given:=4", 'N: ThisWorkbook.Sheets("Out").Area', 'ThisWorkbook.Worksheets("Out").Area = 20', "N: Sheet1.Area",
  *told("x = o.Grown"), *told("x = o.Grown(1, 2)"), "S: o.Title")
T("TSheetOwn", "so_wrong", "Dim o As Object, x As Variant", "Set o = ThisWorkbook.Worksheets(1)", *told("x = o.Area(1)"), *told("o.Title = 5"), *told("x = o.mArea"), *told("o.Grown = 5"))
# what a number keeps when the division it was to take fails (TType ty_errors 4 has no answer from Excel)
MODULE_HEADERS["TDivide"] = '''Option Explicit
Function Halved(ByVal by As Double) As Double
    On Error Resume Next
    Halved = 5
    Halved = 1 / by
End Function
'''
T("TDivide", "dv_kept", "Dim d As Double, s As Single, n As Long, z As Double, v As Variant, list(1 To 2) As Double, p As TPoint", "d = 5", *told("d = 1 / z"), "S: CStr(d)", "V: d > 1E+300", "d = 5", "d = 1 / 0", "S: CStr(d)",
  "d = 5", "d = z / z", "S: CStr(d)", "d = 5", "d = n / n", "S: CStr(d)", "d = 5", "d = 1 / z + 1", "S: CStr(d)", "d = 5", "v = 0", "d = 1 / v", "S: CStr(d)", "s = 5", "s = 1 / z", "S: CStr(s)", "n = 5", "n = 1 / z", "N: n",
  "v = 5", "v = 1 / z", "S: CStr(v)", "list(1) = 5", "list(1) = 1 / z", "S: CStr(list(1))", "p.X = 5", "p.X = 1 / z", "S: CStr(p.X)", "S: CStr(Halved(0))")
T("TDivide", "dv_cell", "Dim d As Double, z As Double", f"{S('G2', 'CollData')}.Value = 7", "d = 5", "d = 1 / z", *told(f"{S('G2', 'CollData')}.Value = d"), f"S: {S('G2', 'CollData')}.Text", f"{S('G2', 'CollData')}.Value = 0", "d = 5", f"d = 1 / {S('G2', 'CollData')}.Value", "S: CStr(d)",
  "d = 5", "d = 1 / z", "S: CStr(d - d)", "V: d = d", *told("d = d + 1"), "S: CStr(d)")

# the same division inside something else, into other variables, and numbers too large (TDivide's macros go on from it)
MODULE_HEADERS["TDivideIn"] = '''Option Explicit
Dim mKept As Double
Public Const DwMost As Long = 9
Static Function Counted() As Long
    Dim n As Long
    n = n + 1
    Counted = n
End Function
Function HalfOf(ByVal given As Double) As Double
    HalfOf = given / 2
End Function
Function HalfRef(given As Double) As Double
    HalfRef = given / 2
End Function
Function NoneOf() As Double
    NoneOf = 0
End Function
Function State(ByVal d As Variant) As String
    State = IIf(d = 5, "kept", IIf(d > 1E+300, "endless", IIf(d < -1E+300, "minus", "other")))
End Function
Function InOwn(ByVal z As Double) As String
    Dim said As String
    On Error Resume Next
    said = OwnIs(z)
    InOwn = said & "/" & Err.Number
End Function
Function OwnIs(ByVal z As Double) As Double
    On Error Resume Next
    OwnIs = 5
    OwnIs = 1 / z
    mKept = IIf(OwnIs = 5, 1, IIf(OwnIs > 1E+300, 2, 3))
    OwnIs = 7
End Function
Function InStatic(ByVal z As Double) As String
    Static held As Double
    On Error Resume Next
    held = 5
    held = 1 / z
    InStatic = IIf(held = 5, "kept", IIf(held > 1E+300, "endless", "other"))
    Err.Clear
End Function
Sub IntoRef(target As Double, ByVal z As Double)
    On Error Resume Next
    target = 1 / z
End Sub
Function InModule(ByVal z As Double) As String
    On Error Resume Next
    mKept = 5
    mKept = 1 / z
    InModule = IIf(mKept = 5, "kept", IIf(mKept > 1E+300, "endless", "other"))
    Err.Clear
End Function
'''
def DV(name, *of, target="d"):
    asks = [line for e in of for line in (f"{target} = 5", f"{target} = {e}", f'S: IIf({target} = 5, "kept", IIf({target} > 1E+300, "endless", IIf({target} < -1E+300, "minus", "other")))')]
    T("TDivideIn", "dw_" + name, "Dim d As Double, z As Double, v As Variant, n As Long, c As Currency, b As Byte, i As Integer, w As Object, s As Single, t As Date, u As Double", 'Set w = Sheets("ShA")', "v = 1", "z = 0", "u = 1E+308", *asks, "w.Cells.Clear")
DV("inside", "Round(1 / z, 2)", "Abs(1 / z)", "CDbl(1 / z)", "Int(1 / z)", "Sqr(1 / z)", "IIf(z = 0, 0, 1 / z)", "IIf(True, 1 / z, 2)", "Val(1 / z)", "Fix(1 / z)", "HalfOf(1 / z)", "HalfRef(1 / z)", "(1 / z)", "CVar(1 / z)", "Round(z / z, 2)", "CSng(1 / z)")
DV("number", "Exp(1 / z)", "Log(1 / z)", "Sgn(1 / z)", "CLng(1 / z)", "CCur(1 / z)", "CStr(1 / z)", "Choose(1, 1 / z)", "Switch(True, 1 / z)", "Format(1 / z)", "Exp(-1 / z)")
DV("sheet", "WorksheetFunction.Round(1 / z, 2)", "Application.Sum(1 / z)", "WorksheetFunction.Max(1 / z, 1)", "1 / WorksheetFunction.Sum(w.Range(\"A1:A3\"))", "1 / Application.Sum(w.Range(\"A1:A3\"))", '1 / w.Range("A1").Value', 'w.Range("A1").Value / z', '1 / w.Range("A1").Column * (1 / z)', "1 / WorksheetFunction.Count(w.Range(\"A1:A3\"))", "Round(1 / WorksheetFunction.Sum(w.Range(\"A1:A3\")), 2)")
DV("sums", "1 / z + v", "v + 1 / z", "1 / z - 1 / z", "1 / -z", "-(1 / z)", "1 / z * 0", "100 * (1 / z)", "(1 / z) / 2", "2 / (1 / z)", "(1 / z) ^ 2", "1 / z ^ 2", "(1 / z) \\ 1", "1 / z * z", "z / z * 2", "-1 / z")
DV("by", '1 / CLng("0")', '1 / Len("")', "1 / CDbl(0)", "1 / (v - 1)", '1 / Val("x")', "1 / n", "1 / c", "1 / b", "1 / i", "1 / s", "1 / NoneOf()", "n / n", "c / c", "5 \\ n", "5 Mod n")
DV("large", "u * 10", "u + u", "u ^ 4", "Exp(u)", "-u * 10", "-u - u", "u / 0.01", "Sqr(-u)", "Log(z)", "(n + 100000) * 100000", "(z - 8) ^ 0.5", 'CDbl("x")', "z ^ -1", "u * 10 + 1", "Round(u * 10, 2)")
DV("single", "1 / z", "u", "u * 10", "CSng(u)", "1 / n", "1 / s", "Round(1 / z, 2)", "-1 / z", target="s")
DV("date", "1 / z", "1 / n", "Round(1 / z)", target="t")
DV("money", "1 / z", "1 / n", "u", target="c")
class_module("KHeld", """Option Explicit
Public Size As Double
Private mOwn As Double
Function OwnAfter(ByVal z As Double) As Double
    On Error Resume Next
    mOwn = 5
    mOwn = 1 / z
    OwnAfter = IIf(mOwn = 5, 1, IIf(mOwn > 1E+300, 2, 3))
    Size = 5
    Size = 1 / z
    OwnAfter = OwnAfter + IIf(Size = 5, 10, IIf(Size > 1E+300, 20, 30))
    Me.Size = 5
    Me.Size = 1 / z
    OwnAfter = OwnAfter + IIf(Size = 5, 100, IIf(Size > 1E+300, 200, 300))
    Err.Clear
End Function
""")
AFTER = 'S: IIf(e = 5, "kept", IIf(e > 1E+300, "endless", IIf(e < -1E+300, "minus", "other")))'
def DA(name, *lines):  # what follows, d holding an infinity
    asks = [line for e in lines for line in ("e = 5", f"E: e = {e}", AFTER)]
    T("TDivideIn", "dw_" + name, "Dim d As Double, z As Double, v As Variant, e As Double, u As Double, k As New KHeld, p As TPoint", "d = 1 / z", "u = 1E+308", "v = d", *asks)
DA("undefined", "d - d", "d * 0", "d / d")
DA("next", "d + 1", "z - d", "-d", "Int(d)", "Fix(d)")
DA("next2", "CDbl(d)", "Round(d, 2)", "d + d", "z / d", "d ^ 2", "IIf(True, d, 1)")
DA("mixed", "v + 1", "v - v", "v * 2", "d + v", "-v", "Abs(v)", "v")
DA("mixed2", "Int(v)", "1 / v", "v / 2", "Sqr(d)", "Exp(d)", "CSng(d)", "d * v")
T("TDivideIn", "dw_nan", "Dim d As Double, z As Double, e As Double, v As Variant, w As Object", 'Set w = Sheets("ShA")', "d = z / z", "Err.Clear", "V: d = d", "V: d <> d", "V: d <> 5", "V: d >= 5", "V: d <= 5", "V: d > 5", "V: Not (d < 5)", 'E: w.Range("A1").Value = d', 'S: w.Range("A1").Text', "E: e = d + 1", "V: e = 1", "E: v = d", "V: IsNumeric(d)", "V: 5 = d", "V: 5 < d", "w.Cells.Clear")
T("TDivideIn", "dw_fields", "Dim z As Double, k As New KHeld, p As TPoint, o As Object, held As Collection", "k.Size = 5", "k.Size = 1 / z", 'S: IIf(k.Size = 5, "kept", IIf(k.Size > 1E+300, "endless", "other"))', "p.X = 5", "With p", ".X = 1 / z", "End With", 'S: IIf(p.X = 5, "kept", IIf(p.X > 1E+300, "endless", "other"))',
  "Set o = k", "k.Size = 5", "o.Size = 1 / z", 'S: IIf(k.Size = 5, "kept", IIf(k.Size > 1E+300, "endless", "other"))', "k.Size = 5", "With k", ".Size = 1 / z", "End With", 'S: IIf(k.Size = 5, "kept", IIf(k.Size > 1E+300, "endless", "other"))')
ZEROS = ['Set w = Sheets("ShA")', 'w.Range("A1:A3").Value = 0', 'Set r = w.Range("A1:A3")']
def DW(name, *of):
    asks = [line for e in of for line in ("d = 5", f"d = {e}", 'S: IIf(d = 5, "kept", IIf(d > 1E+300, "endless", "other"))')]
    T("TDivideIn", "dw_" + name, "Dim d As Double, z As Double, w As Worksheet, r As Range, k As New KHeld, n As Long", *ZEROS, *asks, "w.Cells.Clear")
DW("found", *(f"1 / WorksheetFunction.{f}" for f in ("Max(r)", "Min(r)", "CountIf(r, 7)", "SumIf(r, 7)", "SumProduct(r)", "Average(r)", "Median(r)", "Large(r, 1)", "Small(r, 1)", "Product(r)", "VLookup(0, r, 1, False)", "Index(r, 1)", "CountBlank(r)", "StDev(r)", "Subtotal(9, r)")))
DW("found2", "1 / WorksheetFunction.SumIfs(r, r, 7)", "1 / WorksheetFunction.CountIfs(r, 7)", "1 / WorksheetFunction.Round(0, 2)", "1 / WorksheetFunction.RoundUp(0, 0)", '1 / WorksheetFunction.CountA(w.Range("B1:B3"))', "1 / Application.WorksheetFunction.Sum(r)", "1 - 3 / WorksheetFunction.Sum(r)",
  "1 / z + Round(3.3, 0)", "1 / z + n", "Round(3.3, 0) + 1 / z", "1 / z + WorksheetFunction.Sum(r)", "WorksheetFunction.Sum(r) + 1 / z", "(1 / z > 5)")
DW("calls", "1 / z + HalfOf(4)", "HalfOf(4) + 1 / z")
T("TDivideIn", "dw_errs", "Dim d As Double, z As Double, v As Variant, u As Double, n As Long", "v = 1", "u = 1E+308", *(line for e in ("1 / z - 1 / z", "z / z", "1 / z * 0", "z / z * 2", "1 / -z", "100 * (1 / z)", "Round(1 / z, 2)", "IIf(z = 0, 0, 1 / z)", "1 / z + v", "1 / z + Round(3.3, 0)", "u * 10", "Exp(u)", "1 / z + z / z", "Round(z / z, 2)", "Sqr(1 / z)") for line in (f"d = {e}", "X: Err.Number", "Err.Clear")))
T("TDivideIn", "dw_own", "Dim k As New KHeld, z As Double", "N: k.OwnAfter(0)", "N: k.OwnAfter(2)", "TDivideIn.mKept = 5", "TDivideIn.mKept = 1 / z", 'S: IIf(mKept = 5, "kept", IIf(mKept > 1E+300, "endless", "other"))', "N: Counted()", "N: Counted()", "N: TDivideIn.DwMost", "TDivideIn.mKept = TDivideIn.mKept / 2", "N: IIf(TDivideIn.mKept > 1E+300, 1, 2)")
T("TDivideIn", "dw_held", "Dim d As Double, x As String", "S: InModule(0)", "S: InStatic(0)", "x = InOwn(0)", "N: mKept", "S: x", "d = 5", "IntoRef d, 0", 'S: IIf(d = 5, "kept", IIf(d > 1E+300, "endless", "other"))', "S: State(3)", "S: InModule(2)", "S: InStatic(2)")
T("TDivideIn", "dw_after", "Dim d As Double, z As Double, v As Variant, n As Long, s As Single, e As Double, w As Object", 'Set w = Sheets("ShA")', "d = 1 / z", "Err.Clear", "n = 4", "E: n = d", "N: n", "v = 5", "E: v = d", "S: TypeName(v)", "V: v > 1E+300", "V: v = d", "E: s = d", "V: s > 1E+30", "E: e = Round(d, 2)", "V: e > 1E+300",
  "E: e = d / 2", "V: e > 1E+300", "e = 5", "E: e = 1 / d", "V: e = 0", "V: IsNumeric(d)")
T("TDivideIn", "dw_later", "Dim d As Double, z As Double, v As Variant, e As Double, w As Object, i As Integer", 'Set w = Sheets("ShA")', "d = 1 / z", "Err.Clear", "V: Not (d > 5)", "i = 1", "If d Then i = 2", "N: i", "If d > 100 Then i = 3", "N: i", 'E: w.Range("A1").Value = d', 'S: w.Range("A1").Text', 'E: w.Range("A2").Value = d * 2', 'S: w.Range("A2").Text',
  'E: w.Range("A3").Value = Round(d, 2)', 'S: w.Range("A3").Text', "v = d", 'E: w.Range("A4").Value = v', 'S: w.Range("A4").Text', "E: e = Abs(d)", "V: e > 1E+300", "V: WorksheetFunction.Max(d, 1) > 1E+300", "E: e = WorksheetFunction.Sum(d, 1)", "w.Cells.Clear")

SHEETS += [(f"V{i}", [8], []) for i in range(1, 7)]  # the last sheets of the workbook: hiding the last is tried

def sheets(index):
    """The workbook's sheets for the builder: Out, with each test's name in column A of its row, then the rest."""
    out = [("Out", [14] + [22] * 15, [[name] for _row, _module, name in index])]
    return [(name, columns, rows, [], *options) for name, columns, rows, *options in out + SHEETS]
