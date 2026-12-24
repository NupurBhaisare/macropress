"""Behaviours the model relies on, and which of them a run actually used.

status:
  verified    checked against real Excel output (Excel for Mac 16: values and saved view state)
  unverified  believed correct, not yet checked against Excel
  limitation  the model knowingly differs from Excel here
"""

from collections import Counter

ASSUMPTIONS = {
    "GROUP-CLEARCONTENTS": (
        "verified",
        "Selection.ClearContents while several sheets are grouped clears the range on every grouped sheet.",
    ),
    "GROUP-SELECT-ACTIVE": (
        "verified",
        "Sheets(Array(...)).Select makes the first sheet named in the array the active sheet.",
    ),
    "GROUP-EXTEND-KEEPS-ACTIVE": (
        "verified",
        "Sheets(...).Select Replace:=False adds sheets to the group and keeps the current active sheet.",
    ),
    "GROUP-SELECT-RANGE": (
        "verified",
        "Range.Select while sheets are grouped selects the same cells on every grouped sheet.",
    ),
    "AF-EXISTING-RANGE": (
        "verified",
        "Range.AutoFilter on a sheet that already has an AutoFilter uses the existing filter range, "
        "not the range named in the code.",
    ),
    "AF-RANGE-EXTENDED": (
        "verified",
        "An AutoFilter that is given a criterion takes in the rows of data directly below its range.",
    ),
    "AF-HEADER-ROW": (
        "verified",
        "Range.AutoFilter on a single row (a header row, or Rows(1)) filters the data below it: the row's current "
        "region, across the row's columns.",
    ),
    "AF-REFILTER-UNHIDES": (
        "verified",
        "Re-applying an AutoFilter shows every row of its range that passes, including rows hidden by hand.",
    ),
    "AF-MATCH-TEXT": (
        "verified",
        "An AutoFilter criterion is matched against the text each cell shows (1,250.00, not 1250), ignoring case and "
        "the spaces around it, with * ? ~ wildcards; <, > and <> against a number go by the cell's value.",
    ),
    "COPY-VISIBLE-IN-FILTER": (
        "verified",
        "Copying a range on a filtered sheet copies only the visible rows, and only their values and formats: a "
        "formula is pasted as its value.",
    ),
    "COPY-HIDDEN-NO-FILTER": (
        "verified",
        "Copying a range with hidden rows on a sheet that is not filtered copies the hidden rows too.",
    ),
    "FILTER-WRITES-VISIBLE": (
        "verified",
        "Writing to, clearing, formatting or filling a range on a filtered sheet changes only the rows the filter shows "
        "(a range it hides whole is changed whole), and so does one cell copied over it; an array written there starts "
        "again at each run of shown rows. A block of cells pasted there lands whole, hidden rows and all.",
    ),
    "PASTE-WHOLE-ROWS": (
        "verified",
        "Pasting whole copied rows replaces the whole target rows; blank source cells clear target cells.",
    ),
    "WRITE-EMPTY-STRING": ("verified", 'Writing "" to a cell leaves it empty.'),
    "PROTECTED-SHEET": (
        "verified",
        "On a protected sheet a macro changes unlocked cells only: a value written over locked and unlocked cells reaches "
        "the unlocked ones and is error 1004; a paste or fill into unlocked cells brings their contents, not their "
        "formats; number formats need AllowFormattingCells, sorting AllowSorting, and the AutoFilter method always "
        "fails. UserInterfaceOnly lets macros change anything, and holds for the session.",
    ),
    "CUT-MOVES-REFERENCES": (
        "verified",
        "Cells cut and pasted take their contents and formats with them and leave empty General cells; a formula or "
        "name that reads them reads them where they are now, one that read the cells they landed on reads #REF!, and "
        "one that read part of a range they belong to is left as it was.",
    ),
    "AUTOFILL-SERIES": (
        "verified",
        "AutoFill continues two numbers or more along their least-squares trend, a number alone in its line of a "
        "larger range by 1 a step, and a date filled alone by a day.",
    ),
    "AUTOFILL-TEXT-COPIED": (
        "limitation",
        "AutoFill copies text that holds no digits and is not an English month or weekday (those are refused). Excel "
        "also counts on the lists of months and weekdays of the machine's language and any list a user added, which "
        "MacroPress does not know.",
    ),
    "FORMULAS-RECALCULATED": (
        "verified",
        "Formulas whose inputs changed are recalculated before their values are read and before saving "
        "(automatic calculation), with Excel's rules for the functions the evaluator covers.",
    ),
    "FORMULA-NOT-EVALUATED": (
        "limitation",
        "A formula using a function or syntax the evaluator does not cover is saved without a value "
        "(Excel calculates it when the file is opened); a macro reading its value stops.",
    ),
    "CALC-MANUAL": (
        "verified",
        "Under manual calculation a formula whose inputs changed shows its old value until Calculate, a save or a "
        "return to automatic calculation; a formula entered meanwhile is calculated once, from what cells show.",
    ),
    "SPILL-BLANK-AS-ZERO": ("verified", "A blank cell in a dynamic-array result (SORT, UNIQUE, ...) spills as 0."),
    "SORT-TEXT-ORDER": (
        "verified",
        "Sorting (Sort, SORT) orders numbers, then text (the empty text first), then FALSE, TRUE and errors (which "
        "keep the order they were in), with blank cells last whichever the direction; text compares character by "
        "character ignoring case (accents only break ties), symbols before digits before "
        "letters, hyphens and apostrophes included. Checked in Excel for Mac; Windows Excel may ignore hyphens and "
        "apostrophes.",
    ),
    "SORT-HIDDEN-ROWS": (
        "verified",
        "Sorting a range with hidden rows (filtered or hidden by hand) leaves the hidden rows where they are and "
        "sorts only the visible rows among themselves.",
    ),
    "COLUMN-WIDTH-DEFAULT": (
        "limitation",
        "A column formatted whole that had no width of its own is saved with the sheet's default width written out, as "
        "Excel for Windows works it out for Calibri 11 (9.140625); with another default font, or on a Mac, it may show "
        "a little wider or narrower.",
    ),
    "FORMATS-NOT-MODELLED": (
        "limitation",
        "Column widths, fonts and other formatting are not modelled: AutoFit and the like change no width, though "
        "the rows and columns they show again are shown.",
    ),
    "FIND-SETTINGS-OPEN": (
        "limitation",
        "A Find left out LookIn, which Excel keeps from the last Find (made at the keyboard, perhaps), and was answered "
        "because looking in formulas and in values finds the same cell; a last Find that looked in comments, which "
        "are not modelled, was not allowed for.",
    ),
    "APPEARANCE-SKIPPED": (
        "limitation",
        "Statements that only change how a sheet looks (fonts, fills, borders, alignment, widths and heights, tab "
        "colours, the window) were passed over, as the run was told to (--skip-appearance): the copy does not look as "
        "Excel would leave it. What they change that a macro sees was kept: the rows and columns they hide or show, "
        "the used range, the errors of a protected sheet.",
    ),
    "ON-ERROR-RESUME-NEXT": (
        "verified",
        "A statement that fails under On Error Resume Next is skipped and its variable keeps its old value.",
    ),
    "MSGBOX-NO-UI": ("limitation", "MsgBox with only an OK button is logged and returns vbOK."),
    "ROUND-HALF-EVEN": (
        "verified",
        "Round(x, n) rounds x times 10^n, as a Double, to a whole number with halves to even: Round(2.5) is 2, "
        "Round(2.675, 2) is 2.68 and Round(1.015, 2) is 1.01.",
    ),
    "CDEC-WINDOWS-ONLY": ("limitation", "CDec is evaluated, although Mac VBA reportedly cannot compile it."),
    "CURRENCY-SIGN-IN-FORMAT": (
        "limitation",
        'A number whose format writes a currency sign out ("$"#,##0.00, [$€-407]) is read as a Double, as Excel reads '
        "it where that sign is not the currency of the machine's regional settings. Where it is, Excel may read a "
        "Currency, rounded to four decimals.",
    ),
    "CURRENCY-TEXT-US": (
        "limitation",
        'Format(x, "Currency") writes the number as under US regional settings: $1,234.50, and ($1,234.50) below zero. '
        "VBA uses the currency and the brackets or minus of the machine it runs on.",
    ),
    "DATE-FORMAT-NAME": (
        "limitation",
        "Excel's own short date format is named m/d/yyyy (with a time, m/d/yyyy h:mm), as NumberFormat names it under "
        "US regional settings. Under other settings Excel names it by the machine's short date.",
    ),
    "DATE-SHOWN-US": (
        "limitation",
        "A cell in one of Excel's own date formats is shown, filtered and searched as under US regional settings: "
        "m/d/yyyy, m/d/yyyy h:mm, d-mmm-yy and d-mmm. Under other settings Excel writes these the machine's way.",
    ),
    "DATE-TEXT-US": (
        "limitation",
        "A date is turned into text in the US short format (1/31/2024 1:05:00 PM). VBA uses the regional settings "
        "of the machine it runs on.",
    ),
    "DATE-TEXT-ORDER": (
        "limitation",
        "A date in digits whose day and month could be swapped (1/5/2024) is read month first, as US regional "
        "settings read it. VBA reads it as the settings of the machine it runs on say.",
    ),
    "CONDITIONAL-COMPILATION": (
        "limitation",
        "#If blocks are read as 64-bit Excel for Windows reads them: VBA7, Win64 and Win32 are true, Mac is false.",
    ),
    "EVENTS-NOT-RUN": (
        "limitation",
        "Event procedures (Worksheet_Change, Workbook_Open, ...) are not run. Excel runs them when the workbook opens "
        "or a macro changes its cells, unless the macro turns events off.",
    ),
}


class Ledger:
    def __init__(self):
        self.counts = Counter()
        self.details = {}

    def note(self, key, detail=None):
        if key not in ASSUMPTIONS:
            raise KeyError(f"unknown assumption {key}")
        self.counts[key] += 1
        if detail and key not in self.details:
            self.details[key] = detail

    def report_lines(self):
        lines = []
        for key, count in sorted(self.counts.items(), key=lambda kv: (ASSUMPTIONS[kv[0]][0], kv[0])):
            status, text = ASSUMPTIONS[key]
            extra = f" (first: {self.details[key]})" if key in self.details else ""
            lines.append(f"- `{key}` [{status}] x{count}: {text}{extra}")
        return lines
