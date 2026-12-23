"""Range.RemoveDuplicates, as Excel answers it (tests/parity, TRemDup to TRemDup4): the first row of each set of rows
that are the same in the columns given is kept, the rows kept are written again from the top of the range, as Sort
writes them, and the rest of the range is cleared as Clear clears it, General and locked."""

import re

from ..errors import VBANotImplemented
from ..showing import shown
from ..values import VBAArray, VBAObject, XLError, default_value, to_long
from .constants import MAX_COL, MAX_ROW
from .sorting import rewrite_rows


def fold(text):
    """Text as RemoveDuplicates compares it: without regard to case, ß the same as ss, accents and every other mark
    counted (TRemDup rd_kinds, TRemDup2 rd_fold). Recorded for printable ASCII and the letters of Latin-1."""
    if not all(" " <= ch <= "~" or "\xc0" <= ch <= "\xff" for ch in text):
        raise VBANotImplemented(f"RemoveDuplicates comparing text beyond ASCII and Latin-1's letters: {text!r}")
    return text.casefold()


def _columns(columns, width):
    """Columns: a number, or an array of them (Array(1, 2), or (v) for an array held in v), each a column of the range
    and none twice. Anything else was not recorded: Excel for Mac quit twice on runs of probes that gave it other
    things."""
    if columns is None:
        raise VBANotImplemented("RemoveDuplicates without Columns")
    if isinstance(columns, VBAArray):
        if columns.elem_type != "variant" or columns.bounds is None or len(columns.bounds) != 1:
            raise VBANotImplemented("RemoveDuplicates given Columns other than a list of Variants (Array(1, 2))")
        numbers = columns.items_1d()
    elif isinstance(columns, VBAObject):
        raise VBANotImplemented(f"RemoveDuplicates given Columns:={columns.vba_type_name}")
    else:
        numbers = [columns]
    if not numbers or any(isinstance(n, bool) or not isinstance(n, int) or not 1 <= n <= width for n in numbers):
        raise VBANotImplemented(f"RemoveDuplicates Columns:={numbers!r}, for a range {width} columns wide")
    if len(set(numbers)) != len(numbers):
        raise VBANotImplemented("RemoveDuplicates given a column twice")
    return numbers


def _header(header):
    """Header:=xlYes (1) or xlNo (2), and left out as xlNo (TRemDup rd_header). xlGuess is not modelled, as for Sort."""
    h = 2 if header is None else to_long(default_value(header))
    if h not in (1, 2):
        raise VBANotImplemented(f"RemoveDuplicates Header:={h}" + (" (xlGuess)" if h == 0 else ""))
    return h == 1


def _refuse_what_was_not_recorded(rng, r1, c1, r2, c2):
    """What Excel was not seen doing: a range of one cell, whole rows, a protected sheet, cells hidden, merged, in a
    table or spilled, rows formatted whole, and a range reaching past the cells in use where that may matter: where it
    starts (whole columns with nothing in their first row), and columns formatted whole, whose cells past the cells in
    use Excel may or may not clear. The cells in use are returned."""
    sheet = rng.sheet
    rng._single_sheet_target("RemoveDuplicates")
    if (r1, c1) == (r2, c2):
        raise VBANotImplemented("RemoveDuplicates on one cell")
    if c1 == 1 and c2 == MAX_COL:
        raise VBANotImplemented("RemoveDuplicates on whole rows")
    if sheet.protects():
        raise VBANotImplemented("RemoveDuplicates on a protected sheet")
    if any(r1 <= r <= r2 for r in sheet.hidden_rows) or any(c1 <= c <= c2 for c in sheet.hidden_cols):
        raise VBANotImplemented("RemoveDuplicates over hidden rows or columns")
    areas = [*sheet.merged, *sheet.spills.values()]
    areas += [(t.r1, t.c1, t.r2, t.c2) for t in sheet.book.tables.values() if t.sheet.lower() == sheet.name.lower()]
    if any(not (a[2] < r1 or a[0] > r2 or a[3] < c1 or a[1] > c2) for a in areas):
        raise VBANotImplemented("RemoveDuplicates over merged cells, a table or a dynamic array's cells")
    if any(r1 <= r <= r2 for r in (*sheet.row_formats, *sheet.row_unlocked)):
        raise VBANotImplemented("RemoveDuplicates over rows formatted whole")
    used = sheet.used_area()
    if used is None or r1 < used[0] or c1 < used[1]:
        raise VBANotImplemented("RemoveDuplicates on a range that starts above or left of the cells in use")
    if r2 == MAX_ROW and not any(c1 <= c <= c2 for c in sheet.rows.get(r1, {})):
        raise VBANotImplemented("RemoveDuplicates on whole columns with nothing in their first row")
    styled = any(c1 <= c <= c2 for c in (*sheet.col_formats, *sheet.col_unlocked))
    if (r2 > used[2] or c2 > used[3]) and styled:
        raise VBANotImplemented("RemoveDuplicates on columns formatted whole, past the cells in use")
    return used


def remove_duplicates(rng, columns, header):
    sheet = rng.sheet
    r1, c1, r2, c2 = rng.rect
    keys = _columns(columns, c2 - c1 + 1)
    first = r1 + _header(header)
    used = _refuse_what_was_not_recorded(rng, r1, c1, r2, c2)
    if any(c1 + k - 1 > used[3] for k in keys):
        raise VBANotImplemented("RemoveDuplicates comparing a column past the cells in use")
    r2 = min(r2, used[2])  # past the cells in use, every row is blank, and stays so
    rows = list(range(first, r2 + 1))
    if not rows:
        return True
    sheet.fresh()
    columns = [_column_keys(sheet, rows, c1 + k - 1) for k in keys]
    kept, seen = [], set()
    for i, r in enumerate(rows):
        key = tuple(column[i] for column in columns)
        if key not in seen:
            seen.add(key)
            kept.append((r, {c: cell for c, cell in sheet.rows.get(r, {}).items() if c1 <= c <= c2}))
    if len(kept) == len(rows):
        return True
    if sheet.looks.touches(first, c1, r2, c2):  # a look passed over moves with its cell: the used range is unknown
        sheet.looks.unsure = True
    rewrite_rows(sheet, (first, c1, r2, c2), rows, kept)
    sheet.clear_rect(first + len(kept), c1, r2, c2, formats=True)
    return True


BLANK = ("blank",)


def _column_keys(sheet, rows, c):
    """What each row holds in column c, as RemoveDuplicates compares it (TRemDup rd_kinds, TRemDup2 rd_fold, TRemDup3
    rd_kinds2): a blank cell is the same as a blank cell alone, not "" nor 0 nor FALSE; an error as the same error;
    TRUE and FALSE as the text TRUE and FALSE; text by fold(); a number as the same number shown the same way (2 and
    2.00 are two, and so are 0.3 and 0.1+0.2, while 5 as 0.00 and as #,##0.00 are one), never as text."""
    values = [sheet.raw_value(r, c) for r in rows]
    formats = {}  # a number -> the number formats it has in the column
    for r, v in zip(rows, values, strict=True):
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            formats.setdefault(v, set()).add(sheet.format_at(r, c))
    out = []
    for r, v in zip(rows, values, strict=True):
        if v is None:
            out.append(BLANK)
        elif isinstance(v, XLError):
            out.append(("error", str(v)))
        elif isinstance(v, bool):
            out.append(("text", "true" if v else "false"))
        elif isinstance(v, str):
            out.append(("text", fold(v)))
        elif len(formats[v]) == 1:  # one format, so shown alike
            out.append(("number", v))
        else:
            out.append(("number", v, _shown(sheet, r, c, v, formats[v])))
    return out


_PLAIN_DATE = re.compile(r"[ymd]+(?:[-/][ymd]+)+", re.IGNORECASE)


def _shown(sheet, r, c, v, codes):
    """How a number shows, where it has other formats in the column too (codes): its text, or the format itself where
    that is one of dates alone, as yyyy-mm-dd or d/m/yy, which shows a dash or a slash that General, plain digits and
    percentages never show (dates are not written out yet: two such formats are not told apart)."""
    code = sheet.format_at(r, c)
    if shown(float(v), code) is not None or v < 0 or not _PLAIN_DATE.fullmatch(code or ""):
        return sheet.shown_text(r, c)  # raises where the text is not known
    if sum(shown(float(v), k) is None for k in codes) > 1:
        raise VBANotImplemented("RemoveDuplicates comparing one number in two formats not written out yet")
    return ("date", code)
