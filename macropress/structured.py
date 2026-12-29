"""References to a table by its name and its columns': Table1[Qty], Table1[[#This Row],[Qty]], Table1[#All].

The file, and the model, hold them whole. Excel shows a reference to the formula's own row as Table1[@Qty], and in a
cell of the table itself leaves the table's name out where one column is all there is to it: [@Qty], [Qty] (recorded).
"""

import re
from functools import lru_cache

from .errors import VBANotImplemented
from .values import XLError

REGIONS = {name.lower(): name for name in ("#All", "#Data", "#Headers", "#Totals", "#This Row")}
_ITEM = re.compile(r"\[((?:[^\[\]']|'.)*)\]")
_ESCAPED = re.compile(r"[\[\]#']")


@lru_cache(maxsize=4096)
def read(piece):
    """Table1[...] taken apart: (table, regions, columns), the regions as Excel writes them, the columns none, one, or
    the first and last of several. None where it is written in a way Excel does not take."""
    table, _, spec = piece.partition("[")
    if not piece.endswith("]"):
        return None
    spec, regions = spec[:-1], []
    if spec.startswith("@"):
        regions, spec = ["#This Row"], spec[1:]
        if not spec.startswith("["):
            return table, tuple(regions), (_plain(spec),) if spec else ()
    if not spec.startswith("["):
        if spec.lower() in REGIONS:
            return table, (REGIONS[spec.lower()],), ()
        return None if spec != spec.strip() or "[" in spec else (table, tuple(regions), (_plain(spec),) if spec else ())
    columns, pos, before = [], 0, ","
    while True:
        item = _ITEM.match(spec, pos)
        if item is None:
            return None
        text = item.group(1)
        if text.lower() in REGIONS and before == "," and not columns:
            regions.append(REGIONS[text.lower()])
        elif text and text == text.strip() and (before == ":" if columns else before == ","):
            columns.append(_plain(text))
        else:
            return None
        pos = item.end()
        if pos == len(spec):
            return (table, tuple(regions), tuple(columns)) if len(columns) < 3 and before in ",:" else None
        before = spec[pos]
        if before not in ",:":
            return None
        pos += 1


def _plain(text):
    return re.sub(r"'(.)", r"\1", text)


def _column(name):
    if "@" in name or "\n" in name or name != name.strip():
        raise VBANotImplemented(f"a formula with the table column {name!r}: how Excel writes it")
    return _ESCAPED.sub(lambda m: "'" + m.group(), name)


def written(table, regions, columns):
    """The reference as a file holds it."""
    names = [_column(name) for name in columns]
    if not regions:
        return f"{table}[{names[0] if len(names) == 1 else ':'.join(f'[{n}]' for n in names)}]"
    if not names and len(regions) == 1:
        return f"{table}[{regions[0]}]"
    items = [f"[{region}]" for region in regions]
    return f"{table}[{','.join(items + ([':'.join(f'[{n}]' for n in names)] if names else []))}]"


def shown(piece, inside=None):
    """The reference as Excel shows it."""
    found = read(piece)
    if found is None:
        return piece
    table, regions, columns = found
    own = inside is not None and table.lower() == inside.lower()
    if regions == ("#This Row",):
        name = _column(columns[0]) if len(columns) == 1 else ":".join(f"[{_column(c)}]" for c in columns)
        if len(columns) == 1 and not columns[0].isalnum():
            name = f"[{name}]"
        return f"{'' if own and len(columns) == 1 else table}[@{name}]"
    if not regions and not columns:
        return table
    return f"[{_column(columns[0])}]" if own and not regions and len(columns) == 1 else piece


def places(table, columns):
    """The first and last of the named columns, by their place in the table from 0; None where one is not there."""
    if not columns:
        return 0, len(table.columns) - 1
    names = [name.lower() for name in table.columns]
    if any(name.lower() not in names for name in columns):
        return None
    found = sorted(names.index(name.lower()) for name in columns)
    return found[0], found[-1]


def size(table, piece, least=1):
    """(rows, columns) of what the reference names, a column of the data as `least` rows or more; an error is one."""
    regions = (read(piece) or ("", (), ()))[1] if "[" in piece else ()
    if "#This Row" in regions:
        at = places(table, read(piece)[2])
        return 1, 1 if at is None else at[1] - at[0] + 1
    rect = cells_of(table, piece, None, None)
    if isinstance(rect, XLError):
        return 1, 1
    rows = rect[2] - rect[0] + 1
    return max(rows, least) if set(regions) <= {"#Data"} else rows, rect[3] - rect[1] + 1


def cells_of(table, piece, sheet, cell):
    """The cells the reference names, (r1, c1, r2, c2), for a formula in `cell` of `sheet`; the error it is where there
    are none. cell: None where the reference stands in no cell."""
    found = read(piece) if "[" in piece else (piece, (), ())
    at = places(table, found[2]) if found is not None else None
    if at is None:
        return XLError("#REF!")
    top, bottom = table.r1 + table.header_rows, table.r2 - table.totals_rows
    rows = {"#Data": (top, bottom), "#All": (table.r1, table.r2)}
    rows["#Headers"] = (table.r1, table.r1) if table.header_rows else None
    rows["#Totals"] = (table.r2, table.r2) if table.totals_rows else None
    if "#This Row" in found[1]:
        if cell is None:
            raise VBANotImplemented(f"{piece} outside a cell")
        if len(found[1]) > 1:
            raise VBANotImplemented(f"the reference {piece}")
        if not top <= cell[0] <= bottom:
            return XLError("#VALUE!")
        if sheet is not table.sheet:
            raise VBANotImplemented(f"{piece} read from another sheet, in one of the table's rows (unverified)")
        lines = [(cell[0], cell[0])]
    else:
        lines = [rows[region] for region in found[1] or ("#Data",) if rows[region] is not None]
    if not lines:
        return XLError("#REF!")
    lines.sort()
    if any(b[0] > a[1] + 1 for a, b in zip(lines, lines[1:], strict=False)):
        raise VBANotImplemented(f"the reference {piece}")
    return lines[0][0], table.c1 + at[0], max(line[1] for line in lines), table.c1 + at[1]
