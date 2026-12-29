"""Formulas that are read from the cell they are for: a conditional format's, a validation's, a table column's.

The file gives one text for all the cells it covers, written as for the top left one. Once cells are put into a sheet or
taken out of it (excel/shifting.py), the text may be another for some of them than for the rest: Excel splits the range,
and split() does the same, cell by cell, without going through each cell.
"""

from bisect import bisect_right

from . import formula as fx
from .errors import VBANotImplemented
from .excel.addresses import _pieces, col_letters, col_num, parse_area, shift_formula
from .excel.constants import MAX_COL, MAX_ROW
from .excel.shifting import followed

MOST = 200_000  # parts a range is split into before the save gives up


def _wrap(n, top):
    return (n - 1) % top + 1


def turn(mover, rect):
    """The rectangle as (line, other line, line, other line), lines being the rows or columns the change moves."""
    return rect if mover.down else (rect[1], rect[0], rect[3], rect[2])


def gaps(mover):
    """The lines taken out, as [(first, last)]."""
    if not mover.deleted:
        return []
    return mover.runs() if hasattr(mover, "runs") else [(mover.lo, mover.hi)]


class Formula:
    """What each reference of the text names, seen from any cell."""

    def __init__(self, text, r, c, own, find):
        followed(text, own, object(), None, find)  # refuses a range of sheets
        self.parts = []  # the text's pieces; for a reference (what stands before its area, its sheet, its ends)
        for i, (kind, piece) in enumerate(_pieces(text)):
            outside = i and _pieces(text)[i - 1][1].startswith("[")
            if kind not in fx.REFERENCE_KINDS or outside:
                self.parts.append(piece)
                continue
            name, area = fx.ref_parts(piece)
            ends = []
            for end in area.split(":"):
                cabs, col, rabs, row = fx.END.fullmatch(end).groups()
                column = None if not col else (col_num(col) if cabs else col_num(col) - c, not cabs)
                line = None if not row else (int(row) if rabs else int(row) - r, not rabs)
                ends.append((line, column))
            self.parts.append((piece[: len(piece) - len(area)], own if name is None else find(name), tuple(ends)))

    def references(self, sheet):
        return [part for part in self.parts if not isinstance(part, str) and part[1] is sheet]

    def after(self, cell, now, sheet, mover):
        """The formula of the cell once cells of `sheet` have moved, seen from where the cell is now: a key, the same
        for every cell whose formula reads alike."""
        out = []
        for part in self.parts:
            if isinstance(part, str):
                out.append(part)
                continue
            prefix, on, ends = part
            rows = [(_wrap(cell[0] + n, MAX_ROW) if rel else n, rel) for line, _ in ends if line for n, rel in [line]]
            cols = [(_wrap(cell[1] + n, MAX_COL) if rel else n, rel) for _, col in ends if col for n, rel in [col]]
            rows.sort(key=lambda end: end[0])
            cols.sort(key=lambda end: end[0])
            if on is sheet and mover is not None:
                rect = (*(rows[0][:1] if rows else (1,)), *(cols[0][:1] if cols else (1,)),
                        *(rows[-1][:1] if rows else (MAX_ROW,)), *(cols[-1][:1] if cols else (MAX_COL,)))  # fmt: skip
                moved = self._moved(rect, rows if mover.down else cols, mover)
                if moved is None:
                    out.append((prefix, None))
                    continue
                rows = [(n, rel) for n, (_, rel) in zip((moved[0], moved[2]), rows, strict=False)]
                cols = [(n, rel) for n, (_, rel) in zip((moved[1], moved[3]), cols, strict=False)]
            rows = tuple(((n - now[0]) % MAX_ROW if rel else n, rel) for n, rel in rows)
            cols = tuple(((n - now[1]) % MAX_COL if rel else n, rel) for n, rel in cols)
            out.append((prefix, (rows, cols)))
        return tuple(out)

    @staticmethod
    def _moved(rect, lines, mover):
        if not mover.deleted and mover.covers(rect) and lines and any(rel for _, rel in lines):
            a, _, b, _ = turn(mover, rect)
            if b >= mover.lo and b + mover.size > mover.top and (a, b) != (1, mover.top):  # pushed off the sheet: such
                if a != b:  # a reference starts again at the other end of it (recorded for one cell)
                    raise VBANotImplemented("saving a rule for whole rows or columns that reads past the sheet's end")
                line = a + mover.size - mover.top
                return turn(mover, (line, turn(mover, rect)[1], line, turn(mover, rect)[3]))
        return mover.moved(rect)


def text_at(key, r, c):
    """The formula a key stands for, written for the cell."""
    out = []
    for part in key:
        if isinstance(part, str):
            out.append(part)
            continue
        prefix, ends = part
        if ends is None:
            out.append(prefix + "#REF!")
            continue
        rows, cols = ends
        rows = [("" if rel else "$") + str(_wrap(r + n, MAX_ROW) if rel else n) for n, rel in rows]
        cols = [("" if rel else "$") + col_letters(_wrap(c + n, MAX_COL) if rel else n) for n, rel in cols]
        n = max(len(rows), len(cols))
        area = ":".join((cols[i] if cols else "") + (rows[i] if rows else "") for i in range(n))
        out.append(prefix + fx.area_in_order(area))
    return "".join(out)


def split(areas, formulas, own, sheet, mover, below=False, find=None, extend=True, keeps=False):
    """What becomes of a range and the formulas read from its cells when cells of `sheet` move: {the formulas' keys:
    [rectangles]}, one entry for each set of cells whose formulas read alike. The range is one of `own`; its cells move
    if that is `sheet`, and it takes in cells put in that look as one of its own (recorded), unless extend is False.
    keeps: whether a formula that reads no cell but its own, and those with a $, stays on cells at the range's end that
    others move into, as a rule's does: from the right, or from below where they are some of its columns (recorded)."""
    top = min(a[0] for a in areas), min(a[1] for a in areas)
    read = [Formula(text, *top, own, find) for text in formulas]
    moves, out = own is sheet, {}
    lines, others, total = _cuts(read, sheet, mover, moves), _side_cuts(read, sheet, mover, moves), 0

    def key(cell, now):
        return tuple(f.after(cell, now, sheet, mover) for f in read)

    def cell_of(line, other):
        return (line, other) if mover.down else (other, line)

    def add(what, a, first, b, last):
        out.setdefault(what, []).append(turn(mover, (a, first, b, last)))

    for area in areas:
        a, first, b, last = turn(mover, area)
        across = _spans(others, first, last)
        down = _spans(lines, a, b)
        total += len(across) * len(down)
        if total > MOST:
            raise VBANotImplemented("saving a conditional format or validation that splits into this many parts")
        for o1, o2 in across:
            for l1, l2 in down:
                cell = cell_of(l1, o1)
                now = mover.cell(*cell) if moves else cell
                if now is not None:
                    line, other = now if mover.down else (now[1], now[0])
                    add(key(cell, now), line, other, line + l2 - l1, other + o2 - o1)
        if not moves or not extend:
            continue
        band = [(o1, o2) for o1, o2 in across if mover.whole or (mover.first <= o1 and o2 <= mover.last)]
        if not mover.deleted:
            source = mover.lo if below else mover.lo - 1
            if a == 1 and b == mover.top and source == 0:  # the range stays all of its columns: what a cell put in at
                if any(_reads_lines(f, mover) for f in read):  # its start reads is not known
                    raise VBANotImplemented("saving a rule for whole columns or rows, with cells put in at their start")
                source = 1
            if a <= source <= b:
                for o1, o2 in band:
                    cell = cell_of(source, o1)
                    now = mover.cell(*cell)
                    if now is not None:
                        add(key(cell, now), mover.lo, o1, mover.hi, o2)
        elif b == mover.top and a < b:  # a range to the sheet's last line goes on to it
            gone = sum(e - s + 1 for s, e in gaps(mover))
            for o1, o2 in band:
                cell = cell_of(b, o1)
                now = mover.cell(*cell)
                if now is None:
                    raise VBANotImplemented("saving a rule for whole rows or columns after their last cells went")
                add(key(cell, now), b - gone + 1, o1, b, o2)
    if keeps and moves and mover.deleted and not mover.whole and all(_reads_own(f) for f in read):
        held = []
        for area in areas:
            a, first, b, last = turn(mover, area)
            o1, o2 = max(first, mover.first), min(last, mover.last)
            if (
                mover.lo <= b <= mover.hi
                and o1 <= o2
                and (not mover.down or (a < mover.lo and (o1, o2) != (first, last)))
            ):
                held.append(turn(mover, (max(a, mover.lo), o1, b, o2)))
        if held and not out:
            raise VBANotImplemented(
                "saving a rule all of whose cells were deleted, with others moved left in their place"
            )
        for what in out if held else ():
            out[what] += held
    if len(out) > 1 and any(_reads_left(f) for f in read):  # Excel gives some of the cells the formula of others
        raise VBANotImplemented("saving a rule that reads a cell to its left and that the change splits")
    return {what: joined(rects) for what, rects in out.items()}


def stretched_rule(text, was, areas, own, sheet, change, find, kind):
    """A rule's formula once a table of `sheet` has other rows of data (excel/tables.py, Stretched). was: the top left
    cell it was written for; areas: the rule's cells now. kind: "format", a conditional format; "list", a list to pick
    from on the table's own sheet, which follows as one; "check", any other validation, where a range does not go on
    with the table's rows.

    Excel compares a range with the table's rows as it keeps it: what has no $ as so far from the rule's first cell,
    counted from A1. So $B$2:$B$4 goes on, and in a rule for B2:B4 $B2:$B4 does not (all recorded)."""
    followed(text, own, object(), None, find)  # refuses a range of sheets
    at = min(a[0] for a in areas), min(a[1] for a in areas)
    if at != was:
        text = shift_formula(text, at[0] - was[0], at[1] - was[1])
    out, before = [], ""
    for sort, piece in _pieces(text):
        new = piece
        if sort in fx.REFERENCE_KINDS and not before.startswith("["):
            name, area = fx.ref_parts(piece)
            if (own if name is None else find(name)) is sheet:
                ends = [fx.END.fullmatch(end).groups() for end in fx.area_in_order(area).split(":")]
                if all(col and row for _, col, _, row in ends):  # whole rows and columns stay
                    follow = _used if change.rows == "used" else _went_on
                    new = piece[: len(piece) - len(area)] + follow(area, ends, at, areas, own is sheet, change, kind)
        out.append(new)
        before = piece
    return "".join(out)


def _went_on(area, ends, at, areas, here, change, kind):
    if kind == "check" or len(ends) < 2:
        return area
    seen = []
    for cabs, col, rabs, row in ends:
        seen.append(int(row) if rabs else (int(row) - at[0]) % MAX_ROW + 1)
        seen.append(col_num(col) if cabs else (col_num(col) - at[1]) % MAX_COL + 1)
    now = change.moved(tuple(seen))
    rows = [int(end[3]) + now[i] - seen[i] for end, i in zip(ends, (0, 2), strict=True)]
    return ":".join(f"{a or ''}{col}{b or ''}{row}" for (a, col, b, _), row in zip(ends, rows, strict=True))


def _used(area, ends, at, areas, here, change, kind):
    """The blank row of an emptied table was given to a new row."""
    rect = parse_area(fx.area_in_order(area))
    inside = here and all(change.c1 <= a[1] and a[3] <= change.c2 for a in areas)
    loose = [int(row) for _, _, rabs, row in ends if not rabs]
    if inside and loose:
        wide = 0 if all(end[0] for end in ends) else max(a[3] for a in areas) - at[1]
        if rect[1] < change.c1 or rect[3] + wide > change.c2:
            raise VBANotImplemented(f"saving a rule for rows of a table that were all deleted, which reads {area}")
        if set(loose) == {at[0]} and (len(loose) == len(ends) or (ends[0][2] and rect[0] < change.first)):
            return area  # the rule's own row
        raise VBANotImplemented(f"saving a rule for rows of a table that were all deleted, which reads {area}")
    tall = max(a[2] for a in areas) - at[0] if loose else 0
    wide = max(a[3] for a in areas) - at[1] if not all(end[0] for end in ends) else 0
    reach = (rect[0], rect[1], rect[2] + tall, rect[3] + wide)
    if reach[2] < change.first or rect[0] > change.first or reach[3] < change.c1 or rect[1] > change.c2:
        return area
    if tall or wide:
        raise VBANotImplemented(f"saving a rule that reads {area}, in rows of a table that were all deleted")
    now = change.moved(rect) if len(ends) > 1 else change.one(rect)
    if now == rect and kind == "check" and rect[0] == rect[2] == change.first and _within(rect, change):
        now = None
    if now is None:
        return "#REF!"
    return ":".join(
        f"{a or ''}{col}{b or ''}{row}" for (a, col, b, _), row in zip(ends, (now[0], now[2]), strict=False)
    )


def _within(rect, change):
    return change.c1 <= rect[1] and rect[3] <= change.c2


def _reads_lines(f, mover):
    """Whether a reference turns on the line of the cell the formula is for."""
    at = 0 if mover.down else 1
    return any(end[at] and end[at][1] for part in f.parts if not isinstance(part, str) for end in part[2])


def _reads_own(f):
    """Whether what it reads beside the cell itself is written with a $ throughout, or nothing."""
    ends = [end for part in f.parts if not isinstance(part, str) for end in part[2]]
    return all(end == ((0, True), (0, True)) or not any(at and at[1] for at in end) for end in ends)


def _reads_left(f):
    """Whether it reads a column before its own, by how far that is."""
    return any(
        end[1] and end[1][1] and end[1][0] < 0 for part in f.parts if not isinstance(part, str) for end in part[2]
    )


def _spans(cuts, a, b):
    inside = cuts[bisect_right(cuts, a) : bisect_right(cuts, b)]
    return list(zip([a, *inside], [n - 1 for n in inside] + [b], strict=True))


def _cuts(read, sheet, mover, moves):
    """The lines at which a formula may begin to read otherwise than on the line before."""
    top, runs = mover.top if hasattr(mover, "top") else MAX_ROW, gaps(mover)
    edges = [n for s, e in runs for n in (s, e + 1)] if mover.deleted else [mover.lo, mover.top - mover.size + 1]
    cuts = set(edges) if moves else set()
    at = 0 if mover.down else 1
    for f in read:
        for _, on, ends in [part for part in f.parts if not isinstance(part, str)]:
            relative = [end[at][0] for end in ends if end[at] and end[at][1]]
            fixed = [end[at][0] for end in ends if end[at] and not end[at][1]]
            for d in relative:
                cuts.add(_wrap(1 - d, top))  # where it goes past the sheet's end and starts again
                cuts |= {_wrap(n - d + i, top) for n in fixed for i in (0, 1)}  # where its ends change places
                if on is sheet:
                    cuts |= {_wrap(n - d, top) for n in edges}
                    if len(ends) > 1:  # a range that loses its end stops at the change, from each line another way
                        for s, e in runs:
                            if e - s > MOST:
                                raise VBANotImplemented("saving a rule that reads ranges so many deleted lines cut")
                            cuts |= {_wrap(n - d, top) for n in range(s, e + 1)}
    return sorted(cuts)


def _side_cuts(read, sheet, mover, moves):
    """The same across the band that moves: none when whole rows or columns do."""
    if mover.whole:
        return []
    top, edges = MAX_COL if mover.down else MAX_ROW, [mover.first, mover.last + 1]
    cuts, at = set(edges) if moves else set(), 1 if mover.down else 0
    for f in read:
        for _, _, ends in f.references(sheet):
            for d in [end[at][0] for end in ends if end[at] and end[at][1]]:
                cuts |= {_wrap(n - d, top) for n in edges}
                if len(ends) > 1 and mover.deleted:
                    cuts |= {_wrap(n - d, top) for n in range(mover.first, mover.last + 1)}
    return sorted(cuts)


def joined(rects):
    """The rectangles, those side by side as one."""
    for along in (0, 1):  # first one under the other, then one beside the other
        side = 1 - along
        held = {}
        for rect in rects:
            held.setdefault((rect[side], rect[side + 2]), []).append((rect[along], rect[along + 2]))
        rects = []
        for (first, last), spans in held.items():
            spans.sort()
            runs = [list(spans[0])]
            for a, b in spans[1:]:
                if a <= runs[-1][1] + 1:
                    runs[-1][1] = max(runs[-1][1], b)
                else:
                    runs.append([a, b])
            rects += [(a, first, b, last) if along == 0 else (first, a, last, b) for a, b in runs]
    return sorted(rects, key=lambda rect: (rect[1], rect[0]))


def areas_of(text):
    """The rectangles of an sqref."""
    out = [parse_area(part) for part in (text or "").split()]
    if not out or None in out:
        raise VBANotImplemented(f"saving cells moved under a rule for {text!r}")
    return out
