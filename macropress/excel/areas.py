"""Ranges of several areas: how Union joins areas, what Intersect leaves, and the areas SpecialCells makes of the cells
it finds, each as Excel answered it (tests/parity, TAreas and TSpecial). An area is (r1, c1, r2, c2)."""

from ..errors import VBANotImplemented


def joins(a, b):
    """Whether two areas together are one rectangle: one holds the other, or they have the same rows (or columns)
    and touch or overlap."""
    if holds(a, b) or holds(b, a):
        return True
    if (a[1], a[3]) == (b[1], b[3]) and a[0] <= b[2] + 1 and b[0] <= a[2] + 1:
        return True
    return (a[0], a[2]) == (b[0], b[2]) and a[1] <= b[3] + 1 and b[1] <= a[3] + 1


def holds(a, b):
    return a[0] <= b[0] and a[1] <= b[1] and a[2] >= b[2] and a[3] >= b[3]


def _box(a, b):
    return min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3])


def overlap(a, b):
    r1, c1, r2, c2 = max(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), min(a[3], b[3])
    return (r1, c1, r2, c2) if r1 <= r2 and c1 <= c2 else None


def union(areas):
    """Union's areas, one added after another: an area that makes one rectangle with an area already there (the one
    added last first) takes it in, and the two go to the end as one, to be joined again; any other goes to the end.
    So Union(A1, A2) is A1:A2 and Union(A1:A3 and C1, A2) is C1 then A1:A3. Two areas that overlap but make no
    rectangle stay two, and their shared cells count twice."""
    out = []
    for new in areas:
        while True:
            i = next((i for i in range(len(out) - 1, -1, -1) if joins(out[i], new)), None)
            if i is None:
                out.append(new)
                break
            new = _box(out.pop(i), new)
    return out


def intersect(left, right):
    """Intersect's areas: each area of the first range met with each of the second's in turn, joined as Union joins
    them."""
    return union([o for a in left for b in right if (o := overlap(a, b)) is not None])


class _Pieces:
    """The areas SpecialCells builds, a cell at a time: a cell joins the area it makes a rectangle with that has been
    there longest, and the two then join others the same way. Areas are kept by their edges, so that the one a new
    area may join is found without looking through them all; where the range's areas overlap (a cell may come twice,
    and land in an area already there) they are looked through."""

    def __init__(self, overlapping):
        self.areas, self.seq, self.overlapping = {}, 0, overlapping
        self.edges = ({}, {}, {}, {})  # by left, right, top and bottom edge: (rows or columns, the edge) -> key

    @staticmethod
    def _edges(a):
        return (a[0], a[2], a[1]), (a[0], a[2], a[3]), (a[1], a[3], a[0]), (a[1], a[3], a[2])

    def _put(self, area):
        self.seq += 1
        self.areas[self.seq] = area
        for index, edge in zip(self.edges, self._edges(area), strict=True):
            index[edge] = self.seq

    def _take(self, key):
        area = self.areas.pop(key)
        for index, edge in zip(self.edges, self._edges(area), strict=True):
            if index.get(edge) == key:
                del index[edge]
        return area

    def _partner(self, a):
        if self.overlapping:  # a cell already there stays in its area
            held = [k for k, b in self.areas.items() if holds(b, a)]
            return min(held or (k for k, b in self.areas.items() if joins(b, a)), default=None)
        left, right, top, bottom = self.edges
        keys = (left.get((a[0], a[2], a[3] + 1)), right.get((a[0], a[2], a[1] - 1)), top.get((a[1], a[3], a[2] + 1)),
                bottom.get((a[1], a[3], a[0] - 1)))  # fmt: skip
        return min((k for k in keys if k is not None), default=None)

    def add(self, new):
        while (key := self._partner(new)) is not None:
            new = _box(self._take(key), new)
        self._put(new)


def scattered(cells, ranges):
    """The areas SpecialCells gives for these cells (a set of (row, column)) found in the range's areas `ranges`:
    taken from the last area to the first, and in each from its last cell back to its first, row by row, as _Pieces
    joins them; then each area under the first of the range's areas that holds its top-left cell, in that order,
    and within each by its bottom row, then its column. Recorded for every shape tried (TSpecial sc_shapes, sc_kinds,
    sc_more2). Where the range's areas overlap, a cell in two is met twice: whether Excel passes over it the second
    time or takes it again is not known, and the answer is given only where both come to the same areas."""
    overlapping = any(overlap(a, b) for i, a in enumerate(ranges) for b in ranges[i + 1 :])
    found = _scatter(cells, ranges, overlapping, again=True)
    if overlapping and found != _scatter(cells, ranges, overlapping, again=False):
        raise VBANotImplemented(
            "SpecialCells of a range whose areas overlap, where how Excel meets a cell twice matters"
        )
    return found


def _scatter(cells, ranges, overlapping, again):
    pieces, met = _Pieces(overlapping), set()
    for r1, c1, r2, c2 in reversed(ranges):
        for cell in sorted(((r, c) for r, c in cells if r1 <= r <= r2 and c1 <= c <= c2), reverse=True):
            if again or cell not in met:
                pieces.add((*cell, *cell))
                met.add(cell)

    def place(area):
        home = next(i for i, a in enumerate(ranges) if a[0] <= area[0] <= a[2] and a[1] <= area[1] <= a[3])
        return home, area[2], area[1]

    return sorted(pieces.areas.values(), key=place)


def blocks(rows, cols):
    """The areas of the cells in these rows and columns (both sorted runs (first, last)): a rectangle for each run of
    rows and run of columns, by rows then columns. What SpecialCells gives for the visible cells of one area, which
    is the same as scattered() would give, without going through the cells."""
    return [(r1, c1, r2, c2) for r1, r2 in rows for c1, c2 in cols]


def runs(numbers):
    """Runs of consecutive numbers, from sorted numbers: [(first, last), ...]."""
    out = []
    for n in numbers:
        if out and out[-1][1] == n - 1:
            out[-1] = (out[-1][0], n)
        else:
            out.append((n, n))
    return out


def shown(first, last, hidden):
    """The runs of rows (or columns) from first to last that are not hidden: hidden is a set."""
    if not hidden:
        return [(first, last)]
    out, start = [], first
    for n in sorted(h for h in hidden if first <= h <= last):
        if n > start:
            out.append((start, n - 1))
        start = n + 1
    if start <= last:
        out.append((start, last))
    return out


def size(area):
    return (area[2] - area[0] + 1) * (area[3] - area[1] + 1)


def cells_of(areas, limit):
    """Every cell of the areas, a set of (row, column); a great many is not looked through."""
    if sum(size(a) for a in areas) > limit:
        raise VBANotImplemented("SpecialCells over a great many cells")
    return {(r, c) for r1, c1, r2, c2 in areas for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
