"""VBA's own Collection, as Excel for Mac answers it (tests/parity, TColl): items counted from 1, each under a key of
text or none, and the error numbers macros lean on. A key used twice is error 457, a key not there error 5, a number
out of range error 9, and any item asked of an empty collection error 5."""

from decimal import Decimal

from .errors import VBANotImplemented, VBARuntimeError
from .values import EMPTY, NULL, VBAArray, VBAObject, default_value, to_long, to_number, type_name

_KEY_USED = (457, "This key is already associated with an element of this collection")
_INVALID = (5, "Invalid procedure call or argument")
_OUT_OF_RANGE = (9, "Subscript out of range")
_MISMATCH = (13, "Type mismatch")


def fold(key):
    """A key as Collection compares it: without regard to case, and ß the same as ss (TColl co_fold, co_unique).
    Recorded for printable ASCII and the letters of Latin-1; how VBA compares other characters is not known."""
    if not all(" " <= ch <= "~" or "\xc0" <= ch <= "\xff" for ch in key):
        raise VBANotImplemented(f"a Collection key with characters other than ASCII and Latin-1's letters: {key!r}")
    return key.casefold()


class _Entry:
    __slots__ = ("value", "key")

    def __init__(self, value, key):
        self.value, self.key = value, key


class _Walk:
    """Where a For Each is: the place of the item it goes to next, taken as it gave the one before (None when that
    was the last). An item added or removed before that place moves it; removing the item there loses it."""

    __slots__ = ("next", "lost")

    def __init__(self, place):
        self.next, self.lost = place, False


class Collection(VBAObject):
    vba_type_name = "Collection"

    def __init__(self):
        self.entries = []
        self.keys = {}  # folded key -> entry
        self.walks = []  # the For Each loops going through it

    def get_count(self):
        return len(self.entries)

    def get_item(self, index):
        value = self._find(index)[0].value
        return value.copy() if isinstance(value, VBAArray) else value  # c(1)(0) = 7 changes a copy

    def vba_index(self, args, kwargs):
        if kwargs or len(args) != 1:
            raise VBANotImplemented("a Collection's item asked for with other than one argument")
        return self.get_item(args[0])

    def vba_default_get(self):  # x = c: Item, the default member, wants an index
        raise VBARuntimeError(450, "Wrong number of arguments or invalid property assignment")

    def vba_let_index(self, args, kwargs, value):
        """c(1) = 5: error 438, whether the item is a value or a Range (TColl co_errors, co_objlet)."""
        try:
            self.vba_index(args, kwargs)
        except VBARuntimeError as err:  # which error comes first, this or 438, is not known
            raise VBANotImplemented(f"giving a value to a Collection item not there ({err.description})") from err
        raise VBARuntimeError(438, "Object doesn't support this property or method")

    def vba_let_call(self, name, args, kwargs, value):
        """c.Item(1) = 5: an item that is an object takes the value as its own (a Range: TColl co_objlet); any other
        is error 451."""
        item = self.vba_member(name, args, kwargs)
        if not isinstance(item, VBAObject):
            raise VBARuntimeError(
                451, "Property let procedure not defined and property get procedure did not return an object"
            )
        item.vba_default_let(value)

    def m_add(self, item, key=None, before=None, after=None):
        """Add the item at the end, or before or after the one `before` or `after` names. An array is kept as it is
        now; an object is kept itself. Where more than one thing is wrong, which error Excel gives is not known."""
        errors, folded, place = set(), None, len(self.entries)
        if key is not None:
            key = default_value(key)  # a Range gives its value
            if isinstance(key, VBAArray):
                raise VBANotImplemented("an array as a Collection key")
            if not isinstance(key, str):
                errors.add(_MISMATCH)
            elif (folded := fold(key)) in self.keys:
                errors.add(_KEY_USED)
        if before is not None and after is not None:
            errors.add(_INVALID)
        for where, past in ((before, 0), (after, 1)):
            if where is not None:
                where = default_value(where)
                if isinstance(where, bool) or where is EMPTY or where is NULL:
                    raise VBANotImplemented(f"Collection.Add before or after {type_name(where)}")
                try:
                    place = self._place(where) + past
                except VBARuntimeError as err:
                    errors.add((err.number, err.description))
        if len(errors) > 1:
            raise VBANotImplemented(f"Collection.Add with more than one thing wrong: errors {sorted(errors)}")
        if errors:
            raise VBARuntimeError(*errors.pop())
        if isinstance(item, VBAArray):
            item = item.copy()
        entry = _Entry(item, folded)
        self.entries.insert(place, entry)
        if folded is not None:
            self.keys[folded] = entry
        for walk in self.walks:
            if walk.next is not None and place <= walk.next:
                walk.next += 1

    def m_remove(self, index):
        place = self._place(index)
        entry = self.entries.pop(place)
        if entry.key is not None:
            del self.keys[entry.key]
        for walk in self.walks:
            if walk.next is not None and place < walk.next:
                walk.next -= 1
            elif walk.next == place:
                walk.lost = True

    def vba_iter(self):
        """For Each: the items in turn, as the loop leaves the collection. Excel takes the item it goes to next as it
        gives the one before: an item added before that one is passed over, one added after it is met, and one
        removed is not (TColl co_each, co_each2). What it does when the loop removes that very item is not known."""
        walk = _Walk(0 if self.entries else None)
        self.walks.append(walk)
        try:
            while walk.next is not None:
                if walk.lost:
                    raise VBANotImplemented("For Each over a Collection that removes the item it goes to next")
                place = walk.next
                walk.next = place + 1 if place + 1 < len(self.entries) else None
                value = self.entries[place].value
                yield value.copy() if isinstance(value, VBAArray) else value
        finally:
            self.walks.remove(walk)

    def _named(self, index):
        """What `index` names an item by: ("key", the key folded) or ("number", counting from 1)."""
        index = default_value(index)  # a Range names an item by its value
        if isinstance(index, str):
            return "key", fold(index)
        if isinstance(index, (int, float, Decimal)) or index is EMPTY:  # True is -1 and Empty 0: error 9
            if not -(2**31) <= to_number(index) < 2**31:
                raise VBANotImplemented(f"a Collection's item {index!r}, past the range of a Long")
            return "number", to_long(index)
        if index is NULL:
            if not self.entries:
                raise VBANotImplemented("Null as the item of an empty Collection")
            raise VBARuntimeError(*_MISMATCH)
        raise VBANotImplemented(f"a Collection's item named by a {type_name(index)}")

    def _find(self, index):
        """(the entry `index` names, its place counting from 0), the place None where a key found it."""
        kind, name = self._named(index)
        if not self.entries:
            raise VBARuntimeError(*_INVALID)
        if kind == "number":
            if not 1 <= name <= len(self.entries):
                raise VBARuntimeError(*_OUT_OF_RANGE)
            return self.entries[name - 1], name - 1
        if name not in self.keys:
            raise VBARuntimeError(*_INVALID)
        return self.keys[name], None

    def _place(self, index):
        entry, place = self._find(index)
        return self.entries.index(entry) if place is None else place
