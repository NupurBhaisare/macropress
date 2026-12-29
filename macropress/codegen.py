"""Convert a workbook's VBA into a Python module that runs on the workbook.

Each procedure becomes a Python function. Where the VBA's jumps allow it, the code is
structured (if / while / for), with a GoTo out of a loop turned into `break` and
On Error Resume Next turned into a try/except around each statement. Otherwise the
procedure is written as a list of numbered steps, which reproduces any GoTo or
On Error GoTo exactly.
"""

import dataclasses
import datetime as dt
import functools
import keyword
import os
import re
from decimal import Decimal

from . import nodes as n
from .builtins import BUILTINS, FRAME_AWARE, VB_CONSTANTS
from .compiler import Compiler
from .errors import VBACompileError, VBANotImplemented, VBAParseError
from .excel import XL_CONSTANTS, Globals, Sheet
from .values import (
    EMPTY,
    NOTHING,
    NULL,
    NUMERIC_TYPES,
    is_object_type,
    normalise_type,
    op_add,
    op_concat,
    op_div,
    op_intdiv,
    op_mod,
    op_mul,
    op_neg,
    op_sub,
)
from .vbparse import NEW_ENUM, parse_procedure

CANONICAL = {
    name.lower(): name
    for name in [
        "Len",
        "Left",
        "Right",
        "Mid",
        "Trim",
        "LTrim",
        "RTrim",
        "UCase",
        "LCase",
        "InStr",
        "InStrRev",
        "Replace",
        "Split",
        "Join",
        "StrComp",
        "StrReverse",
        "Space",
        "String",
        "Chr",
        "Asc",
        "Val",
        "Str",
        "CStr",
        "CInt",
        "CLng",
        "CDbl",
        "CSng",
        "CDec",
        "CCur",
        "CBool",
        "CDate",
        "CVar",
        "CByte",
        "Int",
        "Fix",
        "Abs",
        "Sgn",
        "Sqr",
        "Exp",
        "Log",
        "Round",
        "Now",
        "Date",
        "Time",
        "Timer",
        "Year",
        "Month",
        "Day",
        "Hour",
        "Minute",
        "Second",
        "Weekday",
        "DateSerial",
        "TimeSerial",
        "DateAdd",
        "DateDiff",
        "DateValue",
        "TimeValue",
        "Format",
        "IsEmpty",
        "IsNull",
        "IsNumeric",
        "IsDate",
        "IsArray",
        "IsObject",
        "IsError",
        "IsMissing",
        "TypeName",
        "VarType",
        "Array",
        "UBound",
        "LBound",
        "IIf",
        "Choose",
        "CVErr",
        "RGB",
        "MsgBox",
        "InputBox",
        "Environ",
        "DoEvents",
        "Randomize",
        "Rnd",
    ]
}

# VBA's own functions and statements the model does not cover. A call to one stops the conversion as "not modelled":
# "not defined" would read as a mistake in the macro.
NOT_MODELLED = {
    name.lower(): (name, reason)
    for reason, names in {
        "it starts another application or library": "CreateObject GetObject CallByName",
        "it uses files and folders": (
            "Dir CurDir FileCopy FileDateTime FileLen GetAttr SetAttr Kill MkDir RmDir ChDir ChDrive FreeFile EOF LOF "
            "Loc Seek Reset"
        ),
        "it reaches outside the workbook": (
            "Shell SendKeys AppActivate Beep Command GetSetting GetAllSettings SaveSetting DeleteSetting LoadPicture"
        ),
        "it shows a UserForm": "Load Unload",
        "it runs code held in text": "Run ExecuteExcel4Macro",
        "it is not covered yet": (
            "StrConv Filter FormatCurrency FormatNumber FormatPercent FormatDateTime MonthName WeekdayName DatePart Hex "
            "Oct AscW Atn Cos Sin Tan Pmt PPmt IPmt PV FV NPV IRR MIRR NPer Rate DDB SLN SYD Partition QBColor GoSub"
        ),
    }.items()
    for name in names.split()
}


# Excel's own objects that are not modelled, by the names VBA code uses without a qualifier. Read as an undeclared
# variable, Windows(1).Zoom = 80 would be "object required", an error On Error Resume Next skips.
NOT_MODELLED_GLOBALS = {
    name.lower(): name
    for name in (
        "ActiveChart ActivePrinter Windows Charts CommandBars Dialogs AddIns UserForms Assistant "
        "ThisCell Excel4MacroSheets DialogSheets"
    ).split()
}
DICTIONARY = "Scripting.Dictionary is not modelled (it exists only in Excel for Windows, not recorded there yet)"


def new_object(type_name, what):
    """Refuse `New type_name` unless it makes a Collection, the one object of its own VBA lets a macro make."""
    key = normalise_type(type_name)
    if key == "dictionary":
        raise VBANotImplemented(f"{what}: {DICTIONARY}")
    if key != "collection":
        raise VBANotImplemented(what)


# What TypeOf x Is ... can ask for beside the project's own classes: objects the model has, under their own names.
TYPEOF_NAMES = {"object", "collection", "range", "worksheet", "workbook"}
# Libraries a type can be named with. What they hold is not the project's own, whatever its name.
TYPE_LIBRARIES = {"vba", "excel", "office", "msforms", "stdole", "scripting"}


class Code(str):
    """A declared type as the generated code writes it (M_Person, T_Point, rt.FixedText(5)), which is also its repr.
    `definition` is what declares it: a class module, a Type, or None for a String * n."""

    def __new__(cls, text, definition=None):
        self = super().__new__(cls, text)
        self.definition = definition
        return self

    def __repr__(self):
        return str(self)


def definition(type_name):
    """What of the project declares a type: a class module or a Type; None for VBA's and Excel's own."""
    return type_name.definition if isinstance(type_name, Code) else None


def proc_key(src):
    """A procedure's key in its module: the Get, Let and Set of a property are three procedures of one name."""
    return " ".join([src.name.lower(), *src.kind.split()[1:]])


def returns(proc):
    """Whether a procedure gives a value, through the variable of its own name."""
    return proc.kind in ("function", "property get")


# The libraries VBA's own functions can be named with: VBA.Left, Strings.Trim, DateTime.Now.
VBA_LIBRARIES = {"vba", "strings", "datetime", "conversion", "information", "interaction", "math", "financial"}

# How a comparison reads a number against a string goes by how each side is declared (values.compare): a numeric
# type "n", a String "s", or a Variant "v". What a VBA function returns, where it is not a Variant; with a type
# character (Left$) every one of them returns a String.
FUNCTION_KINDS = {
    **dict.fromkeys("cstr replace join strreverse typename inputbox".split(), "s"),
    **dict.fromkeys(
        "cint clng cdbl csng cbyte ccur cbool cdate len instrrev asc val sqr exp log rgb timer rnd ubound lbound "
        "vartype isnumeric isdate isempty isnull isarray iserror ismissing isobject msgbox".split(),
        "n",
    ),
}
ARITHMETIC = ("+", "-", "*", "/", "\\", "mod", "^")
PASS_ON = {"abs", "int", "fix", "cdbl"}  # what an infinity goes through on its way to a Double; not Round, Sqr, CSng
PLAIN = ("+", "-", "*", "/")
LOOK_UP = set("range cells rows columns offset resize usedrange currentregion worksheets sheets activesheet".split())
GIVE_VARIANTS = {"round", "iif", "choose", "switch", "cvar"}
SHEET_FUNCTION_NUMBERS = set(  # the methods of WorksheetFunction recorded giving a Double, not a Variant (TDivideIn)
    "sum sumif sumifs sumproduct product subtotal count counta countif countifs countblank average median max min "
    "large small stdev round roundup".split()
)
MEMBER_KINDS = {
    **dict.fromkeys(("name", "address", "codename"), "s"),
    **dict.fromkeys(("row", "column", "count", "index"), "n"),
}


def type_kind(type_name):
    if isinstance(type_name, Code):
        return "v" if type_name.definition is not None else "s"  # an object; a String * n
    t = normalise_type(type_name)
    if t == "string":
        return "s"
    return "n" if t in NUMERIC_TYPES or t in ("boolean", "date") else "v"


def _undefined(proc, name):
    """The error for a call to `name` that no procedure, VBA function or Excel global answers."""
    known = NOT_MODELLED.get(name.lower())
    if known:
        return VBANotImplemented(f"{proc.name}: {known[0]} is not modelled ({known[1]})")
    return VBACompileError(f"{proc.name}: Sub or Function not defined: {name}")


BINOPS = {
    "+": "add",
    "-": "sub",
    "*": "mul",
    "/": "div",
    "\\": "idiv",
    "mod": "mod",
    "^": "pow_",
    "&": "cat",
    "and": "and_",
    "or": "or_",
    "xor": "xor",
    "eqv": "eqv",
    "imp": "imp",
    "=": "eq",
    "<>": "ne",
    "<": "lt",
    ">": "gt",
    "<=": "le",
    ">=": "ge",
    "like": "like",
    "is": "is_",
}
# Properties that give the same object each time, as long as what they are asked of is the same
SAME_OBJECTS = {"application", "thisworkbook", "worksheetfunction", "font", "interior", "borders", "pagesetup", "sort"}
COMPARISONS = {"eq", "ne", "lt", "gt", "le", "ge", "like"}

GLOBAL_MEMBERS = {name.split("_", 1)[1] for name in dir(Globals) if name.startswith(("get_", "m_"))}
SHEET_RELATIVE = {"range", "cells", "rows", "columns", "evaluate"}  # in a sheet's module, these are that sheet's
RESERVED = {"rt", "xl", "v", "w", "st", "pc", "os", "sys", "BUTTONS", "MACROS"}


def ident_ok(name):
    return name.isidentifier() and not keyword.iskeyword(name)


# Names that Python's own numbers, text and dates answer to (s.count, x.real). A VBA value that is no object must say
# so when asked for one (error 424), so these members are asked through rt.member, never as Python attributes.
PYTHON_ATTRIBUTES = {a for t in (int, float, str, bool, dt.datetime, Decimal, type(None)) for a in dir(t)}


def member_ok(name):
    return ident_ok(name) and name not in PYTHON_ATTRIBUTES


def py_ident(name):
    """`name` as a Python identifier. A workbook's VBA project names its modules and procedures; nothing checks
    those names before they reach the generated code."""
    ident = "".join(ch if ("a" + ch).isidentifier() else "_" for ch in name)
    if not ident.isidentifier():
        ident = "_" + ident
    return ident + "_" if keyword.iskeyword(ident) else ident


class Conversion:
    """Generates one Python module for a VBA project and a set of entry points."""

    def __init__(self, project, workbook_name, entry_points, force_flat=False):
        self.project = project
        self.workbook_name = workbook_name
        self.entry_points = entry_points  # [(button caption or None, macro name)]
        self.force_flat = force_flat
        self.procs = {}  # (module lower, proc lower) -> (module, src, proc)
        self.py_names = {}
        self.module_ids = {}  # module name -> its M_ variable in the generated code
        self.structured = {}
        self.missing = []  # entry points whose macro is not in the project: [(caption, macro)]
        self.object_modules = {  # a sheet's module or the workbook's, by name: in code, its name stands for the object
            m.name.lower(): m for m in project.modules.values() if m.kind in ("document", "workbook")
        }
        modules = list(project.modules.values())
        self.externals = {k: v for m in modules for k, v in m.externals.items()}  # Declare: name -> (name, library)
        self.enums = {k: v for m in modules for k, v in m.enums.items()}  # Enum name -> its members
        self.classes = {m.name.lower(): m for m in modules if m.kind == "class"}
        self.forms = {m.name.lower(): m.name for m in modules if m.kind == "form"}
        self.own_types = bool(self.classes) or any(m.types for m in modules)  # else none of what follows matters
        self.used_classes = {}  # those the converted procedures use: name lower -> module
        self.member_names = set()  # what the used classes let other code call
        self.type_ids = {}  # id of a Type ... End Type -> (its T_ variable in the generated code, its TypeDef)
        decls = [x for m in modules for d in m.declarations for x in getattr(d, "decls", ())]
        self.new_arrays = {x.name.lower() for x in decls if x.is_new and (x.bounds is not None or x.dynamic)}
        self.sheet_procs = {}  # name lower -> [(module, src)]: what sheets' modules let other code call, and no sheet has
        for m in (m for m in modules if m.kind == "document"):
            for key, src in m.procedures.items():
                if src.scope != "Private" and not Sheet.vba_has_member(Sheet, src.name):
                    self.sheet_procs.setdefault(key.split()[0], []).append((m, src))
        self.reached = {}  # those a converted procedure may call through an object: name lower -> [(module, src)]

    # --- the project's own types ---
    @staticmethod
    def check_seen(found, what):
        """Stop at a Private Type in something other modules can use, which VBA does not compile."""
        if isinstance(found, n.TypeDef) and found.scope == "Private":
            raise VBACompileError(f"{found.name}, a Private Type, in {what}")

    def declared(self, name, module):
        """The class module or the Type ... End Type that a type's name stands for in `module`: its own Type first, then
        another module's Public one, then a class. None for VBA's and Excel's types."""
        qualifier, _, key = name.lower().rpartition(".")
        if not self.own_types or qualifier in TYPE_LIBRARIES:
            return None
        if key in module.types and qualifier in ("", module.name.lower()):
            return module.types[key]
        others = [m for m in self.project.modules.values() if key in m.types and qualifier in ("", m.name.lower())]
        for mod in others:
            if mod.types[key].scope != "Private":
                return mod.types[key]
        if key not in self.classes and others:
            raise VBACompileError(f"user-defined type not defined: {name} (Private to {others[0].name})")
        return self.classes.get(key)

    def type_name(self, name, what, module, consts=None):
        """A declared type as the generated code names it: an Enum is a Long."""
        found = self.declared(name, module)
        if isinstance(found, n.TypeDef):
            return Code(self.type_id(found), found)
        if found is not None:
            if found.name.lower() not in self.used_classes:
                raise VBANotImplemented(f"{what}: the class {found.name}, used here")
            return Code(self.module_id(found), found)
        key = normalise_type(name)
        if key in self.forms:
            raise VBANotImplemented(f"{what}: the UserForm {self.forms[key]}")
        if name.startswith("string *"):
            size = name.partition("*")[2].strip()
            length = int(size) if size.isdigit() else const_value(n.Name(size), consts or {}, self, module)
            if not isinstance(length, int) or not 1 <= length <= 65526:
                raise VBACompileError(f"{what}: String * {size}")
            return Code(f"rt.FixedText({length})")
        return "long" if key in self.enums else name

    def new_code(self, name, what, module):
        """The code of New: a class of the project, or a Collection."""
        found = self.declared(name, module)
        if isinstance(found, n.TypeDef):
            raise VBACompileError(f"{what}: {found.name} is a Type, which has no New")
        if found is None:
            new_object(name, what)
            return repr(name)
        return str(self.type_name(name, what, module))

    def type_id(self, user):
        """The T_ variable of a Type in the generated code."""
        if id(user) not in self.type_ids:
            self.check_type(user, ())
            ident = f"T_{py_ident(user.name)}"
            taken = {name for name, _ in self.type_ids.values()}
            if ident in taken:
                ident = f"T_{py_ident(user.module.name)}_{py_ident(user.name)}"
            while ident in taken:
                ident += "_"
            self.type_ids[id(user)] = (ident, user)
        return self.type_ids[id(user)][0]

    def check_type(self, user, within):
        """Stop at what VBA does not compile in a Type: one holding itself, or a Public one in an object's module."""
        if user in within:
            raise VBACompileError(f"Type {user.name} holds itself")
        if user.scope != "Private" and user.module.kind != "standard":
            raise VBACompileError(f"Type {user.name}: a Public Type in {user.module.name}, an object's module")
        for decl in user.fields:
            inner = self.declared(decl.type_name, user.module)
            if isinstance(inner, n.TypeDef):
                self.check_type(inner, (*within, user))

    def check_class(self, module):
        """Stop at a class that does what is not modelled, or that VBA does not compile."""
        name = f"the class {module.name}"
        if module.decl_error:
            raise VBAParseError(module.decl_error)
        if module.implements:
            raise VBANotImplemented(f"{name}: Implements {module.implements[0]}")
        if module.events:
            raise VBANotImplemented(f"{name}: its events (Event {module.events[0]})")
        if not self.ends_quietly(module):
            raise VBANotImplemented(
                f"{name}: its Class_Terminate, which Excel runs as the last variable holding an object lets go of it"
            )
        for d in module.declarations:
            if (getattr(d, "scope", None) or "").lower() not in ("public", "global"):
                continue
            if isinstance(d, n.Const) and not {c[0] for c in d.defs} <= set(sum(module.enums.values(), [])):
                raise VBACompileError(f"{name}: a Public Const")
            for decl in getattr(d, "decls", ()):
                fixed = decl.type_name.startswith("string *")
                user = isinstance(self.declared(decl.type_name, module), n.TypeDef)
                if decl.bounds is not None or decl.dynamic or fixed or user:
                    raise VBACompileError(f"{name}: {decl.name}, a Public array, String * n or Type of a class")

    def ends_quietly(self, module):
        """Whether the class has no Class_Terminate, or one that only lets go of the object's own variables: no code
        can tell when that runs."""
        src = module.procedures.get("class_terminate")
        if src is None:
            return True
        body = self.parse(module, src).body
        own = {decl.name.lower() for d in [*module.declarations, *body] if isinstance(d, n.Dim) for decl in d.decls}

        def lets_go(s):
            if isinstance(s, n.Assign) and isinstance(s.target, n.Name) and isinstance(s.value, n.Name):
                return s.is_set and s.value.name.lower() == "nothing" and s.target.name.lower() in own
            if isinstance(s, n.Erase):
                return all(isinstance(name, str) and name.lower() in own for name in s.names)
            return isinstance(s, (n.Dim, n.OnError))

        return all(map(lets_go, body))

    # --- what to convert ---
    @staticmethod
    def own(module, key, use="get"):
        """The module's procedure of that name; of a property, the one for that use: get, let or set."""
        if use == "get" and key in module.procedures:
            return module.procedures[key]
        return module.procedures.get(f"{key} {use}")

    def find(self, name, module=None, use="get"):
        """The procedure a name stands for in `module`, as (module, src), or (None, None). A class's own are found only
        from inside it."""
        key = name.lower()
        if "." in key:  # Module1.Macro, as a button can name it
            mod_name, _, key = key.rpartition(".")
            mod = next((m for m in self.project.modules.values() if m.name.lower() == mod_name), None)
            src = self.own(mod, key, use) if mod is not None and mod.kind != "class" else None
            return (mod, src) if src is not None else (None, None)
        if module is not None and (src := self.own(module, key, use)) is not None:
            return module, src
        for mod in self.project.modules.values():
            src = self.own(mod, key, use)
            if src is not None and mod.kind != "class" and (src.scope != "Private" or mod is module):
                return mod, src
        return None, None

    def parse(self, module, src):
        """The procedure, parsed. One of a class that cannot be read becomes a procedure that stops the run: nothing
        tells beforehand whether the macro calls it."""
        key = (module.name.lower(), proc_key(src))
        if key in self.procs:
            return self.procs[key][2]
        try:
            proc = parse_procedure(src)
        except (VBAParseError, VBANotImplemented) as err:
            if module.kind != "class":
                raise
            stop = n.Unsupported("procedure", str(err), line=src.first_line)
            proc = n.Procedure(src.name, src.kind, [], [stop], unread=True)
        self.name_alone(proc, module, src)
        proc.module = module
        return proc

    def name_alone(self, proc, module, src):
        """Module1.Total, a variable or a constant named with its module, made Total: what the name alone stands for."""
        named = {}
        for mod in self.project.modules.values():
            if mod.kind == "standard" and re.search(rf"(?i)(?<![\w.]){re.escape(mod.name)}\s*\.", src.text):
                named[mod.name.lower()] = mod
        own = {p.name.lower() for p in proc.params} | {proc.name.lower()} if named else set()
        for s in walk_statements(proc.body) if named else ():
            own |= {d.name.lower() for d in s.decls} if isinstance(s, n.Dim) else set()

        def alone(e):
            mod = named.get(e.obj.name.lower()) if isinstance(e, n.Member) and isinstance(e.obj, n.Name) else None
            if mod is None or mod.name.lower() in own:
                return e
            key = e.name.lower()
            if key not in declared_names(mod, private=mod is module):
                if key in declared_names(mod, private=True):
                    raise VBACompileError(f"{proc.name}: {mod.name}.{e.name}, which is Private")
                return e
            others = [m for m in self.project.modules.values() if m is not mod]
            if key in own or any(key in declared_names(m, private=m is module) for m in others if m.kind != "class"):
                raise VBANotImplemented(f"{proc.name}: {mod.name}.{e.name}, where another {e.name} is declared too")
            return n.Name(e.name)

        if named:
            replace_nodes(proc.body, alone)

    def uses(self, module, proc):
        """What a procedure calls and which classes it uses, as [(module, src)] still to convert."""
        called, types, members = _names(proc.body)
        types |= {p.type_name for p in proc.params} | {proc.return_type}
        out = [found for name in called for use in ("get", "let", "set") if (found := self.find(name, module, use))[1]]
        if self.own_types:
            for name in called:  # another module's variable, or a class with VB_PredeclaredId
                key = name.partition(".")[0].lower()
                if key in self.classes and self.classes[key].predeclared:
                    types.add(key)
                for mod in self.project.modules.values():
                    if mod.kind != "class" and key in public_variables(mod):
                        out += self.module_uses(mod)
            out += self.class_uses(types, module)
        for name in {e.name.lower() for e in members if self.sheet_procs}:
            if name in self.sheet_procs and any(
                self.untyped(e.obj, module, proc) for e in members if e.name.lower() == name
            ):
                self.reached[name] = self.sheet_procs[name]
                out += self.sheet_procs[name]
        return out

    def untyped(self, e, module, proc):
        """Whether an expression can be a sheet that VBA only finds at run time: what is declared As Object or a
        Variant, ActiveSheet, and what a call or a property gives."""
        if not isinstance(e, n.Name):
            return not isinstance(e, (n.Literal, n.New))
        key = e.name.lower()
        own = [p for p in proc.params] + [x for s in walk_statements(proc.body) for x in getattr(s, "decls", ())]
        own += [x for d in module.declarations for x in getattr(d, "decls", ())]
        own += [x for m in self.project.modules.values() for d in m.declarations for x in getattr(d, "decls", ())]
        found = next((x for x in own if x.name.lower() == key), None)
        return normalise_type(found.type_name) in ("variant", "object") if found is not None else key == "activesheet"

    def module_uses(self, module):
        """The same for the variables a module declares."""
        for name in public_variables(module) if module.kind == "standard" else ():
            decl = next(x for d in module.declarations for x in getattr(d, "decls", ()) if x.name.lower() == name)
            self.check_seen(self.declared(decl.type_name, module), f"the Public variable {decl.name}")
        return self.class_uses({x.type_name for d in module.declarations for x in getattr(d, "decls", ())}, module)

    def class_uses(self, types, module):
        out = []
        for name in sorted(types):
            found = self.declared(name, module)
            if isinstance(found, n.TypeDef):
                if id(found) not in self.type_ids:
                    self.type_id(found)
                    for decl in found.fields:
                        if decl.is_new:
                            raise VBANotImplemented(f"{found.name}.{decl.name} As New {decl.type_name}, in a Type")
                        if found.scope != "Private":
                            self.check_seen(
                                self.declared(decl.type_name, found.module), f"the Public Type {found.name}"
                            )
                    out += self.class_uses({decl.type_name for decl in found.fields}, found.module)
            elif found is not None and found.name.lower() not in self.used_classes:
                self.check_class(found)
                self.used_classes[found.name.lower()] = found
                self.member_names |= {k.split()[0] for k, src in found.procedures.items() if src.scope != "Private"}
                self.member_names |= public_variables(found)
                out += [(found, src) for src in found.procedures.values()] + self.module_uses(found)
        return out

    def collect(self):
        todo = []
        for label, macro in self.entry_points:
            module, src = self.find(macro)
            if src is None:  # a button left pointing at a deleted macro, or at another workbook's
                self.missing.append((label, macro))
                continue
            todo.append((module, src))
        while todo:
            module, src = todo.pop()
            key = (module.name.lower(), proc_key(src))
            if key in self.procs:
                continue
            if module.decl_error:
                raise VBAParseError(module.decl_error)
            proc = self.parse(module, src)
            self.procs[key] = (module, src, proc)
            todo += self.uses(module, proc)
            if self.own_types:
                todo += self.module_uses(module)
        used = set()
        for (mkey, pkey), (module, _src, proc) in sorted(self.procs.items()):
            name = proc.name if ident_ok(proc.name) and proc.name not in RESERVED else f"{py_ident(proc.name)}_"
            kind = "".join(f"_{word}" for word in proc.kind.split()[1:])  # Rate_get, Rate_let
            name += kind
            if name.lower() in used or module.kind == "class":
                name = f"{py_ident(module.name)}_{py_ident(proc.name)}{kind}"
            while name.lower() in used:
                name += "_"
            used.add(name.lower())
            self.py_names[(mkey, pkey)] = name

    def py_name(self, module, src):
        return self.py_names[(module.name.lower(), proc_key(src))]

    def module_id(self, module):
        """The module's M_ variable: a valid identifier, and one per module, whatever the module is called."""
        if module.name not in self.module_ids:
            ident = f"M_{py_ident(module.name)}"
            while ident in self.module_ids.values():
                ident += "_"
            self.module_ids[module.name] = ident
        return self.module_ids[module.name]

    # --- output ---
    def source(self, out_path=None, runtime_dir=None):
        self.collect()
        lines = []
        buttons = [(label, macro) for label, macro in self.entry_points if label and (label, macro) not in self.missing]
        doc = [f"Python converted by macropress from the VBA of {self.workbook_name}.", ""]
        if buttons:
            doc.append("Buttons:")
            doc += [f"  {label!r:45} -> {macro}" for label, macro in buttons]
            doc.append("")
        script = os.path.basename(out_path) if out_path else "this_file.py"
        example = " ".join(f'--button "{label}"' for label, _ in buttons[:2]) or f"--macro {self.entry_points[0][1]}"
        doc += [
            "Run it on a workbook (the input file is never modified):",
            f"  python3 {script} INPUT.xlsm OUTPUT.xlsm {example}",
            "",
            "Each step shows the VBA line it comes from. The code calls macropress.runtime (rt) to keep",
            "VBA's and Excel's behaviour: comparisons and empty cells, the active sheet and selection,",
            "grouped sheets, filters, copy and paste. It needs the macropress package on the Python path.",
        ]
        lines.append(doc_literal("\n".join(doc) + "\n"))
        lines += ["import os", "import sys", ""]
        if out_path and runtime_dir:
            rel = os.path.relpath(os.path.abspath(runtime_dir), os.path.dirname(os.path.abspath(out_path)))
            lines.append(f"sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), {rel!r}))")
        lines += ["from macropress import runtime as rt  # noqa: E402", ""]
        functions = []
        bodies = [walk_statements(proc.body) for _, _, proc in self.procs.values()]
        self.goes_on = any(isinstance(s, n.OnError) and s.mode != "goto0" for body in bodies for s in body)
        for key in sorted(self.procs, key=lambda k: (k[0], self.procs[k][1].first_line)):
            functions += ["", ""] + self.function(*self.procs[key])
        used = {module.name for module, _, _ in self.procs.values()} | set(self.module_ids)
        modules = sorted((m for m in self.project.modules.values() if m.name in used), key=lambda m: m.name)
        variables = [line for m in modules if m.kind != "class" for line in self.module_vars(m)]
        classes = [line for m in modules if m.kind == "class" for line in self.class_code(m)]
        done = 0
        while done < len(self.type_ids):  # a Type can bring in others as it is written
            ident, user = list(self.type_ids.values())[done]
            fields = [self.decl_tuple(decl, user.module, {}) for decl in user.fields]
            lines.append(f"{ident} = rt.RecordType({user.name!r}, lambda: {fields!r})")
            done += 1
        lines += classes + variables + functions
        for module in modules:
            if module.kind == "class":
                lines += ["", ""] + self.class_members(module)
        if self.reached:
            lines += ["", ""] + self.sheets_code()
        lines += ["", ""]
        lines.append("BUTTONS = {")
        for label, macro in buttons:
            module, src = self.find(macro)
            lines.append(f"    {label!r}: {self.py_name(module, src)},")
        lines.append("}")
        lines.append("MACROS = {")
        for _key, (module, src, proc) in sorted(self.procs.items()):
            if src.kind == "sub" and not proc.params and module.kind != "class":
                lines.append(f"    {proc.name!r}: {self.py_name(module, src)},")
        lines.append("}")
        lines += ["", "", 'if __name__ == "__main__":', "    sys.exit(rt.main(BUTTONS, MACROS, __doc__))", ""]
        return "\n".join(lines)

    def function(self, module, src, proc):
        """One procedure's Python function. In a class, one that is not modelled stops the run when it is called."""
        try:
            return ProcGen(self, module, src, proc).generate()
        except (VBAParseError, VBANotImplemented) as err:
            if module.kind != "class":
                raise
            name = self.py_name(module, src)
            return [
                f"def {name}(xl, me, *args, **kwargs):",
                f"    rt.not_modelled({f'{module.name}.{src.name}: {err}'!r})",
            ]

    def module_vars(self, module):
        decls = []
        for d in module.declarations:
            if isinstance(d, n.Dim):
                for decl in d.decls:
                    decls.append(self.decl_tuple(decl, module, {}))
        kind = f", kind={module.kind!r}" if module.kind != "standard" else ""
        return [
            f"{self.module_id(module)} = rt.Module({module.name!r}, decls={decls!r}, {self.options(module)}{kind}"
            f"{self.option_base(module)})"
        ]

    @staticmethod
    def options(module):
        opts = [o.lower() for o in module.options]
        return f"option_compare_text={'option compare text' in opts}, option_explicit={'option explicit' in opts}"

    @staticmethod
    def option_base(module):
        return ", option_base=1" if any(o.lower() == "option base 1" for o in module.options) else ""

    def class_code(self, module):
        """A class module: its variables, and what code outside it sees of them."""
        decls = [self.decl_tuple(x, module, {}) for d in module.declarations for x in getattr(d, "decls", ())]
        return [
            f"{self.module_id(module)} = rt.Class({module.name!r}, lambda: {decls!r}, "
            f"public={sorted(public_variables(module))!r}, {self.options(module)}{self.option_base(module)})"
        ]

    def sheets_code(self):
        """What sheets' modules let code call through an object that holds the sheet (o.Area, ActiveSheet.Area)."""
        lines, modules = ["SHEETS = {"], {m.name: m for found in self.reached.values() for m, _ in found}
        for name, module in modules.items():
            lines.append(f"    {name.lower()!r}: {{")
            for key, src in module.procedures.items():
                if any(src is x for _, x in self.reached.get(key.split()[0], ())):
                    lines.append(f"        {key!r}: {self.proc_code(module, src)},")
            lines.append("    },")
        return lines + ["}"]

    def proc_code(self, module, src):
        """A procedure as code calls it that finds it only at run time: rt.Proc(...)."""
        proc = self.parse(module, src)
        params = proc.params[:-1] if src.kind in ("property let", "property set") else proc.params
        least = sum(not p.optional and not p.paramarray for p in params)
        many = proc.unread or any(p.paramarray for p in params)
        names = [p.name.lower() for p in proc.params]
        more = f", {names!r}, {least}{', many=True' if many else ''}" if names or many else ""
        return f"rt.Proc({self.py_name(module, src)}{more})"

    def class_members(self, module):
        """What a class's functions are to code outside it, written after them."""
        ident = self.module_id(module)
        lines = [f"{ident}.procs = {{"]
        for key, src in module.procedures.items():
            if src.scope != "Private":
                key = f"friend {key}" if src.scope == "Friend" else key
                lines.append(f"    {key!r}: {self.proc_code(module, src)},")
        lines.append("}")
        if "class_initialize" in module.procedures:
            lines.append(f"{ident}.initialize = {self.py_name(module, module.procedures['class_initialize'])}")
        for number, attribute in ((0, "default_member"), (-4, "enum_member")):
            for name, given in module.member_ids.items():
                if given == number:
                    lines.append(f"{ident}.{attribute} = {name!r}")
        return lines

    def decl_tuple(self, decl, module, consts, static=False):
        base = 1 if any(o.lower() == "option base 1" for o in module.options) else 0
        bounds = None
        if decl.bounds is not None:
            bounds = []
            for lo, hi in decl.bounds:
                lo_v = const_value(lo, consts, self, module) if lo is not None else base
                bounds.append((int(lo_v), int(const_value(hi, consts, self, module))))
        t = (decl.name, bounds, decl.dynamic, self.type_name(decl.type_name, decl.name, module, consts))
        if decl.is_new:
            self.new_code(decl.type_name, f"'Dim {decl.name} As New {decl.type_name}'", module)
            return t + (static, True)
        return t + (True,) if static else t

    def module_consts(self, module):
        out = {}
        for d in module.declarations:
            if isinstance(d, n.Const):
                for name, expr, _ in d.defs:
                    out[name.lower()] = const_value(expr, out, self, module)
        return out


def declared_names(module, private=False):
    """The names, in lower case, of the variables and constants a module declares: the Public ones, or all."""
    out = set()
    for d in module.declarations:
        if private or (getattr(d, "scope", None) or "").lower() in ("public", "global"):
            out |= {decl.name.lower() for decl in getattr(d, "decls", ())} | {
                c[0].lower() for c in getattr(d, "defs", ())
            }
    return out


def replace_nodes(x, change):
    """What `change` makes of a node, or of a list of them, once it has changed all within."""
    if isinstance(x, list):
        x[:] = [replace_nodes(y, change) for y in x]
    elif isinstance(x, tuple):
        return tuple(replace_nodes(y, change) for y in x)
    elif dataclasses.is_dataclass(x):
        for f in dataclasses.fields(x):
            setattr(x, f.name, replace_nodes(getattr(x, f.name), change))
        return change(x)
    return x


def public_variables(module):
    """The names, in lower case, of the variables a module declares Public."""
    public = [d for d in module.declarations if (getattr(d, "scope", None) or "").lower() in ("public", "global")]
    return {decl.name.lower() for d in public for decl in getattr(d, "decls", ())}


def parts(e):
    """An expression and every one within it."""
    yield e
    inner = [getattr(e, name, None) for name in ("obj", "func", "left", "right", "operand", "expr")]
    for x in inner + [a.expr for a in getattr(e, "args", ())]:
        if x is not None:
            yield from parts(x)


def _names(stmts):
    """What some statements use: (the names of variables, procedures and Module1.Helper, those of types, each
    obj.Name)."""
    names, types, members = set(), set(), []

    def expr(e):
        if isinstance(e, n.Name):
            names.add(e.name)
        elif isinstance(e, (n.New, n.TypeOf)):
            types.add(e.type_name)
            if isinstance(e, n.TypeOf):
                expr(e.expr)
        elif isinstance(e, n.Call):
            expr(e.func)
            for a in e.args:
                if a.expr is not None:
                    expr(a.expr)
        elif isinstance(e, n.Member):
            if isinstance(e.obj, n.Name):
                names.add(f"{e.obj.name}.{e.name}")  # Module1.Helper: a procedure named with its module
            members.append(e)
            expr(e.obj)
        elif isinstance(e, n.BinOp):
            expr(e.left)
            expr(e.right)
        elif isinstance(e, (n.Unary, n.Paren)):
            expr(e.operand if isinstance(e, n.Unary) else e.expr)

    for s in walk_statements(stmts):
        for e in statement_exprs(s):
            expr(e)
        if isinstance(s, (n.Dim, n.ReDim)):
            types |= {decl.type_name for decl in s.decls}
    return names, types, members


def walk_statements(stmts):
    for s in stmts:
        yield s
        for body in child_blocks(s):
            yield from walk_statements(body)


def child_blocks(s):
    if isinstance(s, n.If):
        return [b for _, b in s.branches] + ([s.else_body] if s.else_body is not None else [])
    if isinstance(s, (n.For, n.ForEach, n.While, n.DoLoop, n.With)):
        return [s.body]
    if isinstance(s, n.Select):
        return [b for _, b in s.cases] + ([s.else_body] if s.else_body is not None else [])
    return []


def statement_exprs(s):
    if isinstance(s, n.Assign):
        return [s.target, s.value]
    if isinstance(s, n.CallStmt):
        return [s.target] + [a.expr for a in (s.args or []) if a.expr is not None]
    if isinstance(s, n.If):
        return [c for c, _ in s.branches]
    if isinstance(s, n.For):
        return [x for x in (s.var, s.start, s.end, s.step) if x is not None]
    if isinstance(s, n.ForEach):
        return [s.var, s.collection]
    if isinstance(s, n.While):
        return [s.cond]
    if isinstance(s, n.DoLoop):
        return [c[1] for c in (s.pre, s.post) if c]
    if isinstance(s, n.With):
        return [s.obj]
    if isinstance(s, n.ReDim):
        return [x for d in s.decls for x in (d.holder, *sum(d.bounds or [], ())) if x is not None]
    if isinstance(s, n.Erase):
        return [name for name in s.names if not isinstance(name, str)]
    if isinstance(s, n.Select):
        out = [s.subject]
        for conds, _ in s.cases:
            for c in conds:
                out += [x for x in (c.expr, c.expr2) if x is not None]
        return out
    return []


def const_value(expr, consts, conv, module):
    if isinstance(expr, n.Literal):
        return expr.value
    if isinstance(expr, n.Paren):
        return const_value(expr.expr, consts, conv, module)
    if isinstance(expr, n.Name):
        key = expr.name.lower()
        if key in consts:
            return consts[key]
        if key in VB_CONSTANTS:
            return VB_CONSTANTS[key]
        if key in XL_CONSTANTS:
            return XL_CONSTANTS[key]
        mc = conv.module_consts(module) if conv is not None else {}
        if key in mc:
            return mc[key]
    if isinstance(expr, n.Unary) and expr.op == "-":
        return op_neg(const_value(expr.operand, consts, conv, module))
    if isinstance(expr, n.BinOp):
        ops = {"+": op_add, "-": op_sub, "*": op_mul, "/": op_div, "\\": op_intdiv, "mod": op_mod, "&": op_concat}
        if expr.op in ops:
            return ops[expr.op](
                const_value(expr.left, consts, conv, module), const_value(expr.right, consts, conv, module)
            )
    raise VBANotImplemented(f"constant expression {expr}")


def doc_literal(text):
    """A docstring holding `text`, which comes partly from the workbook (button captions, its file name): a quote or
    backslash in it stays text, never ends the string or starts an escape."""
    if any(ord(ch) < 32 and ch not in "\n\t" for ch in text):
        return repr(text)
    body = text.replace("\\", "\\\\")
    if '"""' in body or body.endswith('"'):  # quotes that could end the docstring: escape them all
        body = body.replace('"', '\\"')
    return f'"""{body}"""'


def py_literal(value):
    if value is EMPTY:
        return "rt.EMPTY"
    if value is NULL:
        return "rt.NULL"
    if value is NOTHING:
        return "rt.NOTHING"
    if isinstance(value, dt.datetime):
        return f"rt.datetime({value.year}, {value.month}, {value.day}, {value.hour}, {value.minute}, {value.second})"
    return repr(value)


# ---------------------------------------------------------------------------
# One procedure
# ---------------------------------------------------------------------------


class ProcGen:
    def __init__(self, conv, module, src, proc):
        self.conv, self.module, self.src, self.proc = conv, module, src, proc
        self.lines = []
        self.counter = 0
        self.with_stack = []
        self.with_exprs = []  # the same With blocks' objects, as expressions
        self.rn = False
        self.text_cmp = any(o.lower() == "option compare text" for o in module.options)
        self.text_arg = ", text=True" if self.text_cmp else ""  # for comparisons: the module's Option Compare
        self.explicit = any(o.lower() == "option explicit" for o in module.options)
        first = src.first_line
        self.source_lines = {first + i: line.strip() for i, line in enumerate(src.text.split("\n"))}
        self.locals, self.arrays, self.consts, self.decls = set(), set(), {}, []
        self.types = {}  # the declared type of each of the procedure's own names
        self.new_arrays = set()  # those of its own arrays declared As New
        self.select_kinds = {}
        self.goes_on = any(isinstance(s, n.OnError) and s.mode != "goto0" for s in walk_statements(proc.body))
        self.divisions, self.typed = set(), "v"  # what `typed` marks (see runtime.div): these divisions, and with what
        for p in proc.params:
            self.locals.add(p.name.lower())
            self.types[p.name.lower()] = conv.type_name(p.type_name, p.name, module)
            if p.is_array:
                self.arrays.add(p.name.lower())
        if returns(proc):
            self.locals.add(proc.name.lower())
            self.types[proc.name.lower()] = conv.type_name(proc.return_type, proc.name, module)
        if conv.own_types:
            self.check_signature()
        module_consts = conv.module_consts(module)
        for s in walk_statements(proc.body):
            if isinstance(s, n.Const):
                for name, expr, _ in s.defs:
                    self.consts[name.lower()] = const_value(expr, {**module_consts, **self.consts}, conv, module)
            elif isinstance(s, n.Dim):
                for decl in s.decls:
                    self.locals.add(decl.name.lower())
                    self.types[decl.name.lower()] = conv.type_name(
                        decl.type_name, decl.name, module, {**module_consts, **self.consts}
                    )
                    if decl.bounds is not None or decl.dynamic:
                        self.arrays.add(decl.name.lower())
                        if decl.is_new:
                            self.new_arrays.add(decl.name.lower())
                    self.decls.append(
                        conv.decl_tuple(
                            decl, module, {**module_consts, **self.consts}, static=s.is_static or proc.is_static
                        )
                    )
            elif isinstance(s, n.ReDim):
                for decl in s.decls:
                    if decl.holder is None:
                        self.arrays.add(decl.name.lower())
                        t = conv.type_name(decl.type_name, decl.name, module)
                        if isinstance(t, Code) and self.declared_type(decl.name) == "variant":
                            self.types[decl.name.lower()] = t  # ReDim list(3) As Point, declared nowhere else

    def check_signature(self):
        """Stop at what VBA does not compile in a procedure's first line: a Type passed ByVal, or seen from outside an
        object's module; a property's Let that does not match its Get."""
        types = [self.types[p.name.lower()] for p in self.proc.params]
        if returns(self.proc):
            types.append(self.types[self.proc.name.lower()])
        if self.src.scope != "Private" and self.module.kind == "standard":
            for t in types:
                self.conv.check_seen(definition(t), f"the Public procedure {self.proc.name}")
        if any(isinstance(definition(t), n.TypeDef) for t in types):
            if any(
                p.byval and isinstance(definition(t), n.TypeDef) for p, t in zip(self.proc.params, types, strict=False)
            ):
                raise VBACompileError(f"{self.proc.name}: a Type passed ByVal")
            if self.src.scope == "Public" and self.module.kind != "standard":
                raise VBACompileError(f"{self.proc.name}: a Type in a Public procedure of {self.module.name}")
        if self.proc.kind == "property let":
            get = self.conv.own(self.module, self.proc.name.lower())
            if get is not None and get.kind == "property get":
                theirs = self.conv.parse(self.module, get)
                asked = [self.conv.type_name(p.type_name, p.name, self.module) for p in theirs.params]
                asked.append(self.conv.type_name(theirs.return_type, theirs.name, self.module))
                if not theirs.unread and [normalise_type(t) for t in asked] != [normalise_type(t) for t in types]:
                    raise VBACompileError(f"{self.proc.name}: Property Let and Property Get do not match")

    # --- helpers ---
    def emit(self, ind, text):
        self.lines.append("    " * ind + text)

    def new(self, prefix):
        self.counter += 1
        return f"{prefix}{self.counter}"

    def vba_comment(self, ind, line):
        text = self.source_lines.get(line)
        if text and line != getattr(self, "last_commented", None):
            self.emit(ind, f"# L{line}: {text}")
            self.last_commented = line

    def var_ref(self, name):
        """How generated code names a VBA variable."""
        key = name.lower()
        scope = "v"
        if key not in self.locals and key not in self.conv_module_vars(self.module):
            for mod in self.conv.project.modules.values():
                if mod is not self.module and key in self.conv_module_vars(mod):
                    scope = self.conv.module_id(mod)
                    break
        return f"{scope}.{name}" if ident_ok(name) else f"{scope}[{name!r}]", scope

    def conv_module_vars(self, module):
        out = set()
        if module.kind == "class" and module is not self.module:
            return out  # an object's own, not the project's
        for d in module.declarations:
            if isinstance(d, n.Dim):
                for decl in d.decls:
                    if module is self.module or (d.scope or "").lower() in ("public", "global"):
                        out.add(decl.name.lower())
        return out

    def is_var(self, name):
        key = name.lower()
        if key in self.locals or key in self.conv_module_vars(self.module):
            return True
        return any(key in self.conv_module_vars(m) for m in self.conv.project.modules.values() if m is not self.module)

    def is_array(self, name):
        key = name.lower()
        if key in self.arrays:
            return True
        for d in self.module.declarations:
            if isinstance(d, n.Dim):
                for decl in d.decls:
                    if decl.name.lower() == key and (decl.bounds is not None or decl.dynamic):
                        return True
        return False

    def new_array(self, name):
        """Whether the name is an array declared As New: Dim crew(3) As New Person."""
        key = name.lower()
        return key in (self.new_arrays if key in self.locals else self.conv.new_arrays)

    def const(self, key):
        if key in self.consts:
            return True, self.consts[key]
        mc = self.conv.module_consts(self.module)
        if key in mc:
            return True, mc[key]
        for mod in self.conv.project.modules.values():
            if mod.kind == "class" and not any(key == m.lower() for enum in mod.enums.values() for m in enum):
                continue  # a class's own constant; its Enums are the project's
            mc = self.conv.module_consts(mod)
            if key in mc:
                return True, mc[key]
        return False, None

    # --- how an expression is declared: a numeric type "n", a String "s" or a Variant "v" ---
    def declared_type(self, name):
        key = name.lower()
        if key in self.types:
            return self.types[key]
        others = [m for m in self.conv.project.modules.values() if m is not self.module and m.kind != "class"]
        for mod in [self.module] + others:
            for d in mod.declarations:
                if isinstance(d, n.Dim) and (mod is self.module or (d.scope or "").lower() in ("public", "global")):
                    for decl in d.decls:
                        if decl.name.lower() == key:
                            return self.conv.type_name(decl.type_name, decl.name, mod)
        return "variant"

    # --- what an expression is declared as, where the project has types of its own ---
    def declared(self, e):
        """(type, whether an array) of an expression, as the code declares the variable, the field, the member of a
        class or the procedure it names; ("variant", False) for anything else."""
        unknown = ("variant", False)
        if isinstance(e, n.Paren):
            return self.declared(e.expr)
        if isinstance(e, n.New):
            found = isinstance(self.conv.declared(e.type_name, self.module), n.Module)  # New of a Type: see _ex
            return (self.conv.type_name(e.type_name, "New", self.module) if found else e.type_name), False
        if isinstance(e, n.WithRef) and self.with_exprs:
            obj = self.with_exprs.pop()  # what it names itself starts from the With around it
            try:
                return self.declared(obj)
            finally:
                self.with_exprs.append(obj)
        if isinstance(e, n.Name):
            key = e.name.lower()
            if key == "me" and self.module.kind == "class":
                return Code(self.conv.module_id(self.module), self.module), False
            if self.is_var(e.name):
                result = key == self.proc.name.lower() and self.proc.returns_array  # the function's own result
                return self.declared_type(e.name), self.is_array(e.name) or result
            module, src = self.conv.find(e.name, self.module)
            if src is not None:
                return self.returned(module, src)
            if self.predeclared(key):
                return self.conv.type_name(e.name, e.name, self.module), False
        if isinstance(e, n.Member):
            module, src = self.qualified_proc(e)
            if src is not None:
                return self.returned(module, src)
            owner = self.definition(e.obj)
            if owner is not None:
                return self.member_type(owner, e.name)
        if isinstance(e, n.Call):
            func = e.func
            if isinstance(func, n.Name) and (not self.is_var(func.name) or self.own_name(func)):
                module, src = self.conv.find(func.name, self.module)
                return self.returned(module, src) if src is not None else unknown
            t, array = self.declared(func)
            found = self.called(func)
            if not e.args or (found is not None and found.params):
                return t, array  # what a procedure gives
            if array:
                return t, False  # an element
            owner = definition(t)
            if isinstance(owner, n.Module):  # team(1): the class's default member
                name = next((name for name, number in owner.member_ids.items() if number == 0), None)
                return self.member_type(owner, name) if name else unknown
        return unknown

    def definition(self, e):
        """The class module or the Type an expression holds one of, by its declaration; else None."""
        t, array = self.declared(e) if self.conv.own_types else ("variant", False)
        return definition(t) if not array else None

    def returned(self, module, src):
        proc = self.conv.parse(module, src)
        return self.conv.type_name(proc.return_type, proc.name, module), proc.returns_array

    def called(self, e):
        """The procedure an expression names, parsed, or None."""
        module = src = None
        if isinstance(e, n.Name) and not self.is_var(e.name):
            module, src = self.conv.find(e.name, self.module)
        elif isinstance(e, n.Member):
            module, src = self.qualified_proc(e)
            if src is None and isinstance(owner := self.definition(e.obj), n.Module):
                module, src = owner, self.conv.own(owner, e.name.lower())
        return self.conv.parse(module, src) if src is not None else None

    def member_type(self, owner, name):
        """What a member of a class or a field of a Type is declared as; `member` tells whether it can be used."""
        try:
            found = self.member(owner, name)
        except VBACompileError:
            return "variant", False
        if isinstance(found, n.VarDecl):
            module = owner.module if isinstance(owner, n.TypeDef) else owner
            return self.conv.type_name(found.type_name, name, module), found.bounds is not None or found.dynamic
        return self.returned(owner, found)

    def member(self, owner, name, use="get"):
        """What `name` is in a Type or a class: the declaration of a field or a variable, or a procedure. VBA does not
        compile a name that is none, a Private one, or a property without the procedure for that use."""
        key = name.lower()
        if isinstance(owner, n.TypeDef):
            for decl in owner.fields:
                if decl.name.lower() == key:
                    return decl
            raise VBACompileError(f"{self.proc.name}: {name} is no field of Type {owner.name}")
        if key in public_variables(owner):
            return next(x for d in owner.declarations for x in getattr(d, "decls", ()) if x.name.lower() == key)
        src = self.conv.own(owner, key, use)
        if src is not None and src.scope != "Private":
            return src
        if use != "get":  # a property without a Let can still give an object, which takes the value itself
            get = self.conv.own(owner, key)
            if get is not None and get.scope != "Private":
                if use == "let" and self.gives_object(owner, get):
                    return get
                raise VBACompileError(f"{self.proc.name}: {owner.name}.{name} has no Property {use.capitalize()}")
        raise VBACompileError(f"{self.proc.name}: {name} is no public member of the class {owner.name}")

    def gives_object(self, module, src):
        t, array = self.returned(module, src)
        if normalise_type(t) in ("variant", "object"):
            raise VBANotImplemented(f"{self.proc.name}: {module.name}.{src.name} = value, a property without a Let")
        return not array and is_object_type(t)

    def member_name(self, owner, name, use="get"):
        """A member's name as the runtime knows it."""
        found = self.member(owner, name, use)
        return f"Friend {name}" if isinstance(found, n.ProcSource) and found.scope == "Friend" else name

    def predeclared(self, key):
        """Whether the name stands for a class's own object (VB_PredeclaredId)."""
        return key in self.conv.classes and self.conv.classes[key].predeclared

    def users_member(self, e):
        """Whether obj.Name may be a member of one of the project's classes."""
        if not isinstance(e, n.Member) or not self.conv.used_classes or self.qualified_proc(e)[1] is not None:
            return False
        t, array = self.declared(e.obj)
        if definition(t) is not None:
            return not array and isinstance(definition(t), n.Module)
        return normalise_type(t) in ("variant", "object") and e.name.lower() in self.conv.member_names

    def sheet_member(self, e):
        """Whether obj.Name may be a procedure of a sheet's module, which obj holds without the code saying so."""
        if not isinstance(e, n.Member) or e.name.lower() not in self.conv.reached or self.qualified_proc(e)[1]:
            return False
        t, array = self.declared(e.obj)
        return not array and normalise_type(t) in ("variant", "object")

    def field(self, e):
        """A field of a Type as (the code of what holds it, the field's declaration), or None. The runtime's helpers
        take a field as they take a variable, with what holds it for `v`."""
        if isinstance(e, n.Member) and isinstance(owner := self.definition(e.obj), n.TypeDef):
            self.check_kept(e.obj)
            return self.holder(e.obj), self.member(owner, e.name)
        return None

    def check_kept(self, e):
        """Stop at a field, or a With block, of a Type that no variable keeps: MakePoint(5, 6).Y."""
        while e is not None:
            again = isinstance(e, n.Call) and isinstance(e.func, n.Name) and self.own_name(e.func)
            if again or self.called(e) is not None:
                break
            e = getattr(e, {n.Paren: "expr", n.Member: "obj", n.Call: "func"}.get(type(e), ""), None)
        else:
            return
        raise VBANotImplemented(
            f"{self.proc.name}: a Type used straight from the procedure that gives it, which no variable keeps: "
            "Excel did not compile the module this was tried in"
        )

    def own_name(self, e):
        """Whether F(...) in the function F calls it again: its name alone is the variable for the result."""
        return returns(self.proc) and e.name.lower() == self.proc.name.lower()

    def kind(self, e):
        if isinstance(e, n.Literal):
            return "s" if isinstance(e.value, str) else "n"
        if isinstance(e, n.Paren):
            return self.kind(e.expr)
        if isinstance(e, n.Unary):
            return "n" if self.kind(e.operand) != "v" else "v"
        if isinstance(e, n.BinOp):
            left, right = self.kind(e.left), self.kind(e.right)
            if "v" in (left, right):
                return "v"
            if e.op == "&" or (e.op == "+" and left == right == "s"):
                return "s"
            return "n"
        if isinstance(e, n.Name):
            key = e.name.lower()
            what = self.resolve(e.name)
            if what == "keyword":
                return "n" if key in ("true", "false") else "v"
            if what == "var":
                return "v" if self.is_array(e.name) else type_kind(self.declared_type(e.name))
            if what in ("const", "vbconst"):
                value = self.const(key)[1] if what == "const" else VB_CONSTANTS[key]
                return "s" if isinstance(value, str) else "n"
            if what == "xlconst":
                return "n"
            if what == "proc":
                return self.proc_kind(*self.conv.find(e.name, self.module))
            if what == "builtin":
                return "s" if e.suffix == "$" else FUNCTION_KINDS.get(key, "v")
            return "v"
        if isinstance(e, n.Member):
            module, src = self.qualified_proc(e)
            if src is not None:
                return self.proc_kind(module, src)
            if isinstance(e.obj, n.Name) and e.obj.name.lower() in self.conv.enums and not self.is_var(e.obj.name):
                return "n"
            if self.definition(e.obj) is not None:
                t, array = self.declared(e)
                return "v" if array else type_kind(t)
            return MEMBER_KINDS.get(e.name.lower(), "v")
        if isinstance(e, n.Call):
            func = e.func
            if isinstance(func, n.Name):
                if self.is_var(func.name):  # an element of an array: as the array is declared
                    return type_kind(self.declared_type(func.name)) if self.is_array(func.name) else "v"
                return self.kind(func)
            if isinstance(func, n.Member):
                module, src = self.qualified_proc(func)
                if src is None and self.conv.own_types:
                    t, array = self.declared(e)
                    return "v" if array else type_kind(t)
                return self.proc_kind(module, src) if src is not None else "v"
        if isinstance(e, n.TypeOf):
            return "n"
        return "v"

    # --- what a division by zero leaves in a Double (TDivide, TDivideIn) ---
    def number(self, e):
        """Whether an expression is declared as a number: False for a Variant, None where that is not known."""

        def said(t, array=False):
            return None if array else False if normalise_type(t) == "variant" else type_kind(t) == "n" or None

        if isinstance(e, n.Paren):
            return self.number(e.expr)
        if isinstance(e, n.Unary):
            return self.number(e.operand)
        if isinstance(e, n.BinOp):
            sides = (self.number(e.left), self.number(e.right))
            return False if False in sides else None if None in sides or e.op not in ARITHMETIC else True
        name = e.func if isinstance(e, n.Call) else e
        key = getattr(name, "name", "").lower()
        if isinstance(name, n.Name):
            if self.resolve(key) == "var" if name is e else self.is_var(key) and not self.own_name(name):
                return said(self.declared_type(key))
            module, src = self.conv.find(key, self.module)
            if src is None and key in ("range", "cells", "activecell", *GIVE_VARIANTS):
                return False
            if src is not None:
                return said(*self.returned(module, src))
        elif isinstance(name, n.Member):
            owner = self.definition(name.obj)
            if owner is not None:
                return said(*self.declared(e))
            if key in ("value", "value2", "range", "cells", "offset"):  # a Range's value is a Variant
                return False
            if self.sheet_functions(name.obj):
                return True if key in SHEET_FUNCTION_NUMBERS else False if key in ("vlookup", "index") else None
            if isinstance(e, n.Call) and isinstance(name.obj, n.Name) and name.obj.name.lower() == "application":
                return None if self.is_var(name.obj.name) else False  # Application.Sum(...)
            held, first = isinstance(name.obj, n.Name) and self.is_var(name.obj.name), name.obj
            while isinstance(first, (n.Call, n.Member)):
                first = first.func if isinstance(first, n.Call) else first.obj
            if isinstance(first, n.Name) and self.is_var(first.name):
                if normalise_type(self.declared_type(first.name)) in ("object", "variant"):
                    return False  # found at run time, which gives a Variant
            return True if held and MEMBER_KINDS.get(key) == "n" else None
        return True if self.kind(e) == "n" else None

    def sheet_functions(self, e):
        """Whether an expression is WorksheetFunction, or Application.WorksheetFunction."""
        if isinstance(e, n.Member):
            return e.name.lower() == "worksheetfunction" and getattr(e.obj, "name", "").lower() == "application"
        return isinstance(e, n.Name) and e.name.lower() == "worksheetfunction" and not self.is_var(e.name)

    def steady(self, e):
        """Whether an expression can be worked out again with nothing else happening: numbers, variables, elements and
        fields of Types."""
        if isinstance(e, (n.Paren, n.Unary)):
            return self.steady(e.expr if isinstance(e, n.Paren) else e.operand)
        if isinstance(e, n.BinOp):
            return self.steady(e.left) and self.steady(e.right)
        if isinstance(e, n.Name):
            return self.is_var(e.name) or self.const(e.name.lower())[0]
        if isinstance(e, n.Call):
            array = self.declared(e.func)[1] if isinstance(e.func, (n.Name, n.Member)) else False
            return array and self.steady(e.func) and all(a.expr is not None and self.steady(a.expr) for a in e.args)
        if isinstance(e, n.Member):
            return isinstance(self.definition(e.obj), n.TypeDef) and self.steady(e.obj)
        return isinstance(e, n.Literal)

    def looks(self, e):
        """Whether an expression only finds cells: Range("A1:A3"), ws.Cells(i, 2)."""
        if self.steady(e):
            return True
        if isinstance(e, n.Call):
            return self.looks(e.func) and all(a.expr is not None and self.looks(a.expr) for a in e.args)
        found = isinstance(e, (n.Name, n.Member)) and e.name.lower() in LOOK_UP
        return found and (isinstance(e, n.Name) or e.obj is not None and self.looks(e.obj))

    def passed_on(self, e):
        """What an expression passes on as it is, but for its sign: x of (x), -x and Abs(x). None for any other."""
        if isinstance(e, n.Paren):
            return e.expr
        if isinstance(e, n.Unary):
            return e.operand if e.op != "not" else None
        if isinstance(e, n.Call) and isinstance(e.func, n.Name) and e.func.name.lower() in PASS_ON and len(e.args) == 1:
            return e.args[0].expr if self.resolve(e.func.name) == "builtin" else None
        return None

    def reaching(self, e):
        """The divisions by what may be zero whose result reaches the top of an expression, by sums of numbers alone."""
        inner = self.passed_on(e)
        if inner is not None:
            return self.reaching(inner)
        if not isinstance(e, n.BinOp) or e.op not in PLAIN or self.number(e) is False:
            return []
        own = [e] if e.op == "/" and not self.never_zero(e.right) else []
        return self.reaching(e.left) + self.reaching(e.right) + own

    def sure(self, e):
        """Whether every sum on that way is known to be of numbers."""
        inner = self.passed_on(e)
        return self.sure(inner) if inner is not None else bool(self.number(e))

    def again(self, e, failed=False):
        """Whether an expression can be worked out again with nothing else happening, to see what a division that
        failed makes of the rest. `failed` is whether that division comes before `e`: VBA's own functions may look."""
        inner = self.passed_on(e)
        if inner is not None:
            return self.again(inner, failed)
        if isinstance(e, n.BinOp) and e.op in PLAIN:
            return self.again(e.left, failed) and self.again(e.right, failed or bool(self.reaching(e.left)))
        if isinstance(e, n.BinOp):
            return not failed and self.steady(e)
        if isinstance(e, n.Call) and isinstance(e.func, n.Member) and self.sheet_functions(e.func.obj):
            return all(a.expr is not None and self.looks(a.expr) for a in e.args)
        return self.steady(e)

    def variable_of(self, e):
        """The name of the variable that `e` is, or is an element or a field of; ".", for one that With names."""
        while isinstance(e, (n.Call, n.Member)):
            if isinstance(e, n.Member) and not isinstance(self.definition(e.obj), n.TypeDef):
                return None
            e = e.func if isinstance(e, n.Call) else e.obj
        return e.name.lower() if isinstance(e, n.Name) else "." if isinstance(e, n.WithRef) else None

    def own_variable(self, e):
        """That name, None for a variable that lives on after the procedure, or that is another's (ByRef)."""
        key = self.variable_of(e)
        if key is None or key == self.proc.name.lower():
            return None
        dims = [s for s in walk_statements(self.proc.body) if isinstance(s, n.Dim)]
        own = {p.name.lower() for p in self.proc.params if p.byval and not p.is_array}
        if not self.proc.is_static:
            own |= {d.name.lower() for s in dims if not s.is_static for d in s.decls}
        return key if key in own else None

    def divides(self, s):
        """The divisions of an assignment to a Double that can leave something else in it than it held. Of any other
        VBA tells before the Double changes: Round(1 / z, 2), one with a Variant on either side, a field of a class."""
        t = s.target
        found = [] if s.is_set else self.reaching(s.value)
        name = t.func if isinstance(t, n.Call) else t
        if not found or not isinstance(name, (n.Name, n.Member)):
            return []
        if not self.is_var(name.name) if isinstance(name, n.Name) else self.variable_of(name) is None:
            return []
        kind, array = self.declared(t)
        return found if not array and normalise_type(kind) in ("double", "single") else []

    def never_zero(self, e):
        value = e.value if isinstance(e, n.Literal) else None
        if isinstance(e, n.Name) and not self.is_var(e.name):
            value = self.const(e.name.lower())[1]
        return isinstance(value, (int, float)) and value != 0

    @functools.cached_property
    def endless(self):
        """The variables that a division by zero in the procedure can leave infinite."""
        found = [s for s in walk_statements(self.proc.body) if isinstance(s, n.Assign) and self.divides(s)]
        return {self.variable_of(s.target) for s in found} if self.goes_on else set()

    def marked(self, e):
        """The argument `typed` of a sum, which lets it work with an infinity (see runtime.add); "" for none."""
        if e.op not in PLAIN:
            return ""
        if self.typed != "v" or id(e) in self.divisions:
            return f", {self.typed}" if self.number(e) else ""
        with_one = any(isinstance(x, n.Name) and x.name.lower() in self.endless for x in parts(e))
        return ", True" if with_one and self.number(e) else ""

    def left_over(self, s, stays):
        """The line that gives the target of an assignment what a division by zero on the right comes to, for when the
        statement has failed so; None where the target keeps its value or nothing can see it. `stays` is whether the
        procedure goes on after an error in the statement."""
        self.divisions = set()
        found = self.divides(s) if isinstance(s, n.Assign) else []
        own = self.own_variable(s.target) if found else None
        if not found or not stays and (own is not None or self.own_name(s.target) or not self.conv.goes_on):
            return None
        self.divisions = set(map(id, found))
        whole = s.value
        while isinstance(whole, n.Paren):
            whole = whole.expr
        value = "rt.UNSETTLED"
        if self.sure(whole) and found == [whole]:
            value = "err.came_to"
        elif self.sure(whole) and self.again(whole):
            self.typed = "rt.ON"
            value = f"rt.endless(lambda: {self.ex(whole)})"
            self.typed = "v"
        if not all(self.steady(a.expr) for x in parts(s.target) for a in getattr(x, "args", ())):
            return f"rt.not_modelled({f'line {s.line}: which element a failed division is given to'!r})"
        return self.assign_to(s.target, value, False, s.line)

    def failing(self, lines, left_over, *then):
        """The statement `lines`, with what happens once it has failed."""
        if left_over is not None:
            then = ("if rt.by_zero(err, v):", f"    {left_over}", *then)
        return ["try:", *(f"    {c}" for c in lines), "except rt.CAUGHT as err:", *(f"    {c}" for c in then)]

    def proc_kind(self, module, src):
        """How a Function's result is declared, read from its first line: ... ) As String, or Function Name$( ..."""
        header = src.text.split("\n")[0].split("'")[0]
        if re.search(rf"(?i)\bFunction\s+{re.escape(src.name)}\$", header):
            return "s"
        m = re.search(r"(?i)\bAs\s+([\w.]+)\s*$", header.rpartition(")")[2] if ")" in header else header)
        return type_kind(self.conv.type_name(m.group(1), src.name, module)) if m else "v"

    def kinds(self, *exprs):
        """The k argument of a comparison: left out when every side is a Variant."""
        k = "".join(self.kind(e) for e in exprs)
        return f", k={k!r}" if k.strip("v") else ""

    # --- expressions ---
    def given_a_value(self, name):
        """Whether the module's code ever assigns to the name, or loops with it."""
        word = re.escape(name)
        assigned = rf"(?im)(?:^|:|\bthen\b|\belse\b)[ \t]*(?:set[ \t]+|let[ \t]+)?{word}[ \t]*(?:\([^=\n]*\))?[ \t]*="
        return re.search(rf"{assigned}|(?i:\bfor[ \t]+(?:each[ \t]+)?{word}\b)", self.module.source) is not None

    def resolve(self, name):
        """What a bare name means, in the order VBA looks it up."""
        key = name.lower()
        if key in ("true", "false", "empty", "null", "nothing"):
            return "keyword"
        if key == "me":
            return "me"
        if self.is_var(name):
            return "var"
        if self.const(key)[0]:
            return "const"
        if self.conv.find(name, self.module)[1] is not None:
            return "proc"
        if key in self.conv.object_modules:
            return "object"  # a sheet by its code name, or the workbook by its module's
        if self.predeclared(key):
            return "own"
        if key in self.conv.forms:
            raise VBANotImplemented(f"{self.proc.name}: the UserForm {self.conv.forms[key]}")
        if key in BUILTINS:
            return "builtin"
        if key in VB_CONSTANTS:
            return "vbconst"
        if key in ("err", "debug"):
            return "errdebug"
        if key in XL_CONSTANTS:
            return "xlconst"
        if key in GLOBAL_MEMBERS:
            return "global"
        if key in NOT_MODELLED_GLOBALS:
            raise VBANotImplemented(f"{self.proc.name}: {NOT_MODELLED_GLOBALS[key]} is not modelled")
        if re.match(r"(?:vb|xl|mso)[a-z]", key) and not self.given_a_value(name):
            # a name the code only reads: a constant of VBA or Excel this does not know, not a variable left Empty
            raise VBANotImplemented(f"{self.proc.name}: the constant {name} is not modelled")
        if self.explicit:
            raise VBACompileError(f"{self.proc.name}: variable not defined: {name}")
        self.locals.add(key)  # an undeclared name is a new Variant variable
        return "var"

    def name_expr(self, name):
        key = name.lower()
        kind = self.resolve(name)
        if kind == "keyword":
            return {"true": "True", "false": "False"}.get(key, f"rt.{key.upper()}")
        if kind == "var":
            if self.new_array(name):
                raise VBANotImplemented(f"{self.proc.name}: {name}, an array of new objects (As New), used as a whole")
            return self.var_ref(name)[0]
        if kind == "const":
            return py_literal(self.const(key)[1])
        if kind == "proc":
            return self.proc_call(*self.conv.find(name, self.module))
        if kind == "me":
            return self.object_ref(self.module)
        if kind == "own":
            return f"{self.conv.module_id(self.conv.classes[key])}.own()"
        if kind == "object":
            return self.object_ref(self.conv.object_modules[key])
        if kind == "builtin":
            return f"rt.{CANONICAL.get(key, name)}()"
        if kind == "vbconst":
            return py_literal(VB_CONSTANTS[key])
        if kind == "errdebug":
            return f"xl.{key.capitalize()}"
        if kind == "xlconst":
            return f"rt.{name}"
        return self.global_ref(name)

    def object_ref(self, module):
        """What a sheet's or the workbook's module stands for: Sheet1 in Sheet1.Range("A1"), or Me inside it."""
        if module.kind == "document":
            return f"rt.codename(xl, {module.name!r})"
        if module.kind == "workbook":
            return "xl.ThisWorkbook"
        if module.kind == "class":
            return "rt.wrap(me)"
        raise VBACompileError(f"{self.proc.name}: invalid use of Me keyword")

    def proc_call(self, module, src, args=""):
        """The call of a procedure; one of the class this code is in runs on the same object."""
        return f"{self.conv.py_name(module, src)}(xl{', me' if module.kind == 'class' else ''}{', ' + args if args else ''})"

    def global_ref(self, name):
        """A name usable without a qualifier. In a sheet's module, Range, Cells, Rows, Columns and Evaluate (so [A1])
        are that sheet's."""
        if self.module.kind == "document" and name.lower() in SHEET_RELATIVE:
            return f"rt.scope(xl, {self.conv.module_id(self.module)}).{name}"
        return f"xl.{name}"

    def qualified_proc(self, e, use="get"):
        """Module1.Helper, Sheet1.Refresh or Me.Refresh: a procedure named with its module, as (module, src), or
        (None, None)."""
        if isinstance(e, n.Member) and isinstance(e.obj, n.Name) and not self.is_var(e.obj.name):
            if e.obj.name.lower() == "me" and self.module.kind != "standard":
                src = self.conv.own(self.module, e.name.lower(), use)
                if src is not None and src.scope == "Private":
                    raise VBACompileError(f"{self.proc.name}: Me.{e.name}, which is Private")
                return (self.module, src) if src is not None else (None, None)
            return self.conv.find(f"{e.obj.name}.{e.name}", use=use)
        return None, None

    def args(self, args, byref=False, proc=None):
        """Argument list. For calls to VBA procedures a plain variable is passed by reference. `proc` is the procedure
        called, where it is known."""
        out = []
        if byref and self.conv.own_types:
            self.check_args(args, proc)
        for a in args:
            e = a.expr
            field = self.field(e) if byref else None
            if e is None:
                code = "None"
            elif field is not None:  # a field of a Type is a variable too
                code = f"rt.ref({field[0]}, {e.name!r})"
            elif byref and isinstance(e, n.Call) and e.args and self.field(e.func) and self.declared(e.func)[1]:
                code = f"rt.ref_item({self._ex(e.func)}, {self.args(e.args)})"
            elif byref and isinstance(e, n.Name) and self.resolve(e.name) == "var":
                self.name_expr(e.name)  # stops at an array declared As New
                code = f"rt.ref({self.var_ref(e.name)[1]}, {e.name!r})"
            elif byref and isinstance(e, n.Call) and isinstance(e.func, n.Name) and self.is_var(e.func.name):
                code = f"rt.ref_item({self.var_ref(e.func.name)[0]}, {self.args(e.args)})"  # an array's element
            elif byref and isinstance(self.definition(e), n.TypeDef):
                code = self._ex(e)  # what a function gives
            else:
                code = self.ex(e)
            if a.name and not ident_ok(a.name):  # From:=1: a name Python keeps for itself
                out.append(f"**{{{a.name!r}: {code}}}")
            else:
                out.append(f"{a.name}={code}" if a.name else code)
        return ", ".join(out)

    def check_args(self, args, proc):
        """Stop at the arguments VBA does not compile: a Type for anything but a parameter of that Type, a variable for
        a ByRef one of a class it is not declared as, too few or too many for a class's method."""
        params = {p.name.lower(): p for p in proc.params} if proc is not None else {}
        for i, a in enumerate(args):
            if a.expr is None:
                continue
            t, array = self.declared(a.expr)
            p = params.get(a.name.lower()) if a.name else (proc.params[i] if i < len(params) else None)
            want = self.conv.type_name(p.type_name, p.name, proc.module) if p is not None else "variant"
            types = [d for d in (definition(t), definition(want)) if isinstance(d, n.TypeDef)]
            if types and (definition(t) is not definition(want) or array != p.is_array):
                raise VBACompileError(f"{self.proc.name}: an argument of {types[0].name}, a Type, does not match")
            if isinstance(definition(want), n.Module) and not p.byval and isinstance(a.expr, n.Name):
                if self.is_var(a.expr.name) and definition(t) is not definition(want):
                    raise VBACompileError(f"{self.proc.name}: ByRef argument type mismatch: {a.expr.name}")
        if proc is not None and proc.module.kind == "class" and not proc.unread:
            given = {a.name.lower() for a in args if a.name}
            given |= {name for name, a in zip(params, args, strict=False) if a.expr is not None and not a.name}
            needed = [p for p in proc.params if not p.optional and not p.paramarray]
            many = any(p.paramarray for p in proc.params)
            if proc.kind in ("property let", "property set"):
                needed, params = needed[:-1], list(params)[:-1]
            if not given <= set(params) or (len(args) > len(params) and not many):
                raise VBACompileError(f"{self.proc.name}: wrong number of arguments for {proc.name}")
            if any(p.name.lower() not in given for p in needed):
                raise VBACompileError(f"{self.proc.name}: argument not optional for {proc.name}")

    def columns_variable(self, args):
        """The code of RemoveDuplicates' Columns where it is a variable as it stands, which VBA passes by reference;
        else None."""
        given = next((a for a in args if (a.name or "").lower() == "columns"), None)
        if given is None and args and not args[0].name:
            given = args[0]
        if given is not None and isinstance(given.expr, n.Name) and self.resolve(given.expr.name) == "var":
            return self.ex(given.expr)
        return None

    def library_function(self, e):
        """VBA.Left or Strings.Trim: the VBA function named with its library, as a plain name; else None."""
        if isinstance(e, n.Member) and isinstance(e.obj, n.Name) and e.obj.name.lower() in VBA_LIBRARIES:
            if not self.is_var(e.obj.name) and e.name.lower() in BUILTINS:
                return n.Name(e.name)
        return None

    def ex(self, e):
        """The code of an expression whose value is used."""
        if not self.conv.own_types:
            return self._ex(e)
        if isinstance(e, n.Call) and isinstance(e.func, n.Name) and e.func.name.lower() in ("len", "lenb"):
            if any(a.expr is not None and isinstance(self.definition(a.expr), n.TypeDef) for a in e.args):
                raise VBANotImplemented(f"{self.proc.name}: {e.func.name} of a Type (Type ... End Type): its bytes")
        if isinstance(definition(self.declared(e)[0]), n.TypeDef):
            raise VBACompileError(f"{self.proc.name}: a variable of a Type (Type ... End Type) where a value is wanted")
        if self.users_member(e):  # read now: a property's code runs each time it is asked for
            found = self.called(e)
            if found is not None and found.kind == "sub":
                raise VBACompileError(f"{self.proc.name}: {e.name} is a Sub, which gives no value")
            code = self._ex(e)
            self.check_args([], found)
            return f"rt.once({code})"
        return self._ex(e)

    def whole(self, e):
        """The code of an expression where an array declared As New can stand whole: what For Each goes through, and what
        a Variant is given."""
        if isinstance(e, n.Name) and self.is_var(e.name) and self.new_array(e.name):
            return f"rt.as_held({self.var_ref(e.name)[0]})"
        return self.ex(e)

    def holder(self, e):
        """The code of an expression used for a member or an item of it, which one of a Type can be."""
        return self._ex(e)

    def _ex(self, e):
        if isinstance(e, n.Literal):
            return py_literal(e.value)
        if isinstance(e, n.Name):
            return self.name_expr(e.name)
        if isinstance(e, n.WithRef):
            if not self.with_stack:
                raise VBACompileError(f"{self.proc.name}: '.' used outside a With block")
            return self.with_stack[-1]
        if isinstance(e, n.Member):
            module, src = self.qualified_proc(e)
            if src is not None:
                return self.proc_call(module, src)
            if e.name == NEW_ENUM:
                return f"rt.new_enum({self.ex(e.obj)})"
            if self.library_function(e) is not None:
                return self.ex(self.library_function(e))
            if isinstance(e.obj, n.Name) and e.obj.name.lower() in self.conv.enums and not self.is_var(e.obj.name):
                found, value = self.const(e.name.lower())  # Colour.Red: a member of an Enum, named with it
                if found:
                    return py_literal(value)
            owner, name, obj = self.definition(e.obj), e.name, self.holder(e.obj)
            if self.sheet_member(e):
                return f"rt.own_member(SHEETS, {obj}, {name!r})"
            if isinstance(owner, n.TypeDef):
                self.check_kept(e.obj)
                self.member(owner, name)
                return f"{obj}.{name}" if ident_ok(name) else f"{obj}[{name!r}]"
            if owner is not None:
                name = self.member_name(owner, name)
            return f"{obj}.{name}" if member_ok(name) else f"rt.member({obj}, {name!r})"
        if isinstance(e, n.Call):
            return self.call_expr(e)
        if isinstance(e, n.BinOp):
            fn = BINOPS[e.op]
            extra = self.text_arg if fn in COMPARISONS else self.marked(e)
            if fn in COMPARISONS and fn != "like":
                extra += self.kinds(e.left, e.right)
            return f"rt.{fn}({self.ex(e.left)}, {self.ex(e.right)}{extra})"
        if isinstance(e, n.Unary):
            return f"rt.{'not_' if e.op == 'not' else 'neg'}({self.ex(e.operand)})"
        if isinstance(e, n.Paren):
            return f"rt.val({self.ex(e.expr)})" if self.typed == "v" else self.ex(e.expr)
        if isinstance(e, n.New):
            what = f"'New {e.type_name}'"
            return f"rt.new({self.conv.new_code(e.type_name, what, self.module)})"
        if isinstance(e, n.TypeOf):
            found, kind = self.conv.declared(e.type_name, self.module), normalise_type(e.type_name)
            if isinstance(found, n.TypeDef):
                raise VBACompileError(f"{self.proc.name}: TypeOf ... Is {found.name}, which is a Type")
            if found is None and kind not in TYPEOF_NAMES:
                raise VBANotImplemented(f"{self.proc.name}: TypeOf ... Is {e.type_name}")
            kind = self.conv.type_name(e.type_name, "TypeOf", self.module) if found is not None else kind
            return f"rt.type_is({self.ex(e.expr)}, {kind!r})"
        raise VBANotImplemented(f"expression {type(e).__name__}")

    def call_expr(self, e):
        func = e.func
        if isinstance(func, n.Name):
            key = func.name.lower()
            if self.is_var(func.name) and not self.own_name(func):
                if self.is_array(func.name):
                    return f"{self.var_ref(func.name)[0]}[{self.args(e.args)}]"
                return f"rt.index({self.var_ref(func.name)[0]}, {self.args(e.args)})"
            module, src = self.conv.find(func.name, self.module)
            if src is not None:
                return self.proc_answer(module, src, e.args)
            self.check_external(func.name)
            if key in ("ubound", "lbound") and self.special_list(e.args):
                rest, array = self.args(e.args[1:]), e.args[0].expr
                array = self.var_ref(array.name)[0] if isinstance(array, n.Name) else self._ex(array)
                return f"rt.{CANONICAL.get(key, func.name)}({array}{', ' + rest if rest else ''})"
            if key in BUILTINS:
                args = [a for a in (self.args(e.args), "_frame=v" if key in FRAME_AWARE else "") if a]
                return f"rt.{CANONICAL.get(key, func.name)}({', '.join(args)})"
            if key in GLOBAL_MEMBERS:
                return f"{self.global_ref(func.name)}({self.args(e.args)})"
            if key == "createobject" and e.args and isinstance(e.args[0].expr, n.Literal):
                if str(e.args[0].expr.value).lower() == "scripting.dictionary":
                    raise VBANotImplemented(f"{self.proc.name}: {DICTIONARY}")
            raise _undefined(self.proc, func.name)
        if isinstance(func, n.Member):
            module, src = self.qualified_proc(func)
            if src is not None:
                return self.proc_answer(module, src, e.args)
            if self.library_function(func) is not None:
                return self.call_expr(n.Call(self.library_function(func), e.args))
            if isinstance(self.definition(func.obj), n.TypeDef):
                if self.declared(func)[1]:
                    return f"{self._ex(func)}[{self.args(e.args)}]"
                return f"rt.index({self._ex(func)}, {self.args(e.args)})"
            if self.sheet_member(func):
                a = self.args(e.args, byref=True)
                return f"rt.own_member(SHEETS, {self.holder(func.obj)}, {func.name!r}{', ' + a if a else ''})"
            if self.users_member(func):
                return self.method_call(func, e.args)
            obj, a = self.ex(func.obj), self.args(e.args)
            if func.name.lower() == "removeduplicates" and (columns := self.columns_variable(e.args)) is not None:
                obj = f"rt.columns_by_reference({obj}, {columns})"
            if member_ok(func.name):
                return f"{obj}.{func.name}({a})"
            return f"rt.member({obj}, {func.name!r}{', ' + a if a else ''})"
        # what a call gave, indexed: Split(s, ",")(0)
        return f"rt.index({self.holder(func)}, {self.args(e.args)})"

    def special_list(self, args):
        """Whether a function's argument is a whole array of a Type, or one declared As New, which UBound and LBound
        alone take."""
        e = args[0].expr if args else None
        if isinstance(e, n.Name) and self.new_array(e.name):
            return True
        t, array = self.declared(e) if self.conv.own_types and e else ("variant", False)
        return array and isinstance(definition(t), n.TypeDef)

    def proc_answer(self, module, src, args):
        """What a procedure of the project gives for these arguments."""
        proc = self.conv.parse(module, src)
        if src.kind == "property get" and not proc.params and args:
            t, array = self.returned(module, src)
            self.check_item(n.Name(src.name), t, array)
            return f"rt.index({self.proc_call(module, src)}, {self.args(args)})"
        return self.proc_call(module, src, self.args(args, byref=True, proc=proc))

    def check_item(self, e, t=None, array=False, let=False):
        """Stop at p.Items(2), an argument for a member that takes none, but where it is for the object that the member
        holds or gives, or reads an item of a variable's array."""
        if t is None:
            t, array = self.declared(e)
        variable = self.called(e) is None and normalise_type(t) == "variant" and not let
        if array or not (is_object_type(t) or variable):
            raise VBANotImplemented(f"{self.proc.name}: {e.name}(...), where {e.name} takes no argument")

    def method_call(self, func, args):
        """obj.Name(args), where Name is or may be a member of one of the project's classes."""
        owner, name, proc = self.definition(func.obj), func.name, self.called(func)
        if owner is not None:
            name = self.member_name(owner, name)
        takes = proc is not None and (proc.params or proc.unread or proc.kind in ("sub", "function"))
        a = self.args(args, byref=owner is None or takes, proc=proc if takes else None)
        if owner is not None and not takes and args:
            self.check_item(func)
            return f"rt.index({self.ex(func)}, {a})"
        obj = self.holder(func.obj)
        if "rt.ref" in a:
            return f"rt.method({obj}, {name!r}, {a})"
        return f"{obj}.{name}({a})" if member_ok(name) else f"rt.member({obj}, {name!r}{', ' + a if a else ''})"

    def check_external(self, name):
        """A procedure of another library, brought in with Declare: calling it is not modelled."""
        if name.lower() in self.conv.externals:
            declared, library = self.conv.externals[name.lower()]
            raise VBANotImplemented(
                f"{self.proc.name}: {declared} is a procedure of {library} (a Declare statement); "
                "calls outside VBA and Excel are not modelled"
            )

    # --- simple statements ---
    def simple(self, s):
        """Python lines for a statement with no nested block."""
        if isinstance(s, n.Assign):
            return [self.assign(s)]
        if isinstance(s, n.CallStmt):
            return [self.call_statement(s)]
        if isinstance(s, n.ReDim):
            out = []
            for decl in s.decls:
                bounds = ", ".join(
                    f"({self.ex(lo) if lo is not None else 0}, {self.ex(hi)})" for lo, hi in decl.bounds or []
                )
                if decl.holder is None:
                    self.arrays.add(decl.name.lower())
                    self.locals.add(decl.name.lower()) if not self.is_var(decl.name) else None
                    scope = self.var_ref(decl.name)[1]
                else:
                    scope = self.array_field(n.Member(decl.holder, decl.name), s.line)
                self.check_free(n.Member(decl.holder, decl.name) if decl.holder else n.Name(decl.name), s.line)
                type_name = self.conv.type_name(decl.type_name, decl.name, self.module)
                out.append(
                    f"rt.redim({scope}, {decl.name!r}, [{bounds}], preserve={s.preserve}, type_name={type_name!r})"
                )
            return out
        if isinstance(s, n.Erase):
            for x in s.names:
                self.check_free(n.Name(x) if isinstance(x, str) else x, s.line)
            return [
                f"rt.erase({self.var_ref(x)[1]}, {x!r})"
                if isinstance(x, str)
                else f"rt.erase({self.array_field(x, s.line)}, {x.name!r})"
                for x in s.names
            ]
        if isinstance(s, n.End):
            return ["raise rt.VBAEnd()"]
        if isinstance(s, n.Unsupported):
            what = s.kind.replace("_", " ")
            message = f"line {s.line}: {what} {s.text[:60]!r}"
            return [f"rt.not_modelled({message!r})"]
        if isinstance(s, (n.Option, n.Dim, n.Const, n.Label)):
            return []
        raise VBANotImplemented(f"line {getattr(s, 'line', '?')}: statement {type(s).__name__}")

    def check_free(self, array, line):
        """Stop at ReDim or Erase of an array of a Type inside a With block on one of its elements: Excel has the array
        locked then."""
        for held in self.with_exprs:
            if isinstance(held, n.Call) and repr(held.func).lower() == repr(array).lower():
                if isinstance(self.definition(held), n.TypeDef):
                    raise VBANotImplemented(f"line {line}: ReDim or Erase of an array that a With block is using")

    def array_field(self, e, line):
        """What holds the array p.List names, for ReDim and Erase: only a Type's field is one they can change."""
        field = self.field(e)
        if field is None:
            raise VBANotImplemented(f"line {line}: ReDim or Erase of {e.name}, a member of an object")
        return field[0]

    def assign(self, s):
        t = s.target
        if self.conv.own_types:
            if not s.is_set and self.concerns_records(t, s.value):
                return self.assign_record(t, s.value)
            if isinstance(t, n.Name) and self.is_var(t.name) and self.users_member(s.value):
                self.ex(s.value)  # checked as any value; read at once here, so it needs no rt.once
                return self.assign_to(t, self._ex(s.value), s.is_set, s.line)
        variant = isinstance(t, n.Name) and self.is_var(t.name) and self.declared(t) == ("variant", False)
        value = self.whole(s.value) if variant and not s.is_set else self.ex(s.value)
        if isinstance(t, n.Call) and isinstance(t.func, n.Name) and t.func.name.lower() == "mid" and not s.is_set:
            if not self.is_var("mid") and self.conv.find("mid", self.module)[1] is None and 2 <= len(t.args) <= 3:
                # The Mid statement: Mid(s, 2, 1) = "X" puts the text over part of the variable's.
                text, start, *length = [self.ex(a.expr) for a in t.args]
                changed = f"rt.mid_statement({text}, {start}, {length[0] if length else 'None'}, {value})"
                return self.assign_to(t.args[0].expr, changed, False, s.line)
        return self.assign_to(t, value, s.is_set, s.line)

    def concerns_records(self, target, value):
        """Whether an assignment has a value of a Type, or an array of them, on either side."""
        return any(isinstance(definition(self.declared(e)[0]), n.TypeDef) for e in (target, value))

    def assign_record(self, t, value):
        """p = q for two values of one Type, or list = other for two arrays of it. VBA compiles nothing else."""
        if [str(x) for x in self.declared(t)] != [str(x) for x in self.declared(value)]:
            raise VBACompileError(f"{self.proc.name}: type mismatch: a Type given to, or given, another type")
        code, array = self._ex(value), self.declared(t)[1]
        module, src = self.property_for(t, "let")
        if src is not None:
            args = t.args if isinstance(t, n.Call) else []
            return self.property_call(module, src, args, code if array else f"rt.copy_record({code})")
        if self.called(t) is not None or self.called(getattr(t, "func", t)) is not None:
            raise VBACompileError(f"{self.proc.name}: a value given to what a procedure gives")
        holder = self.holder(t)
        if not array:
            if isinstance(t, n.Call) and isinstance(t.func, n.Name):  # an element: found after (TOrder or_lists)
                return self.value_first(code, holder, lambda x: f"rt.let_record({holder}, {x})")
            self.check_order(code, holder)
            return f"rt.let_record({holder}, {code})"
        self.check_order(code, holder)
        if isinstance(t, n.Name):
            return f"{self.var_ref(t.name)[0]} = {code}"
        return f"{self.field(t)[0]}[{t.name!r}] = {code}"

    def property_for(self, t, use):
        """The Property Let or Set that an assignment to `t` runs, as (module, src), where `t` names it by itself or
        with its module; else (None, None). A variable of that name comes first."""
        name = t.func if isinstance(t, n.Call) else t
        if isinstance(name, n.Member):
            module, src = self.qualified_proc(name, use)
            home, get = self.qualified_proc(name) if src is None else (None, None)
        elif isinstance(name, n.Name) and not self.is_var(name.name):
            module, src = self.conv.find(name.name, self.module, use)
            home, get = self.conv.find(name.name, self.module) if src is None else (None, None)
        else:
            return None, None
        if get is not None and get.kind == "property get" and not self.gives_object(home, get):
            raise VBACompileError(f"{self.proc.name}: {name.name} has no Property {use.capitalize()}")
        return module, src

    def property_call(self, module, src, args, value):
        """The call that gives a property a value: its last parameter, after those the property is asked with."""
        proc = self.conv.parse(module, src)
        a = self.args(args, byref=True, proc=proc)
        given = "{}"
        if proc.params and len(args) != len(proc.params) - 1 or any(x.name for x in args):
            last = proc.params[-1].name
            given = f"{last}={{}}" if ident_ok(last) else f"**{{{{{last!r}: {{}}}}}}"
        call = self.proc_call(module, src, ", ".join(filter(None, (a, "\0"))))
        if module.kind != "standard":
            self.check_order(value, a)
        return self.value_first(value, a, lambda x: call.replace("\0", given.format(x)))

    @staticmethod
    def both_act(value, target):
        """Whether a procedure of the project runs on both sides of an =, so that their order shows."""
        marks = ("(xl", "rt.once(", "rt.method(", "rt.new(", "rt.own_member(")
        return all(any(mark in code for mark in marks) for code in (value, target))

    def value_first(self, value, args, call):
        """call(value), the code that gives something a value, where VBA works the value out before `args`, what stands
        left of the = (TProp po_order, TOrder)."""
        return f"rt.value_first({value}, lambda x: {call('x')})" if self.both_act(value, args) else call(value)

    def check_order(self, value, target):
        """Stop where the order of the two sides shows and was not recorded."""
        if self.conv.own_types and self.both_act(value, target):
            raise VBANotImplemented(f"{self.proc.name}: procedures on both sides of this =, whose order is not known")

    def assign_set(self, t, value, line):
        """Set t = value."""
        if isinstance(self.definition(t), n.TypeDef):
            raise VBACompileError(f"{self.proc.name}: Set on a variable of a Type (Type ... End Type)")
        module, src = self.property_for(t, "set")
        if src is not None:
            return self.property_call(module, src, t.args if isinstance(t, n.Call) else [], value)
        if isinstance(t, n.Name):
            if self.predeclared(t.name.lower()) and not self.is_var(t.name):
                raise VBANotImplemented(f"line {line}: Set on {t.name}, a class's own object")
            if self.watched(t.name) and value != "rt.NOTHING":
                raise VBANotImplemented(f"line {line}: {t.name}, declared WithEvents: the events of an object")
            if not self.is_var(t.name):
                self.locals.add(t.name.lower())
            kind = self.declared_type(t.name)
            if normalise_type(kind) != "variant" and not is_object_type(kind):
                raise VBACompileError(f"{self.proc.name}: Set {t.name}, a variable declared As {kind}: object required")
            return f"rt.set_({self.var_ref(t.name)[1]}, {t.name!r}, {value})"
        if (field := self.field(t)) is not None:
            return f"rt.set_({field[0]}, {t.name!r}, {value})"
        if isinstance(t, n.Member):
            obj, name = self.holder(t.obj), self.settable(t)
            if not self.variable_of_class(t):
                self.check_order(value, obj)
            return self.value_first(value, obj, lambda x: f"rt.set_member({obj}, {name!r}, _value={x})")
        if isinstance(t, n.Call) and not (isinstance(t.func, n.Name) and not self.is_var(t.func.name)):
            a = self.args(t.args)
            if isinstance(t.func, n.Member) and self.field(t.func) is None:
                obj, name = self.holder(t.func.obj), self.settable(t.func)
                self.check_order(value + a, obj)
                if self.definition(t.func.obj) is None:  # found at run time: the arguments come first
                    return f"rt.set_member({obj}, {name!r}, {a}, _value={value})"
                return self.value_first(value, a, lambda x: f"rt.set_member({obj}, {name!r}, {a}, _value={x})")
            holder = self.var_ref(t.func.name)[0] if isinstance(t.func, n.Name) else self._ex(t.func)
            return self.value_first(value, a, lambda x: f"rt.set_index({holder}, ({a},), {x})")
        raise VBANotImplemented(f"line {line}: Set on this kind of target")

    def variable_of_class(self, t):
        """Whether obj.Name is a public variable of a class, by how obj is declared."""
        owner = self.definition(t.obj)
        return isinstance(owner, n.Module) and t.name.lower() in public_variables(owner)

    def settable(self, t):
        """The name of a class's member that Set gives an object, checked; any other object's as it is."""
        owner = self.definition(t.obj)
        if not isinstance(owner, n.Module):
            return t.name
        found = self.member(owner, t.name, "set")
        if isinstance(found, n.VarDecl):
            kind = self.conv.type_name(found.type_name, t.name, owner)
            if normalise_type(kind) != "variant" and not is_object_type(kind):
                raise VBACompileError(f"{self.proc.name}: Set {t.name}, a variable declared As {found.type_name}")
        return self.member_name(owner, t.name, "set")

    def watched(self, name):
        """Whether the module declares the variable WithEvents, and has procedures for its events."""
        decls = [x for d in self.module.declarations for x in getattr(d, "decls", ())]
        return any(x.with_events and x.name.lower() == name.lower() for x in decls) and any(
            key.startswith(name.lower() + "_") for key in self.module.procedures
        )

    def assign_to(self, t, value, is_set, line):
        """The Python line that gives the target `t` the value of the Python expression `value`."""
        s = n.Assign(t, None, is_set, line=line)
        if s.is_set:
            return self.assign_set(t, value, line)
        module, src = self.property_for(t, "let")
        if src is not None:
            return self.property_call(module, src, t.args if isinstance(t, n.Call) else [], value)
        if isinstance(t, n.Name):
            key = t.name.lower()
            if self.const(key)[0] and not self.is_var(t.name):
                raise VBACompileError(f"line {s.line}: assignment to constant {t.name}")
            if not self.is_var(t.name) and key in GLOBAL_MEMBERS:
                return f"{self.global_ref(t.name)} = {value}"
            if not self.is_var(t.name):
                if self.explicit:
                    raise VBACompileError(f"{self.proc.name}: variable not defined: {t.name}")
                self.locals.add(key)
            return f"{self.var_ref(t.name)[0]} = {value}"
        if isinstance(t, n.Call):
            func = t.func
            if isinstance(func, n.Name) and self.is_var(func.name):
                if self.is_array(func.name):
                    return f"{self.var_ref(func.name)[0]}[{self.args(t.args)}] = {value}"
                return f"rt.let_index({self.var_ref(func.name)[0]}, ({self.args(t.args)},), {value})"
            if (field := self.field(func)) is not None:
                self.check_order(value, self._ex(func) + self.args(t.args))
                if field[1].bounds is not None or field[1].dynamic:
                    return f"{self._ex(func)}[{self.args(t.args)}] = {value}"
                return f"rt.let_index({self._ex(func)}, ({self.args(t.args)},), {value})"
            if isinstance(func, n.Call):  # into what a call gave: c(3)(0) = 7, a(1)(2) = 7
                return f"rt.let_index({self.ex(func)}, ({self.args(t.args)},), {value})"
            if isinstance(func, n.Member) and self.qualified_proc(func)[1] is None and not self.library_function(func):
                a, owner, name = self.args(t.args), self.definition(func.obj), func.name
                obj, sheet = self.ex(func.obj), self.sheet_member(func)
                if owner is not None:
                    name, found = self.member_name(owner, name, "let"), self.member(owner, name, "let")
                    if a and (isinstance(found, n.VarDecl) or not self.conv.parse(owner, found).params[1:]):
                        self.check_item(func, let=True)
                        self.check_order(value, a)
                    self.check_order(value + a, obj)
                elif a and (sheet or self.users_member(func)) and self.both_act(value + a, obj):
                    sheets = "_sheets=SHEETS, " if sheet else ""
                    return f"rt.let_late(lambda: {obj}, {name!r}, {a}, {sheets}_value={value})"
                how = "rt.own_let(SHEETS, " if sheet else "rt.let_call("
                return f"{how}{obj}, {name!r}, {a + ', ' if a else ''}_value={value})"
            return f"rt.let({self.ex(t)}, {value})"
        if isinstance(t, n.Member):
            owner, name, obj = self.definition(t.obj), t.name, self.holder(t.obj)
            if isinstance(owner, n.TypeDef):
                self.check_kept(t.obj)
                self.member(owner, name)
                if self.both_act(value, obj):  # what holds the field comes first (TType ty_errors)
                    return f"rt.let_field({obj}, {name!r}, {value})"
                return f"{obj}.{name} = {value}" if ident_ok(name) else f"{obj}[{name!r}] = {value}"
            if self.sheet_member(t):
                return self.value_first(value, obj, lambda x: f"rt.own_let(SHEETS, {obj}, {name!r}, _value={x})")
            if owner is not None:
                if not self.variable_of_class(t):
                    self.check_order(value, obj)
                name = self.member_name(owner, name, "let")
            if member_ok(name):  # Python too works the value out before the object
                return f"{obj}.{name} = {value}"
            if self.users_member(t):
                return self.value_first(value, obj, lambda x: f"rt._let_member({obj}, {name!r}, {x})")
            return f"rt._let_member({obj}, {name!r}, {value})"
        raise VBANotImplemented(f"line {s.line}: assignment target {type(t).__name__}")

    def call_statement(self, s):
        t = s.target
        if s.args is None:
            if isinstance(t, n.Name):
                key = t.name.lower()
                module, src = self.conv.find(t.name, self.module)
                if src is not None:
                    return self.statement_call(module, src, [])
                self.check_external(t.name)
                if key in BUILTINS:
                    return f"rt.{CANONICAL.get(key, t.name)}()"
                if key in GLOBAL_MEMBERS:
                    return f"{self.global_ref(t.name)}()"
                raise _undefined(self.proc, t.name)
            if isinstance(t, n.Member):
                module, src = self.qualified_proc(t)
                if src is not None:
                    return self.statement_call(module, src, [])
                self.check_method(t, alone=True)
                return self.late_statement(t, []) or f"{self._ex(t)}()"
            return self._ex(t)
        self.check_method(t)
        return self.late_statement(t, s.args) or self._ex(n.Call(t, s.args))

    def late_statement(self, t, args):
        """obj.Name args, where Name is found at run time and may be a sheet's own or a class's; else None."""
        sheet = self.sheet_member(t)
        if not sheet and not (self.users_member(t) and self.definition(t.obj) is None):
            return None
        a = self.args(args, byref=True)
        return f"rt.{'own_run(SHEETS, ' if sheet else 'run('}{self.holder(t.obj)}, {t.name!r}{', ' + a if a else ''})"

    def statement_call(self, module, src, args):
        if src.kind == "property get":
            raise VBACompileError(f"{self.proc.name}: invalid use of property {src.name}")
        return self.proc_call(module, src, self.args(args, byref=True, proc=self.conv.parse(module, src)))

    def check_method(self, t, alone=False):
        """Stop at a statement obj.Name where Name is a class's variable or property, or a field, and where (`alone`)
        it has no arguments and wants some."""
        owner = self.definition(t.obj) if isinstance(t, n.Member) else None
        if owner is not None:
            found = self.member(owner, t.name)
            if isinstance(found, n.VarDecl) or found.kind == "property get":
                raise VBACompileError(f"{self.proc.name}: invalid use of property {t.name}")
            if alone:
                self.check_args([], self.conv.parse(owner, found))

    # --- driving ---
    def generate(self):
        p = self.proc
        params = [
            (
                x.name,
                x.byval,
                x.optional,
                (const_value(x.default, self.consts, self.conv, self.module) if x.default is not None else None),
                self.types[x.name.lower()],
                x.paramarray,
            )
            for x in p.params
        ]
        problems, breaks = analyse(p) if not self.conv.force_flat else (["flat form requested"], set())
        self.breaks = breaks
        py = self.conv.py_name(self.module, self.src)
        button = [label for label, macro in self.conv.entry_points if label and macro.lower() == p.name.lower()]
        where = f"VBA: {self.module.name}.{p.name} (lines {self.src.first_line}-{self.src.last_line})"
        doc = (f'Button "{button[0]}". ' if button else "") + where
        body_lines = []
        saved, self.lines = self.lines, body_lines
        if problems:
            self.flat(problems)
        else:
            self.block(p.body, 1, top=True)
            if returns(p):
                self.emit(1, f"return rt.result(v, {p.name!r})")
        self.lines = saved
        in_class = self.module.kind == "class"
        header = [f"def {py}(xl, {'me, ' if in_class else ''}*args, **kwargs):", f"    {doc_literal(doc)}"]
        name = " ".join([p.name, *p.kind.split()[1:]])  # "Rate get": a property's Get and Let have their own Statics
        result = (p.name, self.types[p.name.lower()]) if returns(p) else None
        if p.returns_array:
            result += (True,)
        frame = (
            f"    v = rt.Frame(xl, {'me.scope' if in_class else self.conv.module_id(self.module)}, {name!r}, "
            f"decls={self.decls!r}, params={params!r}, args=args, kwargs=kwargs"
            + (f", returns={result!r}" if result else "")
            + ")"
        )
        lines = header + [frame]
        if p.kind == "property let" and params and is_object_type(params[-1][4]):
            lines.append(f"    rt.no_object(v, {params[-1][0]!r})")
        return lines + body_lines

    def block(self, stmts, ind, top=False):
        start = len(self.lines)
        for s in stmts:
            self.statement(s, ind, top)
        if not any(line.strip() and not line.strip().startswith("#") for line in self.lines[start:]):
            self.emit(ind, "pass")

    def wrap_rn(self, ind, line, code_lines, left_over=None):
        if self.rn and code_lines:
            code_lines = self.failing(code_lines, left_over, f"rt.skipped(err, {line})")
        elif left_over is not None:
            code_lines = self.failing(code_lines, left_over, "raise")
        for c in code_lines:
            self.emit(ind, c)

    def cond(self, expr, line, on_error=True):
        if self.rn:
            return f"rt.cond_rn(lambda: {self.ex(expr)}, {on_error}, {line})"
        return f"rt.cond({self.ex(expr)})"

    def statement(self, s, ind, top):
        line = getattr(s, "line", 0)
        if isinstance(s, n.Label):
            self.emit(ind, f"# {s.name}:")
            return
        if isinstance(s, (n.Dim, n.Const, n.Option)):
            return
        self.vba_comment(ind, line)
        if isinstance(s, n.OnError):
            self.rn = s.mode == "resume_next"
            self.emit(ind, "rt.on_error()")
            return
        if isinstance(s, n.GoTo):
            self.emit(ind, "break")
            return
        if isinstance(s, n.Exit):
            if s.kind in ("for", "do"):
                self.emit(ind, "break")
            elif returns(self.proc):
                self.emit(ind, f"return rt.result(v, {self.proc.name!r})")
            else:
                self.emit(ind, "return")
            return
        if isinstance(s, n.If):
            for i, (c, body) in enumerate(s.branches):
                self.emit(ind, f"{'if' if i == 0 else 'elif'} {self.cond(c, line)}:")
                self.block(body, ind + 1)
            if s.else_body is not None:
                self.emit(ind, "else:")
                self.block(s.else_body, ind + 1)
            return
        if isinstance(s, n.For):
            if not isinstance(s.var, n.Name):
                raise VBANotImplemented(f"line {line}: For with a counter that is not a plain variable")
            k = self.new("")
            if not self.is_var(s.var.name):
                self.locals.add(s.var.name.lower())
            scope = self.var_ref(s.var.name)[1]
            counter = self.var_ref(s.var.name)[0]
            step = self.ex(s.step) if s.step is not None else "1"
            init = f"rt.for_init({scope}, {s.var.name!r}, {self.ex(s.start)}, {self.ex(s.end)}, {step})"
            test = f"rt.for_test({counter}, end{k}, step{k})"
            if self.rn:
                init, test = f"rt.header(lambda: {init}, {line})", f"rt.header(lambda: {test}, {line})"
            self.emit(ind, f"end{k}, step{k} = {init}")
            self.emit(ind, f"while {test}:")
            self.block(s.body, ind + 1)
            nxt = f"{counter} = rt.add({counter}, step{k})"
            if self.rn:
                nxt = f"rt.header(lambda: rt.step({scope}, {s.var.name!r}, step{k}), {line})"
            self.emit(ind + 1, nxt)
            return
        if isinstance(s, n.ForEach):
            if not isinstance(s.var, n.Name):
                raise VBANotImplemented(f"line {line}: For Each with a target that is not a plain variable")
            k = self.new("item")
            if not self.is_var(s.var.name):
                self.locals.add(s.var.name.lower())
            coll = f"rt.each({self.whole(s.collection)})"
            if self.rn:
                coll = f"rt.header(lambda: {coll}, {line})"
            self.emit(ind, f"for {k} in {coll}:")
            self.emit(ind + 1, f"rt.assign_each({self.var_ref(s.var.name)[1]}, {s.var.name!r}, {k})")
            self.block(s.body, ind + 1)
            if self.seen_after(s):
                code, scope = self.var_ref(s.var.name)
                gone = f"rt.set_({scope}, {s.var.name!r}, rt.NOTHING)"
                self.emit(ind, "else:")
                self.emit(ind + 1, gone if is_object_type(self.declared_type(s.var.name)) else f"{code} = rt.EMPTY")
            return
        if isinstance(s, n.While):
            self.emit(ind, f"while {self.cond(s.cond, line)}:")
            self.block(s.body, ind + 1)
            return
        if isinstance(s, n.DoLoop):
            if s.pre:
                kind, c = s.pre
                test = self.cond(c, line, True) if kind == "while" else f"not {self.cond(c, line, False)}"
                self.emit(ind, f"while {test}:")
            else:
                self.emit(ind, "while True:")
                if not s.post:
                    self.emit(ind + 1, "rt.tick()")  # no condition to count its turns: see runtime.tick
            self.block(s.body, ind + 1)
            if s.post:
                kind, c = s.post
                exit_test = f"not {self.cond(c, line, False)}" if kind == "while" else self.cond(c, line, True)
                self.emit(ind + 1, f"if {exit_test}:")
                self.emit(ind + 2, "break")
            return
        if isinstance(s, n.With):
            name = self.new("w")
            value = self.with_object(s.obj)
            if self.rn:
                value = f"rt.try_value(lambda: {value}, rt.NOTHING, {line})"
            self.emit(ind, f"{name} = {value}")
            self.with_stack.append(name)
            self.with_exprs.append(s.obj)
            self.block(s.body, ind)
            self.with_stack.pop()
            self.with_exprs.pop()
            return
        if isinstance(s, n.Select):
            name = self.new("case")
            subject = f"rt.val({self.ex(s.subject)})"
            if self.rn:
                subject = f"rt.header(lambda: {subject}, {line})"
            self.emit(ind, f"{name} = {subject}")
            first = True
            for conds, body in s.cases:
                test = " or ".join(self.case_test(name, s.subject, c) for c in conds)
                if self.rn:
                    test = f"rt.cond_rn(lambda: {test}, True, {line})"
                self.emit(ind, f"{'if' if first else 'elif'} {test}:")
                first = False
                self.block(body, ind + 1)
            if s.else_body is not None:
                if first:
                    self.block(s.else_body, ind)
                else:
                    self.emit(ind, "else:")
                    self.block(s.else_body, ind + 1)
            return
        if isinstance(s, (n.End, n.Unsupported)):
            for c in self.simple(s):
                self.emit(ind, c)
            return
        left_over = self.left_over(s, self.rn)
        self.wrap_rn(ind, line, self.simple(s), left_over)

    def with_object(self, e):
        """The object of a With block, or the variable, field or element of a Type it stands for. It is looked up once:
        With ActiveSheet stays with the sheet that was active then."""
        if isinstance(self.definition(e), n.TypeDef):
            self.check_kept(e)
            return self._ex(e)
        code = self.ex(e)
        return f"rt.once({code})" if self.can_change(e) and not code.startswith("rt.once(") else code

    def can_change(self, e):
        """Whether an object's name, as the generated code asks for it each time it is used, can come to stand for
        another: ActiveSheet, Range("A1").CurrentRegion. A variable, and what a call gives, cannot."""
        if isinstance(e, n.Name):
            return self.resolve(e.name) == "global" and e.name.lower() not in SAME_OBJECTS
        if isinstance(e, n.Member) and self.qualified_proc(e)[1] is None:
            return e.name.lower() not in SAME_OBJECTS or self.can_change(e.obj)
        return False

    def seen_after(self, loop):
        """Whether the code can see what a For Each leaves in its variable once it is through: Nothing, or Empty in a
        Variant."""
        name = loop.var.name.lower()
        if normalise_type(self.declared_type(name)) != "variant" and not is_object_type(self.declared_type(name)):
            return False
        if name not in self.locals or returns(self.proc) and name == self.proc.name.lower():
            return True
        if any(p.name.lower() == name and not p.byval for p in self.proc.params) or self.proc.is_static:
            return True
        return self.used_outside(name, self.proc.body)

    def used_outside(self, name, stmts):
        """Whether some statements use a variable other than in, or as the variable of, a For Each over it."""
        for s in stmts:
            if isinstance(s, n.Dim) and s.is_static and any(d.name.lower() == name for d in s.decls):
                return True
            own = isinstance(s, n.ForEach) and isinstance(s.var, n.Name) and s.var.name.lower() == name
            exprs = [s.collection] if own else statement_exprs(s)
            if any(used.lower() == name for used in _names([n.CallStmt(e) for e in exprs])[0]):
                return True
            if not own and any(self.used_outside(name, body) for body in child_blocks(s)):
                return True
        return False

    def case_test(self, value, subject, c):
        """The test of one Case condition against the Select Case value held in the Python name `value`."""
        if c.kind == "eq":
            return f"rt.case_eq({value}, {self.ex(c.expr)}{self.text_arg}{self.kinds(subject, c.expr)})"
        if c.kind == "range":
            k = self.kinds(subject, c.expr, c.expr2)
            return f"rt.case_range({value}, {self.ex(c.expr)}, {self.ex(c.expr2)}{self.text_arg}{k})"
        compare = BINOPS[c.op]  # Case Is > 5
        return f"rt.cond(rt.{compare}({value}, {self.ex(c.expr)}{self.text_arg}{self.kinds(subject, c.expr)}))"

    # --- step-by-step form (any GoTo / On Error GoTo) ---
    def flat(self, problems):
        compiled = Compiler(self.proc).compile()
        code = compiled.code
        self.emit(1, f"# Written as numbered steps because of: {'; '.join(sorted(set(problems)))}")
        self.emit(1, "w = []")
        self.emit(1, "st = {}")
        self.emit(1, f"DEPTH = {tuple(ins.depth for ins in code)!r}")
        self.emit(1, f"KIND = {tuple(ins.op for ins in code)!r}")
        labels = {name: pc for name, pc in compiled.labels.items()}
        self.emit(1, f"LABELS = {labels!r}")
        self.emit(1, "pc = 0")
        self.emit(1, f"while pc < {len(code)}:")
        self.emit(2, "try:")
        for i, ins in enumerate(code):
            self.emit(3, f"{'if' if i == 0 else 'elif'} pc == {i}:")
            if ins.line:
                self.vba_comment(4, ins.line)
            for c in self.flat_instruction(i, ins, labels):
                self.emit(4, c)
        if not code:
            self.emit(3, "pass")
        self.emit(2, "except rt.CAUGHT as err:")
        self.emit(3, "pc = rt.handle_error(v, err, pc, w, DEPTH, KIND[pc])")
        if returns(self.proc) or self.handles_errors():
            self.emit(1, self.flat_return())

    def handles_errors(self):
        """Whether the procedure has an error handler, which it can end in: a caller then finds Err clear."""
        return any(isinstance(s, n.OnError) and s.mode == "goto" for s in walk_statements(self.proc.body))

    def flat_return(self):
        if returns(self.proc):
            return f"return rt.result(v, {self.proc.name!r})"
        return "return rt.leave(v)" if self.handles_errors() else "return"

    def flat_instruction(self, i, ins, labels):
        op = ins.op
        self.with_exprs = list(ins.withs)
        self.with_stack = ["w[-1]"] if ins.depth > 0 or op == "with_pop" else []
        nxt = f"pc = {i + 1}"
        if op == "stmt":
            s = ins.a
            if isinstance(s, n.OnError):
                mode = {"resume_next": '"resume_next"', "goto": '"goto"', "goto0": "None"}[s.mode]
                target = labels.get(s.label) if s.label else None
                return [f"rt.set_on_error(v, {mode}, {target!r})", nxt]
            if isinstance(s, n.Resume):
                if s.target is None:
                    return ['pc = rt.resume(v, "resume", None, w, DEPTH)']
                if s.target == "next":
                    return ['pc = rt.resume(v, "next", None, w, DEPTH)']
                return [f'pc = rt.resume(v, "label", {labels[s.target]}, w, DEPTH)']
            left_over, lines = self.left_over(s, self.goes_on), self.simple(s)
            return (lines if left_over is None else self.failing(lines, left_over, "raise")) + [nxt]
        if op in ("jif", "jit"):
            neg = "" if op == "jif" else "not "
            return [f"pc = {i + 1} if {neg}rt.cond({self.ex(ins.a)}) else rt.jump(w, DEPTH, {ins.b})"]
        if op == "jmp":
            return [f"pc = rt.jump(w, DEPTH, {ins.a})"]
        if op == "goto":
            return [f"pc = rt.jump(w, DEPTH, {ins.b})"]
        if op == "return":
            return [self.flat_return()]
        if op == "for_init":
            s = ins.b
            if not isinstance(s.var, n.Name):
                raise VBANotImplemented(f"line {s.line}: For with a counter that is not a plain variable")
            if not self.is_var(s.var.name):
                self.locals.add(s.var.name.lower())
            step = self.ex(s.step) if s.step is not None else "1"
            scope = self.var_ref(s.var.name)[1]
            return [
                f"st[{ins.a}] = rt.for_init({scope}, {s.var.name!r}, {self.ex(s.start)}, {self.ex(s.end)}, {step})",
                nxt,
            ]
        if op == "for_test":
            scope = self.var_ref(ins.b.var.name)[1]
            return [
                f"pc = {i + 1} if rt.for_ok({scope}, {ins.b.var.name!r}, st, {ins.a}) else rt.jump(w, DEPTH, {ins.c})"
            ]
        if op == "for_next":
            scope = self.var_ref(ins.b.var.name)[1]
            return [f"rt.for_next({scope}, {ins.b.var.name!r}, st, {ins.a})", f"pc = {ins.c}"]
        if op == "each_init":
            if not self.is_var(ins.b.var.name):
                self.locals.add(ins.b.var.name.lower())
            return [f"st[{ins.a}] = rt.each({self.whole(ins.b.collection)})", nxt]
        if op == "each_next":
            scope = self.var_ref(ins.b.var.name)[1]
            return [
                f"pc = {i + 1} if rt.each_next({scope}, {ins.b.var.name!r}, st, {ins.a}) else rt.jump(w, DEPTH, {ins.c})"
            ]
        if op == "with_push":
            self.with_stack = ["w[-1]"] if ins.depth > 0 else []
            return [
                "try:",
                f"    w.append({self.with_object(ins.a)})",
                "except rt.CAUGHT:",
                "    w.append(rt.NOTHING)",
                "    raise",
                nxt,
            ]
        if op == "with_pop":
            return ["w.pop()", nxt]
        if op == "select":
            self.select_kinds[ins.a] = ins.b
            return [f"st[{ins.a}] = rt.val({self.ex(ins.b)})", nxt]
        if op == "case":
            tests = [self.case_test(f"st[{ins.a}]", self.select_kinds[ins.a], c) for c in ins.b]
            return [f"pc = {i + 1} if ({' or '.join(tests)}) else rt.jump(w, DEPTH, {ins.c})"]
        raise VBANotImplemented(f"instruction {op}")


def analyse(proc):
    """Can this procedure be written as structured Python? Returns (problems, gotos that are breaks)."""
    problems, breaks = [], set()

    def walk(stmts, loops, top):
        for i, s in enumerate(stmts):
            if isinstance(s, n.OnError):
                if not top:
                    problems.append("On Error inside a block")
                if s.mode == "goto":
                    problems.append("On Error GoTo")
            elif isinstance(s, n.Resume):
                problems.append("Resume")
            elif isinstance(s, n.GoTo):
                if loops and s.label in loops[-1][1]:
                    breaks.add(id(s))
                else:
                    problems.append(f"GoTo {s.label}")
            elif isinstance(s, n.Exit) and s.kind in ("for", "do"):
                want = (n.For, n.ForEach) if s.kind == "for" else (n.DoLoop,)
                if not loops or not isinstance(loops[-1][0], want):
                    problems.append(f"Exit {s.kind} across another loop")
            elif isinstance(s, (n.For, n.ForEach, n.While, n.DoLoop)):
                after = set()
                for nxt in stmts[i + 1 :]:
                    if isinstance(nxt, n.Label):
                        after.add(nxt.name)
                    else:
                        break
                walk(s.body, loops + [(s, after)], False)
            else:
                for body in child_blocks(s):
                    walk(body, loops, False)

    walk(proc.body, [], True)
    return problems, breaks


def convert(project, workbook_name, entry_points, out_path=None, runtime_dir=None, force_flat=False):
    return Conversion(project, workbook_name, entry_points, force_flat).source(out_path, runtime_dir)
