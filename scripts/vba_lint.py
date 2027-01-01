"""
Check .bas / .cls / .frm files against the limits VBA enforces at import time.

Catching these in text is the point: every one of them fails inside Excel as a
modal dialog that COM cannot suppress, so the cost of finding out the hard way
is a message box on somebody's desktop and a wedged automation.

    python vba_lint.py [<file-or-folder> ...]      (default: the current folder)

Exit code 0 when everything passes, 1 when anything fails. Warnings are
printed and leave the exit code alone.

Author : Abdallah Ali
Version: 1.13 - 27-01-01
    * A Declare of GetWindowLongPtrA/W or SetWindowLongPtrA/W outside
      #If Win64 fails the file: 32-bit user32 has no such functions
      (measured 27-01-01). Skipped when Platforms: says "x64 only".
Version: 1.12 - 26-12-30
    * The TAB warning says what VBA does with a TAB inside a string
      literal: it becomes spaces. The text said VBA keeps it, which was
      never measured (measured in Excel and Word 26-12-30).
Version: 1.11 - 26-12-25
    * A procedure, variable, constant or parameter named after a reserved
      word fails the file: "Sub Put(...)" is a syntax error, and Word then
      says only "Can't run the specified macro". The 99 words are the ones
      the VBA editor refused of the 129 tried (measured in Word 26-12-25).
Version: 1.10 - 26-12-23
    * A Do or While loop that calls DoEvents and never pauses is a warning:
      it keeps a CPU core busy for as long as it waits (measured in Word
      26-12-22: 3.78 s of CPU over a 4.11 s wait, 0.16 s with Sleep 1).
Version: 1.9 - 26-10-25
    * One name declared twice in one scope fails the file, letter case
      aside: VBA ignores case, so "Dim cC" and "Dim CC" in one procedure is
      a Duplicate declaration that only Debug > Compile shows (a probe
      module failed that way, 26-10-25). Procedure scope: parameters, Dim,
      Static, Const, a Function's own name; module scope: variables,
      constants, Declares, Types, Enums, Events, procedures.
Version: 1.8 - 26-10-24
    * A date literal (#12:00:00 AM#) no longer splits a statement at its
      colons: a Function with one as a default value was reported as
      having no As on its return.
Version: 1.7 - 26-10-23
    * "End Sub ' comment" closes the procedure: a declaration after it was
      missed, because only a bare End Sub was recognised.
    * Option, Implements and Event below the first procedure fail the file
      too (each a compile error, measured in Excel 26-10-23; #Const there
      compiles and is still not reported).
    * A path that does not exist is a FAIL line, not a traceback.
    * The BOM message says "save without a BOM": non-ASCII is not checked.
Version: 1.6 - 26-10-22
    * A bare CR (no LF after it) fails the file, with its line numbers:
      Import takes it as a line break the file does not show, and inside
      a string or a comment it is a compile error. A bare LF is reported
      by line number too, not only as a count.
    * A TAB inside a string literal is a warning: it compiles, but it is
      usually an unescaped \t written by a script ("C:\temp").
Version: 1.5 - 26-10-20
    * A declaration with no As is a warning: a variable, constant,
      parameter, Function, Property Get, Declare or Event parameter left
      untyped is a Variant silently - write As Variant when that is
      meant. A type-declaration character (x$, n&) counts as typed;
      Type and Enum bodies are not checked; not under a Deprecated folder.
Version: 1.4 - 26-10-20
    * DEBUG_MODE in code (not in a comment or a string) fails the file:
      modules log through LogIt, switched by NO_TOOLS_LOG and nothing else.
    * "#If NO_TOOLS_LOG = 0" is a warning (the old LogIt form; now
      "#If NO_TOOLS_LOG Then ... #Else WriteLog"), except under a
      Deprecated folder. A file with warnings only prints "warn".
Version: 1.3 - 26-09-27
    * Component names are limited to 24 characters, not VBA's 31: a tool
      that renames a component aside needs room for a suffix, and
      Tools_WebView2_ShowWebpageModal (31) made an update fail.
Version: 1.2 - 26-09-25
    * A .frm with its .frx beside it may keep its Attribute lines (such as
      "Attribute WV2.VB_VarHelpID = -1"): it goes in by Remove + Import,
      which reads them as attributes. A .frm without one is still checked.
Version: 1.1 - 26-09-24
    * Declarations after the first procedure are a compile error. Added the
      check after the bcrypt block went into the middle of Tools_Encryption.
    * Attribute lines below the header break any file written in through
      CodeModule, which is how this repo's forms and ThisDocument travel.
Version: 1.0 - 26-09-17
"""
import io
import os
import re
import sys

MAX_CONTINUATIONS = 24      # per statement; 25 makes Import throw 0x800A9D00
MAX_LINE_CHARS = 1023       # per physical line
MAX_NAME_CHARS = 24         # module name: house limit (VBA allows 31)

CLASS_HEADER = [
    "VERSION 1.0 CLASS",
    "BEGIN",
    "END",
]

# A procedure opens; nothing may sit at module level below it.
PROC = re.compile(
    r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?"
    r"(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+\w", re.I)
PROC_END = re.compile(r"^\s*End\s+(?:Sub|Function|Property)\s*(?:'.*)?$", re.I)

# Module-level statements: Declare / Const / Dim / Type / Enum / Event,
# Option and Implements, and the bare "Private mFoo As String" form that none
# of those keywords catch. #Const is not one: it compiles anywhere (measured
# in Excel 26-10-23).
DECL = re.compile(
    r"^\s*(?:(?:Public|Private|Global|Friend)\s+)?"
    r"(?:Declare\b|Const\b|Dim\b|Type\s+\w|Enum\s+\w|WithEvents\b|Event\s+\w)"
    r"|^\s*(?:Option\s+\w|Implements\s+\w)", re.I)
DECL_VAR = re.compile(
    r"^\s*(?:Public|Private|Global)\s+(?:WithEvents\s+)?\w+(?:\(\))?\s+As\s+",
    re.I)

# The files an add-in's build writes in through CodeModule rather than
# Remove + Import, because no .frx travels with them.
CODEMODULE_IMPORT = (".frm",)
CODEMODULE_NAMES = ("thisdocument.cls",)

# Logging is switched by NO_TOOLS_LOG alone; DEBUG_MODE is not a switch here.
DEBUG_MODE = re.compile(r"\bDEBUG_MODE\b", re.I)
# The old LogIt form, "#If NO_TOOLS_LOG = 0 Then" (or #ElseIf).
OLD_NO_TOOLS_LOG = re.compile(r"^\s*#(?:Else)?If\b.*\bNO_TOOLS_LOG\s*=\s*0\b", re.I)
STRING = re.compile(r'"[^"]*"')

# Line breaks other than CRLF (1.6)
BARE_CR = re.compile(rb"\r(?!\n)")
BARE_LF = re.compile(rb"(?<!\r)\n")
MAX_LINES_LISTED = 10
REM_LINE = re.compile(r"^\s*Rem\b", re.I)

# Untyped declarations (1.5)
DECL_HEAD = re.compile(r"^(?:(?:Public|Private|Global|Friend|Dim|Static)\s+)+(?:WithEvents\s+)?"
                       r"|^(?:Public\s+|Private\s+)?Const\s+", re.I)
CONST_AFTER_SCOPE = re.compile(r"^Const\s+", re.I)
SIG_HEAD = re.compile(
    r"^(?:(?:Public|Private|Friend|Global)\s+)?(?:Static\s+)?"
    r"(?:(Declare)\s+(?:PtrSafe\s+)?(Sub|Function)|(Event)|(Sub|Function|Property\s+(?:Get|Let|Set)))"
    r"\s+(\w+[%&$!#@^]?)", re.I)
BLOCK_OPEN = re.compile(r"^(?:(?:Public|Private)\s+)?(Type|Enum)\s+\w", re.I)
BLOCK_CLOSE = re.compile(r"^End\s+(Type|Enum)\b", re.I)
TYPE_CHAR = re.compile(r"\w[%&$!#@^]$")
# A date literal, #12:00:00 AM#: its colons are not statement separators (1.8).
# Not after a word character, where # is a type character (x#).
DATE_LITERAL = re.compile(r"(?<!\w)#[^#]*#")
NOT_DECL = re.compile(r"^(?:Sub|Function|Property|Declare|Event|Type|Enum|Static\s+(?:Sub|Function|Property))\b",
                      re.I)


def code_part(line):
    """The line without its string literals and its comment."""
    code = STRING.sub('""', line)
    if code.lstrip()[:4].lower() == "rem ":
        return ""
    return code.split("'", 1)[0]


def break_lines(raw, pattern):
    """The line numbers of every match of pattern in the raw bytes, counted
    as the other checks count them: a line ends at every LF."""
    return [raw.count(b"\n", 0, m.start()) + 1 for m in pattern.finditer(raw)]


def line_list(numbers):
    """"line 3" / "lines 3, 9" - the first MAX_LINES_LISTED, then a count."""
    shown = ", ".join(str(n) for n in numbers[:MAX_LINES_LISTED])
    more = len(numbers) - MAX_LINES_LISTED
    if more > 0:
        shown += " and %d more (%d in all)" % (more, len(numbers))
    return ("line " if len(numbers) == 1 else "lines ") + shown


def tabs_in_strings(lines):
    """A TAB inside a string literal (a warning).

    The module compiles, but VBA turns the TAB into spaces (how many
    varies), and the code runs with those (measured in Excel and
    Word 26-12-30: Import, AddFromString and InsertLines). It is usually a
    script that wrote "\t" unescaped: "C:\temp" is C:<TAB>emp in the file
    and "C:  emp" in VBA. Tabs in indentation and comments are left alone.
    """
    warnings = []
    for i, line in enumerate(lines, start=1):
        if "\t" not in line or REM_LINE.match(line):
            continue
        in_str = False
        for ch in line:
            if ch == '"':
                in_str = not in_str
            elif ch == "'" and not in_str:
                break
            elif ch == "\t" and in_str:
                warnings.append(
                    "line %d has a TAB inside a string literal - it compiles, but VBA "
                    "turns the TAB into spaces. It is "
                    "usually an unescaped \\t written by a script (\"C:\\temp\" becomes "
                    "C:<TAB>emp); write vbTab where a tab is meant" % i)
                break
    return warnings


def late_declarations(lines):
    """Anything declared at module level below the first procedure.

    VBA closes the declarations section as soon as a Sub or Function opens, so
    a Declare or a Const put next to the code that uses it is a compile error.
    It survives an import and a reopen untouched - the project only complains
    when something asks it to compile, which is the first macro somebody runs.
    """
    problems = []
    in_proc, first_proc, continued = False, None, False
    for i, line in enumerate(lines, start=1):
        stripped = line.strip()
        was_continued, continued = continued, stripped.endswith(" _")
        if (was_continued or not stripped or stripped.startswith("'")
                or stripped.startswith("#") or stripped[:4].lower() == "rem "):
            continue
        if PROC_END.match(line):
            in_proc = False
            continue
        if PROC.match(line):
            in_proc = True
            if first_proc is None:
                first_proc = i
            continue
        if first_proc and not in_proc and (DECL.match(line)
                                           or DECL_VAR.match(line)):
            problems.append(
                "line %d is a module-level statement, below the procedure that "
                "starts on line %d: %r - VBA allows nothing at module level "
                "once a procedure has opened, so the project will not compile"
                % (i, first_proc, stripped[:60]))
    return problems


def stray_attributes(lines):
    """Attribute lines below the VB_Name header run.

    Harmless in the file - the VBE writes them on export and reads them back on
    import. Fatal when the file travels the other way: a form with no .frx is
    written in through CodeModule.AddFromString, which takes every line as code,
    and "Attribute WV2.VB_VarHelpID = -1" is not code.
    """
    problems, seen_header = [], False
    for i, line in enumerate(lines, start=1):
        if line.startswith("Attribute VB_"):
            seen_header = True
        elif seen_header and line.startswith("Attribute "):
            problems.append(
                "line %d is %r - this file goes into the project through "
                "CodeModule, which takes that as a line of code and the "
                "project will not compile" % (i, line.strip()[:60]))
    return problems


def logging_switches(lines, path):
    """DEBUG_MODE in code (a problem), and the old "#If NO_TOOLS_LOG = 0"
    LogIt form (a warning, not under a Deprecated folder)."""
    problems, warnings = [], []
    parts = os.path.normpath(os.path.abspath(path)).lower().split(os.sep)
    deprecated = "deprecated" in parts
    for i, line in enumerate(lines, start=1):
        code = code_part(line)
        if DEBUG_MODE.search(code):
            problems.append(
                "line %d uses DEBUG_MODE: %r - log through LogIt, switched by "
                "NO_TOOLS_LOG and nothing else" % (i, line.strip()[:60]))
        if not deprecated and OLD_NO_TOOLS_LOG.match(code):
            warnings.append(
                "line %d is the old LogIt form %r - write #If NO_TOOLS_LOG Then "
                "Debug.Print #Else WriteLog #End If" % (i, line.strip()[:60]))
    return problems, warnings


def _top_split(text, sep=","):
    """text split at sep outside brackets (strings are blanked already)."""
    parts, cur, depth = [], "", 0
    for ch in text:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch == sep and depth == 0:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    parts.append(cur)
    return parts


def _untyped_items(items, params=False):
    """The names in a declaration list that carry no As."""
    out = []
    for it in items:
        it = it.strip()
        if params:
            it = re.sub(r"^(?:(?:Optional|ByVal|ByRef|ParamArray)\s+)+", "", it, flags=re.I)
        m = re.match(r"(\w+[%&$!#@^]?)\s*(\([^)]*\))?", it)
        if not m or not m.group(1):
            continue
        rest = it[m.end():]
        if re.match(r"\s*As\s", rest + " ", re.I) or TYPE_CHAR.search(m.group(1)):
            continue
        out.append(m.group(1))
    return out


def untyped_declarations(lines, path):
    """Declarations with no As: each is a Variant silently (a warning)."""
    parts = os.path.normpath(os.path.abspath(path)).lower().split(os.sep)
    if "deprecated" in parts:
        return []
    warnings, logical, buf, start = [], [], "", None
    for i, line in enumerate(lines, start=1):
        if start is None:
            start = i
        code = code_part(line).rstrip()
        if code.endswith(" _"):
            buf += code[:-2] + " "
            continue
        logical.append((start, buf + code))
        buf, start = "", None
    in_block = False
    for i, code in logical:
        for stmt in DATE_LITERAL.sub("#0#", code).split(":"):
            st = stmt.strip()
            if not st or st.startswith("#") or st.lower().startswith("attribute "):
                continue
            if in_block:
                if BLOCK_CLOSE.match(st):
                    in_block = False
                continue
            if BLOCK_OPEN.match(st):
                in_block = True
                continue
            names, what = [], None
            sig = SIG_HEAD.match(st)
            if sig:
                kind = (sig.group(2) or sig.group(3) or sig.group(4)).lower()
                rest = st[sig.end():]
                j = rest.find("(")
                inner, after = "", rest
                if j >= 0 and not re.sub(r'Lib\s+""(\s+Alias\s+"")?', "", rest[:j], flags=re.I).strip():
                    depth = 0
                    for k in range(j, len(rest)):
                        if rest[k] == "(":
                            depth += 1
                        elif rest[k] == ")":
                            depth -= 1
                            if depth == 0:
                                inner, after = rest[j + 1:k], rest[k + 1:]
                                break
                names = _untyped_items(_top_split(inner), params=True)
                if kind in ("function", "property get") and not re.match(r"\s*As\s", after + " ", re.I) \
                        and not TYPE_CHAR.search(sig.group(5)):
                    names.append(sig.group(5) + "'s return")
                what = "%s %s" % (" ".join(kind.split()).title(), sig.group(5))
            else:
                m = DECL_HEAD.match(st)
                if not m:
                    continue
                rest = st[m.end():]
                if NOT_DECL.match(rest):
                    continue
                rest = CONST_AFTER_SCOPE.sub("", rest)
                names = _untyped_items(_top_split(rest))
            if names:
                warnings.append(
                    "line %d declares %s with no As%s - each is a Variant by default; "
                    "write As Variant if that is meant"
                    % (i, ", ".join(names), " (%s)" % what if what else ""))
    return warnings


PROC_CLOSE = re.compile(r"^End\s+(?:Sub|Function|Property)\b", re.I)


def _declared_names(items, params=False):
    """The names in a declaration list (Dim a As X, b / ByVal c As Y = 1)."""
    out = []
    for it in items:
        it = it.strip()
        if params:
            it = re.sub(r"^(?:(?:Optional|ByVal|ByRef|ParamArray)\s+)+", "", it, flags=re.I)
        m = re.match(r"(\w+)[%&$!#@^]?", it)
        if m:
            out.append(m.group(1))
    return out


def duplicate_declarations(lines):
    """Two declarations of one name in one scope, letter case aside (1.9).

    VBA ignores case, so "Dim cC As Long" and "Dim CC As String" in one
    procedure are one name declared twice: "Duplicate declaration in current
    scope", a compile error that the import, a reopen and a run that never
    reaches the procedure all miss - only Debug > Compile finds it (measured
    in Excel 26-10-25).
    Checked: in a procedure, its parameters, its Dim / Static / Const and,
    for a Function or Property Get, its own name; at module level, the
    module's variables, constants, Declares, Types, Enums, Events and
    procedures (Property Get / Let / Set of one name count once). A local
    with a module-level name is legal (it shadows) and is not reported.
    """
    problems, logical, buf, start = [], [], "", None
    for i, line in enumerate(lines, start=1):
        if start is None:
            start = i
        code = code_part(line).rstrip()
        if code.endswith(" _"):
            buf += code[:-2] + " "
            continue
        logical.append((start, buf + code))
        buf, start = "", None

    module, local, proc, proc_where = {}, {}, None, ""
    props = set()
    in_block = False
    # #If branches: a name declared once per branch (#If VBA7 ... #Else ...) is
    # declared once. Each declaration carries its branch path, each #If known
    # by its condition, so two "#If Mac Then" blocks agree (a Windows Declare
    # Sleep in one, a Mac Sub Sleep shim in the other); two declarations
    # clash only when they agree on every condition both sit under.
    cond = []

    def compatible(a, b):
        da, db = dict(a), dict(b)
        return all(da[k] == db[k] for k in da if k in db)

    def add(scope, name, i, where):
        key, here = name.lower(), tuple(tuple(c) for c in cond)
        for first_i, first, path in scope.get(key, []):
            if compatible(path, here):
                same = "the same name" if first == name else "%s, the same name to VBA (it ignores case)" % first
                problems.append(
                    "line %d declares %s again in %s: line %d already declares %s - a "
                    "compile error (Duplicate declaration / Ambiguous name) that only "
                    "Debug > Compile shows" % (i, name, where, first_i, same))
                return
        scope.setdefault(key, []).append((i, name, here))

    for i, code in logical:
        directive = code.strip().lower()
        if re.match(r"#if\b", directive):
            test = re.sub(r"\s+", " ", re.sub(r"\s*then\s*$", "", directive[3:])).strip()
            cond.append([test, 0])
            continue
        if re.match(r"#(?:elseif|else)\b", directive) and cond:
            cond[-1][1] += 1
            continue
        if re.match(r"#end\s*if\b", directive) and cond:
            cond.pop()
            continue
        for stmt in DATE_LITERAL.sub("#0#", code).split(":"):
            st = stmt.strip()
            if not st or st.startswith("#") or st.lower().startswith("attribute "):
                continue
            if in_block:
                if BLOCK_CLOSE.match(st):
                    in_block = False
                continue
            if PROC_CLOSE.match(st):
                proc, local = None, {}
                continue
            blk = BLOCK_OPEN.match(st)
            if blk and proc is None:
                in_block = True
                add(module, re.match(r"(?:(?:Public|Private)\s+)?(?:Type|Enum)\s+(\w+)", st, re.I).group(1),
                    i, "the module")
                continue
            sig = SIG_HEAD.match(st)
            if sig:
                kind = (sig.group(2) or sig.group(3) or sig.group(4)).lower()
                name = re.sub(r"[%&$!#@^]$", "", sig.group(5))
                if sig.group(1) or sig.group(3):        # Declare / Event: module level only
                    add(module, name, i, "the module")
                    continue
                if kind.startswith("property"):
                    if name.lower() not in props:
                        props.add(name.lower())
                        add(module, name, i, "the module")
                else:
                    add(module, name, i, "the module")
                proc, local = name, {}
                rest = st[sig.end():]
                j = rest.find("(")
                inner = ""
                if j >= 0 and not rest[:j].strip():
                    depth = 0
                    for k in range(j, len(rest)):
                        if rest[k] == "(":
                            depth += 1
                        elif rest[k] == ")":
                            depth -= 1
                            if depth == 0:
                                inner = rest[j + 1:k]
                                break
                proc_where = "%s %s" % (" ".join(kind.split()).title(), name)
                if kind in ("function", "property get"):
                    add(local, name, i, proc_where)
                for p in _declared_names(_top_split(inner), params=True):
                    add(local, p, i, proc_where)
                continue
            m = DECL_HEAD.match(st)
            if not m:
                continue
            rest = st[m.end():]
            if NOT_DECL.match(rest):
                continue
            rest = CONST_AFTER_SCOPE.sub("", rest)
            for n in _declared_names(_top_split(rest)):
                if proc is None:
                    add(module, n, i, "the module")
                else:
                    add(local, n, i, proc_where)
    return problems


# Words the VBA editor refuses as the name of a procedure, variable, constant
# or parameter (1.11). Measured in Word 26-12-25 with 129 words in seven kinds
# of declaration, in a module and in a class: these were refused in all of
# them. Not here because they were accepted, compiled and ran, also after a
# reopen: Name, Error, Time, Left, Right, Line, Width, Reset, Kill, Item, Load,
# Text and others.
RESERVED = frozenset("""
    write print open close input get put erase lock unlock seek set let lset
    rset call stop end type option date string rem loop next resume return
    goto gosub on exit do for each if then else select case while wend until
    with to in is like mod and or not xor new nothing null empty true false me
    redim const dim static public private friend declare function sub event
    raiseevent implements withevents enum as byval byref optional paramarray
    addressof typeof boolean byte integer long single double currency variant
    any shared len debug abs int array tab spc attribute
""".split())


def reserved_names(lines):
    """A procedure, variable, constant or parameter named after a reserved
    word (1.11): a syntax error the import does not report.

    Not checked: the names of Types, Enums and their members, Declares and
    Events, which were not measured, and a Private or Public variable named
    Type, Enum, Event, Property or Declare, which reads as the start of that
    statement.
    """
    problems, buf, start, in_block = [], "", None, False
    for i, line in enumerate(lines, start=1):
        if start is None:
            start = i
        code = code_part(line).rstrip()
        if code.endswith(" _"):
            buf += code[:-2] + " "
            continue
        here, code = start, buf + code
        buf, start = "", None
        for stmt in DATE_LITERAL.sub("#0#", code).split(":"):
            st = stmt.strip()
            if in_block:
                if BLOCK_CLOSE.match(st):
                    in_block = False
                continue
            if BLOCK_OPEN.match(st):
                in_block = True
                continue
            sig = SIG_HEAD.match(st)
            if sig:
                if not sig.group(4):                    # Declare / Event
                    continue
                names = [re.sub(r"[%&$!#@^]$", "", sig.group(5))]
                rest = st[sig.end():]
                depth, inner = 0, ""
                for ch in rest:
                    depth -= ch == ")"
                    if depth > 0:
                        inner += ch
                    depth += ch == "("
                    if depth == 0 and inner:
                        break
                names += _declared_names(_top_split(inner), params=True)
            else:
                m = DECL_HEAD.match(st)
                if not m:
                    continue
                rest = st[m.end():]
                if NOT_DECL.match(rest) and not st.lower().startswith(("dim ", "const ")):
                    continue
                names = _declared_names(_top_split(CONST_AFTER_SCOPE.sub("", rest)))
            for n in names:
                if n.lower() in RESERVED:
                    problems.append(
                        "line %d declares %s, a VBA reserved word - a syntax error "
                        "the import does not report, and then nothing in the module "
                        "runs (\"Can't run the specified macro\"); choose another name"
                        % (here, n))
    return problems


LOOP_OPEN = re.compile(r"^(?:Do|While)\b", re.I)
LOOP_CLOSE = re.compile(r"^(?:Loop|Wend)\b", re.I)
DOEVENTS = re.compile(r"\bDoEvents\b", re.I)
# A pause by its name: Sleep, web_Sleep, Pause, PauseWait, Application.Wait,
# WaitForSingleObject, MsgWaitForMultipleObjects.
PAUSES = re.compile(r"\b\w*Sleep\b|\bPause\w*|\bApplication\.Wait\b"
                    r"|\b\w*WaitFor(?:Single|Multiple)Objects?\w*", re.I)


def busy_waits(lines, path):
    """A Do or While loop that calls DoEvents with no pause (a warning, 1.10).

    DoEvents returns at once when there is nothing to do, so such a loop keeps
    a CPU core busy until it ends. A pause anywhere in the loop, or in a loop
    inside it, counts. Only the loop that holds the DoEvents itself is
    reported, on the line it opens. For loops and GoTo loops are not checked.
    """
    parts = os.path.normpath(os.path.abspath(path)).lower().split(os.sep)
    if "deprecated" in parts:
        return []
    warnings, buf, start, loops = [], "", None, []
    for i, line in enumerate(lines, start=1):
        if start is None:
            start = i
        code = code_part(line).rstrip()
        if code.endswith(" _"):
            buf += code[:-2] + " "
            continue
        here, code = start, buf + code
        buf, start = "", None
        for stmt in DATE_LITERAL.sub("#0#", code).split(":"):
            st = stmt.strip()
            if PROC_CLOSE.match(st):
                loops = []
                continue
            if LOOP_OPEN.match(st):
                loops.append([here, False, False])      # line, DoEvents, pause
            if loops:
                if DOEVENTS.search(st):
                    loops[-1][1] = True
                if PAUSES.search(st):
                    loops[-1][2] = True
            if LOOP_CLOSE.match(st) and loops:
                opened, events, pause = loops.pop()
                if events and not pause:
                    warnings.append(
                        "line %d opens a loop that calls DoEvents and never pauses - "
                        "it keeps a CPU core busy while it waits; add Sleep 1 (or "
                        "Sleep 100 for a long wait) beside the DoEvents" % opened)
                if pause and loops:
                    loops[-1][2] = True
    return warnings


# 32-bit user32 exports none of these four (1.13). GetWindowLongPtr and
# SetWindowLongPtr are macros for GetWindowLong and SetWindowLong there.
ONLY_64BIT = re.compile(r"^[GS]etWindowLongPtr[AW]$", re.I)
USER32_DECLARE = re.compile(
    r'^\s*(?:(?:Public|Private)\s+)?Declare\s+(?:PtrSafe\s+)?(?:Sub|Function)\s+(\w+)'
    r'\s+Lib\s+"user32(?:\.dll)?"(?:\s+Alias\s+"([^"]*)")?', re.I)
X64_ONLY = re.compile(r"^\s*'\s*Platforms:.*\bx64 only\b", re.I)
CODE_WITH_STRINGS = re.compile(r"""(?:[^"']|"[^"]*")*""")
IS_WIN64 = re.compile(r"^win64(?:\s*=\s*(?:true|1))?$")
NOT_WIN64 = re.compile(r"^(?:not\s+win64|win64\s*=\s*(?:false|0))$")


def missing_in_32bit(lines):
    """A Declare of Get/SetWindowLongPtrA/W that 32-bit Office can reach (1.13).

    32-bit user32 has no such functions, so the call fails there, while the
    Declare itself looks ready for 32-bit. A branch is 64-bit only when its
    condition is Win64, or Win64 And something, or when it follows an
    "#If Not Win64". Any other condition is taken as reachable, Win64 Or
    something included. A module whose Platforms: line says "x64 only" is
    skipped.
    """
    if any(X64_ONLY.match(line) for line in lines):
        return []
    problems, buf, start = [], "", None
    stack = []              # per open #If: [this branch is 64-bit only, a "not Win64" branch went before]

    def read(cond):
        terms = [t.strip().strip("()").strip() for t in re.split(r"\band\b", cond)]
        return [any(IS_WIN64.match(t) for t in terms), bool(NOT_WIN64.match(cond.strip("() ")))]

    for i, line in enumerate(lines, start=1):
        if start is None:
            start = i
        code = CODE_WITH_STRINGS.match(line).group(0).rstrip()
        if code.endswith(" _"):
            buf += code[:-2] + " "
            continue
        here, code = start, buf + code
        buf, start = "", None
        directive = re.match(r"^\s*#\s*(if|elseif|else|end\s*if)\b(.*)$", code, re.I)
        if directive:
            word = re.sub(r"\s+", "", directive.group(1).lower())
            cond = re.sub(r"\bthen\s*$", "", directive.group(2).strip().lower()).strip()
            if word == "if":
                stack.append(read(cond))
            elif word == "endif":
                if stack:
                    stack.pop()
            elif stack:
                after_not = stack[-1][1]
                only, is_not = read(cond) if word == "elseif" else (False, False)
                stack[-1] = [only or after_not, is_not or after_not]
            continue
        m = USER32_DECLARE.match(code)
        if not m:
            continue
        entry = m.group(2) or m.group(1)
        if ONLY_64BIT.match(entry) and not any(s[0] for s in stack):
            problems.append(
                "line %d declares %s, which 32-bit Windows does not have - put it "
                "under #If Win64 and use %s in the #Else, or say \"x64 only\" on the "
                "Platforms: line" % (here, entry, re.sub("ptr", "", entry, flags=re.I)))
    return problems


def has_frx(path):
    """True when the form's .frx sits beside it, so it will be imported whole."""
    return os.path.exists(os.path.splitext(path)[0] + ".frx")


def check(path):
    problems, warnings = [], []
    raw = io.open(path, "rb").read()
    name = os.path.basename(path)

    if raw.startswith(b"\xef\xbb\xbf"):
        problems.append("has a UTF-8 BOM; save the file without one")

    bare_lf = break_lines(raw, BARE_LF)
    if bare_lf:
        problems.append(
            "line endings are not all CRLF: bare LF ending %s. "
            "Import will treat a .cls header as code and the project will "
            "fail to load on reopen" % line_list(bare_lf))
    bare_cr = break_lines(raw, BARE_CR)
    if bare_cr:
        problems.append(
            "bare CR (no LF after it) on %s - Import takes it as a line break "
            "the file does not show, and inside a string or a comment it is a "
            "compile error; usually an unescaped \\r written by a script"
            % line_list(bare_cr))

    text = raw.decode("latin-1")
    lines = text.replace("\r\n", "\n").split("\n")

    # --- attribute header -------------------------------------------------
    # Anywhere above the first procedure, not inside a fixed window: a form's
    # designer block is as long as the form has properties, and an eleven-line
    # one already pushed the name to line 13 and failed every run.
    named = None
    for i, l in enumerate(lines):
        if l.startswith('Attribute VB_Name = "'):
            named = l
            break
        if PROC.match(l):
            break
    if named is None:
        problems.append("no Attribute VB_Name line above the first procedure")
    else:
        mod = named.split('"')[1]
        if len(mod) > MAX_NAME_CHARS:
            problems.append("module name %r is %d characters, over the %d-character "
                            "house limit (VBA allows 31) - choose a shorter name"
                            % (mod, len(mod), MAX_NAME_CHARS))

    if path.lower().endswith(".cls"):
        head = [l.strip() for l in lines[:5]]
        for want in CLASS_HEADER:
            if want not in head:
                problems.append("class header line %r missing from the first 5 "
                                "lines" % want)

    # --- per-line length --------------------------------------------------
    for i, l in enumerate(lines, start=1):
        if len(l) > MAX_LINE_CHARS:
            problems.append("line %d is %d characters, over the %d limit"
                            % (i, len(l), MAX_LINE_CHARS))

    # --- continuations per statement -------------------------------------
    run_start, run = None, 0
    for i, l in enumerate(lines, start=1):
        stripped = l.rstrip()
        if stripped.endswith(" _"):
            if run == 0:
                run_start = i
            run += 1
        else:
            if run > MAX_CONTINUATIONS:
                problems.append(
                    "statement starting at line %d uses %d line-continuations, "
                    "over the %d limit - Import will throw 0x800A9D00 and add "
                    "nothing" % (run_start, run, MAX_CONTINUATIONS))
            run = 0
    if run > MAX_CONTINUATIONS:
        problems.append("statement starting at line %d uses %d line-continuations, "
                        "over the %d limit" % (run_start, run, MAX_CONTINUATIONS))

    # --- declarations below the first procedure ---------------------------
    problems += late_declarations(lines)

    # --- attributes that a CodeModule write would take as code ------------
    # A form with its .frx beside it travels by Remove + Import, which reads
    # the Attribute lines back as attributes, so they are only a problem for
    # a form that has to go in through CodeModule.
    if ((path.lower().endswith(CODEMODULE_IMPORT) and not has_frx(path))
            or name.lower() in CODEMODULE_NAMES):
        problems += stray_attributes(lines)

    # --- logging switches -------------------------------------------------
    p, w = logging_switches(lines, path)
    problems += p
    warnings += w

    # --- declarations with no As (1.5) ------------------------------------
    warnings += untyped_declarations(lines, path)

    # --- one name declared twice in a scope, case aside (1.9) -------------
    problems += duplicate_declarations(lines)

    # --- a name that is a reserved word (1.11) ----------------------------
    problems += reserved_names(lines)

    # --- a function that 32-bit Windows lacks (1.13) ----------------------
    problems += missing_in_32bit(lines)

    # --- a DoEvents loop with no pause (1.10) -----------------------------
    warnings += busy_waits(lines, path)

    # --- TAB inside a string literal (1.6) --------------------------------
    warnings += tabs_in_strings(lines)

    return name, problems, warnings


def collect(targets):
    files = []
    for t in targets:
        if os.path.isdir(t):
            for f in sorted(os.listdir(t)):
                if f.lower().endswith((".bas", ".cls", ".frm")):
                    files.append(os.path.join(t, f))
        else:
            files.append(t)
    return files


def main(argv):
    files = collect(argv[1:] or ["."])
    if not files:
        print("nothing to check")
        return 0
    bad = warned = 0
    for path in files:
        if not os.path.isfile(path):
            # A typo in the path is a failed check, not a crash
            bad += 1
            print("FAIL  %s" % path)
            print("        - not found, or not a file")
            continue
        name, problems, warnings = check(path)
        if problems:
            bad += 1
            print("FAIL  %s" % name)
        elif warnings:
            print("warn  %s" % name)
        else:
            print("ok    %s" % name)
        for p in problems:
            print("        - %s" % p)
        for w in warnings:
            print("        ! %s" % w)
        if warnings:
            warned += 1
    print("\n%d file(s) checked, %d with problems, %d with warnings"
          % (len(files), bad, warned))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
