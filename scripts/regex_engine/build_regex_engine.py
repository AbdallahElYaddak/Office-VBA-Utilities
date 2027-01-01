"""Build Modules/Tools_RegexEngine.bas from the src/ folder of vba-regex.

vba-regex (https://github.com/sihlfall/vba-regex, MIT) is a regular
expression engine written in VBA, in 18 modules. This script merges them
into one library module:

  - every engine declaration and procedure becomes Private;
  - the module qualifiers between engine modules (ArrayBuffer.X,
    RegexLexer.Ty...) are removed, and the three types named Ty and the
    duplicate StartLengthPair are renamed or dropped, as upstream's own
    aio/make_aio.ps1 does;
  - StaticRegex's Test, Match and Replace become TestRegex, MatchRegex and
    MatchReplace (a Public Replace would take over VBA's own Replace in
    the whole project; MatchReplace is upstream's name from its PR #23),
    and the rest of its API is made Public again; the build fails when
    any API item does not come out Public;
  - ENGINE_PATCHES change the engine where VBScript's results need it
    (today: for a star or plus over a body that can match empty, MatchNext
    finds the match with the DFA and takes its captures with the backtracking
    matcher, which keeps VBScript's);
  - the case tables of RegexUnicodeSupport are rebuilt from
    vbscript_casefold.txt, VBScript's measured case classes, so IgnoreCase
    folds as VBScript does (I and dotted I alike, sigma and final sigma not);
  - every engine procedure without a comment block gets a short generated
    one (name, parameters, return type, "see vba-regex"), so vbu.py reads
    the module as documented;
  - the house header (head.bas) goes first and the string-level API
    (api.bas) is added: its declarations after the engine's, its
    procedures after the engine's.

It then checks the result: no two module-level names alike (VBA ignores
case), no module qualifier left, CRLF line endings, ASCII only. It writes
the module only when every check passes (to <out>.tmp first).

Usage:
  python build_regex_engine.py --src <vba-regex>/src --commit <hash> [--out <file>]

--src     the vba-regex src folder (18 .bas files)
--commit  the vba-regex commit the folder holds; written into the header
--out     the module to write (default: Modules/Tools_RegexEngine.bas of
          this repo)
"""
import argparse
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(os.path.dirname(HERE))
MODULE_NAME = "Tools_RegexEngine"

# Upstream's files, in the order aio/make_aio.ps1 merges them.
ENGINE_FILES = [
    "StaticStringBuilder.bas", "ArrayBuffer.bas", "RegexNumericConstants.bas",
    "RegexErrors.bas", "RegexBytecode.bas", "RegexAst.bas", "RegexUnicodeSupport.bas",
    "RegexRanges.bas", "RegexIdentifierSupport.bas", "RegexLexer.bas", "RegexCompiler.bas",
    "RegexMatcherCommon.bas", "RegexDfsMatcher.bas", "RegexNfaThreadPool.bas",
    "RegexNfaMatcher.bas", "RegexDfaMatcher.bas", "RegexReplace.bas", "StaticRegex.bas",
]
ENGINE_MODULES = [f[:-4] for f in ENGINE_FILES]

# A type named Ty in these modules gets the name on the right.
TY_RENAMES = {"StaticStringBuilder": "StaticStringBuilder", "ArrayBuffer": "ArrayBuffer",
              "RegexLexer": "LexerContext"}
# StaticRegex procedures renamed, and the API made Public again.
# Replace -> MatchReplace is upstream's own name from sihlfall/vba-regex#23 (issue #6),
# so a source with or without that PR builds the same module.
API_RENAMES = {"Test": "TestRegex", "Match": "MatchRegex", "Replace": "MatchReplace"}
API_PUBLIC = [
    "Type RegexTy", "Type MatcherStateTy", "Type FormatTy",
    "Function TryInitializeRegex", "Sub InitializeRegex", "Function TestRegex",
    "Function MatchRegex", "Sub InitializeFormat", "Function FormatMatch",
    "Function GetCapture", "Function GetCaptureByName", "Function MatchNext",
    "Function MatchReplace", "Function SplitByRegex", "Function MatchThenJoin",
    "Sub MatchThenList", "Sub InitializeMatcherState", "Sub ResetMatcherState",
]

# Changes to the engine itself, each inserted after (or before) an anchor of
# consecutive lines that must occur exactly once in that module (the build fails
# otherwise, so an upstream change to the anchor is noticed, not silently
# skipped). Anchors are upstream's text, module qualifiers included.
#   (module, anchor lines, lines to insert, why, "after" | "before")
#
# Captures of a repeated group that can match empty: VBScript accepts one last
# empty iteration and keeps its captures ((a*)* on "aa" captures ""), as the
# backtracking (DFS) matcher does; the NFA and DFA follow RE2 and keep "aa".
# The compiler marks such a pattern (a star or plus over a nullable body) with
# a property bit; MatchNext still finds the match with the DFA (linear, so a
# text with no match is answered at once) and then takes its captures with DFS
# from the start the DFA found, instead of with the NFA.
CAPTURES_BY_DFS = "8"  # bytecode property bit; upstream uses 1, 2 and 4
ENGINE_PATCHES = [
    ("RegexAst", ["Option Explicit"], [
        "' Tools_RegexEngine: set by PrepareStackAndBytecodeBuffer when a star or plus",
        "' repeats a body that can match empty; MatchNext then takes captures with DFS.",
        "Private Const BYTECODE_PROPERTY_CAPTURES_BY_DFS As Long = " + CAPTURES_BY_DFS,
        "Private NullableLoopSeen As Boolean",
    ], "captures by DFS: declarations", "after"),
    ("RegexAst", ["    requiresDfsMatching = False"], [
        "    NullableLoopSeen = False ' Tools_RegexEngine",
    ], "captures by DFS: reset", "after"),
    ("RegexAst", [
        "    Case AST_CAPTURE, AST_NAMED, AST_ACTUAL, AST_MODIFIER_SCOPE, AST_PLUS_GREEDY, AST_PLUS_HUMBLE, AST_REPEAT_EXACTLY",
        "        nodePlan(curNode) = nodePlan(curNode) Or (nodePlan(ast.Buffer(curNode + 1)) And NODE_NULLABLE)",
        "    End Select",
    ], [
        "    ' Tools_RegexEngine: a star or plus over a body that can match empty",
        "    Select Case ast.Buffer(curNode)",
        "    Case AST_STAR_GREEDY, AST_STAR_HUMBLE, AST_PLUS_GREEDY, AST_PLUS_HUMBLE",
        "        If nodePlan(ast.Buffer(curNode + 1)) And NODE_NULLABLE Then NullableLoopSeen = True",
        "    End Select",
    ], "captures by DFS: detect", "after"),
    ("RegexAst", [
        "    bytecode(RegexBytecode.BYTECODE_IDX_PROPERTIES) = _",
        "        RegexBytecode.BYTECODE_PROPERTY_CASE_INSENSITIVE And caseInsensitive",
    ], [
        "    If NullableLoopSeen Then bytecode(RegexBytecode.BYTECODE_IDX_PROPERTIES) = _",
        "        bytecode(RegexBytecode.BYTECODE_IDX_PROPERTIES) Or BYTECODE_PROPERTY_CAPTURES_BY_DFS ' Tools_RegexEngine",
    ], "captures by DFS: mark", "after"),
    ("StaticRegex", [
        "        ElseIf dfaIsPreliminary Then",
        "            r = ExtractCapturesAt(matcherState, regex, haystack, slp, matcherState.multiline, matcherState.dotAll)",
    ], [
        "        ElseIf (regex.bytecode(RegexBytecode.BYTECODE_IDX_PROPERTIES) And BYTECODE_PROPERTY_CAPTURES_BY_DFS) <> 0 Then",
        "            ' Tools_RegexEngine: VBScript's captures for a repeated group that can match",
        "            ' empty come from DFS, run from the leftmost start the DFA found.",
        "            r = RegexDfsMatcher.DfsMatchFrom( _",
        "                matcherState.context, matcherState.captures, regex.bytecode, haystack, _",
        "                slp.start - 1, stepsLimit:=regex.stepsLimit, _",
        "                multiline:=matcherState.multiline, dotAll:=matcherState.dotAll, raiseOnLimit:=raiseOnLimit _",
        "            )",
        "            If r = -1 Or matcherState.captures.entireMatch.start <> slp.start Then",
        "                ClearCaptures matcherState.captures",
        "                matcherState.current = -1",
        "                Err.Raise RegexErrors.REGEX_ERR_INTERNAL_LOGIC_ERR, \"StaticRegex\", \"DFA and DFS match starts disagree.\"",
        "            End If",
    ], "captures by DFS: use", "before"),
]


CASEFOLD_FILE = os.path.join(HERE, "vbscript_casefold.txt")


def casefold_tables():
    """VBScript's case classes (vbscript_casefold.txt) as the engine's two tables:
    the lookup table holds, per code unit, the delta to its class's lowest code
    unit (the canonical form); the runs table lists every code unit where that
    delta changes, so RegexpGenerateRanges maps each run onto one contiguous
    canonical range (exact, unlike upstream's coarser hand-tuned runs).
    Returns (lookup Sub lines, runs Sub lines, number of runs)."""
    delta = [0] * 65536
    for line in open(CASEFOLD_FILE):
        if line.startswith("#") or not line.strip():
            continue
        members = [int(x, 16) for x in line.split()]
        low = min(members)
        for c in members:
            if delta[c]:
                fail("vbscript_casefold.txt: %04X is in two classes" % c)
            delta[c] = low - c
    pts = [c for c in range(65536) if delta[c]]
    body = []
    j = 0
    while j < len(pts):
        best = None
        for step in (1, 2):
            k = j
            while k + 1 < len(pts) and pts[k + 1] - pts[k] == step and delta[pts[k + 1]] == delta[pts[j]]:
                k += 1
            if k - j + 1 >= 3 and (best is None or k - j + 1 > best[1]):
                best = (step, k - j + 1)
        if best:
            step, n = best
            body.append("    For i = b + %d To b + %d%s: t(i) = %d: Next i"
                        % (pts[j], pts[j + n - 1], " Step 2" if step == 2 else "", delta[pts[j]]))
            j += n
        else:
            body.append("    t(b + %d) = %d" % (pts[j], delta[pts[j]]))
            j += 1
    lookup = [
        "Private Sub InitializeUnicodeCanonLookupTable(ByRef t() As Long)",
        "    ' Tools_RegexEngine: VBScript.RegExp's case classes, measured (vbscript_casefold.txt",
        "    ' beside build_regex_engine.py); each code unit maps to its class's lowest one.",
        "    Const b As Long = UNICODE_CANON_LOOKUP_TABLE_START",
        "",
        "    Dim i As Long",
        "",
    ] + body + ["End Sub"]
    runs = [c for c in range(65536) if delta[c] != (delta[c - 1] if c else 0)]
    runs_sub = [
        "Private Sub InitializeUnicodeCanonRunsTable(ByRef t() As Long)",
        "    ' Tools_RegexEngine: every code unit where the lookup table's delta changes.",
        "    Const b As Long = UNICODE_CANON_RUNS_TABLE_START",
    ] + ["    t(b + %d) = %d" % (k, r) for k, r in enumerate(runs)] + ["End Sub"]
    return lookup, runs_sub, len(runs)


def replace_sub(lines, header, new):
    """Replaces the Sub starting with the line `header` (through its End Sub)."""
    hits = [i for i, l in enumerate(lines) if l.rstrip() == header]
    if len(hits) != 1:
        fail("'%s' found %d times, expected 1" % (header, len(hits)))
    end = next((j for j in range(hits[0], len(lines)) if lines[j].rstrip() == "End Sub"), None)
    if end is None:
        fail("no End Sub after '%s'" % header)
    return lines[:hits[0]] + new + lines[end + 1:]


def apply_casefold(mod, lines):
    if mod != "RegexUnicodeSupport":
        return lines
    lookup, runs, n = casefold_tables()
    lines = replace_sub(lines, "Private Sub InitializeUnicodeCanonLookupTable(ByRef t() As Long)", lookup)
    lines = replace_sub(lines, "Private Sub InitializeUnicodeCanonRunsTable(ByRef t() As Long)", runs)
    hits = [i for i, l in enumerate(lines) if re.match(r"^\s*UNICODE_CANON_RUNS_TABLE_LENGTH = \d+\s*$", l)]
    if len(hits) != 1:
        fail("UNICODE_CANON_RUNS_TABLE_LENGTH found %d times, expected 1" % len(hits))
    lines[hits[0]] = "    UNICODE_CANON_RUNS_TABLE_LENGTH = %d ' Tools_RegexEngine: VBScript's case runs" % n
    return lines


def apply_patches(mod, lines):
    for pmod, anchor, insert, why, where in ENGINE_PATCHES:
        if pmod != mod:
            continue
        hits = [i for i in range(len(lines) - len(anchor) + 1)
                if [l.rstrip() for l in lines[i:i + len(anchor)]] == anchor]
        if len(hits) != 1:
            fail("patch for %s (%s): anchor found %d times, expected 1" % (mod, why, len(hits)))
        at = hits[0] + (len(anchor) if where == "after" else 0)
        lines = lines[:at] + insert + lines[at:]
    return lines


def proc_header(lines, i):
    """The procedure header starting at lines[i], joined across ' _'
    continuations: (header text, kind, name, parameter names, return type)."""
    text = lines[i].rstrip()
    j = i
    while text.endswith(" _") and j + 1 < len(lines):
        j += 1
        text = text[:-2] + " " + lines[j].strip()
    m = re.match(r"^(?:Public |Private |Friend )?(?:Static )?(Sub|Function|Property (?:Get|Let|Set)) (\w+)", text)
    kind, name = m.group(1), m.group(2)
    start = text.index("(", m.end())
    depth, k = 0, start
    for k in range(start, len(text)):
        depth += {"(": 1, ")": -1}.get(text[k], 0)
        if depth == 0:
            break
    inner, after = text[start + 1:k], text[k + 1:]
    params, depth, cur = [], 0, ""
    for c in inner + ",":
        if c == "," and depth == 0:
            if cur.strip():
                words = [w for w in cur.split() if w not in ("Optional", "ByVal", "ByRef", "ParamArray")]
                params.append(re.sub(r"\(\)$", "", words[0]))
            cur = ""
            continue
        depth += {"(": 1, ")": -1}.get(c, 0)
        cur += c
    r = re.search(r"\bAs\s+([\w.]+(?:\(\))?)", after)
    return text, kind, name, params, (r.group(1) if r else "Variant")


def document_engine(lines):
    """Writes a short house comment block above every engine procedure that has
    none, so vbu.py's scan reads the module as documented: the procedure is
    upstream's (vba-regex), described there, not here."""
    out = []
    for i, l in enumerate(lines):
        if PROC_START.match(l):
            j = len(out)
            while j > 0 and out[j - 1].lstrip().startswith("'"):
                j -= 1
            if not any(re.match(r"^'\s*Purpose\s*:", x) for x in out[j:]):
                _, kind, name, params, ret = proc_header(lines, i)
                block = ["'-------------------------------------------------------",
                         "' %s: %s" % (kind, name),
                         "' Purpose:  vba-regex engine code, as upstream wrote it (see its source)"]
                if params:
                    block += ["'", "' Parameters:"] + ["'   %s - see vba-regex" % p for p in params]
                if kind in ("Function", "Property Get"):
                    block += ["'", "' Returns:", "'   %s - see vba-regex" % ret]
                usage = "'   The engine's own API: see vba-regex's README" if l.startswith("Public ") \
                    else "'   Private: engine internal"
                block += ["'", "' Usage:", usage,
                          "'-------------------------------------------------------"]
                out[j:j] = block
        out.append(l)
    return out


PROC_START = re.compile(r"^(Public |Private |Friend )?(Static )?(Sub|Function|Property (Get|Let|Set)) ", re.I)
DECL_NAME = re.compile(
    r"^(?:Public |Private |Global |Friend )?(?:Static )?"
    r"(?:(?:Sub|Function|Property (?:Get|Let|Set)|Type|Enum) (\w+)"
    r"|(?:Const) (\w+)"
    r"|Declare (?:PtrSafe )?(?:Sub|Function) (\w+))", re.I)


def fail(msg):
    sys.exit("build_regex_engine: " + msg)


def read_lines(path):
    data = open(path, "rb").read()
    if data.startswith(b"\xef\xbb\xbf"):
        fail("%s starts with a BOM" % path)
    try:
        text = data.decode("ascii")
    except UnicodeDecodeError as e:
        fail("%s is not ASCII (%s)" % (path, e))
    return text.replace("\r\n", "\n").split("\n")


def code_part(line):
    """The line without its string literals and comment: for token edits that
    must not touch either. Returns (code_spans) as a list of (start, end)."""
    spans, i, start, in_str = [], 0, 0, False
    while i < len(line):
        c = line[i]
        if in_str:
            if c == '"':
                if i + 1 < len(line) and line[i + 1] == '"':
                    i += 2
                    continue
                in_str = False
                start = i + 1
        elif c == '"':
            spans.append((start, i))
            in_str = True
        elif c == "'" or (line[i:i + 4].lower() == "rem " and line[:i].strip() == ""):
            spans.append((start, i))
            return spans
        i += 1
    if not in_str:
        spans.append((start, len(line)))
    return spans


def sub_code(line, pattern, repl):
    """re.sub applied to the code of a line only (not strings, not comments)."""
    out, last = [], 0
    for a, b in code_part(line):
        out.append(line[last:a])
        out.append(re.sub(pattern, repl, line[a:b]))
        last = b
    out.append(line[last:])
    return "".join(out)


def split_module(lines):
    """(declarations, procedures): the lines before the first procedure, and
    the rest. Attribute and Option lines are dropped."""
    lines = [l for l in lines if not re.match(r"^(Attribute |Option )", l, re.I)]
    for i, l in enumerate(lines):
        if PROC_START.match(l):
            # the comment block directly above the first procedure is its own
            # (vbu.py reads a procedure's documentation from the lines above it)
            j = i
            while j > 0 and lines[j - 1].lstrip().startswith("'"):
                j -= 1
            return lines[:j], lines[j:]
    return lines, []


def make_private(line):
    line = re.sub(r"^(Public|Global) ", "Private ", line)
    if re.match(r"^(Static )?(Sub|Function|Property (Get|Let|Set)|Enum|Type) ", line):
        line = "Private " + line
    return line


def drop_type(lines, name):
    """Removes 'Type <name> ... End Type' from a declarations list; returns
    (lines, the removed block)."""
    for i, l in enumerate(lines):
        if re.match(r"^(Public |Private )?Type %s\s*$" % name, l):
            for j in range(i, len(lines)):
                if lines[j].strip() == "End Type":
                    return lines[:i] + lines[j + 1:], lines[i:j + 1]
    fail("Type %s not found" % name)


def module_level_names(lines):
    names = []
    in_enum = False
    in_proc = False
    for l in lines:
        s = l.strip()
        if re.match(r"^End (Sub|Function|Property)\b", s):
            in_proc = False
            continue
        if in_proc:
            continue
        if re.match(r"^End Enum\b", s):
            in_enum = False
            continue
        if in_enum:
            m = re.match(r"^(\w+)", s)
            if m and not s.startswith("'"):
                names.append(m.group(1))
            continue
        m = DECL_NAME.match(l)
        if m:
            names.append(next(g for g in m.groups() if g))
            if re.match(r"^(Public |Private )?Enum ", l, re.I):
                in_enum = True
            if PROC_START.match(l):
                in_proc = True
    return names


def build(src, commit):
    decls, procs = [], []
    start_length_pair = None
    for fname in ENGINE_FILES:
        mod = fname[:-4]
        path = os.path.join(src, fname)
        if not os.path.exists(path):
            fail("missing %s" % path)
        d, p = split_module(apply_casefold(mod, apply_patches(mod, read_lines(path))))
        if mod in TY_RENAMES:
            new = TY_RENAMES[mod]
            d = [sub_code(l, r"(?<!\.)\bTy\b", new) for l in d]
            p = [sub_code(l, r"(?<!\.)\bTy\b", new) for l in p]
        if mod == "RegexIdentifierSupport":
            _, start_length_pair = drop_type(list(d), "StartLengthPair")
        if mod == "RegexMatcherCommon":
            d, block = drop_type(d, "StartLengthPair")
            if [x.strip() for x in block[1:]] != [x.strip() for x in start_length_pair[1:]]:
                fail("the two StartLengthPair types differ; the build cannot merge them")
        if mod == "StaticRegex":
            for old, new in API_RENAMES.items():
                p = [sub_code(l, r"(?<![.\w])%s\b" % old, new) for l in p]
        decls += ["", "' ---- %s ----" % mod] + [make_private(l) for l in d]
        procs += ["", "' ---- %s ----" % mod] + [make_private(l) for l in p]

    engine = decls + ["\x00"] + procs
    out = []
    for l in engine:
        for mod, new in TY_RENAMES.items():
            l = sub_code(l, r"\b%s\.Ty\b" % mod, new)
        for old, new in API_RENAMES.items():
            l = sub_code(l, r"\bStaticRegex\.%s\b" % old, new)
        for mod in ENGINE_MODULES:
            l = sub_code(l, r"(?<![.\w])%s\.(?=\w)" % mod, "")
        for item in API_PUBLIC:
            l = re.sub(r"^Private %s\b" % item, "Public " + item, l)
        out.append(l)
    cut = out.index("\x00")
    e_decls, e_procs = out[:cut], document_engine(out[cut + 1:])

    head = read_lines(os.path.join(HERE, "head.bas"))
    api_d, api_p = split_module(read_lines(os.path.join(HERE, "api.bas")))
    head = [l.replace("__COMMIT__", commit) for l in head]
    while head and head[-1] == "":
        head.pop()

    lines = (head + [""] + api_d + ["", "' ==== vba-regex engine (commit %s) ====" % commit]
             + e_decls + ["", "' ==== string-level API ===="] + api_p
             + ["", "' ==== vba-regex engine procedures ===="] + e_procs)
    # collapse runs of blank lines
    tidy = []
    for l in lines:
        l = l.rstrip()
        if l == "" and tidy and tidy[-1] == "":
            continue
        tidy.append(l)
    return tidy


def check(lines):
    names = module_level_names(lines)
    seen = {}
    dup = []
    for n in names:
        k = n.lower()
        if k in seen:
            dup.append(n)
        seen[k] = n
    if dup:
        fail("names declared twice: " + ", ".join(sorted(set(dup))))
    for i, l in enumerate(lines, 1):
        for mod in ENGINE_MODULES:
            for a, b in code_part(l):
                if re.search(r"(?<![.\w])%s\.\w" % mod, l[a:b]):
                    fail("line %d still qualifies with %s: %s" % (i, mod, l.strip()))
        if len(l) > 1023:
            fail("line %d is longer than 1023 characters" % i)
    text = "\n".join(lines)
    for n in ("Replace", "Test", "Match"):
        if re.search(r"^Public (Function|Sub) %s\b" % n, text, re.M | re.I):
            fail("Public %s left: it would hide VBA's own" % n)
    # every API item must have come out Public: a source from another branch
    # (an upstream rename) would otherwise build a module missing part of its API
    missing = [item for item in API_PUBLIC if not re.search(r"^Public %s\b" % item, text, re.M)]
    if missing:
        fail("API not Public (wrong --src branch, or upstream renamed it?): " + ", ".join(missing))


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--src", required=True)
    ap.add_argument("--commit", required=True)
    ap.add_argument("--out", default=os.path.join(REPO, "Modules", MODULE_NAME + ".bas"))
    a = ap.parse_args()
    lines = build(a.src, a.commit)
    check(lines)
    text = "\r\n".join(lines).rstrip("\r\n") + "\r\n"
    data = text.encode("ascii")
    with open(a.out + ".tmp", "wb") as f:
        f.write(data)
    if os.path.getsize(a.out + ".tmp") != len(data):
        fail("short write")
    os.replace(a.out + ".tmp", a.out)
    print("wrote %s: %d lines, %d module-level names" % (a.out, len(lines), len(module_level_names(lines))))


if __name__ == "__main__":
    main()
