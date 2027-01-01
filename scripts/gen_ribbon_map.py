"""gen_ribbon_map.py - write a VBA module from a ribbon's customUI XML, or check it.

Version: 1.0
Author : Abdallah Ali

IRibbonUI.InvalidateControl on a group re-asks the group's own callbacks and
never the controls inside it: a control whose answer changed keeps its old one
until it is named itself (measured 26-12-02, Word 16.0.20326).
Tools_RibbonRefresh names them, from a list this script keeps in step with the XML. Two kinds:

  --kind map  (default)  a module with RibbonGroupIds(),
              RibbonGroupChildren(GroupID) - each group's descendants that
              have an id and a state callback (--getters), in document order -
              and RibbonGroupChildrenMso(GroupID), the same for built-in
              controls placed with idMso (InvalidateControlMso re-asks those).
  --kind xml             a module with RibbonXmlText(): the XML itself, one
              line per source line with its indentation removed, for
              Tools_RibbonXml to parse at run time.

Either module supplies what Tools_RibbonRefresh needs (map directly, xml
through Tools_RibbonXml).

Usage:
    python gen_ribbon_map.py --xml customUI.xml.txt --out Ribbon_Map.bas
    python gen_ribbon_map.py --xml customUI.xml.txt --out Ribbon_Map.bas --check
    python gen_ribbon_map.py --xml customUI.xml.txt --out Ribbon_Xml.bas --kind xml

--out also names the module (its file name without .bas, 24 characters at
most). Writing: when the module exists and its generated part changes, the
version goes up by 0.1 and a dated Change Log entry is added; the earlier
entries are kept. Nothing is written when the generated part is unchanged.
--check writes nothing: exit 0 when the module's generated part matches the
XML, 1 (with what differs) when it does not or the module is missing.
The module is written CRLF, cp1252, through <out>.tmp.

The master copy is VBA-Utilities scripts/; a repo's CI runs a copy.

Change Log:
  v1.0 - 26-12-08
      * Original version.
"""
import argparse
import datetime
import os
import re
import sys
import xml.etree.ElementTree as ET

VERSION = "1.0"
GETTERS_DEFAULT = "getVisible,getEnabled,getLabel,getPressed"
MARK = "' ---- generated below this line by gen_ribbon_map.py; do not edit ----"
CHUNK = 900          # most characters of id list or XML text per VBA line
LINES_PER_PART = 250  # XML lines per RibbonXmlPartN function
MAX_NAME = 24


# ----------------------------------------------------------------- reading
def local(tag):
    return tag.split("}")[-1]


def read_map(xml_text, getters):
    """[(group_id, [child ids], [child idMso])] in document order. Groups
    without an id (idMso, idQ) are left out, and so are idQ controls: a
    project invalidates only what it names by id or idMso."""
    root = ET.fromstring(xml_text)
    out = []
    for g in root.iter():
        if local(g.tag) != "group" or not g.get("id"):
            continue
        dyn = [e for e in g.iter() if e is not g and any(e.get(k) for k in getters)]
        kids = [e.get("id") for e in dyn if e.get("id")]
        mso = [e.get("idMso") for e in dyn if e.get("idMso") and not e.get("id")]
        out.append((g.get("id"), kids, mso))
    return out


# ----------------------------------------------------------------- writing VBA
def vba_literal(text):
    """A VBA expression for text: quotes doubled, TAB as vbTab, characters
    outside cp1252 as ChrW(n). (The VBE turns a TAB inside a string literal
    into spaces on import.)"""
    parts, cur = [], []

    def flush():
        if cur:
            parts.append('"' + "".join(cur) + '"')
            cur.clear()

    for ch in text:
        if ch == '"':
            cur.append('""')
        elif ch == "\t":
            flush()
            parts.append("vbTab")
        else:
            try:
                ch.encode("cp1252")
                ok = 32 <= ord(ch) or ch in "\r\n"
            except UnicodeEncodeError:
                ok = False
            if ok:
                cur.append(ch)
            else:
                flush()
                parts.append("ChrW(%d)" % ord(ch))
    flush()
    return " & ".join(parts) if parts else '""'


def chunks(text, size=CHUNK):
    return [text[i:i + size] for i in range(0, len(text), size)] or [""]


def assign_lines(var, text, indent):
    """var = "...": text split over several statements so no line is long."""
    out = []
    for i, c in enumerate(chunks(text)):
        rhs = vba_literal(c)
        out.append("%s%s = %s%s" % (indent, var, (var + " & ") if i else "", rhs))
    return out


def body_map(groups):
    b = []
    b.append("'-------------------------------------------------------")
    b.append("' Function: RibbonGroupIds")
    b.append("' Purpose: Every group of the ribbon that has its own id, in order")
    b.append("' Returns: Variant - a String array (0-based; empty if there are none)")
    b.append("'-------------------------------------------------------")
    b.append("Public Function RibbonGroupIds() As Variant")
    b.append("    Dim Ids As String")
    b += assign_lines("Ids", ",".join(g[0] for g in groups), "    ")
    b.append('    RibbonGroupIds = Split(Ids, ",")')
    b.append("End Function")
    b.append("")
    b.append("'-------------------------------------------------------")
    b.append("' Function: RibbonGroupChildren")
    b.append("' Purpose: The controls inside a group that have their own state callbacks")
    b.append("' Parameters:")
    b.append("'   GroupID - the group's id in the ribbon XML")
    b.append("' Returns: Variant - a String array (0-based; empty for a group with")
    b.append("'          none, or an id that is not a group)")
    b.append("'-------------------------------------------------------")
    b += select_function("RibbonGroupChildren", [(g, k) for g, k, _ in groups])
    b.append("")
    b.append("'-------------------------------------------------------")
    b.append("' Function: RibbonGroupChildrenMso")
    b.append("' Purpose: The built-in controls (idMso) inside a group that have their")
    b.append("'          own state callbacks")
    b.append("' Parameters:")
    b.append("'   GroupID - the group's id in the ribbon XML")
    b.append("' Returns: Variant - a String array of idMso (0-based; empty for a")
    b.append("'          group with none, or an id that is not a group)")
    b.append("'-------------------------------------------------------")
    b += select_function("RibbonGroupChildrenMso", [(g, m) for g, _, m in groups])
    return b


def select_function(name, pairs):
    b = ["Public Function %s(ByVal GroupID As String) As Variant" % name,
         "    Dim Ids As String",
         "    Select Case GroupID"]
    for g, kids in pairs:
        if not kids:
            continue
        b.append("    Case %s" % vba_literal(g))
        b += assign_lines("Ids", ",".join(kids), "        ")
    b.append("    End Select")
    b.append('    %s = Split(Ids, ",")' % name)
    b.append("End Function")
    return b


def body_xml(xml_text):
    lines = xml_text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if lines and lines[-1] == "":
        lines.pop()
    lines = [l.strip(" \t") for l in lines]
    b = []
    names = []
    for p, start in enumerate(range(0, len(lines), LINES_PER_PART), 1):
        name = "RibbonXmlPart%d" % p
        names.append(name)
        b.append("Private Function %s() As String" % name)
        b.append("    Dim s As String")
        for l in lines[start:start + LINES_PER_PART]:
            cs = chunks(l)
            for i, c in enumerate(cs):
                tail = " & vbCrLf" if i == len(cs) - 1 else ""
                b.append("    s = s & %s%s" % (vba_literal(c), tail))
        b.append("    %s = s" % name)
        b.append("End Function")
        b.append("")
    b.append("'-------------------------------------------------------")
    b.append("' Function: RibbonXmlText")
    b.append("' Purpose: The ribbon XML, each line without its indentation")
    b.append("' Returns: String - CRLF between lines")
    b.append("'-------------------------------------------------------")
    b.append("Public Function RibbonXmlText() As String")
    b.append("    RibbonXmlText = " + (" & ".join(n + "()" for n in names) if names else '""'))
    b.append("End Function")
    return b


def header(module, kind, src_name, version, log):
    what = ("each ribbon group's controls with state callbacks" if kind == "map"
            else "the ribbon XML, for Tools_RibbonXml to parse")
    h = ["Attribute VB_Name = \"%s\"" % module,
         "Option Explicit",
         "Option Private Module",
         "",
         "'=======================================================",
         "' Module: %s" % module,
         "' Purpose: Generated from %s: %s" % (src_name, what),
         "' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)",
         "' Version: %s" % version,
         "' Platforms: Windows, Mac (untested)",
         "'",
         "' Description:",
         "'   Written by gen_ribbon_map.py (VBA-Utilities scripts/) --kind %s." % kind,
         "'   Do not edit it by hand: change %s and run the script," % src_name,
         "'   which also bumps the version and adds the Change Log entry. CI runs",
         "'   it with --check and fails when this module and the XML differ.",
         "'",
         "' Dependencies:",
         "'   - Host: Any",
         "'",
         "' Change Log:"]
    h += log
    h.append("'=======================================================")
    h.append("")
    h.append(MARK)
    h.append("")
    return h


# ----------------------------------------------------------------- existing module
def split_existing(text):
    """(version, change-log lines, generated body lines) of an existing module."""
    lines = text.replace("\r\n", "\n").split("\n")
    if MARK not in lines:
        return None
    i = lines.index(MARK)
    head, body = lines[:i], lines[i + 1:]
    while body and body[0] == "":
        body.pop(0)
    while body and body[-1] == "":
        body.pop()
    ver = None
    log = []
    in_log = False
    for l in head:
        m = re.match(r"' Version: (\d+)\.(\d+)\s*$", l)
        if m:
            ver = (int(m.group(1)), int(m.group(2)))
        if l == "' Change Log:":
            in_log = True
            continue
        if in_log:
            if l.startswith("'====="):
                break
            log.append(l)
    return ver, log, body


def describe(old_body, new_body):
    """One line saying what changed, for the Change Log."""
    def groups_of(body):
        d = {}
        cur = None
        for l in body:
            m = re.match(r'\s*Case "([^"]*)"', l)
            if m:
                cur = m.group(1)
                d[cur] = d.get(cur, "") + "|"
            elif cur and re.match(r"\s*Ids = ", l):
                d[cur] += l
            elif l.strip().startswith("End Select"):
                cur = None
        return d
    a, b = groups_of(old_body), groups_of(new_body)
    if a or b:
        added = sorted(set(b) - set(a))
        removed = sorted(set(a) - set(b))
        changed = sorted(k for k in set(a) & set(b) if a[k] != b[k])
        bits = []
        if added:
            bits.append("added " + ", ".join(added))
        if removed:
            bits.append("removed " + ", ".join(removed))
        if changed:
            bits.append("changed " + ", ".join(changed))
        if bits:
            return "Groups " + "; ".join(bits) + "."
    return "Regenerated: the XML changed."


def wrap_entry(text, width=72):
    words, lines, cur = text.split(), [], ""
    for w in words:
        if cur and len(cur) + 1 + len(w) > width:
            lines.append(cur)
            cur = w
        else:
            cur = (cur + " " + w) if cur else w
    if cur:
        lines.append(cur)
    return ["'       * " + lines[0]] + ["'         " + l for l in lines[1:]]


def build(xml_path, out_path, kind, getters, today):
    """(new module text, generated body, old text or None, why)"""
    module = os.path.splitext(os.path.basename(out_path))[0]
    if len(module) > MAX_NAME:
        raise SystemExit("module name %r is longer than %d characters" % (module, MAX_NAME))
    with open(xml_path, encoding="utf-8-sig") as f:
        xml_text = f.read()
    body = body_map(read_map(xml_text, getters)) if kind == "map" else body_xml(xml_text)
    src_name = os.path.basename(xml_path)
    old = None
    if os.path.exists(out_path):
        with open(out_path, "rb") as f:
            old = f.read().decode("cp1252")
    parsed = split_existing(old) if old is not None else None
    if parsed is None:
        log = ["'   v1.0 - %s" % today, "'       * Original version."]
        return "\r\n".join(header(module, kind, src_name, "1.0", log) + body) + "\r\n", body, old, "new"
    ver, log, old_body = parsed
    if old_body == body:
        return old, body, old, "same"
    major, minor = ver or (1, 0)
    new_ver = "%d.%d" % (major, minor + 1)
    entry = ["'   v%s - %s" % (new_ver, today)] + wrap_entry(describe(old_body, body))
    return "\r\n".join(header(module, kind, src_name, new_ver, entry + log) + body) + "\r\n", body, old, "changed"


def write_atomic(path, text):
    data = text.encode("cp1252")
    tmp = path + ".tmp"
    with open(tmp, "wb") as f:
        f.write(data)
    if os.path.getsize(tmp) != len(data) or len(data) == 0:
        raise SystemExit("write of %s failed" % tmp)
    os.replace(tmp, path)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--xml", required=True, help="the ribbon XML (customUI.xml.txt)")
    ap.add_argument("--out", required=True, help="the .bas to write or check; names the module")
    ap.add_argument("--kind", choices=("map", "xml"), default="map")
    ap.add_argument("--getters", default=GETTERS_DEFAULT,
                    help="callbacks that make a child count (map kind), comma-separated")
    ap.add_argument("--check", action="store_true", help="compare only; write nothing")
    ap.add_argument("--date", help=argparse.SUPPRESS)   # tests: a fixed date
    a = ap.parse_args(argv)
    today = a.date or datetime.date.today().strftime("%y-%m-%d")
    getters = tuple(x.strip() for x in a.getters.split(",") if x.strip())
    text, body, old, why = build(a.xml, a.out, a.kind, getters, today)
    if a.check:
        if old is None:
            print("FAIL %s does not exist; run without --check to write it" % a.out)
            return 1
        if why == "same":
            print("ok   %s matches %s" % (a.out, a.xml))
            return 0
        print("FAIL %s does not match %s; run without --check to regenerate it" % (a.out, a.xml))
        parsed = split_existing(old)
        if parsed is None:
            print("     (the module has no generated-part marker)")
        else:
            print("     " + describe(parsed[2], body))
        return 1
    if why == "same":
        print("unchanged %s" % a.out)
        return 0
    write_atomic(a.out, text)
    print("%s %s" % ("wrote" if why == "new" else "updated", a.out))
    return 0


if __name__ == "__main__":
    sys.exit(main())
