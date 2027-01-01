# gen_ribbon_map.py

Writes a VBA module from a ribbon's customUI XML, or checks that the module
still matches the XML. The module tells `Tools_RibbonRefresh` which controls
sit in each group, so a refresh that invalidates a group also re-asks the
controls inside it.

## Why

`IRibbonUI.InvalidateControl` on a group re-asks the group's own callbacks and
never those of the controls inside it. A control that answered `getVisible`
False while its group was hidden stays hidden after the group comes back, until
it is invalidated by name or the whole ribbon is. Measured 26-12-02 (Word
16.0.20326),
and again 26-12-08 with this script's output: invalidating the group alone ran the
group's `getVisible` only; `InvalidateRibbonGroup` ran the callbacks of all five
controls with one, nested ones and an `idMso` button included.

Lists written by hand go stale when the ribbon changes. This script reads them
from the XML, and `--check` lets CI fail when the module and the XML differ.

## Two kinds of module

| `--kind` | The module holds | Used with |
|---|---|---|
| `map` (default) | `RibbonGroupIds()`, `RibbonGroupChildren(GroupID)`, `RibbonGroupChildrenMso(GroupID)`: the lists, written into the code | `Tools_RibbonRefresh` |
| `xml` | `RibbonXmlText()`: the XML itself, each line without its indentation | `Tools_RibbonXml` (parses it on first use, ~10-12 ms the first time for a 1,064-line ribbon), then `Tools_RibbonRefresh` |

Both give `Tools_RibbonRefresh` the same three lists. `map` is smaller (4.6 KB
for a large ribbon against 59 KB) and its diff names the controls that
changed; `xml` keeps the whole ribbon available at run time and needs MSXML 6
(Windows).

What counts as a child: a control inside the group, at any depth, with an `id`
and at least one of the `--getters` callbacks, in document order. Built-in
controls placed with `idMso` (and no `id`) go in `RibbonGroupChildrenMso`,
which `Tools_RibbonRefresh` invalidates with `InvalidateControlMso`. Left out:
groups without an `id` (an `idMso` group), and controls named by `idQ`.

## Requirements

Python 3, standard library only.

## Usage

```powershell
# Write (or update) the map module beside the XML
python gen_ribbon_map.py --xml customUI.xml.txt --out Ribbon_Map.bas
```

```powershell
# CI: fail when the module and the XML differ
python gen_ribbon_map.py --xml customUI.xml.txt --out Ribbon_Map.bas --check
```

```powershell
# The XML kind
python gen_ribbon_map.py --xml customUI.xml.txt --out Ribbon_Xml.bas --kind xml
```

## Parameters

| Parameter | Default | What it does |
|---|---|---|
| `--xml <path>` | none (required) | The ribbon XML, read as UTF-8 (a BOM is allowed). |
| `--out <path>` | none (required) | The `.bas` to write or check. Its file name without `.bas` is the module name: 24 characters at most, or the script stops. |
| `--kind map\|xml` | `map` | Which module to write (see above). |
| `--getters <list>` | `getVisible,getEnabled,getLabel,getPressed` | Comma-separated callbacks that make a control a child (map kind only). `Tools_RibbonXml` uses the same default and has no option. |
| `--check` | off | Compare only, write nothing. Exit 0 when the module's generated part matches the XML; exit 1, with what differs, when it does not or the module is missing. |

## What it writes

- A banner header: `Module`, `Purpose`, `Version`, `Platforms`, a
  Description saying it is generated, `Dependencies` and `Change Log`, then a
  marker line. Everything below the marker is generated; `--check` compares
  only that part, so the header can be edited.
- On the first run, version 1.0. When the module exists and its generated
  part would change: version + 0.1 and a dated Change Log entry naming the
  groups added, removed or changed (map kind), earlier entries kept. When it
  would not change: nothing is written (`unchanged`).
- `Option Explicit` and `Option Private Module`: the functions are Public to
  the project and hidden from other projects.
- String literals: `"` doubled, a TAB written as `vbTab` (the VBE turns a TAB
  inside a literal into spaces on import), a character outside cp1252 as
  `ChrW(n)`. Long id lists and long XML lines are split over several
  statements, so no line comes near VBA's 1,023-character limit.
- The file is CRLF, cp1252, written to `<out>.tmp` and then moved over
  `<out>`.

## Tests

`python scripts/test_gen_ribbon_map.py` (CI runs it). A mutation run on 26-12-08
made
nine changes to the script, one at a time, and the tests failed on each:
children only one level deep, `idMso` children not listed apart, `idMso`
groups kept, quotes not doubled, TAB kept in a literal, indentation kept, no
splitting of long lines, no version bump, `--check` comparing the header too.
Not covered by a test: `idQ` controls being left out, and the Change Log
wording for the xml kind.

## Version

1.0 (26-12-08): original version.
