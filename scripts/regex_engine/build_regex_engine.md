# build_regex_engine.py

Builds `Modules/Tools_RegexEngine.bas` from the `src/` folder of
[vba-regex](https://github.com/sihlfall/vba-regex) (MIT): a regular-expression
engine in plain VBA, used by Tools_Regex when `VBScript.RegExp` cannot be
created. Never edit the engine part of the module by hand: change this folder
and build again.

```powershell
python scripts/regex_engine/build_regex_engine.py --src <vba-regex>/src --commit "<what the folder holds>"
```

| Option | Default | Effect |
|---|---|---|
| `--src` | required | vba-regex's `src` folder, with its 18 `.bas` files |
| `--commit` | required | Written into the header (`Author:` line) and the engine banner, e.g. `afe99fd (dev 84d5142 + sihlfall/vba-regex#22)` |
| `--out` | `Modules/Tools_RegexEngine.bas` | The module to write |

It writes the module only when every check passes, through `<out>.tmp`, as
CRLF ASCII. On a failure it prints `build_regex_engine: <reason>` and exits 1,
writing nothing.

## Files in this folder

| File | What it is |
|---|---|
| `build_regex_engine.py` | The builder |
| `head.bas` | The module's house header: banner, vba-regex's MIT licence (word for word), Change Log. `__COMMIT__` takes `--commit` |
| `api.bas` | The string-level API (`RegexEngineTest`, `RegexEngineExecute`, `RegexEngineReplace`) and the translator from VBScript's pattern syntax to the engine's; declarations go above the engine's, procedures after them |
| `vbscript_casefold.txt` | VBScript.RegExp's case-insensitive classes, measured (its header says how) |

## What the build does

1. **Merges** the 18 modules in upstream's own order (`aio/make_aio.ps1`):
   drops `Attribute` and `Option` lines, makes every declaration and
   procedure Private, removes the module qualifiers between them
   (`ArrayBuffer.X`), renames the three types named `Ty` (`TY_RENAMES`), and
   drops the second `StartLengthPair` after checking both copies match.
2. **Renames the API** (`API_RENAMES`): StaticRegex's `Test`, `Match` and
   `Replace` become `TestRegex`, `MatchRegex` and `MatchReplace`. A Public
   `Replace` would take over VBA's own in the whole project; `MatchReplace`
   is upstream's own name (sihlfall/vba-regex#23), so a source with or
   without that PR builds the same module. The rest of the API
   (`API_PUBLIC`) is made Public again.
3. **Patches the engine** (`ENGINE_PATCHES`): lines inserted after or before
   an anchor that must occur exactly once in that module. Today: a star or
   plus over a body that can match empty sets bytecode property bit 8, and
   for such a pattern `MatchNext` finds the match with the DFA and takes the
   captures with the backtracking matcher, which keeps VBScript's
   ((a*)* on "aa" captures "").
4. **Rebuilds the case tables** from `vbscript_casefold.txt`: each code unit
   maps to the lowest code unit of its class; the runs table lists every code
   unit where that mapping's delta changes (exact; upstream's is coarser and
   fits only its own data), and `UNICODE_CANON_RUNS_TABLE_LENGTH` follows.
5. **Documents the engine's procedures**: each one without a comment block gets
   a short generated block (`Function: <name>`, Purpose, every parameter,
   Returns, Usage) saying the code is vba-regex's as upstream wrote it, so
   `vbu.py scan` reads the module as "documentation complete". About 1,650
   lines.
6. **Assembles** `head.bas`, the API's declarations, the engine's
   declarations, the API's procedures, the engine's procedures.

## Checks (a failure stops the build)

- No module-level name declared twice (VBA ignores case).
- No engine module qualifier left.
- No physical line over 1,023 characters.
- No Public `Replace`, `Test` or `Match`.
- Every `API_PUBLIC` item came out Public. This catches a `--src` from a
  branch where upstream renamed part of the API.
- Each `ENGINE_PATCHES` anchor found exactly once, and the two case-table
  procedures and the runs-length constant found exactly once.
- `vbscript_casefold.txt` puts no code unit in two classes.

## After building

Lint (`python scripts/vba_lint.py Modules/Tools_RegexEngine.bas`; its two
warnings are upstream's untyped declarations), then compare it with VBA's
RegExp. At 26-12-02, 9 of 2,900 cases differed in Excel and Word, all by design
or RegExp's own error 7.
