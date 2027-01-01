# vba_lint

`vba_lint.py` checks `.bas`, `.cls` and `.frm` files in text for problems that VBA only reports at import or compile time. Inside Office those problems show up as modal dialogs that COM cannot suppress, so it is cheaper to catch them before the import. It also holds modules to the house logging rule: `LogIt` switched by `NO_TOOLS_LOG`, never `DEBUG_MODE`.

## When to use it

- Before importing or writing modules into a Word, Excel, Access or PowerPoint project, by hand or through a harness.
- After editing a module with a script or an editor that may have changed line endings, added a BOM, or made long lines.
- Before committing changes to a folder of exported modules.

## Requirements

- Python 3. Standard library only (`io`, `os`, `re`, `sys`).
- No Office, no COM, no harness. It reads files only.
- Command-line arguments are read straight from `sys.argv`. There is no `argparse`, so `--help` is not a flag: it is treated as a file name and fails.

## Usage

```powershell
# Check every .bas/.cls/.frm in the current folder (no arguments means ".")
python scripts\vba_lint.py
```

```powershell
# Check one module before importing it
python scripts\vba_lint.py "Modules\Tools_FileFolder.bas"
```

```powershell
# Check two folders and a single file in one run
python scripts\vba_lint.py .\Modules .\Forms .\ThisDocument.cls
```

```powershell
# Use the exit code to stop a script before an import
python scripts\vba_lint.py .\src; if ($LASTEXITCODE -ne 0) { throw "lint failed" }
```

## Parameters

| Parameter | Type | Default | What it does |
|---|---|---|---|
| `<file-or-folder>` (positional, repeatable) | path | `.` (current folder) | A folder: every file directly in it whose name ends in `.bas`, `.cls` or `.frm` (case-insensitive), sorted by name. Not recursive. A file: checked as given, whatever its extension. When omitted, the current folder is checked. |

There are no flags or options.

## What it does, step by step

1. Builds the file list from the arguments (see Parameters). If the list is empty, prints `nothing to check` and exits 0.
2. For each file, reads the raw bytes. A path that is not an existing file is reported as `FAIL` with `not found, or not a file`, and counts as a file with problems.
3. Checks for a UTF-8 BOM, and for a bare `LF` or a bare `CR` anywhere in the bytes.
4. Decodes the bytes as Latin-1 and splits them into lines.
5. Looks for `Attribute VB_Name = "..."` above the first procedure, and checks the name length.
6. For a `.cls` file, checks the class header lines in the first 5 lines.
7. Checks each physical line's length.
8. Counts line continuations per statement.
9. Looks for module-level statements below the first procedure.
10. For a `.frm` with no `.frx` beside it, and for any file named `ThisDocument.cls`, looks for `Attribute` lines below the header.
11. Looks for `DEBUG_MODE` in code, and for the old `#If NO_TOOLS_LOG = 0` LogIt form.
12. Looks for declarations with no `As`.
13. Looks for a TAB inside a string literal.
14. Looks for one name declared twice in one scope, letter case aside.
15. Looks for procedures, variables, constants and parameters named after a reserved word.
16. Looks for `Do` and `While` loops that call `DoEvents` and never pause.
17. Looks for a `Declare` of a function that 32-bit Windows lacks.
18. Prints `ok`, `warn` or `FAIL` per file, with one line per problem (`-`) and per warning (`!`), then a summary.

## Output, exit codes and side effects

Output, one block per file:

```text
ok    Tools_FileFolder.bas
FAIL  frmInputBox.frm
        - line 40 is 'Attribute WV2.VB_VarHelpID = -1' - this file goes into ...
warn  Tools_Zip.bas
        ! line 1664 is the old LogIt form '#If NO_TOOLS_LOG = 0 Then' - write ...

3 file(s) checked, 1 with problems, 1 with warnings
```

The name shown is the file's base name, not its full path. A file with problems shows `FAIL` and lists its warnings too; `warn` means warnings only.

| Exit code | Meaning |
|---|---|
| `0` | Every file passed, or there was nothing to check. Warnings do not change it. |
| `1` | At least one file has a problem, or a path given does not exist (`FAIL  <path>` / `- not found, or not a file`). Also `1` when Python stops on an unhandled error. |

Side effects: none. It writes no files and changes nothing.

## Checks

- **UTF-8 BOM.** The file must not start with `EF BB BF`. The message asks for the file to be saved without one. Non-ASCII characters are not checked (see Traps).
- **CRLF line endings: no bare `LF`.** Every `LF` must follow a `CR`. A `.cls` with bare `LF` has its header imported as code, and the project fails to load on reopen. The message names the lines the bare `LF`s end (the first 10, then a count).
- **No bare `CR` (fails).** A `CR` with no `LF` after it, anywhere in the file. Import takes it as a line break the file does not show; inside a string literal that is a compile error ("Syntax error", in Excel and in Word), inside a comment Debug > Compile fails too (Excel), and between two statements it compiles (measured under the harness 26-10-22). It fails either way: nothing writes one on purpose, and the usual source is a script that wrote `\r` unescaped. The message names its lines. Line numbers count a line at every `LF`, as the other checks do, so a bare `CR` is on the line it sits in.
- **`Attribute VB_Name` present.** A line starting `Attribute VB_Name = "` must appear before the first procedure. It is searched anywhere above the first procedure, not in a fixed window, because a form's designer block can be long.
- **Module name length, 24 characters.** The house limit, below VBA's 31: a tool that renames a component aside needs room for a suffix. `Tools_WebView2_ShowWebpageModal` (31) made an update fail.
- **Class header (`.cls` only).** `VERSION 1.0 CLASS`, `BEGIN` and `END` must each appear, trimmed, in the first 5 lines.
- **Line length, 1023 characters.** Per physical line.
- **Line continuations, 24 per statement.** A run of lines ending in ` _` longer than 24 is reported. At 25, Import throws `0x800A9D00` and adds nothing.
- **Module-level statements below the first procedure.** `Declare`, `Const`, `Dim`, `Type`, `Enum`, `WithEvents`, `Event`, `Option` and `Implements`, and the bare `Private mFoo As String` form, at module level after the first `Sub`, `Function` or `Property`. VBA closes the declarations section when the first procedure opens. The file imports fine; the project fails at the first compile, which is the first macro someone runs. Measured in Excel under the harness 26-10-23: `Const`, `Option`, `Implements` and `Event` after a procedure each fail Debug > Compile ("Only comments may appear after End Sub, End Function, or End Property"); `#Const` there compiles, so `#` lines are not reported. A procedure ends at `End Sub`, `End Function` or `End Property`, with or without a trailing `'` comment.
- **`DEBUG_MODE` in code (fails).** Any `DEBUG_MODE` word outside a comment, a `Rem` line and a string literal, in any file and any folder. Modules log through a private `LogIt` switched by the project's `NO_TOOLS_LOG` argument and nothing else, and errors are never dropped. A module still on `#If DEBUG_MODE` is converted before it goes in; through `vbu.py apply-backup`, which lints each module, it is held ("lint failed, not taken").
- **`#If NO_TOOLS_LOG = 0` (warns).** An `#If` or `#ElseIf` testing `NO_TOOLS_LOG = 0` in code: the old LogIt form, with an `On Error GoTo NoWriteLog` fallback. The house form is `#If NO_TOOLS_LOG Then` Debug.Print `#Else` WriteLog `#End If`. Not reported for a file with a folder named `Deprecated` anywhere in its path.
- **Declarations with no `As` (warns).** A variable, constant, parameter, `Function` or `Property Get` return, `Declare` parameter or return, or `Event` parameter with no `As` clause. Left out, it is a Variant silently, so nobody reading it can tell a choice from an oversight; write `As Variant` when that is meant (house rule, 26-10-19). Read per statement: ` _` continuations are joined and `:` separates statements, so `Dim a, b As Long` reports `a`. A colon inside a date literal (`#12:00:00 AM#`) does not: a `#` not after a word character opens one (since 1.8; before, a signature with a date default was cut there and its return reported untyped). A type-declaration character (`s$`, `n&`, `Function G$`) counts as typed. `Type` and `Enum` bodies, `ReDim` and `WithEvents` (always typed) are not checked. Not reported for a file with a folder named `Deprecated` anywhere in its path.
- **TAB inside a string literal (warns).** A TAB character between the quotes of a string literal, outside comments and `Rem` lines. It compiles, but VBA turns the TAB into spaces, whether the code goes in by `Import`, `AddFromString` or `InsertLines`, so the string the code runs with is not the one in the file (measured in Excel and Word 26-12-30). It is usually a script that wrote `\t` unescaped (`"C:\temp"` becomes `C:<TAB>emp`). Write `vbTab` where a tab is meant. A TAB used for indentation or in a comment is not reported. Applies in every folder, `Deprecated` included.
- **One name declared twice in a scope (fails).** VBA ignores letter case, so `Dim cC As Long` and `Dim CC As String` in one procedure are one name declared twice. The import, a reopen and a run that never reaches the procedure all miss it; only Debug > Compile shows it ("Duplicate declaration in current scope", or "Ambiguous name detected" at module level). Procedure scope: its parameters, `Dim`, `Static` and `Const`, and the procedure's own name for a `Function` or `Property Get`. Module scope: module variables and constants, `Declare`, `Type`, `Enum`, `Event` and procedure names; `Property Get`/`Let`/`Set` of one name count once. A local with a module-level name is legal (it shadows the module one) and is not reported. Under `#If`, each declaration carries its branch, and an `#If` is known by its condition: one name declared once per branch (`#If VBA7` ... `#Else` ...) is not reported, nor a Windows `Declare Sleep` and a Mac `Sub Sleep` under two separate `#If Mac Then` blocks. Measured in Excel under the harness 26-10-25: the six duplicate cases fail Debug > Compile and are reported, the four legal ones compile and are not. Applies in every folder.
- **A name that is a VBA reserved word (fails).** A `Sub`, `Function`, `Property`, variable, constant or parameter named `Put`, `Write`, `Print`, `Open`, `Date`, `String` and so on, letter case aside. It is a syntax error, but the import reports nothing: nothing in the module runs, and Word says only "Can't run the specified macro". The 99 words are in `RESERVED` in the script: the ones the VBA editor refused of 129 tried, each in seven kinds of declaration, in a module and in a class. The rest were accepted and also ran after a save and reopen (`Name`, `Error`, `Time`, `Left`, `Right`, `Line`, `Width`, `Reset`, `Kill`, `Item`, `Load`, `Text` and others), so they pass here, though the house rule still avoids them. Measured in Word under the harness 26-12-25. Applies in every folder.
- **A `DoEvents` loop with no pause (warns).** A `Do` ... `Loop` or `While` ... `Wend` that calls `DoEvents` and holds no pause, on one line or several. `DoEvents` returns at once when there is nothing to do, so the loop keeps a CPU core busy until it ends: a 4 s wait cost Word 3.78 s of CPU, and 0.16 s with `Sleep 1` (measured 26-12-22). A pause is known by its name: any name ending in `Sleep`, a name starting with `Pause`, `Application.Wait`, `WaitForSingleObject`, `MsgWaitForMultipleObjects`. `WinHttpRequest.WaitForResponse` does not count: with 0.025 it did not wait. A pause in a loop inside it counts. Reported on the line that opens the loop. Not reported for a file with a folder named `Deprecated` anywhere in its path.
- **32-bit names (fails).** A `Declare` that calls `GetWindowLongPtrA/W` or `SetWindowLongPtrA/W` outside `#If Win64`, because 32-bit `user32` has no such functions. Use `GetWindowLongA/W` and `SetWindowLongA/W` in the `#Else` branch. Modules whose `Platforms:` line says "x64 only" are skipped. Measured 27-01-01 in a 32-bit PowerShell: both A names failed, and `GetWindowLongA` and `SetWindowLongA` worked on a real window.
- **Stray `Attribute` lines (CodeModule files only).** After the first `Attribute VB_...` line, any line starting `Attribute ` that does not start `Attribute VB_`. Applies to `.frm` files with no `.frx` beside them and to `ThisDocument.cls`, which an add-in's build writes in through `CodeModule.AddFromString`. That method takes every line as code, so `Attribute WV2.VB_VarHelpID = -1` breaks the compile. A `.frm` with its `.frx` goes in by Remove + Import and is not checked for this.

## Traps

- **A folder is not searched recursively.** Only files directly inside it are checked.
- **A file argument is not filtered by extension.** `vba_lint.py notes.txt` checks `notes.txt` as if it were a module.
- **Non-ASCII characters are not reported.** Only the BOM is checked. Latin-1 accents import fine under the cp1252 code page; UTF-8 multibyte text would import as mojibake and is not caught.
- **`End Sub: Rem x` and one-line procedures are not recognised as an end.** Only `End Sub` alone or followed by a `'` comment closes a procedure; after anything else the linter thinks it is still inside it.
- **A procedure-level `Attribute VB_...` line is not reported as stray.** Only `Attribute` lines that do not start `Attribute VB_` are flagged.
- **The 24-character name limit is a house rule.** VBA itself accepts 31. A name of 25 to 31 characters fails here and would import fine.
- **The logging checks read one physical line at a time.** Strings are blanked, then everything from the first `'` is dropped. A string literal that a ` _` continuation splits over two lines can be misread.
- **A `ParamArray` with no `As` is reported.** VBA allows only `ParamArray x() As Variant`, so the fix is to spell that out.
- **The duplicate check does not evaluate `#If` conditions.** Two `#If` blocks with differently written conditions that mean the same thing (`#If Mac` and `#If Mac = True`) are taken as unrelated, so a name declared once in each is reported. `#ElseIf` branches are told apart by position only. `ReDim`, `Type`/`Enum` members and line labels are not checked.
- **The reserved-word check does not read every name.** The names of a `Type`, an `Enum` and their members, a `Declare` and an `Event` are not checked, nor a `Private` or `Public` variable named `Type`, `Enum`, `Event`, `Property` or `Declare`, which reads as the start of that statement.
- **The busy-wait check does not see every wait.** `For` loops and `GoTo` loops are not checked, nor a loop with no `DoEvents` at all. A variable whose name starts with `Pause` counts as a pause, and so does a pause only one branch of the loop reaches.
- **The 32-bit check knows four function names only.** Any other function that 32-bit Windows lacks passes, and so does a wrong parameter size. It reads `Win64`, `Not Win64` and `Win64 And ...`; under any other condition the `Declare` counts as reachable in 32-bit Office. It applies in `Deprecated` folders too.
- **The `Deprecated` exemption is by folder name.** `vbu.py` lints a copy in a temporary folder, so a module it backs up is never exempt. The warning does not hold a backup either way; only problems do.

## Version

1.13 (27-01-01). Change log: in the script header.
