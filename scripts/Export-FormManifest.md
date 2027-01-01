# Export-FormManifest

`Export-FormManifest.ps1` opens an Office file and writes each UserForm's **layout twin**, `<form>.layout.txt`: the form's size and caption on the first line, then one text line per control, with its type, position, size, tab index, visibility and caption. A form's layout is otherwise only in its binary `.frx`, which cannot be reviewed in a diff, and cannot be compared either: two exports of the same unchanged form differ in 4 to 192 bytes, at offsets that vary with the form's controls (measured 26-11-26). Two exports of an unchanged form give identical twins.

## When to use it

- Whenever a form's design changes (a control added, removed, renamed, moved or resized, or a design-time property such as Visible, Caption or TabIndex): regenerate that form's twin and commit it in the same commit as the `.frx`. This is the vba-office skill's rule, in every repo with forms.
- When a form is added to a repo: its twin goes in with it.
- Before placing or moving a control, to see the current design-time positions.

The twin is what reviews, CI and an add-in's build read to know whether a form's controls changed. Never commit a `.frx` whose form's design did not change: restore it with `git checkout`.

## Requirements

- Windows PowerShell (the script uses `New-Object -ComObject` and `Add-Type -AssemblyName Microsoft.VisualBasic`). A minimum version is not determined from the code.
- Word installed for Word files, Excel installed for Excel files.
- Office must allow programmatic access to the VBA project: the script reads `$doc.VBProject` and does not check or explain a refusal.
- Run it under the matching harness: `Invoke-WordSafely.ps1` for Word, `Invoke-ExcelSafely.ps1` for Excel. The script starts its own hidden Office instance. When `$env:OFFICE_HARNESS_HWND_FILE` is not set (the harnesses set it for their worker), it writes the warning `not running under Invoke-ExcelSafely.ps1 / Invoke-WordSafely.ps1: a dialog Office raises will not be closed` and carries on.
- The `-OutDir` folder must exist.

## Usage

```powershell
# The one form that changed, into the repo folder that holds its .frm and .frx
.\Export-FormManifest.ps1 -Path "D:\Work\MyAddin.dotm" -OutDir "D:\Repo\MyAddin" -Form frmAttendees
```

```powershell
# Every form in an Excel add-in; twins for forms the file lacks are reported
.\Export-FormManifest.ps1 -Path ".\WebView2.xlam" -OutDir "D:\Repo\WebView2-For-Excel-VBA"
```

```powershell
# See what changed in a layout after regenerating
.\Export-FormManifest.ps1 -Path ".\MyAddin.dotm" -OutDir . -Form frmInputBox; git diff -- frmInputBox.layout.txt
```

A repo whose forms live in no Office file of their own (VBA-Utilities, WebView2-For-Excel-VBA) gets its twins from a scratch file: import the repo's `.frm` files (each `.frx` comes with its `.frm`) into a new document under the harness, save it, and run this script on it. The twins then describe the committed `.frx`.

## Parameters

| Parameter | Type | Default | What it does |
|---|---|---|---|
| `-Path` | string | none (mandatory) | The Office file to read. Must exist, or the script throws `no such file: <Path>`. It is resolved to a full path. Extensions `.xlsm`, `.xlam`, `.xls`, `.xlsb` open in Excel; every other extension opens in Word. |
| `-OutDir` | string | the folder of `-Path` | Where the twins are written: the folder holding the forms' `.frm` and `.frx`. Must exist, or the script throws `no such folder: <OutDir>`. A relative path is resolved against PowerShell's current location. |
| `-Form` | string[] | all forms | Only these forms' twins are written. A name the file has no form for stops the run before anything is written (`-Form: the file has no form named <names>. Nothing was written.`). With `-Form`, no orphan check is made. |

The script also accepts the common parameters (`[CmdletBinding()]`).

Changed in 2.0: `-Out` and the single `FormLayouts.txt` are gone; `-OutDir` and `-Form` are new.

## What it does, step by step

1. Checks that `-Path` exists and resolves it to a full path. Sets `-OutDir` to the folder of `-Path` if not given, resolves it from PowerShell's current location, and checks it exists.
2. Warns if `$env:OFFICE_HARNESS_HWND_FILE` is not set (not under a harness).
3. Picks Excel or Word from the file extension.
4. Starts a hidden Office instance with alerts off and `AutomationSecurity = 3` (macros forced off: nothing in the file runs, open events included), and opens the file read-only (Excel: `UpdateLinks` false; Word: `ConfirmConversions` false). Reports the instance to the harness: when `$env:OFFICE_HARNESS_HWND_FILE` is set, appends `pid:<n>` to it (Excel: from `Application.Hwnd` at once; Word: from the document window, once the file is open), so the harness run is scoped to that process.
5. Takes every component of type 3 (UserForm), sorted by name. With `-Form`, checks every name exists first, then keeps only those.
6. For each form, builds its twin: a first line with the form name, its outer width `W` and height `H`, an estimated client size, and its caption (read from the component's `Properties` collection); then the controls from `VBComponent.Designer.Controls` (the design-time collection), sorted by name, one line each: name, type name, `L`, `T`, `W`, `H`, `Tab`, `Vis`, and caption. A property a control does not have is written blank. A form with no controls gets `(no controls)`. Line breaks in a caption are written as `\n`.
7. If `<OutDir>\<form>.layout.txt` already holds exactly that text, leaves it alone (`same`). Otherwise writes `<form>.layout.txt.tmp`, refuses to continue if it is empty, and moves it over the twin (`wrote`).
8. Without `-Form`: lists every `*.layout.txt` in `-OutDir` whose form the file does not have (`orphan`). It never deletes one.
9. Prints a summary line, then closes the file without saving and quits Office, even after an error. Then removes the variables that hold Office objects and runs the garbage collector, so Excel exits by itself rather than staying until the harness kills it (measured 26-10-21).

## Output, exit codes and side effects

Prints one line per form, then a summary:

```text
wrote    D:\Repo\frmInputBox.layout.txt: 9 control(s)
same     D:\Repo\frmMsgBox.layout.txt
orphan   D:\Repo\frmOld.layout.txt: the file has no form of that name
2 form(s): 1 written, 1 unchanged
```

Twin format (`frmInputBox.layout.txt`, shortened):

```text
frmInputBox  [W 274.5] [H 155.25]  [client 262.5 x 126]  [Caption '']
    btnCancel                  ICommandButton   L 198      T 28       W 54       H 18       Tab 2    Vis True   'Cancel'
    btnCancelAll               ICommandButton   L 6        T 102      W 246      H 18       Tab 4    Vis False  'Stop asking for every project'
    btnOK                      ICommandButton   L 198      T 6        W 54       H 18       Tab 1    Vis True   'Ok'
```

A caption with a line break reads `'First line\nSecond line'`.

- No comment header, file name, date or version: any of them would make every regeneration a diff.
- File encoding: UTF-8 without BOM, CRLF line endings, ending with a CRLF.
- Numbers are formatted with `0.##` (up to two decimals) in the invariant culture, so the decimal separator is always `.`, whatever the machine's settings.
- `W` and `H` are the form's **outer** size: the title bar and borders are inside them. `client` is `W - 12` by `H - 29.25`, the chrome measured once on Word (274.5 x 132.75 outside gave InsideWidth 262.5 and InsideHeight 103.5). It is derived, not read from the form: InsideHeight is not readable at design time.
- Exit codes: the script sets none. Errors are terminating (`$ErrorActionPreference = 'Stop'`); run with `powershell -File`, an error ends with exit code 1.
- Warnings: one, on the warning stream, when not run under a harness (see Requirements).
- Side effects: writes `<form>.layout.txt` (overwritten when its text changed) and briefly `<form>.layout.txt.tmp`, in `-OutDir`. Starts and quits one Word or Excel process. The Office file is opened read-only and not saved.

## Traps

- **Why macros are forced off.** At `AutomationSecurity = 1` (the setting before 1.3) Word calls the file's `Document_Open` on open: a test `.docm` whose `ThisDocument` did not compile raised the VBE and the harness aborted; at 3 the same open was clean (measured under the harness 26-10-23, re-checked 26-11-14). An add-in in Word's startup folder ran nothing in those runs: a COM-started Word does not load its ribbon.
- **Any non-Excel extension goes to Word.** A `.pptm` or `.accdb` is opened in Word and fails there.
- **Positions are design-time only.** Code that moves or resizes controls when the form loads is not reflected. Read the form's code before placing anything from these numbers.
- **`client` is an estimate.** The 12 and 29.25 point chrome values were measured on one Word install and are applied to Excel forms too.
- **The host does not matter.** An Excel host and a Word host write the same twin for the same form: byte-identical for 42 forms covering all 14 MSForms controls and the ActiveX ListView (measured 26-12-01 under the Excel and Word harnesses). RefEdit, which exists only in Excel, was not tried.
- **Only UserForms are listed.** Controls on documents or worksheets are not included.
- **The twins describe the file read, not the repo.** Run it on the file the form was edited in, or on a scratch file built from the repo's `.frm`/`.frx`, and write into the folder that holds those forms.

## Version

2.0 (26-11-26). Change log: in the script header. Tests: (twins for VBA-Utilities' 8 `Modules` forms matched the 1.3 `FormLayouts.txt` line for line; a second run left all 8 unchanged; a form with one control). Earlier: (macros forced off in Excel and Word, a de-DE culture, a relative path, the harness warning).
