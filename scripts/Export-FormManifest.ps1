<#
.SYNOPSIS
    Write each UserForm's controls in an Office file to its layout twin,
    <form>.layout.txt.

.DESCRIPTION
    A form's layout lives in its .frx, which is a binary OleObjectBlob. That
    makes it unreviewable: a pull request shows "frmInputBox.frx changed" and
    nothing else. Nor can two .frx files be compared: two exports of the same
    unchanged form differ in 4 to 192 bytes, at offsets that vary with the
    form's controls.

    This writes the same information as text, one file per form, beside the
    .frm and .frx in the repo: <form>.layout.txt, its layout twin. The first
    line is the form (outer size, estimated client size, caption), then one
    line per control, so the layout diffs the way code does: a moved button is
    a changed number and an added one is a new line. Commit the twin with the
    .frx. The binary stays the import source; the twin is what reviews, CI and
    the add-in build read to know whether the controls changed.

    Properties are read straight from VBComponent.Designer.Controls, which is
    the design-time collection - the one that persists. (UserForm.Controls on
    a loaded instance is a different, temporary thing, and VBComponent's own
    .Controls returns 0 rather than erroring.)

    Controls are sorted by name and the file holds no date, version or file
    name, so it is stable: two exports of an unchanged form give identical
    twins (measured 26-11-26). A twin whose text is unchanged is not
    rewritten.

    The file is opened read-only with macros forced off (AutomationSecurity
    3), so nothing in it runs; the VBProject and the designers read the same.

.PARAMETER Path
    The Office file to read. .xlsm, .xlam, .xls and .xlsb open in Excel;
    every other extension (.dotm, .docm, ...) opens in Word. Run this under
    the matching harness - Invoke-ExcelSafely.ps1 for Excel,
    Invoke-WordSafely.ps1 for Word. Run outside one, it warns and carries on.

.PARAMETER OutDir
    The folder the twins are written to - the repo folder holding the forms'
    .frm and .frx. Defaults to the folder of -Path. Must exist. A relative
    path is taken from PowerShell's current location.

.PARAMETER Form
    Only these forms' twins are written: the one that changed, as with any
    export. A name the file does not have is an error, and nothing is written.
    Without it, every form in the file gets its twin, and a twin in -OutDir
    whose form the file does not have is reported (never deleted).

.EXAMPLE
    .\Export-FormManifest.ps1 -Path .\Lab.docm -OutDir D:\Repo\Modules -Form frmInputBox

.NOTES
    Author : Abdallah Ali
    Version: 2.0

    Change Log:
      v2.0 - 26-11-26
          * One file per form, <form>.layout.txt, written to -OutDir (new,
            replaces -Out and the single FormLayouts.txt). The form's line
            comes first, then its controls; no comment header and no
            "=====" lines. -Form <names> writes only those forms' twins.
          * A twin whose text is unchanged is left alone. With no -Form, a
            twin in -OutDir whose form the file does not have is reported.
          * A caption's line breaks are written as \n, so every control is
            one line (a multi-line Label caption spilled over several).
          * The description no longer says .frx noise is "21 to 32 bytes of
            FILETIME stamps at fixed offsets": measured 26-11-26, it is 4 to
            192 bytes at offsets that vary by form.
      v1.3 - 26-10-23
          * Opens the file with macros forced off (AutomationSecurity 3, was
            1, which let an open-event macro in the file run). Designer
            .Controls reads the same (measured in Excel and Word 26-10-23).
          * Numbers are written with the invariant culture: a comma-decimal
            machine wrote "274,5" and a different file.
          * A relative -Out is resolved against PowerShell's location, not
            .NET's current folder.
          * Warns when not run under a harness ($env:OFFICE_HARNESS_HWND_FILE
            unset). Help lists the extensions each host opens.
          * The document is closed with one Close($false) call (both branches
            were the same).
      v1.2 - 26-10-21
          * After Quit, the variables holding Office objects are removed and
            the garbage collector run, so Excel exits by itself instead of
            staying until the harness kills it.
          * Reports its Office process to the harness ($env:
            OFFICE_HARNESS_HWND_FILE, "pid:<n>"), so the run is scoped to
            that process and no longer holds the per-host lock throughout.
      v1.1 - 26-10-09
          * Word is closed with Quit([ref]0). Quit($false) threw - Word's Quit
            takes its arguments by reference - so Word stayed running until
            the harness killed it.
      v1.0 - 26-09-29
          * Original version.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $Path,
    [string] $OutDir,
    [string[]] $Form = @()
)

$ErrorActionPreference = 'Stop'

# TypeName is how a COM control says what it is; PowerShell's own GetType()
# answers __ComObject for all of them.
Add-Type -AssemblyName Microsoft.VisualBasic

if (-not (Test-Path -LiteralPath $Path)) { throw "no such file: $Path" }
$Path = (Resolve-Path -LiteralPath $Path).Path
if (-not $OutDir) { $OutDir = Split-Path $Path }
# .NET resolves a relative path against its own current folder, which is not
# PowerShell's location
$OutDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir)
if (-not (Test-Path -LiteralPath $OutDir -PathType Container)) { throw "no such folder: $OutDir" }

# The harnesses set this for their worker; without one, an Office dialog
# raised while the file opens would sit on the desktop with nobody to close it
if (-not $env:OFFICE_HARNESS_HWND_FILE) {
    Write-Warning 'not running under Invoke-ExcelSafely.ps1 / Invoke-WordSafely.ps1: a dialog Office raises will not be closed'
}

$ext = [IO.Path]::GetExtension($Path).ToLowerInvariant()
$isExcel = $ext -in @('.xlsm', '.xlam', '.xls', '.xlsb')

function Get-Prop($object, [string]$name) {
    # Controls do not all carry the same properties: a TextBox has no Caption,
    # an Image no TabIndex. Ask, and report a blank rather than throwing.
    try {
        $v = $object.$name
        if ($null -eq $v) { return '' }
        return [string]$v
    } catch { return '' }
}

function Get-CompProp($component, [string]$name) {
    # A form's own Width/Height/Caption are on the VBComponent's Properties
    # collection, not on the Designer - the Designer carries the controls.
    try {
        foreach ($p in $component.Properties) {
            if ($p.Name -eq $name) { return [string]$p.Value }
        }
    } catch { }
    return ''
}

function Format-Number($value) {
    if ($value -eq '') { return '' }
    # invariant: the twin must read the same on every machine
    return ([double]$value).ToString('0.##', [Globalization.CultureInfo]::InvariantCulture)
}

function Format-Caption([string]$text) {
    # One control, one line: a multi-line caption's breaks are written as \n
    return ($text -replace "`r`n", '\n' -replace "[`r`n]", '\n')
}

# Tell the harness which Office process is this run's (Invoke-ExcelSafely
# 1.6+, Invoke-WordSafely 1.4+): its sweep, abort and kill are then scoped to
# that process alone, and other harness runs need not wait for this one. The
# pid is sent, resolved here from the window handle at once: Word's handle is
# its document window, which can be gone by the harness's next poll.
Add-Type -Namespace FormManifestHarness -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
function Send-HarnessPid($hwnd) {
    [uint32]$id = 0
    [void][FormManifestHarness.Win]::GetWindowThreadProcessId([IntPtr][int64]$hwnd, [ref]$id)
    if ($id -and $env:OFFICE_HARNESS_HWND_FILE) { Add-Content -LiteralPath $env:OFFICE_HARNESS_HWND_FILE -Value "pid:$id" }
}

$app = $null; $doc = $null
try {
    if ($isExcel) {
        $app = New-Object -ComObject Excel.Application
        Send-HarnessPid $app.Hwnd
        $app.Visible = $false; $app.DisplayAlerts = $false
        $app.AutomationSecurity = 3      # msoAutomationSecurityForceDisable: nothing in the file runs
        $doc  = $app.Workbooks.Open($Path, $false, $true)
        $proj = $doc.VBProject
    } else {
        $app = New-Object -ComObject Word.Application
        $app.Visible = $false; $app.DisplayAlerts = 0
        $app.AutomationSecurity = 3      # msoAutomationSecurityForceDisable: nothing in the file runs
        $doc  = $app.Documents.Open($Path, $false, $true)
        # Word has a window handle only once a document is open
        Send-HarnessPid $app.ActiveWindow.Hwnd
        $proj = $doc.VBProject
    }

    $forms = @($proj.VBComponents | Where-Object { $_.Type -eq 3 } | Sort-Object Name)
    $names = @($forms | ForEach-Object { $_.Name })
    # Every name checked before any twin is written
    $missing = @($Form | Where-Object { $names -notcontains $_ })
    if ($missing.Count) { throw ("-Form: the file has no form named {0}. Nothing was written." -f ($missing -join ', ')) }
    if ($Form.Count) { $forms = @($forms | Where-Object { $Form -contains $_.Name }) }

    $written = 0; $same = 0
    foreach ($f in $forms) {
        $d = $f.Designer
        $lines = New-Object System.Collections.ArrayList
        $fw = Get-CompProp $f 'Width'
        $fh = Get-CompProp $f 'Height'
        # W and H are the OUTER size; client is H minus the title bar and
        # borders, 12 and 29.25 pt measured once on Word (see the README)
        $cw = if ($fw -ne '') { Format-Number ([double]$fw - 12) }    else { '' }
        $ch = if ($fh -ne '') { Format-Number ([double]$fh - 29.25) } else { '' }
        [void]$lines.Add(("{0}  [W {1}] [H {2}]  [client {3} x {4}]  [Caption '{5}']" -f `
            $f.Name, (Format-Number $fw), (Format-Number $fh), $cw, $ch,
            (Format-Caption (Get-CompProp $f 'Caption'))))

        # @() outside too: Sort-Object hands back a lone control as itself,
        # and a COM object has no .Count
        $controls = @(@($d.Controls) | Sort-Object { $_.Name })
        if ($controls.Count -eq 0) { [void]$lines.Add("    (no controls)") }
        foreach ($c in $controls) {
            [void]$lines.Add(("    {0,-26} {1,-16} L {2,-8} T {3,-8} W {4,-8} H {5,-8} Tab {6,-4} Vis {7,-6} '{8}'" -f `
                (Get-Prop $c 'Name'),
                ([Microsoft.VisualBasic.Information]::TypeName($c)),
                (Format-Number (Get-Prop $c 'Left')),
                (Format-Number (Get-Prop $c 'Top')),
                (Format-Number (Get-Prop $c 'Width')),
                (Format-Number (Get-Prop $c 'Height')),
                (Get-Prop $c 'TabIndex'),
                (Get-Prop $c 'Visible'),
                (Format-Caption (Get-Prop $c 'Caption'))))
        }

        $text = ($lines -join "`r`n") + "`r`n"
        $out  = Join-Path $OutDir ("{0}.layout.txt" -f $f.Name)
        if ((Test-Path -LiteralPath $out) -and ([IO.File]::ReadAllText($out) -ceq $text)) {
            Write-Output ("same     {0}" -f $out); $same++
            continue
        }
        # Through a temporary file: a throw mid-write must not leave a twin
        # empty, and it is the only readable record of the layout
        $tmp = "$out.tmp"
        [IO.File]::WriteAllText($tmp, $text, [Text.UTF8Encoding]::new($false))
        if ((Get-Item -LiteralPath $tmp).Length -eq 0) { throw "refusing to install an empty twin: $out" }
        Move-Item -LiteralPath $tmp -Destination $out -Force
        Write-Output ("wrote    {0}: {1} control(s)" -f $out, $controls.Count); $written++
    }

    # A twin left for a form the file no longer has: reported, never deleted -
    # it may belong to a form this file was never meant to hold
    if (-not $Form.Count) {
        Get-ChildItem -LiteralPath $OutDir -Filter '*.layout.txt' |
            Where-Object { $names -notcontains ($_.Name -replace '\.layout\.txt$', '') } |
            ForEach-Object { Write-Output ("orphan   {0}: the file has no form of that name" -f $_.FullName) }
    }
    Write-Output ("{0} form(s): {1} written, {2} unchanged" -f $forms.Count, $written, $same)
}
finally {
    if ($doc) { try { $doc.Close($false) } catch { } }
    # [ref]: Word's Quit takes its arguments by reference; Quit($false) throws
    # and leaves Word running until the harness kills it.
    if ($app) { try { if ($isExcel) { $app.Quit() } else { $app.Quit([ref]0) } } catch { } }
    # Excel exits after Quit only once this script holds none of its objects:
    # release every variable that holds one, by name, then collect. Without it
    # Excel stays running until the harness kills it (measured
    # 26-10-21).
    Remove-Variable c, controls, d, f, forms, proj, doc, app -ErrorAction SilentlyContinue
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
