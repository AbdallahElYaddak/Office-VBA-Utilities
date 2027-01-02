"""
vbu.py - comparison engine for the VBA-Utilities repo.

Decides, for each VBA component found in an Office file, whether the file or
the repo holds the newer code - by what the code says, not only by the
version number in its header, and not by the component's name either:
"BoostModule" in an old workbook is Tools_Xl_Boost under a former name.

    python vbu.py scan     FILE...                  parse, version, doc gaps
    python vbu.py compare  A B                      code-only diff of two files
    python vbu.py plan     --staging DIR --mode backup|update [--include N,..]
    python vbu.py apply-backup --staging DIR [--include N,..] [--no-push]
    python vbu.py verify-update --staging DIR       after an update: the file's
                                                    code is now the repo's
    python vbu.py rename-staged --staging DIR --old A --new B
                                                    rename a component before apply-backup
    python vbu.py verdict  --staging DIR --component NAME
                           --verdict older|project-fork|damaged|project --reason TEXT
                           [--module REPO_NAME] [--date YY-MM-DD]
                                                    record a judged copy, so later
                                                    backups and updates know it
    python vbu.py proc     --module REPO_NAME --name PROC
                           (--moved-to [MODULE.]NEW | --removed REASON)
                                                    record where a procedure the module
                                                    no longer has went (manifest
                                                    "renamed" / "removed")
    python vbu.py readme [--check]               regenerate README.md; --check writes
                                                    nothing and fails when it is out of date
    python vbu.py changelog [NAME...] [--write]     archive Change Logs into ChangeLogs/
                                                    and trim headers to their newest 10
    python vbu.py record-seen --history             fingerprint every past version of
                                                    every repo module into "seen" (once)

Code is compared after stripping comments, blank lines, the VB_Name line,
the VBE's "Attribute <variable>.VB_VarHelpID" lines, whitespace runs and
identifier case (the VBE normalises case project-wide,
so a case change is not an edit). Procedures are compared by name, so the
report can say "Foo changed, Bar added" rather than "the files differ".

Files are copied into the repo byte for byte - only the line endings are
normalised to CRLF. The VBE exports in the machine's ANSI codepage (cp1256,
Shift-JIS, ...), so bytes cp1252 does not define are normal and must survive.
cp1252 is used only to read text for analysis.

Author : Abdallah Ali
Version: 1.55

Change Log:
  v1.55 - 27-01-02
    * changelog and backup: a Change Log ends at the next section of the
      banner, the first line back at the "Change Log:" line's indent. It
      ran to the closing banner rule, so a licence notice placed after
      the log was archived as part of its oldest entry. A log whose own
      entries sit at that indent still runs to the banner rule.
  v1.54 - 27-01-01
    * The README's template is scripts/readme_template.md (it was a string
      here), so the public repository has its own.
    * vba_lint.py is the one beside this script, and the scratch folder is
      VBU_SCRATCH, or the one named in scripts/scratch_folder.txt, or
      the system's temp folder.
  v1.53 - 26-12-31
      * changelog: names a header entry that grew after it was archived.
        It printed "in order" and the archive stayed short (Tools_Http 1.4).
        An entry is named when it has more points than its archive entry and
        fewer than half the words of one point are there. --write does not
        fill it in: the point is added to the archive by hand.
  v1.52 - 26-12-30
      * readme --check: compares README.md with what readme would write,
        prints the lines that differ and exits 1; writes nothing. CI runs it.
      * README template: the row for check_form_twins.py and
        check_version_bump.py, which was only in README.md, so the next
        readme or backup would have deleted it.
  v1.51 - 26-12-30
      * README template: the Layout table lists scripts/run_ci.py.
  v1.50 - 26-12-26
      * A name listed under "Project supplies:" no longer reads as a use of
        the standard module here that happens to define it
        (Tools_RibbonRefresh "uses Tools_RibbonXml"). A call written
        Module.Name is still reported, and so is any name not listed.
  v1.49 - 26-12-26
      * dependency_warnings also reports a name the code uses from a
        standard module that the module's entry leaves out. A name counts
        as listed anywhere in the entry, a note included; `HK_*` covers
        the names it matches, and an enum's name covers its members. Same
        rule as check_vba.py. test_vbu.py fails
        when a repo module leaves one out.
      * A module's own enum member no longer reads as a use of another
        module's (lsAll: Tools_Log "uses Tools_Xl_Links").
      * The check collects each module's public names once, not once per
        word: 98 modules took over a minute.
  v1.48 - 26-12-12
      * README template: vba_rules_hook.py and Compare-StandingScripts.ps1
        left the Layout table; both moved to the AI-Config repo (the hook
        as skill_gate_hook.py).
  v1.47 - 26-12-01
      * By-name check, second pass: every form now has a test, and the
        forms 1.46 missed are read. A bare Run "Name" (Excel only: in Word
        it does not compile; skipped
        in a module that declares its own Run); KeyBindings.Add's Command
        by position (1.46 read it only when named); OnUndo and OnRepeat;
        Access's Eval("Name()"); ExecuteExcel4Macro "RUN(""Name"")";
        Excel's older OnCalculate, OnData, OnDoubleClick, OnEntry,
        OnSheetActivate, OnSheetDeactivate and OnWindow properties; an
        Access event property set to "=Name()" (a bare name there is an
        Access macro object and "[Event Procedure]" the form's handler:
        neither is a use); a MACROBUTTON field written by code, in any
        string or through Fields.Add of type wdFieldMacroButton (51).
      * Evaluate reads a Const or a parameter too, not only a literal. A
        name in a formula (Evaluate, Eval, "=Name()") that no module defines
        is not warned: it may be a worksheet or Access function.
      * Excel's [Name()] needs no rule: the ordinary check sees the name.
      * CallByName(Object, "Member", ...) reaches a member of an object, never
        a standard module, so it adds no dependency. When the object is an
        instance of a class here (Me in a class, or a variable or parameter
        As <Class> / As New <Class>), the member must be a Public or unscoped
        procedure or a Public variable; Private and Friend ones fail with
        error 438. Otherwise it
        is warned: "CallByName asks X for "M", which X has no Public member
        of". A form counts too (Me in a form, a variable As <Form>, or the
        form's own name) when its layout twin <form>.layout.txt names its
        controls: the member may then also be a control or a built-in
        UserForm member (BN_USERFORM_MEMBERS, measured). A class that uses Implements, a form
        without a twin and As Object are not checked.
  v1.46 - 26-12-01
      * Dependencies check: a procedure run by name counts as a use of its
        module - Application.Run (any X.Run but a shell's), OnTime,
        OnAction, OnKey, MacroOptions, KeyBindings.Add and
        Evaluate("Proc()"). The name is followed back to a string literal
        or a Const (A & B of those too), through variables and through
        parameters that pass it on (frmMsgBox.Display's OnClose), and
        resolved to a Sub or Function of a standard module, of any scope.
        Listed as "- Module: Proc" or "- Optional: Module" it is fine; a
        hook named under "Project supplies:" is not a use. A name no
        component defines, and that the section does not name, is
        warned: "runs "X" by name (...), and no standard module here
        defines it". A name built at run time is not followed. The same
        rules as check_vba.py.
  v1.45 - 26-11-26
      * README template: the Layout table names each form's layout twin
        (<form>.layout.txt, Export-FormManifest.ps1 2.0) instead of
        FormLayouts.txt.
  v1.44 - 26-11-21
      * changelog no longer prints "in order" for a module it fails. A
        pointer-line repair is now a note ("pointer line added", "reworded",
        "kept once (was N)", "moved to the end of the Change Log"), and any
        other rewrite says "Change Log layout rewritten". CI run 44429383304
        failed with every module "in order": XlTable and XlTableColumn
        lacked the pointer line.
      * README: the CI paragraph lists the pointer-line checks.
  v1.43 - 26-11-17
      * Pending.csv keeps its rows. The column "State" is now "Came in as"
        (prepared for promotion / held by a backup plan / as exported), and
        a new "State" column says where the review stands: empty (waiting),
        "looking" (a session has started on it) or "Done" (the component
        left Pending/; the outcome is in "Next step"). A finished row is
        neither removed nor re-ranked.
      * apply-backup writes the new columns, and puts a new row before the
        first row of a later tier that is not Done (after the last row that
        is not Done when there is none). A new row is the one thing
        that renumbers the ranks. It refuses a Pending.csv whose header is
        not the one it writes, instead of misplacing the cells.
  v1.42 - 26-11-13
      * apply-backup sets a held copy of a library module aside in Pending/
        instead of parking it in _conflicts/: the file as exported, a
        <name>.txt of notes (source, status, what the plan said, how to see
        the code differences) and a row in Pending.csv - tier 1 when the
        copy has procedures the library lacks, tier 4 otherwise, after the
        last row of that tier, ranks renumbered. A name already taken there
        becomes "<Name> (<source file>)". It prints "PENDING:" lines, and
        commits Pending/ with the backup (or alone, when nothing was taken).
      * Only a copy of a library module goes there - one matched by name,
        former name or content. A component that merely resembles a module
        may be a project's own code, which is not this repo's to keep: it
        is still parked in _conflicts/, local and git-ignored.
  v1.41 - 26-11-13
      * Backup plan reads Pending/ (components set aside for review), to
        report only: nothing is matched to it, taken from it or updated
        from it. A component the plan cannot settle (conflict, warn,
        review) that Pending/ already holds whole is [pend] - "already set
        aside in Pending/<file>" - and is neither parked nor asked about
        again. Whole means the same code, or every procedure with the same
        code (two components merged into one file); a component with no
        code at all only matches a file with the very same lines. One held
        in part gets a "partly in Pending/<file> (n of m procedures the
        same)" line. Until now Pending/ was invisible: 49 components of
        one workbook, exported there three weeks earlier, read as not in
        the repo.
      * "also in the repo" names Pending files too, as Pending/<file>.
  v1.40 - 26-11-13
      * Backup plan: a copy that would be taken (or is waiting only for
        documentation or a version bump) while it still holds procedures
        the manifest says the repo moved or removed is held as [STRP]
        (needs-strip), naming them. A taken copy goes into the repo whole,
        so until now it put those procedures back. apply-backup holds it
        (HELD, exit 2) until they are out of the staged copy; the next plan
        then decides it as usual.
  v1.39 - 26-11-13
      * Backup plan: a procedure the manifest says was moved or removed is
        no addition of the file's. The copy's relation to the repo is read
        without them, so a copy whose only extra procedures are those is
        "behind the repo" and asks for nothing. Until now it read "file
        adds to the repo code" and asked for documentation or a bump, and
        applying that would have put the procedures back.
      * Such a copy with a HIGHER version than the repo's is a warning
        ("higher version, but its only additions are procedures the repo
        moved or removed"), not taken.
      * code_diff takes the settled procedure keys to leave out.
  v1.38 - 26-11-13
      * Backup plan: a procedure only the file's copy has is no longer
        listed as "only in file" when the manifest already says where it
        went. It is listed as "moved in the repo: Old -> Module.New"
        ("renamed", when the target exists) or "removed in the repo on
        purpose: Name (reason)" ("removed"). Tools_FileFolder's FileExists
        was shown as only in the file although "renamed" sends it to
        Tools_FileSystem. The decision itself still goes by the whole diff.
      * Backup plan: for a procedure that is still only in the file, "also
        in the repo: Name in Module (same code | code differs)" names every
        other repo module holding a procedure of that name. A hint only.
      * Backup plan's decision table has an "Elsewhere in the repo" column
        holding the three.
      * New command "proc": records one procedure of a repo module as moved
        (--moved-to [Module.]New, into "renamed") or removed (--removed
        REASON, into "removed"), so manifest.json is not edited by hand. It
        refuses a procedure the module still has, a target that does not
        exist, and a Private target in another module.
  v1.37 - 26-11-05
      * README: CI runs "vbu.py changelog" on every pull request, and how
        to fix a header it fails. No code changed.
  v1.36 - 26-10-24
      * git_revisions keeps merge commits (git log -m, each hash once): a
        past version that exists only in a merge is now found, so a copy
        equal to it reads as behind the repo, not as edits at a lower
        version. One project's Tools_Arrays 4.1 was
        reported [WARN] against the repo's 4.3. record-seen --history now
        also fingerprints such versions.
  v1.35 - 26-10-24
      * A one-line procedure ("Private Sub EntryPoint(): End Sub", or with
        a body or a trailing comment) ends on its line. Until now it stayed
        open to the next line starting "End Sub/Function/Property" and took
        the procedures in between with it: LibTimers read as 3 procedures
        of 5 (GetTimerProc lost, so SafeTimer's "LibTimers" dependency was
        reported unused); Pending CalendarForm 22 of 190, CtrlEvent 7 of 20.
        A string holding ": End Sub" or a named argument (Prompt:="x")
        splits nothing.
      * A one-line procedure's header is its first statement, so its return
        type reads right (Property Get X() As String: ... -> String).
      * A one-line Enum ("Public Enum LongPtr: [_]: End Enum") ends on its
        line: the members of a later Private Enum were listed as public.
      * Fingerprints read as before (Component._fingerprint_reading): over
        the repo's 127 modules no fingerprint changed, so every verdict and
        "seen" entry still matches its copy.
  v1.34 - 26-10-24
      * Backup plan: each review component is marked by its ties to the
        file's own code: cand, near, ???? or data. The plan ends with a
        table of them all, with their ties, the candidates they go with,
        how many project components use them, and the library modules
        that use or name them. One project's frmETRcalendar, UserForm_Calendar
        and CalendarButtons sat unread among about 90 [????] lines.
      * A line label (Cleanup:) is a name the component defines, so a
        GoTo Cleanup is no use of another module's Cleanup.
  v1.33 - 26-10-23
      * A procedure moved to another module under a new name (manifest
        "renamed": {"PrintTimer": "Tools_Log.LogLap"}) has its bare calls
        rewritten too: PrintTimer "x" -> LogLap "x". Until now only the
        qualified ones were (Tools_Boost.PrintTimer -> Tools_Log.LogLap), on
        v1.9's rule that a bare call reaches the new home by itself - true
        only when the name stays, so the updated file stopped compiling. A
        same-name move still leaves bare calls alone.
      * A bare name is never rewritten in a component that defines a
        procedure of that name itself (renames, moves and superseded
        modules' renames alike): there it is the component's own. The
        plan warns "bare X left alone: this component defines its own X".
  v1.32 - 26-10-21
      * A deprecated module split up - its procedures moved to several
        modules (manifest "renamed" to different targets, "supersedes"
        under one of them) - now updates right: a call Old.X goes to X's
        own new module (moves are rewritten before module renames), every
        target module is added (also when the file already has the
        successor and Old is only removed), and moves count whether or not
        the deprecated copy still holds the code. "because" names the
        module the procedures moved out of.
  v1.31 - 26-10-21
      * The docstring's v1.2 entry escapes its backslashes, so Python no
        longer warns "invalid escape sequence" when it compiles vbu.py.
  v1.30 - 26-10-21
      * The short-lived folders for linting, old revisions and record-seen
        are made under the scratch folder (created if missing),
        no longer under %TEMP%.
  v1.29 - 26-10-19
      * Update plan: when a module coming in changes the header of a
        Public procedure the rest of the file calls, a warning names the
        change and the callers (a string labelling the caller's own
        namesake, or a bare one naming a class or form member, is no
        caller) - a return type, Sub <-> Function, a
        parameter removed or added as required, a parameter's position,
        type, Optional or ByRef. No As is Variant, so leaving out
        "As Variant" is no change. Such a change compiles or fails at the
        call, and can be silent: a String caller of a Function that now
        returns Empty gets "".
      * manifest.json "breaking": a module's list of {"proc", "since",
        "note"} - a change in behaviour no header shows. An update that
        brings a file from below "since" to at least it prints the note
        when the file calls the procedure.
  v1.28 - 26-10-19
      * README template: the Layout table lists scripts/harness/, the VBA
        tools and Compare-StandingScripts.ps1, and says this repo holds
        the master copy of those standing scripts.
  v1.27 - 26-10-12
      * Change Log archive. A module's header keeps its newest LOG_KEEP
        (10) entries, written short; ChangeLogs/<Module>.txt holds every
        entry in full, newest first, and the header ends with a pointer
        line naming it. apply-backup adds each incoming entry the archive
        lacks, word for word, leaves an archived entry's wording alone,
        trims the header, and takes the archive of a module coming in under
        a new name along. For a version the repo's header already holds,
        the repo's wording is kept, so a backup from a file that predates
        the short wording does not bring the long one back.
      * vbu.py changelog [NAME...] [--write]: the same over the repo's own
        modules; without --write it reports and exits 1 when anything is
        out of order.
      * A Change Log entry is a version at the entry indent (up to five
        spaces after the apostrophe); a deeper line that starts with a
        version - "v2.4's m_Creating ..." in Tools_Log - continues the
        entry above. changelog_top() read only the first entry, so it was
        right before, but the archive needs every entry.
      * The copy of an incoming module is byte for byte except for that
        pointer line and the trimmed entries.
      * README: a "Versions and Change Logs" section (the major/minor rule
        and the archive) and the ChangeLogs/ row in Layout.
  v1.26 - 26-10-11
      * Backup plan: a copy whose code differs from the repo's, at a version
        that is not higher, is first checked against what the repo has
        held before (provenance: the "seen" fingerprints, then the Git
        history). A copy equal to a past repo version is "behind the repo"
        (action none), not "edits made without a version bump?" (warn),
        "needs-bump" or a conflict. One project's Tools_FileFolder 3.9 - the
        repo's own 3.9 - was flagged that way next to the repo's 3.10.
      * record-seen --history: fingerprints every version of every repo
        module that its Git history holds (git log --follow) into the
        manifest's "seen", from "repo history <hash>", dated by the commit.
        Run once; later commits are still found through the Git history.
        provenance names such an entry as the repo's own code.
  v1.25 - 26-10-11
      * A manifest "renamed" entry of a class or a form is a renamed
        member of an instance, so an update now rewrites the calls
        that reach it - frmX.Old, pb.Old where pb is declared As frmX
        (Dim, Static, Private, Public or a parameter; As New too), and
        .Old inside a With frmX / With pb / With New frmX block, the
        innermost With deciding (rewrite_instance_members). A .Old under
        a With on a plain name it cannot place is listed as a warning.
        A variable held As Object is not followed.
      * A bare Old in another component is no longer rewritten for a
        class or form member: there it is not the member, and for a
        Reset it is VBA's own statement. Standard modules are unchanged.
        Likewise a manifest "removed" member of a class or form counts as
        still called only through frmX.Old, a typed variable or a With -
        one project's own CCName variables held frmTimePicker back - and a
        string is flagged only when it names the member whole (CallByName),
        not for every "reset" in a log message.
  v1.24 - 26-10-10
      * A deprecated module (Modules/Deprecated/) is matched by its name or a
        former name only, never by content. It is kept so a file still
        holding it is recognised and moves to its successor; as a content
        candidate it only competes with that successor. One project's
        Tools_WordBoost matched Tools_Xl_Boost 80% and Tools_Boost 73%, so
        it was "ambiguous" and held, though Tools_Xl_Boost is superseded by
        Tools_Boost: now it maps to Tools_Boost alone.
  v1.23 - 26-10-10
      * A banner's name line may read Module:, Class: or Form: - and the
        forms already in use, Class Module: and UserForm: - so a form or a
        class is no longer reported as "banner lacks Module". The check
        that the name matches the component reads whichever is there.
  v1.22 - 26-10-10
      * A judged component keeps its verdict after vbu's own rewrites. A
        verdict is keyed on the code's fingerprint, and an update's
        rewrites - renamed enum members (LogLevel Error -> llError), renamed
        or moved procedures (manifest "renamed"), renamed modules
        ("aliases") - changed it, so the next update lost the verdict:
        one project's UserFormStyler ("a project's own variant") was planned as
        a replacement by the library's, and Tools_WordBoost was held.
        find_verdict_carried() now tries the fingerprint as it is, then
        with those rewrites undone (reverse_renames: every new name back to
        its old one, outside string literals; one variant per former name
        of a module, at most 64). Only an exact SHA-1 match counts, and the
        report says the verdict was carried. A copy edited by hand as well
        still loses its verdict - it is not the code that was judged.
  v1.21 - 26-10-10
      * Renamed enum members (manifest "members") are judged per procedure.
        A name the component declares used to block the rewrite in the
        whole component: one function's local variable Info stopped every
        WriteLog Info in one project's Globals_SearchHelpers, and one
        procedure's parameter Success a frmMsgBox.Display style in another
        procedure of Docs_Planning - silently, and the update then failed
        its compile. member_scopes() reads the component's code lines: its
        own names are the module-level ones (procedures, declarations, enum
        and Type names and enum members) plus, on each line, the parameters
        and Dim/Static/ReDim/Const locals of the procedure the line is in.
        rewrite_members() works it out itself; the update plan no longer
        passes defined_names(), and the own argument is only extra names.
      * A name in a rewrite position - a bare argument the manifest names,
        or "As Enum = Name" - that is left alone because the code declares
        it there is now reported ("... is declared here - left alone"),
        not passed over in silence.
      * "Attribute <variable>.VB_VarHelpID = -1" lines are ignored when a
        component is compared. The VBE writes one on export for every
        WithEvents variable, so a hand-written repo file without it no
        longer compares as "declarations differ" with the exported file -
        one project's verify failed on CtrlEvent's mListView that way.
        The fingerprint still includes them (Component.decls_fp), so every
        verdict and history entry recorded before keeps matching its copy:
        without that, one form's "project's own variant" verdict was
        lost and it showed as a conflict.
  v1.20 - 26-10-10
      * A procedure that is a Sub on one side and a Function of the same
        name on the other (code_diff, kind_changes) is changed, not "only
        in file" and "only in repo": an update no longer holds a module for
        losing it. code_diff carries the pairs in "kind_changed"; the report
        shows them as changed, "sub zipfiles (function in the repo)". A
        Property is never paired. Tools_Zip (ZipFiles, ZipFolders) and
        Tools_RibbonLocate (FindRibbonElementIAccessible) were held so.
      * manifest.json "removed": a module's procedures the repo dropped on
        purpose, name -> reason. An update no longer counts one the file's
        copy still holds as a loss, and says so ("removed in the repo on
        purpose: ...") - unless another of the file's components still
        reaches it (file_callers): a bare call in a component that does
        not define the name itself, a call qualified by the module's name,
        or a string literal that as a whole names it (names_proc) - "Proc",
        "Module.Proc", "Project.Module.Proc", optionally after "Book.xlsm!"
        or "'Book.xlsm'!", Module being the file's, the repo's or a former
        name; case-insensitive, trimmed. A string that only contains the
        word ("Error setting test mode") is no call. Limitation: a name
        built by concatenation ("Tools_X." & name) is not caught. Then the
        module stays held, with the callers named. The word-match string
        check for Private procedures is unchanged.
      * Update plan: when an incoming module's "renamed" moves procedures
        to a module the file does not have and does not get, that module
        is added as a dependency ("because Tools_Utilities moved GetAsHTML
        there"), with what it needs in turn. The file's calls were already
        rewritten to reach it there, and the compile failed without it.
        When the file keeps its own copy of that module (held, judged, in
        conflict) and the copy lacks a moved procedure, the moving module is
        held back instead, as v1.7 holds a replacement that needs a newer
        kept module: "needs Tools_Wd_Utilities.GetAsHTML, which the file's
        own Tools_Wd_Utilities lacks - update or back up Tools_Wd_Utilities
        first". A kept copy that has every moved procedure holds nothing.
  v1.19 - 26-10-09
      * A property's PROC_NAME label is its own only as "Name [Let]" (Get,
        Set the same), the one property form; "Name_Let" no longer is.
  v1.18 - 26-10-09
      * A Private procedure only the file has is still a loss when another
        component's string names it - but no longer when that string is a
        PROC_NAME constant inside the procedure it names: that is a log
        label, not a call. A property's label counts as its own in the
        forms "Name [Let]" and "Name_Let" too (Get, Set the same). A
        PROC_NAME in a procedure of another name (a copied label) or at
        module level still counts. Tools_FileFolder's own GetFileName label
        held CtrlEvents, whose Private GetFileName it has nothing to do with.
  v1.17 - 26-10-09
      * A Private procedure only the file has is no longer a loss in a class
        or a form's code either, as v1.8 made it for standard modules: only
        the component calls it, and it is replaced with it. The same
        exceptions hold (an event or Auto_ procedure, a name in another
        component's string), and in a class or form so does any Private
        name with "_" - a WithEvents or control handler (mListView_ItemCheck)
        or an Implements member is called from outside. CtrlEvents was held
        for its Private GetFileName, called only from inside CtrlEvents.
  v1.16 - 26-10-09
      * Verdict "project": a project's own component that is no library
        module's copy, though it may partly resemble one. Kept in a
        top-level "verdicts" list in manifest.json, by fingerprint, with
        the component's name. A backup reports it as judged and neither
        takes nor parks it; an update leaves it alone. The verdict command
        records one with --verdict project and no --module.
  v1.15 - 26-10-09
      * manifest.json "verdicts": copies a review judged and declined, by
        fingerprint - {sha1, verdict, repo_version, date, from, reason},
        verdict one of "older", "project-fork", "damaged". "seen" records
        only copies a backup took, so a declined copy came back as the same
        conflict at every backup of a file that still held it.
      * Backup plan: a component whose code matches a verdict - under any
        module, so a copy that maps to several modules or to none is known
        too - is reported as judged ([judg]) with the verdict, and
        apply-backup leaves it alone: not taken, not parked in _conflicts.
      * Update plan: an "older" or "damaged" copy that maps to the verdict's
        module is replaced, as a "seen" fingerprint lets it be, and also when
        its version is not lower - unless the file has procedures only it
        holds that something may still call: those keep it held, as before.
        A "project-fork" copy, or one that does not map to the verdict's
        module unambiguously, is kept and reported as judged.
      * verdict command: records one verdict from a backup's staging folder -
        the untouched fingerprint from fingerprints.json, the repo module by
        name, alias or content (or --module), and that module's version,
        looked for in Modules/, Modules/Deprecated/ and Pending/.
      * save_manifest writes through a temporary file.
  v1.14 - 26-10-09
      * similarity() ignores boilerplate procedures every library module may
        carry (BOILERPLATE_PROCS: the private LogIt). A small new module
        whose only procedure in common with a repo module was LogIt -
        Tools_RibbonLocate against Tools_Application, 38% - was parked as a
        conflict ("partly resembles") instead of being added as new.
  v1.13 - 26-09-29
      * manifest.json "members": a module's renamed enum members, e.g.
        Tools_Log {"LogLevel": {"renamed": {"Error": "llError"},
        "bare": ["WriteLog:1", "WriteLog:LogLevel"]}}. An update that
        brings the module in, or finds it already up to date, rewrites the
        rest of the file's code where the old name certainly means the
        member (not where the file keeps an older copy): Enum.Old, a parameter
        default "As Enum = Old", and a bare Old in an argument named by
        "bare" - "Proc:N" is the Nth argument of Proc (bare, or qualified
        by the owning module), "Q.Proc:N" only of Q.Proc, "Proc:Name"
        the named argument Name:=. Statements are read whole, across
        " _" continuations. A name the component defines itself is never
        rewritten. Any other bare use of an old name is listed as a
        warning and left alone - but not a VBA keyword (a bare Error is
        VBA's own function), a statement's first word, a call's name, or a
        name after "." or "As".
  v1.12 - 26-09-27
      * Dependencies: "- Indirectly: <Module> (through <component>)" names
        a component this one needs only through another it calls - listed
        for people, not reported as unused. Calling it directly is still
        reported, as "listed Indirectly but called directly".
  v1.11.1 - 26-09-27
      * Docstring example follows the rename of Tools_Boost_Excel to
        Tools_Xl_Boost (and Tools_Boost_Word to Tools_Wd_Boost). The v1.5
        entry below keeps the names of its day. No code changed.
      * test_vbu: a file still holding a renamed deprecated module under
        its old name is matched through the alias, replaced by the
        successor, and its calls through the old name rewritten.
  v1.11 - 26-09-27
      * Naming rule: a Tools_ module whose Host is a single application is
        named Tools_<Xl|Wd|Ac|Pp|Ol>_<Name> (the applications' own constant
        prefixes), and a module carrying one of those codes has the matching
        Host. A mismatch is a documentation gap; modules in
        Modules/Deprecated/ are exempt.
  v1.10 - 26-09-27
      * Component names are limited to 24 characters (NAME_LIMIT): a longer
        one is a documentation gap, so a backup holds it until renamed.
        rename-staged renames a component in a backup's staging folder
        (file, .frx, VB_Name, components.json, untouched fingerprint); on
        apply the old name is recorded as an alias, so files still using
        it update cleanly.
  v1.9 - 26-09-27
      * manifest.json "renamed": a module's procedures that were renamed
        ("GetFolder": "GetFolderContents") or moved to another module
        ("FileExists": "Tools_FileSystem.FileExists"). An update no longer
        counts them as lost when the target exists, and rewrites the rest
        of the file's calls: bare and Module-qualified for a rename, the
        Module-qualified ones for a move (a bare call reaches the new home
        by itself). Strings naming them are flagged.
      * Update plan warns when an incoming or added module defines a Public
        name a kept component also defines: an unqualified call to it from a
        third module is ambiguous and the project will not compile.
  v1.8 - 26-09-27
      * Provenance: a backup records a fingerprint of each component's
        code as it was in the file (staging fingerprints.json, written by
        the first plan, before any documentation or fix), under "seen" in
        manifest.json. An update that cannot order two copies by version
        replaces the file's copy when its fingerprint is on record, or when
        its code equals an earlier Git revision of the repo module.
      * A procedure only the file has is no longer a loss when it is
        Private, in a standard module, not an event or Auto_ procedure,
        and not named in any string in the file (Application.Run reaches
        Private procedures - the module's own strings, such as its PROC_NAME
        constants, do not count): its only callers are replaced with it.
  v1.7 - 26-09-27
      * Update plan: a replacement whose incoming code needs a newer copy
        of a module the file keeps (skipped or conflicting) is held back -
        a bare call or a Module.Member one -
        with the reason, and the plan redone without it. It used to add
        the repo's copy as a dependency beside the kept one; Apply then
        skipped the add, the compile failed and the update was undone.
      * Update and backup reports end with a decision table for every
        held module: versions, why, the procedures only in the file,
        only in the repo, and differing, and what would unblock it.
  v1.6 - 26-09-27
      * Platforms is a required banner field, directly under Version:
        "Windows", "Mac" or both, with notes in brackets. scan and the
        backup plan warn when a module claims Mac outright (no "partly",
        no "untested") yet calls a Windows DLL or a Windows-only COM class
        and has no #If Mac branch at all.
  v1.5 - 26-09-27
      * Modules/Deprecated: read with the rest, each component marked
        deprecated; a backup of one writes back into Deprecated/.
      * manifest.json "supersedes": a module names the deprecated ones it
        replaces, with any procedure renames. Updating a file that holds a
        deprecated module brings in the successor instead - the first
        such module is replaced by it, any further one removed - and the
        rest of the file's calls are rewritten (WrdBoost -> Boost,
        Tools_Boost_Word.WrdBoost -> Tools_Boost.Boost). A deprecated copy
        with code the repo lacks is still skipped: back it up first.
      * verify-update checks that removed components are gone.
      * README lists deprecated modules apart, with their successor.
  v1.4 - 26-09-26
      * Dependencies: "- Optional: <Module> (...)" names a component used
        when present through Application.Run - not reported as unused, and
        not required.
      * Dependencies check: a Type block's member names no longer count as
        uses. Tools_FileSystem's FolderItem.Created was reported as a use of
        WebHelpers' WebStatusCode member Created.
  v1.3 - 26-09-25
      * apply-backup linted the incoming copy as <name>.frm.incoming, so the
        extension-based checks never ran: not the class header check on a
        .cls, not the Attribute check on a .frm. It now lints a copy under
        the module's real file name in a scratch folder, with the form's
        .frx beside it, so vba_lint sees what the repo will hold.
  v1.2 - 26-09-24
      * apply-backup copied modules into Modules\\ and _conflicts\\ through a
        cp1252 decode/encode, so every byte cp1252 leaves undefined (0x81,
        0x8D, 0x8F, 0x90, 0x9D) came out as "?". The copy now goes through
        read_raw (latin-1, one character per byte) and write_text encodes
        latin-1 strictly: the file's bytes are kept exactly, only line
        endings change.
      * Component.undefined_bytes counts those bytes; scan, the backup plan
        and the update plan warn when a module has any, since the text
        analysis sees each one as an unknown character.
      * test_vbu.py: round-trip and apply-backup tests with 0x81 bytes.
      * codelines/*.txt is read as UTF-8, which workers/Export.ps1 now
        writes: cp1252 had turned non-Latin text into "?", so a rename's
        reference edit on such a line never matched and was skipped.
        workers/Apply.ps1 reads a form's code for AddFromString in the
        machine's ANSI codepage, as VBComponents.Import reads the file.
  v1.1 - 26-09-24
      * Dependencies is a required banner section in every module; the
        section is parsed and compared with what the code calls - a
        mismatch is a warning (scan and backup plan), never a hold.
      * Utility modules must carry exactly "' Library: VBA-Utilities";
        a component carrying it is backed up automatically, whatever its
        name.
  v1.0 - 26-09-24
      * Original version
"""
import argparse
import datetime
import difflib
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
MODULES = os.path.join(REPO, "Modules")
MANIFEST = os.path.join(REPO, "manifest.json")
CHANGELOGS = os.path.join(REPO, "ChangeLogs")
CONFLICTS = os.path.join(REPO, "_conflicts")
LINT = os.path.join(REPO, "scripts", "vba_lint.py")
README_TEMPLATE = os.path.join(REPO, "scripts", "readme_template.md")


def scratch_root():
    """Where scratch folders go: VBU_SCRATCH, else the folder named in
    scripts/scratch_folder.txt when its drive is here, else the temp folder."""
    if os.environ.get("VBU_SCRATCH"):
        return os.environ["VBU_SCRATCH"]
    named = os.path.join(REPO, "scripts", "scratch_folder.txt")
    if os.path.isfile(named):
        with io.open(named, "r", encoding="utf-8") as f:
            folder = f.read().strip()
        if folder and os.path.isdir(os.path.splitdrive(folder)[0] + os.sep):
            return folder
    return os.path.join(tempfile.gettempdir(), "vbu")


SCRATCH = scratch_root()


def scratch_dir(prefix):
    """A new empty folder under SCRATCH (created if missing); the caller removes it."""
    os.makedirs(SCRATCH, exist_ok=True)
    return tempfile.mkdtemp(prefix=prefix, dir=SCRATCH)

ENC = "cp1252"
AUTHOR = "Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)"
PREFIXES = ("Tools_",)
LIBRARY_LINE = "' Library: VBA-Utilities"
# The banner's name line: Module:, Class: or Form: (Class Module: and
# UserForm: are the forms already in use)
BANNER_NAME_RE = re.compile(r"^'\s*(Module|Class(?:\s+Module)?|Form|UserForm)\s*:\s*(\w+)",
                            re.I | re.M)
NAME_LIMIT = 24          # component names; VBA allows 31, tools need room for a suffix
# Tools_ modules for a single host: Tools_<code>_<Name>, the host's own constant prefix
HOST_CODES = {"excel": "Xl", "word": "Wd", "access": "Ac", "powerpoint": "Pp", "outlook": "Ol"}
DEP_KEYS = ("reference", "host", "project supplies", "optional", "indirectly")
# manifest "verdicts": the first three under a module, "project" in the top-level list
VERDICTS = ("older", "project-fork", "damaged", "project")
CAND_NEAR = 3            # a review component tied to project code by at most this many names is "near"

# VBComponent.Type
T_STD, T_CLASS, T_FORM, T_DOC = 1, 2, 3, 100
TYPE_NAMES = {T_STD: "module", T_CLASS: "class", T_FORM: "form", T_DOC: "document"}
EXT = {T_STD: ".bas", T_CLASS: ".cls", T_FORM: ".frm", T_DOC: ".cls"}

PROC_RE = re.compile(
    r"^(?:(public|private|friend)\s+)?(?:static\s+)?"
    r"(sub|function|property\s+(?:get|let|set))\s+(\w+)", re.I)
PROC_END_RE = re.compile(r"^end\s+(sub|function|property)\b", re.I)
ENUM_END_RE = re.compile(r"^end\s+enum\b", re.I)
VERSION_RE = re.compile(r"^'\s*Version\s*:\s*v?(\d+(?:\.\d+)*)", re.I)
# A Change Log entry starts at a shallow indent; a deeper line that happens to
# begin with a version ("v2.4's m_Creating ...") continues the entry above
LOG_ENTRY_RE = re.compile(r"^\s*'\s{0,5}v(\d+(?:\.\d+)*)\b", re.I)
LOG_HEAD_RE = re.compile(r"^\s*'\s*Change Log\b", re.I)
LOG_POINTER = "'   Full wording and older entries: ChangeLogs/%s.txt (VBA-Utilities repo)"
LOG_POINTER_RE = re.compile(r"^\s*'\s*Full wording and older entries\s*:", re.I)
ARCHIVE_ENTRY_RE = re.compile(r"^v(\d+(?:\.\d+)*)\b", re.I)
LOG_KEEP = 10            # Change Log entries a module header keeps; the rest are archived
LOG_POINT_SHARE = 0.5    # a header point with fewer of its words in the archive entry is missing there
LOG_COMMON_WORDS = frozenset(
    "added after also before been changed code each from function have instead into module "
    "only other removed renamed same than that their they this were when which with".split())
ATTR_RE = re.compile(r"^\s*Attribute\s+", re.I)
VARHELPID_RE = re.compile(r"^\s*Attribute\s+\w+\.VB_VarHelpID\s*=", re.I)

# Words that can never mean "this code calls that repo module", even when a
# repo module happens to declare them (Tools_Log's enum has a member Error).
KEYWORDS = set("""
and as boolean byref byte byval call case close const currency date debug
decimal declare dim do double each else elseif empty end enum eqv erase error
event exit false for friend function get global gosub goto if imp implements
in input integer is let lib like line local lock long loop lset me mod new next
not nothing null object on open option optional or paramarray preserve print
private property ptrsafe public put raiseevent redim rem resume return rset
seek select set single static step stop string sub then to true type typeof
until variant wend while with withevents write xor longptr longlong
""".split())

EVENT_PROCS = re.compile(
    r"^(class_(initialize|terminate)|userform_\w+|workbook_\w+|worksheet_\w+|"
    r"document_\w+|app_\w+)$", re.I)


# =========================================================================
# Parsing
# =========================================================================

def _read_bytes(path):
    with io.open(path, "rb") as f:
        raw = f.read()
    if raw.startswith(b"\xef\xbb\xbf"):
        raw = raw[3:]
    return raw


def read_text(path):
    """For analysis only. A byte cp1252 leaves undefined becomes U+FFFD, so
    never write this text back out - use read_raw for that."""
    return _read_bytes(path).decode(ENC, errors="replace")


def read_raw(path):
    """The file's bytes as text, one character per byte (latin-1), for
    copying a module unchanged. ASCII edits such as the VB_Name line are safe."""
    return _read_bytes(path).decode("latin-1")


def write_text(path, text):
    """Always CRLF, bytes otherwise as read_raw gave them. The encode is
    strict: text from read_text would raise here rather than lose bytes."""
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
    with io.open(path, "wb") as f:
        f.write(text.encode("latin-1"))


def undefined_bytes_warning(comp, where=""):
    """where: "file" / "repo" when both copies of one module can be reported."""
    n = comp.undefined_bytes
    if not n:
        return None
    return (("%s " % where if where else "") + "%s has %d byte(s) cp1252 does not define (0x81/8D/8F/90/9D - exported "
            "under another codepage?). The file is stored byte for byte, but the "
            "comparison reads each as an unknown character" % (comp.name, n))


def split_comment(line):
    """(code, comment) - the first apostrophe outside a string starts a comment."""
    in_str = False
    for i, ch in enumerate(line):
        if ch == '"':
            in_str = not in_str
        elif ch == "'" and not in_str:
            return line[:i], line[i:]
    s = line.strip()
    if s[:4].lower() == "rem " or s.lower() == "rem":
        return "", line
    return line, ""


def statements(code):
    """A logical line split at its ':' statement separators - not inside a
    string literal, not the ':' of a named argument (Prompt:="x"). Empty
    statements dropped. "Sub X(): Y: End Sub" -> ["Sub X()", "Y", "End Sub"]."""
    parts, cur, quoted = [], "", False
    for i, ch in enumerate(code):
        if ch == '"':
            quoted = not quoted
        elif ch == ":" and not quoted and code[i + 1:i + 2] != "=":
            parts.append(cur.strip())
            cur = ""
            continue
        cur += ch
    parts.append(cur.strip())
    return [p for p in parts if p]


def ends_block(code, end_re):
    """True when the line's last statement closes a block (end_re): an
    "End Sub" line, or one-line "Sub X(): Y: End Sub" (vbu 1.35)."""
    st = statements(code)
    return bool(st) and bool(end_re.match(st[-1]))


def strings_blanked(code):
    """Code with every string literal replaced by "" - for token scans."""
    return re.sub(r'"(?:[^"]|"")*"', '""', code)


def normalize(code):
    """Collapse whitespace and lower-case everything outside string literals."""
    out, last = [], 0
    for m in re.finditer(r'"(?:[^"]|"")*"', code):
        out.append(re.sub(r"\s+", " ", code[last:m.start()]).lower())
        out.append(m.group(0))
        last = m.end()
    out.append(re.sub(r"\s+", " ", code[last:]).lower())
    return "".join(out).strip()


class Proc(object):
    def __init__(self, kind, name, scope, header, start):
        self.kind = kind            # "sub" / "function" / "property get" ...
        self.name = name
        self.scope = scope          # "public" / "private" / "friend"
        self.header = header        # logical header line, original case
        self.start = start          # physical line index of the header
        self.code = []              # normalized logical lines

    @property
    def key(self):
        return (self.kind + " " + self.name).lower()

    def params(self):
        m = re.search(r"\((.*)\)", self.header)
        if not m:
            return []
        inner, depth, cur, parts = m.group(1), 0, "", []
        for ch in inner:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            if ch == "," and depth == 0:
                parts.append(cur)
                cur = ""
            else:
                cur += ch
        parts.append(cur)
        names = []
        for p in parts:
            p = re.sub(r"\b(Optional|ByVal|ByRef|ParamArray)\b", "", p, flags=re.I).strip()
            m2 = re.match(r"(\w+)", p)
            if m2:
                names.append(m2.group(1))
        return names


def _split_top(text):
    """text split at the commas outside brackets and string literals."""
    parts, cur, depth, quoted = [], "", 0, False
    for ch in text:
        if ch == '"':
            quoted = not quoted
        elif not quoted and ch == "(":
            depth += 1
        elif not quoted and ch == ")":
            depth -= 1
        if ch == "," and depth == 0 and not quoted:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    parts.append(cur)
    return parts


def _type_name(text):
    """A declared type, lower-case; nothing is Variant, as VBA has it."""
    t = re.sub(r"\s+", " ", (text or "").strip()).lower()
    return t or "variant"


def proc_signature(proc):
    """What a caller depends on in a procedure's header: {"kind", "returns"
    (None for a Sub / Property Let / Set), "params": [{"name", "optional",
    "byval", "type"}]}. A missing As is Variant (vbu 1.29)."""
    m = PROC_RE.match(proc.header)
    rest = proc.header[m.end():] if m else ""
    inner, after = "", rest
    i = rest.find("(")
    if i >= 0 and not rest[:i].strip():
        depth, quoted = 0, False
        for j in range(i, len(rest)):
            ch = rest[j]
            if ch == '"':
                quoted = not quoted
            elif not quoted and ch == "(":
                depth += 1
            elif not quoted and ch == ")":
                depth -= 1
                if depth == 0:
                    inner, after = rest[i + 1:j], rest[j + 1:]
                    break
    returns = None
    if proc.kind in ("function", "property get"):
        mt = re.match(r"\s*As\s+(.+?)\s*$", after, re.I)
        returns = _type_name(mt.group(1) if mt else "")
    params = []
    for p in _split_top(inner):
        p = p.strip()
        if not p:
            continue
        flags = set()
        while True:
            mf = re.match(r"(Optional|ByVal|ByRef|ParamArray)\s+", p, re.I)
            if not mf:
                break
            flags.add(mf.group(1).lower())
            p = p[mf.end():]
        mn = re.match(r"(\w+)\s*(\(\s*\))?", p)
        if not mn:
            continue
        mt = re.match(r"\s*As\s+(.+?)\s*(?:=.*)?$", p[mn.end():], re.I)
        params.append({"name": mn.group(1),
                       "optional": bool(flags & {"optional", "paramarray"}),
                       "byval": "byval" in flags,
                       "type": _type_name(mt.group(1) if mt else "") + ("()" if mn.group(2) else "")})
    return {"kind": proc.kind, "returns": returns, "params": params}


def signature_changes(old, new):
    """How new's header differs from old's in ways a caller can feel - a
    list of phrases, empty when a caller written for old still fits."""
    a, b = proc_signature(old), proc_signature(new)
    out = []
    if a["kind"] != b["kind"]:
        out.append("is a %s now (was a %s)" % (b["kind"].title(), a["kind"].title()))
    elif a["returns"] != b["returns"]:
        out.append("returns %s (was %s)" % (b["returns"], a["returns"]))
    an = [p["name"].lower() for p in a["params"]]
    bn = [p["name"].lower() for p in b["params"]]
    ap = {p["name"].lower(): p for p in a["params"]}
    bp = {p["name"].lower(): p for p in b["params"]}
    gone = [p["name"] for p in a["params"] if p["name"].lower() not in bp]
    if gone:
        out.append("parameter%s %s removed" % ("s" if len(gone) > 1 else "", ", ".join(gone)))
    required = [p["name"] for p in b["params"] if p["name"].lower() not in ap and not p["optional"]]
    if required:
        out.append("new required parameter%s %s" % ("s" if len(required) > 1 else "", ", ".join(required)))
    moved = ["%s %d -> %d" % (bp[n]["name"], an.index(n) + 1, bn.index(n) + 1)
             for n in bn if n in ap and an.index(n) != bn.index(n)]
    if moved:
        out.append("position changed (a caller passing by position): " + ", ".join(moved))
    for n in bn:
        if n not in ap:
            continue
        pa, pb = ap[n], bp[n]
        if pa["optional"] and not pb["optional"]:
            out.append("%s is no longer optional" % pb["name"])
        if pa["type"] != pb["type"]:
            out.append("%s is %s (was %s)" % (pb["name"], pb["type"], pa["type"]))
        if not pa["byval"] and pb["byval"]:
            out.append("%s is ByVal (was ByRef: a caller reading it back gets nothing)" % pb["name"])
    return out


class Component(object):
    """One exported .bas / .cls / .frm, parsed."""

    def __init__(self, path, ctype=None):
        self.path = path
        self.text = read_text(path)
        self.undefined_bytes = self.text.count("�")
        self.lines = self.text.replace("\r\n", "\n").split("\n")
        ext = os.path.splitext(path)[1].lower()
        if ctype is None:
            ctype = {".bas": T_STD, ".cls": T_CLASS, ".frm": T_FORM}.get(ext, T_STD)
        self.ctype = ctype
        self.name = None
        self.code_start = 0
        self._parse()

    # ---- structure -------------------------------------------------------
    def _parse(self):
        i = 0
        while i < len(self.lines) and not self.lines[i].startswith("Attribute VB_Name"):
            i += 1
        if i < len(self.lines):
            self.name = self.lines[i].split('"')[1]
            self.header_attrs = []
            i += 1
            while i < len(self.lines) and self.lines[i].startswith("Attribute VB_"):
                self.header_attrs.append(normalize(self.lines[i]))
                i += 1
        else:
            self.name = os.path.splitext(os.path.basename(self.path))[0]
            self.header_attrs = []
            i = 0
        self.code_start = i

        # logical lines: join " _" continuations, remember where each began
        logical, buf, start = [], "", None
        for j in range(i, len(self.lines)):
            ln = self.lines[j]
            if start is None:
                start = j
            if ln.rstrip().endswith(" _"):
                buf += ln.rstrip()[:-1] + " "
                continue
            logical.append((start, buf + ln))
            buf, start = "", None
        if buf:
            logical.append((start, buf))
        self.logical = logical

        self.decls, self.procs, self.proc_order = [], {}, []
        cur = None
        for start, ln in logical:
            code, _ = split_comment(ln)
            if ATTR_RE.match(code) and cur is None and "vb_name" in code.lower():
                continue
            n = normalize(code)
            if not n:
                continue
            if cur is None and VARHELPID_RE.match(code):
                # Export noise: the VBE writes one for each WithEvents, so it
                # is no difference in code (vbu 1.21). It stays in the
                # fingerprint, which recorded verdicts are keyed on.
                continue
            if cur is None:
                m = PROC_RE.match(code.strip())
                if not m:
                    self.decls.append(n)
                    continue
                kind = re.sub(r"\s+", " ", m.group(2).lower())
                # the header is the first statement: "Property Get X() As
                # String: X = 1: End Property" returns String (vbu 1.35)
                cur = Proc(kind, m.group(3), (m.group(1) or "public").lower(),
                           statements(code.strip())[0], start)
            cur.code.append(n)
            if ends_block(n, PROC_END_RE):         # a one-liner ends on its header line
                key = cur.key
                if key in self.procs:              # duplicate name: keep both
                    key = key + "#" + str(start)
                self.procs[key] = cur
                self.proc_order.append(key)
                cur = None
        # a #If VBA7 / #Else header pair opens one procedure with two headers;
        # the second header is simply part of the body above, which is right.
        self.decls_fp, self.body_fp = self._fingerprint_reading()

    def _fingerprint_reading(self):
        """(declarations, {procedure key: body}) as vbu 1.34 and before read
        them - the reading every recorded fingerprint ("seen", "verdicts")
        was taken from, so fingerprint() keeps giving the same hash for the
        same copy. It differs from self.decls / self.procs in two ways:
          - VB_VarHelpID lines are declarations (vbu 1.21 dropped them from
            the comparison);
          - a one-line procedure ("Sub X(): End Sub") stays open until the
            next line that starts "End Sub/Function/Property", taking the
            procedures in between with it (vbu 1.35 closes it on its line).
        """
        decls, body, cur, key = [], {}, None, None
        for _, ln in self.logical:
            code, _ = split_comment(ln)
            if ATTR_RE.match(code) and cur is None and "vb_name" in code.lower():
                continue
            n = normalize(code)
            if not n:
                continue
            if cur is None:
                m = None if VARHELPID_RE.match(code) else PROC_RE.match(code.strip())
                if m:
                    key = (re.sub(r"\s+", " ", m.group(2).lower()) + " " + m.group(3)).lower()
                    cur = [n]
                else:
                    decls.append(n)
                continue
            cur.append(n)
            if PROC_END_RE.match(n):
                body[key] = cur                    # a duplicate name: the later one
                cur = None
        return decls, body

    # ---- header facts ----------------------------------------------------
    def header_region(self):
        first = min([p.start for p in self.procs.values()] or [len(self.lines)])
        return self.lines[self.code_start:first]

    def version(self):
        for ln in self.header_region():
            m = VERSION_RE.match(ln.strip())
            if m:
                return m.group(1)
        return None

    def changelog_top(self):
        seen = False
        for ln in self.header_region():
            s = ln.rstrip()
            if LOG_HEAD_RE.match(s):
                seen = True
                continue
            if seen:
                m = LOG_ENTRY_RE.match(s)
                if m:
                    return m.group(1)
        return None

    def purpose(self):
        for ln in self.header_region():
            m = re.match(r"^'\s*Purpose\s*:\s*(.*)", ln.strip(), re.I)
            if m:
                return m.group(1).strip()
        return ""

    def code_signature(self):
        body = {k.split("#")[0]: v.code for k, v in self.procs.items()}
        attrs = [a for a in self.header_attrs if "vb_name" not in a]
        return attrs, self.decls, body

    # ---- symbols ---------------------------------------------------------
    def public_symbols(self):
        """Names another module could use without qualifying them."""
        syms = set()
        self._enum_of = {}                # public enum member -> its enum
        self._enum_members = set()        # every enum's, Private ones too
        if self.ctype in (T_CLASS, T_FORM):
            syms.add(self.name.lower())
        in_enum, enum_public, enum_name = False, False, ""
        for d in self.decls:
            if in_enum:
                if d.startswith("end enum"):
                    in_enum = False
                else:
                    m = re.match(r"(\w+)", d)
                    if m and not d.startswith("#"):
                        self._enum_members.add(m.group(1))
                        if enum_public:
                            syms.add(m.group(1))
                            self._enum_of[m.group(1)] = enum_name
                continue
            m = re.match(r"^(public |private )?enum (\w+)", d)
            if m:
                enum_public = (m.group(1) or "public ").strip() == "public"
                enum_name = m.group(2)
                if enum_public:
                    syms.add(m.group(2))
                st = statements(d)
                if ends_block(d, ENUM_END_RE):     # "Enum E: A: B: End Enum" (vbu 1.35)
                    for s in st[1:-1]:
                        mm = re.match(r"(\w+)", s)
                        if mm:
                            self._enum_members.add(mm.group(1))
                            if enum_public:
                                syms.add(mm.group(1))
                                self._enum_of[mm.group(1)] = enum_name
                else:
                    in_enum = True
                continue
            if self.ctype != T_STD:
                continue
            m = re.match(r"^(public |global )const (\w+)", d)
            if m:
                syms.add(m.group(2))
                continue
            m = re.match(r"^(public )?type (\w+)", d)
            if m:
                syms.add(m.group(2))
                continue
            m = re.match(r"^public declare (ptrsafe )?(sub|function) (\w+)", d)
            if m:
                syms.add(m.group(3))
                continue
            m = re.match(r"^(public|global) (withevents )?(\w+)", d)
            if m and m.group(3) not in ("declare", "const", "enum", "type", "sub",
                                        "function", "property"):
                for part in d.split(",")[0:1] + d.split(",")[1:]:
                    mm = re.match(r"^\s*(?:(?:public|global) )?(?:withevents )?(\w+)", part)
                    if mm:
                        syms.add(mm.group(1))
        if self.ctype == T_STD:
            for p in self.procs.values():
                if p.scope != "private":
                    syms.add(p.name.lower())
        syms.add(self.name.lower())                   # Module.Proc qualification
        return set(s for s in syms if s not in KEYWORDS)

    def defined_names(self):
        """Everything this component defines for itself - public or not."""
        names = set(p.name.lower() for p in self.procs.values())
        for d in self.decls:
            for m in re.finditer(r"^(?:public |private |global |dim |const )+"
                                 r"(?:withevents |declare (?:ptrsafe )?(?:sub|function) )?(\w+)", d):
                names.add(m.group(1))
            m = re.match(r"^(?:public |private )?(?:enum|type) (\w+)", d)
            if m:
                names.add(m.group(1))
        for p in self.procs.values():
            for prm in p.params():
                names.add(prm.lower())
            for line in p.code:
                m = re.match(r"^(\w+):(?!=)", line)        # a line label: GoTo Cleanup
                if m:
                    names.add(m.group(1))
                for m in re.finditer(r"\b(?:dim|static|redim(?: preserve)?|const)\s+(\w+)", line):
                    names.add(m.group(1))
                for m in re.finditer(r",\s*(\w+)\s+as\b", line):
                    names.add(m.group(1))
        return names

    def qualified_calls(self):
        """(module, member) pairs the code writes as Module.Member, lower-cased."""
        out = set()
        for c in [c for p in self.procs.values() for c in p.code]:
            s = strings_blanked(c)
            for m in re.finditer(r"(?<![\w.])([a-z_]\w*)\s*\.\s*([a-z_]\w*)", s):
                out.add((m.group(1), m.group(2)))
        return out

    def enum_of(self):
        """{member: enum} of the Public enums, lower-cased."""
        self.public_symbols()
        return self._enum_of

    def enum_members(self):
        """Every member of this component's enums, Private ones too."""
        self.public_symbols()
        return self._enum_members

    def used_tokens(self):
        toks = set()
        in_type = False
        for d in self.decls + [c for p in self.procs.values() for c in p.code]:
            s = strings_blanked(d)
            # A Type block's member lines declare names; they use none but
            # the type after As. "Created As Date" must not read as a use of
            # an enum member Created that some other module happens to have.
            if re.match(r"^(?:public |private )?type \w+", s):
                in_type = True
                continue
            if in_type:
                if re.match(r"^end type\b", s):
                    in_type = False
                    continue
                s = re.sub(r"^\s*\w+(?:\s*\([^)]*\))?", "", s, count=1)
            for m in re.finditer(r"(?<![\w.])\s*([a-z_]\w*)", s):
                t = m.group(1)
                tail = s[m.end():m.end() + 3]
                if tail.startswith(":="):
                    continue
                toks.add(t)
        return toks - KEYWORDS

    # ---- documentation ---------------------------------------------------
    def doc_gaps(self, as_name=None):
        """as_name: the name the module will carry - the repo name, when a
        renamed copy is going back in under it."""
        gaps = []
        want_name = (as_name or self.name or "").lower()
        head = [l.strip() for l in self.header_region()]
        joined = "\n".join(head)
        if not any(l.startswith("'====") for l in head):
            gaps.append("no banner header")
        if not re.search(BANNER_NAME_RE, joined):
            gaps.append("banner lacks Module (or Class / Form)")
        for field in ("Purpose", "Author", "Version", "Platforms",
                      "Description", "Dependencies", "Change Log"):
            if not re.search(r"^'\s*" + field + r"\b\s*:?", joined, re.I | re.M):
                gaps.append("banner lacks " + field)
        name_now = as_name or self.name or ""
        if len(name_now) > NAME_LIMIT:
            gaps.append("name %s is %d characters, over the %d-character limit - rename it "
                        "(vbu.py rename-staged --staging <dir> --old %s --new <name>)"
                        % (name_now, len(name_now), NAME_LIMIT, name_now))
        gaps += self.host_prefix_gaps(name_now)
        m = re.search(BANNER_NAME_RE, joined)
        if m and m.group(2).lower() != want_name:
            gaps.append("banner %s: %s does not match the module name %s"
                        % (m.group(1), m.group(2), as_name or self.name))
        lib = [l for l in head if re.match(r"^'\s*Library\s*:", l, re.I)]
        if lib and lib[0] != LIBRARY_LINE:
            gaps.append("Library line reads %r; it must be exactly %r" % (lib[0], LIBRARY_LINE))
        elif not lib and (as_name or self.name or "").startswith(PREFIXES):
            gaps.append("banner lacks %r (utility module)" % LIBRARY_LINE)
        v, top = self.version(), self.changelog_top()
        if v and top and v != top:
            gaps.append("Version: %s but newest Change Log entry is v%s" % (v, top))
        # banner goes after the Option lines
        banner_at = next((i for i, l in enumerate(head) if l.startswith("'====")), None)
        if banner_at is not None:
            for l in head[banner_at:]:
                if re.match(r"^Option\s", l, re.I):
                    gaps.append("Option line sits below the banner; banner goes after them")
                    break
        for key in self.proc_order:
            p = self.procs[key]
            block = self._block_above(p.start)
            label = "%s %s" % (p.kind, p.name)
            if not block:
                gaps.append("%s: no comment block" % label)
                continue
            text = "\n".join(block)
            want_kind = p.kind.split()[0].capitalize()
            if not re.search(r"^'\s*(Sub|Function|Property(?: Get| Let| Set)?)\s*:\s*" +
                             re.escape(p.name) + r"\b", text, re.I | re.M):
                gaps.append("%s: block lacks '%s: %s' line" % (label, want_kind, p.name))
            for field in ("Purpose", "Usage"):
                if not re.search(r"^'\s*" + field + r"\s*:", text, re.I | re.M):
                    gaps.append("%s: block lacks %s" % (label, field))
            if p.params() and not re.search(r"^'\s*Parameters\s*:", text, re.I | re.M):
                gaps.append("%s: block lacks Parameters" % label)
            elif p.params():
                for prm in p.params():
                    if not re.search(r"^'\s+" + re.escape(prm) + r"\b", text, re.I | re.M):
                        gaps.append("%s: Parameters does not describe %s" % (label, prm))
            if p.kind in ("function", "property get") and \
                    not re.search(r"^'\s*Returns\s*:", text, re.I | re.M):
                gaps.append("%s: block lacks Returns" % label)
        return gaps

    def host_prefix_gaps(self, name):
        """Tools_<Xl|Wd|Ac|Pp|Ol>_<Name> for a Tools_ module with a single host, and the
        matching Host for a module carrying one of those codes. Deprecated modules
        are exempt."""
        if not name.startswith("Tools_") or getattr(self, "deprecated", False) or \
                os.path.basename(os.path.dirname(self.path or "")).lower() == "deprecated":
            return []
        host = (self.declared_deps().get("host") or "").split("(")[0].strip().lower()
        want = HOST_CODES.get(host)
        m = re.match(r"^Tools_(Xl|Wd|Ac|Pp|Ol)_", name)
        has = m.group(1) if m else None
        if want and has != want:
            return ["a Tools_ module for %s alone is named Tools_%s_<Name>, not %s"
                    % (host.capitalize(), want, name)]
        if has and want != has:
            wanted_host = [h for h, c in HOST_CODES.items() if c == has][0].capitalize()
            return ["the name %s says %s, but the Host line says %s"
                    % (name, wanted_host, host.capitalize() or "nothing")]
        return []

    def is_library(self):
        return any(l.strip() == LIBRARY_LINE for l in self.header_region())

    def declared_deps(self):
        """The banner's Dependencies section: {modules, references, host,
        supplies, none, present, texts}. Module names are lower-cased;
        texts: {module, or "project supplies": its entry's text,
        continuation lines joined on}."""
        out = {"modules": {}, "texts": {}, "references": [], "host": None, "supplies": [],
               "optional": [], "indirect": [], "none": False, "present": False}
        lines = [l.strip() for l in self.header_region()]
        i = next((k for k, l in enumerate(lines)
                  if re.match(r"^'\s*Dependencies\s*:", l, re.I)), None)
        if i is None:
            return out
        out["present"] = True
        kl = ""
        for l in lines[i + 1:]:
            body = l[1:].strip() if l.startswith("'") else None
            if body is None or l.startswith("'===") or not body:
                break
            if re.match(r"^[A-Z][\w ]*:\s*$", body):        # next section heading
                break
            if body.lower() == "none":
                out["none"] = True
                continue
            m = re.match(r"^-\s*(.+)$", body)
            if not m:                                      # continuation text
                if kl in out["texts"]:
                    out["texts"][kl] += " " + body
                continue
            entry = m.group(1).strip()
            k = re.match(r"^([\w ]+?)\s*:\s*(.*)$", entry)
            key, rest = (k.group(1).strip(), k.group(2)) if k else                 (re.split(r"[\s(]", entry)[0], entry)
            kl = key.lower()
            if kl == "reference":
                out["references"].append(rest)
            elif kl == "host":
                out["host"] = rest.strip()
            elif kl == "project supplies":
                out["supplies"] += [x.strip() for x in rest.split(",") if x.strip()]
                out["texts"][kl] = rest
            elif kl == "optional":
                # used when present, reached late-bound (Application.Run), so
                # never a direct call for the check to find
                out["optional"].append(re.split(r"[\s(]", rest.strip())[0])
            elif kl == "indirectly":
                # needed only through another component this one calls
                out["indirect"].append(re.split(r"[\s(]", rest.strip())[0])
            else:
                out["modules"][kl] = key
                out["texts"][kl] = rest
        return out

    def _block_above(self, idx):
        """Comment lines directly above a header, allowing #If lines between."""
        j, block = idx - 1, []
        while j >= self.code_start and re.match(r"^\s*#(If|Else|ElseIf)\b", self.lines[j], re.I):
            j -= 1
        while j >= self.code_start and self.lines[j].strip().startswith("'"):
            block.insert(0, self.lines[j].strip())
            j -= 1
        return block


WINDOWS_COM = re.compile(r'CreateObject\(\s*"((?:Scripting|WScript|Shell|MSXML2|Microsoft\.XMLHTTP|'
                         r'WinHttp|ADODB|VBScript|htmlfile)[^"]*)"', re.I)


def platform_warnings(comp):
    """A module claiming Mac outright that uses Windows-only code with no #If Mac."""
    head = "\n".join(l.strip() for l in comp.header_region())
    m = re.search(r"^'\s*Platforms\s*:\s*(.+)$", head, re.I | re.M)
    if not m:
        return []
    claim = m.group(1).lower()
    if "mac" not in claim or "partly" in claim or "untested" in claim:
        return []
    code = [l for l in comp.lines if not l.strip().startswith("'")]
    if any(re.match(r"\s*#(?:Else)?If\b.*\bMac\b", l, re.I) for l in code):
        return []
    markers = set()
    for l in code:
        d = re.search(r'\bDeclare\b.*?\bLib\s+"([^"]+)"', l, re.I)
        if d and not d.group(1).startswith("/") and ".dylib" not in d.group(1):
            markers.add("Declare ... Lib \"%s\"" % d.group(1))
        for c in WINDOWS_COM.findall(l):
            markers.add("CreateObject(\"%s\")" % c)
    if not markers:
        return []
    return ["Platforms claims Mac, but the code uses %s with no #If Mac branch"
            % ", ".join(sorted(markers))]


# ---- procedures run by name (vbu 1.46) --------------------------------------

BN_IDENT = r"[A-Za-z_][A-Za-z0-9_]*"

#: Calls that run a procedure by name: (label, pattern on the statement with
#: its strings blanked - group(1) starts the arguments -, the 0-based position
#: of the name among them, named-argument names).
BY_NAME_SINKS = (
    ("Run", re.compile(r"\b(?![A-Za-z_]*shell\.)[A-Za-z_]\w*\.Run\b\s*(.*)$", re.I),
     0, ("macroname",)),
    # Excel only: Run without its object (Word: "Sub or Function not defined")
    ("Run (bare)", re.compile(r"(?:^(?:Call\s+)?|=\s*)Run\b(?!\s*=)\s*(.*)$", re.I),
     0, ("macroname",)),
    ("OnTime", re.compile(r"\bOnTime\b\s*(.*)$", re.I), 1, ("name",)),
    ("OnKey", re.compile(r"\bOnKey\b\s*(.*)$", re.I), 1, ("procedure",)),
    ("OnUndo", re.compile(r"\bOnUndo\b(?!\s*=)\s*(.*)$", re.I), 1, ("procedure",)),
    ("OnRepeat", re.compile(r"\bOnRepeat\b(?!\s*=)\s*(.*)$", re.I), 1, ("procedure",)),
    ("MacroOptions", re.compile(r"\bMacroOptions\b\s*(.*)$", re.I), 0, ("macro",)),
    ("KeyBindings.Add", re.compile(r"\bKeyBindings\.Add\b\s*(.*)$", re.I), 1,
     ("command",)),
    ("Evaluate", re.compile(r"\bEvaluate\b\s*(.*)$", re.I), 0, ("name", "expression")),
    ("Eval", re.compile(r"\bEval\b\s*(.*)$", re.I), 0, ("stringexpr",)),
    ("ExecuteExcel4Macro", re.compile(r"\bExecuteExcel4Macro\b\s*(.*)$", re.I), 0,
     ("string",)),
)

#: Properties set to a macro name (Excel; the On* after OnAction are its older ones).
BN_OFFICE_MACRO_PROPS = ("onaction", "oncalculate", "ondata", "ondoubleclick", "onentry",
                         "onsheetactivate", "onsheetdeactivate", "onwindow")
#: Access event properties: "=Name()" runs a VBA function, a bare name an Access
#: macro object, "[Event Procedure]" the form's own handler.
BN_ACCESS_EVENT_PROPS = (
    "onactivate", "onapplyfilter", "onchange", "onclick", "onclose", "oncurrent",
    "ondblclick", "ondeactivate", "ondelete", "ondirty", "onenter", "onerror", "onexit",
    "onfilter", "onformat", "ongotfocus", "onkeydown", "onkeypress", "onkeyup", "onload",
    "onlostfocus", "onmousedown", "onmousemove", "onmouseup", "onmousewheel", "onnodata",
    "onnotinlist", "onopen", "onpage", "onprint", "onresize", "onretreat", "ontimer",
    "onundo", "onunload", "beforeupdate", "afterupdate", "beforeinsert", "afterinsert",
    "beforedelconfirm", "afterdelconfirm")
BN_PROP_SINK_RE = re.compile(r"\.(%s)\s*=\s*(.*)$" % "|".join(
    BN_OFFICE_MACRO_PROPS + BN_ACCESS_EVENT_PROPS), re.I)
BN_MACROBUTTON_RE = re.compile(r'\bMACROBUTTON\s+([^\s"]+)', re.I)
BN_FIELDS_ADD_RE = re.compile(r"\bFields\.Add\b\s*(.*)$", re.I)
#: The name a formula-like value calls: "=Name()", "Name(1)", "'Book'!Name()"
BN_FORMULA_NAME_RE = re.compile(r"^\s*=?\s*((?:'[^']*'!|[^\s!'\"(]+!)?%s(?:\.%s)*)\s*\("
                                % (BN_IDENT, BN_IDENT))
BN_EXCEL4_RUN_RE = re.compile(r'\bRUN\(\s*"([^"]+)"', re.I)
#: Sinks whose value is a formula: what it calls may be a built-in function.
BN_FORMULA_SINKS = ("Evaluate", "Eval")
#: CallByName(Object, ProcName, ...): a member of an object, not a module.
BN_CALLBYNAME_RE = re.compile(r"\bCallByName\b\s*(.*)$", re.I)
#: What every UserForm instance answers to through CallByName, measured in Excel
#: 16: every name of FM20.DLL's
#: and VBE7.DLL's type libraries, plus the members Microsoft documents for a
#: UserForm, tried on a live form; these are the ones that did not give 438.
BN_USERFORM_MEMBERS = frozenset((
    "activecontrol", "add", "backcolor", "bordercolor", "borderstyle",
    "canpaste", "canredo", "canundo", "caption", "clear", "clientheight",
    "clientleft", "clienttop", "clientwidth", "controls", "copy", "count",
    "cut", "cycle", "designmode", "drawbuffer", "enabled", "font",
    "forecolor", "gridx", "gridy", "height", "helpcontextid", "hide",
    "insideheight", "insidewidth", "item", "keepscrollbarsvisible", "left",
    "mouseicon", "mousepointer", "move", "name", "paste", "picture",
    "picturealignment", "picturesizemode", "picturetiling", "printform",
    "redoaction", "remove", "repaint", "scroll", "scrollbars",
    "scrollheight", "scrollleft", "scrolltop", "scrollwidth", "selectall",
    "selected", "setdefaulttaborder", "show", "showgriddots", "showmodal",
    "showtoolbox", "snaptogrid", "specialeffect", "startupposition", "tag",
    "top", "undoaction", "verticalscrollbarside", "visible",
    "whatsthisbutton", "whatsthishelp", "whatsthismode", "width", "zoom"
))


def bn_names_in(sink, value):
    """The procedure names a by-name value holds, by what takes it."""
    if sink in BN_FORMULA_SINKS:
        m = BN_FORMULA_NAME_RE.match(value)
        return [m.group(1)] if m else []
    if sink == "ExecuteExcel4Macro":
        return BN_EXCEL4_RUN_RE.findall(value)
    if sink == "Fields.Add MACROBUTTON":
        return value.split()[:1]
    if sink.startswith("."):
        if value.lstrip().startswith("="):
            m = BN_FORMULA_NAME_RE.match(value)
            return [m.group(1)] if m else []
        return [value] if sink[1:].lower() in BN_OFFICE_MACRO_PROPS else []
    return [value]
BN_NAMED_ARG_RE = re.compile(r"^(%s)\s*:=\s*(.*)$" % BN_IDENT, re.S)


def bn_blank(text):
    """The text with every string literal's contents blanked, quotes kept."""
    out, inside = [], False
    for char in text:
        if char == '"':
            inside = not inside
            out.append(char)
        else:
            out.append(" " if inside else char)
    return "".join(out)


def bn_split_args(text):
    """Top-level comma split, stopping at the bracket that closes the list."""
    parts, current, depth, inside = [], "", 0, False
    for char in text:
        if char == '"':
            inside = not inside
        if not inside:
            if char == "(":
                depth += 1
            elif char == ")":
                depth -= 1
                if depth < 0:
                    break
            elif char == "," and depth == 0:
                parts.append(current.strip())
                current = ""
                continue
        current += char
    parts.append(current.strip())
    return [p for p in parts if p]


def bn_arg_list(rest):
    rest = rest.strip()
    if rest.startswith("("):
        return bn_split_args(rest[1:])
    return bn_split_args(rest) if rest else []


class ByName(object):
    """What one component's code says about procedures run by name."""

    def __init__(self, comp):
        self.comp = comp
        self.key = (comp.name or "").lower()
        self.statements = []
        for start, line in comp.logical:
            code, _ = split_comment(line)
            for part in statements(code):
                self.statements.append((start + 1, part.strip()))
        self.procs = {}           # lower -> (Name, [params], kind)
        self.consts = {}          # lower -> (value, exported)
        self.proc_at = []
        # What CallByName can reach on an instance: Public (or unscoped)
        # procedures and Public variables - not Private or Friend ones
        # (error 438).
        self.members = set()
        self.implements = False
        self.controls = None
        if comp.ctype == T_FORM:
            # its controls, from the layout twin; None when there is none
            twin = os.path.splitext(comp.path)[0] + ".layout.txt"
            if os.path.isfile(twin):
                with io.open(twin, encoding="utf-8", errors="replace") as f:
                    self.controls = set(l.split()[0].lower() for l in f
                                        if l.startswith("    ") and l.strip())
                self.members |= self.controls | BN_USERFORM_MEMBERS
        # A bare Run here is the module's own variable or procedure.
        self.own_run = any(re.search(
            r"(?:^|[\s,(])Run\s+As\b|^(?:Let\s+)?Run\s*=[^=]|"
            r"^(?:\w+\s+)*(?:Sub|Function|Property\s+\w+)\s+Run\b|"
            r"(?:ByVal|ByRef|Optional)\s+Run\b", s, re.I)
            for _n, s in self.statements)
        current = None
        for number, text in self.statements:
            m = PROC_RE.match(text)
            if m and not re.match(r"^(?:public\s+|private\s+)?declare\b", text, re.I):
                rest = text[m.end():]
                params = []
                if "(" in rest:
                    for part in bn_split_args(rest[rest.find("(") + 1:]):
                        p = re.match(r"^(?:Optional\s+)?(?:ByVal\s+|ByRef\s+)?"
                                     r"(?:ParamArray\s+)?(%s)" % BN_IDENT, part, re.I)
                        if p:
                            params.append(p.group(1))
                kind = m.group(2).split()[0].lower()
                self.procs[m.group(3).lower()] = (m.group(3), params, kind)
                if (m.group(1) or "public").lower() == "public":
                    self.members.add(m.group(3).lower())
                current = m.group(3).lower()
            elif PROC_END_RE.match(text):
                current = None
            else:
                c = re.match(r'^(?:(Public|Private|Global)\s+)?Const\s+(%s)'
                             r'(?:\s+As\s+\w+)?\s*=\s*("(?:[^"]|"")*")\s*$' % BN_IDENT,
                             text, re.I)
                if c:
                    exported = (current is None and comp.ctype == T_STD and
                                (c.group(1) or "").lower() in ("public", "global"))
                    self.consts.setdefault(c.group(2).lower(), (
                        c.group(3)[1:-1].replace('""', '"'), exported))
                if current is None:
                    if re.match(r"^Implements\b", text, re.I):
                        self.implements = True
                    field = re.match(r"^(?:Public|Global)\s+(?!(?:Const|Declare|Event|Enum|"
                                     r"Type|Sub|Function|Property)\b)(.*)$", text, re.I)
                    if field:
                        for piece in bn_split_args(field.group(1)):
                            n = re.match(r"^\s*(?:WithEvents\s+)?(%s)" % BN_IDENT, piece, re.I)
                            if n:
                                self.members.add(n.group(1).lower())
            self.proc_at.append((number, current))

    def proc_of(self, line):
        current = None
        for number, proc in self.proc_at:
            if number > line:
                break
            current = proc
        return current

    def runnable(self, lower):
        p = self.procs.get(lower)
        return p is not None and p[2] in ("sub", "function")

    def assignments(self, proc, var):
        """[(expression, procedure)] assigned to var - in proc when declared
        there, otherwise anywhere in the module."""
        local = proc is not None and any(
            self.proc_of(n) == proc and re.match(
                r"^(?:Dim|Static)\s+(?:.*,\s*)?%s\b" % re.escape(var), s, re.I)
            for n, s in self.statements)
        found = []
        for number, text in self.statements:
            where = self.proc_of(number)
            if local and where != proc:
                continue
            m = re.match(r"^(?:Let\s+)?%s\s*=\s*(.+)$" % re.escape(var), text, re.I)
            if m:
                found.append((m.group(1), where))
        return found


class ByNameProject(object):
    """Every by-name use among a set of components, resolved where the text
    allows. uses[name lower]: [(line, sink, name)]."""

    def __init__(self, components):
        self.parts = {}
        for c in components:
            if c.name:
                self.parts.setdefault(c.name.lower(), ByName(c))
        self.public_consts = {}
        for part in self.parts.values():
            for key, (value, exported) in part.consts.items():
                if exported:
                    self.public_consts.setdefault(key, []).append(value)
        self.uses = dict((key, []) for key in self.parts)
        self.takes_name = set()
        self.sink_of = {}             # parameter key -> the sink it feeds
        self.formula = set()          # (key, line, name) read from a formula
        self.missing = {}             # key -> [(line, Class, member)] (CallByName)
        self._find()

    def classify(self, part, proc, expr, seen=None):
        """("literal", text) | ("param", (proc, index)) | ("dynamic", None)"""
        seen = set() if seen is None else seen
        expr = expr.strip()
        if "&" in bn_blank(expr):
            values = []
            for piece in expr.split("&"):
                kind, value = self.classify(part, proc, piece, seen)
                if kind != "literal":
                    return "dynamic", None
                values.append(value)
            return "literal", "".join(values)
        m = re.match(r'^"((?:[^"]|"")*)"$', expr)
        if m:
            return "literal", m.group(1).replace('""', '"')
        if not re.match("^%s$" % BN_IDENT, expr):
            return "dynamic", None
        low = expr.lower()
        if low == "vbnullstring":
            return "literal", ""
        if proc in part.procs:
            params = [p.lower() for p in part.procs[proc][1]]
            if low in params:
                return "param", (proc, params.index(low))
        if low in part.consts:
            return "literal", part.consts[low][0]
        if len(self.public_consts.get(low, ())) == 1:
            return "literal", self.public_consts[low][0]
        if (part.key, proc, low) in seen:
            return "dynamic", None
        seen.add((part.key, proc, low))
        for rhs, where in part.assignments(proc, expr):
            kind, value = self.classify(part, where, rhs, seen)
            if kind == "param" or (kind == "literal" and value):
                return kind, value
        return "dynamic", None

    def _note(self, part, number, sink, kind, value, takes=None):
        """takes: what finally takes the value (a parameter's sink)."""
        takes = takes or sink
        if kind == "literal" and value:
            for name in bn_names_in(takes, value):
                self.uses[part.key].append((number, sink, name))
                if takes in BN_FORMULA_SINKS or (
                        takes.startswith(".") and value.lstrip().startswith("=")):
                    # a formula may call a worksheet or Access function: a use
                    # when it resolves, never warned when not
                    self.formula.add((part.key, number, name))
        elif kind == "param":
            key = (part.key,) + tuple(value)
            self.takes_name.add(key)
            self.sink_of.setdefault(key, takes)

    def _object_class(self, part, proc, obj):
        """The class an object expression is an instance of, when the text says:
        Me in a class, or a variable or parameter declared As <Class> / As New
        <Class> here. Otherwise None - a form, As Object or anything else."""
        obj = obj.strip()
        if obj.lower() == "me":
            return part if self._checkable(part) else None
        if not re.match("^%s$" % BN_IDENT, obj):
            return None
        declared = re.compile(r"\b%s\s+As\s+(?:New\s+)?(%s)\b" % (re.escape(obj), BN_IDENT),
                              re.I)
        for scope in (proc, None):
            for number, text in part.statements:
                if part.proc_of(number) != scope:
                    continue
                m = declared.search(bn_blank(text))
                if m:
                    target = self.parts.get(m.group(1).lower())
                    return target if self._checkable(target) else None
        # a form's own name is its default instance
        target = self.parts.get(obj.lower())
        if target is not None and target.comp.ctype == T_FORM:
            return target if self._checkable(target) else None
        return None

    @staticmethod
    def _checkable(target):
        """A class, or a form whose controls its layout twin names."""
        if target is None:
            return False
        if target.comp.ctype == T_CLASS:
            return True
        return target.comp.ctype == T_FORM and target.controls is not None

    @staticmethod
    def _argument(rest, position, names):
        """The argument at position, or the one named in names."""
        args = bn_arg_list(rest)
        for item in args:
            named = BN_NAMED_ARG_RE.match(item)
            if named and named.group(1).lower() in names:
                return named.group(2)
        if position is None:
            return None
        positional = []
        for item in args:
            if BN_NAMED_ARG_RE.match(item):
                break
            positional.append(item)
        return positional[position] if len(positional) > position else None

    def _find(self):
        for part in self.parts.values():
            for number, text in part.statements:
                proc = part.proc_of(number)
                blank = bn_blank(text)
                for label, pattern, position, names in BY_NAME_SINKS:
                    if label == "Run (bare)" and part.own_run:
                        continue
                    m = pattern.search(blank)
                    if not m:
                        continue
                    arg = self._argument(text[m.start(1):], position, names)
                    if arg:
                        kind, value = self.classify(part, proc, arg)
                        self._note(part, number, label, kind, value)
                m = BN_PROP_SINK_RE.search(blank)
                if m:
                    kind, value = self.classify(part, proc, text[m.start(2):])
                    self._note(part, number, "." + m.group(1), kind, value)
                m = BN_FIELDS_ADD_RE.search(blank)
                if m:
                    field = self._argument(text[m.start(1):], 1, ("type",))
                    if field and field.strip().lower() in ("wdfieldmacrobutton", "51"):
                        arg = self._argument(text[m.start(1):], 2, ("text",))
                        if arg:
                            kind, value = self.classify(part, proc, arg)
                            self._note(part, number, "Fields.Add MACROBUTTON", kind, value)
                for literal in re.findall(r'"((?:[^"]|"")*)"', text):
                    for name in BN_MACROBUTTON_RE.findall(literal.replace('""', '"')):
                        self.uses[part.key].append((number, "MACROBUTTON field", name))
                m = BN_CALLBYNAME_RE.search(blank)
                if m:
                    rest = text[m.start(1):]
                    obj = self._argument(rest, 0, ("object",))
                    member = self._argument(rest, 1, ("procname",))
                    target = self._object_class(part, proc, obj) if obj else None
                    if target is not None and member and not target.implements:
                        kind, value = self.classify(part, proc, member)
                        if kind == "literal" and value and value.lower() not in target.members:
                            self.missing.setdefault(part.key, []).append(
                                (number, target.comp.name, value))
        done = set()
        while self.takes_name - done:
            for key in sorted(self.takes_name - done):
                done.add(key)
                self._follow(*key)

    def _follow(self, owner_key, proc, index):
        owner = self.parts[owner_key]
        name, params, _kind = owner.procs[proc]
        param = params[index].lower()
        call = re.compile(r"(?:\b(%s)\.)?\b%s\b(?!\s*=[^=])(.*)$"
                          % (BN_IDENT, re.escape(name)), re.I)
        for part in self.parts.values():
            for number, text in part.statements:
                if PROC_RE.match(text):
                    continue
                for m in call.finditer(bn_blank(text)):
                    qualifier = (m.group(1) or "").lower()
                    if qualifier and qualifier != owner_key:
                        continue
                    if not qualifier and part is not owner and owner.comp.ctype != T_STD:
                        continue
                    args = bn_arg_list(text[m.start(2):])
                    arg = None
                    for item in args:
                        named = BN_NAMED_ARG_RE.match(item)
                        if named and named.group(1).lower() == param:
                            arg = named.group(2)
                    if arg is None:
                        positional = []
                        for item in args:
                            if BN_NAMED_ARG_RE.match(item):
                                break
                            positional.append(item)
                        if len(positional) > index:
                            arg = positional[index]
                    if not arg:
                        continue
                    kind, value = self.classify(part, part.proc_of(number), arg)
                    self._note(part, number, "via %s.%s(%s)" % (
                        owner.comp.name, name, params[index]), kind, value,
                        takes=self.sink_of.get((owner_key, proc, index)))

    def resolve(self, name):
        """(status, component key, Proc): status "ok", "ambiguous", "none" or
        "skip" (not a procedure name at all). "Proc", "Module.Proc" or
        "Project.Module.Proc"; only a standard module's Sub or Function runs."""
        name = re.sub(r"^'[^']*'!|^[^.!']*!", "", name.strip())
        pieces = name.split(".")
        if not all(re.match("^%s$" % BN_IDENT, p) for p in pieces):
            return "skip", None, name
        proc = pieces[-1].lower()
        if len(pieces) >= 2:
            part = self.parts.get(pieces[-2].lower())
            if part and part.comp.ctype == T_STD and part.runnable(proc):
                return "ok", part.key, part.procs[proc][0]
            return "none", None, name
        hits = [p for p in self.parts.values()
                if p.comp.ctype == T_STD and p.runnable(proc)]
        if len(hits) == 1:
            return "ok", hits[0].key, hits[0].procs[proc][0]
        return ("ambiguous" if hits else "none"), None, name


_BY_NAME_CACHE = {}


def by_name_project(universe):
    """ByNameProject for a universe, built once per set of components."""
    key = tuple(sorted(id(c) for c in universe.values()))
    if key not in _BY_NAME_CACHE:
        _BY_NAME_CACHE.clear()
        _BY_NAME_CACHE[key] = ByNameProject(list(universe.values()))
    return _BY_NAME_CACHE[key]


def by_name_uses(comp, universe, dec):
    """(uses, warnings): uses {key: (Name, [procs])} of the modules comp runs
    procedures of by name; warnings for names nothing here defines."""
    bn = by_name_project(universe)
    me = (comp.name or "").lower()
    if me not in bn.parts or bn.parts[me].comp is not comp:
        bn = ByNameProject([c for c in universe.values() if c is not comp] + [comp])
    section = deps_text(comp)
    entries = re.split(r"(?:^|\s)-\s+(?=[\w ]+:)", section)
    supplies = " ".join(e for e in entries if re.match(r"^project supplies\s*:", e, re.I))
    optional = " ".join(e for e in entries if re.match(r"^optional\s*:", e, re.I))
    uses, warns = {}, []
    for number, sink, name in bn.uses.get(me, []):
        status, key, proc = bn.resolve(name)
        if status == "skip" or key == me:
            continue
        pieces = name.split(".")
        bare = pieces[-1]
        if re.search(r"\b%s\b" % re.escape(bare), supplies, re.I):
            continue
        if status == "ok":
            entry = uses.setdefault(key, (bn.parts[key].comp.name, set()))
            entry[1].add(proc)
            continue
        if (me, number, name) in bn.formula:
            continue                      # perhaps a worksheet or Access function
        accept = [bare]
        if len(pieces) > 1 and pieces[-2].lower() not in bn.parts:
            accept.append(pieces[-2])
        if re.search(r"\b(%s)\b" % "|".join(re.escape(a) for a in accept),
                     optional + " " + supplies, re.I):
            continue
        warns.append('line %d runs "%s" by name (%s), and %s' % (
            number, name, sink,
            'several modules define it - write it as "Module.%s"' % bare
            if status == "ambiguous" else
            "no standard module here defines it as a Sub or Function"))
    for number, target, member in bn.missing.get(me, []):
        warns.append('line %d: CallByName asks %s for "%s", which %s has no Public member of'
                     % (number, target, member, target))
    return dict((k, (n, sorted(p, key=str.lower))) for k, (n, p) in uses.items()), warns


def names_left_out(text, hits, enum_of):
    """The names in `hits` that a Dependencies entry's `text` does not mention.

    A name counts as mentioned anywhere in the entry, a bracketed note
    included. `HK_*` mentions every name it matches, and an enum's name
    mentions its members (enum_of: {member: enum}). All lower-cased.
    """
    words = set(re.findall(r"[a-z_]\w*\*?", text.lower()))
    stems = tuple(w[:-1] for w in words if w.endswith("*"))
    return [n for n in hits if n not in words and enum_of.get(n) not in words
            and not (stems and n.startswith(stems))]


def dependency_warnings(comp, universe):
    """Compare a module's Dependencies section with what its code uses.

    universe: {name: Component} of everything it could depend on (the repo
    and, on a backup, the file's other components). Warnings only - the
    detection is by name, so a local variable that shares a public name
    elsewhere can show up as a false "uses".
    """
    dec = comp.declared_deps()
    warns = []
    if not dec["present"]:
        return warns                      # already a doc gap
    if not dec["none"] and dec["host"] is None:
        warns.append("Dependencies has no Host: line")
    # VBA takes a module's own enum member before another module's
    own = comp.defined_names() | comp.enum_members()
    toks = comp.used_tokens()
    used = {}
    for name, other in universe.items():
        if other is comp or name.lower() == (comp.name or "").lower():
            continue
        public = other.public_symbols()
        hits = sorted(t for t in toks if t not in own and t in public)
        if hits:
            used[name.lower()] = (name, hits)
    # procedures run by name (vbu 1.46): a use of their module
    by_name, warns_by_name = by_name_uses(comp, universe, dec)
    warns += warns_by_name
    optional = set(n.lower() for n in dec["optional"])
    for key, (name, procs) in by_name.items():
        if key in used:
            used[key] = (used[key][0], sorted(set(used[key][1]) | set(p.lower() for p in procs)))
        elif key not in optional:          # Optional: late-bound, as it says
            used[key] = (name, [p.lower() for p in procs])
        else:
            used[key] = None               # used, and listed as Optional
    indirect = set(n.lower() for n in dec["indirect"])
    by_key = dict((n.lower(), c) for n, c in universe.items())
    for key, (name, hits) in sorted((k, v) for k, v in used.items() if v):
        if key in dec["modules"]:
            # A class's or form's members are reached through objects, which
            # a by-name check cannot follow: those entries are not read.
            other = by_key[key]
            if other.ctype == T_STD:
                # "Lib.Fetch" uses Fetch; the module's own name is no name
                # to list.
                public = other.public_symbols()
                names = (set(hits) | set(
                    b for a, b in comp.qualified_calls()
                    if a == key and a not in own and b in public)) - {key}
                left = names_left_out(dec["texts"][key], sorted(names),
                                      other.enum_of())
                if left:
                    warns.append("the %s entry leaves out %s, which the code uses"
                                 % (name, ", ".join(left)))
            continue
        if key in indirect:
            warns.append("Dependencies lists %s Indirectly, but the code calls it directly (%s)"
                         % (name, ", ".join(hits[:6])))
        else:
            # Names the project supplies may come from any module, so this one
            # defining them is no use of it - unless the code names it, too.
            if by_key[key].ctype == T_STD and key not in hits:
                hits = names_left_out(dec["texts"].get("project supplies", ""), hits, {})
            if hits:
                warns.append("uses %s (%s) but Dependencies does not list it"
                             % (name, ", ".join(hits[:6])))
    known = set(n.lower() for n in universe)
    for key, shown in sorted(dec["modules"].items()):
        if key in used:
            continue
        if key in known:
            warns.append("Dependencies lists %s, but the code does not use it" % shown)
        else:
            warns.append("Dependencies lists %s, which is not here to check" % shown)
    if dec["none"] and used:
        warns.append("Dependencies says None")
    return warns


# =========================================================================
# Comparison
# =========================================================================

def vtuple(v):
    return tuple(int(x) for x in v.split(".")) if v else None


def vcmp(a, b):
    """1 if a newer, -1 if b newer, 0 equal, None when either is missing."""
    ta, tb = vtuple(a), vtuple(b)
    if ta is None or tb is None:
        return None
    n = max(len(ta), len(tb))
    ta, tb = ta + (0,) * (n - len(ta)), tb + (0,) * (n - len(tb))
    return (ta > tb) - (ta < tb)


def code_diff(a, b, settled=()):
    """How a's code relates to b's: identical / a_superset / b_superset / changed.

    settled: procedure keys of a that are to count as absent - the ones b's
    manifest entry says were moved or removed, which are no addition of a's."""
    aa, ad, ap = a.code_signature()
    ba, bd, bp = b.code_signature()
    only_a = sorted(k for k in ap if k not in bp and k not in settled)
    only_b = sorted(k for k in bp if k not in ap)
    changed = [k for k in ap if k in bp and ap[k] != bp[k]]
    # A Sub on one side and a Function of the same name on the other is one
    # procedure that changed its kind - changed, not lost and not new.
    # Properties are left alone: a Property is never the same thing as either.
    kinds = kind_changes(only_a, only_b)
    only_a = [k for k in only_a if k not in kinds]
    only_b = [k for k in only_b if k not in kinds.values()]
    changed = sorted(changed + list(kinds))
    decl_same = (ad == bd and aa == ba)
    res = {"only_a": only_a, "only_b": only_b, "changed": changed,
           "kind_changed": kinds, "decls_changed": not decl_same}
    if decl_same and not (only_a or only_b or changed):
        res["relation"] = "identical"
    elif not only_b and not changed and (only_a or not decl_same) and _decl_superset(ad, bd):
        res["relation"] = "a_superset"
    elif not only_a and not changed and (only_b or not decl_same) and _decl_superset(bd, ad):
        res["relation"] = "b_superset"
    else:
        res["relation"] = "changed"
    return res


def kind_changes(only_a, only_b):
    """{a's key: b's key} for a procedure that is a Sub on one side and a
    Function on the other under the same name ("sub zipfiles" / "function
    zipfiles"). Only a one-to-one pairing counts; Properties never do."""
    def by_name(keys):
        out = {}
        for k in keys:
            kind, _, name = k.rpartition(" ")
            if kind in ("sub", "function"):
                out.setdefault(name, []).append(k)
        return out
    a, b = by_name(only_a), by_name(only_b)
    return {a[n][0]: b[n][0] for n in sorted(a)
            if n in b and len(a[n]) == 1 and len(b[n]) == 1}


def _decl_superset(big, small):
    """Every declaration line of small also appears in big (order-insensitive)."""
    pool = list(big)
    for d in small:
        if d in pool:
            pool.remove(d)
        else:
            return False
    return True


# Procedures any library module may carry word for word - sharing one says
# nothing about two modules being the same module under two names.
BOILERPLATE_PROCS = {"logit"}


def is_boilerplate(proc_key):
    """True for a procedure key ("sub logit") named in BOILERPLATE_PROCS."""
    return proc_key.split("#")[0].split(" ")[-1].lower() in BOILERPLATE_PROCS


def similarity(a, b):
    """(score, common) - how likely a and b are one module under two names."""
    if a.ctype != b.ctype and not (a.ctype in (T_CLASS, T_DOC) and b.ctype in (T_CLASS, T_DOC)):
        return 0.0, 0
    an = set(k.split("#")[0] for k in a.procs
             if not EVENT_PROCS.match(k.split(" ")[-1]) and not is_boilerplate(k))
    bn = set(k.split("#")[0] for k in b.procs
             if not EVENT_PROCS.match(k.split(" ")[-1]) and not is_boilerplate(k))
    if not an or not bn:
        r = difflib.SequenceMatcher(None, "\n".join(a.decls), "\n".join(b.decls)).ratio()
        return (r if a.decls and b.decls else 0.0), 0
    common = an & bn
    overlap = len(common) / float(min(len(an), len(bn)))
    jacc = len(common) / float(len(an | bn))
    score = (overlap + jacc) / 2.0
    if a.ctype == T_CLASS:
        score = min(score, jacc + 0.25)      # classes share Item/Count/Add names
    return score, len(common)


STRONG, WEAK = 0.6, 0.3


# =========================================================================
# Repo
# =========================================================================

def load_manifest():
    if os.path.exists(MANIFEST):
        with io.open(MANIFEST, "r", encoding="utf-8") as f:
            return json.load(f)
    return {"modules": {}}


def save_manifest(m):
    text = json.dumps(m, indent=2, sort_keys=True) + "\n"
    with io.open(MANIFEST + ".tmp", "w", encoding="utf-8", newline="\r\n") as f:
        f.write(text)
    os.replace(MANIFEST + ".tmp", MANIFEST)


def repo_components():
    """Modules/ and Modules/Deprecated/; the latter marked c.deprecated."""
    comps = {}
    for folder, deprecated in ((MODULES, False), (os.path.join(MODULES, "Deprecated"), True)):
        if not os.path.isdir(folder):
            continue
        for f in sorted(os.listdir(folder)):
            if f.lower().endswith((".bas", ".cls", ".frm")):
                c = Component(os.path.join(folder, f))
                c.deprecated = deprecated
                comps[c.name] = c
    return comps


def renamed_map(manifest, name):
    """{old procedure, lower: (old, new module or None for the same one, new name)}
    from a module's "renamed" entry."""
    out = {}
    for old, new in (manifest.get("modules", {}).get(name, {}).get("renamed") or {}).items():
        mod, _, proc = new.rpartition(".")
        out[old.lower()] = (old, mod or None, proc)
    return out


def removed_map(manifest, name):
    """{procedure, lower: (procedure, reason)} from a module's "removed" entry:
    procedures the repo dropped on purpose, so a file still holding them
    loses nothing by the update - unless the file still calls them."""
    out = {}
    for proc, why in (manifest.get("modules", {}).get(name, {}).get("removed") or {}).items():
        out[proc.lower()] = (proc, why or "no reason given")
    return out


def pending_components():
    """[(file name, Component)] of Pending/ - components set aside for review.
    They are no part of the library: nothing is matched to them, taken from
    them or updated from them. A backup plan only says what is already there."""
    folder = os.path.join(REPO, "Pending")
    out = []
    if os.path.isdir(folder):
        for f in sorted(os.listdir(folder)):
            if os.path.splitext(f)[1].lower() in (".bas", ".cls", ".frm"):
                try:
                    out.append((f, Component(os.path.join(folder, f))))
                except Exception:                 # not a readable export: no evidence either way
                    pass
    return out


def _bare_lines(comp):
    """A component's lines without the VB_Name line and trailing blanks - what
    two exports of one component share whatever name it was stored under."""
    return [l.rstrip() for l in comp.lines
            if l.strip() and not re.match(r'\s*Attribute\s+VB_Name\s*=', l, re.I)]


def pending_match(fc, pending):
    """(whole, text) - where Pending/ already holds this component, or (False, None).

    whole: a Pending file has all of it - the same code (code_diff identical),
    or every one of its procedures with the same code (two components merged
    into one file). A component with no code at all (a module that is all
    comments) is whole only in a file with the very same lines, since any two
    such modules have "the same code".
    Otherwise text names the file sharing most procedures with it."""
    sig = fc.code_signature()[2]
    # Option lines and a class's VERSION/BEGIN/END header are in every export:
    # they are no code to recognise a component by
    frame = re.compile(r"\s*(option\s|version\s|begin\b|end\s*$|multiuse\b|attribute\s)", re.I)
    has_code = bool(sig) or any(not frame.match(d) for d in fc.code_signature()[1])
    best = (0, None)
    for f, pc in pending:
        if not has_code:
            if not pc.code_signature()[2] and _bare_lines(fc) == _bare_lines(pc):
                return True, "Pending/%s (the same lines)" % f
            continue
        if code_diff(fc, pc)["relation"] == "identical":
            return True, "Pending/%s (identical code)" % f
        psig = pc.code_signature()[2]
        same = sum(1 for k in sig if k in psig and psig[k] == sig[k])
        if sig and same == len(sig):
            return True, "Pending/%s (all %d procedures, same code)" % (f, same)
        if same > best[0]:
            best = (same, "Pending/%s (%d of %d procedures the same)" % (f, same, len(sig)))
    return False, best[1]


def repo_proc_index(repo, pending=()):
    """{procedure name, lower: [(module, procedure key, normalised code)]} over
    every repo module, and every Pending file as "Pending/<file>" - where a
    name lives, for split_only_file's hint. A procedure every module may
    carry word for word (LogIt) is left out."""
    out = {}
    for name in sorted(repo):
        for k, code in repo[name].code_signature()[2].items():
            if not is_boilerplate(k):
                out.setdefault(k.rpartition(" ")[2], []).append((name, k, code))
    for f, pc in pending:
        for k, code in pc.code_signature()[2].items():
            if not is_boilerplate(k):
                out.setdefault(k.rpartition(" ")[2], []).append(("Pending/" + f, k, code))
    return out


def split_only_file(fc, rc, keys, repo, manifest, index):
    """Sort the procedures only the file's copy has (code_diff's only_a keys)
    by what the manifest and the rest of the repo know of them:

        moved    "Old -> Module.New": rc's "renamed" sends it to a procedure
                 that exists (in another module, or in rc under a new name)
        retired  "Name (reason)": rc's "removed" - dropped on purpose
        mine     the keys left: procedures only the file has
        also     "Name in Module (same code | code differs)": a hint for a
                 key in mine - another repo module holds a procedure of
                 that name. Nothing is recorded from it.
    """
    moves, gone = renamed_map(manifest, rc.name), removed_map(manifest, rc.name)
    sig = fc.code_signature()[2]
    moved, retired, mine, also = [], [], [], []
    for k in keys:
        pname = proc_names(fc, [k])[0]
        low = k.rpartition(" ")[2]
        mv = moves.get(low)
        home = (repo.get(mv[1]) if mv[1] else rc) if mv else None
        if home is not None and mv[2].lower() in {q.name.lower() for q in home.procs.values()}:
            moved.append("%s -> %s" % (pname, "%s.%s" % (mv[1], mv[2]) if mv[1] else mv[2]))
            continue
        if low in gone:
            retired.append("%s (%s)" % (pname, gone[low][1]))
            continue
        mine.append(k)
        hits = []
        for mod, key, code in index.get(low, []):
            if mod == rc.name:
                continue
            where = ("Deprecated/" if getattr(repo.get(mod), "deprecated", False) else "") + mod
            hits.append("%s (%s)" % (where, "same code" if key == k and code == sig.get(k)
                                     else "code differs"))
        if hits:
            also.append("%s in %s" % (pname, ", ".join(hits)))
    return moved, retired, mine, also


def successor_map(manifest):
    """{deprecated name, lower: (successor, {old proc: new proc})} from "supersedes"."""
    out = {}
    for name, info in manifest.get("modules", {}).items():
        for old, spec in (info.get("supersedes") or {}).items():
            out[old.lower()] = (name, dict((spec or {}).get("procs", {})))
    return out


def alias_map(manifest):
    out = {}
    for name, info in manifest.get("modules", {}).items():
        for a in info.get("aliases", []):
            out[a.lower()] = name
    return out


def match_component(fc, repo, aliases):
    """Find the repo module this file component is. Returns a dict."""
    by_lower = {k.lower(): k for k in repo}
    if fc.name.lower() in by_lower:
        rn = by_lower[fc.name.lower()]
        score, _ = similarity(fc, repo[rn])
        rel = code_diff(fc, repo[rn])["relation"]
        if rel != "identical" and score < 0.2 and fc.procs and repo[rn].procs:
            return {"how": "name", "repo": rn, "score": score,
                    "warn": "same name as repo %s but almost no code in common" % rn}
        return {"how": "name", "repo": rn, "score": score}
    if fc.name.lower() in aliases:
        return {"how": "alias", "repo": aliases[fc.name.lower()], "score": 1.0}
    scored = []
    for rn, rc in repo.items():
        if getattr(rc, "deprecated", False):
            continue        # by name or former name only (vbu 1.24)
        s, common = similarity(fc, rc)
        d = code_diff(fc, rc)
        if d["relation"] == "identical":
            s = 1.0
        elif common and s >= STRONG and not d["changed"] and                 (not d["only_a"] or not d["only_b"]):
            # a small module: every procedure one side has is in the other,
            # word for word - one shared name is then evidence enough
            common = max(common, 2)
        scored.append((s, common, rn))
    scored.sort(reverse=True)
    strong = [x for x in scored if x[0] >= STRONG and (x[1] >= 2 or x[0] == 1.0)]
    weak = [x for x in scored if WEAK <= x[0] < STRONG or (x[0] >= STRONG and x[1] < 2 and x[0] < 1.0)]
    if len(strong) == 1:
        return {"how": "content", "repo": strong[0][2], "score": round(strong[0][0], 2)}
    if len(strong) > 1:
        return {"how": "ambiguous", "candidates": [(x[2], round(x[0], 2)) for x in strong],
                "warn": "matches several repo modules (split or merge?): " +
                        ", ".join("%s %.0f%%" % (x[2], x[0] * 100) for x in strong)}
    if weak:
        return {"how": "partial", "candidates": [(x[2], round(x[0], 2)) for x in weak[:3]],
                "warn": "partly resembles " +
                        ", ".join("%s %.0f%%" % (x[2], x[0] * 100) for x in weak[:3])}
    return {"how": "none"}


# =========================================================================
# Planning
# =========================================================================

def fingerprint(comp):
    """SHA-1 of exactly what code_diff compares: attributes, declarations and
    every procedure body. Comments and documentation do not change it.
    Declarations as they were read before vbu 1.21 - with the VBE's
    VB_VarHelpID lines - so verdicts and history recorded earlier still
    match the same copy - and, from vbu 1.35, with one-line procedures read
    as before too (Component._fingerprint_reading)."""
    attrs, _, _ = comp.code_signature()
    return _fingerprint_parts(attrs, comp.decls_fp, comp.body_fp)


def git_revisions(rel_path):
    """(short hash, date) of every commit that touched rel_path, newest first.
    -m keeps merge commits: a version can exist only in a merge (vbu 1.36).
    A merge is listed once per parent, so each hash is kept once."""
    rc, out = git("log", "--follow", "-m", "--format=%h|%ad", "--date=short", "--", rel_path)
    if rc != 0:
        return []
    revs, done = [], set()
    for l in out.splitlines():
        if "|" in l:
            h, date = l.split("|", 1)
            if h not in done:
                done.add(h)
                revs.append((h, date))
    return revs


def provenance(fc, rc, manifest):
    """Why the file's copy is known to be behind the repo's, or None.
    First the fingerprints recorded at backup; then the repo's Git history."""
    fp = fingerprint(fc)
    for s in manifest.get("modules", {}).get(rc.name, {}).get("seen", []):
        if s.get("sha1") == fp:
            if str(s.get("from", "")).startswith("repo history "):
                return "its code is the repo's own as of %s (%s), and the repo has changed since" % (
                    s["from"][len("repo history "):], s.get("date", "?"))
            return "the repo has seen this very copy (the backup of %s on %s) and has changed since" % (
                s.get("from", "?"), s.get("date", "?"))
    rel = os.path.relpath(rc.path, REPO).replace("\\", "/")
    ext = os.path.splitext(rc.path)[1]
    for h, date in git_revisions(rel)[1:]:
        r = subprocess.run(["git", "-C", REPO, "show", "%s:%s" % (h, rel)], capture_output=True)
        if r.returncode != 0:
            continue
        blob = r.stdout
        tmp = os.path.join(scratch_dir("vbu-rev-"), rc.name + ext)
        with io.open(tmp, "wb") as f:
            f.write(blob)
        try:
            if code_diff(fc, Component(tmp))["relation"] == "identical":
                return "its code is the repo's own as of %s (%s), and the repo has changed since" % (h, date)
        finally:
            shutil.rmtree(os.path.dirname(tmp), ignore_errors=True)
    return None


def reverse_renames(manifest):
    """vbu's own rewrites, new name -> old, lower-case, for find_verdict_carried:
    (tokens, qualified, modules) where tokens maps a bare name (enum members,
    a procedure renamed in its own module), qualified maps "module.proc" to
    "module.proc" (a procedure moved to another module), and modules maps a
    module's name to the list of its former names (aliases)."""
    tokens, qualified, modules = {}, {}, {}
    for name, spec in (manifest.get("modules") or {}).items():
        for enum, m in ((spec or {}).get("members") or {}).items():
            for old, new in (m.get("renamed") or {}).items():
                tokens[new.lower()] = old.lower()
        for old, new in ((spec or {}).get("renamed") or {}).items():
            mod, _, proc = new.rpartition(".")
            if mod:
                qualified[(mod + "." + proc).lower()] = (name + "." + old).lower()
                if proc.lower() != old.lower():
                    tokens[proc.lower()] = old.lower()
            else:
                tokens[proc.lower()] = old.lower()
        aliases = [a.lower() for a in ((spec or {}).get("aliases") or [])]
        if aliases:
            modules[name.lower()] = aliases
    return tokens, qualified, modules


def _undo_line(line, tokens, qualified, modules_choice):
    """One normalized (lower-case) code line with vbu's rewrites undone,
    outside string literals."""
    def fix(seg):
        def dotted(m):
            pair = (m.group(1) + "." + m.group(2)).lower()
            if pair in qualified:
                return qualified[pair]
            mod = modules_choice.get(m.group(1))
            return (mod or m.group(1)) + "." + tokens.get(m.group(2), m.group(2))
        seg = re.sub(r"(?<![\w.])([a-z_]\w*)\.([a-z_]\w*)", dotted, seg)
        return re.sub(r"(?<![\w.])([a-z_]\w*)(?![\w.])",
                      lambda m: tokens.get(m.group(1), m.group(1)), seg)
    out, last = [], 0
    for m in re.finditer(r'"(?:[^"]|"")*"', line):
        out.append(fix(line[last:m.start()]))
        out.append(m.group(0))
        last = m.end()
    out.append(fix(line[last:]))
    return "".join(out)


def _fingerprint_parts(attrs, decls, body):
    h = hashlib.sha1()
    for part in (attrs, decls):
        h.update("\n".join(part).encode("utf-8", "replace"))
        h.update(b"\x00")
    for k in sorted(body):
        h.update(k.encode("utf-8", "replace") + b"\x01")
        h.update("\n".join(body[k]).encode("utf-8", "replace") + b"\x00")
    return h.hexdigest()


def undone_fingerprints(comp, manifest, most=64):
    """Fingerprints of comp's code with vbu's own rewrites undone - one per
    choice of former name for each renamed module the code qualifies a call
    with, at most `most`. Empty when there is nothing to undo."""
    tokens, qualified, modules = reverse_renames(manifest)
    attrs, _, _ = comp.code_signature()
    decls, body = comp.decls_fp, comp.body_fp
    text = "\n".join(decls + [c for v in body.values() for c in v])
    used = [m for m in modules if re.search(r"(?<![\w.])" + re.escape(m) + r"\.", text)]
    if not used and not any(re.search(r"(?<![\w.])" + re.escape(k) + r"(?![\w])", text)
                            for k in list(tokens) + list(qualified)):
        return []
    choices = [{}]
    for m in used:
        choices = [dict(c, **{m: a}) for c in choices for a in modules[m]][:most]
    out = []
    for ch in choices:
        fp = _fingerprint_parts(attrs, [_undo_line(x, tokens, qualified, ch) for x in decls],
                                {k: [_undo_line(x, tokens, qualified, ch) for x in v]
                                 for k, v in body.items()})
        if fp not in out:
            out.append(fp)
    return out


def find_verdict_carried(manifest, comp):
    """(repo module, entry, carried) for comp: find_verdict on its fingerprint,
    then on undone_fingerprints - the same code before vbu's own rewrites
    (vbu 1.22). carried is True when only the second found it."""
    name, v = find_verdict(manifest, fingerprint(comp))
    if v:
        return name, v, False
    for fp in undone_fingerprints(comp, manifest):
        name, v = find_verdict(manifest, fp)
        if v:
            return name, v, True
    return None, None, False


def find_verdict(manifest, fp):
    """(repo module, entry) of the verdict recorded for this exact code, or
    (None, None). Looked up under every module: a fingerprint is the code
    itself, so a copy that maps to several modules, or to none, is found too.
    Then the top-level "verdicts" list - project code that is no module's
    copy - whose entries give None for the module."""
    for name in sorted(manifest.get("modules", {})):
        for v in manifest["modules"][name].get("verdicts", []):
            if v.get("sha1") == fp:
                return name, v
    for v in manifest.get("verdicts", []):        # project code, no module's copy
        if v.get("sha1") == fp:
            return None, v
    return None, None


def verdict_text(name, v):
    """'this exact copy was judged damaged ... on 26-10-08 (why, from where)'."""
    what = {"older": "older than the repo's %s" % name,
            "damaged": "a damaged copy of %s" % name,
            "project-fork": "a project's own variant of %s" % name,
            "project": "project code, not a copy of any library module"}.get(v.get("verdict"),
                                                                      v.get("verdict"))
    return "this exact copy was judged %s on %s (%s; from %s)" % (
        what, v.get("date", "?"), v.get("reason") or "no reason given", v.get("from", "?"))


def carried_text(name, v, carried):
    """verdict_text, saying so when it was carried across vbu's own rewrites."""
    s = verdict_text(name, v)
    if carried:
        s = s.replace("this exact copy was judged",
                      "this copy, but for vbu's own renames since, was judged", 1)
    return s


PROC_NAME_RE = re.compile(r'^\s*(?:(?:private|public)\s+)?const\s+proc_name(?:\s+as\s+string)?\s*=\s*'
                          r'"((?:[^"]|"")*)"\s*$', re.I)


def is_own_label(proc, label):
    """True when label is proc's own name - its PROC_NAME, for the log. In a
    Property, also "Name [Get]" (Let, Set the same) - the one property form."""
    if label.lower() == proc.name.lower():
        return True
    return proc.kind.startswith("property") and re.match(
        re.escape(proc.name) + r" \[(?:get|let|set)\]$", label, re.I) is not None


def string_literals(comps):
    """{component: its string literals, joined} - for names Application.Run may use.
    A PROC_NAME constant inside the procedure it names is that procedure's log
    label, never a call, and is left out; one in another procedure (a copied
    label) or at module level stays in."""
    out = {}
    for c in comps:
        starts = sorted((p.start, p) for p in c.procs.values())
        found = []
        for i, line in enumerate(c.lines):
            code, _ = split_comment(line)
            m = PROC_NAME_RE.match(code)
            if m:
                owner = None
                for start, p in starts:
                    if start > i:
                        break
                    owner = p                 # the last procedure opened above this line
                if owner is not None and is_own_label(owner, m.group(1)):
                    continue
            found += re.findall(r'"(?:[^"]|"")*"', code)
        out[c.name] = "\n".join(found)
    return out


def lost_procs(fc, keys, strings):
    """Split the procedures only the file has into (lost, dropped): dropped ones are
    Private, in a standard module, class or form, not an event or Auto_ procedure,
    and not named in a string in any OTHER component - nothing outside the
    component can reach them. In a class or form a Private name with "_" in it
    also counts as reachable: Obj_Event (a WithEvents or control handler) and
    Iface_Member (Implements) are called from outside under that form.
    The module's own strings (its PROC_NAME constants) go with it."""
    strings = "\n".join(s for name, s in strings.items() if name != fc.name)
    lost, dropped = [], []
    for k in keys:
        p = fc.procs.get(k)
        name = p.name if p is not None else k.split(" ", 1)[-1]
        if (p is not None and p.scope == "private" and fc.ctype in (T_STD, T_CLASS, T_FORM)
                and not EVENT_PROCS.match(name) and not name.lower().startswith("auto_")
                and not (fc.ctype != T_STD and "_" in name)
                and not re.search(r"\b" + re.escape(name) + r"\b", strings, re.I)):
            dropped.append(name)
        else:
            lost.append(k)
    return lost, dropped


def names_proc(literal, pname, quals):
    """True when a whole string literal names pname as Application.Run and
    OnAction take it: "Proc", "Module.Proc", "Project.Module.Proc", each
    optionally after a document prefix "Book.xlsm!" or "'Book.xlsm'!".
    Module must be in quals (lower-case). Case-insensitive, spaces trimmed."""
    s = literal[1:-1].replace('""', '"').strip().lower() if literal.startswith('"') else literal.strip().lower()
    s = s.rpartition("!")[2].strip()
    parts = [p.strip() for p in s.split(".")]
    if parts[-1] != pname.lower():
        return False
    return len(parts) == 1 or (len(parts) in (2, 3) and parts[-2] in quals)


def file_callers(fc, quals, pname, comps, strings, string_quals=None):
    """Where the file's components other than fc still reach pname, a procedure
    fc holds: [(component, how)], how "code" or the string literal naming it.
    Code: a bare pname in a component that does not define pname itself, or
    Q.pname for Q in quals (fc's names, lower-case). Strings: a literal that is
    as a whole the procedure's name (names_proc), qualified, if at all, by one
    of string_quals (default quals) - not one that merely contains the word,
    so "Error setting test mode" is no call to test. The components' own
    PROC_NAME labels are left out (string_literals). A name built by
    concatenation ("Tools_X." & name) is not seen."""
    string_quals = quals if string_quals is None else string_quals
    low = pname.lower()
    inst = fc.ctype in (T_CLASS, T_FORM)
    out = []
    for c in comps:
        if c is fc:
            continue
        own = low in {p.name.lower() for p in c.procs.values()}
        how = None
        if inst:
            # a member of an instance: a bare Name elsewhere is something else
            # (vbu 1.25); v.Name for v As fc, or .Name in a With on it, is a call
            code_lines = c.lines[c.code_start:]
            probe, _ = rewrite_instance_members(code_lines, [(set(quals), pname, None, "\x01", True)],
                                                {q: fc for q in quals})
            if probe != code_lines:
                how = "code"
        for line in c.decls + [x for p in c.procs.values() for x in p.code]:
            s = strings_blanked(line)
            for m in re.finditer(r"(?<!\w)" + re.escape(low) + r"\b", s):
                before = s[:m.start()]
                if how:
                    break
                if re.search(r"\.\s*$", before):
                    q = re.search(r"(?:^|[^\w.])([a-z_]\w*)\s*\.\s*$", before)
                    if not (q and q.group(1) in quals):
                        continue              # obj.Name, another object's member
                elif own or inst:
                    continue                  # a bare Name reaches the component's own,
                                              # and is never a class / form member
                how = "code"
                break
            if how:
                break
        if how is None:
            hit = next((lit for lit in re.findall(r'"(?:[^"]|"")*"', strings.get(c.name, ""))
                        if names_proc(lit, pname, string_quals)), None)
            if hit:
                how = hit
        if how:
            out.append((c.name, how))
    return out


def breaking_notes(manifest, name):
    """A module's manifest "breaking" list: [(proc, since, note)]."""
    out = []
    for e in manifest.get("modules", {}).get(name, {}).get("breaking") or []:
        if e.get("proc") and e.get("since"):
            out.append((e["proc"], str(e["since"]), e.get("note") or "no note given"))
    return out


def caller_warnings(fc, rc, d, comps, strings, manifest):
    """Warnings for an update that replaces fc with rc: each Public procedure
    whose header changes in a way a caller can feel (signature_changes), and
    each manifest "breaking" note the update crosses, when another of the
    file's components calls it. d is code_diff(fc, rc)."""
    quals = {fc.name.lower(), rc.name.lower()} | {
        a.lower() for a in manifest.get("modules", {}).get(rc.name, {}).get("aliases", [])}

    by_comp = {c.name: c for c in comps}
    inst = fc.ctype in (T_CLASS, T_FORM)

    def where(pname):
        # A string is left out when its component has a procedure of that
        # name (the string labels its own, as WriteLog's ProcName does), or
        # when it is bare and pname is a class or form member, which no
        # name alone reaches.
        hits = []
        for c, how in file_callers(fc, quals, pname, comps, strings):
            if how != "code":
                own = by_comp.get(c)
                if own is not None and pname.lower() in {p.name.lower() for p in own.procs.values()}:
                    continue
                if inst and "." not in how:
                    continue
            hits.append("%s (%s)" % (c, "code" if how == "code" else "in the string " + how))
        return ", ".join(hits)

    out = []
    for k in d["changed"]:
        old = fc.procs.get(k)
        new = rc.procs.get(d["kind_changed"].get(k, k))
        if old is None or new is None or old.scope == "private":
            continue
        changes = signature_changes(old, new)
        callers = where(old.name) if changes else ""
        if callers:
            out.append("%s.%s %s - check its callers: %s"
                       % (rc.name, new.name, "; ".join(changes), callers))
    for proc, since, note in breaking_notes(manifest, rc.name):
        if fc.version() and vcmp(fc.version(), since) >= 0:
            continue                          # the file is past it already
        if rc.version() and vcmp(rc.version(), since) < 0:
            continue                          # not in the version coming in
        callers = where(proc)
        if callers:
            out.append("%s.%s changed in %s (manifest \"breaking\"): %s - check its callers: %s"
                       % (rc.name, proc, since, note, callers))
    return out


def load_staging(staging):
    with io.open(os.path.join(staging, "components.json"), "r", encoding="utf-8-sig") as f:
        meta = json.load(f)
    comps = []
    for c in meta["components"]:
        p = os.path.join(staging, "export", c["file"])
        if not os.path.exists(p):
            continue
        comp = Component(p, c["type"])
        comp.meta = c
        comps.append(comp)
    return meta, comps


def describe(d):
    bits = []
    kinds = d.get("kind_changed") or {}
    if d["changed"]:
        bits.append("changed: " + ", ".join(
            "%s (%s in the repo)" % (k, kinds[k].split(" ", 1)[0]) if k in kinds else k
            for k in d["changed"]))
    if d["only_a"]:
        bits.append("only in file: " + ", ".join(d["only_a"]))
    if d["only_b"]:
        bits.append("only in repo: " + ", ".join(d["only_b"]))
    if d["decls_changed"]:
        bits.append("declarations differ")
    return "; ".join(bits)


def plan_backup(meta, comps, repo, manifest, include, pending=()):
    aliases = alias_map(manifest)
    items = []
    universe = dict(repo)
    for c in comps:
        if c.ctype != T_DOC:
            universe.setdefault(c.name, c)
    include_l = set(n.lower() for n in include)
    index = repo_proc_index(repo, pending)
    for fc in comps:
        it = {"component": fc.name, "type": TYPE_NAMES.get(fc.ctype, str(fc.ctype)),
              "file": fc.meta["file"], "version": fc.version()}
        if fc.ctype == T_DOC:
            it.update(action="skip", reason="document module (sheet/ThisWorkbook/ThisDocument)")
            items.append(it)
            continue
        vname, v, carried = find_verdict_carried(manifest, fc)
        if v:
            it.update(action="judged", verdict=v.get("verdict"), repo=vname,
                      repo_version=repo[vname].version() if vname in repo else v.get("repo_version"),
                      reason=carried_text(vname, v, carried) + " - not backed up")
            items.append(it)
            continue
        m = match_component(fc, repo, aliases)
        it["match"] = m
        if m["how"] in ("name", "alias", "content"):
            rc = repo[m["repo"]]
            it["repo"] = rc.name
            it["repo_version"] = rc.version()
            d = code_diff(fc, rc)
            # what the manifest already settles is not "only in file" (v1.38)
            moved, retired, mine, also = split_only_file(fc, rc, d["only_a"], repo, manifest, index)
            bits = [describe(dict(d, only_a=mine))]
            if moved:
                bits.append("moved in the repo: " + ", ".join(moved))
            if retired:
                bits.append("removed in the repo on purpose: " + ", ".join(retired))
            if also:
                bits.append("also in the repo: " + "; ".join(also))
            it["diff"] = "; ".join(b for b in bits if b)
            it.update(only_file=proc_names(fc, mine), only_repo=proc_names(rc, d["only_b"]),
                      changed_procs=proc_names(fc, d["changed"]), decls_changed=d["decls_changed"],
                      moved_procs=moved, removed_procs=retired, also_in=also)
            rel, vc = d["relation"], vcmp(fc.version(), rc.version())
            # ... and no addition either (v1.39): the relation is read without
            # them, so a copy whose only extras the repo moved or removed is
            # behind the repo, not ahead of it
            settled = [x.split(" -> ", 1)[0] for x in moved] + [x.split(" (", 1)[0] for x in retired]
            if settled:
                rel = code_diff(fc, rc, set(d["only_a"]) - set(mine))["relation"]
            # taking such a copy would put those procedures back
            back = ("higher version, but its only additions are procedures the repo moved or "
                    "removed (%s)" % ", ".join(settled))
            gaps = fc.doc_gaps(as_name=rc.name)
            known = None
            if not m.get("warn") and rel in ("a_superset", "changed") and vc != 1:
                known = provenance(fc, rc, manifest)      # a past repo version? (vbu 1.26)
            if m.get("warn"):
                it.update(action="conflict", reason=m["warn"])
            elif known:
                it.update(action="none", reason="the file is behind the repo - " + known)
            elif settled and vc == 1 and rel in ("identical", "b_superset"):
                it.update(action="warn", reason=back)
            elif rel == "identical":
                if vc == 1:
                    it.update(action="take", reason="same code, file has the higher version "
                              "(documentation change)")
                elif settled:
                    it.update(action="none", reason="the file is behind the repo: its only extra "
                              "procedures were moved or removed there (%s)" % ", ".join(settled))
                else:
                    it.update(action="none", reason="same code as the repo")
            elif rel == "a_superset":
                if vc == 1:
                    it.update(action="take", reason="file adds to the repo code")
                elif fc.version() is None:
                    it.update(action="needs-docs", reason="file adds to the repo code but has "
                              "no version: document it and give it v%s" % bump(rc.version()))
                else:
                    it.update(action="needs-bump", reason="file adds to the repo code but its "
                              "version is not higher than the repo's %s: bump it to %s"
                              % (rc.version(), bump(rc.version())))
            elif rel == "b_superset":
                if vc == 1:
                    it.update(action="take", reason="higher version that removes code from "
                              "the repo copy - check it was meant")
                else:
                    it.update(action="none", reason="the file is behind the repo")
            else:
                if vc == 1:
                    it.update(action="take", reason="higher version")
                elif vc == -1:
                    it.update(action="warn", reason="the file has edits the repo lacks but a "
                              "LOWER version - edits made without a version bump?")
                else:
                    it.update(action="conflict", reason="code differs and the versions (%s / %s) "
                              "cannot decide it" % (fc.version(), rc.version()))
            if it["action"] == "take" and gaps:
                it["action"] = "needs-docs"
                it["reason"] += "; documentation incomplete"
            if it["action"] in ("take", "needs-docs", "needs-bump") and fc.name != rc.name:
                it["rename_to"] = rc.name
            # a copy on its way into the repo goes in whole: held until the
            # procedures the repo moved or removed are out of it (v1.40)
            if settled and it["action"] in ("take", "needs-docs", "needs-bump"):
                it["action"] = "needs-strip"
                it["reason"] += ("; it still holds procedures the repo moved or removed (%s): "
                                 "take them out of the staged copy first" % ", ".join(settled))
            it["doc_gaps"] = gaps
        elif m["how"] in ("ambiguous", "partial"):
            it.update(action="conflict", reason=m["warn"])
        else:
            wanted = (fc.name.startswith(PREFIXES) or fc.name.lower() in include_l
                      or fc.is_library())
            if not wanted:
                it.update(action="review", reason="not a Tools_ module - include it by name "
                          "if it is reusable")
                it["summary"] = summarize(fc)
            else:
                gaps = fc.doc_gaps()
                it["doc_gaps"] = gaps
                if gaps or not fc.version():
                    it.update(action="needs-docs", reason="new to the repo; document it as v1.0"
                              if not fc.version() else "new to the repo; documentation incomplete")
                else:
                    it.update(action="new", reason="new to the repo")
        # what nothing settles may be waiting in Pending/ already (v1.41): a
        # component it holds whole asks for nothing more from this backup
        if pending and it["action"] in ("conflict", "warn", "review"):
            whole, where = pending_match(fc, pending)
            if whole:
                it["was"] = "%s: %s" % (it["action"], it["reason"])
                it.update(action="pending", reason="already set aside in %s - nothing to do here; "
                          "it is decided there" % where)
            elif where:
                it["in_pending"] = where
        if it["action"] in ("take", "new", "needs-docs", "needs-bump", "needs-strip", "conflict",
                            "warn"):
            it["dep_warnings"] = dependency_warnings(fc, universe)
            it["platform_warnings"] = platform_warnings(fc)
        w = undefined_bytes_warning(fc)
        if w and it["action"] not in ("skip", "review", "none"):
            it["byte_warning"] = w
        items.append(it)
    candidate_ties(items, comps, repo)
    return items


def summarize(fc):
    pubs = [p.name for p in fc.procs.values() if p.scope != "private"]
    return {"procs": len(fc.procs), "public": pubs[:12], "purpose": fc.purpose(),
            "lines": len(fc.lines)}


def deps_text(comp):
    """The banner's Dependencies section as one string, continuation lines included."""
    out, inside = [], False
    for l in (l.strip() for l in comp.header_region()):
        if re.match(r"^'\s*Dependencies\s*:", l, re.I):
            inside = True
            continue
        if not inside:
            continue
        body = l[1:].strip() if l.startswith("'") else ""
        if not body or l.startswith("'==="):
            break
        if re.match(r"^[A-Z][\w ]*:\s*$", body):            # next section heading
            break
        out.append(body)
    return " ".join(out)


def candidate_ties(items, comps, repo):
    """Mark each review item cand / near / project by what ties it to the file's own code.

    A tie is a name the component uses that another of the file's project
    components defines (a Public procedure, constant, variable, enum, type,
    or the component's own name). Library code - repo modules and the
    file's copies of them - is no tie. A component whose ties all lead to
    other cand components is cand with them, so a group that only calls
    itself comes out together. A standard module with no procedures
    (Global_Constants) is the project's shared data: it is "data", never
    cand, and a tie to it is a project tie. near: at most CAND_NEAR names
    tie it to project code. Calls made by name in a string
    (Application.Run "X") are not seen.
    """
    by_name = dict((c.name, c) for c in comps)
    review = [i for i in items if i["action"] == "review" and i["component"] in by_name]
    if not review:
        return
    project = set(i["component"] for i in review)
    project |= set(c.name for c in comps if c.ctype == T_DOC)
    project |= set(i["component"] for i in items
                   if i["action"] == "judged" and i.get("verdict") == "project")
    library = dict(repo)
    for i in items:
        if i["component"] not in project and i["component"] in by_name:
            library.setdefault(i.get("repo") or i["component"], by_name[i["component"]])

    ties = {}
    for it in review:
        fc = by_name[it["component"]]
        toks = fc.used_tokens() - fc.defined_names()
        t = {}
        for other in sorted(project):
            if other == fc.name or other not in by_name:
                continue
            hits = sorted(toks & by_name[other].public_symbols())
            if hits:
                t[other] = hits
        ties[fc.name] = t

    data = set(i["component"] for i in review
               if by_name[i["component"]].ctype == T_STD and not by_name[i["component"]].procs)
    cand = set(i["component"] for i in review) - data
    changed = True
    while changed:
        changed = False
        for n in sorted(cand):
            if any(o not in cand for o in ties[n]):
                cand.discard(n)
                changed = True

    for it in review:
        n = it["component"]
        fc = by_name[n]
        outside = dict((o, h) for o, h in ties[n].items() if o not in cand)
        names = sorted(set(h for hs in outside.values() for h in hs))
        it["fit"] = ("data" if n in data else "cand" if n in cand else
                     "near" if len(names) <= CAND_NEAR else "project")
        it["ties"] = ["%s (%s)" % (o, ", ".join(h)) for o, h in sorted(outside.items())]
        it["with"] = sorted(o for o in ties[n] if o in cand)
        # project code that leans on it: high for the project's own state
        # (Globals_StateManager), low for a tool
        it["project_users"] = sorted(o for o, t in ties.items() if n in t and o not in cand)
        mine = fc.public_symbols()
        word = re.compile(r"\b%s\b" % re.escape(n), re.I)
        used_by = []
        for lname, lc in sorted(library.items()):
            if word.search(deps_text(lc)) or \
                    (lc.used_tokens() - lc.defined_names()) & mine:
                used_by.append(lname)
        it["library_uses"] = used_by


def bump(v):
    if not v:
        return "1.0"
    t = list(vtuple(v))
    if len(t) == 1:
        t.append(0)
    t[-1] += 1
    return ".".join(str(x) for x in t)


# =========================================================================
# Change Log archive (vbu 1.27)
# =========================================================================
# A module's header keeps its newest LOG_KEEP Change Log entries, written
# short: what changed. ChangeLogs/<Module>.txt keeps every entry in full,
# newest first - the header is the summary, the archive the record.

def comment_indent(ln):
    """Columns between a comment line's apostrophe and its text."""
    s = ln.strip()[1:].expandtabs(4)
    return len(s) - len(s.lstrip())


def changelog_span(lines):
    """(head, end): the "Change Log:" line and the line after its section -
    the next section (the first line back at the "Change Log:" line's
    indent, in a log whose entries are deeper than that), the closing banner
    rule, or the first line that is not a comment. None when no Change Log
    comes before the first procedure."""
    for i, ln in enumerate(lines):
        code, _ = split_comment(ln)
        if PROC_RE.match(code.strip()):
            return None
        if LOG_HEAD_RE.match(ln):
            j, base, deeper = i + 1, comment_indent(ln), False
            while j < len(lines) and lines[j].lstrip().startswith("'") \
                    and not lines[j].lstrip().startswith("'===="):
                if LOG_ENTRY_RE.match(lines[j]) and comment_indent(lines[j]) > base:
                    deeper = True
                elif deeper and lines[j].strip() != "'" and comment_indent(lines[j]) <= base:
                    break
                j += 1
            return i, j
    return None


def header_entries(lines, span):
    """(lead, entries, tail) of a Change Log section: the lines above its
    first entry, [(version, [lines])] in header order, and the blank comment
    lines that close the section. The pointer line is dropped."""
    head, end = span
    lead, entries, tail = [], [], []
    for ln in lines[head + 1:end]:
        if LOG_POINTER_RE.match(ln):
            continue
        m = LOG_ENTRY_RE.match(ln.rstrip())
        if m:
            entries.append((m.group(1), [ln]))
        elif entries:
            entries[-1][1].append(ln)
        else:
            lead.append(ln)
    if entries:
        body = entries[-1][1]
        while len(body) > 1 and re.match(r"^\s*'\s*$", body[-1]):
            tail.insert(0, body.pop())
    return lead, entries, tail


def archive_line(ln):
    """A header line as the archive holds it: no apostrophe, three spaces less."""
    s = re.sub(r"^\s*'", "", ln.rstrip(), count=1)
    return re.sub(r"^ {1,3}", "", s)


def archive_preamble(name):
    return ["%s - Change Log" % name,
            "",
            "Every entry in full, newest first. The module's header keeps the newest",
            "%d, shortened to what changed; the reasons and the detail are here." % LOG_KEEP,
            "Kept by scripts/vbu.py in the VBA-Utilities repo: a backup adds each new",
            "entry as the header words it, and it can be expanded here afterwards.",
            ""]


def parse_archive(text):
    """[(version, [lines])] as stored, newest first."""
    entries = []
    for ln in text.replace("\r\n", "\n").split("\n"):
        m = ARCHIVE_ENTRY_RE.match(ln)
        if m:
            entries.append((m.group(1), [ln.rstrip()]))
        elif entries:
            entries[-1][1].append(ln.rstrip())
    for _, body in entries:
        while len(body) > 1 and not body[-1].strip():
            body.pop()
    return entries


def render_archive(name, entries):
    out = archive_preamble(name)
    for _, body in entries:
        out += body + [""]
    return "\r\n".join(out)


def archive_changelog(text, name, archive_text=None, repo_text=None, keep=LOG_KEEP):
    """Archive a module's Change Log and trim its header to `keep` entries.

    text: the module as read_raw gives it. archive_text: ChangeLogs/<name>.txt
    as it stands, None when there is none. repo_text: the repo's copy of the
    module; its header's wording wins for a version both headers hold, so a
    backup from a file that predates the short wording does not bring the
    long wording back.

    Every header entry the archive lacks goes into it word for word; an entry
    it already holds is left as it is there. The header keeps its newest
    `keep` entries and ends with the pointer line.
    Returns (text, archive_text, notes). Nothing changes when the module has
    no Change Log or names one version twice."""
    nl = "\r\n" if "\r\n" in text else "\n"
    lines = text.replace("\r\n", "\n").split("\n")
    span = changelog_span(lines)
    if span is None:
        return text, archive_text, ["no Change Log - nothing archived"]
    lead, entries, tail = header_entries(lines, span)
    if not entries:
        return text, archive_text, ["Change Log has no entries - nothing archived"]
    vers = [v for v, _ in entries]
    dup = sorted(set(v for v in vers if vers.count(v) > 1), key=vtuple)
    if dup:
        return text, archive_text, ["Change Log names v%s more than once - not archived; "
                                    "fix the header first" % ", v".join(dup)]
    notes = []
    if repo_text:
        rl = repo_text.replace("\r\n", "\n").split("\n")
        rs = changelog_span(rl)
        if rs:
            ours = dict(header_entries(rl, rs)[1])
            entries = [(v, ours.get(v, b)) for v, b in entries]
    archived = parse_archive(archive_text) if archive_text else []
    have = set(v for v, _ in archived)
    added = [(v, [archive_line(l) for l in b]) for v, b in entries if v not in have]
    if added or archive_text is None:
        merged = sorted(archived + added, key=lambda e: vtuple(e[0]), reverse=True)
        archive_text = render_archive(name, merged)
        if added:
            notes.append("archived %s" % ", ".join("v" + v for v, _ in added))
    if len(entries) > keep:
        notes.append("header trimmed from %d to %d entries" % (len(entries), keep))
    kept = entries[:keep]
    out = lines[:span[0] + 1] + lead + [l for _, b in kept for l in b] + \
        [LOG_POINTER % name] + tail + lines[span[1]:]
    # The pointer line is rebuilt on every pass; say so when that is the change,
    # or a check reports nothing for a module it fails (CI run 44429383304).
    old_ptr = [ln.rstrip() for ln in lines[span[0] + 1:span[1]] if LOG_POINTER_RE.match(ln)]
    if not old_ptr:
        notes.append("pointer line added")
    elif len(old_ptr) > 1:
        notes.append("pointer line kept once (was %d)" % len(old_ptr))
    elif old_ptr[0] != LOG_POINTER % name:
        notes.append("pointer line reworded")
    elif out != lines:
        no_ptr = lambda ls: [ln for ln in ls if not LOG_POINTER_RE.match(ln)]
        if not notes and no_ptr(out) == no_ptr(lines):
            notes.append("pointer line moved to the end of the Change Log")
    return nl.join(out), archive_text, notes


def archive_path(name):
    return os.path.join(CHANGELOGS, name + ".txt")


def read_archive(name):
    p = archive_path(name)
    return read_raw(p) if os.path.exists(p) else None


def write_archive(name, text):
    """Through a temporary file: the archive may be the only copy of a wording."""
    if not os.path.isdir(CHANGELOGS):
        os.makedirs(CHANGELOGS)
    p = archive_path(name)
    write_text(p + ".tmp", text)
    if os.path.getsize(p + ".tmp") == 0:
        os.remove(p + ".tmp")
        raise IOError("archive for %s came out empty - not written" % name)
    os.replace(p + ".tmp", p)


def plan_update(meta, comps, repo, manifest, staging):
    """Plan an update. A replacement whose incoming code needs a newer copy of a
    module the file keeps (skipped or conflicting) is held back, and the plan is
    redone without it - holding one back can change what the rest needs."""
    held = {}                                   # file component -> reason
    while True:
        plan = _plan_update_once(meta, comps, repo, manifest, staging, held)
        if not plan["blocked"]:
            return plan
        held.update(plan["blocked"])


def _plan_update_once(meta, comps, repo, manifest, staging, held):
    aliases = alias_map(manifest)
    successors = successor_map(manifest)
    items, warnings = [], []
    replaced = {}            # file comp name -> repo name
    removed = {}             # file comp name -> the successor that makes it redundant
    taken = {}               # successor name -> file comp already being replaced by it
    proc_renames = {}        # old procedure name -> new, from "supersedes"
    member_moves = []        # (file component, modules it was called through, old, new module, new name, same module?)
    move_src = {}            # file component -> the repo module whose "renamed" moved its procedures
    by_name = {c.name.lower(): c for c in comps}
    strings = string_literals(comps)
    for fc in comps:
        if fc.ctype == T_DOC:
            continue
        m = match_component(fc, repo, aliases)
        if m["how"] == "none":
            continue
        it = {"component": fc.name, "type": TYPE_NAMES.get(fc.ctype), "version": fc.version(),
              "match": m}
        vname, v, carried = find_verdict_carried(manifest, fc)
        if v:
            it["verdict"] = v.get("verdict")
            judged = carried_text(vname, v, carried)
            if v.get("verdict") not in ("older", "damaged") or m.get("repo") != vname:
                if v.get("verdict") in ("project-fork", "project"):
                    why = " - kept: project code is never replaced automatically"
                else:
                    why = " - kept: it does not map to %s unambiguously" % vname
                it.update(action="judged", repo=vname,
                          repo_version=repo[vname].version() if vname in repo else v.get("repo_version"),
                          reason=judged + why)
                items.append(it)
                continue
        if m["how"] in ("ambiguous", "partial"):
            it.update(action="conflict", reason=m["warn"])
            items.append(it)
            continue
        rc = repo[m["repo"]]
        it["repo"], it["repo_version"] = rc.name, rc.version()
        d = code_diff(fc, rc)
        it["diff"] = describe(d)
        it.update(only_file=proc_names(fc, d["only_a"]), only_repo=proc_names(rc, d["only_b"]),
                  changed_procs=proc_names(fc, d["changed"]), decls_changed=d["decls_changed"])
        rel, vc = d["relation"], vcmp(rc.version(), fc.version())
        moved, lost = [], []
        same_raw = (read_text(fc.path).split("\n", 1)[-1].strip() ==
                    read_text(rc.path).split("\n", 1)[-1].strip())
        if m.get("warn"):
            it.update(action="conflict", reason=m["warn"])
        elif rel == "identical":
            if vc == 1 or (not same_raw and vc != -1 and fc.version() is None):
                it.update(action="replace", reason="same code; brings the repo's documentation "
                          "and version into the file")
            elif fc.name != rc.name:
                it.update(action="replace", reason="same code; renames to the repo name")
            else:
                it.update(action="none", reason="up to date")
        elif rel == "b_superset":          # repo has more
            it.update(action="replace", reason="the repo adds to the file's code")
            if vc != 1:
                it["reason"] += " (though its version is not higher)"
        else:
            moves, kept_keys, moved = renamed_map(manifest, rc.name), [], []
            for k in d["only_a"]:
                p = fc.procs.get(k)
                pname = (p.name if p is not None else k.split(" ", 1)[-1])
                mv = moves.get(pname.lower())
                home = repo.get(mv[1]) if mv and mv[1] else rc
                if mv and home is not None and mv[2].lower() in {q.name.lower() for q in home.procs.values()}:
                    moved.append(mv)
                else:
                    kept_keys.append(k)
            # removed in the repo on purpose (manifest "removed"): no loss,
            # unless another of the file's components still reaches it
            retired, still = [], []
            gone_on_purpose = removed_map(manifest, rc.name)
            quals = {fc.name.lower(), rc.name.lower()}
            for k in list(kept_keys):
                p = fc.procs.get(k)
                pname = (p.name if p is not None else k.split(" ", 1)[-1])
                r = gone_on_purpose.get(pname.lower())
                if r is None:
                    continue
                kept_keys.remove(k)
                callers = file_callers(fc, quals, pname, comps, strings, quals | {
                    a.lower() for a in manifest.get("modules", {}).get(rc.name, {}).get("aliases", [])})
                if callers:
                    still.append((pname, r[1], callers))
                else:
                    retired.append((pname, r[1]))
            lost, dropped = lost_procs(fc, kept_keys, strings)
            gone = (" - its Private %s, reached only from inside the module, goes with it"
                    % ", ".join(dropped)) if dropped else ""
            if retired:
                gone += " - removed in the repo on purpose: " + ", ".join(
                    "%s (%s)" % x for x in retired)
            called = "; ".join(
                "%s was removed in the repo on purpose (%s), but the file still calls it: %s"
                % (n, why, ", ".join("%s (%s)" % (c, "code" if how == "code" else "in the string " + how)
                                     for c, how in callers))
                for n, why, callers in still)
            if still:
                it["still_called"] = [n for n, _, _ in still]
            if retired:
                it["removed_procs"] = [n for n, _ in retired]
            if v and (lost or still):
                it.update(action="skip", reason="%s, but replacing would lose procedures the file "
                          "may still call: %s" % (judged, ", ".join(proc_names(fc, lost) +
                                                                     [n for n, _, _ in still]))
                          + ("; " + called if called else ""))
            elif v:
                it.update(action="replace", reason=judged + gone)
            elif rel == "a_superset" and (lost or still or not d["only_a"]):
                it.update(action="skip", reason="the file has code the repo lacks (%s)%s - back it up "
                          "first" % (", ".join(lost), "; " + called if called else "")
                          if lost else called if still else
                          "the file has declarations the repo lacks - back it up first")
            elif lost:
                it.update(action="skip", reason="replacing would lose procedures only the file "
                          "has: %s%s - back it up first" % (", ".join(lost),
                                                            "; " + called if called else ""))
            elif still:
                it.update(action="skip", reason=called)
            elif vc == 1:
                it.update(action="replace", reason="the repo version is higher" + gone)
            elif vc == -1:
                it.update(action="skip", reason="the file's version is higher - back it up first")
            else:
                known = provenance(fc, rc, manifest)
                if known:
                    it.update(action="replace", reason=known + gone, provenance=True)
                else:
                    it.update(action="conflict", reason="code differs and the versions (%s / %s) "
                              "cannot decide it" % (fc.version(), rc.version()))
        if getattr(rc, "deprecated", False):
            # a deprecated module split up (v1.32): every file procedure its
            # manifest "renamed" moves to a module that has it counts as moved,
            # whether or not the deprecated copy still holds the code
            have = {o.lower() for o, _, _ in moved}
            for o, mm, nn in renamed_map(manifest, rc.name).values():
                home = repo.get(mm) if mm else None
                if o.lower() in have or home is None or \
                        o.lower() not in {p.name.lower() for p in fc.procs.values()}:
                    continue
                if nn.lower() in {q.name.lower() for q in home.procs.values()}:
                    moved.append((o, mm, nn))
                    have.add(o.lower())
        if moved and it.get("action") in ("replace", "conflict") and not lost:
            it["renamed_procs"] = ["%s -> %s" % (o, ("%s.%s" % (m, n)) if m else n)
                                   for o, m, n in moved]
            it["reason"] += " - renamed in the repo: " + ", ".join(it["renamed_procs"])
            move_src[fc.name] = rc.name
            for o, m, n in moved:
                member_moves.append((fc.name, {fc.name.lower(), rc.name.lower()}, o,
                                     m or rc.name, n, m is None))
        if fc.name in held:
            it.update(action="skip", reason=held[fc.name], held=True)
        succ = successors.get(rc.name.lower())
        if succ and succ[0] in repo and it["action"] in ("replace", "none"):
            new = repo[succ[0]]
            proc_renames.update(succ[1])
            it["superseded_by"] = new.name
            if new.name.lower() in by_name or new.name in taken:
                it.update(action="remove", reason="deprecated: superseded by %s, which the file %s"
                          % (new.name, "already has" if new.name.lower() in by_name
                             else "gets in place of %s" % taken[new.name]))
                removed[fc.name] = new.name
            else:
                it.update(action="replace", reason="deprecated: superseded by %s" % new.name)
                it["repo"], it["repo_version"] = new.name, new.version()
                rc = new
                taken[new.name] = fc.name
        elif succ and it["action"] in ("skip", "conflict", "warn"):
            it["reason"] += " (deprecated: superseded by %s)" % succ[0]
        if it["action"] == "replace":
            if fc.name != rc.name and rc.name.lower() in by_name and \
                    by_name[rc.name.lower()] is not fc:
                it.update(action="conflict", reason="would rename to %s, but the file already "
                          "has a component called that" % rc.name)
            else:
                replaced[fc.name] = rc.name
                it["repo_file"] = os.path.relpath(rc.path, REPO)
                it["frx"] = os.path.exists(os.path.splitext(rc.path)[0] + ".frx")
                it["repo_type"] = rc.ctype
        items.append(it)
        if it["action"] == "replace" and not it.get("superseded_by"):
            warnings.extend(caller_warnings(fc, rc, d, comps, strings, manifest))
        for where, c in (("file", fc), ("repo", repo.get(it.get("repo")))):
            w = c is not None and undefined_bytes_warning(c, where)
            if w and w not in warnings:
                warnings.append(w)

    # ---- dependencies: what the incoming code needs that the file lacks ---
    project = {}                 # lower name -> defining component name
    for fc in comps:
        if fc.name in replaced or fc.name in removed:
            continue
        for s in fc.public_symbols():
            project.setdefault(s, fc.name)
    for newp in sorted(set(proc_renames.values())):
        owner = project.get(newp.lower())
        if owner and owner not in taken:
            warnings.append("calls are renamed to %s, but %s already defines a Public %s - "
                            "check which one they should reach" % (newp, owner, newp))
    incoming = [repo[r] for r in replaced.values()]
    for rc in incoming:
        for s in rc.public_symbols():
            project.setdefault(s, rc.name)
    repo_syms = {}
    for rn, rc in repo.items():
        for s in rc.public_symbols():
            repo_syms.setdefault(s, []).append(rn)
    root = {rn: fn for fn, rn in replaced.items()}      # incoming module -> file component
    blocked = {}
    repo_lower = {k.lower(): k for k in repo}
    # modules an incoming module's manifest "renamed" moved procedures to: the
    # file's calls are rewritten to reach them there, so the file needs them
    move_targets = {}            # target module -> (incoming module, [procedures])
    for fname, _, old, new_mod, new_name, same in member_moves:
        # a module removed as superseded still moved its procedures (v1.32)
        if same or (fname not in replaced and fname not in removed) or new_mod not in repo:
            continue
        kept = by_name.get(new_mod.lower())
        if kept is not None and kept.name not in replaced and kept.name not in removed:
            # the file keeps its own copy of the target (held, judged, in
            # conflict): the rewritten calls reach that copy, which must have
            # the procedure - otherwise the moving module cannot go in (v1.7)
            if new_name.lower() not in {p.name.lower() for p in kept.procs.values()}:
                blocked.setdefault(fname, "needs %s.%s, which the file's own %s lacks - update or "
                                   "back up %s first" % (new_mod, new_name, kept.name, kept.name))
            continue
        move_targets.setdefault(new_mod, (move_src.get(fname) or replaced[fname], []))[1].append(old)
    added, queue = [], list(incoming)
    while queue or move_targets:
        if not queue:
            # what the incoming code itself uses is in; now the move targets
            # still missing - and, through the queue, what they use in turn
            for new_mod, (src, procs) in sorted(move_targets.items()):
                dep = repo[new_mod]
                if dep.name.lower() in by_name or dep.name in replaced.values() or \
                        any(a["repo"] == dep.name for a in added):
                    continue                  # the file has it, gets it, or it is added already
                added.append({"repo": dep.name, "repo_file": os.path.relpath(dep.path, REPO),
                              "version": dep.version(),
                              "because": "%s moved %s there" % (src, ", ".join(sorted(procs, key=str.lower))),
                              "frx": os.path.exists(os.path.splitext(dep.path)[0] + ".frx"),
                              "repo_type": dep.ctype})
                root[dep.name] = root.get(src, src)
                for s in dep.public_symbols():
                    project.setdefault(s, dep.name)
                queue.append(dep)
            move_targets = {}
            continue
        rc = queue.pop(0)
        own = rc.defined_names()
        # Module.Member into a module the file keeps: that copy must have Member
        for mod, member in sorted(rc.qualified_calls()):
            kept = by_name.get(mod)
            if kept is None or kept.name in replaced or kept.name in removed or \
                    mod not in repo_lower or mod == rc.name.lower():
                continue
            if member in repo[repo_lower[mod]].public_symbols() and \
                    member not in kept.public_symbols():
                who = root.get(rc.name, rc.name)
                blocked.setdefault(who, "needs %s's %s (%s %s), but the file keeps its own "
                                   "%s %s - back %s up first"
                                   % (kept.name, member, repo_lower[mod],
                                      repo[repo_lower[mod]].version() or "-",
                                      kept.name, kept.version() or "-", kept.name))
        for t in sorted(rc.used_tokens()):
            if t in own or t in project or t not in repo_syms:
                continue
            owners = [o for o in repo_syms[t] if o != rc.name]
            if not owners:
                continue
            if len(owners) > 1:
                warnings.append("%s uses %s, which several repo modules define (%s) - none added"
                                % (rc.name, t, ", ".join(owners)))
                continue
            dep = repo[owners[0]]
            kept = by_name.get(dep.name.lower())
            if kept is not None and kept.name not in replaced and kept.name not in removed:
                # The file keeps its own copy of dep, and that copy lacks t -
                # otherwise t would already be in project. Adding dep would
                # clash with it; the replacement that needs t cannot go in.
                who = root.get(rc.name, rc.name)
                blocked.setdefault(who, "needs %s's %s (%s %s), but the file keeps its own "
                                   "%s %s - back %s up first"
                                   % (dep.name, t, dep.name, dep.version() or "-",
                                      kept.name, kept.version() or "-", kept.name))
                continue
            if any(a["repo"] == dep.name for a in added):
                continue
            added.append({"repo": dep.name, "repo_file": os.path.relpath(dep.path, REPO),
                          "version": dep.version(), "because": "%s uses %s" % (rc.name, t),
                          "frx": os.path.exists(os.path.splitext(dep.path)[0] + ".frx"),
                          "repo_type": dep.ctype})
            root[dep.name] = root.get(rc.name, rc.name)     # it answers to whoever needed it
            for s in dep.public_symbols():
                project.setdefault(s, dep.name)
            queue.append(dep)

    # ---- clashes: a Public name the incoming code and a kept component share ----
    incoming_all = {repo[r].name for r in replaced.values()} | {a["repo"] for a in added}
    kept_syms = {}
    for fc in comps:
        if fc.name in replaced or fc.name in removed or fc.ctype == T_DOC:
            continue
        for s in fc.public_symbols():
            kept_syms.setdefault(s, fc.name)
    for name in sorted(incoming_all):
        for s in sorted(repo[name].public_symbols()):
            if s in kept_syms and kept_syms[s] != name:
                warnings.append("%s and the file's %s both define a Public %s - an unqualified "
                                "call to it from a third module is ambiguous and will not compile"
                                % (name, kept_syms[s], s))

    # ---- renames: rewrite qualified references in the rest of the file ----
    edits = []
    renames = {old: new for old, new in replaced.items() if old != new}
    renames.update(removed)
    # only moves of modules that are really being replaced count
    moves_live = [mv[1:] for mv in member_moves if mv[0] in replaced or mv[0] in removed]
    for mods, old, new_mod, new_name, same in moves_live:
        if not same:
            warnings.append("calls to %s now reach %s.%s - it may behave differently; "
                            "check its callers" % (old, new_mod, new_name))
    # renamed enum members (manifest "members") of every module the file will
    # hold at the repo's code: coming in, or already up to date. Not one it
    # keeps an older copy of - there the old names are still right.
    current = {i["repo"] for i in items if i.get("action") == "none" and i.get("repo")}
    members = member_renames(manifest, set(replaced.values()) | {a["repo"] for a in added} | current)
    if renames or proc_renames or moves_live or members:
        for fc in comps:
            if fc.name in replaced or fc.name in removed:
                continue
            cl = os.path.join(staging, "codelines", fc.name + ".txt")
            if not os.path.exists(cl):
                continue
            with io.open(cl, "rb") as f:        # UTF-8: workers/Export.ps1 writes it so
                lines = f.read().decode("utf-8-sig").replace("\r\n", "\n").split("\n")
            new_lines = []
            own = {p.name.lower() for p in fc.procs.values()}
            for n, line in enumerate(lines, start=1):
                new_line, notes = rewrite_refs(line, renames, by_name, proc_renames, moves_live, own)
                new_lines.append(new_line)
                for note in notes:
                    warnings.append("%s line %d: %s" % (fc.name, n, note))
            new_lines, notes = rewrite_instance_members(new_lines, moves_live, by_name)
            for li, note in notes:
                warnings.append("%s line %d: %s" % (fc.name, li + 1, note))
            new_lines, notes = rewrite_members(new_lines, members)
            for li, note in notes:
                warnings.append("%s line %d: %s" % (fc.name, li + 1, note))
            for n, (line, new_line) in enumerate(zip(lines, new_lines), start=1):
                if new_line != line:
                    edits.append({"component": fc.name, "line": n, "old": line, "new": new_line})
    return {"items": items, "add": added, "edits": edits, "warnings": warnings,
            "renames": renames, "proc_renames": proc_renames, "removed": removed,
            "blocked": blocked,
            "member_renames": ["%s.%s -> %s" % (m["enum"], o, nw) for m in members
                               for o, nw in m["renamed"].values()],
            "member_moves": ["%s -> %s%s" % (o, "" if s else nm + ".", n)
                             for _, o, nm, n, s in moves_live]}


def rewrite_refs(line, renames, by_name, proc_renames=None, member_moves=None, own_procs=None):
    """Rewrite Old.X (and a renamed class used as a type) outside strings/comments;
    then the procedure renames of superseded modules - a bare call, or one
    qualified by the successor's (already rewritten) module name; then a
    module's own renamed or moved procedures (manifest "renamed").
    own_procs: lower-case names of the procedures the line's component
    defines - a bare name it defines is its own, never rewritten (v1.33)."""
    proc_renames = proc_renames or {}
    member_moves = member_moves or []
    own_procs = own_procs or set()
    successors = set(renames.values())
    code, comment = split_comment(line)
    notes, out, last = [], [], 0
    parts = []
    for m in re.finditer(r'"(?:[^"]|"")*"', code):
        parts.append(("code", code[last:m.start()]))
        parts.append(("str", m.group(0)))
        last = m.end()
    parts.append(("code", code[last:]))
    for kind, seg in parts:
        # moved procedures first (v1.32): Old.X where X moved elsewhere goes to
        # its new module, not to the module Old is renamed or superseded to
        for mods, old, new_mod, new_name, same in member_moves:
            if kind == "str":
                # a class / form member is reached by name only through
                # CallByName(obj, "Old"): the literal as a whole, not "Reset done"
                hit = names_proc(seg, old, mods) if is_instance(mods, by_name) else \
                    re.search(r"\b" + re.escape(old) + r"\b", seg, re.I)
                if hit:
                    notes.append("string %s mentions %s (now %s) - not rewritten, check it by hand"
                                 % (seg.strip(), old, new_name if same else new_mod + "." + new_name))
                continue
            for mod in mods | {new_mod.lower()}:
                seg = re.sub(r"\b" + re.escape(mod) + r"\s*\.\s*" + re.escape(old) + r"\b",
                             new_mod + "." + new_name, seg, flags=re.I)
            # a bare call: renamed in its module, or moved under a new name
            # (v1.33 - the old name reaches nothing there); a same-name move
            # needs nothing, a bare call reaches the new home by itself
            if (same or new_name.lower() != old.lower()) and not is_instance(mods, by_name):
                seg = rewrite_bare(seg, old, new_name, own_procs, notes)
        for old, new in renames.items():
            comp = by_name.get(old.lower())
            if kind == "str":
                if re.search(r"\b" + re.escape(old) + r"\b", seg, re.I):
                    notes.append("string %s mentions %s - not rewritten, check it by hand "
                                 "(Application.Run / CallByName?)" % (seg.strip(), old))
                continue
            if comp is not None and comp.ctype in (T_CLASS, T_FORM):
                seg = re.sub(r"(?<![\w.])" + re.escape(old) + r"\b", new, seg, flags=re.I)
            else:
                seg = re.sub(r"(?<![\w.])" + re.escape(old) + r"(?=\s*\.)", new, seg, flags=re.I)
        for oldp, newp in proc_renames.items():
            if kind == "str":
                if re.search(r"\b" + re.escape(oldp) + r"\b", seg, re.I):
                    notes.append("string %s mentions %s (now %s) - not rewritten, check it by "
                                 "hand (Application.Run / CallByName?)" % (seg.strip(), oldp, newp))
                continue
            seg = rewrite_bare(seg, oldp, newp, own_procs, notes)
            for mod in successors:
                seg = re.sub(r"\b(" + re.escape(mod) + r"\s*\.\s*)" + re.escape(oldp) + r"\b",
                             lambda m: m.group(1) + newp, seg, flags=re.I)
        out.append(seg)
    return "".join(out) + comment, notes


def rewrite_bare(seg, old, new, own_procs, notes):
    """seg with each bare old (not after a ".") turned into new - unless the
    component defines a procedure named old itself: there a bare old is its
    own procedure, so it is left alone and noted (v1.33)."""
    pat = r"(?<![\w.])" + re.escape(old) + r"\b"
    if old.lower() in own_procs:
        if re.search(pat, seg, re.I):
            notes.append("bare %s left alone: this component defines its own %s" % (old, old))
        return seg
    return re.sub(pat, new, seg, flags=re.I)


def is_instance(mods, by_name):
    """True when one of mods (lower-case names) is a class or a form of the
    file: its procedures are members of an instance, reached qualified."""
    return any(by_name.get(m) is not None and by_name[m].ctype in (T_CLASS, T_FORM)
               for m in mods)


def _masked(code):
    """code with the inside of every string literal blanked to spaces, same
    length - positions found in it apply to code."""
    return re.sub(r'"(?:[^"]|"")*"', lambda m: '"' + " " * (len(m.group(0)) - 2) + '"', code)


def rewrite_instance_members(lines, moves, by_name):
    """Apply the renamed members of a class or form (manifest "renamed",
    same component) to another component's code lines: pb.Old where pb is
    declared As the class (module level or in the procedure, parameters
    included, As New too), and .Old inside a With on the class itself, on
    such a variable or on New Class - the innermost With decides, so a
    .Old in a nested With ws is left alone. frmX.Old itself is rewrite_refs'
    job. Returns (new lines, notes) - notes as (line index, text) for a
    .Old under a With on a plain name it cannot place (vbu 1.25)."""
    inst = [(mods, old, new_name) for mods, old, _nm, new_name, same in moves
            if same and is_instance(mods, by_name)]
    if not inst:
        return list(lines), []
    new_lines, notes = list(lines), []
    for mods, old, new_name in inst:
        module_vars, local_vars, in_proc, stack = set(), set(), False, []

        def declared(code):
            return {v.lower() for v, t in re.findall(r"(\w+)\s+As\s+(?:New\s+)?(\w+)\b", code, re.I)
                    if t.lower() in mods}

        def resolve(target):
            t = re.sub(r"^New\s+", "", target.strip(), flags=re.I)
            tl = t.lower()
            if tl in mods or tl in module_vars or tl in local_vars:
                return "inst"
            if re.fullmatch(r"\w+", t) and tl not in by_name:
                return "unknown"
            return None

        for li, line in enumerate(new_lines):
            code, comment = split_comment(line)
            masked = _masked(code)
            st = masked.strip()
            if not in_proc and PROC_RE.match(st):
                in_proc, local_vars, stack = True, set(), []
            vars_here = declared(masked)
            (local_vars if in_proc else module_vars).update(vars_here)
            # statements: split at ":" that is not ":=" (a named argument)
            bounds, start = [], 0
            for m in re.finditer(r":(?!=)", masked):
                bounds.append((start, m.start()))
                start = m.end()
            bounds.append((start, len(masked)))
            edits = []                                   # (start, end, text)
            for a, b in bounds:
                s = masked[a:b]
                top = stack[-1] if stack else None
                for m in re.finditer(r"(?<![\w)\]])\.\s*(" + re.escape(old) + r")\b", s, re.I):
                    if top == "inst":
                        edits.append((a + m.start(1), a + m.end(1), new_name))
                    elif top == "unknown":
                        notes.append((li, "%s inside a With this tool cannot place - if the "
                                      "With is on %s, make it .%s by hand"
                                      % (code.strip(), "/".join(sorted(mods)), new_name)))
                vs = module_vars | local_vars
                for m in re.finditer(r"(?<![\w.])(\w+)\s*\.\s*(" + re.escape(old) + r")\b", s, re.I):
                    if m.group(1).lower() in vs:
                        edits.append((a + m.start(2), a + m.end(2), new_name))
                ss = s.strip()
                w = re.match(r"With\s+(.+)$", ss, re.I)
                if w:
                    stack.append(resolve(w.group(1)))
                elif re.match(r"End\s+With\b", ss, re.I) and stack:
                    stack.pop()
            for a, b, text in sorted(edits, reverse=True):
                code = code[:a] + text + code[b:]
            new_lines[li] = code + comment
            if in_proc and PROC_END_RE.match(st):
                in_proc, local_vars, stack = False, set(), []
    return new_lines, notes


# =========================================================================
# Renamed enum members (manifest "members")
# =========================================================================

def member_renames(manifest, names):
    """The "members" entries of the modules in names: a list of
    {module, enum, renamed {old lower: (old, new)}, bare [spec]}. A bare spec
    is {"qual": module or None, "proc": name, "pos": int or None, "named": str}."""
    out = []
    for n in sorted(names):
        for enum, spec in sorted(((manifest.get("modules", {}).get(n) or {}).get("members")
                                  or {}).items()):
            bare = []
            for s in spec.get("bare", []):
                target, _, where = s.rpartition(":")
                qual, _, proc = target.rpartition(".")
                bare.append({"qual": qual or None, "proc": proc,
                             "pos": int(where) if where.isdigit() else None,
                             "named": None if where.isdigit() else where})
            out.append({"module": n, "enum": enum, "bare": bare,
                        "renamed": {o.lower(): (o, nw) for o, nw in spec.get("renamed", {}).items()}})
    return out


def _statements(lines):
    """Physical line indexes grouped into statements joined by " _"."""
    out, cur = [], []
    for i, line in enumerate(lines):
        cur.append(i)
        code, _ = split_comment(line)
        if not re.search(r"(?:^|\s)_\s*$", code):
            out.append(cur)
            cur = []
    if cur:
        out.append(cur)
    return out


def _tokens(text):
    """(kind, text, start, end) over code with comments already removed.
    kind: id, str, num, op. A lone "_" (a continuation) and whitespace go."""
    toks, i, n = [], 0, len(text)
    while i < n:
        ch = text[i]
        if ch.isspace():
            i += 1
        elif ch == '"':
            j = i + 1
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            toks.append(("str", text[i:j + 1], i, j + 1))
            i = j + 1
        elif ch.isalpha() or ch == "_":
            j = i + 1
            while j < n and (text[j].isalnum() or text[j] == "_"):
                j += 1
            if j < n and text[j] in "$%&!#@":
                j += 1                                  # type suffix: Error$
            if text[i:j] != "_":
                toks.append(("id", text[i:j], i, j))
            i = j
        elif ch.isdigit():
            j = i + 1
            while j < n and (text[j].isalnum() or text[j] == "."):
                j += 1
            toks.append(("num", text[i:j], i, j))
            i = j
        elif text.startswith(":=", i):
            toks.append(("op", ":=", i, i + 2))
            i += 2
        else:
            toks.append(("op", ch, i, i + 1))
            i += 1
    return toks


def _split_substatements(toks):
    """Token lists split at ":" statement separators (not ":=")."""
    out, cur = [], []
    for tk in toks:
        if tk[0] == "op" and tk[1] == ":":
            out.append(cur)
            cur = []
        else:
            cur.append(tk)
    out.append(cur)
    return out


def _call_args(toks, k):
    """Arguments of the call whose procedure name is toks[k]: a list of
    (index, name or None, [token indexes of the value]); None if toks[k]
    is not a call. Index counts positional arguments from 1, empty ones too."""
    q = k - 2 if k >= 2 and toks[k - 1][1] == "." else k      # first token of the callee
    j = k + 1
    if j < len(toks) and toks[j][1] == "(":
        close, depth, j = None, 0, k + 1
        for x in range(k + 1, len(toks)):
            if toks[x][1] == "(":
                depth += 1
            elif toks[x][1] == ")":
                depth -= 1
                if depth == 0:
                    close = x
                    break
        if close is None:
            return None
        span = list(range(k + 2, close))
    else:
        # a statement's first word: at the start, or after Call / Then / Else
        if q and toks[q - 1][1].lower() not in ("call", "then", "else"):
            return None
        span = list(range(k + 1, len(toks)))
    args, cur, depth = [], [], 0
    for x in span:
        v = toks[x][1]
        if v == "(":
            depth += 1
        elif v == ")":
            depth -= 1
        if v == "," and depth == 0:
            args.append(cur)
            cur = []
        else:
            cur.append(x)
    if span:
        args.append(cur)
    out, pos = [], 0
    for a in args:
        if len(a) >= 2 and toks[a[0]][0] == "id" and toks[a[1]][1] == ":=":
            out.append((None, toks[a[0]][1].lower(), a[2:]))
        else:
            pos += 1
            out.append((pos, None, a))
    return out


def member_scopes(lines):
    """Which names a component's code declares, and where they apply.
    Returns (module, local): module is the set of names declared at module
    level - procedures, declarations, Enum and Type names and enum members -
    lower-case; local[i] is the set of names the procedure holding line i
    declares (parameters, Dim / Static / ReDim / Const), empty outside one.
    Judged per procedure because a local Info in one function says nothing
    about a WriteLog Info in another (vbu 1.21)."""
    module, local = set(), [frozenset()] * len(lines)
    cur, cur_lines, in_enum = None, [], False
    for stmt in _statements(lines):
        parts = []
        for li in stmt:
            code, _ = split_comment(lines[li])
            code = code.rstrip()
            if code.endswith(" _") or code == "_":
                code = code[:-1]
            parts.append(code)
        s = " ".join(parts).strip()
        low = re.sub(r"\s+", " ", strings_blanked(s)).lower()
        if cur is None:
            m = PROC_RE.match(s)
            if m:
                module.add(m.group(3).lower())
                cur = set(x.lower() for x in Proc("", "", "", s, 0).params())
                cur_lines = list(stmt)
                continue
            if in_enum:
                if re.match(r"^end (enum|type)\b", low):
                    in_enum = False
                else:
                    m = re.match(r"^(\w+)", low)
                    if m:
                        module.add(m.group(1))
                continue
            m = re.match(r"^(?:public |private )?(enum|type) (\w+)", low)
            if m:
                module.add(m.group(2))
                in_enum = True
                continue
            for m in re.finditer(r"(?:^|:\s*)(?:public |private |global |dim |const |static )+"
                                 r"(?:withevents |declare (?:ptrsafe )?(?:sub|function) )?(\w+)", low):
                module.add(m.group(1))
            if re.match(r"^(?:public |private |global |dim |const |static )", low):
                for m in re.finditer(r",\s*(\w+)", low):
                    module.add(m.group(1))
        else:
            cur_lines += stmt
            for m in re.finditer(r"\b(?:dim|static|redim(?: preserve)?|const)\s+(\w+)", low):
                cur.add(m.group(1))
            for m in re.finditer(r",\s*(\w+)\s+as\b", low):
                cur.add(m.group(1))
            if PROC_END_RE.match(s):
                names = frozenset(cur)
                for li in cur_lines:
                    local[li] = names
                cur, cur_lines = None, []
    return module, local


def rewrite_members(lines, members, own=()):
    """Apply renamed enum members to one component's code lines.
    A name the code itself declares where it is used is never rewritten -
    module-level, or in the procedure the line is in (member_scopes).
    own: extra names to treat as module-level (lower-case).
    Returns (new lines, notes) - notes as (line index, text)."""
    if not members:
        return list(lines), []
    old_all = {}                     # old lower -> (member entry, old, new)
    enums = {}                       # enum lower -> member entry
    for m in members:
        enums[m["enum"].lower()] = m
        for ol, (o, nw) in m["renamed"].items():
            old_all.setdefault(ol, (m, o, nw))
    new_lines = list(lines)
    notes = []
    module, local = member_scopes(lines)
    module |= set(own)

    def owned(name, li):
        return name in module or name in local[li]

    for stmt in _statements(lines):
        text, where = "", []
        for li in stmt:
            code, _ = split_comment(lines[li])
            for col in range(len(code)):
                where.append((li, col))
            text += code
            where.append((li, len(code)))
            text += "\n"
        toks = _tokens(text)
        reps = {}                    # token start -> (end, new)
        for sub in _split_substatements(toks):
            ids = [x for x, tk in enumerate(sub) if tk[0] == "id"]
            # Enum.Old  and  As Enum = Old
            for x in ids:
                name = sub[x][1].lower()
                if name in enums and x + 2 < len(sub) and sub[x + 1][1] == "." and \
                        sub[x + 2][0] == "id":
                    hit = enums[name]["renamed"].get(sub[x + 2][1].lower())
                    if hit:
                        reps[sub[x + 2][2]] = (sub[x + 2][3], hit[1])
                if name == "as" and x + 1 < len(sub):
                    y = x + 1
                    if y + 2 < len(sub) and sub[y + 1][1] == "." and sub[y + 2][0] == "id":
                        y += 2                              # As Module.Enum
                    m = enums.get(sub[y][1].lower())
                    if m and y + 2 < len(sub) and sub[y + 1][1] == "=" and sub[y + 2][0] == "id":
                        v = sub[y + 2]
                        hit = m["renamed"].get(v[1].lower())
                        if hit and not owned(v[1].lower(), where[v[2]][0]):
                            reps[v[2]] = (v[3], hit[1])
                        elif hit:
                            notes.append((where[v[2]][0], "%s may mean %s.%s, renamed %s - it is "
                                          "declared here, so it was left alone; check it by hand"
                                          % (v[1], m["enum"], hit[0], hit[1])))
            # bare Old in a named argument position
            for x in ids:
                name = sub[x][1].lower()
                for m in members:
                    for spec in m["bare"]:
                        if name != spec["proc"].lower():
                            continue
                        dotted = x >= 2 and sub[x - 1][1] == "."
                        qual = sub[x - 2][1].lower() if dotted else None
                        if spec["qual"]:
                            if qual != spec["qual"].lower():
                                continue
                        elif dotted and qual != m["module"].lower():
                            continue
                        args = _call_args(sub, x)
                        for pos, named, vals in args or []:
                            if not ((spec["pos"] and pos == spec["pos"]) or
                                    (spec["named"] and named == spec["named"].lower())):
                                continue
                            for i, y in enumerate(vals):
                                v = sub[y]
                                if v[0] != "id":
                                    continue
                                if i and sub[vals[i - 1]][1] == ".":
                                    continue
                                if i + 1 < len(vals) and sub[vals[i + 1]][1] in (".", "("):
                                    continue
                                hit = m["renamed"].get(v[1].lower())
                                if hit and not owned(v[1].lower(), where[v[2]][0]):
                                    reps[v[2]] = (v[3], hit[1])
                                elif hit:
                                    notes.append((where[v[2]][0], "%s may mean %s.%s, renamed %s - "
                                                  "it is declared here, so it was left alone; "
                                                  "check it by hand" % (v[1], m["enum"], hit[0], hit[1])))
            # anything else that looks like an old name: tell, do not touch
            for x in ids:
                tk = sub[x]
                ol = tk[1].lower()
                if ol not in old_all or tk[2] in reps or owned(ol, where[tk[2]][0]) or ol in KEYWORDS:
                    continue                # KEYWORDS: a bare Error is VBA's own function
                prev = sub[x - 1][1].lower() if x else None
                nxt = sub[x + 1][1] if x + 1 < len(sub) else None
                if x == 0 or prev in (".", "on", "as", "call", "goto", "resume", "then", "else") \
                        or nxt in (".", "("):
                    continue
                m, o, nw = old_all[ol]
                li, _ = where[tk[2]]
                notes.append((li, "%s may mean %s.%s, renamed %s - not rewritten, check it by hand"
                              % (tk[1], m["enum"], o, nw)))
        for start in sorted(reps, reverse=True):
            end, new = reps[start]
            li, c0 = where[start]
            li2, c1 = where[end - 1]
            assert li == li2
            s = new_lines[li]
            new_lines[li] = s[:c0] + new + s[c1 + 1:]
    return new_lines, notes


# =========================================================================
# Reports
# =========================================================================

ICON = {"take": "TAKE", "new": "NEW ", "none": "same", "skip": "skip", "review": "????",
        "needs-docs": "DOCS", "needs-bump": "BUMP", "needs-strip": "STRP", "conflict": "!!!!", "warn": "WARN",
        "replace": "REPL", "remove": "DEL ", "judged": "judg", "pending": "pend"}


def proc_names(comp, keys):
    """code_diff's lower-case procedure keys, as the code writes the names."""
    return [comp.procs[k].name if k in comp.procs else k.split(" ", 1)[-1] for k in keys]


def _names(xs, most=4):
    """A short list for a table cell: the first few names and a count of the rest."""
    xs = list(xs or [])
    if not xs:
        return "-"
    shown = ", ".join(xs[:most])
    return shown + (" (+%d more)" % (len(xs) - most) if len(xs) > most else "")


def _unblock(it, mode):
    """What would let this held module go ahead, in one line."""
    r = it.get("reason", "")
    if it.get("held"):
        return r[r.rfind(" - ") + 3:] if " - " in r else r
    if it.get("verdict"):
        return "move the file's callers off the procedures only it has, then update"
    if mode == "update" and it.get("still_called") and " - back " not in r:
        return ("move the file's calls off %s (removed in the repo on purpose), then update"
                % ", ".join(it["still_called"]))
    if "resembles" in r or "several repo modules" in r:
        return "not the repo's module: rename one of them, or leave it out"
    if "almost no code in common" in r:
        return "a different module under the same name: rename one of them"
    if "already has a component called" in r:
        return "rename or remove the file's component that holds the repo name"
    if mode == "update":
        if it.get("only_file"):
            return "back this module up first (the repo lacks its procedures)"
        if "version is higher" in r:
            return "back it up first (the file's copy is newer)"
        return "give the file's copy a version, then back it up or replace it deliberately"
    if "procedures the repo moved or removed" in r:
        return "take those procedures out of the file's copy and back up again; else update the file"
    if "LOWER version" in r:
        return "if the file's edits are newer: bump its version and back up again; else update the file"
    return "set the file's version above or below the repo's %s to say which is newer" % (it.get("repo_version") or "-")


def decision_table(items, kinds, mode):
    """Markdown table of every held item, with what is needed to decide it."""
    rows = [i for i in items if i["action"] in kinds]
    if not rows:
        return []
    backup = mode == "backup"        # a backup also says where the repo has them (v1.38)
    out = ["", "Decisions needed (%d):" % len(rows), "",
           "| Module | File | Repo | Why it is held | Only in the file | %sOnly in the repo | "
           "Differ | To unblock |" % ("Elsewhere in the repo | " if backup else ""),
           "|---|---|---|---|---|---|---|---|" + ("---|" if backup else "")]
    for it in rows:
        differ = _names(it.get("changed_procs"))
        if it.get("decls_changed"):
            differ = (differ + "; declarations") if differ != "-" else "declarations"
        # the "- back ... up first" advice goes in the last column; keep a
        # "(deprecated: ...)" note that may follow it
        why, _, advice = it.get("reason", "").partition(" - back ")
        if "(deprecated" in advice:
            why += " (deprecated" + advice.split("(deprecated", 1)[1]
        cells = [it["component"], it.get("version") or "-", it.get("repo_version") or "-",
                 why, _names(it.get("only_file"))]
        if backup:
            cells.append(_names(["moved: " + x for x in it.get("moved_procs") or []] +
                                # the reason stays on the module's own lines above
                                ["removed: " + x.split(" (", 1)[0]
                                 for x in it.get("removed_procs") or []] +
                                ["also: " + x for x in it.get("also_in") or []], 3))
        cells += [_names(it.get("only_repo")), differ, _unblock(it, mode)]
        out.append("| " + " | ".join(c.replace("|", "/") for c in cells) + " |")
    return out


def report_backup(meta, items):
    out = ["Backup plan for %s" % meta.get("file"), ""]
    order = ["conflict", "warn", "needs-strip", "needs-docs", "needs-bump", "take", "new", "review",
             "pending", "judged",
             "none", "skip"]
    for act in order:
        rows = [i for i in items if i["action"] == act]
        if act == "review":                     # candidates first (vbu 1.34)
            rows.sort(key=lambda i: FIT_ORDER.get(i.get("fit"), 9))
        for it in rows:
            v = it.get("version") or "-"
            rv = it.get("repo_version")
            target = ""
            if it.get("repo"):
                target = " -> %s %s" % (it["repo"], rv or "-")
            icon = FIT_ICON.get(it.get("fit"), ICON[act]) if act == "review" else ICON[act]
            out.append("[%s] %-28s %-6s %s%s" % (icon, it["component"], v, it["type"], target))
            out.append("         %s" % it["reason"])
            if it.get("diff") and act != "pending":
                out.append("         %s" % it["diff"])
            if it.get("was"):
                out.append("         without it: %s" % it["was"])
            if it.get("in_pending"):
                out.append("         partly in %s" % it["in_pending"])
            if it.get("rename_to"):
                out.append("         goes into the repo as %s (%s recorded as a former name)"
                           % (it["rename_to"], it["component"]))
            if act in ("needs-docs",) and it.get("doc_gaps"):
                for g in it["doc_gaps"][:40]:
                    out.append("           - " + g)
                if len(it["doc_gaps"]) > 40:
                    out.append("           ... %d more" % (len(it["doc_gaps"]) - 40))
            for w in it.get("dep_warnings", []):
                out.append("         deps: " + w)
            for w in it.get("platform_warnings", []):
                out.append("         platforms: " + w)
            if it.get("byte_warning"):
                out.append("         bytes: " + it["byte_warning"])
            if act == "review":
                s = it["summary"]
                out.append("         %d procs, %d lines. purpose: %s" % (s["procs"], s["lines"],
                                                                         s["purpose"] or "-"))
                out.append("         public: %s" % ", ".join(s["public"]))
                if it.get("fit"):
                    out.append("         project ties: %s" % ("; ".join(it["ties"]) or "none"))
                    if it.get("with"):
                        out.append("         goes with: %s" % ", ".join(it["with"]))
                    if it.get("library_uses"):
                        out.append("         the library uses it: %s" % ", ".join(it["library_uses"]))
    counts = {}
    for it in items:
        counts[it["action"]] = counts.get(it["action"], 0) + 1
    out.append("")
    out.append("totals: " + ", ".join("%s %d" % (k, v) for k, v in sorted(counts.items())))
    out += decision_table(items, ("conflict", "warn"), "backup")
    out += candidate_table(items)
    return "\n".join(out)


FIT_ORDER = {"cand": 0, "near": 1, "project": 2, "data": 3}
FIT_ICON = {"cand": "cand", "near": "near", "project": "????", "data": "data"}


def candidate_table(items):
    """Markdown table of every review item: how tied it is to the file's own code."""
    rows = [i for i in items if i["action"] == "review" and i.get("fit")]
    if not rows:
        return []
    rows.sort(key=lambda i: (FIT_ORDER[i["fit"]], -len(i.get("library_uses") or []),
                             len(i.get("ties") or []), len(i.get("project_users") or []),
                             i["component"].lower()))
    out = ["", "Not Tools_ modules - read each one's code before deciding (%d):" % len(rows), "",
           "| Module | Type | Lines | Fit | Project ties | Goes with | Project users | "
           "The library uses it |",
           "|---|---|---|---|---|---|---|---|"]
    for it in rows:
        cells = [it["component"], it["type"], str(it["summary"]["lines"]), it["fit"],
                 _names(it.get("ties"), 3), _names(it.get("with")),
                 str(len(it.get("project_users") or [])), _names(it.get("library_uses"))]
        out.append("| " + " | ".join(c.replace("|", "/") for c in cells) + " |")
    return out


def report_update(meta, plan):
    out = ["Update plan for %s" % meta.get("file"), ""]
    for it in plan["items"]:
        act = it["action"]
        tgt = " -> %s %s" % (it.get("repo"), it.get("repo_version") or "-") if it.get("repo") else ""
        out.append("[%s] %-28s %-6s %s%s" % (ICON.get(act, act), it["component"],
                                            it.get("version") or "-", it["type"], tgt))
        out.append("         %s" % it["reason"])
        if it.get("diff"):
            out.append("         %s" % it["diff"])
    if plan["add"]:
        out.append("")
        out.append("dependencies to add:")
        for a in plan["add"]:
            out.append("  [ADD ] %-28s %-6s because %s" % (a["repo"], a["version"] or "-", a["because"]))
    if plan.get("proc_renames"):
        out.append("")
        out.append("procedure renames (superseded modules): " +
                   ", ".join("%s -> %s" % kv for kv in sorted(plan["proc_renames"].items())))
    if plan.get("member_moves"):
        out.append("")
        out.append("procedures renamed or moved in the repo (manifest \"renamed\"): " +
                   ", ".join(plan["member_moves"]))
    if plan.get("member_renames"):
        out.append("")
        out.append("enum members renamed in the repo (manifest \"members\"): " +
                   ", ".join(plan["member_renames"]))
    if plan["renames"] or plan.get("proc_renames") or plan.get("member_moves") or \
            plan.get("member_renames"):
        out.append("")
        if plan["renames"]:
            out.append("renames: " + ", ".join("%s -> %s" % kv for kv in plan["renames"].items()))
        out.append("  %d reference line(s) to rewrite:" % len(plan["edits"]))
        for e in plan["edits"]:
            out.append("    %s:%d  %s" % (e["component"], e["line"], e["new"].strip()))
    if plan["warnings"]:
        out.append("")
        out.append("warnings:")
        for w in plan["warnings"]:
            out.append("  ! " + w)
    out += decision_table(plan["items"], ("skip", "conflict"), "update")
    return "\n".join(out)


# =========================================================================
# Commands
# =========================================================================

def cmd_scan(args):
    comps = [Component(p) for p in args.files]
    universe = dict(repo_components())
    for c in comps:
        universe[c.name] = c
    for c in comps:
        print("%s  [%s]  version %s  changelog v%s  %d procs" % (
            c.name, TYPE_NAMES[c.ctype], c.version(), c.changelog_top(), len(c.procs)))
        gaps = c.doc_gaps()
        for g in gaps:
            print("   - " + g)
        if not gaps:
            print("   documentation complete")
        for w in dependency_warnings(c, universe):
            print("   ! deps: " + w)
        for w in platform_warnings(c):
            print("   ! platforms: " + w)
        w = undefined_bytes_warning(c)
        if w:
            print("   ! bytes: " + w)
    return 0


def cmd_compare(args):
    a, b = Component(args.a), Component(args.b)
    d = code_diff(a, b)
    print("relation: %s" % d["relation"])
    if d["relation"] != "identical":
        print(describe(d))
        if args.verbose:
            _, ad, ap = a.code_signature()
            _, bd, bp = b.code_signature()
            if ad != bd:
                for l in difflib.unified_diff(bd, ad, "B decls", "A decls", lineterm=""):
                    print(l)
            for k in d["changed"]:
                kb = d["kind_changed"].get(k, k)          # a Sub that is a Function in B
                for l in difflib.unified_diff(bp[kb], ap[k], "B " + kb, "A " + k, lineterm=""):
                    print(l)
    return 0 if d["relation"] == "identical" else 1


def cmd_plan(args):
    meta, comps = load_staging(args.staging)
    repo, manifest = repo_components(), load_manifest()
    include = [n for n in (args.include or "").split(",") if n.strip()]
    if args.mode == "backup":
        fpath = os.path.join(args.staging, "fingerprints.json")
        if not os.path.exists(fpath):           # the first plan sees the export untouched
            with io.open(fpath, "w", encoding="utf-8") as f:
                json.dump({c.name: fingerprint(c) for c in comps if c.ctype != T_DOC}, f, indent=2)
        items = plan_backup(meta, comps, repo, manifest, include, pending_components())
        plan = {"mode": "backup", "items": items}
        text = report_backup(meta, items)
    else:
        plan = plan_update(meta, comps, repo, manifest, args.staging)
        plan["mode"] = "update"
        text = report_update(meta, plan)
    plan["file"] = meta.get("file")
    with io.open(os.path.join(args.staging, "plan.json"), "w", encoding="utf-8") as f:
        json.dump(plan, f, indent=2)
    with io.open(os.path.join(args.staging, "report.txt"), "w", encoding="utf-8") as f:
        f.write(text + "\n")
    print(text)
    return 0


def run_lint(paths):
    if not os.path.exists(LINT):
        return True, "vba_lint.py not found - lint skipped"
    r = subprocess.run([sys.executable, LINT] + paths, capture_output=True, text=True)
    return r.returncode == 0, r.stdout.strip()


def lint_as(text, filename, frx=None):
    """Lint text under its real file name, with the form's .frx beside it.

    vba_lint picks its checks by extension and looks for a .frx next to a
    .frm, so a copy named <name>.frm.incoming skipped all of them."""
    d = scratch_dir("vbu-lint-")
    try:
        path = os.path.join(d, filename)
        write_text(path, text)
        if frx:
            shutil.copyfile(frx, os.path.splitext(path)[0] + ".frx")
        return run_lint([path])
    finally:
        shutil.rmtree(d, ignore_errors=True)


def git(*a):
    r = subprocess.run(["git", "-C", REPO] + list(a), capture_output=True, text=True)
    return r.returncode, (r.stdout + r.stderr).strip()


def record_seen(manifest, name, sha1, source, date=None):
    """Remember that the repo took in (or already held) this exact code for name.
    True when it was new. date: "YY-MM-DD", default today."""
    seen = manifest.setdefault("modules", {}).setdefault(name, {}).setdefault("seen", [])
    if any(s.get("sha1") == sha1 for s in seen):
        return False
    seen.append({"sha1": sha1, "from": source,
                 "date": date or datetime.date.today().strftime("%y-%m-%d")})
    return True


def cmd_record_seen(args):
    """record-seen --history: fingerprint every past version of every repo
    module into the manifest's "seen" (vbu 1.26)."""
    if not args.history:
        print("record-seen needs --history")
        return 2
    manifest = load_manifest()
    added = 0
    for name, rc in sorted(repo_components().items()):
        rel = os.path.relpath(rc.path, REPO).replace("\\", "/")
        ext = os.path.splitext(rc.path)[1]
        n = 0
        for h, date in git_revisions(rel):
            r = subprocess.run(["git", "-C", REPO, "show", "%s:%s" % (h, rel)], capture_output=True)
            if r.returncode != 0:
                # --follow: before a rename the file had another path
                r2 = subprocess.run(["git", "-C", REPO, "log", "-1", "--format=", "--name-only",
                                     "--follow", h, "--", rel], capture_output=True, text=True)
                old = (r2.stdout or "").strip().splitlines()
                if r2.returncode != 0 or not old:
                    continue
                r = subprocess.run(["git", "-C", REPO, "show", "%s:%s" % (h, old[-1])],
                                   capture_output=True)
                if r.returncode != 0:
                    continue
            tmpdir = scratch_dir("vbu-seen-")
            tmp = os.path.join(tmpdir, rc.name + ext)
            try:
                with io.open(tmp, "wb") as f:
                    f.write(r.stdout)
                fp = fingerprint(Component(tmp))
            finally:
                shutil.rmtree(tmpdir, ignore_errors=True)
            if record_seen(manifest, name, fp, "repo history " + h, date[2:] if len(date) == 10 else date):
                n += 1
        if n:
            print("%-28s %d version(s) recorded" % (name, n))
        added += n
    if added:
        save_manifest(manifest)
    print("record-seen: %d fingerprint(s) added" % added)
    return 0


def cmd_rename_staged(args):
    """Rename a component in a backup's staging folder before apply-backup."""
    old, new = args.old, args.new
    if not re.match(r"^[A-Za-z]\w*$", new) or len(new) > NAME_LIMIT:
        print("the new name must be a VBA identifier of at most %d characters" % NAME_LIMIT)
        return 2
    cpath = os.path.join(args.staging, "components.json")
    with io.open(cpath, "r", encoding="utf-8-sig") as f:
        meta = json.load(f)
    entry = next((c for c in meta["components"] if c["name"] == old), None)
    if entry is None:
        print("no component %s in %s" % (old, args.staging))
        return 2
    if any(c["name"].lower() == new.lower() for c in meta["components"]):
        print("the staging folder already has a component called %s" % new)
        return 2
    exp = os.path.join(args.staging, "export")
    src = os.path.join(exp, entry["file"])
    ext = os.path.splitext(entry["file"])[1]
    text = read_raw(src)
    assert ('Attribute VB_Name = "%s"' % old) in text, "no VB_Name line for " + old
    text = text.replace('Attribute VB_Name = "%s"' % old, 'Attribute VB_Name = "%s"' % new, 1)
    text = re.sub(r"(?m)^('\s*Module\s*:\s*)" + re.escape(old) + r"\b", lambda m: m.group(1) + new, text)
    if ext.lower() == ".frm":
        text = text.replace('"%s.frx"' % old, '"%s.frx"' % new)
        text = re.sub(r"(?m)^(Begin \{[^}]+\} )" + re.escape(old) + r"\b", lambda m: m.group(1) + new, text)
        frx = os.path.splitext(src)[0] + ".frx"
        if os.path.exists(frx):
            os.replace(frx, os.path.join(exp, new + ".frx"))
    write_text(os.path.join(exp, new + ext), text)
    os.remove(src)
    entry["name"], entry["file"] = new, new + ext
    with io.open(cpath + ".tmp", "w", encoding="utf-8") as f:
        json.dump(meta, f, indent=2)
    os.replace(cpath + ".tmp", cpath)
    fpath = os.path.join(args.staging, "fingerprints.json")
    if os.path.exists(fpath):
        with io.open(fpath, "r", encoding="utf-8") as f:
            fps = json.load(f)
        if old in fps:
            fps[new] = fps.pop(old)
            with io.open(fpath, "w", encoding="utf-8") as f:
                json.dump(fps, f, indent=2)
    rpath = os.path.join(args.staging, "renames.json")
    renames = {}
    if os.path.exists(rpath):
        with io.open(rpath, "r", encoding="utf-8") as f:
            renames = json.load(f)
    renames[new] = renames.pop(old, old)          # keep the name it had in the file
    with io.open(rpath, "w", encoding="utf-8") as f:
        json.dump(renames, f, indent=2)
    print("renamed %s -> %s in the staging folder; apply-backup records %s as a former name"
          % (old, new, renames[new]))
    return 0


def cmd_proc(args):
    """Record where one procedure of a repo module went: moved or renamed
    (manifest "renamed") or dropped on purpose ("removed"). A backup then
    stops listing it as only in the file, and an update rewrites its callers
    (moved) or does not count it as lost (removed)."""
    manifest = load_manifest()
    repo = repo_components()
    by_lower = {k.lower(): k for k in repo}
    name = by_lower.get(args.module.lower()) or alias_map(manifest).get(args.module.lower()) \
        or args.module
    rc = find_repo_module(name)
    if rc is None:
        print("the repo has no module %s (Modules/, Modules/Deprecated/ or Pending/)" % args.module)
        return 2
    if any(p.name.lower() == args.name.lower() for p in rc.procs.values()) \
            and not getattr(rc, "deprecated", False):
        print("%s still has %s - a procedure the module holds is neither moved nor removed"
              % (rc.name, args.name))
        return 2
    info = manifest.setdefault("modules", {}).setdefault(rc.name, {})
    before = []
    for key in ("renamed", "removed"):       # one entry per procedure, whatever its case
        for k in [k for k in info.get(key, {}) if k.lower() == args.name.lower()]:
            before.append('"%s": %s -> %s' % (key, k, info[key].pop(k)))
        if key in info and not info[key]:
            del info[key]
    if args.moved_to:
        mod, _, proc = args.moved_to.rpartition(".")
        home = repo.get(by_lower.get(mod.lower(), mod)) if mod else rc
        if home is None:
            print("the repo has no module %s to move %s to" % (mod, args.name))
            return 2
        tp = next((p for p in home.procs.values() if p.name.lower() == proc.lower()), None)
        if tp is None:
            print("%s has no procedure %s" % (home.name, proc))
            return 2
        if home.name == rc.name and tp.name.lower() == args.name.lower():
            print("%s.%s is the procedure itself - nothing moved" % (rc.name, args.name))
            return 2
        if home.name != rc.name and tp.scope == "private":
            print("%s.%s is Private - callers in other modules cannot reach it" % (home.name, tp.name))
            return 2
        target = tp.name if home.name == rc.name else "%s.%s" % (home.name, tp.name)
        info.setdefault("renamed", {})[args.name] = target
        print("%s.%s -> %s, recorded under \"renamed\"" % (rc.name, args.name, target))
        print("  now: %s" % tp.header.strip())
        print("  an update rewrites every caller of %s to it - the signatures must be compatible"
              % args.name)
    else:
        reason = (args.removed or "").strip()
        if not reason:
            print("--removed needs the reason the procedure was dropped")
            return 2
        info.setdefault("removed", {})[args.name] = reason
        print("%s.%s: removed on purpose (%s), recorded under \"removed\"" % (rc.name, args.name, reason))
    for b in before:
        print("  replaced " + b)
    save_manifest(manifest)
    return 0


def find_repo_module(name):
    """The repo's copy of a module, by exact name: Modules/, Modules/Deprecated/,
    then Pending/ (forms waiting for their own review). None when absent."""
    repo = repo_components()
    if name in repo:
        return repo[name]
    pending = os.path.join(REPO, "Pending")
    for ext in (".bas", ".cls", ".frm"):
        p = os.path.join(pending, name + ext)
        if os.path.exists(p):
            return Component(p)
    return None


def cmd_verdict(args):
    """Record a verdict on one component of a backup's staging folder: this exact
    copy was reviewed and declined, so later backups and updates know it."""
    meta, comps = load_staging(args.staging)
    fc = next((c for c in comps if c.name == args.component), None)
    if fc is None:
        print("no component %s in %s" % (args.component, args.staging))
        return 2
    fpath = os.path.join(args.staging, "fingerprints.json")
    fps = {}
    if os.path.exists(fpath):
        with io.open(fpath, "r", encoding="utf-8") as f:
            fps = json.load(f)
    if fc.name not in fps:
        print("fingerprints.json has no %s - run plan --mode backup on the untouched export "
              "first; it records what the file held" % fc.name)
        return 2
    sha1 = fps[fc.name]
    manifest = load_manifest()
    date = args.date or datetime.date.today().strftime("%y-%m-%d")
    source = os.path.basename(meta.get("file", "?"))
    if args.verdict == "project":
        # project code, no module's copy: the top-level list, named by component
        if args.module:
            print("a project verdict names no module - leave out --module")
            return 2
        entry = {"sha1": sha1, "verdict": "project", "component": fc.name, "date": date,
                 "from": source, "reason": args.reason}
        verdicts = manifest.setdefault("verdicts", [])
        verdicts[:] = [v for v in verdicts if v.get("sha1") != sha1] + [entry]
        save_manifest(manifest)
        print("%s: project, recorded (%s)" % (fc.name, sha1[:10]))
        return 0
    if args.module:
        target = args.module
    else:
        m = match_component(fc, repo_components(), alias_map(manifest))
        if m["how"] not in ("name", "alias", "content") or m.get("warn"):
            print("%s does not map to one repo module (%s) - name it with --module"
                  % (fc.name, m.get("warn") or m["how"]))
            return 2
        target = m["repo"]
    rc = find_repo_module(target)
    if rc is None:
        print("the repo has no module %s (Modules/, Modules/Deprecated/ or Pending/)" % target)
        return 2
    entry = {"sha1": sha1, "verdict": args.verdict, "repo_version": rc.version(),
             "date": date, "from": source, "reason": args.reason}
    verdicts = manifest.setdefault("modules", {}).setdefault(target, {}).setdefault("verdicts", [])
    verdicts[:] = [v for v in verdicts if v.get("sha1") != sha1] + [entry]
    save_manifest(manifest)
    print("%s -> %s: %s, recorded (repo %s, %s)" % (fc.name, target, args.verdict,
                                                    rc.version() or "-", sha1[:10]))
    if fingerprint(fc) != sha1:
        print("  note: the staging copy has been edited since export; the verdict is on the "
              "untouched copy, so this staging folder's plan still shows it as before")
    return 0


PENDING_HEAD = ["Rank", "Tier", "File", "Component", "Was", "From", "Set aside", "Came in as", "State",
                "Notes file", "What it is / why look", "Overlaps", "Next step"]
PENDING_STATE = PENDING_HEAD.index("State")     # "" (waiting), "looking" or "Done"
PENDING_DONE = "Done"                           # the component left Pending/; its row stays
PENDING_TIER_LACKS = "1 - holds something the library lacks"
PENDING_TIER_OLDER = "4 - older copy of something the repo has"


def set_aside(fc, it, rc, meta):
    """Put a held copy of a library module into Pending/: the file as exported,
    a <name>.txt of notes, and a row in Pending.csv. Returns (file name, rank,
    tier). The tier is a first guess for the list - 1 when the copy has
    procedures the library lacks, 4 otherwise - and is the reviewer's to move.

    Only a copy of a library module comes here (matched by name, former name
    or content). A component that merely resembles one may be a project's own
    code, which is not this repo's to keep: it stays in _conflicts/, local."""
    import csv
    folder = os.path.join(REPO, "Pending")
    if not os.path.isdir(folder):
        os.makedirs(folder)
    path = os.path.join(folder, "Pending.csv")              # read first: nothing is written beside a list it cannot extend
    rows = []
    if os.path.exists(path):
        with io.open(path, "r", encoding="utf-8-sig", newline="") as f:
            got = list(csv.reader(f))
        if got and got[0] != PENDING_HEAD:
            raise SystemExit("Pending.csv has other columns than vbu.py writes (%s) - nothing set aside"
                             % ", ".join(got[0]))
        rows = got[1:]
    src = meta.get("file", "?")
    src_label = os.path.basename(src)
    today = datetime.date.today().strftime("%y-%m-%d")
    stem, ext = os.path.splitext(os.path.basename(fc.path))
    fname = stem + ext
    if os.path.exists(os.path.join(folder, fname)):       # the name is taken by another copy
        fname = "%s (%s)%s" % (stem, src_label, ext)
    if os.path.exists(os.path.join(folder, fname)):
        fname = "%s (%s %s)%s" % (stem, src_label, datetime.datetime.now().strftime("%y%m%d-%H%M%S"), ext)
    dest = os.path.join(folder, fname)
    write_text(dest + ".incoming", read_raw(fc.path))
    os.replace(dest + ".incoming", dest)
    frx = os.path.splitext(fc.path)[0] + ".frx"
    if fc.ctype == T_FORM and os.path.exists(frx):
        with io.open(frx, "rb") as s, io.open(os.path.splitext(dest)[0] + ".frx", "wb") as t:
            t.write(s.read())
    only = it.get("only_file") or []
    tier = PENDING_TIER_LACKS if only else PENDING_TIER_OLDER
    status = "CONFLICT" if it["action"] == "conflict" else "WARN"
    note_name = os.path.splitext(fname)[0] + ".txt"
    rule = "=" * 60
    note = ["%s - held by the backup of %s (%s)" % (os.path.splitext(fname)[0], src_label, today), rule, "",
            "Source: %s, exported as is (no documentation added)." % src,
            "File here: %s" % fname,
            "Status: %s - the backup plan could not decide it. A copy of the library's" % status,
            "%s; set aside for review. Decide: back it up (bump its version / document" % rc.name,
            "it), record a verdict (older / damaged / project-fork), or delete it.", "",
            "Backup plan said", "----------------",
            "[%s] %-28s %-6s %s -> %s %s" % (ICON[it["action"]], fc.name, fc.version() or "-", it["type"],
                                             rc.name, rc.version() or "-"),
            "         %s" % it["reason"]]
    if it.get("diff"):
        note.append("         %s" % it["diff"])
    note += ["", "For the code differences, procedure by procedure:",
             "    python scripts\\vbu.py compare \"Pending\\%s\" \"%s\" -v" % (fname, os.path.relpath(rc.path, REPO)),
             "", "Review notes", "-" * 60, "(none yet)"]
    write_text(os.path.join(folder, note_name), "\r\n".join(note) + "\r\n")
    # the list: before the first row of a later tier that is not Done (after
    # the last such row when there is none), ranks renumbered. Only a new row
    # moves the ranks; a row that is looked at or Done stays put.
    what = "v%s against the library's %s. %s" % (
        fc.version() or "-", rc.version() or "-",
        ("Only here: " + ", ".join(only)) if only else it["reason"])
    row = ["", tier, fname, fc.name, "", src_label, today, "held by a backup plan", "", note_name, what,
           "%s %s" % (rc.name, rc.version() or ""),
           "Decide what only it has, then record a verdict" if only else "Record a verdict, delete"]
    waiting = [i for i, r in enumerate(rows) if len(r) > PENDING_STATE and r[PENDING_STATE] != PENDING_DONE]
    lower = [i for i in waiting if rows[i][1][:1] > tier[:1]]       # rows that deserve a look less
    at = lower[0] if lower else (waiting[-1] + 1 if waiting else len(rows))
    rows.insert(at, row)
    for i, r in enumerate(rows, 1):
        r[0] = str(i)
    buf = io.StringIO(newline="")
    w = csv.writer(buf, lineterminator="\r\n")
    w.writerow(PENDING_HEAD)
    w.writerows(rows)
    data = buf.getvalue().encode("utf-8-sig")
    with io.open(path + ".tmp", "wb") as f:
        f.write(data)
    os.replace(path + ".tmp", path)
    return fname, at + 1, tier


def cmd_apply_backup(args):
    meta, comps = load_staging(args.staging)
    repo, manifest = repo_components(), load_manifest()
    include = [n for n in (args.include or "").split(",") if n.strip()]
    items = plan_backup(meta, comps, repo, manifest, include, pending_components())
    by_name = {c.name: c for c in comps}
    done, held, parked, pended = [], [], [], []
    stamp = datetime.datetime.now().strftime("%y%m%d-%H%M%S")
    src_label = os.path.basename(meta.get("file", "?"))
    fpath = os.path.join(args.staging, "fingerprints.json")
    fps = {}
    if os.path.exists(fpath):
        with io.open(fpath, "r", encoding="utf-8") as f:
            fps = json.load(f)
    rpath = os.path.join(args.staging, "renames.json")
    staged_renames = {}                        # new name -> the name it had in the file
    if os.path.exists(rpath):
        with io.open(rpath, "r", encoding="utf-8") as f:
            staged_renames = json.load(f)
    for it in items:
        act = it["action"]
        fc = by_name.get(it["component"])
        if act in ("take", "new", "none") and fc is not None and fc.name in fps:
            record_seen(manifest, it.get("rename_to") or it.get("repo") or fc.name,
                        fps[fc.name], src_label)
        if act in ("take", "new"):
            target = it.get("rename_to") or fc.name
            ext = EXT[fc.ctype]
            folder = os.path.dirname(repo[target].path) if target in repo else MODULES
            dest = os.path.join(folder, target + ext)
            text = read_raw(fc.path)
            if target != fc.name:
                text = text.replace('Attribute VB_Name = "%s"' % fc.name,
                                    'Attribute VB_Name = "%s"' % target, 1)
            # Change Log: new entries into ChangeLogs/, the header to its newest
            # LOG_KEEP. A module coming in under a new name takes its former
            # name's archive with it.
            formers = [n for n in [fc.name, staged_renames.get(fc.name)] if n and n != target]
            old_arch = read_archive(target)
            moved_from = None
            if old_arch is None:
                moved_from = next((n for n in formers if read_archive(n) is not None), None)
                old_arch = read_archive(moved_from) if moved_from else None
            text, arch, log_notes = archive_changelog(
                text, target, old_arch, read_raw(repo[target].path) if target in repo else None)
            frx = os.path.splitext(fc.path)[0] + ".frx"
            ok, out = lint_as(text, target + ext,
                              frx if fc.ctype == T_FORM and os.path.exists(frx) else None)
            if not ok:
                held.append("%s: lint failed, not taken\n%s" % (fc.name, out))
                continue
            if arch is not None and arch != old_arch:
                write_archive(target, arch)
            if moved_from:
                os.remove(archive_path(moved_from))
            tmp = dest + ".incoming"
            write_text(tmp, text)
            os.replace(tmp, dest)
            for n in log_notes:
                print("log   : %s: %s" % (target, n))
            if fc.ctype == T_FORM and os.path.exists(frx):
                with io.open(frx, "rb") as s, io.open(os.path.splitext(dest)[0] + ".frx", "wb") as t:
                    t.write(s.read())
            for former in ([fc.name] if target != fc.name else []) + \
                    ([staged_renames[fc.name]] if fc.name in staged_renames else []):
                entry = manifest["modules"].setdefault(target, {})
                al = entry.setdefault("aliases", [])
                if former not in al:
                    al.append(former)
            old = it.get("repo_version")
            done.append("%s %s%s" % (target, (old + "->") if old else "added ", fc.version()))
        elif act in ("needs-docs", "needs-bump", "needs-strip"):
            held.append("%s: %s" % (it["component"], it["reason"]))
        elif act in ("conflict", "warn") and it.get("repo") and not (it.get("match") or {}).get("warn"):
            # a held copy of a library module waits in Pending/, in the repo (v1.42)
            fname, rank, tier = set_aside(fc, it, repo[it["repo"]], meta)
            pended.append((fc.name, "%s: %s  (set aside as Pending/%s, rank %d, tier %s)"
                           % (fc.name, it["reason"], fname, rank, tier)))
        elif act == "conflict" or act == "warn":
            d = os.path.join(CONFLICTS, stamp)
            if not os.path.isdir(d):
                os.makedirs(d)
            dest = os.path.join(d, os.path.basename(fc.path))
            write_text(dest, read_raw(fc.path))
            if it.get("repo"):
                rc = repo[it["repo"]]
                _, ad, ap = fc.code_signature()
                _, bd, bp = rc.code_signature()
                diff = list(difflib.unified_diff(
                    ["\n".join(bd)] + ["%s\n%s" % (k, "\n".join(bp[k])) for k in sorted(bp)],
                    ["\n".join(ad)] + ["%s\n%s" % (k, "\n".join(ap[k])) for k in sorted(ap)],
                    "repo/" + rc.name, "file/" + fc.name, lineterm=""))
                with io.open(dest + ".diff.txt", "w", encoding="utf-8") as f:
                    f.write("\n".join(diff) + "\n")
            parked.append("%s: %s  (parked in %s)" % (it["component"], it["reason"],
                                                     os.path.relpath(d, REPO)))
    save_manifest(manifest)
    write_readme()
    print("taken : " + (", ".join(done) if done else "nothing"))
    for h in held:
        print("HELD  : " + h)
    for p in parked:
        print("PARKED: " + p)
    for _, p in pended:
        print("PENDING: " + p)
    if not done and not pended:
        return 0 if not held else 2
    # a pathspec that matches nothing makes git add nothing at all
    git("add", "-A", "Modules", "manifest.json", "README.md",
        *((["ChangeLogs"] if os.path.isdir(CHANGELOGS) else []) +
          (["Pending"] if pended else [])))
    code, out = git("diff", "--cached", "--quiet")
    if code == 0:
        print("git   : nothing changed")
        return 0
    msg = "Backup from %s: %s%s\n\nCo-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>" % (
        src_label, ", ".join(done) if done else "nothing taken",
        ("; set aside in Pending: " + ", ".join(n for n, _ in pended)) if pended else "")
    code, out = git("commit", "-q", "-m", msg)
    print("git   : " + ("committed" if code == 0 else "COMMIT FAILED " + out))
    if code == 0 and not args.no_push:
        rc, remotes = git("remote")
        if remotes.strip():
            code, out = git("push", "-q", "origin", "HEAD")
            print("push  : " + ("pushed" if code == 0 else "PUSH FAILED " + out))
        else:
            print("push  : no remote configured")
    return 0 if not held else 2


def log_points(body):
    """The "* " points of a Change Log entry, header or archive, each on one line."""
    points = []
    for ln in body[1:]:
        s = re.sub(r"^\s*'?\s*", "", ln.rstrip())
        if s.startswith("* "):
            points.append(s[2:])
        elif points and s:
            points[-1] += " " + s
    return points


def log_words(text):
    return set(w.lower() for w in re.findall(r"[A-Za-z_]\w{3,}|\d{2,}", text)) - LOG_COMMON_WORDS


def grown_entries(text, archive_text):
    """Header points added after their entry was archived: [(version, point)].

    The archive may word an entry differently, or as fewer points, so an
    entry counts only when its header has more points than the archive AND
    fewer than LOG_POINT_SHARE of one point's words are in the archive entry.
    A point reworded in the header, or one that says little new, is not seen."""
    lines = text.replace("\r\n", "\n").split("\n")
    span = changelog_span(lines)
    if span is None or not archive_text:
        return []
    archived = dict(parse_archive(archive_text))
    found = []
    for v, body in header_entries(lines, span)[1]:
        if v not in archived:
            continue
        points, there = log_points(body), log_points(archived[v])
        if len(points) <= len(there):
            continue
        have = log_words(" ".join(there))
        for p in points:
            words = log_words(p)
            if words and len(words & have) < LOG_POINT_SHARE * len(words):
                found.append((v, p))
    return found


def cmd_changelog(args):
    """Archive the Change Log of repo modules (all, or the ones named) into
    ChangeLogs/ and trim each header to its newest LOG_KEEP entries. Without
    --write it only reports, and exits 1 when anything is out of order. A
    header point its archive entry lacks is only reported, with --write too:
    the archive holds the full wording, so it is added there by hand."""
    repo = repo_components()
    pending = by_hand = 0
    for name in (args.names or sorted(repo)):
        if name not in repo:
            print("%-24s no such repo module" % name)
            pending += 1
            continue
        path = repo[name].path
        text = read_raw(path)
        old_arch = read_archive(name)
        new, arch, notes = archive_changelog(text, name, old_arch)
        changed = new.replace("\r\n", "\n") != text.replace("\r\n", "\n") or arch != old_arch
        if not notes and changed:
            notes = ["Change Log layout rewritten"]
        grown = grown_entries(text, arch)
        notes = notes + ["v%s has a point ChangeLogs/%s.txt lacks, add it there by hand: %s" % (
            v, name, p if len(p) <= 60 else p[:57] + "...") for v, p in grown]
        by_hand += 1 if grown else 0
        print("%-24s %s" % (name, "; ".join(notes) if notes else "in order"))
        if not changed:
            continue
        pending += 1
        if args.write:
            if arch is not None and arch != old_arch:
                write_archive(name, arch)
            write_text(path + ".tmp", new)
            if os.path.getsize(path + ".tmp") == 0:
                raise IOError("%s came out empty - not written" % name)
            os.replace(path + ".tmp", path)
    if args.write:
        print("%d module(s) written" % pending)
        return 1 if by_hand else 0
    return 1 if pending or by_hand else 0


def cmd_verify_update(args):
    """After an update: every replaced/added module in the file now carries the repo's code."""
    with io.open(os.path.join(args.staging, "plan.json"), "r", encoding="utf-8") as f:
        plan = json.load(f)
    vdir = os.path.join(args.staging, "verify")
    bad = 0
    for it in plan["items"]:
        if it["action"] != "remove":
            continue
        left = [f for f in os.listdir(vdir) if os.path.splitext(f)[0] == it["component"]] \
            if os.path.isdir(vdir) else []
        if left:
            print("STILL IN %s should be gone (superseded by %s)" % (it["component"],
                                                                   it.get("superseded_by")))
            bad += 1
        else:
            print("ok       %s removed (superseded by %s)" % (it["component"], it.get("superseded_by")))
    targets = [(it["repo"], it["repo_file"]) for it in plan["items"] if it["action"] == "replace"]
    targets += [(a["repo"], a["repo_file"]) for a in plan["add"]]
    for name, rel in targets:
        rc = Component(os.path.join(REPO, rel))
        cands = [f for f in os.listdir(vdir) if os.path.splitext(f)[0] == name] if os.path.isdir(vdir) else []
        if not cands:
            print("MISSING  %s is not in the file after the update" % name)
            bad += 1
            continue
        fc = Component(os.path.join(vdir, cands[0]))
        d = code_diff(fc, rc)
        if d["relation"] == "identical" and fc.version() == rc.version():
            print("ok       %s %s" % (name, rc.version()))
        else:
            print("MISMATCH %s: %s %s" % (name, d["relation"], describe(d)))
            bad += 1
    return 1 if bad else 0


def readme_text():
    """README.md as the template, Modules/ and manifest.json make it, with LF."""
    repo, manifest = repo_components(), load_manifest()
    successors = successor_map(manifest)
    rows, old_rows = [], []
    for name in sorted(repo):
        c = repo[name]
        al = ", ".join(manifest.get("modules", {}).get(name, {}).get("aliases", []))
        if getattr(c, "deprecated", False):
            succ = successors.get(name.lower(), ("-", {}))[0]
            old_rows.append("| `%s` | %s | %s | `%s` | %s |" % (name, TYPE_NAMES[c.ctype],
                                                               c.version() or "-", succ, al or ""))
            continue
        rows.append("| `%s` | %s | %s | %s | %s |" % (name, TYPE_NAMES[c.ctype], c.version() or "-",
                                                     c.purpose().replace("|", "/"), al or ""))
    with io.open(README_TEMPLATE, "r", encoding="utf-8") as f:
        template = f.read()
    body = template.replace("{{TABLE}}", "\n".join(rows))
    return body.replace("{{DEPRECATED}}", "\n".join(old_rows) or "| - | | | | |")


def write_readme():
    body = readme_text()
    with io.open(os.path.join(REPO, "README.md"), "w", encoding="utf-8", newline="\r\n") as f:
        f.write(body)


def cmd_readme(args):
    """Regenerate README.md. With --check, write nothing: print the lines that
    differ from what would be written, and exit 1 when there are any. Line
    endings are not compared: a checkout may convert them."""
    if not args.check:
        write_readme()
        return 0
    path = os.path.join(REPO, "README.md")
    have = ""
    if os.path.exists(path):
        with io.open(path, "r", encoding="utf-8") as f:
            have = f.read()
    want = readme_text()
    if have == want:
        print("README.md is up to date")
        return 0
    print("README.md is out of date (- as it is, + as it should be):")
    for line in list(difflib.unified_diff(have.split("\n"), want.split("\n"), n=0, lineterm=""))[2:]:
        if not line.startswith("@@"):
            print("  " + line.encode("ascii", "backslashreplace").decode("ascii"))
    print("Fix: python scripts/vbu.py readme. A - line that is no module row may have been added to "
          "README.md only: put it in scripts/readme_template.md first, or it is lost.")
    return 1


def main(argv):
    ap = argparse.ArgumentParser(prog="vbu")
    sub = ap.add_subparsers(dest="cmd")
    s = sub.add_parser("scan"); s.add_argument("files", nargs="+")
    s = sub.add_parser("compare"); s.add_argument("a"); s.add_argument("b")
    s.add_argument("-v", "--verbose", action="store_true")
    s = sub.add_parser("plan"); s.add_argument("--staging", required=True)
    s.add_argument("--mode", choices=["backup", "update"], required=True)
    s.add_argument("--include")
    s = sub.add_parser("apply-backup"); s.add_argument("--staging", required=True)
    s.add_argument("--include"); s.add_argument("--no-push", action="store_true")
    s = sub.add_parser("verify-update"); s.add_argument("--staging", required=True)
    s = sub.add_parser("rename-staged"); s.add_argument("--staging", required=True)
    s.add_argument("--old", required=True); s.add_argument("--new", required=True)
    s = sub.add_parser("verdict"); s.add_argument("--staging", required=True)
    s.add_argument("--component", required=True)
    s.add_argument("--verdict", choices=VERDICTS, required=True)
    s.add_argument("--reason", required=True)
    s.add_argument("--module"); s.add_argument("--date")
    s = sub.add_parser("proc"); s.add_argument("--module", required=True)
    s.add_argument("--name", required=True)
    g = s.add_mutually_exclusive_group(required=True)
    g.add_argument("--moved-to"); g.add_argument("--removed")
    s = sub.add_parser("readme"); s.add_argument("--check", action="store_true")
    s = sub.add_parser("changelog"); s.add_argument("names", nargs="*")
    s.add_argument("--write", action="store_true")
    s = sub.add_parser("record-seen"); s.add_argument("--history", action="store_true")
    args = ap.parse_args(argv[1:])
    if args.cmd == "scan":
        return cmd_scan(args)
    if args.cmd == "compare":
        return cmd_compare(args)
    if args.cmd == "plan":
        return cmd_plan(args)
    if args.cmd == "apply-backup":
        return cmd_apply_backup(args)
    if args.cmd == "verify-update":
        return cmd_verify_update(args)
    if args.cmd == "rename-staged":
        return cmd_rename_staged(args)
    if args.cmd == "verdict":
        return cmd_verdict(args)
    if args.cmd == "proc":
        return cmd_proc(args)
    if args.cmd == "record-seen":
        return cmd_record_seen(args)
    if args.cmd == "changelog":
        return cmd_changelog(args)
    if args.cmd == "readme":
        return cmd_readme(args)
    ap.print_help()
    return 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
