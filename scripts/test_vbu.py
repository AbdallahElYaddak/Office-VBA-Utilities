"""
test_vbu.py - tests for vbu.py.

    python scripts\\test_vbu.py

The VBE exports in the machine's ANSI codepage, so a module can hold bytes
cp1252 does not define - 0x81 is a Shift-JIS lead byte and a cp1256 letter.
These tests check such bytes reach Modules\\ and _conflicts\\ unchanged.

Author : Abdallah Ali
Version: 1.38

Change Log:
  v1.38 - 27-01-01
      * Lint32BitNames (vba_lint 1.13): a Declare of Get/SetWindowLongPtrA/W
        fails where 32-bit Office can reach it; a Win64 branch, the Else of
        Not Win64, an x64-only module, a comment and another library pass.
  v1.37 - 26-12-30
      * ReadmeCheck (vbu 1.52): readme --check passes on a README readme
        wrote, whatever its line endings; fails on a stale version, a changed
        alias, a module added, a line only README.md has, and no README.md;
        names the lines, prints non-ASCII safely, and writes nothing.
  v1.36 - 26-12-25
      * LintReservedNames (vba_lint 1.11): a procedure, variable, constant or
        parameter named after a reserved word fails, letter case aside, on a
        continued line too; words VBA accepts, longer names, calls, Type
        and Enum members, Declares, comments and strings stay quiet.
  v1.35 - 26-12-23
      * LintBusyWaits (vba_lint 1.10): a Do or While loop with DoEvents and
        no pause warns, on one line or several; a pause by any of its names
        clears it, in a loop inside it too; a comment, a string, a For loop,
        a loop without DoEvents and a Deprecated folder stay quiet.
  v1.34 - 26-11-17
      * ApplySetsAside (vbu 1.43): the row's old State is "Came in as" and
        its new State is empty; Done rows are kept and a new row goes before
        the first row of a later tier that is not Done; a Pending.csv with other
        columns stops apply-backup and is left as it was.
      * PendingList: the header is the one vbu.py writes; State is empty,
        "looking" or "Done"; the files in Pending/ are exactly the rows
        that are not Done; a Done row names no notes file and says how it
        ended in "Next step".
  v1.33 - 26-11-13
      * ApplySetsAside (vbu 1.42): apply-backup writes a held copy of a
        library module into Pending/ byte for byte, with a notes file and
        a Pending.csv row (tier 1 when it has a procedure of its own, tier
        4 otherwise), stages Pending for the commit and leaves _conflicts
        and the library copy alone; applying again adds nothing; a second
        copy of the same name gets "<Name> (<file>)" and ranks by tier; a
        component that only resembles a module still goes to _conflicts.
  v1.32 - 26-11-13
      * PendingAware (vbu 1.41): a component Pending/ holds whole - the same
        code under another name, or all its procedures in a merged file -
        is "pending" and is not parked; one held in part stays open with a
        "partly in" line; a module of comments matches only the very same
        lines; a held copy of a library module identical to its Pending
        file is pending and leaves the library copy untouched; "also in
        the repo" names a Pending file; without a Pending folder nothing
        changes.
      * PendingList: Pending/Pending.csv has exactly one row for every
        component file in Pending/, ranks run 1..n, and every notes file
        it names exists.
  v1.31 - 26-11-13
      * ProcMoves (vbu 1.40): a copy that would be taken, or needs only a
        bump, while it holds procedures the manifest moved or removed is
        needs-strip ([STRP]) and apply-backup holds it, leaving the repo
        copy untouched; once they are out it is decided as usual; without
        the manifest entries nothing is held for stripping.
      * ManifestOrder: the committed manifest.json is byte for byte what
        save_manifest writes (sorted keys), so a command that records one
        entry does not also re-order the file.
  v1.30 - 26-11-13
      * ProcMoves (vbu 1.39): a copy whose only extra procedures the
        manifest moved or removed is behind the repo (same or lower
        version) and a warning at a higher version, whether or not it also
        lacks repo code; without the entries it still adds to the repo
        code; an extra procedure of its own still adds.
  v1.29 - 26-11-13
      * ProcMoves (vbu 1.38): a backup plan lists a procedure the manifest
        moved or removed apart from "only in file" (a "renamed" target that
        does not exist settles nothing); a namesake in another repo module
        is hinted with "same code" or "code differs"; the decision is the
        same with and without the entries; the decision table has the
        "Elsewhere in the repo" column in a backup and not in an update;
        the proc command writes "renamed" and "removed", replaces an
        earlier entry, and refuses a procedure the module still has, a
        missing target, a missing module, an empty reason and a Private
        target in another module.
  v1.28 - 26-10-24
      * OneLineBlocks (vbu 1.35): one-line procedures ("Sub X(): End Sub",
        a trailing comment, a body, a named argument, a Property) each
        parse as their own procedure and the next one is not swallowed; a
        string holding ": End Sub" closes nothing; a one-line Enum ends
        on its line (a Private one's members are not public, a Public
        one's are); a one-liner's header stops at the first ':' (its
        return type reads right); the fingerprint of such a module is the
        one vbu 1.34 gave, so recorded verdicts keep matching.
  v1.27 - 26-10-24
      * LintDateLiteral (vba_lint 1.8): a typed Function with a date
        literal default is clean; an untyped one still warns; a type
        character (x#) is not taken for a date.
  v1.26 - 26-10-23
      * RenamedProcs (vbu 1.33): a procedure moved under a new name has its
        bare calls rewritten (bare stays bare), its qualified ones as
        before, and its new module added; a component defining a procedure
        of the old name keeps its bare calls (move and in-module rename
        alike), with a "left alone" warning.
  v1.25 - 26-10-20
      * LintLogging (vba_lint 1.4): DEBUG_MODE in code fails, not in a
        comment, a string or a Rem; "#If NO_TOOLS_LOG = 0" warns, not
        under a Deprecated folder; the new form is clean; warnings leave
        the exit code at 0.
  v1.24 - 26-10-19
      * SignatureChanges (vbu 1.29): proc_signature reads kind, return
        type and parameters (no As is Variant; arrays, defaults holding a
        comma, ParamArray); signature_changes names a new return type,
        Sub <-> Function, a removed or new required parameter, a moved
        position, a type, Optional or ByRef change, and nothing for an
        added "As Variant" or a new Optional at the end. The update plan
        warns with the callers; not without one, not for a Private
        procedure, nor for a string labelling the caller's own namesake.
        Manifest "breaking": printed when the update crosses
        "since" and the file calls it; not when the file is already past
        it, the repo is not yet at it, or nothing calls it.
  v1.23 - 26-10-12
      * ChangelogArchive (vbu 1.27): the header keeps the newest 10
        entries and the pointer line, the archive every entry word for
        word, newest first; a second run changes nothing; a deeper line
        starting with a version is not an entry; archived wording is
        kept; the repo header's wording wins for a version both hold; a
        version named twice, or no Change Log, leaves the module alone.
      * ChangelogBackup: apply-backup writes the archive and trims the
        header, bytes cp1252 does not define intact in both.
      * ApplyBackup: the new module is byte for byte but for the pointer
        line. Scratch points CHANGELOGS into its scratch repo.
  v1.22 - 26-10-10
      * DeprecatedNotByContent (vbu 1.24): a copy resembling a live module
        and a deprecated one maps to the live one by content; the same
        setup without the rule is ambiguous; a deprecated module is still
        found by its name and by a former name.
  v1.21 - 26-10-10
      * BannerName (vbu 1.23): a banner names its component with Module:,
        Class:, Form:, Class Module: or UserForm: without a gap; none of
        them is "banner lacks Module (or Class / Form)"; a Form: that names
        another component is reported as a mismatch.
  v1.20 - 26-10-10
      * CarriedVerdicts (vbu 1.22): a judged copy is still found after vbu's
        own rewrites - enum members, a procedure renamed in its module, one
        moved to another module, a renamed module's qualifier (each former
        name tried) - and says it was carried; the copy as judged is found
        as before, not carried; a copy also edited by hand is not found; a
        string literal holding a new name is not undone; reverse_renames
        reads members, renamed and aliases.
  v1.19 - 26-10-10
      * MemberScope (vbu 1.21): a local or parameter in one procedure no
        longer stops a renamed enum member being rewritten in another -
        the two cases that broke one project's update
        (Globals_SearchHelpers' local Info, Docs_Planning's parameter
        Success); a local in the same procedure, or a module-level name,
        still does, and is reported where it sits in a rewrite position;
        member_scopes reads params, Dim/Static/ReDim/Const, module
        declarations, enum members and Type names.
      * VarHelpId (vbu 1.21): an exported class with the VBE's
        "Attribute x.VB_VarHelpID = -1" is identical to the hand-written
        file without it, and its fingerprint still differs (verdicts are
        keyed on the fingerprint as it always was).
      * MemberRenames.test_own_names_never_rewritten: a module-level name
        in a rewrite position is now reported (still not rewritten).
  v1.18 - 26-10-10
      * KindChange (vbu 1.20): a Sub in the file and a Function of the same
        name in the repo, or the reverse, is changed - not only in file nor
        only in repo - in code_diff, the report and the update, and compare
        -v diffs the pair; a Sub against a Property is still a loss.
      * RemovedProcs (vbu 1.20): manifest "removed" - a procedure dropped on
        purpose no longer holds the update; a bare call, a qualified one,
        or a string naming it from another component still does; a
        namesake's own call, another object's method, a comment and an own
        PROC_NAME label do not; another lost procedure still holds it. A
        string holds only when the whole literal names the procedure
        ("OldTest", "Tools_M.OldTest", a former name, "Book.dotm!...",
        "'Book'!...", "Proj.Module.Proc"); one that merely contains the word
        does not, and a concatenated name is - by design - not caught.
      * MovedProcTarget (vbu 1.20): the module a "renamed" entry moves a
        procedure to is added with its own dependencies when the file lacks
        it; not when the file has it, not twice when added for another
        reason, not for a rename within the module, not when held. When the
        file keeps its own copy of the target and it lacks the moved
        procedure, the moving module is held with that reason and no call
        is rewritten; a kept copy that has it, or a target being replaced,
        lets the moving module go in.
  v1.17 - 26-10-09
      * PrivateOnlyInFile (vbu 1.19): a property label "Name [Let]" is the
        property's own in any case; "Name_Let" no longer is.
  v1.16 - 26-10-09
      * PrivateOnlyInFile (vbu 1.18): another component's PROC_NAME label
        inside the procedure it names - in any case, with or without
        As String, and "Name [Let]" / "Name_Let" in a Property - no longer
        holds a Private helper; a label copied into another procedure, a
        module-level one, and an Application.Run string still do.
  v1.15 - 26-10-09
      * PrivateOnlyInClass (vbu 1.17): a class whose copy has a Private
        procedure the repo lacks is replaced; a Public one, a Private one
        named in another component's string, a WithEvents handler and
        Class_Terminate still hold it.
  v1.14 - 26-10-09
      * ProjectVerdicts (vbu 1.16): a project class that partly resembles a
        module is a conflict until the verdict command records it in the
        top-level list (once per fingerprint, never with --module); then a
        backup judges it and neither takes nor parks it, and an update
        keeps it.
  v1.13 - 26-10-09
      * Verdicts (vbu 1.15): a recorded verdict turns the backup conflict
        into "judged", found by fingerprint even under another module, and
        apply-backup parks nothing; another fingerprint still conflicts; an
        update replaces "older" and "damaged" copies, keeps a
        "project-fork" one, and still holds a judged copy whose own
        procedures the file may call; the verdict command writes one entry
        per fingerprint and wants --module when the match is unclear.
  v1.12 - 26-10-09
      * Boilerplate: two small modules sharing only the private LogIt are
        not matched as one module (vbu 1.14); sharing a real procedure
        still is.
  v1.11 - 26-09-29
      * MemberRenames: manifest "members" - Enum.Old, "As Enum = Old" and
        a bare Old in a named argument position are rewritten, across
        " _" continuations; the component's own names, other objects'
        methods, comments, strings and On Error are left alone; other bare
        uses are flagged; an update plan carries the edits.
  v1.10 - 26-09-27
      * Supersession: a renamed deprecated module is still found by its old
        name, replaced by the successor, and its calls rewritten.
      * OptionalDependency: "- Indirectly:" modules are not reported as
        unused; calling one directly is reported.
  v1.9 - 26-09-27
      * HostPrefix: a single-host Tools_ module needs its Xl/Wd/Ac/Pp code,
        a code must match the Host, Host: Any and Deprecated/ are exempt.
  v1.8 - 26-09-27
      * NameLimit: names over 24 characters are a gap, 24 is allowed;
        rename-staged renames and the backup records the old name as an
        alias with the untouched fingerprint; a long new name is refused.
  v1.7 - 26-09-27
      * RenamedProcs: manifest "renamed" - a renamed procedure is not a
        loss and its calls are rewritten; a moved one is rewritten where
        qualified and flagged; without the mapping it is still a loss.
  v1.6 - 26-09-27
      * Provenance: recorded fingerprints order copies versions cannot;
        fingerprints ignore comments; a backup records what it took.
      * PrivateOnlyInFile: a Private helper only the file has goes with its
        module, unless a string names it; a Public one is still a loss.
  v1.5 - 26-09-27
      * HeldDependency: a replacement that needs a newer copy of a kept
        module is held back, nothing is added beside the kept copy, and the
        report ends with a decision table.
  v1.4 - 26-09-27
      * Platforms: required banner field, and the Mac-claim check. The
        sample module carries a Platforms line.
  v1.3 - 26-09-27
      * Supersession: deprecated modules update to their successor, with
        procedure calls rewritten; a deprecated module backs up into
        Modules/Deprecated/.
  v1.2 - 26-09-26
      * TypeMembers: Type block member names are not counted as uses.
      * OptionalDependency: "- Optional:" modules are neither required nor
        reported as unused.
  v1.1 - 26-09-25
      * LintAs: apply-backup lints under the real file name, with a
        form's .frx beside it.
  v1.0 - 26-09-24
      * Original version: read_raw/write_text round trip, apply-backup
        into Modules\\ and _conflicts\\ with 0x81 bytes, and an update
        plan's reference edit on a UTF-8 codelines line with Arabic text.
"""
import argparse
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import vbu  # noqa: E402
import vba_lint  # noqa: E402

# Shift-JIS for a Japanese comment; 0x81 appears as a lead byte three times,
# 0x8D once, and 0x93 (defined in cp1252) once.
SJIS = b"\x83\x81\x83b\x83Z\x81[\x83W\x82\xf0\x8e\xf3\x90M\x81B\x8d\x80\x93\xfa"
UNDEFINED = {0x81, 0x8D, 0x8F, 0x90, 0x9D}


def module_bytes(name, extra_comment=SJIS, proc="Greet"):
    """A fully documented module, LF line endings, with the raw bytes in a comment."""
    lines = [
        b'Attribute VB_Name = "' + name.encode() + b'"',
        b"Option Explicit",
        b"",
        b"'=======================================================",
        b"' Module: " + name.encode(),
        b"' Library: VBA-Utilities",
        b"' Purpose: Test module",
        b"' Author: " + vbu.AUTHOR.encode(),
        b"' Version: 1.0",
        b"' Platforms: Windows, Mac (untested)",
        b"'",
        b"' Description:",
        b"'   " + extra_comment,
        b"'",
        b"' Dependencies:",
        b"'   - Host: Any",
        b"'",
        b"' Change Log:",
        b"'   v1.0 - Original version (26-09-24)",
        b"'=======================================================",
        b"",
        b"'-------------------------------------------------------",
        b"' Sub: " + proc.encode(),
        b"' Purpose: Says hello",
        b"' Usage: " + proc.encode(),
        b"'-------------------------------------------------------",
        b"Public Sub " + proc.encode() + b"()",
        b"    Debug.Print \"hi\"   ' " + extra_comment,
        b"End Sub",
        b"",
    ]
    return b"\n".join(lines)


def crlf(b):
    return b.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")


class RoundTrip(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.d)

    def test_every_byte_survives(self):
        src = os.path.join(self.d, "a.bas")
        dst = os.path.join(self.d, "b.bas")
        raw = bytes(b for b in range(256) if b not in (10, 13)) + b"\nx\r\ny\rz\n"
        with io.open(src, "wb") as f:
            f.write(b"\xef\xbb\xbf" + raw)
        vbu.write_text(dst, vbu.read_raw(src))
        with io.open(dst, "rb") as f:
            out = f.read()
        self.assertEqual(out, raw.replace(b"\r\n", b"\n").replace(b"\r", b"\n")
                         .replace(b"\n", b"\r\n"))
        for b in UNDEFINED:
            self.assertIn(bytes([b]), out)

    def test_analysis_text_cannot_be_written(self):
        src = os.path.join(self.d, "a.bas")
        with io.open(src, "wb") as f:
            f.write(module_bytes("Tools_Jp"))
        with self.assertRaises(UnicodeEncodeError):
            vbu.write_text(os.path.join(self.d, "b.bas"), vbu.read_text(src))

    def test_undefined_bytes_counted_and_warned(self):
        src = os.path.join(self.d, "Tools_Jp.bas")
        with io.open(src, "wb") as f:
            f.write(module_bytes("Tools_Jp"))
        c = vbu.Component(src)
        want = sum(1 for b in module_bytes("Tools_Jp") if b in UNDEFINED)
        self.assertEqual(c.undefined_bytes, want)
        self.assertGreater(want, 0)
        self.assertIn("Tools_Jp has %d byte(s)" % want, vbu.undefined_bytes_warning(c))
        with io.open(src, "wb") as f:
            f.write(module_bytes("Tools_Jp", extra_comment=b"plain"))
        self.assertIsNone(vbu.undefined_bytes_warning(vbu.Component(src)))


class TypeMembers(unittest.TestCase):
    """A Type block's member names are declarations, not uses."""

    def test_udt_member_is_not_a_use(self):
        d = tempfile.mkdtemp()
        try:
            src = os.path.join(d, "Tools_Fs.bas")
            with io.open(src, "wb") as f:
                f.write(crlf(b"Attribute VB_Name = \"Tools_Fs\"\n"
                             b"Option Explicit\n"
                             b"Public Type FolderItem\n"
                             b"    Created As Date\n"
                             b"    Names(0 To 3) As String\n"
                             b"    Owner As OwnerInfo\n"
                             b"End Type\n"
                             b"Public Sub Touch(ByRef x As FolderItem)\n"
                             b"    x.Created = Now\n"
                             b"End Sub\n"))
            toks = vbu.Component(src).used_tokens()
            self.assertNotIn("created", toks)
            self.assertNotIn("names", toks)
            self.assertIn("ownerinfo", toks)      # the member's type still counts
        finally:
            shutil.rmtree(d)


class OneLineBlocks(unittest.TestCase):
    """A procedure or Enum written on one line ends on that line (vbu 1.35).
    Until then "Private Sub EntryPoint(): End Sub" stayed open and swallowed
    every procedure down to the next "End ..." line (LibTimers lost
    DummyASM and GetTimerProc), and a one-line Enum made the members of a
    later Private Enum public."""

    FIXTURE = (b'Attribute VB_Name = "Tools_One"\n'
               b"Option Explicit\n"
               b"#If VBA7 = 0 Then\n"
               b"    Public Enum LongPtr: [_]: End Enum\n"
               b"#End If\n"
               b"Private Enum Feat\n"
               b"    FA = 1\n"
               b"End Enum\n"
               b"Public Enum Hue: Red: Blue: End Enum\n"
               b"Private Sub EntryPoint(): End Sub\n"
               b"Private Sub DummyASM(): End Sub 'Custom assembly bytes\n"
               b"Public Function GetTimerProc() As Long\n"
               b"    Debug.Print \"a: End Sub\"\n"
               b"    GetTimerProc = 1\n"
               b"End Function\n"
               b"Private Sub Named(): MsgBox Prompt:=\"x\": End Sub\n"
               b"Public Property Get Label() As String: Label = \"a\": End Property\n"
               b"Public Sub Last()\n"
               b"    EntryPoint\n"
               b"End Sub\n")
    # vbu 1.34's fingerprint of FIXTURE: verdicts recorded before 1.35 are
    # keyed on fingerprints read that way, so it must not change
    FINGERPRINT_134 = "5c0d0b5860f9b7d9bbd7805fce484fdf00773a92"

    def setUp(self):
        self.d = tempfile.mkdtemp()
        self.path = os.path.join(self.d, "Tools_One.bas")
        with io.open(self.path, "wb") as f:
            f.write(crlf(self.FIXTURE))
        self.c = vbu.Component(self.path)

    def tearDown(self):
        shutil.rmtree(self.d)

    def test_each_one_liner_is_its_own_procedure(self):
        self.assertEqual(self.c.proc_order,
                         ["sub entrypoint", "sub dummyasm", "function gettimerproc",
                          "sub named", "property get label", "sub last"])
        self.assertEqual(self.c.procs["sub entrypoint"].code,
                         ["private sub entrypoint(): end sub"])

    def test_header_is_the_first_statement(self):
        p = self.c.procs["property get label"]
        self.assertEqual(p.header, "Public Property Get Label() As String")
        self.assertEqual(vbu.proc_signature(p)["returns"], "string")

    def test_string_holding_end_sub_closes_nothing(self):
        self.assertEqual(len(self.c.procs["function gettimerproc"].code), 4)

    def test_public_symbols(self):
        syms = self.c.public_symbols()
        self.assertIn("gettimerproc", syms)
        self.assertIn("label", syms)
        self.assertIn("hue", syms)
        self.assertIn("red", syms)
        self.assertIn("blue", syms)
        self.assertNotIn("fa", syms)          # a Private Enum's member
        self.assertNotIn("dummyasm", syms)    # Private

    def test_fingerprint_unchanged(self):
        self.assertEqual(vbu.fingerprint(self.c), self.FINGERPRINT_134)

    def test_dependency_on_a_one_liner_module_is_seen(self):
        user = os.path.join(self.d, "Tools_User.bas")
        with io.open(user, "wb") as f:
            f.write(crlf(b'Attribute VB_Name = "Tools_User"\n'
                         b"Option Explicit\n"
                         b"'=======================================================\n"
                         b"' Dependencies:\n"
                         b"'   - Tools_One: GetTimerProc\n"
                         b"'   - Host: Any\n"
                         b"'=======================================================\n"
                         b"Public Sub Go()\n"
                         b"    Debug.Print GetTimerProc()\n"
                         b"End Sub\n"))
        u = vbu.Component(user)
        warns = vbu.dependency_warnings(u, {"Tools_One": self.c, "Tools_User": u})
        self.assertEqual(warns, [])


class NamesLeftOut(unittest.TestCase):
    """A module's entry names everything the code uses from it (vbu 1.49)."""

    LIB = (b'Attribute VB_Name = "LibMod"\nOption Explicit\n'
           b"Public Const LIB_OK As Long = 1\n"
           b"Public Enum LibLevel\n    llOne\nEnd Enum\n"
           b"Public Enum LibShort: lsOne: End Enum\n"
           b"Public Function Fetch() As Long\nEnd Function\n"
           b"Public Function Status() As Long\nEnd Function\n")

    def warns(self, entry, body, lib_name="LibMod.bas", lib=LIB, decl=b""):
        d = tempfile.mkdtemp()
        try:
            def write(name, text):
                with io.open(os.path.join(d, name), "wb") as f:
                    f.write(crlf(text))
                return vbu.Component(os.path.join(d, name))
            other = write(lib_name, lib)
            user = write("User.bas", b'Attribute VB_Name = "User"\n'
                         b"Option Explicit\n"
                         b"'=======================================================\n"
                         b"' Dependencies:\n" + entry +
                         b"'   - Host: Any\n"
                         b"'=======================================================\n"
                         + decl + b"Public Sub Go()\n    " + body + b"\nEnd Sub\n")
            return vbu.dependency_warnings(user, {other.name: other, "User": user})
        finally:
            shutil.rmtree(d)

    def test_left_out_name_is_reported(self):
        self.assertEqual(
            self.warns(b"'   - LibMod: Fetch\n", b"Debug.Print Fetch + Status"),
            ["the LibMod entry leaves out status, which the code uses"])

    def test_name_on_a_continuation_line_or_in_a_note_is_listed(self):
        body = b"Debug.Print Fetch + Status"
        self.assertEqual(self.warns(b"'   - LibMod: Fetch,\n'     Status\n", body), [])
        self.assertEqual(self.warns(b"'   - LibMod: Fetch (then Status)\n", body), [])

    def test_another_entrys_continuation_does_not_count(self):
        self.assertEqual(
            self.warns(b"'   - LibMod: Fetch\n'   - Reference: Some Library\n"
                       b"'     Status\n", b"Debug.Print Fetch + Status"),
            ["the LibMod entry leaves out status, which the code uses"])

    def test_wildcard_covers_what_it_matches_only(self):
        body = b"Debug.Print Fetch + LIB_OK"
        self.assertEqual(self.warns(b"'   - LibMod: Fetch, LIB_*\n", body), [])
        self.assertEqual(self.warns(b"'   - LibMod: Fetch, OTHER_*\n", body),
                         ["the LibMod entry leaves out lib_ok, which the code uses"])

    def test_enum_name_covers_its_members_only(self):
        self.assertEqual(
            self.warns(b"'   - LibMod: LibLevel, LibShort\n",
                       b"Debug.Print llOne + lsOne + LIB_OK"),
            ["the LibMod entry leaves out lib_ok, which the code uses"])

    def test_qualified_call_counts_by_its_member(self):
        self.assertEqual(self.warns(b"'   - LibMod: Fetch\n", b"Debug.Print LibMod.Fetch"), [])
        self.assertEqual(
            self.warns(b"'   - LibMod: Fetch\n", b"Debug.Print LibMod.Fetch + LibMod.Status"),
            ["the LibMod entry leaves out status, which the code uses"])

    def test_own_enum_member_is_not_another_modules(self):
        for scope in (b"Public", b"Private"):
            for enum in (b" Enum Mine\n    llOne\nEnd Enum\n", b" Enum Mine: llOne: End Enum\n"):
                self.assertEqual(self.warns(
                    b"'   - LibMod: Fetch\n",
                    b"Debug.Print Fetch + llOne", decl=scope + enum), [])

    SUPPLIES = b"'   - Project supplies: Fetch and\n'     Status, from LibMod or a Thing\n"

    def test_project_supplies_names_are_no_use_of_a_module(self):
        self.assertEqual(self.warns(self.SUPPLIES, b"Debug.Print Fetch + Status"), [])

    def test_project_supplies_covers_only_the_names_it_lists(self):
        self.assertEqual(
            self.warns(self.SUPPLIES, b"Debug.Print Fetch + LIB_OK"),
            ["uses LibMod (lib_ok) but Dependencies does not list it"])

    def test_project_supplies_does_not_cover_a_call_that_names_the_module(self):
        self.assertEqual(
            self.warns(self.SUPPLIES, b"Debug.Print LibMod.Fetch"),
            ["uses LibMod (libmod) but Dependencies does not list it"])

    def test_project_supplies_does_not_cover_a_class(self):
        thing = (b'VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\n'
                 b'Attribute VB_Name = "Thing"\nOption Explicit\n'
                 b"Public Sub Go()\nEnd Sub\n")
        for body in (b"Dim t As Thing", b"Dim t As New Thing: t.Go"):
            self.assertEqual(self.warns(self.SUPPLIES, body, "Thing.cls", thing),
                             ["uses Thing (thing) but Dependencies does not list it"])

    def test_ribbon_refresh_header_passes(self):
        repo = vbu.repo_components()
        two = {n: repo[n] for n in ("Tools_RibbonRefresh", "Tools_RibbonXml", "Tools_Log")}
        self.assertEqual(vbu.dependency_warnings(two["Tools_RibbonRefresh"], two), [])

    def test_class_entry_is_not_read(self):
        thing = (b'VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\n'
                 b'Attribute VB_Name = "Thing"\nOption Explicit\n'
                 b"Public Enum ThingKind\n    tkOne\nEnd Enum\n"
                 b"Public Sub Go()\nEnd Sub\n")
        self.assertEqual(self.warns(b"'   - Thing: (class)\n",
                                    b"Dim t As Thing: Debug.Print tkOne",
                                    "Thing.cls", thing), [])

    def test_repo_modules_leave_no_name_out(self):
        repo = vbu.repo_components()
        self.assertGreater(len(repo), 50)
        left = ["%s: %s" % (n, w) for n, c in sorted(repo.items())
                for w in vbu.dependency_warnings(c, repo) if "leaves out" in w]
        self.assertEqual(left, [], "add the names to the module's Dependencies "
                         "entry, with a version bump and a Change Log line")


class OptionalDependency(unittest.TestCase):
    """"- Optional: Tools_Log (...)" is used when present, never required."""

    def test_optional_module_not_reported(self):
        d = tempfile.mkdtemp()
        try:
            def write(name, body):
                with io.open(os.path.join(d, name + ".bas"), "wb") as f:
                    f.write(crlf(body))
                return vbu.Component(os.path.join(d, name + ".bas"))
            log = write("Tools_Log", b"Attribute VB_Name = \"Tools_Log\"\n"
                        b"Public Sub WriteLog(ByVal L As Long, ByVal M As String)\nEnd Sub\n")
            user = write("Tools_User", b"Attribute VB_Name = \"Tools_User\"\n"
                         b"Option Explicit\n"
                         b"'=======================================================\n"
                         b"' Module: Tools_User\n"
                         b"' Dependencies:\n"
                         b"'   - Optional: Tools_Log (WriteLog, through Application.Run)\n"
                         b"'   - Host: Any\n"
                         b"'=======================================================\n"
                         b"Private Sub LogIt(ByVal L As Long)\n"
                         b"    Application.Run \"WriteLog\", L, \"Tools_User\"\n"
                         b"End Sub\n")
            deps = user.declared_deps()
            self.assertEqual(deps["optional"], ["Tools_Log"])
            self.assertNotIn("tools_log", deps["modules"])
            warns = vbu.dependency_warnings(user, {"tools_log": log, "tools_user": user})
            self.assertFalse([w for w in warns if "Tools_Log" in w or "tools_log" in w], warns)
        finally:
            shutil.rmtree(d)

    def test_indirect_module_not_reported_unless_called(self):
        d = tempfile.mkdtemp()
        try:
            def write(name, body):
                with io.open(os.path.join(d, name + ".bas"), "wb") as f:
                    f.write(crlf(body))
                return vbu.Component(os.path.join(d, name + ".bas"))
            api = write("Tools_Api", b"Attribute VB_Name = \"Tools_Api\"\n"
                        b"Public Const API_X As Long = 1\n")
            form = write("frmHost", b"Attribute VB_Name = \"frmHost\"\n"
                         b"Public Sub ShowIt()\n    Debug.Print API_X\nEnd Sub\n")

            def user(call):
                return write("Tools_User", b"Attribute VB_Name = \"Tools_User\"\n"
                             b"Option Explicit\n"
                             b"'=======================================================\n"
                             b"' Module: Tools_User\n"
                             b"' Dependencies:\n"
                             b"'   - frmHost: ShowIt\n"
                             b"'   - Indirectly: Tools_Api (through frmHost)\n"
                             b"'   - Host: Any\n"
                             b"'=======================================================\n"
                             b"Public Sub Go()\n    ShowIt\n" + call + b"End Sub\n")
            u = user(b"")
            deps = u.declared_deps()
            self.assertEqual(deps["indirect"], ["Tools_Api"])
            self.assertNotIn("tools_api", deps["modules"])
            universe = {"tools_api": api, "frmhost": form, "tools_user": u}
            self.assertEqual(vbu.dependency_warnings(u, universe), [])
            u = user(b"    Debug.Print API_X\n")
            universe["tools_user"] = u
            warns = vbu.dependency_warnings(u, universe)
            self.assertEqual(len(warns), 1, warns)
            self.assertIn("Indirectly, but the code calls it directly", warns[0])
        finally:
            shutil.rmtree(d)


class ByNameDependency(unittest.TestCase):
    """vbu 1.46: a procedure run by name counts as a use of its module."""

    HOOKS = (b'Attribute VB_Name = "Hooks"\n'
             b"Public Sub Done(ByVal R As String)\nEnd Sub\n"
             b"Private Sub Quiet()\nEnd Sub\n")
    BOX = (b"VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\n"
           b'Attribute VB_Name = "Box"\n'
           b"Private mOnClose As String\n"
           b"Public Function Display(ByVal Msg As String, _\n"
           b"        Optional ByVal OnClose As String = vbNullString) As String\n"
           b"    mOnClose = OnClose\n"
           b"End Function\n"
           b"Private Sub Finish()\n"
           b"    Dim Macro As String\n"
           b"    Macro = mOnClose\n"
           b'    Application.Run Macro, "Ok"\n'
           b"End Sub\n")

    def setUp(self):
        self.d = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.d)

    def write(self, name, body):
        p = os.path.join(self.d, name)
        with io.open(p, "wb") as f:
            f.write(crlf(body))
        return vbu.Component(p)

    def warns(self, deps, body):
        user = self.write("Tools_User.bas",
                          b'Attribute VB_Name = "Tools_User"\nOption Explicit\n'
                          b"'=======================================================\n"
                          b"' Module: Tools_User\n' Dependencies:\n" +
                          b"".join(b"'   " + d.encode() + b"\n" for d in deps) +
                          b"'=======================================================\n"
                          b"Public Sub Go()\n" + body + b"\nEnd Sub\n")
        universe = {"Hooks": self.write("Hooks.bas", self.HOOKS),
                    "Box": self.write("Box.cls", self.BOX), "Tools_User": user}
        return vbu.dependency_warnings(user, universe)

    def test_literal_listed_passes(self):
        self.assertEqual(self.warns(["- Hooks: Done", "- Host: Any"],
                                    b'    Application.Run "Hooks.Done", "x"'), [])

    def test_literal_unlisted_warns(self):
        w = self.warns(["- Host: Any"], b'    Application.Run "Hooks.Done", "x"')
        self.assertEqual(w, ["uses Hooks (done) but Dependencies does not list it"])

    def test_optional_is_accepted(self):
        self.assertEqual(self.warns(["- Optional: Hooks (the callback)", "- Host: Any"],
                                    b'    Application.Run "Hooks.Done", "x"'), [])

    def test_private_procedure_by_bare_name(self):
        self.assertEqual(self.warns(["- Hooks: Quiet", "- Host: Any"],
                                    b'    Application.Run "Quiet"'), [])

    def test_misspelt_name_warns(self):
        w = self.warns(["- Hooks: Done", "- Host: Any"],
                       b'    Application.Run "Hooks.Done", "x"\n'
                       b'    Application.Run "Hooks.Dnoe", "x"')
        self.assertEqual(len(w), 1, w)
        self.assertIn('runs "Hooks.Dnoe" by name (Run), and no standard module here', w[0])

    def test_through_a_parameter(self):
        body = b'    Box.Display "Hi", OnClose:="Hooks.Done"'
        self.assertEqual(self.warns(["- Box: Display", "- Hooks: Done", "- Host: Any"], body), [])
        w = self.warns(["- Box: Display", "- Host: Any"], body)
        self.assertEqual(w, ["uses Hooks (done) but Dependencies does not list it"])

    def test_const_and_concatenation(self):
        w = self.warns(["- Host: Any"],
                       b'    Const MODULE_NAME As String = "Hooks"\n'
                       b'    Application.OnTime Now, MODULE_NAME & ".Done"')
        self.assertEqual(w, ["uses Hooks (done) but Dependencies does not list it"])

    def test_project_supplies_hook_passes(self):
        self.assertEqual(self.warns(
            ["- Host: Any", "- Project supplies: Done(ByVal R As String), the close hook"],
            b'    Application.Run "Done", "x"'), [])

    def test_other_project_named_as_optional(self):
        body = b'    Wd.Run "Elsewhere.Thing"'
        self.assertEqual(self.warns(["- Optional: Elsewhere (in the Word add-in)",
                                     "- Host: Any"], body), [])
        w = self.warns(["- Host: Any"], body)
        self.assertEqual(len(w), 1, w)
        self.assertIn('runs "Elsewhere.Thing" by name', w[0])

    def test_module_here_does_not_excuse_a_typo(self):
        w = self.warns(["- Optional: Hooks (the callback)", "- Host: Any"],
                       b'    Application.Run "Hooks.Dnoe"')
        self.assertEqual(len(w), 1, w)
        self.assertIn('runs "Hooks.Dnoe" by name', w[0])

    def test_shell_run_prose_and_built_names_are_not_calls(self):
        self.assertEqual(self.warns(
            ["- Host: Any"],
            b'    WshShell.Run "notepad.exe"\n'
            b'    Debug.Print "Run Hooks.Done now"\n'
            b'    Dim Id As String\n'
            b'    Application.Run Id & "OnAction"'), [])


#: Each form of naming a macro, as statements in Go: (name, code). Every one
#: runs or names Hooks' Done (vbu 1.47).
BY_NAME_FORMS = (
    ("x_run", b'    Application.Run "Hooks.Done", "x"'),
    ("bare_run", b'    Run "Hooks.Done", "x"'),
    ("bare_run_function", b'    Dim v As Variant\n    v = Run("Hooks.Done", "x")'),
    ("on_time", b'    Application.OnTime Now, "Hooks.Done"'),
    ("on_key", b'    Application.OnKey "^q", "Hooks.Done"'),
    ("on_undo", b'    Application.OnUndo "Undo it", "Hooks.Done"'),
    ("on_repeat", b'    Application.OnRepeat "Again", "Hooks.Done"'),
    ("macro_options", b'    Application.MacroOptions Macro:="Hooks.Done", Description:="x"'),
    ("key_bindings_positional", b'    KeyBindings.Add wdKeyCategoryMacro, "Hooks.Done", 1'),
    ("key_bindings_named", b'    KeyBindings.Add KeyCode:=1, KeyCategory:=wdKeyCategoryMacro, '
                           b'Command:="Hooks.Done"'),
    ("evaluate", b'    Dim v As Variant\n    v = Application.Evaluate("Done()")'),
    ("eval_access", b'    Dim v As Variant\n    v = Eval("Done()")'),
    ("evaluate_brackets", b"    Dim v As Variant\n    v = [Done()]"),
    ("execute_excel4", b'    ExecuteExcel4Macro "RUN(""Done"")"'),
    ("on_action", b'    Btn.OnAction = "Hooks.Done"'),
    ("excel_old_on_property", b'    ActiveSheet.OnSheetActivate = "Done"'),
    ("access_event_property", b'    Me.OnClick = "=Done()"'),
    ("macrobutton_text", b'    Selection.TypeText "{ MACROBUTTON Done Click here }"'),
    ("fields_add_macrobutton", b"    ActiveDocument.Fields.Add Selection.Range, "
                               b'wdFieldMacroButton, "Done Click here"'),
    ("const_through_evaluate", b'    Const F As String = "Done()"\n'
                               b"    Dim v As Variant\n    v = Evaluate(F)"),
)


class ByNameForms(unittest.TestCase):
    """vbu 1.47: every way Office code names a macro is read."""

    # ByNameDependency's fixtures, without running its tests a second time
    HOOKS, BOX = ByNameDependency.HOOKS, ByNameDependency.BOX
    setUp, tearDown = ByNameDependency.setUp, ByNameDependency.tearDown
    write, warns = ByNameDependency.write, ByNameDependency.warns

    def test_each_form_is_a_use(self):
        for name, body in BY_NAME_FORMS:
            with self.subTest(form=name):
                self.assertEqual(self.warns(["- Host: Any"], body),
                                 ["uses Hooks (done) but Dependencies does not list it"])
                self.assertEqual(self.warns(["- Hooks: Done", "- Host: Any"], body), [])

    def test_worksheet_function_is_not_warned(self):
        self.assertEqual(self.warns(["- Host: Any"],
                                    b'    Dim v As Variant\n    v = Evaluate("SUM(A1:A3)")\n'
                                    b'    v = [Max(1, 2)]\n    v = Eval("Missing()")'), [])

    def test_excel4_run_of_a_missing_macro_is_warned(self):
        w = self.warns(["- Host: Any"], b'    ExecuteExcel4Macro "RUN(""Missing"")"')
        self.assertEqual(len(w), 1, w)
        self.assertIn('runs "Missing" by name (ExecuteExcel4Macro)', w[0])

    def test_access_macro_object_and_event_procedure_are_not_uses(self):
        self.assertEqual(self.warns(["- Host: Access"],
                                    b'    Me.OnClick = "Done"\n'
                                    b'    Me.OnOpen = "[Event Procedure]"'), [])

    def test_module_with_its_own_run_is_not_read_for_bare_run(self):
        self.assertEqual(self.warns(["- Host: Any"],
                                    b"    Dim Run As Long\n    Run = 1\n"
                                    b'    Debug.Print String$(Run, "y")'), [])


class CallByNameMembers(unittest.TestCase):
    """vbu 1.47: CallByName on an instance of a class asks for a Public member."""

    WIDGET = (b"VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\n"
              b'Attribute VB_Name = "Widget"\nOption Explicit\n'
              b"'=======================================================\n"
              b"' Class: Widget\n' Dependencies:\n'   - Host: Any\n"
              b"'=======================================================\n"
              b"Public Size As Long\n"
              b"Public Sub Go()\nEnd Sub\n"
              b"Sub Plain()\nEnd Sub\n"
              b"Private Sub Hidden()\nEnd Sub\n"
              b"Friend Sub Pal()\nEnd Sub\n"
              b"Public Property Get Label() As String\nEnd Property\n"
              b'Public Sub Self()\n    CallByName Me, "Nope", VbMethod\nEnd Sub\n')
    SHAPE = (b"VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\n"
             b'Attribute VB_Name = "Shape"\nImplements Widget\n'
             b"Public Sub Draw()\nEnd Sub\n")

    setUp, tearDown = ByNameDependency.setUp, ByNameDependency.tearDown
    write = ByNameDependency.write

    def warns(self, body, who="Tools_User"):
        user = self.write("Tools_User.bas",
                          b'Attribute VB_Name = "Tools_User"\nOption Explicit\n'
                          b"'=======================================================\n"
                          b"' Module: Tools_User\n' Dependencies:\n"
                          b"'   - Widget: Go\n'   - Shape: Draw\n'   - Host: Any\n"
                          b"'=======================================================\n"
                          b"Public Sub Go()\n" + body + b"\nEnd Sub\n")
        universe = {"Widget": self.write("Widget.cls", self.WIDGET),
                    "Shape": self.write("Shape.cls", self.SHAPE), "Tools_User": user}
        return [w for w in vbu.dependency_warnings(universe[who], universe)
                if "CallByName" in w]

    def test_public_members_pass(self):
        self.assertEqual(self.warns(
            b"    Dim w As Widget\n    Set w = New Widget\n"
            b'    CallByName w, "Go", VbMethod\n    CallByName w, "Plain", VbMethod\n'
            b'    Debug.Print CallByName(w, "Size", VbGet)\n'
            b'    Debug.Print CallByName(w, "Label", VbGet)'), [])

    def test_private_friend_and_missing_warn(self):
        for member in (b"Hidden", b"Pal", b"Gone"):
            with self.subTest(member=member):
                w = self.warns(b"    Dim w As New Widget\n"
                               b'    CallByName w, "' + member + b'", VbMethod')
                self.assertEqual(len(w), 1, w)
                self.assertIn('CallByName asks Widget for "%s"' % member.decode(), w[0])

    def test_const_name_and_named_arguments(self):
        w = self.warns(b'    Const M As String = "Gone"\n    Dim w As Widget\n'
                       b"    CallByName Object:=w, ProcName:=M, CallType:=VbMethod")
        self.assertEqual(len(w), 1, w)
        self.assertIn('CallByName asks Widget for "Gone"', w[0])

    def test_me_in_a_class(self):
        w = self.warns(b"    Dim w As Widget", who="Widget")
        self.assertEqual(len(w), 1, w)
        self.assertIn('CallByName asks Widget for "Nope"', w[0])

    def test_unknown_objects_are_not_checked(self):
        self.assertEqual(self.warns(
            b"    Dim o As Object\n    Dim s As Shape\n"
            b'    CallByName o, "Gone", VbMethod\n    CallByName s, "Gone", VbMethod\n'
            b'    CallByName Application, "Gone", VbGet'), [])


def form_bytes(name, code):
    """A minimal exported UserForm with a Dependencies section and code."""
    return (b"VERSION 5.00\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} " + name + b" \n"
            b'   Caption = "x"\nEnd\nAttribute VB_Name = "' + name + b'"\n'
            b"Attribute VB_PredeclaredId = True\nOption Explicit\n"
            b"'=======================================================\n"
            b"' Form: " + name + b"\n' Dependencies:\n'   - Host: Any\n"
            b"'=======================================================\n" + code)


class CallByNameForms(unittest.TestCase):
    """vbu 1.47: CallByName on a form - its Public members, its controls (from
    the layout twin) and the built-in UserForm members."""

    setUp, tearDown = ByNameDependency.setUp, ByNameDependency.tearDown
    write = ByNameDependency.write

    def warns(self, body, who="Tools_User"):
        dialog = self.write("Dialog.frm", form_bytes(
            b"Dialog", b"Public Sub Ask()\nEnd Sub\nPrivate Sub Quiet()\nEnd Sub\n"
                       b'Public Sub Self()\n    CallByName Me, "Nope", VbMethod\nEnd Sub\n'))
        with io.open(os.path.join(self.d, "Dialog.layout.txt"), "wb") as f:
            f.write(b"Dialog  [W 200] [H 100]  [client 190 x 80]  [Caption 'x']\r\n"
                    b"    txtAnswer                  TextBox          L 8        T 6"
                    b"        W 80       H 18       Tab 0    Vis True   ''\r\n")
        bare = self.write("Bare.frm", form_bytes(b"Bare", b"Public Sub Ask()\nEnd Sub\n"))
        user = self.write("Tools_User.bas",
                          b'Attribute VB_Name = "Tools_User"\nOption Explicit\n'
                          b"'=======================================================\n"
                          b"' Module: Tools_User\n' Dependencies:\n"
                          b"'   - Dialog: Ask\n'   - Bare: Ask\n'   - Host: Any\n"
                          b"'=======================================================\n"
                          b"Public Sub Go()\n" + body + b"\nEnd Sub\n")
        universe = {"Dialog": dialog, "Bare": bare, "Tools_User": user}
        return [w for w in vbu.dependency_warnings(universe[who], universe)
                if "CallByName" in w]

    def test_members_controls_and_built_ins_pass(self):
        self.assertEqual(self.warns(
            b'    CallByName Dialog, "Ask", VbMethod\n'
            b'    Debug.Print CallByName(Dialog, "txtAnswer", VbGet)\n'
            b'    Debug.Print CallByName(Dialog, "Caption", VbGet)\n'
            b"    Dim d As Dialog\n    Set d = New Dialog\n"
            b'    CallByName d, "Show", VbMethod\n'
            b'    CallByName d, "StartUpPosition", VbGet\n'
            b'    CallByName Bare, "Ask", VbMethod'), [])

    def test_private_typo_and_missing_warn(self):
        for member in (b"Quiet", b"txtAnswr", b"Captoin"):
            with self.subTest(member=member):
                w = self.warns(b'    CallByName Bare, "Ask", VbMethod\n'
                               b'    CallByName Dialog, "' + member + b'", VbGet')
                self.assertEqual(len(w), 1, w)
                self.assertIn('CallByName asks Dialog for "%s"' % member.decode(), w[0])

    def test_me_in_a_form(self):
        w = self.warns(b'    CallByName Bare, "Ask", VbMethod', who="Dialog")
        self.assertEqual(len(w), 1, w)
        self.assertIn('CallByName asks Dialog for "Nope"', w[0])

    def test_form_without_a_twin_is_not_checked(self):
        self.assertEqual(self.warns(b'    CallByName Dialog, "Ask", VbMethod\n'
                                    b'    CallByName Bare, "Anything", VbMethod'), [])


class Scratch(unittest.TestCase):
    """A scratch repo and staging folder, with git and lint stubbed."""

    def setUp(self):
        self.d = tempfile.mkdtemp()
        self.repo = os.path.join(self.d, "repo")
        self.staging = os.path.join(self.d, "staging")
        os.makedirs(os.path.join(self.repo, "Modules"))
        os.makedirs(os.path.join(self.staging, "export"))
        self.saved = {k: getattr(vbu, k) for k in
                      ("REPO", "MODULES", "MANIFEST", "CONFLICTS", "CHANGELOGS", "git", "run_lint")}
        vbu.REPO = self.repo
        vbu.MODULES = os.path.join(self.repo, "Modules")
        vbu.MANIFEST = os.path.join(self.repo, "manifest.json")
        vbu.CONFLICTS = os.path.join(self.repo, "_conflicts")
        vbu.CHANGELOGS = os.path.join(self.repo, "ChangeLogs")
        vbu.git = lambda *a: (0, "")
        vbu.run_lint = lambda paths: (True, "")

    def tearDown(self):
        for k, v in self.saved.items():
            setattr(vbu, k, v)
        shutil.rmtree(self.d)

    def stage(self, name, data, *more):
        """Stage one or more (name, data) modules as an export of one file."""
        pairs = [(name, data)] + list(zip(more[::2], more[1::2]))
        for n, d in pairs:
            with io.open(os.path.join(self.staging, "export", n + ".bas"), "wb") as f:
                f.write(d)
        meta = {"file": "C:\\x\\Book.xlsm", "host": "Excel",
                "components": [{"name": n, "type": 1, "file": n + ".bas"} for n, _ in pairs]}
        with io.open(os.path.join(self.staging, "components.json"), "w", encoding="utf-8") as f:
            json.dump(meta, f)

    def run_backup(self):
        args = type("A", (), {"staging": self.staging, "include": None, "no_push": True})()
        return vbu.cmd_apply_backup(args)


class ApplyBackup(Scratch):
    """cmd_apply_backup end to end."""

    def test_new_module_kept_byte_for_byte(self):
        data = module_bytes("Tools_Jp")
        self.stage("Tools_Jp", data)
        meta, comps = vbu.load_staging(self.staging)
        items = vbu.plan_backup(meta, comps, {}, {"modules": {}}, [])
        self.assertEqual(items[0]["action"], "new", items[0])
        self.assertIn("byte_warning", items[0])
        self.assertIn("bytes: ", vbu.report_backup(meta, items))

        self.run_backup()
        with io.open(os.path.join(self.repo, "Modules", "Tools_Jp.bas"), "rb") as f:
            out = f.read()
        # byte for byte, but for the Change Log pointer line (vbu 1.27)
        pointer = (vbu.LOG_POINTER % "Tools_Jp").encode() + b"\r\n"
        self.assertIn(pointer, out)
        self.assertEqual(out.replace(pointer, b""), crlf(data))
        self.assertEqual(out.count(b"\x81"), data.count(b"\x81"))
        self.assertNotIn(b"?", out.replace(b'"hi"', b""))

    def test_conflict_copy_kept_byte_for_byte(self):
        # Same name as a repo module, no code in common -> parked in _conflicts
        with io.open(os.path.join(self.repo, "Modules", "Tools_Jp.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_Jp", extra_comment=b"plain", proc="Other")))
        data = module_bytes("Tools_Jp")
        self.stage("Tools_Jp", data)
        self.run_backup()
        stamps = os.listdir(os.path.join(self.repo, "_conflicts"))
        self.assertEqual(len(stamps), 1)
        with io.open(os.path.join(self.repo, "_conflicts", stamps[0], "Tools_Jp.bas"), "rb") as f:
            self.assertEqual(f.read(), crlf(data))


class LintAs(unittest.TestCase):
    """apply-backup lints a copy under the module's real file name, with the
    form's .frx beside it - vba_lint picks its checks by both."""

    def setUp(self):
        self.d = tempfile.mkdtemp()
        self.seen = []
        self.saved = vbu.run_lint

        def spy(paths):
            p = paths[0]
            self.seen.append((os.path.basename(p),
                              os.path.exists(os.path.splitext(p)[0] + ".frx")))
            return True, ""
        vbu.run_lint = spy

    def tearDown(self):
        vbu.run_lint = self.saved
        shutil.rmtree(self.d)

    def test_form_linted_with_its_frx(self):
        frx = os.path.join(self.d, "frmX.frx")
        with io.open(frx, "wb") as f:
            f.write(b"\x00frx")
        vbu.lint_as("Attribute VB_Name = \"frmX\"\n", "frmX.frm", frx)
        self.assertEqual(self.seen, [("frmX.frm", True)])

    def test_module_linted_under_real_name(self):
        vbu.lint_as("Attribute VB_Name = \"C\"\n", "C.cls")
        self.assertEqual(self.seen, [("C.cls", False)])


class LintReservedNames(unittest.TestCase):
    """vba_lint 1.11: a declared name that is a VBA reserved word fails."""

    def names(self, text):
        found = vba_lint.reserved_names(text.split("\n"))
        return [(int(p.split()[1]), p.split()[3].rstrip(",")) for p in found]

    def test_procedures(self):
        self.assertEqual(self.names(
            "Private Sub Put(ByVal x As Long)\nEnd Sub\n"
            "Function open() As Long\nEnd Function\n"
            "Public Property Get Date() As Date\nEnd Property"),
            [(1, "Put"), (3, "open"), (5, "Date")])

    def test_variables_and_constants(self):
        self.assertEqual(self.names(
            "Private Write As Long\nPrivate Const Print As Long = 1\n"
            "Sub A()\nDim i As Long, String As String\nStatic Get As Long\n"
            "Const Event As Long = 1\nDim Type As Long\nEnd Sub"),
            [(1, "Write"), (2, "Print"), (4, "String"), (5, "Get"), (6, "Event"), (7, "Type")])

    def test_parameters(self):
        self.assertEqual(self.names(
            "Sub A(ByVal a() As Long, Optional ByVal Input As Long = 1)\nEnd Sub"),
            [(1, "Input")])

    def test_continued_line(self):
        self.assertEqual(self.names(
            "\nSub A(ByVal x As Long, _\n    ByVal Lock As Long)\nEnd Sub"), [(2, "Lock")])

    def test_accepted_words_and_longer_names(self):
        self.assertEqual(self.names(
            "Private Name As String\nSub Reset(ByVal Text As String, ByVal Left As Long)\n"
            "Dim Line As Long, PutIt As Long, Item As Object\nEnd Sub"), [])

    def test_uses_are_not_declarations(self):
        self.assertEqual(self.names(
            "Sub A()\nPut #1, , x\nOpen f For Input As #1\nx = Date\n"
            "' Dim Put As Long\ns = \"Dim Put As Long\"\nEnd Sub"), [])

    def test_blocks_and_declares_are_not_read(self):
        self.assertEqual(self.names(
            "Private Type T\n    Date As Date\nEnd Type\n"
            "Private Declare PtrSafe Sub Sleep Lib \"kernel32\" (ByVal ms As Long)\n"
            "Private Declare PtrSafe Function Put Lib \"x\" () As Long"), [])

    def test_check_fails_the_file(self):
        d = tempfile.mkdtemp()
        try:
            path = os.path.join(d, "M.bas")
            with io.open(path, "wb") as f:
                f.write(crlf(b'Attribute VB_Name = "M"\nOption Explicit\n'
                             b"Sub Put()\nEnd Sub\n"))
            _, problems, _ = vba_lint.check(path)
            self.assertEqual(len(problems), 1)
            self.assertIn("Put", problems[0])
        finally:
            shutil.rmtree(d)


class Lint32BitNames(unittest.TestCase):
    """vba_lint 1.13: a Declare of Get/SetWindowLongPtrA/W that 32-bit Office
    can reach fails; 32-bit user32 has no such functions."""

    DECL = ('Private Declare PtrSafe Function GetWL Lib "user32" Alias "%s" '
            '(ByVal h As LongPtr, ByVal n As Long) As LongPtr')

    def found(self, *lines):
        return [int(p.split()[1]) for p in vba_lint.missing_in_32bit(list(lines))]

    def test_each_of_the_four_names_fails(self):
        for name in ("GetWindowLongPtrA", "GetWindowLongPtrW", "SetWindowLongPtrA", "SetWindowLongPtrW"):
            self.assertEqual(self.found(self.DECL % name), [1], name)

    def test_names_32bit_has_pass(self):
        for name in ("GetWindowLongA", "SetWindowLongW", "GetWindowRect"):
            self.assertEqual(self.found(self.DECL % name), [], name)

    def test_name_without_alias_fails(self):
        self.assertEqual(self.found(
            'Public Declare PtrSafe Function GetWindowLongPtrW Lib "user32.dll" (ByVal h As LongPtr) As LongPtr'), [1])

    def test_continued_declare_fails_on_its_first_line(self):
        # UserFormStyler 1.20's shape
        self.assertEqual(self.found(
            "#If VBA7 Then", '    Private Declare PtrSafe Function GetWL Lib "user32" _',
            '        Alias "GetWindowLongPtrA" ( _', "        ByVal h As LongPtr) As LongPtr", "#End If"), [2])

    def test_win64_branch_passes_and_its_else_fails(self):
        d = self.DECL % "SetWindowLongPtrA"
        self.assertEqual(self.found("#If VBA7 Then", "#If Win64 Then ' 64-bit", d, "#Else", d, "#End If", d,
                                    "#End If"), [5, 7])

    def test_a_branch_inside_win64_passes_and_end_if_closes_it(self):
        d = self.DECL % "SetWindowLongPtrA"
        self.assertEqual(self.found("#If Win64 Then", "#If VBA7 Then", d, "#End If", d, "#End If", d), [7])

    def test_win64_conditions(self):
        d = self.DECL % "SetWindowLongPtrA"
        for cond, want in (("Win64 = True", []), ("VBA7 And Win64", []), ("(Win64) And VBA7", []),
                           ("Win64 Or VBA7", [2]), ("Not Win64", [2]), ("Mac", [2]), ("VBA7", [2])):
            self.assertEqual(self.found("#If %s Then" % cond, d, "#End If"), want, cond)

    def test_else_of_not_win64_passes(self):
        d = self.DECL % "SetWindowLongPtrA"
        for cond in ("Not Win64", "Win64 = False"):
            self.assertEqual(self.found("#If %s Then" % cond, "#Else", d, "#End If"), [], cond)
            self.assertEqual(self.found("#If %s Then" % cond, "#ElseIf VBA7 Then", d, "#End If"), [], cond)

    def test_elseif_win64_passes(self):
        self.assertEqual(self.found("#If Mac Then", "#ElseIf Win64 Then", self.DECL % "SetWindowLongPtrA",
                                    "#End If"), [])

    def test_x64_only_module_is_skipped(self):
        d = self.DECL % "SetWindowLongPtrA"
        self.assertEqual(self.found("' Platforms: Windows (x64 only; WebView2)", d), [])
        self.assertEqual(self.found("' Platforms: Windows", "' tested on x64 only", d), [3])

    def test_comment_and_other_library_pass(self):
        d = self.DECL % "SetWindowLongPtrA"
        self.assertEqual(self.found("' " + d, d.replace("user32", "other")), [])

    def test_check_fails_the_file(self):
        d = tempfile.mkdtemp()
        try:
            path = os.path.join(d, "M.bas")
            with io.open(path, "wb") as f:
                f.write(crlf(('Attribute VB_Name = "M"\nOption Explicit\n%s\n'
                              % (self.DECL % "GetWindowLongPtrA")).encode("ascii")))
            _, problems, _ = vba_lint.check(path)
            self.assertEqual(len(problems), 1)
            self.assertIn("GetWindowLongA", problems[0])
        finally:
            shutil.rmtree(d)


class LintLogging(unittest.TestCase):
    """vba_lint 1.4: DEBUG_MODE in code fails; the old "#If NO_TOOLS_LOG = 0"
    LogIt form warns, except under a Deprecated folder."""

    def setUp(self):
        self.d = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.d)

    def lint(self, body, folder=""):
        d = os.path.join(self.d, folder)
        if not os.path.isdir(d):
            os.makedirs(d)
        path = os.path.join(d, "M.bas")
        with io.open(path, "wb") as f:
            f.write(crlf(b'Attribute VB_Name = "M"\nOption Explicit\n\n'
                         b"Private Sub LogIt()\n" + body + b"\nEnd Sub\n"))
        _, problems, warnings = vba_lint.check(path)
        return problems, warnings

    def test_debug_mode_in_code_fails(self):
        problems, _ = self.lint(b"#If DEBUG_MODE Then\n    Debug.Print 1\n#End If")
        self.assertEqual(len(problems), 1)
        self.assertIn("DEBUG_MODE", problems[0])

    def test_debug_mode_in_comment_or_string_passes(self):
        problems, warnings = self.lint(b"    ' no DEBUG_MODE here\n"
                                       b"    Debug.Print \"DEBUG_MODE\" ' was DEBUG_MODE\n"
                                       b"    Rem DEBUG_MODE")
        self.assertEqual((problems, warnings), ([], []))

    def test_old_no_tools_log_form_warns(self):
        problems, warnings = self.lint(b"#If NO_TOOLS_LOG = 0 Then\n    WriteLog 1\n#End If")
        self.assertEqual(problems, [])
        self.assertEqual(len(warnings), 1)

    def test_new_form_is_clean(self):
        problems, warnings = self.lint(b"#If NO_TOOLS_LOG Then\n    Debug.Print 1\n"
                                       b"#Else\n    WriteLog 1\n#End If")
        self.assertEqual((problems, warnings), ([], []))

    def test_deprecated_folder_not_warned(self):
        _, warnings = self.lint(b"#If NO_TOOLS_LOG = 0 Then\n#End If", "Deprecated")
        self.assertEqual(warnings, [])

    def test_warnings_keep_exit_code_zero(self):
        path = os.path.join(self.d, "W.bas")
        with io.open(path, "wb") as f:
            f.write(crlf(b'Attribute VB_Name = "W"\nOption Explicit\n'
                         b"#If NO_TOOLS_LOG = 0 Then\n#End If\n"))
        saved = sys.stdout
        sys.stdout = io.StringIO()
        try:
            code = vba_lint.main(["vba_lint.py", path])
            out = sys.stdout.getvalue()
        finally:
            sys.stdout = saved
        self.assertEqual(code, 0)
        self.assertIn("warn  W.bas", out)


class LintLineBreaks(unittest.TestCase):
    """vba_lint 1.6: a bare CR fails with its line numbers, a bare LF is
    reported by line number, and a TAB inside a string literal warns."""

    def setUp(self):
        self.d = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.d)

    def lint(self, data):
        path = os.path.join(self.d, "M.bas")
        with io.open(path, "wb") as f:
            f.write(data)
        _, problems, warnings = vba_lint.check(path)
        return problems, warnings

    def module(self, *body):
        """CRLF module; the first body line is line 5."""
        return b"\r\n".join([b'Attribute VB_Name = "M"', b"Option Explicit", b"",
                             b"Public Sub P()"] + list(body) + [b"End Sub", b""])

    def test_clean_module_passes(self):
        self.assertEqual(self.lint(self.module(b'    Debug.Print "a"')), ([], []))

    def test_bare_cr_in_string_fails_with_line(self):
        problems, _ = self.lint(self.module(b'    Debug.Print "\rx"'))
        self.assertEqual(len(problems), 1)
        self.assertIn("bare CR", problems[0])
        self.assertIn("on line 5 ", problems[0])

    def test_bare_cr_between_statements_fails(self):
        # Compiles in Excel (Import takes the CR as a line break), still fails:
        # the file does not show the line break VBA will make of it
        problems, _ = self.lint(self.module(b"    Dim A As Long\r    A = 1"))
        self.assertEqual(len(problems), 1)
        self.assertIn("bare CR", problems[0])

    def test_bare_lf_reported_by_line(self):
        problems, _ = self.lint(self.module(b'    Debug.Print "a\nb"'))
        self.assertEqual(len(problems), 1)
        self.assertIn("bare LF ending line 5.", problems[0])

    def test_all_lf_file_lists_ten_lines_then_counts(self):
        problems, _ = self.lint(self.module(*[b"    Debug.Print 1"] * 20).replace(b"\r\n", b"\n"))
        self.assertEqual(len(problems), 1)
        self.assertIn("lines 1, 2, 3, 4, 5, 6, 7, 8, 9, 10 and 15 more (25 in all)", problems[0])

    def test_tab_in_string_warns(self):
        problems, warnings = self.lint(self.module(b'    Debug.Print "C:\temp"'))
        self.assertEqual(problems, [])
        self.assertEqual(len(warnings), 1)
        self.assertIn("line 5 has a TAB inside a string literal", warnings[0])
        self.assertIn("VBA turns the TAB into spaces", warnings[0])

    def test_tab_after_doubled_quote_still_in_string(self):
        _, warnings = self.lint(self.module(b'    Debug.Print "say ""a""\tb"'))
        self.assertEqual(len(warnings), 1)

    def test_tab_outside_strings_passes(self):
        problems, warnings = self.lint(self.module(
            b'\tDebug.Print "a"',               # indentation
            b'    Debug.Print "a"  \' "x\ty"',  # in a comment, even between quotes
            b'    Rem "x\ty"'))
        self.assertEqual((problems, warnings), ([], []))


class LintDateLiteral(unittest.TestCase):
    """vba_lint 1.8: a date literal's colons do not split the statement, so a
    typed Function with one as a default value is not reported untyped."""

    def setUp(self):
        self.d = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.d)

    def lint(self, *lines):
        path = os.path.join(self.d, "M.bas")
        with io.open(path, "wb") as f:
            f.write(b"\r\n".join([b'Attribute VB_Name = "M"', b"Option Explicit", b""]
                                 + list(lines) + [b""]))
        _, _, warnings = vba_lint.check(path)
        return warnings

    def test_typed_function_with_date_default_is_clean(self):
        self.assertEqual(self.lint(
            b"Function F(Optional ByVal D As Date = #12:00:00 AM#, _",
            b"    Optional ByVal E As Date = #1:30:00 PM#) As Boolean",
            b"End Function"), [])

    def test_untyped_function_with_date_default_still_warns(self):
        warnings = self.lint(b"Function F(Optional ByVal D As Date = #12:00:00 AM#)",
                             b"End Function")
        self.assertEqual(len(warnings), 1)
        self.assertIn("F's return", warnings[0])

    def test_type_character_is_not_a_date(self):
        # x# is a Double; the statements after the colon are still checked
        warnings = self.lint(b"Sub S()", b"    Dim x#: Dim y: x# = 1#", b"End Sub")
        self.assertEqual(len(warnings), 1)
        self.assertIn("declares y with no As", warnings[0])


class LintBusyWaits(unittest.TestCase):
    """vba_lint 1.10: a Do or While loop that calls DoEvents and never pauses
    keeps a CPU core busy while it waits - a warning on the line it opens."""

    def setUp(self):
        self.d = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.d)

    def lint(self, *body, folder=""):
        os.makedirs(os.path.join(self.d, folder), exist_ok=True)
        path = os.path.join(self.d, folder, "M.bas")
        with io.open(path, "wb") as f:
            f.write("\r\n".join(['Attribute VB_Name = "M"', "Option Explicit", "Sub S()"]
                                + list(body) + ["End Sub", ""]).encode("latin-1"))
        _, problems, warnings = vba_lint.check(path)
        self.assertEqual(problems, [])
        for x in warnings:
            self.assertIn("never pauses", x)
        return [int(x.split()[1]) for x in warnings]

    def test_do_loop_warns_on_the_line_it_opens(self):
        self.assertEqual(self.lint("Do While Busy", "    VBA.DoEvents", "Loop"), [4])

    def test_while_wend_warns(self):
        self.assertEqual(self.lint("While Busy", "    DoEvents", "Wend"), [4])

    def test_one_line_loop_warns(self):
        # CtrlEvent.LoadSVG's shape, which a line-by-line search missed 26-12-22
        self.assertEqual(self.lint("Do Until Ready: DoEvents: x = x + 1: Loop"), [4])

    def test_continued_condition_warns_on_its_first_line(self):
        self.assertEqual(self.lint("Do While Busy _", "    And Not Done", "    DoEvents", "Loop"), [4])

    def test_do_and_while_on_two_lines_are_one_loop(self):
        self.assertEqual(self.lint("Do _", "    While Busy", "    DoEvents", "Loop"), [4])

    def test_a_loop_left_open_by_an_if_branch_ends_with_its_procedure(self):
        # each #If branch opens a loop, one Loop closes both
        self.assertEqual(self.lint(
            "#If Mac Then", "    Do While a: DoEvents", "#Else", "    Do While b", "#End If",
            "    DoEvents", "Loop", "End Sub", "Sub T()", "Do While Busy", "    DoEvents",
            "#If Mac Then", "    Loop", "#Else", "    Loop", "#End If"), [7, 13])

    def test_every_pause_clears_it(self):
        for pause in ("Sleep 1", "web_Sleep web_WaitPauseMs", "PauseWait", "Pause 1",
                      "Application.Wait Now + 1", "r = WaitForSingleObject(h, 100)",
                      "r = MsgWaitForMultipleObjects(1, h, 0, 50, 255)"):
            self.assertEqual(self.lint("Do While Busy", "    DoEvents", "    " + pause, "Loop"), [], pause)

    def test_winhttp_wait_is_not_a_pause(self):
        self.assertEqual(self.lint("Do While Not Http.WaitForResponse(0.025)", "    DoEvents", "Loop"), [4])

    def test_pause_in_an_inner_loop_counts(self):
        self.assertEqual(self.lint("Do While Busy", "    DoEvents", "    Do While Inner",
                                   "        Sleep 1", "    Loop", "Loop"), [])

    def test_only_the_loop_holding_the_doevents_is_reported(self):
        self.assertEqual(self.lint("Do While Busy", "    Do While Inner", "        DoEvents",
                                   "    Loop", "Loop"), [5])

    def test_pause_in_a_comment_or_string_does_not_count(self):
        self.assertEqual(self.lint("Do While Busy", "    DoEvents ' Sleep 1",
                                   '    s = "Sleep 1"', "Loop"), [4])

    def test_loops_that_are_not_waits_are_quiet(self):
        self.assertEqual(self.lint("Do While Busy", "    n = n + 1 ' DoEvents", "Loop",
                                   "For i = 1 To 9", "    DoEvents", "Next i"), [])

    def test_deprecated_folder_is_quiet(self):
        self.assertEqual(self.lint("Do While Busy", "    DoEvents", "Loop", folder="Deprecated"), [])


class PlanUpdate(Scratch):
    """codelines is UTF-8 (workers/Export.ps1), so a reference edit on a line
    with non-Latin text carries that text through to the plan intact."""

    def test_reference_edit_keeps_arabic(self):
        with io.open(os.path.join(self.repo, "Modules", "Tools_Jp.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_Jp")))
        line = "    OldJp.Greet   ' مرحبا پچ"
        code = "Option Explicit\r\nPublic Sub RunIt()\r\n%s\r\nEnd Sub" % line
        self.stage("OldJp", crlf(module_bytes("OldJp")),
                   "Caller", b'Attribute VB_Name = "Caller"\r\n' + code.encode("cp1256"))
        os.makedirs(os.path.join(self.staging, "codelines"))
        with io.open(os.path.join(self.staging, "codelines", "Caller.txt"), "wb") as f:
            f.write(code.encode("utf-8"))
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(),
                               {"modules": {"Tools_Jp": {"aliases": ["OldJp"]}}}, self.staging)
        self.assertEqual(plan["renames"], {"OldJp": "Tools_Jp"})
        self.assertEqual(plan["edits"], [{"component": "Caller", "line": 3, "old": line,
                                          "new": line.replace("OldJp", "Tools_Jp")}])
        self.assertTrue(any(w.startswith("file OldJp has") for w in plan["warnings"]))
        self.assertTrue(any(w.startswith("repo Tools_Jp has") for w in plan["warnings"]))



LOG_MEMBERS = {"module": "Tools_Log", "enum": "LogLevel",
               "renamed": {"info": ("Info", "llInfo"), "warning": ("Warning", "llWarning"),
                           "error": ("Error", "llError")},
               "bare": [{"qual": None, "proc": "WriteLog", "pos": 1, "named": None},
                        {"qual": None, "proc": "WriteLog", "pos": None, "named": "LogLevel"}]}
MSG_MEMBERS = vbu.member_renames({"modules": {"UserForm_MsgBox": {"members": {"NewMsgBoxStyle": {
    "renamed": {"Success": "SuccessIcon", "Critical": "CriticalIcon",
                "Question": "QuestionIcon", "Document": "DocumentIcon"},
    "bare": ["frmMsgBox.Display:3", "frmMsgBox.Display:msgType"]}}}}},
    ["UserForm_MsgBox"])


class MemberRenames(unittest.TestCase):
    """manifest "members": renamed enum members in the callers of a file."""

    def run_it(self, lines, own=()):
        return vbu.rewrite_members(lines, [LOG_MEMBERS] + MSG_MEMBERS, set(own))

    def test_spec_parsing(self):
        m = MSG_MEMBERS[0]
        self.assertEqual(m["bare"][0], {"qual": "frmMsgBox", "proc": "Display", "pos": 3,
                                        "named": None})
        self.assertEqual(m["bare"][1]["named"], "msgType")
        self.assertEqual(m["renamed"]["success"], ("Success", "SuccessIcon"))

    def test_writelog_first_argument(self):
        src = ['    WriteLog Error, MODULE_NAME, "P", "x"',
               '    Tools_Log.WriteLog Warning, MODULE_NAME, "P"',
               '    Call WriteLog(Info, MODULE_NAME, "P")',
               '    If bad Then WriteLog Error, MODULE_NAME, "P"',
               '    WriteLog LogLevel:=Error, MODULE_NAME:="M", CurrentSub:="P"']
        out, notes = self.run_it(src)
        self.assertEqual(out, ['    WriteLog llError, MODULE_NAME, "P", "x"',
                               '    Tools_Log.WriteLog llWarning, MODULE_NAME, "P"',
                               '    Call WriteLog(llInfo, MODULE_NAME, "P")',
                               '    If bad Then WriteLog llError, MODULE_NAME, "P"',
                               '    WriteLog LogLevel:=llError, MODULE_NAME:="M", CurrentSub:="P"'])
        self.assertEqual(notes, [])

    def test_error_elsewhere_untouched_and_quiet(self):
        src = ["    On Error GoTo EH",
               "    On Error Resume Next",
               "    MsgBox Error(5)",
               "    Debug.Print Error",
               "    Err.Raise 5",
               "    Logger.WriteLog Error, 1",
               '    WriteLog Error & "", "M"   \' WriteLog Error, in a comment',
               '    s = "WriteLog Error, x"']
        out, notes = self.run_it(src)
        self.assertEqual(out[:6], src[:6])
        self.assertEqual(out[7], src[7])
        self.assertEqual(notes, [])

    def test_display_across_continuations(self):
        src = ['    frmMsgBox.Display "Saved", _',
               '        "OK", Success, "Done"',
               '    r = frmMsgBox.Display("a", , Critical Or Question, "t")',
               '    frmMsgBox.Display "a", msgType:=Document']
        out, notes = self.run_it(src)
        self.assertEqual(out, ['    frmMsgBox.Display "Saved", _',
                               '        "OK", SuccessIcon, "Done"',
                               '    r = frmMsgBox.Display("a", , CriticalIcon Or QuestionIcon, "t")',
                               '    frmMsgBox.Display "a", msgType:=DocumentIcon'])
        self.assertEqual(notes, [])

    def test_qualified_and_parameter_default(self):
        src = ["    x = NewMsgBoxStyle.Document",
               "    y = LogLevel.Error + 0",
               "Sub Show(Optional ByVal t As NewMsgBoxStyle = Success)",
               "Sub Show2(Optional t As UserForm_MsgBox.NewMsgBoxStyle = Critical)"]
        out, notes = self.run_it(src)
        self.assertEqual(out, ["    x = NewMsgBoxStyle.DocumentIcon",
                               "    y = LogLevel.llError + 0",
                               "Sub Show(Optional ByVal t As NewMsgBoxStyle = SuccessIcon)",
                               "Sub Show2(Optional t As UserForm_MsgBox.NewMsgBoxStyle = CriticalIcon)"])
        self.assertEqual(notes, [])

    def test_own_names_never_rewritten(self):
        src = ['    frmMsgBox.Display "a", , Success',
               '    If state = Success Then']
        out, notes = self.run_it(src, own={"success"})
        self.assertEqual(out, src)
        # the Display argument is a rewrite position: reported, not rewritten;
        # the comparison is not one, and stays quiet (vbu 1.21)
        self.assertEqual([n[0] for n in notes], [0])
        self.assertIn("declared here", notes[0][1])

    def test_other_bare_uses_flagged_not_rewritten(self):
        src = ["    If style = Success Then",
               "    Dim d As Document",
               "    ActiveDocument.Save",
               "    other.Display 1, 2, Success",
               "    k = Selection.Information(3)"]
        out, notes = self.run_it(src)
        self.assertEqual(out, src)
        self.assertEqual([n[0] for n in notes], [0, 3])
        self.assertIn("NewMsgBoxStyle.Success, renamed SuccessIcon", notes[0][1])


class MemberRenamesPlan(Scratch):
    """plan_update carries member-rename edits for an incoming module."""

    def test_update_rewrites_callers(self):
        with io.open(os.path.join(self.repo, "Modules", "Tools_Lg.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_Lg", extra_comment=b"new", proc="WriteLog")))
        manifest = {"modules": {"Tools_Lg": {"members": {"LogLevel": {
            "renamed": {"Error": "llError"}, "bare": ["WriteLog:1"]}}}}}
        lines = ["Option Explicit", "Public Sub RunIt()", "    On Error GoTo EH",
                 '    WriteLog Error, "Caller", "RunIt"', "EH:", "End Sub"]
        code = "\r\n".join(lines)
        self.stage("Tools_Lg", crlf(module_bytes("Tools_Lg", extra_comment=b"old", proc="WriteLog")),
                   "Caller", b'Attribute VB_Name = "Caller"\r\n' + code.encode())
        os.makedirs(os.path.join(self.staging, "codelines"))
        with io.open(os.path.join(self.staging, "codelines", "Caller.txt"), "wb") as f:
            f.write(code.encode("utf-8"))
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(), manifest, self.staging)
        self.assertEqual(plan["edits"], [{"component": "Caller", "line": 4, "old": lines[3],
                                          "new": '    WriteLog llError, "Caller", "RunIt"'}])
        self.assertEqual(plan["member_renames"], ["LogLevel.Error -> llError"])
        self.assertIn("LogLevel.Error -> llError", vbu.report_update(meta, plan))

    def test_kept_older_copy_leaves_callers_alone(self):
        with io.open(os.path.join(self.repo, "Modules", "Tools_Lg.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_Lg", extra_comment=b"new", proc="WriteLog")))
        manifest = {"modules": {"Tools_Lg": {"members": {"LogLevel": {
            "renamed": {"Error": "llError"}, "bare": ["WriteLog:1"]}}}}}
        lines = ["Option Explicit", "Public Sub RunIt()",
                 '    WriteLog Error, "Caller", "RunIt"', "End Sub"]
        code = "\r\n".join(lines)
        kept = crlf(module_bytes("Tools_Lg", extra_comment=b"old", proc="WriteLog")).replace(
            b"Version: 1.0", b"Version: 2.0") + b"Public Sub OnlyHere()\r\nEnd Sub\r\n"
        self.stage("Tools_Lg", kept, "Caller", b'Attribute VB_Name = "Caller"\r\n' + code.encode())
        os.makedirs(os.path.join(self.staging, "codelines"))
        with io.open(os.path.join(self.staging, "codelines", "Caller.txt"), "wb") as f:
            f.write(code.encode("utf-8"))
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(), manifest, self.staging)
        acts = {i["component"]: i["action"] for i in plan["items"]}
        self.assertEqual(acts["Tools_Lg"], "skip", plan["items"])
        self.assertEqual(plan["edits"], [])
        self.assertEqual(plan["member_renames"], [])


class Supersession(Scratch):
    """A deprecated module in Modules/Deprecated/ is updated to its successor."""

    def test_deprecated_modules_become_their_successor(self):
        dep = os.path.join(self.repo, "Modules", "Deprecated")
        os.makedirs(dep)
        with io.open(os.path.join(dep, "Tools_OldW.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_OldW", extra_comment=b"w", proc="WrdGreet")))
        with io.open(os.path.join(dep, "Tools_OldX.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_OldX", extra_comment=b"x", proc="Greet")))
        with io.open(os.path.join(self.repo, "Modules", "Tools_New.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_New", extra_comment=b"n", proc="Greet")))
        manifest = {"modules": {"Tools_New": {"supersedes": {
            "Tools_OldX": {}, "Tools_OldW": {"procs": {"WrdGreet": "Greet"}}}}}}
        lines = ["Option Explicit", "Public Sub RunIt()", "    WrdGreet",
                 "    Tools_OldW.WrdGreet", '    Application.Run "WrdGreet"', "End Sub"]
        code = "\r\n".join(lines)
        self.stage("Tools_OldX", crlf(module_bytes("Tools_OldX", extra_comment=b"x", proc="Greet")),
                   "Tools_OldW", crlf(module_bytes("Tools_OldW", extra_comment=b"w", proc="WrdGreet")),
                   "Caller", b'Attribute VB_Name = "Caller"\r\n' + code.encode())
        os.makedirs(os.path.join(self.staging, "codelines"))
        with io.open(os.path.join(self.staging, "codelines", "Caller.txt"), "wb") as f:
            f.write(code.encode("utf-8"))
        repo = vbu.repo_components()
        self.assertTrue(repo["Tools_OldW"].deprecated)
        self.assertFalse(repo["Tools_New"].deprecated)
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, repo, manifest, self.staging)
        acts = {i["component"]: (i["action"], i.get("repo")) for i in plan["items"]}
        self.assertEqual(acts["Tools_OldX"], ("replace", "Tools_New"))
        self.assertEqual(acts["Tools_OldW"][0], "remove")
        self.assertEqual(plan["proc_renames"], {"WrdGreet": "Greet"})
        new = {e["line"]: e["new"] for e in plan["edits"]}
        self.assertEqual(new[3], "    Greet")
        self.assertEqual(new[4], "    Tools_New.Greet")
        self.assertNotIn(5, new)
        self.assertTrue(any("mentions WrdGreet" in w for w in plan["warnings"]), plan["warnings"])

    def test_renamed_deprecated_module_found_by_its_old_name(self):
        # Tools_Boost_Word -> Tools_Wd_Boost: a file still holding the old name
        # is matched through the alias, replaced by the successor, and its
        # qualified calls through the old name rewritten.
        dep = os.path.join(self.repo, "Modules", "Deprecated")
        os.makedirs(dep)
        with io.open(os.path.join(dep, "Tools_Wd_Old.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_Wd_Old", extra_comment=b"w", proc="WrdGreet")))
        with io.open(os.path.join(self.repo, "Modules", "Tools_New.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_New", extra_comment=b"n", proc="Greet")))
        manifest = {"modules": {
            "Tools_New": {"supersedes": {"Tools_Wd_Old": {"procs": {"WrdGreet": "Greet"}}}},
            "Tools_Wd_Old": {"aliases": ["Tools_Old_Word"]}}}
        lines = ["Option Explicit", "Public Sub RunIt()", "    WrdGreet",
                 "    Tools_Old_Word.WrdGreet", "End Sub"]
        code = "\r\n".join(lines)
        self.stage("Tools_Old_Word", crlf(module_bytes("Tools_Old_Word", extra_comment=b"w",
                                                       proc="WrdGreet")),
                   "Caller", b'Attribute VB_Name = "Caller"\r\n' + code.encode())
        os.makedirs(os.path.join(self.staging, "codelines"))
        with io.open(os.path.join(self.staging, "codelines", "Caller.txt"), "wb") as f:
            f.write(code.encode("utf-8"))
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(), manifest, self.staging)
        acts = {i["component"]: (i["action"], i.get("repo")) for i in plan["items"]}
        self.assertEqual(acts["Tools_Old_Word"], ("replace", "Tools_New"))
        new = {e["line"]: e["new"] for e in plan["edits"]}
        self.assertEqual(new[3], "    Greet")
        self.assertEqual(new[4], "    Tools_New.Greet")

    def test_backup_of_a_deprecated_module_stays_in_deprecated(self):
        dep = os.path.join(self.repo, "Modules", "Deprecated")
        os.makedirs(dep)
        with io.open(os.path.join(dep, "Tools_OldX.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_OldX", extra_comment=b"x", proc="Greet")))
        newer = module_bytes("Tools_OldX", extra_comment=b"x", proc="Greet").replace(
            b"' Version: 1.0", b"' Version: 1.1").replace(
            b"' Change Log:\n", b"' Change Log:\n'   v1.1 - 26-09-27\n'       * more\n") + \
            b"'-------------------------------------------------------\n' Sub: More\n" \
            b"' Purpose: x\n' Usage: More\n'-------------------------------------------------------\n" \
            b"Public Sub More()\nEnd Sub\n"
        self.stage("Tools_OldX", newer)
        self.run_backup()
        self.assertTrue(os.path.exists(os.path.join(dep, "Tools_OldX.bas")))
        self.assertFalse(os.path.exists(os.path.join(self.repo, "Modules", "Tools_OldX.bas")))
        with io.open(os.path.join(dep, "Tools_OldX.bas"), "rb") as f:
            self.assertIn(b"Public Sub More()", f.read())



class Platforms(unittest.TestCase):
    """Platforms is required; claiming Mac over Windows-only code is flagged."""

    def write(self, d, body):
        p = os.path.join(d, "Tools_P.bas")
        with io.open(p, "wb") as f:
            f.write(crlf(body))
        return vbu.Component(p)

    def test_missing_platforms_is_a_gap(self):
        d = tempfile.mkdtemp()
        try:
            c = self.write(d, module_bytes("Tools_P").replace(b"' Platforms: Windows, Mac (untested)\n", b""))
            self.assertIn("banner lacks Platforms", c.doc_gaps())
        finally:
            shutil.rmtree(d)

    def test_mac_claim_over_windows_code(self):
        d = tempfile.mkdtemp()
        try:
            win = module_bytes("Tools_P").replace(b"' Platforms: Windows, Mac (untested)", b"' Platforms: Windows, Mac")
            win = win.replace(b'    Debug.Print "hi"', b'    Set x = CreateObject("Scripting.FileSystemObject")')
            self.assertTrue(vbu.platform_warnings(self.write(d, win)))
            # untested, partly, or an #If Mac branch: no warning
            self.assertFalse(vbu.platform_warnings(self.write(d, win.replace(b"Mac\n", b"Mac (untested)\n", 1))))
            self.assertFalse(vbu.platform_warnings(self.write(d, win.replace(
                b"Public Sub Greet()\n", b"Public Sub Greet()\n#If Mac Then\n#End If\n"))))
        finally:
            shutil.rmtree(d)



def with_proc(data, name, body=b"    Debug.Print 1"):
    """A module's bytes with one more documented Public Sub appended."""
    return data + (b"'-------------------------------------------------------\n' Sub: " + name.encode() +
                   b"\n' Purpose: x\n' Usage: " + name.encode() +
                   b"\n'-------------------------------------------------------\nPublic Sub " +
                   name.encode() + b"()\n" + body + b"\nEnd Sub\n")


class HeldDependency(Scratch):
    """A replacement that needs a newer copy of a module the file keeps is held back."""

    def test_replacement_needing_a_kept_module_is_held(self):
        for call in (b"    NewThing", b"    Tools_A.NewThing"):       # bare and qualified
            with self.subTest(call=call):
                self.check_held(call)

    def check_held(self, call):
        mods = os.path.join(self.repo, "Modules")
        repo_a = with_proc(module_bytes("Tools_A", extra_comment=b"a"), "NewThing")
        repo_b = with_proc(module_bytes("Tools_B", extra_comment=b"b"), "UsesA",
                           call).replace(b"' Version: 1.0", b"' Version: 1.1")
        for n, d in (("Tools_A", repo_a), ("Tools_B", repo_b)):
            with io.open(os.path.join(mods, n + ".bas"), "wb") as f:
                f.write(crlf(d))
        file_a = with_proc(module_bytes("Tools_A", extra_comment=b"a"), "FileOnly")   # repo lacks it
        file_b = with_proc(module_bytes("Tools_B", extra_comment=b"b"), "UsesA")      # older copy
        self.stage("Tools_A", crlf(file_a), "Tools_B", crlf(file_b))
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(), {"modules": {}}, self.staging)
        acts = {i["component"]: i for i in plan["items"]}
        self.assertEqual(acts["Tools_A"]["action"], "skip")
        self.assertEqual(acts["Tools_B"]["action"], "skip")
        self.assertTrue(acts["Tools_B"].get("held"))
        self.assertIn("Tools_A", acts["Tools_B"]["reason"])
        self.assertIn("back Tools_A up first", acts["Tools_B"]["reason"])
        self.assertEqual(plan["add"], [])                   # no second Tools_A beside the kept one
        report = vbu.report_update(meta, plan)
        self.assertIn("Decisions needed (2):", report)
        self.assertIn("| Tools_A | 1.0 | 1.0 |", report)
        self.assertIn("FileOnly", report)



def with_private(data, name, body=b"    Debug.Print 2"):
    """A module's bytes with one more documented Private Function appended."""
    return data + (b"'-------------------------------------------------------\n' Function: " + name.encode() +
                   b"\n' Purpose: x\n' Returns: x\n' Usage: x = " + name.encode() +
                   b"\n'-------------------------------------------------------\nPrivate Function " +
                   name.encode() + b"() As Long\n" + body + b"\nEnd Function\n")


class Provenance(Scratch):
    """Fingerprints recorded at backup order two copies that versions cannot."""

    def setUp(self):
        super().setUp()
        self.repo_p = with_proc(module_bytes("Tools_P", extra_comment=b"p"), "Extra",
                                b"    Debug.Print 3").replace(b"' Version: 1.0", b"' Version: 1.1")
        with io.open(os.path.join(self.repo, "Modules", "Tools_P.bas"), "wb") as f:
            f.write(crlf(self.repo_p))
        # the file's copy: no version, older code (Extra prints 2)
        self.file_p = with_proc(module_bytes("Tools_P", extra_comment=b"p"), "Extra",
                                b"    Debug.Print 2").replace(b"' Version: 1.0\n", b"")
        self.stage("Tools_P", crlf(self.file_p))

    def plan(self, manifest):
        meta, comps = vbu.load_staging(self.staging)
        return {i["component"]: i for i in
                vbu.plan_update(meta, comps, vbu.repo_components(), manifest, self.staging)["items"]}

    def test_unknown_copy_stays_a_conflict(self):
        self.assertEqual(self.plan({"modules": {}})["Tools_P"]["action"], "conflict")

    def test_recorded_copy_is_replaced(self):
        meta, comps = vbu.load_staging(self.staging)
        fp = vbu.fingerprint(comps[0])
        it = self.plan({"modules": {"Tools_P": {"seen": [
            {"sha1": fp, "from": "Book.xlsm", "date": "26-09-24"}]}}})["Tools_P"]
        self.assertEqual(it["action"], "replace")
        self.assertIn("seen this very copy (the backup of Book.xlsm on 26-09-24)", it["reason"])

    def test_fingerprint_ignores_comments(self):
        a = os.path.join(self.d, "a.bas")
        with io.open(a, "wb") as f:
            f.write(crlf(self.file_p.replace(b"' Purpose: Test module", b"' Purpose: reworded")))
        meta, comps = vbu.load_staging(self.staging)
        self.assertEqual(vbu.fingerprint(vbu.Component(a)), vbu.fingerprint(comps[0]))



class BackupRecordsSeen(Scratch):
    """apply-backup records the untouched export's fingerprint of what it took."""

    def test_backup_records_what_it_took(self):
        self.stage("Tools_Q", crlf(module_bytes("Tools_Q", extra_comment=b"q", proc="OnlyQ")))
        with io.open(os.path.join(self.staging, "fingerprints.json"), "w", encoding="utf-8") as f:
            json.dump({"Tools_Q": "abc123"}, f)
        self.run_backup()
        seen = vbu.load_manifest()["modules"]["Tools_Q"]["seen"]
        self.assertEqual(seen[0]["sha1"], "abc123")
        self.assertEqual(seen[0]["from"], "Book.xlsm")


class PrivateOnlyInFile(Scratch):
    """A Private procedure only the file has goes with its module."""

    def setUp(self):
        super().setUp()
        repo_r = module_bytes("Tools_R", extra_comment=b"r").replace(b"' Version: 1.0", b"' Version: 1.1") \
            .replace(b'    Debug.Print "hi"', b'    Debug.Print "hello"')
        with io.open(os.path.join(self.repo, "Modules", "Tools_R.bas"), "wb") as f:
            f.write(crlf(repo_r))

    def plan(self, file_r, extra=()):
        self.stage("Tools_R", crlf(file_r), *extra)
        meta, comps = vbu.load_staging(self.staging)
        return {i["component"]: i for i in
                vbu.plan_update(meta, comps, vbu.repo_components(), {"modules": {}}, self.staging)["items"]}

    def test_private_helper_is_not_a_loss(self):
        it = self.plan(with_private(module_bytes("Tools_R", extra_comment=b"r"), "OldHelper"))["Tools_R"]
        self.assertEqual(it["action"], "replace")
        self.assertIn("its Private OldHelper", it["reason"])

    def test_own_proc_name_constant_does_not_count(self):
        body = b'    Const PROC_NAME As String = "OldHelper"'
        it = self.plan(with_private(module_bytes("Tools_R", extra_comment=b"r"), "OldHelper", body))["Tools_R"]
        self.assertEqual(it["action"], "replace")

    def test_private_named_in_a_string_is_a_loss(self):
        caller = b'Attribute VB_Name = "Caller"\r\nPublic Sub X()\r\n    Application.Run "OldHelper"\r\nEnd Sub\r\n'
        it = self.plan(with_private(module_bytes("Tools_R", extra_comment=b"r"), "OldHelper"),
                       ("Caller", caller))["Tools_R"]
        self.assertEqual(it["action"], "skip")

    def test_public_only_in_file_is_a_loss(self):
        it = self.plan(with_proc(module_bytes("Tools_R", extra_comment=b"r"), "StillUsed"))["Tools_R"]
        self.assertEqual(it["action"], "skip")

    def other(self, body):
        """A second component with body as its code - the strings it may hold."""
        return ("Other", b'Attribute VB_Name = "Other"\r\nOption Explicit\r\n' + body.replace(b"\n", b"\r\n"))

    def private_helper(self, other):
        """What an update does with Tools_R, whose copy has a Private OldHelper."""
        return self.plan(with_private(module_bytes("Tools_R", extra_comment=b"r"), "OldHelper"),
                         other)["Tools_R"]["action"]

    def test_proc_name_label_in_its_own_procedure_does_not_count(self):
        self.assertEqual(self.private_helper(self.other(
            b'Public Function OldHelper() As Long\n    Const PROC_NAME As String = "OldHelper"\n'
            b'End Function\n')), "replace")
        self.assertEqual(self.private_helper(self.other(           # case, and no As String
            b'Public Sub oldhelper()\n    Const PROC_NAME = "OLDHELPER"\nEnd Sub\n')), "replace")

    def test_property_label_in_its_own_property_does_not_count(self):
        for label in (b"OldHelper [Let]", b"OldHelper [let]"):
            with self.subTest(label=label):
                self.assertEqual(self.private_helper(self.other(
                    b'Public Property Let OldHelper(ByVal v As Long)\n'
                    b'    Const PROC_NAME As String = "' + label + b'"\nEnd Property\n')), "replace")

    def test_name_bracket_let_is_the_one_property_form(self):
        prop = vbu.Proc("property let", "ItemsDict", "public", "", 0)
        self.assertTrue(vbu.is_own_label(prop, "ItemsDict [Set]"))
        self.assertTrue(vbu.is_own_label(prop, "itemsdict"))
        self.assertFalse(vbu.is_own_label(prop, "ItemsDict_Set"))
        self.assertFalse(vbu.is_own_label(vbu.Proc("sub", "ItemsDict", "public", "", 0),
                                          "ItemsDict [Set]"))

    def test_proc_name_label_in_another_procedure_still_counts(self):
        self.assertEqual(self.private_helper(self.other(
            b'Public Sub Copied()\n    Const PROC_NAME As String = "OldHelper"\nEnd Sub\n')), "skip")
        self.assertEqual(self.private_helper(self.other(           # "[Let]" only in a Property
            b'Public Sub OldHelper2()\n    Const PROC_NAME As String = "OldHelper [Let]"\nEnd Sub\n')),
            "skip")

    def test_module_level_proc_name_still_counts(self):
        self.assertEqual(self.private_helper(self.other(
            b'Private Const PROC_NAME As String = "OldHelper"\nPublic Sub X()\nEnd Sub\n')), "skip")

    def test_run_string_beside_a_namesake_still_counts(self):
        self.assertEqual(self.private_helper(self.other(
            b'Public Sub OldHelper()\n    Const PROC_NAME As String = "OldHelper"\n'
            b'    Application.Run "OldHelper"\nEnd Sub\n')), "skip")


class PrivateOnlyInClass(Scratch):
    """A Private procedure only a class's copy has goes with the class (vbu 1.17)."""

    HEAD = (b"VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\n")

    def setUp(self):
        super().setUp()
        repo_c = self.HEAD + module_bytes("CEvents", extra_comment=b"c") \
            .replace(b"' Version: 1.0", b"' Version: 1.1").replace(b'    Debug.Print "hi"', b'    Debug.Print "hello"')
        with io.open(os.path.join(self.repo, "Modules", "CEvents.cls"), "wb") as f:
            f.write(crlf(repo_c))

    def plan(self, file_c, extra=()):
        with io.open(os.path.join(self.staging, "export", "CEvents.cls"), "wb") as f:
            f.write(crlf(self.HEAD + file_c))
        comps = [{"name": "CEvents", "type": 2, "file": "CEvents.cls"}]
        for n, d in extra:
            with io.open(os.path.join(self.staging, "export", n + ".bas"), "wb") as f:
                f.write(d)
            comps.append({"name": n, "type": 1, "file": n + ".bas"})
        with io.open(os.path.join(self.staging, "components.json"), "w", encoding="utf-8") as f:
            json.dump({"file": "C:\\x\\Book.xlsm", "host": "Excel", "components": comps}, f)
        meta, comps = vbu.load_staging(self.staging)
        return {i["component"]: i for i in
                vbu.plan_update(meta, comps, vbu.repo_components(), {"modules": {}}, self.staging)["items"]}

    def test_private_file_only_proc_is_replaced(self):
        it = self.plan(with_private(module_bytes("CEvents", extra_comment=b"c"), "GetFileName"))["CEvents"]
        self.assertEqual(it["action"], "replace", it)
        self.assertIn("its Private GetFileName", it["reason"])

    def test_public_file_only_proc_still_holds(self):
        it = self.plan(with_proc(module_bytes("CEvents", extra_comment=b"c"), "StillUsed"))["CEvents"]
        self.assertEqual(it["action"], "skip")

    def test_private_named_in_another_components_string_still_holds(self):
        caller = b'Attribute VB_Name = "Caller"\r\nPublic Sub X()\r\n    Debug.Print "GetFileName"\r\nEnd Sub\r\n'
        it = self.plan(with_private(module_bytes("CEvents", extra_comment=b"c"), "GetFileName"),
                       [("Caller", caller)])["CEvents"]
        self.assertEqual(it["action"], "skip")

    def test_private_event_handler_still_holds(self):
        for name in ("mListView_ItemCheck", "Class_Terminate"):    # WithEvents handler, class event
            with self.subTest(name=name):
                it = self.plan(with_private(module_bytes("CEvents", extra_comment=b"c"), name))["CEvents"]
                self.assertEqual(it["action"], "skip")


class RenamedProcs(Scratch):
    """manifest "renamed": a procedure renamed in its module, or moved to another."""

    def test_renamed_and_moved_procedures(self):
        mods = os.path.join(self.repo, "Modules")
        repo_f = with_proc(module_bytes("Tools_F", extra_comment=b"f"), "GetNew") \
            .replace(b"' Version: 1.0", b"' Version: 1.1")
        repo_s = with_proc(module_bytes("Tools_S", extra_comment=b"s", proc="Other"), "FileThere")
        for n, d in (("Tools_F", repo_f), ("Tools_S", repo_s)):
            with io.open(os.path.join(mods, n + ".bas"), "wb") as f:
                f.write(crlf(d))
        file_f = with_proc(with_proc(module_bytes("Tools_F", extra_comment=b"f"), "GetOld"), "FileThere")
        lines = ["Option Explicit", "Public Sub RunIt()", "    x = GetOld()", "    y = Tools_F.GetOld()",
                 "    z = Tools_F.FileThere()", "    w = FileThere()", '    Application.Run "GetOld"', "End Sub"]
        code = "\r\n".join(lines)
        self.stage("Tools_F", crlf(file_f), "Tools_S", crlf(repo_s),
                   "Caller", b'Attribute VB_Name = "Caller"\r\n' + code.encode())
        os.makedirs(os.path.join(self.staging, "codelines"))
        with io.open(os.path.join(self.staging, "codelines", "Caller.txt"), "wb") as f:
            f.write(code.encode("utf-8"))
        manifest = {"modules": {"Tools_F": {"renamed": {"GetOld": "GetNew",
                                                         "FileThere": "Tools_S.FileThere"}}}}
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(), manifest, self.staging)
        it = {i["component"]: i for i in plan["items"]}["Tools_F"]
        self.assertEqual(it["action"], "replace", it["reason"])
        self.assertIn("GetOld -> GetNew", it["reason"])
        new = {e["line"]: e["new"] for e in plan["edits"]}
        self.assertEqual(new[3], "    x = GetNew()")
        self.assertEqual(new[4], "    y = Tools_F.GetNew()")
        self.assertEqual(new[5], "    z = Tools_S.FileThere()")
        self.assertNotIn(6, new)                            # a bare call reaches the new home itself
        self.assertTrue(any("mentions GetOld" in w for w in plan["warnings"]), plan["warnings"])
        self.assertTrue(any("now reach Tools_S.FileThere" in w for w in plan["warnings"]))

    def plan_moved_renamed(self, caller_lines, extra_renames=None):
        """Tools_F 1.0 in the file holds TimerOld (and GetOld); the repo's 1.1
        moved TimerOld to Tools_L as LapNew (and renamed GetOld to GetNew).
        Returns the plan for a file with Tools_F and a Caller module."""
        mods = os.path.join(self.repo, "Modules")
        repo_f = with_proc(module_bytes("Tools_F", extra_comment=b"f"), "GetNew") \
            .replace(b"' Version: 1.0", b"' Version: 1.1")
        repo_l = with_proc(module_bytes("Tools_L", extra_comment=b"l", proc="Other"), "LapNew")
        for n, d in (("Tools_F", repo_f), ("Tools_L", repo_l)):
            with io.open(os.path.join(mods, n + ".bas"), "wb") as f:
                f.write(crlf(d))
        file_f = with_proc(with_proc(module_bytes("Tools_F", extra_comment=b"f"), "GetOld"), "TimerOld")
        code = "\r\n".join(caller_lines)
        self.stage("Tools_F", crlf(file_f),
                   "Caller", b'Attribute VB_Name = "Caller"\r\n' + code.encode())
        os.makedirs(os.path.join(self.staging, "codelines"))
        with io.open(os.path.join(self.staging, "codelines", "Caller.txt"), "wb") as f:
            f.write(code.encode("utf-8"))
        renamed = {"TimerOld": "Tools_L.LapNew"}
        renamed.update(extra_renames or {})
        manifest = {"modules": {"Tools_F": {"renamed": renamed}}}
        meta, comps = vbu.load_staging(self.staging)
        return vbu.plan_update(meta, comps, vbu.repo_components(), manifest, self.staging)

    def test_moved_under_a_new_name_rewrites_bare_calls(self):
        # vbu 1.33: a bare call of a procedure moved under a new name reaches
        # nothing, so it is rewritten too - bare stays bare
        plan = self.plan_moved_renamed(["Option Explicit", "Public Sub RunIt()", "    TimerOld",
                                        "    Tools_F.TimerOld", "    x = TimerOld()", "End Sub"],
                                       {"GetOld": "GetNew"})
        it = {i["component"]: i for i in plan["items"]}["Tools_F"]
        self.assertEqual(it["action"], "replace", it["reason"])
        new = {e["line"]: e["new"] for e in plan["edits"]}
        self.assertEqual(new[3], "    LapNew")
        self.assertEqual(new[4], "    Tools_L.LapNew")
        self.assertEqual(new[5], "    x = LapNew()")
        self.assertIn("Tools_L", {a["repo"] for a in plan["add"]})       # the new home comes in

    def test_own_procedure_of_the_old_name_is_left_alone(self):
        # vbu 1.33: a component that defines TimerOld / GetOld itself calls
        # its own - neither the move nor the rename touches its bare calls
        plan = self.plan_moved_renamed(["Option Explicit", "Public Sub RunIt()", "    TimerOld",
                                        "    GetOld", "    Tools_F.TimerOld", "End Sub",
                                        "Public Sub TimerOld()", "End Sub",
                                        "Public Sub GetOld()", "End Sub"],
                                       {"GetOld": "GetNew"})
        new = {e["line"]: e["new"] for e in plan["edits"]}
        self.assertNotIn(3, new)
        self.assertNotIn(4, new)
        self.assertEqual(new[5], "    Tools_L.LapNew")                 # qualified: Tools_F's, rewritten
        self.assertTrue(any("bare TimerOld left alone" in w for w in plan["warnings"]), plan["warnings"])
        self.assertTrue(any("bare GetOld left alone" in w for w in plan["warnings"]), plan["warnings"])

    def test_without_the_mapping_it_is_still_a_loss(self):
        mods = os.path.join(self.repo, "Modules")
        with io.open(os.path.join(mods, "Tools_F.bas"), "wb") as f:
            f.write(crlf(with_proc(module_bytes("Tools_F", extra_comment=b"f"), "GetNew")
                         .replace(b"' Version: 1.0", b"' Version: 1.1")))
        self.stage("Tools_F", crlf(with_proc(module_bytes("Tools_F", extra_comment=b"f"), "GetOld")))
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(), {"modules": {}}, self.staging)
        self.assertEqual(plan["items"][0]["action"], "skip")



def with_code(data, code):
    """A module's bytes with raw code lines appended (LF)."""
    return data + code + (b"" if code.endswith(b"\n") else b"\n")


class RenamedInstanceMembers(Scratch):
    """manifest "renamed" on a class: the member of an instance, reached
    qualified, through a typed variable or inside a With (vbu 1.25)."""

    HEAD = (b"VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\n")
    CALLER = ["Option Explicit",
              "Private mBar As CBar",
              "Public Sub RunIt(ByVal pb As CBar)",
              "    CBar.Reset",
              "    With CBar",
              "        .Reset",
              "        With ws",
              "            .Reset",
              "        End With",
              "        .Reset: .Spin",
              "    End With",
              "    pb.Reset",
              "    mBar.Reset",
              "    Reset",
              "    Dim o As Object: o.Reset",
              '    With New CBar: .Reset 1, Msg:="x": End With',
              '    s = ".Reset"',
              "End Sub",
              "Public Sub Other()",
              "    pb.Reset",
              "    With CBar",
              "        x = Me.Width + .Reset(1)",
              "    End With",
              "End Sub"]

    def test_with_blocks_and_typed_variables(self):
        repo_c = self.HEAD + with_proc(module_bytes("CBar", extra_comment=b"c"), "ResetBars") \
            .replace(b"' Version: 1.0", b"' Version: 1.1")
        with io.open(os.path.join(self.repo, "Modules", "CBar.cls"), "wb") as f:
            f.write(crlf(repo_c))
        with io.open(os.path.join(self.staging, "export", "CBar.cls"), "wb") as f:
            f.write(crlf(self.HEAD + with_proc(module_bytes("CBar", extra_comment=b"c"), "Reset")))
        code = "\r\n".join(self.CALLER)
        with io.open(os.path.join(self.staging, "export", "Caller.bas"), "wb") as f:
            f.write(b'Attribute VB_Name = "Caller"\r\n' + code.encode())
        os.makedirs(os.path.join(self.staging, "codelines"))
        with io.open(os.path.join(self.staging, "codelines", "Caller.txt"), "wb") as f:
            f.write(code.encode("utf-8"))
        with io.open(os.path.join(self.staging, "components.json"), "w", encoding="utf-8") as f:
            json.dump({"file": "C:\\x\\Book.xlsm", "host": "Excel", "components": [
                {"name": "CBar", "type": 2, "file": "CBar.cls"},
                {"name": "Caller", "type": 1, "file": "Caller.bas"}]}, f)
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(),
                               {"modules": {"CBar": {"renamed": {"Reset": "ResetBars"}}}}, self.staging)
        it = {i["component"]: i for i in plan["items"]}["CBar"]
        self.assertEqual(it["action"], "replace", it["reason"])
        new = {e["line"]: e["new"] for e in plan["edits"]}
        self.assertEqual(new[4], "    CBar.ResetBars")
        self.assertEqual(new[6], "        .ResetBars")
        self.assertNotIn(8, new)                                # innermost With is ws
        self.assertEqual(new[10], "        .ResetBars: .Spin")
        self.assertEqual(new[12], "    pb.ResetBars")              # parameter As CBar
        self.assertEqual(new[13], "    mBar.ResetBars")            # module-level As CBar
        self.assertNotIn(14, new)                               # VBA's own Reset statement
        self.assertNotIn(15, new)                               # As Object is not followed
        self.assertEqual(new[16], '    With New CBar: .ResetBars 1, Msg:="x": End With')
        self.assertNotIn(17, new)                               # a string
        self.assertNotIn(20, new)                               # pb is RunIt's, not Other's
        self.assertEqual(new[22], "        x = Me.Width + .ResetBars(1)")
        self.assertTrue(any("line 8" in w and "cannot place" in w for w in plan["warnings"]),
                        plan["warnings"])

    def stage_removed(self, caller_lines):
        repo_c = self.HEAD + module_bytes("CBar", extra_comment=b"c") \
            .replace(b"' Version: 1.0", b"' Version: 1.1")
        with io.open(os.path.join(self.repo, "Modules", "CBar.cls"), "wb") as f:
            f.write(crlf(repo_c))
        with io.open(os.path.join(self.staging, "export", "CBar.cls"), "wb") as f:
            f.write(crlf(self.HEAD + with_proc(module_bytes("CBar", extra_comment=b"c"), "Load")))
        with io.open(os.path.join(self.staging, "export", "Caller.bas"), "wb") as f:
            f.write(b'Attribute VB_Name = "Caller"\r\n' + "\r\n".join(caller_lines).encode())
        with io.open(os.path.join(self.staging, "components.json"), "w", encoding="utf-8") as f:
            json.dump({"file": "C:\\x\\Book.xlsm", "host": "Excel", "components": [
                {"name": "CBar", "type": 2, "file": "CBar.cls"},
                {"name": "Caller", "type": 1, "file": "Caller.bas"}]}, f)
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(),
                               {"modules": {"CBar": {"removed": {"Load": "gone"}}}}, self.staging)
        return {i["component"]: i for i in plan["items"]}["CBar"]

    def test_removed_member_bare_name_elsewhere_is_no_call(self):
        it = self.stage_removed(["Option Explicit", "Public Sub Load(ByVal Load As String)",
                                 "    Debug.Print Load", '    Debug.Print "Load done"', "End Sub"])
        self.assertEqual(it["action"], "replace", it["reason"])

    def test_removed_member_called_in_a_with_holds(self):
        for body in (["    With CBar", "        .Load", "    End With"],
                     ["    Dim b As CBar", "    b.Load"],
                     ["    CBar.Load"],
                     ['    CallByName CBar, "Load", VbMethod']):
            with self.subTest(body=body):
                it = self.stage_removed(["Option Explicit", "Public Sub Run()"] + body + ["End Sub"])
                self.assertEqual(it["action"], "skip", it["reason"])
                self.assertIn("still calls it: Caller", it["reason"])


class HistoryProvenance(Scratch):
    """A file's copy equal to a past repo version is behind the repo, not
    edited without a bump (vbu 1.26); record-seen --history (vbu 1.26)."""

    def setUp(self):
        super().setUp()
        vbu.git = self.saved["git"]                      # real git: these need history
        self.saved_revisions = vbu.git_revisions
        run = lambda *a: subprocess.run(["git", "-C", self.repo] + list(a), check=True,
                                        capture_output=True)
        run("init", "-q")
        run("config", "user.email", "t@example.com")
        run("config", "user.name", "t")
        self.v10 = with_proc(module_bytes("Tools_H", extra_comment=b"h"), "OldWay")
        self.v11 = with_proc(module_bytes("Tools_H", extra_comment=b"h"), "NewWay") \
            .replace(b"' Version: 1.0", b"' Version: 1.1")
        path = os.path.join(self.repo, "Modules", "Tools_H.bas")
        for data, msg in ((self.v10, "1.0"), (self.v11, "1.1")):
            with io.open(path, "wb") as f:
                f.write(crlf(data))
            run("add", "-A")
            run("commit", "-q", "-m", msg)

    def tearDown(self):
        for root, _, files in os.walk(os.path.join(self.repo, ".git")):
            for f in files:
                os.chmod(os.path.join(root, f), 0o666)    # git objects are read-only
        super().tearDown()

    def plan(self, data, manifest=None):
        self.stage("Tools_H", crlf(data))
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_backup(meta, comps, vbu.repo_components(), manifest or {"modules": {}}, [])
        return {i["component"]: i for i in plan}["Tools_H"]

    def test_past_version_is_behind_not_a_warning(self):
        it = self.plan(self.v10)
        self.assertEqual(it["action"], "none", it["reason"])
        self.assertIn("the repo's own as of", it["reason"])

    def test_real_edit_at_a_lower_version_still_warns(self):
        it = self.plan(with_proc(module_bytes("Tools_H", extra_comment=b"h"), "MyOwnEdit"))
        self.assertEqual(it["action"], "warn", it["reason"])

    def test_record_seen_history_backfills_and_is_used(self):
        args = type("A", (), {"history": True})()
        self.assertEqual(vbu.cmd_record_seen(args), 0)
        seen = vbu.load_manifest()["modules"]["Tools_H"]["seen"]
        self.assertEqual(len(seen), 2)
        self.assertTrue(all(s["from"].startswith("repo history ") for s in seen))
        self.assertEqual(vbu.cmd_record_seen(args), 0)                  # idempotent
        self.assertEqual(len(vbu.load_manifest()["modules"]["Tools_H"]["seen"]), 2)
        vbu.git_revisions = lambda rel: []                               # history gone: seen alone
        try:
            it = self.plan(self.v10, vbu.load_manifest())
        finally:
            vbu.git_revisions = self.saved_revisions
        self.assertEqual(it["action"], "none", it["reason"])
        self.assertIn("the repo's own as of", it["reason"])

    def test_version_only_in_a_merge_is_behind(self):
        """A version that exists only in a merge commit is found (vbu 1.36)."""
        run = lambda *a: subprocess.run(["git", "-C", self.repo] + list(a), check=True,
                                        capture_output=True)
        path = os.path.join(self.repo, "Modules", "Tools_H.bas")

        def commit(data, msg):
            with io.open(path, "wb") as f:
                f.write(crlf(data))
            run("add", "-A")
            run("commit", "-q", "-m", msg)
        run("branch", "side")
        commit(with_proc(self.v11, "MainWay").replace(b"' Version: 1.1", b"' Version: 1.2"), "main 1.2")
        run("checkout", "-q", "side")
        commit(with_proc(self.v11, "SideWay").replace(b"' Version: 1.1", b"' Version: 1.2"), "side 1.2")
        merged = with_proc(with_proc(self.v11, "SideWay"), "MainWay") \
            .replace(b"' Version: 1.1", b"' Version: 1.3")
        subprocess.run(["git", "-C", self.repo, "merge", "-q", "--no-commit", "-"],
                       capture_output=True)                        # conflicts: resolved by hand
        commit(merged, "merge main: 1.3")
        commit(with_proc(with_proc(self.v11, "SideWay"), "MainWay", b"    Debug.Print 2")
               .replace(b"' Version: 1.1", b"' Version: 1.4"), "1.4")   # changes MainWay
        revs = vbu.git_revisions("Modules/Tools_H.bas")
        hashes = [h for h, _ in revs]
        self.assertEqual(len(hashes), len(set(hashes)), revs)       # a merge once, not per parent
        self.assertEqual(len(hashes), 6, revs)                        # merge included
        it = self.plan(merged)
        self.assertEqual(it["action"], "none", it["reason"])
        self.assertIn("the repo's own as of", it["reason"])


class KindChange(Scratch):
    """A Sub in one copy and a Function of the same name in the other is a
    changed procedure, not a lost one and not a new one (vbu 1.20)."""

    def plan_k(self, file_code, repo_code):
        repo_k = with_code(module_bytes("Tools_K", extra_comment=b"k"), repo_code) \
            .replace(b"' Version: 1.0", b"' Version: 1.1")
        with io.open(os.path.join(self.repo, "Modules", "Tools_K.bas"), "wb") as f:
            f.write(crlf(repo_k))
        self.stage("Tools_K", crlf(with_code(module_bytes("Tools_K", extra_comment=b"k"), file_code)))
        meta, comps = vbu.load_staging(self.staging)
        repo = vbu.repo_components()
        plan = vbu.plan_update(meta, comps, repo, {"modules": {}}, self.staging)
        return vbu.code_diff(comps[0], repo["Tools_K"]), plan["items"][0], vbu.report_update(meta, plan)

    def test_sub_to_function_is_changed(self):
        d, it, report = self.plan_k(b"Public Sub ZipFiles()\nEnd Sub",
                                    b"Public Function ZipFiles() As Boolean\nEnd Function")
        self.assertEqual(d["only_a"], [])
        self.assertEqual(d["only_b"], [])
        self.assertIn("sub zipfiles", d["changed"])
        self.assertEqual(d["kind_changed"], {"sub zipfiles": "function zipfiles"})
        self.assertEqual(d["relation"], "changed")
        self.assertIn("sub zipfiles (function in the repo)", vbu.describe(d))
        self.assertNotIn("only in", vbu.describe(d))
        self.assertEqual(it["action"], "replace", it["reason"])
        self.assertIn("ZipFiles", it["changed_procs"])
        self.assertEqual(it["only_file"], [])
        self.assertIn("sub zipfiles (function in the repo)", report)
        self.assertNotIn("Decisions needed", report)

    def test_function_to_sub_is_changed(self):
        d, it, _ = self.plan_k(b"Public Function Wait() As Boolean\nEnd Function",
                               b"Public Sub Wait()\nEnd Sub")
        self.assertEqual(d["kind_changed"], {"function wait": "sub wait"})
        self.assertEqual(it["action"], "replace", it["reason"])

    def test_sub_to_property_is_still_a_loss(self):
        d, it, report = self.plan_k(b"Public Sub Size()\nEnd Sub",
                                    b"Public Property Get Size() As Long\nEnd Property")
        self.assertEqual(d["kind_changed"], {})
        self.assertEqual(d["only_a"], ["sub size"])
        self.assertEqual(d["only_b"], ["property get size"])
        self.assertEqual(it["action"], "skip")
        self.assertIn("Decisions needed (1):", report)

    def test_compare_verbose_diffs_the_pair(self):
        self.plan_k(b"Public Sub ZipFiles()\n    Debug.Print 1\nEnd Sub",
                    b"Public Function ZipFiles() As Boolean\n    Debug.Print 2\nEnd Function")
        args = type("A", (), {"a": os.path.join(self.staging, "export", "Tools_K.bas"),
                              "b": os.path.join(self.repo, "Modules", "Tools_K.bas"),
                              "verbose": True})()
        out = io.StringIO()
        saved, sys.stdout = sys.stdout, out
        try:
            self.assertEqual(vbu.cmd_compare(args), 1)
        finally:
            sys.stdout = saved
        self.assertIn("B function zipfiles", out.getvalue())
        self.assertIn("A sub zipfiles", out.getvalue())


class RemovedProcs(Scratch):
    """manifest "removed": a procedure the repo dropped on purpose is no loss,
    unless the file still reaches it (vbu 1.20)."""

    MANIFEST = {"modules": {"Tools_M": {"removed": {"OldTest": "a test procedure"}}}}

    def setUp(self):
        super().setUp()
        repo_m = module_bytes("Tools_M", extra_comment=b"m").replace(b"' Version: 1.0", b"' Version: 1.1") \
            .replace(b'    Debug.Print "hi"', b'    Debug.Print "hello"')
        with io.open(os.path.join(self.repo, "Modules", "Tools_M.bas"), "wb") as f:
            f.write(crlf(repo_m))

    def plan_m(self, caller=None, manifest=None, extra=b""):
        file_m = with_proc(module_bytes("Tools_M", extra_comment=b"m"), "OldTest") + extra
        more = ("Caller", b'Attribute VB_Name = "Caller"\r\nOption Explicit\r\n' +
                crlf(caller)) if caller is not None else ()
        self.stage("Tools_M", crlf(file_m), *more)
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(),
                               self.MANIFEST if manifest is None else manifest, self.staging)
        return {i["component"]: i for i in plan["items"]}["Tools_M"], vbu.report_update(meta, plan)

    def test_removed_procedure_is_not_a_loss(self):
        it, report = self.plan_m()
        self.assertEqual(it["action"], "replace", it["reason"])
        self.assertIn("removed in the repo on purpose: OldTest (a test procedure)", it["reason"])
        self.assertIn("removed in the repo on purpose: OldTest", report)

    def test_without_the_entry_it_is_still_a_loss(self):
        it, _ = self.plan_m(manifest={"modules": {}})
        self.assertEqual(it["action"], "skip")
        self.assertIn("would lose procedures only the file has", it["reason"])

    def test_a_call_from_the_file_still_holds(self):
        for call in (b"    OldTest", b"    Call Tools_M.OldTest", b"    x = tools_m . oldtest"):
            with self.subTest(call=call):
                it, report = self.plan_m(b"Public Sub RunIt()\n" + call + b"\nEnd Sub\n")
                self.assertEqual(it["action"], "skip", it["reason"])
                self.assertIn("OldTest was removed in the repo on purpose (a test procedure), but the "
                              "file still calls it: Caller (code)", it["reason"])
                self.assertIn("move the file's calls off OldTest", report)

    def test_a_string_naming_it_still_holds(self):
        it, _ = self.plan_m(b'Public Sub RunIt()\n    Application.Run "Tools_M.OldTest"\nEnd Sub\n')
        self.assertEqual(it["action"], "skip")
        self.assertIn('Caller (in the string "Tools_M.OldTest")', it["reason"])

    def run_string(self, lit, manifest=None):
        return self.plan_m(b'Public Sub RunIt()\n    Application.Run ' + lit + b'\nEnd Sub\n',
                           manifest)[0]["action"]

    def test_whole_literal_forms_still_hold(self):
        for lit in (b'"OldTest"', b'" oldtest "', b'"Tools_M.OldTest"', b'"Book.dotm!Tools_M.OldTest"',
                    b'"\'Book.dotm\'!OldTest"', b'"Proj.Tools_M.OldTest"'):
            with self.subTest(lit=lit):
                self.assertEqual(self.run_string(lit), "skip")

    def test_former_name_qualifier_still_holds(self):
        m = {"modules": {"Tools_M": {"removed": {"OldTest": "x"}, "aliases": ["Old_M"]}}}
        self.assertEqual(self.run_string(b'"Old_M.OldTest"', m), "skip")

    def test_word_inside_a_longer_string_does_not_hold(self):
        for lit in (b'"Error setting OldTest mode: "', b'"Other.OldTest"', b'"OldTest2"'):
            with self.subTest(lit=lit):
                self.assertEqual(self.run_string(lit), "replace")

    def test_concatenated_name_is_not_caught(self):
        # documented limitation: a macro name built at run time is not seen
        self.assertEqual(self.run_string(b'"Tools_M." & "Old" & "Test"'), "replace")

    def test_names_proc(self):
        q = {"tools_m"}
        self.assertTrue(vbu.names_proc('"Book.xlsm!Tools_M.OldTest"', "OldTest", q))
        self.assertTrue(vbu.names_proc("\"'My Book.xlsm'!oldtest\"", "OldTest", q))
        self.assertFalse(vbu.names_proc('"Tools_X.OldTest"', "OldTest", q))
        self.assertFalse(vbu.names_proc('"a.b.Tools_M.OldTest"', "OldTest", q))

    def test_namesakes_and_other_objects_do_not_count(self):
        for caller in (b"Public Sub OldTest()\nEnd Sub\nPublic Sub RunIt()\n    OldTest\nEnd Sub\n",
                       b"Public Sub RunIt(o As Object)\n    o.OldTest\nEnd Sub\n",
                       b"Public Sub RunIt()\n    ' OldTest, in a comment\nEnd Sub\n",
                       b'Public Sub OldTest()\n    Const PROC_NAME As String = "OldTest"\nEnd Sub\n'):
            with self.subTest(caller=caller):
                it, _ = self.plan_m(caller)
                self.assertEqual(it["action"], "replace", it["reason"])

    def test_another_lost_procedure_still_holds(self):
        it, _ = self.plan_m(extra=b"'-------------------------------------------------------\n"
                                  b"' Sub: Kept\n' Purpose: x\n' Usage: Kept\n"
                                  b"'-------------------------------------------------------\n"
                                  b"Public Sub Kept()\nEnd Sub\n")
        self.assertEqual(it["action"], "skip")
        self.assertIn("only the file has: sub kept", it["reason"])
        self.assertNotIn("oldtest", it["reason"].lower())


class MovedProcTarget(Scratch):
    """An incoming module's "renamed" moves a procedure to another module: the
    update adds that module when the file lacks it (vbu 1.20)."""

    MANIFEST = {"modules": {"Tools_F": {"renamed": {"FileThere": "Tools_S.FileThere"}}}}

    def setUp(self):
        super().setUp()
        mods = os.path.join(self.repo, "Modules")
        repo_s = with_proc(module_bytes("Tools_S", extra_comment=b"s", proc="Other"), "FileThere",
                           b"    ThingT")
        repo_t = module_bytes("Tools_T", extra_comment=b"t", proc="ThingT")
        for n, d in (("Tools_S", repo_s), ("Tools_T", repo_t)):
            with io.open(os.path.join(mods, n + ".bas"), "wb") as f:
                f.write(crlf(d))
        self.repo_s = repo_s

    def plan_f(self, repo_f_body=b'    Debug.Print "hello"', manifest=None, *extra):
        repo_f = module_bytes("Tools_F", extra_comment=b"f").replace(b"' Version: 1.0", b"' Version: 1.1") \
            .replace(b'    Debug.Print "hi"', repo_f_body)
        with io.open(os.path.join(self.repo, "Modules", "Tools_F.bas"), "wb") as f:
            f.write(crlf(repo_f))
        file_f = with_proc(module_bytes("Tools_F", extra_comment=b"f"), "FileThere")
        self.stage("Tools_F", crlf(file_f), *extra)
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(),
                               self.MANIFEST if manifest is None else manifest, self.staging)
        return plan, vbu.report_update(meta, plan)

    def test_moved_to_module_is_added_with_its_dependencies(self):
        plan, report = self.plan_f()
        self.assertEqual(plan["items"][0]["action"], "replace", plan["items"][0]["reason"])
        adds = {a["repo"]: a["because"] for a in plan["add"]}
        self.assertEqual(adds["Tools_S"], "Tools_F moved FileThere there")
        self.assertEqual(adds["Tools_T"], "Tools_S uses thingt")
        self.assertIn("[ADD ] Tools_S", report)

    def test_module_the_file_has_is_not_added(self):
        plan, _ = self.plan_f(b'    Debug.Print "hello"', None,
                              "Tools_S", crlf(self.repo_s), "Tools_T",
                              crlf(module_bytes("Tools_T", extra_comment=b"t", proc="ThingT")))
        self.assertEqual(plan["add"], [])

    def test_module_added_for_another_reason_is_added_once(self):
        plan, _ = self.plan_f(b"    Other")              # the incoming code calls Tools_S itself
        s = [a for a in plan["add"] if a["repo"] == "Tools_S"]
        self.assertEqual(len(s), 1)
        self.assertEqual(s[0]["because"], "Tools_F uses other")

    def test_rename_within_the_module_adds_nothing(self):
        plan, _ = self.plan_f(b'    Debug.Print "hello"',
                              {"modules": {"Tools_F": {"renamed": {"FileThere": "Greet"}}}})
        self.assertEqual(plan["items"][0]["action"], "replace", plan["items"][0]["reason"])
        self.assertEqual(plan["add"], [])

    def kept_s(self, *procs):
        """A file copy of Tools_S that the update keeps: it has FileOnly, which
        the repo lacks, plus procs."""
        data = module_bytes("Tools_S", extra_comment=b"s", proc="Other")
        for p in procs + ("FileOnly",):
            data = with_proc(data, p, b"    ThingT" if p == "FileThere" else b"    Debug.Print 1")
        return crlf(data)

    def plan_with_caller(self, file_s):
        lines = ["Option Explicit", "Public Sub RunIt()", "    z = Tools_F.FileThere()", "End Sub"]
        code = "\r\n".join(lines)
        os.makedirs(os.path.join(self.staging, "codelines"))
        with io.open(os.path.join(self.staging, "codelines", "Caller.txt"), "wb") as f:
            f.write(code.encode("utf-8"))
        plan, report = self.plan_f(b'    Debug.Print "hello"', None, "Tools_S", file_s,
                                   "Tools_T", crlf(module_bytes("Tools_T", extra_comment=b"t", proc="ThingT")),
                                   "Caller", b'Attribute VB_Name = "Caller"\r\n' + code.encode())
        return {i["component"]: i for i in plan["items"]}, plan, report

    def test_kept_target_lacking_the_procedure_holds_the_mover(self):
        items, plan, report = self.plan_with_caller(self.kept_s())
        self.assertEqual(items["Tools_S"]["action"], "skip")
        f = items["Tools_F"]
        self.assertEqual(f["action"], "skip")
        self.assertTrue(f.get("held"))
        self.assertEqual(f["reason"], "needs Tools_S.FileThere, which the file's own Tools_S lacks - "
                                      "update or back up Tools_S first")
        self.assertEqual(plan["edits"], [])
        self.assertEqual(plan["add"], [])
        self.assertIn("| update or back up Tools_S first |", report)

    def test_kept_target_with_the_procedure_lets_it_in(self):
        items, plan, _ = self.plan_with_caller(self.kept_s("FileThere"))
        self.assertEqual(items["Tools_S"]["action"], "skip")
        self.assertEqual(items["Tools_F"]["action"], "replace", items["Tools_F"]["reason"])
        self.assertEqual([e["new"] for e in plan["edits"]], ["    z = Tools_S.FileThere()"])
        self.assertEqual(plan["add"], [])

    def test_target_being_replaced_lets_it_in(self):
        older_s = crlf(module_bytes("Tools_S", extra_comment=b"s", proc="Other"))   # repo adds FileThere
        items, plan, _ = self.plan_with_caller(older_s)
        self.assertEqual(items["Tools_S"]["action"], "replace", items["Tools_S"]["reason"])
        self.assertEqual(items["Tools_F"]["action"], "replace", items["Tools_F"]["reason"])
        self.assertEqual(plan["add"], [])

    def test_held_module_adds_nothing(self):
        plan, _ = self.plan_f(b'    Debug.Print "hello"', {"modules": {}})
        self.assertEqual(plan["items"][0]["action"], "skip")
        self.assertEqual(plan["add"], [])


class NameLimit(Scratch):
    """Component names: at most 24 characters; rename-staged fixes a long one."""

    LONG = "Tools_A_Name_Longer_Than_24"          # 27 characters

    def test_long_name_is_a_gap_and_24_is_allowed(self):
        d = tempfile.mkdtemp()
        try:
            for name, gap in ((self.LONG, True), ("Tools_Exactly_24_Charsxx", False)):
                p = os.path.join(d, name + ".bas")
                with io.open(p, "wb") as f:
                    f.write(crlf(module_bytes(name)))
                gaps = vbu.Component(p).doc_gaps()
                self.assertEqual(any("over the 24-character limit" in g for g in gaps), gap, (name, gaps))
        finally:
            shutil.rmtree(d)

    def test_rename_staged_then_backup_records_the_alias(self):
        self.stage(self.LONG, crlf(module_bytes(self.LONG, extra_comment=b"z", proc="OnlyZ")))
        with io.open(os.path.join(self.staging, "fingerprints.json"), "w", encoding="utf-8") as f:
            json.dump({self.LONG: "f00"}, f)
        args = type("A", (), {"staging": self.staging, "old": self.LONG, "new": "Tools_Short"})()
        self.assertEqual(vbu.cmd_rename_staged(args), 0)
        exp = os.path.join(self.staging, "export")
        self.assertTrue(os.path.exists(os.path.join(exp, "Tools_Short.bas")))
        self.assertFalse(os.path.exists(os.path.join(exp, self.LONG + ".bas")))
        c = vbu.Component(os.path.join(exp, "Tools_Short.bas"))
        self.assertEqual(c.name, "Tools_Short")
        self.run_backup()
        entry = vbu.load_manifest()["modules"]["Tools_Short"]
        self.assertIn(self.LONG, entry["aliases"])
        self.assertEqual(entry["seen"][0]["sha1"], "f00")          # the untouched fingerprint moved with it
        self.assertTrue(os.path.exists(os.path.join(self.repo, "Modules", "Tools_Short.bas")))

    def test_rename_staged_refuses_a_long_new_name(self):
        self.stage("Tools_Q", crlf(module_bytes("Tools_Q")))
        args = type("A", (), {"staging": self.staging, "old": "Tools_Q", "new": self.LONG})()
        self.assertEqual(vbu.cmd_rename_staged(args), 2)


class SplitDeprecatedModule(Scratch):
    """A deprecated module whose procedures moved to several modules (manifest
    "renamed" to different targets, "supersedes" under one of them): calls go
    to each procedure's own new module, and every target is added (vbu 1.32)."""

    REN = {"P1": "Tools_A.P1", "P2": "Tools_B.P2"}

    def plan(self, deprecated_procs=(), file_has_a=False, supersedes=True):
        mods = os.path.join(self.repo, "Modules")
        os.makedirs(os.path.join(mods, "Deprecated"))
        a = module_bytes("Tools_A", extra_comment=b"a", proc="P1")
        b = module_bytes("Tools_B", extra_comment=b"b", proc="P2")
        for n, d in (("Tools_A", a), ("Tools_B", b)):
            with io.open(os.path.join(mods, n + ".bas"), "wb") as f:
                f.write(crlf(d))
        dep = module_bytes("Tools_U", extra_comment=b"u", proc="Keep").replace(
            b"' Version: 1.0", b"' Version: 4.0")
        for p in deprecated_procs:
            dep = with_proc(dep, p)
        with io.open(os.path.join(mods, "Deprecated", "Tools_U.bas"), "wb") as f:
            f.write(crlf(dep))
        file_u = with_proc(with_proc(module_bytes("Tools_U", extra_comment=b"u", proc="Keep"), "P1"), "P2")
        code = "\r\n".join(["Option Explicit", "Public Sub RunIt()", "    Tools_U.P1",
                            "    P2", "    Tools_U.P2", "End Sub"])
        os.makedirs(os.path.join(self.staging, "codelines"))
        with io.open(os.path.join(self.staging, "codelines", "Caller.txt"), "wb") as f:
            f.write(code.encode())
        extra = ("Tools_A", crlf(a)) if file_has_a else ()
        self.stage("Tools_U", crlf(file_u), "Caller", b'Attribute VB_Name = "Caller"\r\n' + code.encode(),
                   *extra)
        manifest = {"modules": {"Tools_U": {"renamed": self.REN}}}
        if supersedes:
            manifest["modules"]["Tools_A"] = {"supersedes": {"Tools_U": {}}}
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(), manifest, self.staging)
        return {i["component"]: i for i in plan["items"]}, plan

    def check_calls(self, plan):
        new = {e["line"]: e["new"].strip() for e in plan["edits"] if e["component"] == "Caller"}
        self.assertEqual(new, {3: "Tools_A.P1", 5: "Tools_B.P2"})

    def test_emptied_deprecated_copy_is_replaced_by_its_successor(self):
        items, plan = self.plan()
        self.assertEqual(items["Tools_U"]["action"], "replace")
        self.assertEqual(items["Tools_U"]["repo"], "Tools_A")
        self.assertEqual([(x["repo"], x["because"]) for x in plan["add"]],
                         [("Tools_B", "Tools_U moved P2 there")])
        self.check_calls(plan)

    def test_deprecated_copy_keeping_the_code_still_moves(self):
        items, plan = self.plan(deprecated_procs=("P1", "P2"))
        self.assertEqual(items["Tools_U"]["repo"], "Tools_A")
        self.assertEqual([x["repo"] for x in plan["add"]], ["Tools_B"])
        self.check_calls(plan)

    def test_removed_when_the_file_has_the_successor_still_moves(self):
        items, plan = self.plan(file_has_a=True)
        self.assertEqual(items["Tools_U"]["action"], "remove")
        self.assertEqual([x["repo"] for x in plan["add"]], ["Tools_B"])
        self.check_calls(plan)

    def test_moves_without_supersedes(self):
        items, plan = self.plan(supersedes=False)
        self.assertEqual(sorted(x["repo"] for x in plan["add"]), ["Tools_A", "Tools_B"])
        self.check_calls(plan)



class HostPrefix(unittest.TestCase):
    """Tools_<Xl|Wd|Ac|Pp>_<Name> for a Tools_ module with a single host."""

    def gaps(self, name, host, folder=""):
        d = tempfile.mkdtemp()
        try:
            where = os.path.join(d, folder) if folder else d
            os.makedirs(where, exist_ok=True)
            p = os.path.join(where, name + ".bas")
            with io.open(p, "wb") as f:
                f.write(crlf(module_bytes(name).replace(b"'   - Host: Any", b"'   - Host: " + host.encode())))
            return [g for g in vbu.Component(p).doc_gaps() if "Tools_" in g and ("named" in g or "says" in g)]
        finally:
            shutil.rmtree(d)

    def test_single_host_needs_its_code(self):
        self.assertTrue(self.gaps("Tools_Thing", "Word"))
        self.assertFalse(self.gaps("Tools_Wd_Thing", "Word"))
        self.assertFalse(self.gaps("Tools_Xl_Thing", "Excel (xlWait)"))
        self.assertTrue(self.gaps("Tools_Thing", "Outlook"))
        self.assertFalse(self.gaps("Tools_Ol_Thing", "Outlook"))

    def test_code_must_match_the_host(self):
        self.assertTrue(self.gaps("Tools_Xl_Thing", "Word"))
        self.assertTrue(self.gaps("Tools_Pp_Thing", "Any"))

    def test_any_and_deprecated_are_free(self):
        self.assertFalse(self.gaps("Tools_Thing", "Any (Excel, Word)"))
        self.assertFalse(self.gaps("Tools_Thing", "Word", folder="Deprecated"))


class Boilerplate(unittest.TestCase):
    """A shared private LogIt is no evidence that two modules are one."""

    LOGIT = (b"Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)\n"
             b"    Debug.Print Text\nEnd Sub\n")

    def comp(self, d, name, proc):
        p = os.path.join(d, name + ".bas")
        with io.open(p, "wb") as f:
            f.write(crlf(module_bytes(name, extra_comment=b"x", proc=proc) + self.LOGIT))
        return vbu.Component(p)

    def test_shared_logit_alone_is_no_match(self):
        d = tempfile.mkdtemp()
        try:
            a = self.comp(d, "Tools_A", "Alpha")
            b = self.comp(d, "Tools_B", "Beta")
            self.assertEqual(vbu.similarity(a, b), (0.0, 0))
            self.assertEqual(vbu.match_component(a, {"Tools_B": b}, {})["how"], "none")
        finally:
            shutil.rmtree(d)

    def test_shared_real_procedure_still_counts(self):
        d = tempfile.mkdtemp()
        try:
            a = self.comp(d, "Tools_A", "Alpha")
            b = self.comp(d, "Tools_B", "Alpha")
            self.assertGreater(vbu.similarity(a, b)[0], 0.0)
        finally:
            shutil.rmtree(d)


class Verdicts(Scratch):
    """manifest "verdicts": a copy a review declined is known by its fingerprint."""

    def setUp(self):
        super().setUp()
        repo_v = with_proc(module_bytes("Tools_V", extra_comment=b"v"), "Extra",
                           b"    Debug.Print 3").replace(b"' Version: 1.0", b"' Version: 1.1")
        with io.open(os.path.join(self.repo, "Modules", "Tools_V.bas"), "wb") as f:
            f.write(crlf(repo_v))
        # the file's copy: no version, Extra differs - a conflict in both modes
        self.file_v = with_proc(module_bytes("Tools_V", extra_comment=b"v"), "Extra",
                                b"    Debug.Print 2").replace(b"' Version: 1.0\n", b"")
        self.stage("Tools_V", crlf(self.file_v))
        meta, comps = vbu.load_staging(self.staging)
        self.fp = vbu.fingerprint(comps[0])

    def manifest(self, verdict, sha1=None):
        return {"modules": {"Tools_V": {"verdicts": [
            {"sha1": sha1 or self.fp, "verdict": verdict, "repo_version": "1.1",
             "date": "26-10-08", "from": "Book.xlsm", "reason": "find/replace damage"}]}}}

    def backup(self, manifest):
        meta, comps = vbu.load_staging(self.staging)
        items = vbu.plan_backup(meta, comps, vbu.repo_components(), manifest, [])
        return meta, {i["component"]: i for i in items}

    def update(self, manifest):
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(), manifest, self.staging)
        return {i["component"]: i for i in plan["items"]}

    def test_recorded_verdict_suppresses_the_conflict(self):
        self.assertEqual(self.backup({"modules": {}})[1]["Tools_V"]["action"], "conflict")
        meta, items = self.backup(self.manifest("damaged"))
        it = items["Tools_V"]
        self.assertEqual(it["action"], "judged")
        self.assertIn("judged a damaged copy of Tools_V on 26-10-08 (find/replace damage",
                      it["reason"])
        report = vbu.report_backup(meta, list(items.values()))
        self.assertIn("[judg] Tools_V", report)
        self.assertNotIn("Decisions needed", report)

    def test_judged_copy_is_not_parked(self):
        with io.open(vbu.MANIFEST, "w", encoding="utf-8") as f:
            json.dump(self.manifest("older"), f)
        self.run_backup()
        self.assertFalse(os.path.exists(os.path.join(self.repo, "_conflicts")))

    def test_verdict_found_when_the_copy_maps_to_no_module(self):
        # no repo module to match, the verdict under another: the fingerprint finds it
        os.remove(os.path.join(self.repo, "Modules", "Tools_V.bas"))
        m = self.manifest("project-fork")
        m["modules"] = {"Tools_Other": m["modules"]["Tools_V"]}
        self.assertEqual(self.backup({"modules": {}})[1]["Tools_V"]["action"], "needs-docs")
        self.assertEqual(self.backup(m)[1]["Tools_V"]["action"], "judged")

    def test_different_fingerprint_still_conflicts(self):
        it = self.backup(self.manifest("damaged", sha1="0" * 40))[1]["Tools_V"]
        self.assertEqual(it["action"], "conflict")
        self.assertEqual(self.update(self.manifest("older", sha1="0" * 40))["Tools_V"]["action"],
                         "conflict")

    def test_update_replaces_older_and_damaged(self):
        for verdict in ("older", "damaged"):
            with self.subTest(verdict=verdict):
                it = self.update(self.manifest(verdict))["Tools_V"]
                self.assertEqual(it["action"], "replace", it)
                self.assertIn("this exact copy was judged", it["reason"])

    def test_update_holds_a_project_fork(self):
        it = self.update(self.manifest("project-fork"))["Tools_V"]
        self.assertEqual(it["action"], "judged")
        self.assertIn("never replaced automatically", it["reason"])

    def test_update_holds_judged_copy_with_procedures_only_it_has(self):
        self.stage("Tools_V", crlf(with_proc(self.file_v, "FileOnly")))
        meta, comps = vbu.load_staging(self.staging)
        self.fp = vbu.fingerprint(comps[0])
        it = self.update(self.manifest("older"))["Tools_V"]
        self.assertEqual(it["action"], "skip")
        self.assertIn("may still call: FileOnly", it["reason"])

    def test_verdict_command_writes_the_entry(self):
        with io.open(os.path.join(self.staging, "fingerprints.json"), "w", encoding="utf-8") as f:
            json.dump({"Tools_V": "abc123"}, f)               # the untouched copy, not the export
        args = type("A", (), {"staging": self.staging, "component": "Tools_V",
                              "verdict": "damaged", "reason": "find/replace damage",
                              "module": None, "date": "26-10-08"})()
        self.assertEqual(vbu.cmd_verdict(args), 0)
        self.assertEqual(vbu.cmd_verdict(args), 0)              # again: replaced, not doubled
        v = vbu.load_manifest()["modules"]["Tools_V"]["verdicts"]
        self.assertEqual(v, [{"sha1": "abc123", "verdict": "damaged", "repo_version": "1.1",
                              "date": "26-10-08", "from": "Book.xlsm",
                              "reason": "find/replace damage"}])

    def test_verdict_command_needs_a_module_when_the_match_is_unclear(self):
        os.remove(os.path.join(self.repo, "Modules", "Tools_V.bas"))
        with io.open(os.path.join(self.repo, "Modules", "Tools_W.bas"), "wb") as f:
            f.write(crlf(module_bytes("Tools_W", extra_comment=b"w", proc="Unrelated")))
        with io.open(os.path.join(self.staging, "fingerprints.json"), "w", encoding="utf-8") as f:
            json.dump({"Tools_V": self.fp}, f)
        args = type("A", (), {"staging": self.staging, "component": "Tools_V", "verdict": "older",
                              "reason": "x", "module": None, "date": None})()
        self.assertEqual(vbu.cmd_verdict(args), 2)
        self.assertFalse(os.path.exists(vbu.MANIFEST))
        args.module = "Tools_W"
        self.assertEqual(vbu.cmd_verdict(args), 0)
        self.assertEqual(vbu.load_manifest()["modules"]["Tools_W"]["verdicts"][0]["sha1"], self.fp)


class ProjectVerdicts(Scratch):
    """Top-level "verdicts": project code that only partly resembles a module."""

    def setUp(self):
        super().setUp()
        repo_v = with_proc(with_proc(module_bytes("Tools_V", extra_comment=b"v"), "Second"), "Third")
        with io.open(os.path.join(self.repo, "Modules", "Tools_V.bas"), "wb") as f:
            f.write(crlf(repo_v))
        # Greet in common, one procedure of its own: a partial match (38%)
        file_p = with_proc(module_bytes("ProjX", extra_comment=b"v"), "Mine")
        self.stage("ProjX", crlf(file_p))
        meta, comps = vbu.load_staging(self.staging)
        self.fp = vbu.fingerprint(comps[0])
        with io.open(os.path.join(self.staging, "fingerprints.json"), "w", encoding="utf-8") as f:
            json.dump({"ProjX": self.fp}, f)

    def items(self, manifest, mode):
        meta, comps = vbu.load_staging(self.staging)
        if mode == "backup":
            items = vbu.plan_backup(meta, comps, vbu.repo_components(), manifest, [])
        else:
            items = vbu.plan_update(meta, comps, vbu.repo_components(), manifest,
                                    self.staging)["items"]
        return {i["component"]: i for i in items}

    def record(self):
        args = type("A", (), {"staging": self.staging, "component": "ProjX", "verdict": "project",
                              "reason": "project class", "module": None, "date": "26-10-09"})()
        return vbu.cmd_verdict(args)

    def test_partial_match_is_a_conflict_without_a_verdict(self):
        self.assertEqual(self.items({"modules": {}}, "backup")["ProjX"]["action"], "conflict")

    def test_verdict_command_writes_the_top_level_entry(self):
        self.assertEqual(self.record(), 0)
        self.assertEqual(self.record(), 0)                      # again: replaced, not doubled
        m = vbu.load_manifest()
        self.assertEqual(m["verdicts"], [{"sha1": self.fp, "verdict": "project",
                                          "component": "ProjX", "date": "26-10-09",
                                          "from": "Book.xlsm", "reason": "project class"}])
        self.assertEqual(m.get("modules", {}), {})

    def test_project_verdict_refuses_a_module(self):
        args = type("A", (), {"staging": self.staging, "component": "ProjX", "verdict": "project",
                              "reason": "x", "module": "Tools_V", "date": None})()
        self.assertEqual(vbu.cmd_verdict(args), 2)
        self.assertFalse(os.path.exists(vbu.MANIFEST))

    def test_backup_judges_it_and_parks_nothing(self):
        self.record()
        it = self.items(vbu.load_manifest(), "backup")["ProjX"]
        self.assertEqual(it["action"], "judged")
        self.assertIn("judged project code, not a copy of any library module", it["reason"])
        self.run_backup()
        self.assertFalse(os.path.exists(os.path.join(self.repo, "_conflicts")))
        self.assertFalse(os.path.exists(os.path.join(self.repo, "Modules", "ProjX.bas")))

    def test_update_leaves_it_alone(self):
        self.assertEqual(self.items({"modules": {}}, "update")["ProjX"]["action"], "conflict")
        self.record()
        it = self.items(vbu.load_manifest(), "update")["ProjX"]
        self.assertEqual(it["action"], "judged")
        self.assertIn("never replaced automatically", it["reason"])


class MemberScope(unittest.TestCase):
    """vbu 1.21: a name the code declares blocks a member rewrite only where
    it is in scope - module-level, or in the procedure the line is in."""

    def run_it(self, lines):
        return vbu.rewrite_members(lines, [LOG_MEMBERS] + MSG_MEMBERS)

    def test_local_in_other_procedure_does_not_block(self):
        # A project's Globals_SearchHelpers: GetSearchRangeInfo's local Info
        src = ['Public Sub FindSearchRange()',
               '    WriteLog Info, MODULE_NAME, "FindSearchRange", "start"',
               'End Sub',
               'Public Function GetSearchRangeInfo() As String',
               '    Dim Info As String',
               '    Info = "Search Range: "',
               '    GetSearchRangeInfo = Info',
               'End Function',
               'Private Sub Later()',
               '    WriteLog Info, MODULE_NAME, "Later", "end"',
               'End Sub']
        out, notes = self.run_it(src)
        self.assertEqual(out[1], '    WriteLog llInfo, MODULE_NAME, "FindSearchRange", "start"')
        self.assertEqual(out[9], '    WriteLog llInfo, MODULE_NAME, "Later", "end"')
        self.assertEqual(out[3:8], src[3:8])       # the local stays a local
        self.assertEqual(notes, [])

    def test_parameter_in_other_procedure_does_not_block(self):
        # A project's Docs_Planning: a parameter Success in one procedure, a
        # Display style Success on a continuation line in another
        src = ['Private Sub CleanupUploadEnvironment(ByVal originalPath As String, _',
               '    ByVal Success As Boolean)',
               '    WriteLog Info, MODULE_NAME, "C", "success=" & Success',
               'End Sub',
               'Private Sub DisplayUploadResults()',
               '    Response = frmMsgBox.Display( _',
               '        Array("done"), _',
               '        Array("OK", "Close"), _',
               '        Success, _',
               '        Links:=Array(""))',
               'End Sub']
        out, notes = self.run_it(src)
        self.assertEqual(out[2], '    WriteLog llInfo, MODULE_NAME, "C", "success=" & Success')
        self.assertEqual(out[8], '        SuccessIcon, _')
        self.assertEqual(notes, [])

    def test_local_in_same_procedure_blocks_and_is_reported(self):
        src = ['Sub P()',
               '    Dim Info As Long',
               '    WriteLog Info, MODULE_NAME, "P", "x"',
               'End Sub',
               'Sub Q()',
               '    WriteLog Info, MODULE_NAME, "Q", "x"',
               'End Sub']
        out, notes = self.run_it(src)
        self.assertEqual(out[2], src[2])
        self.assertEqual(out[5], '    WriteLog llInfo, MODULE_NAME, "Q", "x"')
        self.assertEqual([n[0] for n in notes], [2])
        self.assertIn("declared here", notes[0][1])

    def test_module_level_name_blocks_everywhere(self):
        src = ['Private Info As String',
               'Sub P()',
               '    WriteLog Info, MODULE_NAME, "P", "x"',
               'End Sub']
        out, notes = self.run_it(src)
        self.assertEqual(out, src)
        self.assertEqual([n[0] for n in notes], [2])

    def test_member_scopes(self):
        src = ['Option Explicit',
               'Private mA As Long, mB As String',
               'Public Enum Mode',
               '    Success = 1',
               'End Enum',
               'Private Type Pt',
               '    X As Long',
               'End Type',
               'Private Declare PtrSafe Function GetTick Lib "kernel32" () As Long',
               'Public Function F(ByVal a As Long, Optional b) As Long',
               '    Dim c As Long, d As Long',
               '    Static e',
               '    Const k As Long = 1',
               'End Function',
               'Sub G()',
               'End Sub']
        module, local = vbu.member_scopes(src)
        for n in ("ma", "mb", "mode", "success", "pt", "x", "gettick", "f", "g"):
            self.assertIn(n, module)
        self.assertEqual(local[11], frozenset({"a", "b", "c", "d", "e", "k"}))
        self.assertEqual(local[14], frozenset())
        self.assertEqual(local[1], frozenset())


class VarHelpId(unittest.TestCase):
    """vbu 1.21: the VBE's Attribute x.VB_VarHelpID lines are export noise."""

    def test_exported_equals_hand_written(self):
        d = tempfile.mkdtemp()
        try:
            head = (b'VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  \'True\nEND\n'
                    b'Attribute VB_Name = "Ev"\nAttribute VB_Exposed = False\nOption Explicit\n'
                    b'#If MSCOMCTL Then\nPrivate WithEvents mListView As MSComctlLib.ListView\n')
            tail = (b'#End If\nPrivate WithEvents mBox As MSForms.TextBox\n')
            exported = (head + b'Attribute mListView.VB_VarHelpID = -1\n' + tail +
                        b'Attribute mBox.VB_VarHelpID = -1\nSub X()\nEnd Sub\n')
            written = head + tail + b'Sub X()\nEnd Sub\n'
            paths = []
            for name, body in (("a", exported), ("b", written)):
                os.makedirs(os.path.join(d, name))
                path = os.path.join(d, name, "Ev.cls")
                with io.open(path, "wb") as f:
                    f.write(crlf(body))
                paths.append(path)
            a, b = vbu.Component(paths[0]), vbu.Component(paths[1])
            self.assertEqual(vbu.code_diff(a, b)["relation"], "identical")
            # ...but the fingerprint still reads them, as before 1.21, so a
            # verdict recorded on the exported copy keeps matching it
            self.assertNotEqual(vbu.fingerprint(a), vbu.fingerprint(b))
        finally:
            shutil.rmtree(d, ignore_errors=True)


CARRY_MANIFEST = {"modules": {
    "Tools_Log": {"members": {"LogLevel": {"renamed": {"Error": "llError", "Info": "llInfo"},
                                           "bare": ["WriteLog:1"]}}},
    "Tools_Utilities": {"renamed": {"RemoveWildCharacters": "UnescapeLineBreaks",
                                    "GetAsHTML": "Tools_Wd_Utilities.GetAsHTML"}},
    "Tools_Wd_DocProperties": {"aliases": ["Tools_DocProperties", "Old_DocProps"]}}}


class CarriedVerdicts(unittest.TestCase):
    """vbu 1.22: a verdict survives vbu's own rewrites of the judged copy."""

    ORIGINAL = ('Attribute VB_Name = "Styler"\n'
                'Option Explicit\n'
                'Private Const M As String = "llError is only text"\n'
                'Sub Paint()\n'
                '    WriteLog Error, "Styler", "Paint", "x"\n'
                '    s = RemoveWildCharacters(s)\n'
                '    h = Tools_Utilities.GetAsHTML(d)\n'
                '    v = Tools_DocProperties.GetDocProperty("a")\n'
                'End Sub\n')
    REWRITTEN = ('Attribute VB_Name = "Styler"\n'
                 'Option Explicit\n'
                 'Private Const M As String = "llError is only text"\n'
                 'Sub Paint()\n'
                 '    WriteLog llError, "Styler", "Paint", "x"\n'
                 '    s = UnescapeLineBreaks(s)\n'
                 '    h = Tools_Wd_Utilities.GetAsHTML(d)\n'
                 '    v = Tools_Wd_DocProperties.GetDocProperty("a")\n'
                 'End Sub\n')

    def setUp(self):
        self.d = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def comp(self, text, sub):
        os.makedirs(os.path.join(self.d, sub))
        path = os.path.join(self.d, sub, "Styler.bas")
        with io.open(path, "wb") as f:
            f.write(crlf(text.encode("cp1252")))
        return vbu.Component(path)

    def manifest(self):
        m = json.loads(json.dumps(CARRY_MANIFEST))
        m["verdicts"] = [{"sha1": vbu.fingerprint(self.comp(self.ORIGINAL, "orig")),
                          "verdict": "project", "component": "Styler", "date": "26-10-09"}]
        return m

    def test_reverse_renames(self):
        tokens, qualified, modules = vbu.reverse_renames(CARRY_MANIFEST)
        self.assertEqual(tokens["llerror"], "error")
        self.assertEqual(tokens["unescapelinebreaks"], "removewildcharacters")
        self.assertNotIn("getashtml", tokens)            # moved, same name
        self.assertEqual(qualified["tools_wd_utilities.getashtml"], "tools_utilities.getashtml")
        self.assertEqual(modules["tools_wd_docproperties"], ["tools_docproperties", "old_docprops"])

    def test_original_found_not_carried(self):
        m = self.manifest()
        _, v, carried = vbu.find_verdict_carried(m, self.comp(self.ORIGINAL, "a"))
        self.assertEqual(v["verdict"], "project")
        self.assertFalse(carried)

    def test_rewritten_copy_carried(self):
        m = self.manifest()
        c = self.comp(self.REWRITTEN, "b")
        self.assertEqual(vbu.find_verdict(m, vbu.fingerprint(c)), (None, None))
        _, v, carried = vbu.find_verdict_carried(m, c)
        self.assertEqual(v["verdict"], "project")
        self.assertTrue(carried)
        self.assertIn("but for vbu's own renames", vbu.carried_text(None, v, carried))

    def test_hand_edited_copy_not_found(self):
        m = self.manifest()
        edited = self.REWRITTEN.replace('"x"', '"y"')
        self.assertEqual(vbu.find_verdict_carried(m, self.comp(edited, "c")), (None, None, False))

    def test_string_literal_not_undone(self):
        # the judged copy said "llError" in a string; undoing it would break the match
        m = self.manifest()
        c = self.comp(self.REWRITTEN, "e")
        self.assertTrue(vbu.find_verdict_carried(m, c)[2])
        changed = self.REWRITTEN.replace('"llError is only text"', '"Error is only text"')
        self.assertEqual(vbu.find_verdict_carried(m, self.comp(changed, "f")), (None, None, False))


class BannerName(unittest.TestCase):
    """vbu 1.23: a form says Form:, a class Class: - not only Module:."""

    def gaps(self, label, name="frmX", ext=".frm"):
        d = tempfile.mkdtemp()
        try:
            path = os.path.join(d, "frmX" + ext)
            head = ('Attribute VB_Name = "frmX"\nOption Explicit\n'
                    "'=======================================================\n")
            if label:
                head += "' %s: %s\n" % (label, name)
            head += ("' Purpose: test\n' Author: A\n' Version: 1.0\n' Platforms: Windows\n'\n"
                     "' Description:\n'   test\n'\n' Dependencies:\n'   None\n'\n"
                     "' Change Log:\n'   v1.0 - Original version (26-10-10)\n"
                     "'=======================================================\n")
            with io.open(path, "wb") as f:
                f.write(crlf(head.encode("ascii")))
            return [g for g in vbu.Component(path).doc_gaps() if "banner" in g]
        finally:
            shutil.rmtree(d, ignore_errors=True)

    def test_each_label_accepted(self):
        for label in ("Module", "Class", "Form", "Class Module", "UserForm"):
            self.assertEqual(self.gaps(label), [], label)

    def test_missing_name_line(self):
        self.assertEqual(self.gaps(None), ["banner lacks Module (or Class / Form)"])

    def test_form_naming_another_component(self):
        self.assertEqual(self.gaps("Form", name="frmY"),
                         ["banner Form: frmY does not match the module name frmX"])


class DeprecatedNotByContent(unittest.TestCase):
    """vbu 1.24: Modules/Deprecated/ is matched by name or alias, not content."""

    def comp(self, d, sub, name, procs):
        os.makedirs(os.path.join(d, sub), exist_ok=True)
        path = os.path.join(d, sub, name + ".bas")
        body = 'Attribute VB_Name = "%s"\nOption Explicit\n' % name
        for pn in procs:
            body += 'Public Sub %s()\n    x = %d\n    y = "%s"\nEnd Sub\n' % (pn, len(pn), pn)
        with io.open(path, "wb") as f:
            f.write(crlf(body.encode("ascii")))
        return vbu.Component(path)

    def setUp(self):
        self.d = tempfile.mkdtemp()
        procs = ["Boost", "EndAll", "PrintTimer", "EnableDebugMode", "DisableDebugMode"]
        self.live = self.comp(self.d, "live", "Tools_Boost", procs)
        self.old = self.comp(self.d, "old", "Tools_Xl_Boost", procs)
        self.old.deprecated = True
        self.live.deprecated = False
        self.repo = {"Tools_Boost": self.live, "Tools_Xl_Boost": self.old}
        self.file = self.comp(self.d, "file", "Tools_WordBoost", procs)

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def test_content_match_ignores_deprecated(self):
        m = vbu.match_component(self.file, self.repo, {})
        self.assertEqual((m["how"], m["repo"]), ("content", "Tools_Boost"))

    def test_without_the_rule_it_would_be_ambiguous(self):
        self.old.deprecated = False
        self.assertEqual(vbu.match_component(self.file, self.repo, {})["how"], "ambiguous")

    def test_deprecated_still_found_by_name_and_alias(self):
        same = self.comp(self.d, "f2", "Tools_Xl_Boost", ["Boost"])
        self.assertEqual(vbu.match_component(same, self.repo, {})["repo"], "Tools_Xl_Boost")
        old_name = self.comp(self.d, "f3", "BoostModule", ["Boost"])
        m = vbu.match_component(old_name, self.repo, {"boostmodule": "Tools_Xl_Boost"})
        self.assertEqual((m["how"], m["repo"]), ("alias", "Tools_Xl_Boost"))


def logged(name, versions, story=None, extra=""):
    """A module whose Change Log has an entry per version, newest first;
    story: {version: [extra lines]} under that entry."""
    story = story or {}
    out = ['Attribute VB_Name = "%s"' % name, "Option Explicit",
           "'=======================================================",
           "' Module: %s" % name, "' Version: %s" % versions[0], "'", "' Change Log:"]
    for v in versions:
        out.append("'   v%s - 26-10-%02d" % (v, 1 + len(out) % 28))
        out.append("'       * Change %s%s" % (v, extra))
        out += story.get(v, [])
    out += ["'=======================================================", "",
            "Public Sub Foo()", "End Sub", ""]
    return "\r\n".join(out)


class ChangelogArchive(unittest.TestCase):
    """vbu 1.27: the header keeps the newest LOG_KEEP entries, ChangeLogs/
    every entry in full."""

    VERS = ["2.%d" % i for i in range(12, -1, -1)]          # 13 entries

    def header_versions(self, text):
        lines = text.replace("\r\n", "\n").split("\n")
        return [v for v, _ in vbu.header_entries(lines, vbu.changelog_span(lines))[1]]

    def test_trims_header_and_archives_every_entry(self):
        text, arch, notes = vbu.archive_changelog(logged("Tools_T", self.VERS), "Tools_T")
        self.assertEqual(self.header_versions(text), self.VERS[:10])
        self.assertEqual([v for v, _ in vbu.parse_archive(arch)], self.VERS)
        self.assertIn(vbu.LOG_POINTER % "Tools_T", text.split("\r\n"))
        self.assertIn("header trimmed from 13 to 10 entries", notes)
        self.assertIn("v2.0 - 26-", arch)
        self.assertIn("    * Change 2.0", arch.split("\r\n"))
        # the code below the banner is untouched
        self.assertTrue(text.endswith("Public Sub Foo()\r\nEnd Sub\r\n"))

    def test_second_run_changes_nothing(self):
        text, arch, _ = vbu.archive_changelog(logged("Tools_T", self.VERS), "Tools_T")
        text2, arch2, notes = vbu.archive_changelog(text, "Tools_T", arch)
        self.assertEqual((text2, arch2, notes), (text, arch, []))

    def test_deeper_line_starting_with_a_version_is_not_an_entry(self):
        story = {"2.11": ["'         v2.4's m_Creating / m_Pending, no change."]}
        src = logged("Tools_T", ["2.12", "2.11", "2.4"], story)
        self.assertEqual(self.header_versions(src), ["2.12", "2.11", "2.4"])
        _, arch, _ = vbu.archive_changelog(src, "Tools_T")
        self.assertIn("      v2.4's m_Creating / m_Pending, no change.", arch.split("\r\n"))

    def test_archive_wording_is_kept(self):
        _, arch, _ = vbu.archive_changelog(logged("Tools_T", ["1.1", "1.0"]), "Tools_T")
        arch = arch.replace("    * Change 1.0", "    * Change 1.0, and the long story of why")
        _, arch2, notes = vbu.archive_changelog(logged("Tools_T", ["1.2", "1.1", "1.0"]),
                                                "Tools_T", arch)
        self.assertIn("the long story of why", arch2)
        self.assertEqual(notes, ["archived v1.2", "pointer line added"])
        self.assertEqual([v for v, _ in vbu.parse_archive(arch2)], ["1.2", "1.1", "1.0"])

    def test_repo_header_wording_wins(self):
        repo = logged("Tools_T", ["1.1", "1.0"], extra=" (short)")
        incoming = logged("Tools_T", ["1.2", "1.1", "1.0"], extra=" with the old long wording")
        text, _, _ = vbu.archive_changelog(incoming, "Tools_T", None, repo)
        self.assertIn("* Change 1.2 with the old long wording", text)
        self.assertIn("* Change 1.1 (short)", text)
        self.assertNotIn("* Change 1.1 with", text)

    def test_version_named_twice_is_left_alone(self):
        src = logged("Tools_T", ["1.1", "1.1", "1.0"])
        text, arch, notes = vbu.archive_changelog(src, "Tools_T")
        self.assertEqual((text, arch), (src, None))
        self.assertIn("more than once", notes[0])

    LICENCE = ["'", "' Engine licence:", "'   MIT License", "'", "'   Permission is hereby granted"]

    def test_section_after_the_log_is_not_archived(self):
        src = logged("Tools_T", self.VERS, {"2.0": self.LICENCE})
        text, arch, _ = vbu.archive_changelog(src, "Tools_T")
        self.assertEqual([v for v, _ in vbu.parse_archive(arch)], self.VERS)
        self.assertNotIn("licence", arch)
        self.assertNotIn("Permission", arch)
        # the header keeps the section, below the pointer line that closes the log
        self.assertEqual(self.header_versions(text), self.VERS[:10])
        self.assertIn("\r\n".join([vbu.LOG_POINTER % "Tools_T"] + self.LICENCE + ["'===="]), text)
        self.assertEqual(vbu.archive_changelog(text, "Tools_T", arch), (text, arch, []))

    def test_blank_line_between_entries_does_not_end_the_log(self):
        src = logged("Tools_T", ["1.1", "1.0"], {"1.1": ["'"]})
        self.assertEqual(self.header_versions(src), ["1.1", "1.0"])

    def test_log_flush_with_its_heading_runs_to_the_banner_rule(self):
        src = logged("Tools_T", ["1.1", "1.0"], {"1.1": ["' Note: still about 1.1"]})
        src = src.replace("'   v1.", "' v1.")
        self.assertEqual(self.header_versions(src), ["1.1", "1.0"])
        _, arch, _ = vbu.archive_changelog(src, "Tools_T")
        self.assertIn("Note: still about 1.1", arch.split("\r\n"))

    def test_no_change_log(self):
        src = 'Attribute VB_Name = "X"\r\nPublic Sub Foo()\r\nEnd Sub\r\n'
        self.assertEqual(vbu.archive_changelog(src, "X")[:2], (src, None))


class ChangelogPointerNotes(Scratch):
    """vbu 1.44: a pointer-line repair is a note, so the changelog check never
    prints "in order" for a module it fails (CI run 44429383304)."""

    def settled(self):
        text, arch, _ = vbu.archive_changelog(logged("Tools_T", ["1.1", "1.0"]), "Tools_T")
        return text, arch

    def test_missing_pointer_is_named(self):
        text, arch = self.settled()
        bare = text.replace(vbu.LOG_POINTER % "Tools_T" + "\r\n", "")
        self.assertNotEqual(bare, text)
        new, _, notes = vbu.archive_changelog(bare, "Tools_T", arch)
        self.assertEqual((new, notes), (text, ["pointer line added"]))

    def test_reworded_pointer_is_named(self):
        text, arch = self.settled()
        other = text.replace("ChangeLogs/Tools_T.txt", "ChangeLogs/Tools_Old.txt")
        new, _, notes = vbu.archive_changelog(other, "Tools_T", arch)
        self.assertEqual((new, notes), (text, ["pointer line reworded"]))

    def test_duplicate_pointer_is_named(self):
        text, arch = self.settled()
        ptr = vbu.LOG_POINTER % "Tools_T" + "\r\n"
        new, _, notes = vbu.archive_changelog(text.replace(ptr, ptr + ptr), "Tools_T", arch)
        self.assertEqual((new, notes), (text, ["pointer line kept once (was 2)"]))

    def test_misplaced_pointer_is_named(self):
        text, arch = self.settled()
        ptr = vbu.LOG_POINTER % "Tools_T" + "\r\n"
        moved = text.replace(ptr, "").replace("' Change Log:\r\n", "' Change Log:\r\n" + ptr)
        self.assertNotEqual(moved, text)
        new, _, notes = vbu.archive_changelog(moved, "Tools_T", arch)
        self.assertEqual((new, notes), (text, ["pointer line moved to the end of the Change Log"]))

    def run_check(self):
        out = io.StringIO()
        saved, sys.stdout = sys.stdout, out
        try:
            rc = vbu.cmd_changelog(argparse.Namespace(names=None, write=False))
        finally:
            sys.stdout = saved
        return rc, out.getvalue()

    def write_module(self, text):
        with io.open(os.path.join(self.repo, "Modules", "Tools_T.bas"), "wb") as f:
            f.write(text.encode("cp1252"))

    def test_check_names_the_module_it_fails(self):
        text, arch = self.settled()
        os.makedirs(vbu.CHANGELOGS)
        vbu.write_archive("Tools_T", arch)
        self.write_module(text)
        self.assertEqual(self.run_check(), (0, "%-24s in order\n" % "Tools_T"))
        self.write_module(text.replace(vbu.LOG_POINTER % "Tools_T" + "\r\n", ""))
        rc, out = self.run_check()
        self.assertEqual(rc, 1)
        self.assertEqual(out, "%-24s pointer line added\n" % "Tools_T")


class ChangelogGrownEntry(Scratch):
    """vbu 1.53: a point added to an entry after it was archived is named."""

    FIRST = ["'       * A reset connection is logged with its own error"]
    LATER = ["'       * An address that is not found and a timeout are",
             "'         logged by their own reason"]

    def modules(self, archived, header):
        """(module text, archive): the archive made from one story, the header from another."""
        make = lambda extra: logged("Tools_T", ["1.1", "1.0"], {"1.1": extra})
        _, arch, _ = vbu.archive_changelog(make(archived), "Tools_T")
        text, same, notes = vbu.archive_changelog(make(header), "Tools_T", arch)
        self.assertEqual(same, arch)
        return text, arch

    def check(self, text, arch, write=False):
        os.makedirs(vbu.CHANGELOGS, exist_ok=True)
        vbu.write_archive("Tools_T", arch)
        with io.open(os.path.join(self.repo, "Modules", "Tools_T.bas"), "wb") as f:
            f.write(text.encode("cp1252"))
        out = io.StringIO()
        saved, sys.stdout = sys.stdout, out
        try:
            rc = vbu.cmd_changelog(argparse.Namespace(names=None, write=write))
        finally:
            sys.stdout = saved
        self.assertEqual(vbu.read_archive("Tools_T"), arch)
        return rc, out.getvalue()

    def test_point_added_later_fails_the_check(self):
        rc, out = self.check(*self.modules(self.FIRST, self.FIRST + self.LATER))
        self.assertEqual(rc, 1)
        self.assertIn("v1.1 has a point ChangeLogs/Tools_T.txt lacks, add it there by hand: "
                      "An address that is not found", out)
        self.assertNotIn("in order", out)
        self.assertNotIn("A reset connection", out)

    def test_write_reports_it_too(self):
        rc, out = self.check(*self.modules(self.FIRST, self.FIRST + self.LATER), write=True)
        self.assertEqual(rc, 1)
        self.assertIn("by hand", out)
        self.assertIn("0 module(s) written", out)

    def test_same_points_are_in_order(self):
        both = self.FIRST + self.LATER
        self.assertEqual(self.check(*self.modules(both, both)), (0, "%-24s in order\n" % "Tools_T"))

    def test_archive_with_fewer_points_but_the_same_words_is_in_order(self):
        # as Tools_Boost 1.0: two points in the header, one long one in the archive
        one = ["'       * A reset connection is logged with its own error; an address that",
               "'         is not found and a timeout are logged by their own reason"]
        self.assertEqual(self.check(*self.modules(one, self.FIRST + self.LATER))[0], 0)

    def test_reworded_point_is_in_order(self):
        # the archive's full wording shares few words with the short one
        story = ["'       * Fault cured: see lab notes for whole measurement"]
        self.assertEqual(self.check(*self.modules(story, self.FIRST))[0], 0)

    def test_module_without_archive_entry_is_not_named_twice(self):
        text = logged("Tools_T", ["1.1", "1.0"])
        self.assertEqual(vbu.grown_entries(text, None), [])
        self.assertEqual(vbu.grown_entries(text, "v0.9 - 26-01-01\r\n    * Old\r\n"), [])


class ChangelogBackup(Scratch):
    """apply-backup archives the incoming Change Log and keeps bytes cp1252
    does not define."""

    def test_backup_writes_archive_and_trims(self):
        vers = ["1.%d" % i for i in range(11, -1, -1)]               # 12 entries
        log = b"".join(b"'   v" + v.encode() + b" - 26-10-01\n'       * Change \x81\n" for v in vers)
        data = module_bytes("Tools_Jp").replace(b"' Version: 1.0", b"' Version: 1.11").replace(
            b"'   v1.0 - Original version (26-09-24)\n", log)
        self.stage("Tools_Jp", data)
        self.run_backup()
        with io.open(os.path.join(self.repo, "Modules", "Tools_Jp.bas"), "rb") as f:
            out = f.read().decode("latin-1")
        with io.open(os.path.join(self.repo, "ChangeLogs", "Tools_Jp.txt"), "rb") as f:
            arch = f.read()
        self.assertNotIn("v1.1 - ", out)
        self.assertIn("v1.2 - ", out)
        self.assertEqual(arch.count(b"\x81"), 12)
        self.assertEqual(out.count("\x81"), data.count(b"\x81") - 2)
        self.assertIn(b"v1.0 - ", arch)
        self.assertFalse(os.path.exists(os.path.join(self.repo, "ChangeLogs", "Tools_Jp.txt.tmp")))


class ReadmeCheck(Scratch):
    """vbu 1.52: readme --check fails when README.md is not what readme writes."""

    def setUp(self):
        Scratch.setUp(self)
        self.readme = os.path.join(self.repo, "README.md")
        self.module("Tools_T", "1.0")
        self.assertEqual(self.run_readme(), (0, ""))

    def module(self, name, version, purpose=b"Test module"):
        data = module_bytes(name).replace(b"' Version: 1.0", b"' Version: " + version.encode())
        data = data.replace(b"Purpose: Test module", b"Purpose: " + purpose)
        with io.open(os.path.join(self.repo, "Modules", name + ".bas"), "wb") as f:
            f.write(data)

    def run_readme(self, *args):
        # an ASCII console: a line it cannot print must not stop the check
        out = io.TextIOWrapper(io.BytesIO(), encoding="ascii", newline="\n")
        saved, sys.stdout = sys.stdout, out
        try:
            rc = vbu.main(["vbu", "readme"] + list(args))
        finally:
            sys.stdout = saved
        out.flush()
        return rc, out.buffer.getvalue().decode("ascii")

    def read(self):
        with io.open(self.readme, "rb") as f:
            return f.read()

    def assert_stale(self, *lines):
        """It fails, prints exactly these +/- lines, and leaves the file alone."""
        before = self.read()
        rc, out = self.run_readme("--check")
        self.assertEqual(rc, 1)
        got = [l[2:] for l in out.split("\n") if l.startswith(("  -", "  +"))]
        self.assertEqual([l.split(" | ")[0] + " " + l.split(" | ")[2] if " | " in l else l
                          for l in got], list(lines))
        self.assertEqual(self.read(), before)

    def test_passes_on_what_readme_wrote(self):
        self.assertEqual(self.run_readme("--check"), (0, "README.md is up to date\n"))

    def test_line_endings_are_not_compared(self):
        self.assertIn(b"\r\n", self.read())
        with io.open(self.readme, "wb") as f:
            f.write(vbu.readme_text().encode("utf-8"))
        self.assertEqual(self.run_readme("--check")[0], 0)

    def test_stale_version_fails_and_readme_fixes_it(self):
        self.module("Tools_T", "1.1")
        self.assert_stale("-| `Tools_T` 1.0", "+| `Tools_T` 1.1")
        self.run_readme()
        self.assertEqual(self.run_readme("--check")[0], 0)

    def test_added_module_fails(self):
        self.module("Tools_U", "1.0")
        self.assert_stale("+| `Tools_U` 1.0")

    def test_changed_alias_fails(self):
        vbu.save_manifest({"modules": {"Tools_T": {"aliases": ["OldT"]}}})
        self.assert_stale("-| `Tools_T` 1.0", "+| `Tools_T` 1.0")

    def test_line_only_in_the_readme_fails(self):
        body = self.read().replace(b"### Deprecated\r\n", b"### Deprecated\r\nBy hand\r\n")
        with io.open(self.readme, "wb") as f:
            f.write(body)
        self.assert_stale("-By hand")

    def test_no_readme_fails(self):
        os.remove(self.readme)
        rc, out = self.run_readme("--check")
        self.assertEqual(rc, 1)
        self.assertFalse(os.path.exists(self.readme))

    def test_non_ascii_line_is_printed_escaped(self):
        self.module("Tools_T", "1.0", b"Caf\xe9")
        rc, out = self.run_readme("--check")
        self.assertEqual(rc, 1)
        self.assertIn("Caf\\xe9", out)


def sig_proc(header):
    """A Proc for a header line, as Component parses it."""
    m = vbu.PROC_RE.match(header)
    kind = " ".join(m.group(2).lower().split())
    return vbu.Proc(kind, m.group(3), (m.group(1) or "public").lower(), header, 0)


class SignatureChanges(Scratch):
    """vbu 1.29: a header change a caller can feel is a warning naming the
    callers, and a manifest "breaking" note is printed when crossed."""

    def test_signature_reads_header(self):
        sig = vbu.proc_signature(sig_proc(
            'Public Function F(ByVal A As String, b, Optional ByRef C() As Long, '
            'Optional ByVal D As String = "x, y", ParamArray E() As Variant) As String()'))
        self.assertEqual(sig["kind"], "function")
        self.assertEqual(sig["returns"], "string()")
        self.assertEqual([p["name"] for p in sig["params"]], ["A", "b", "C", "D", "E"])
        self.assertEqual([p["type"] for p in sig["params"]],
                         ["string", "variant", "long()", "string", "variant()"])
        self.assertEqual([p["optional"] for p in sig["params"]], [False, False, True, True, True])
        self.assertEqual([p["byval"] for p in sig["params"]], [True, False, False, True, False])

    def test_untyped_is_variant(self):
        self.assertEqual(vbu.proc_signature(sig_proc("Function F(x)"))["returns"], "variant")
        self.assertIsNone(vbu.proc_signature(sig_proc("Public Sub S(x)"))["returns"])
        self.assertEqual(vbu.signature_changes(sig_proc("Function F(x)"),
                                               sig_proc("Function F(x As Variant) As Variant")), [])

    def test_display_3_to_4(self):
        old = sig_proc("Public Function Display(ByVal Prompt As String, Optional ByVal Title As String, "
                       "Optional ByVal Default As String, Optional ByVal PasswordMode As Variant, "
                       "Optional ByVal CanceledStr As String = INPUT_CANCELED, "
                       "Optional ByVal Prompt2 As String = \"\", Optional ByVal URL As String) As String")
        new = sig_proc("Public Function Display(ByVal Prompt As String, Optional ByVal Title As String, "
                       "Optional ByVal Default As String, Optional ByVal PasswordMode As Variant, "
                       "Optional ByVal Prompt2 As String, Optional ByVal URL As String) As Variant")
        self.assertEqual(vbu.signature_changes(old, new),
                         ["returns variant (was string)", "parameter CanceledStr removed",
                          "position changed (a caller passing by position): Prompt2 6 -> 5, URL 7 -> 6"])

    def test_each_change(self):
        ch = vbu.signature_changes
        self.assertEqual(ch(sig_proc("Sub S()"), sig_proc("Function S() As Long")),
                         ["is a Function now (was a Sub)"])
        self.assertEqual(ch(sig_proc("Sub S(a)"), sig_proc("Sub S(a, b As Long)")),
                         ["new required parameter b"])
        self.assertEqual(ch(sig_proc("Sub S(a)"), sig_proc("Sub S(a, Optional b As Long)")), [])
        self.assertEqual(ch(sig_proc("Sub S(Optional a)"), sig_proc("Sub S(a)")),
                         ["a is no longer optional"])
        self.assertEqual(ch(sig_proc("Sub S(a As Long)"), sig_proc("Sub S(a As String)")),
                         ["a is string (was long)"])
        self.assertEqual(ch(sig_proc("Sub S(a As Long)"), sig_proc("Sub S(ByVal a As Long)")),
                         ["a is ByVal (was ByRef: a caller reading it back gets nothing)"])
        self.assertEqual(ch(sig_proc("Sub S(ByVal a As Long)"), sig_proc("Sub S(ByRef a As Long)")), [])
        self.assertEqual(ch(sig_proc("Sub S(a, b)"), sig_proc("Sub S(b, a)")),
                         ["position changed (a caller passing by position): b 2 -> 1, a 1 -> 2"])

    def plan_s(self, file_code, repo_code, caller=None, manifest=None, file_version=b"1.0",
               repo_version=b"1.1"):
        repo_s = with_code(module_bytes("Tools_S", extra_comment=b"s"), repo_code) \
            .replace(b"' Version: 1.0", b"' Version: " + repo_version)
        with io.open(os.path.join(self.repo, "Modules", "Tools_S.bas"), "wb") as f:
            f.write(crlf(repo_s))
        file_s = with_code(module_bytes("Tools_S", extra_comment=b"s"), file_code) \
            .replace(b"' Version: 1.0", b"' Version: " + file_version)
        more = ("Caller", b'Attribute VB_Name = "Caller"\r\nOption Explicit\r\n' +
                crlf(caller)) if caller is not None else ()
        self.stage("Tools_S", crlf(file_s), *more)
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(),
                               manifest or {"modules": {}}, self.staging)
        return plan, vbu.report_update(meta, plan)

    OLD = b"Public Function Ask(ByVal Prompt As String, Optional ByVal Cancel As String) As String\nEnd Function"
    NEW = b"Public Function Ask(ByVal Prompt As String) As Variant\nEnd Function"
    CALLER = b"Public Sub Go()\n    Dim s As String\n    s = Tools_S.Ask(\"x\")\nEnd Sub\n"

    def test_called_change_warns_with_callers(self):
        plan, report = self.plan_s(self.OLD, self.NEW, self.CALLER)
        self.assertEqual(plan["items"][0]["action"], "replace")
        self.assertIn("Tools_S.Ask returns variant (was string); parameter Cancel removed - "
                      "check its callers: Caller (code)", report)

    def test_own_label_string_is_no_caller(self):
        own = b'Public Sub Ask()\n    Debug.Print "Ask"\nEnd Sub\n'
        plan, _ = self.plan_s(self.OLD, self.NEW, own)
        self.assertFalse([w for w in plan["warnings"] if "Ask" in w])

    def test_no_caller_no_warning(self):
        plan, _ = self.plan_s(self.OLD, self.NEW)
        self.assertFalse([w for w in plan["warnings"] if "Ask" in w])

    def test_private_no_warning(self):
        plan, _ = self.plan_s(self.OLD.replace(b"Public", b"Private"),
                              self.NEW.replace(b"Public", b"Private"), self.CALLER)
        self.assertFalse([w for w in plan["warnings"] if "Ask" in w])

    def test_variant_spelled_out_no_warning(self):
        plan, _ = self.plan_s(b"Public Function Ask(p)\nEnd Function",
                              b"Public Function Ask(p As Variant) As Variant\nEnd Function", self.CALLER)
        self.assertFalse([w for w in plan["warnings"] if "Ask" in w])

    BREAKING = {"modules": {"Tools_S": {"breaking": [
        {"proc": "Ask", "since": "1.1", "note": "returns Empty on cancel"}]}}}
    SAME = b"Public Function Ask(ByVal Prompt As String) As Variant\n    Ask = 1\nEnd Function"

    def test_breaking_note_printed_when_crossed(self):
        plan, report = self.plan_s(self.NEW, self.SAME, self.CALLER, self.BREAKING)
        self.assertIn('Tools_S.Ask changed in 1.1 (manifest "breaking"): returns Empty on cancel - '
                      'check its callers: Caller (code)', report)

    def test_breaking_note_not_when_past_or_not_reached_or_uncalled(self):
        for kw in ({"file_version": b"1.1", "repo_version": b"1.2"},
                   {"repo_version": b"1.0.5", "file_version": b"1.0"}):
            with self.subTest(**{k: v.decode() for k, v in kw.items()}):
                plan, _ = self.plan_s(self.NEW, self.SAME, self.CALLER, self.BREAKING, **kw)
                self.assertFalse([w for w in plan["warnings"] if "breaking" in w])
        plan, _ = self.plan_s(self.NEW, self.SAME, None, self.BREAKING)
        self.assertFalse([w for w in plan["warnings"] if "breaking" in w])


def plain_module(name, *code):
    """A project module: no Library line, so a backup plan sends it to review."""
    return ("\n".join(['Attribute VB_Name = "%s"' % name, "Option Explicit", ""] + list(code))
            + "\n").encode()


class Candidates(Scratch):
    """vbu 1.34: review components marked cand / near / project / data by their ties."""

    def setUp(self):
        Scratch.setUp(self)
        lib = plain_module("Tools_Pick",
                           "'=======================================================",
                           "' Module: Tools_Pick",
                           "' Library: VBA-Utilities",
                           "' Purpose: Test",
                           "'",
                           "' Dependencies:",
                           "'   - Host: Any",
                           "'   - Project supplies: Pick 1.0 or",
                           "'     later, CalB",
                           "'=======================================================",
                           "Public Sub UsePick()",
                           "    On Error GoTo Cleanup",
                           "Cleanup:",
                           "End Sub")
        with io.open(os.path.join(self.repo, "Modules", "Tools_Pick.bas"), "wb") as f:
            f.write(crlf(lib))
        self.stage(
            "Proj_Consts", plain_module("Proj_Consts", 'Public Const APP_TITLE As String = "x"',
                                        "Public Const MAX_ROWS As Long = 40",
                                        "Public Gx As Double"),
            "CalA", plain_module("CalA", "Public Sub Show()", "    CalB.Tick", "End Sub"),
            "CalB", plain_module("CalB", "Public Sub Tick()", "End Sub",
                                 "Public Sub Cleanup()", "End Sub"),
            "FormLike", plain_module("FormLike", "Public Sub Go()", "    Debug.Print APP_TITLE",
                                     "End Sub"),
            "Heavy", plain_module("Heavy", "Public Sub Run1()",
                                  "    A1", "    A2", "    A3", "    A4", "End Sub"),
            "Proj_Main", plain_module("Proj_Main", "Public Sub A1()", "    Show",
                                      "    Gx = MAX_ROWS", "    Debug.Print APP_TITLE",
                                      "    FormLike.Go", "End Sub",
                                      "Public Sub A2()", "End Sub", "Public Sub A3()", "End Sub",
                                      "Public Sub A4()", "End Sub"))
        meta, comps = vbu.load_staging(self.staging)
        self.items = vbu.plan_backup(meta, comps, vbu.repo_components(), {"modules": {}}, [])
        self.by = dict((i["component"], i) for i in self.items)
        self.report = vbu.report_backup(meta, self.items)

    def test_fits(self):
        fits = dict((n, i.get("fit")) for n, i in self.by.items())
        self.assertEqual(fits, {"Proj_Consts": "data", "CalA": "cand", "CalB": "cand",
                                "FormLike": "near", "Heavy": "project", "Proj_Main": "project"})
        self.assertEqual(self.by["FormLike"]["ties"], ["Proj_Consts (app_title)"])

    def test_group_of_candidates_goes_together(self):
        self.stage("CalA", plain_module("CalA", "Public Sub Show()", "    CalB.Tick", "End Sub"),
                   "CalB", plain_module("CalB", "Public Sub Tick()", "End Sub"))
        meta, comps = vbu.load_staging(self.staging)
        items = vbu.plan_backup(meta, comps, {}, {"modules": {}}, [])
        by = dict((i["component"], i) for i in items)
        self.assertEqual((by["CalA"]["fit"], by["CalB"]["fit"]), ("cand", "cand"))
        self.assertEqual(by["CalA"]["with"], ["CalB"])

    def test_project_users_and_library_uses(self):
        self.assertEqual(self.by["CalA"]["project_users"], ["Proj_Main"])
        self.assertEqual(self.by["CalB"]["project_users"], [])      # CalA is a candidate
        # named on a Project supplies continuation line; the library's
        # Cleanup: label is no use of CalB's Cleanup
        self.assertEqual(self.by["CalB"]["library_uses"], ["Tools_Pick"])
        self.assertEqual(self.by["CalA"]["library_uses"], [])

    def test_report(self):
        self.assertIn("[cand] CalB", self.report)
        self.assertIn("[data] Proj_Consts", self.report)
        self.assertIn("project ties: Proj_Consts (app_title)", self.report)
        self.assertIn("| CalB | module | ", self.report)
        table = self.report[self.report.index("Not Tools_ modules"):]
        self.assertLess(table.index("| CalB "), table.index("| FormLike "))
        self.assertLess(table.index("| FormLike "), table.index("| Heavy "))

    def test_no_review_no_table(self):
        self.stage("Tools_Jp", module_bytes("Tools_Jp"))
        meta, comps = vbu.load_staging(self.staging)
        items = vbu.plan_backup(meta, comps, {}, {"modules": {}}, [])
        self.assertNotIn("Not Tools_ modules", vbu.report_backup(meta, items))


class ProcMoves(Scratch):
    """vbu 1.38: a backup plan reads "renamed" and "removed", hints at a
    namesake elsewhere in the repo, and the proc command writes the entries."""

    MANIFEST = {"modules": {"Tools_M": {"renamed": {"OldMove": "Tools_N.NewHome",
                                                    "OldName": "Greet",
                                                    "Nowhere": "Tools_N.Missing"},
                                        "removed": {"OldGone": "a test procedure"}}}}

    def setUp(self):
        super().setUp()
        repo_m = module_bytes("Tools_M", extra_comment=b"m").replace(b"' Version: 1.0", b"' Version: 1.1") \
            .replace(b'    Debug.Print "hi"', b'    Debug.Print "hello"')
        repo_n = with_proc(with_proc(module_bytes("Tools_N", extra_comment=b"n", proc="NewHome"),
                                     "Shared"), "Other", b"    Debug.Print 2")
        for name, data in (("Tools_M", repo_m), ("Tools_N", repo_n)):
            with io.open(os.path.join(self.repo, "Modules", name + ".bas"), "wb") as f:
                f.write(crlf(data))
        file_m = module_bytes("Tools_M", extra_comment=b"m")
        for p in ("OldMove", "OldName", "Nowhere", "OldGone", "Shared", "Other", "Mine"):
            file_m = with_proc(file_m, p)
        self.stage("Tools_M", crlf(file_m))

    def plan(self, manifest=None):
        meta, comps = vbu.load_staging(self.staging)
        items = vbu.plan_backup(meta, comps, vbu.repo_components(),
                                self.MANIFEST if manifest is None else manifest, [])
        return items[0], vbu.report_backup(meta, items)

    def test_moved_and_removed_leave_only_in_file(self):
        it, report = self.plan()
        self.assertEqual(it["moved_procs"], ["OldMove -> Tools_N.NewHome", "OldName -> Greet"])
        self.assertEqual(it["removed_procs"], ["OldGone (a test procedure)"])
        # a "renamed" target that does not exist settles nothing
        self.assertEqual(it["only_file"], ["Mine", "Nowhere", "Other", "Shared"])
        self.assertIn("only in file: sub mine, sub nowhere, sub other, sub shared;", it["diff"])
        self.assertIn("moved in the repo: OldMove -> Tools_N.NewHome, OldName -> Greet", report)
        self.assertIn("removed in the repo on purpose: OldGone (a test procedure)", report)

    def test_namesake_elsewhere_is_a_hint(self):
        it, report = self.plan()
        self.assertEqual(it["also_in"], ["Other in Tools_N (code differs)",
                                         "Shared in Tools_N (same code)"])
        self.assertIn("also in the repo: Other in Tools_N (code differs); "
                      "Shared in Tools_N (same code)", report)

    def test_decision_is_unchanged(self):
        with_entries, _ = self.plan()
        without, _ = self.plan({"modules": {}})
        self.assertEqual((with_entries["action"], with_entries["reason"]),
                         (without["action"], without["reason"]))
        self.assertEqual(without["moved_procs"], [])
        self.assertEqual(len(without["only_file"]), 7)

    def only_settled(self, version, manifest=None, drop_greet=False):
        """Plan a copy that is the repo's Tools_M plus OldGone and OldMove only."""
        with io.open(os.path.join(self.repo, "Modules", "Tools_M.bas"), "rb") as f:
            data = f.read()
        if drop_greet:      # the repo keeps one procedure the file lacks
            with io.open(os.path.join(self.repo, "Modules", "Tools_M.bas"), "wb") as f:
                f.write(crlf(with_proc(data, "RepoOnly")))
        data = with_proc(with_proc(data, "OldGone"), "OldMove")
        self.stage("Tools_M", crlf(data.replace(b"' Version: 1.1", b"' Version: " + version)))
        return self.plan(manifest)

    def test_only_settled_extras_is_behind_the_repo(self):
        for version in (b"1.1", b"1.0"):
            with self.subTest(version=version):
                it, report = self.only_settled(version)
                self.assertEqual(it["action"], "none", it["reason"])
                self.assertEqual(it["reason"], "the file is behind the repo: its only extra procedures "
                                               "were moved or removed there (OldMove, OldGone)")
                self.assertEqual(it["only_file"], [])
                self.assertNotIn("Decisions needed", report)

    def test_without_the_entries_it_adds_to_the_repo(self):
        it, _ = self.only_settled(b"1.1", {"modules": {}})
        self.assertEqual(it["action"], "needs-bump")
        self.assertIn("file adds to the repo code", it["reason"])

    def test_higher_version_with_only_settled_extras_warns(self):
        for drop in (False, True):               # identical apart from them / lacks repo code too
            with self.subTest(drop_greet=drop):
                it, report = self.only_settled(b"1.2", drop_greet=drop)
                self.assertEqual(it["action"], "warn", it["reason"])
                self.assertEqual(it["reason"], "higher version, but its only additions are procedures "
                                               "the repo moved or removed (OldMove, OldGone)")
                self.assertIn("take those procedures out of the file's copy and back up again",
                              report)

    def own_extra(self, version=b"1.2", settled=("OldGone",)):
        """Stage the repo's Tools_M plus a procedure of its own and the settled ones."""
        path = os.path.join(self.repo, "Modules", "Tools_M.bas")
        with io.open(path, "rb") as f:
            self.repo_bytes = data = f.read()
        for p in settled + ("Mine",):
            data = with_proc(data, p)
        self.stage("Tools_M", crlf(data.replace(b"' Version: 1.1", b"' Version: " + version)))
        return path

    def test_a_take_holding_settled_procedures_is_held(self):
        # vbu 1.40: a taken copy goes in whole, so it waits until they are out
        for version, why in ((b"1.2", "file adds to the repo code"),
                             (b"1.1", "bump it to 1.2")):
            with self.subTest(version=version):
                path = self.own_extra(version, ("OldGone", "OldMove"))
                it, report = self.plan()
                self.assertEqual(it["action"], "needs-strip", it["reason"])
                self.assertIn(why, it["reason"])
                self.assertIn("it still holds procedures the repo moved or removed (OldMove, OldGone): "
                              "take them out of the staged copy first", it["reason"])
                self.assertIn("[STRP] Tools_M", report)
                with io.open(vbu.MANIFEST, "w", encoding="utf-8") as f:
                    json.dump(self.MANIFEST, f)
                self.assertEqual(self.run_backup(), 2)                 # HELD
                with io.open(path, "rb") as f:
                    self.assertEqual(f.read(), self.repo_bytes)        # the repo copy is untouched
                os.remove(vbu.MANIFEST)

    def test_once_stripped_it_is_decided_as_usual(self):
        self.own_extra(settled=())
        it, _ = self.plan()
        self.assertIn(it["action"], ("take", "needs-docs"))
        self.assertIn("file adds to the repo code", it["reason"])
        self.assertNotIn("moved or removed", it["reason"])

    def test_without_the_entries_nothing_is_held_for_stripping(self):
        self.own_extra()
        it, _ = self.plan({"modules": {}})
        self.assertIn(it["action"], ("take", "needs-docs"))

    def test_decision_table_column(self):
        _, report = self.plan()
        self.assertIn("| Only in the file | Elsewhere in the repo | Only in the repo |", report)
        self.assertIn("| moved: OldMove -> Tools_N.NewHome, moved: OldName -> Greet, "
                      "removed: OldGone (+2 more) |", report)

    def test_update_table_has_no_such_column(self):
        meta, comps = vbu.load_staging(self.staging)
        plan = vbu.plan_update(meta, comps, vbu.repo_components(), {"modules": {}}, self.staging)
        self.assertNotIn("Elsewhere in the repo", vbu.report_update(meta, plan))

    def proc(self, name, moved_to=None, removed=None, module="Tools_M"):
        args = type("A", (), {"module": module, "name": name, "moved_to": moved_to,
                              "removed": removed})()
        return vbu.cmd_proc(args)

    def test_proc_records_a_move_and_a_removal(self):
        self.assertEqual(self.proc("OldMove", moved_to="tools_n.newhome"), 0)
        self.assertEqual(self.proc("OldName", moved_to="Greet"), 0)
        self.assertEqual(self.proc("OldGone", removed="a test procedure"), 0)
        self.assertEqual(vbu.load_manifest()["modules"]["Tools_M"],
                         {"renamed": {"OldMove": "Tools_N.NewHome", "OldName": "Greet"},
                          "removed": {"OldGone": "a test procedure"}})
        it, _ = self.plan(vbu.load_manifest())
        self.assertEqual(it["only_file"], ["Mine", "Nowhere", "Other", "Shared"])

    def test_proc_replaces_an_earlier_entry(self):
        self.proc("OldGone", removed="first")
        self.assertEqual(self.proc("oldgone", moved_to="Tools_N.Shared"), 0)
        self.assertEqual(vbu.load_manifest()["modules"]["Tools_M"],
                         {"renamed": {"oldgone": "Tools_N.Shared"}})

    def test_proc_refusals(self):
        for kw in ({"name": "Greet", "removed": "x"},                  # the module still has it
                   {"name": "OldMove", "moved_to": "Tools_N.Missing"},  # no such procedure
                   {"name": "OldMove", "moved_to": "Tools_X.NewHome"},  # no such module
                   {"name": "OldMove", "removed": "  "},                # no reason
                   {"name": "OldMove", "removed": "x", "module": "Tools_X"}):
            with self.subTest(kw=kw):
                self.assertEqual(self.proc(**kw), 2)
        self.assertFalse(os.path.exists(vbu.MANIFEST))

    def test_proc_refuses_a_private_target_in_another_module(self):
        path = os.path.join(self.repo, "Modules", "Tools_N.bas")
        with io.open(path, "rb") as f:
            data = f.read()
        with io.open(path, "wb") as f:
            f.write(data.replace(b"Public Sub Shared()", b"Private Sub Shared()"))
        self.assertEqual(self.proc("OldMove", moved_to="Tools_N.Shared"), 2)


class PendingAware(Scratch):
    """vbu 1.41: a backup plan reads Pending/ to say what is already set aside."""

    def setUp(self):
        super().setUp()
        self.pend = os.path.join(self.repo, "Pending")
        os.makedirs(self.pend)

    def put(self, filename, data):
        with io.open(os.path.join(self.pend, filename), "wb") as f:
            f.write(crlf(data))

    def plan(self, *staged):
        self.stage(*staged)
        meta, comps = vbu.load_staging(self.staging)
        items = vbu.plan_backup(meta, comps, vbu.repo_components(), {"modules": {}}, [],
                                vbu.pending_components())
        return {i["component"]: i for i in items}, vbu.report_backup(meta, items)

    def test_same_code_under_another_name_is_pending(self):
        self.put("Tools_New.bas", plain_module("Tools_New", "' documented since", "Public Sub Go()",
                                               "    Debug.Print 1", "End Sub"))
        by, report = self.plan("OldName", plain_module("OldName", "Public Sub Go()",
                                                       "    Debug.Print 1", "End Sub"))
        it = by["OldName"]
        self.assertEqual(it["action"], "pending")
        self.assertIn("already set aside in Pending/Tools_New.bas (identical code)", it["reason"])
        self.assertTrue(it["was"].startswith("review: "))
        self.assertIn("[pend] OldName", report)
        self.assertNotIn("Not Tools_ modules", report)

    def test_two_components_merged_into_one_file(self):
        self.put("Tools_Both.bas", plain_module("Tools_Both", "Public Sub A()", "End Sub",
                                                "Public Sub B()", "    Debug.Print 2", "End Sub"))
        by, _ = self.plan("OnlyB", plain_module("OnlyB", "Public Sub B()", "    Debug.Print 2",
                                                "End Sub"))
        self.assertEqual(by["OnlyB"]["action"], "pending")
        self.assertIn("Pending/Tools_Both.bas (all 1 procedures, same code)", by["OnlyB"]["reason"])

    def test_held_in_part_stays_open(self):
        self.put("Half.bas", plain_module("Half", "Public Sub A()", "End Sub",
                                          "Public Sub B()", "    Debug.Print 2", "End Sub"))
        by, report = self.plan("Half", plain_module("Half", "Public Sub A()", "End Sub",
                                                    "Public Sub B()", "    Debug.Print 3", "End Sub"))
        self.assertEqual(by["Half"]["action"], "review")
        self.assertEqual(by["Half"]["in_pending"], "Pending/Half.bas (1 of 2 procedures the same)")
        self.assertIn("partly in Pending/Half.bas (1 of 2 procedures the same)", report)

    def test_a_module_of_comments_needs_the_very_same_lines(self):
        self.put("Other.bas", plain_module("Other", "' one thing", "' Sub X()"))
        by, _ = self.plan("Notes", plain_module("Notes", "' another thing", "' Sub Y()"))
        self.assertEqual(by["Notes"]["action"], "review")       # both have "no code", not the same
        self.put("Notes (Book).bas", plain_module("Notes", "' another thing", "' Sub Y()"))
        by, _ = self.plan("Notes", plain_module("Notes", "' another thing", "' Sub Y()"))
        self.assertEqual(by["Notes"]["action"], "pending")
        self.assertIn("Pending/Notes (Book).bas (the same lines)", by["Notes"]["reason"])

    def test_a_held_copy_of_a_library_module_is_pending_not_parked(self):
        repo_m = module_bytes("Tools_M", extra_comment=b"m").replace(b"' Version: 1.0", b"' Version: 1.1") \
            .replace(b'    Debug.Print "hi"', b'    Debug.Print "hello"')
        with io.open(os.path.join(self.repo, "Modules", "Tools_M.bas"), "wb") as f:
            f.write(crlf(repo_m))
        old = with_proc(module_bytes("Tools_M", extra_comment=b"m"), "Mine")
        self.put("Tools_M.bas", old)
        by, _ = self.plan("Tools_M", crlf(old))
        self.assertEqual(by["Tools_M"]["action"], "pending")
        self.assertTrue(by["Tools_M"]["was"].startswith("warn: "), by["Tools_M"]["was"])
        self.assertEqual(self.run_backup(), 0)
        self.assertFalse(os.path.exists(os.path.join(self.repo, "_conflicts")))
        with io.open(os.path.join(self.repo, "Modules", "Tools_M.bas"), "rb") as f:
            self.assertEqual(f.read(), crlf(repo_m))            # the library copy is untouched

    def test_also_in_the_repo_names_a_pending_file(self):
        repo_m = module_bytes("Tools_M", extra_comment=b"m").replace(b"' Version: 1.0", b"' Version: 1.1") \
            .replace(b'    Debug.Print "hi"', b'    Debug.Print "hello"')
        with io.open(os.path.join(self.repo, "Modules", "Tools_M.bas"), "wb") as f:
            f.write(crlf(repo_m))
        self.put("Tools_Else.bas", plain_module("Tools_Else", "Public Sub Mine()",
                                                "    Debug.Print 1", "End Sub"))
        by, _ = self.plan("Tools_M", crlf(with_proc(module_bytes("Tools_M", extra_comment=b"m"), "Mine")))
        self.assertEqual(by["Tools_M"]["also_in"], ["Mine in Pending/Tools_Else.bas (same code)"])

    def test_no_pending_folder_changes_nothing(self):
        shutil.rmtree(self.pend)
        by, _ = self.plan("Loose", plain_module("Loose", "Public Sub Go()", "End Sub"))
        self.assertEqual(by["Loose"]["action"], "review")
        self.assertNotIn("in_pending", by["Loose"])


class ApplySetsAside(Scratch):
    """vbu 1.42: apply-backup puts a held copy of a library module into
    Pending/ (file, notes, a CSV row); what only resembles a module still
    goes to _conflicts/."""

    def setUp(self):
        super().setUp()
        self.pend = os.path.join(self.repo, "Pending")
        self.repo_m = crlf(module_bytes("Tools_M", extra_comment=b"m")
                           .replace(b"' Version: 1.0", b"' Version: 1.1")
                           .replace(b'    Debug.Print "hi"', b'    Debug.Print "hello"'))
        with io.open(os.path.join(self.repo, "Modules", "Tools_M.bas"), "wb") as f:
            f.write(self.repo_m)
        self.git_calls = []
        vbu.git = lambda *a: (self.git_calls.append(a), (1 if a[:2] == ("diff", "--cached") else 0, ""))[1]

    def rows(self):
        import csv
        with io.open(os.path.join(self.pend, "Pending.csv"), "r", encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))

    def test_a_lower_version_with_a_procedure_of_its_own(self):
        old = crlf(with_proc(module_bytes("Tools_M", extra_comment=b"m"), "Mine"))
        self.stage("Tools_M", old)
        self.assertEqual(self.run_backup(), 0)
        with io.open(os.path.join(self.pend, "Tools_M.bas"), "rb") as f:
            self.assertEqual(f.read(), old)                         # as exported, byte for byte
        with io.open(os.path.join(self.pend, "Tools_M.txt"), "rb") as f:
            note = f.read().decode("utf-8")
        self.assertIn("Tools_M - held by the backup of Book.xlsm", note)
        self.assertIn("Status: WARN", note)
        self.assertIn("[WARN] Tools_M", note)
        self.assertIn("only in file: sub mine", note)
        r = self.rows()
        self.assertEqual(len(r), 1)
        self.assertEqual((r[0]["Rank"], r[0]["File"], r[0]["Component"], r[0]["From"], r[0]["Came in as"],
                          r[0]["State"], r[0]["Notes file"]),
                         ("1", "Tools_M.bas", "Tools_M", "Book.xlsm", "held by a backup plan", "", "Tools_M.txt"))
        self.assertTrue(r[0]["Tier"].startswith("1 "))
        self.assertIn("Only here: Mine", r[0]["What it is / why look"])
        self.assertFalse(os.path.exists(os.path.join(self.repo, "_conflicts")))
        with io.open(os.path.join(self.repo, "Modules", "Tools_M.bas"), "rb") as f:
            self.assertEqual(f.read(), self.repo_m)                 # the library copy is untouched
        add = [c for c in self.git_calls if c[0] == "add"][0]
        self.assertIn("Pending", add)
        commit = [c for c in self.git_calls if c[0] == "commit"][0]
        self.assertIn("nothing taken; set aside in Pending: Tools_M", commit[-1])

    def test_applying_again_adds_nothing(self):
        self.stage("Tools_M", crlf(with_proc(module_bytes("Tools_M", extra_comment=b"m"), "Mine")))
        self.run_backup()
        self.run_backup()                                           # now [pend]
        self.assertEqual(len(self.rows()), 1)
        self.assertEqual(sorted(os.listdir(self.pend)), ["Pending.csv", "Tools_M.bas", "Tools_M.txt"])

    def test_another_copy_of_the_same_name_and_the_ranking(self):
        self.stage("Tools_M", crlf(module_bytes("Tools_M", extra_comment=b"m")))    # no extra: tier 4
        self.run_backup()
        self.stage("Tools_M", crlf(with_proc(module_bytes("Tools_M", extra_comment=b"m"), "Mine")))
        self.run_backup()                                           # an extra procedure: tier 1
        r = self.rows()
        self.assertEqual([(x["Rank"], x["File"], x["Tier"][:1]) for x in r],
                         [("1", "Tools_M (Book.xlsm).bas", "1"), ("2", "Tools_M.bas", "4")])
        self.assertTrue(os.path.exists(os.path.join(self.pend, "Tools_M (Book.xlsm).txt")))

    def test_done_rows_stay_and_do_not_place_a_new_row(self):
        import csv
        os.makedirs(self.pend)
        tier4, tier5 = vbu.PENDING_TIER_OLDER, "5 - project, special purpose or scratch"
        def row(rank, tier, name, state):
            return [rank, tier, name + ".bas", name, "", "Old.xlsb", "26-01-01", "as exported", state,
                    "", "", "", ""]
        with io.open(os.path.join(self.pend, "Pending.csv"), "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, lineterminator="\r\n")
            w.writerow(vbu.PENDING_HEAD)
            w.writerows([row("1", tier4, "Early", "Done"), row("2", tier5, "Scratch", "looking"),
                         row("3", tier4, "Late", "Done")])
        self.stage("Tools_M", crlf(module_bytes("Tools_M", extra_comment=b"m")))    # no extra: tier 4
        self.run_backup()
        self.assertEqual([(x["Rank"], x["File"], x["State"]) for x in self.rows()],
                         [("1", "Early.bas", "Done"), ("2", "Tools_M.bas", ""),
                          ("3", "Scratch.bas", "looking"), ("4", "Late.bas", "Done")])

    def test_a_csv_with_other_columns_is_not_touched(self):
        os.makedirs(self.pend)
        old = b"\xef\xbb\xbfRank,Tier,File,Component,Was,From,Set aside,State,Notes file,What,Overlaps,Next step\r\n"
        with io.open(os.path.join(self.pend, "Pending.csv"), "wb") as f:
            f.write(old)
        self.stage("Tools_M", crlf(module_bytes("Tools_M", extra_comment=b"m")))
        with self.assertRaises(SystemExit):
            self.run_backup()
        with io.open(os.path.join(self.pend, "Pending.csv"), "rb") as f:
            self.assertEqual(f.read(), old)
        self.assertEqual(os.listdir(self.pend), ["Pending.csv"])     # no file without a row

    def test_what_only_resembles_a_module_stays_local(self):
        repo_v = with_proc(with_proc(module_bytes("Tools_V", extra_comment=b"v"), "Second"), "Third")
        with io.open(os.path.join(self.repo, "Modules", "Tools_V.bas"), "wb") as f:
            f.write(crlf(repo_v))
        self.stage("ProjX", crlf(with_proc(module_bytes("ProjX", extra_comment=b"v"), "Mine")))
        self.run_backup()
        self.assertFalse(os.path.exists(self.pend))
        parked = os.listdir(os.path.join(self.repo, "_conflicts"))
        self.assertEqual(len(parked), 1)


@unittest.skipUnless(os.path.isdir(os.path.join(vbu.REPO, "Pending")), "no Pending folder")
class PendingList(unittest.TestCase):
    """Pending/Pending.csv is the one list of what Pending/ holds and held:
    every component file has exactly one row that is not Done, every such
    row a file, a Done row no file; State is empty, looking or Done; ranks
    run 1..n."""

    def test_csv_and_folder_agree(self):
        import csv
        folder = os.path.join(vbu.REPO, "Pending")
        with io.open(os.path.join(folder, "Pending.csv"), "r", encoding="utf-8-sig", newline="") as f:
            got = list(csv.reader(f))
        self.assertEqual(got[0], vbu.PENDING_HEAD)
        rows = [dict(zip(got[0], r)) for r in got[1:]]
        self.assertEqual(sorted(set(r["State"] for r in rows) - {"", "looking", vbu.PENDING_DONE}), [],
                         "State is empty, 'looking' or 'Done'")
        listed = [r["File"] for r in rows if r["State"] != vbu.PENDING_DONE]
        on_disk = sorted(f for f in os.listdir(folder)
                         if os.path.splitext(f)[1].lower() in (".bas", ".cls", ".frm"))
        self.assertEqual(sorted(listed), on_disk,
                         "Pending.csv and the files in Pending/ differ - add the row in the commit "
                         "that adds the file, and mark it Done (never remove it) in the commit "
                         "that removes the file")
        self.assertEqual([r["Rank"] for r in rows], [str(i) for i in range(1, len(rows) + 1)])
        for r in rows:
            if r["State"] == vbu.PENDING_DONE:
                self.assertEqual(r["Notes file"], "", "%s is Done: its notes went with it" % r["File"])
                self.assertTrue(r["Next step"], "%s is Done: say how it ended in Next step" % r["File"])
            if r["Notes file"]:
                self.assertTrue(os.path.exists(os.path.join(folder, r["Notes file"])), r["Notes file"])


class ManifestOrder(unittest.TestCase):
    """The committed manifest.json is as save_manifest writes it, so a command
    that records one entry shows up as that entry alone in the diff."""

    def test_committed_manifest_is_in_save_order(self):
        with io.open(vbu.MANIFEST, "r", encoding="utf-8") as f:
            text = f.read()
        self.assertEqual(text, json.dumps(json.loads(text), indent=2, sort_keys=True) + "\n",
                         "manifest.json was edited by hand out of order - run: python -c "
                         "\"import vbu; vbu.save_manifest(vbu.load_manifest())\" in scripts")


if __name__ == "__main__":
    unittest.main()
