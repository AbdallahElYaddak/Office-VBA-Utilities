"""Tests for check_version_bump.py, in a throw-away git repo.

Run: python scripts/test_check_version_bump.py
"""
import contextlib
import io
import os
import shutil
import stat
import subprocess
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import check_version_bump as cvb  # noqa: E402


def module(name, version, log, body, ext='bas'):
    """A module's text: header with Version and Change Log entries, then body."""
    entries = ''.join("'   v%s - 26-12-02\n'       * change\n" % v for v in log)
    text = ("Attribute VB_Name = \"%s\"\n"
            "'=======================================================\n"
            "' Module: %s\n"
            "' Version: %s\n"
            "'\n"
            "' Change Log:\n"
            "%s"
            "'=======================================================\n"
            "Option Explicit\n\n%s" % (name, name, version, entries, body))
    if ext == 'frm':
        text = ('VERSION 5.00\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} %s\n'
                '   Caption         =   "Old"\nEnd\n' % name) + text
    return text


BODY = ('Public Sub Go()\n'
        '    \' say hello\n'
        '    MsgBox "it\'s here"   \' trailing note\n'
        'End Sub\n')
CHANGED = BODY.replace('MsgBox', 'Debug.Print')


def raw(name, body=BODY):
    """A module as it comes from a file: no header at all."""
    return 'Attribute VB_Name = "%s"\nOption Explicit\n' % name + body


def git(d, *args):
    subprocess.run(['git', '-C', d] + list(args), check=True, capture_output=True)


def remove(d):
    """Delete a folder with a git repo in it, whose object files are read-only."""
    for top, _, names in os.walk(d):
        for n in names:
            os.chmod(os.path.join(top, n), stat.S_IWRITE)
    shutil.rmtree(d)


class VersionBump(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # the base repo is made once and copied for each test
        cls.top = tempfile.mkdtemp()
        cls.make_base(cls(), os.path.join(cls.top, 'base'))

    @classmethod
    def tearDownClass(cls):
        remove(cls.top)

    def setUp(self):
        self.old = os.getcwd()
        self.d = os.path.join(self.top, self._testMethodName)
        shutil.copytree(os.path.join(self.top, 'base'), self.d)

    def make_base(self, d):
        self.d = d
        os.makedirs(d)
        git(self.d, 'init', '-q', '-b', 'main')
        git(self.d, 'config', 'user.email', 't@example.com')
        git(self.d, 'config', 'user.name', 't')
        git(self.d, 'config', 'core.autocrlf', 'false')
        self.write('ModA.bas', module('ModA', '1.0', ['1.0'], BODY))
        self.write('frmA.frm', module('frmA', '1.0', ['1.0'], BODY, 'frm'))
        self.write('MSProject/MspA.bas', module('MspA', '1.0', ['1.0'], BODY))
        self.write('Old/ModOld.bas', module('ModOld', '1.0', ['1.0'], BODY))
        self.write('Pending/Raw.bas', raw('Raw'))
        self.write('Pending/Kept.bas', module('Kept', '1.0', ['1.0'], BODY))
        self.commit('base')
        git(self.d, 'branch', 'base')

    def tearDown(self):
        os.chdir(self.old)
        remove(self.d)

    def write(self, name, text):
        p = os.path.join(self.d, name)
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, 'w', encoding='latin-1', newline='\r\n') as f:
            f.write(text)

    def commit(self, msg):
        git(self.d, 'add', '-A')
        git(self.d, 'commit', '-q', '-m', msg)

    ARGS = ('--dir', '.', '--dir', 'MSProject', '--intake', 'Pending')

    def run_check(self, *args):
        # the current folder is elsewhere on purpose: --repo decides what is checked
        os.chdir(HERE)
        self.out = io.StringIO()
        with contextlib.redirect_stdout(self.out):
            return cvb.main(['--base', 'base', '--repo', self.d] + list(args or self.ARGS))

    def move(self, old, new, text=None):
        if text is None:
            with open(os.path.join(self.d, old), encoding='latin-1') as f:
                text = f.read()
        os.remove(os.path.join(self.d, old))
        return self.change(new, text)

    def change(self, name, text):
        self.write(name, text)
        self.commit('change')
        return self.run_check()

    def test_default_repo_is_the_scripts_own(self):
        # not the current folder's: run from another checkout, the check
        # once passed a branch it never looked at
        os.chdir(self.d)
        self.assertEqual(os.path.normcase(cvb.default_repo()),
                         os.path.normcase(os.path.dirname(HERE)))

    def test_no_change_passes(self):
        self.assertEqual(self.run_check(), 0)

    def test_code_change_without_bump_fails(self):
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.assertEqual(self.change('ModA.bas', module('ModA', '1.0', ['1.0'], body)), 1)

    def test_code_change_with_bump_and_entry_passes(self):
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.assertEqual(self.change('ModA.bas',
                                     module('ModA', '1.1', ['1.1', '1.0'], body)), 0)

    def test_code_change_with_lower_version_fails(self):
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.assertEqual(self.change('ModA.bas',
                                     module('ModA', '0.9', ['0.9', '1.0'], body)), 1)

    def test_bump_compares_numbers_not_text(self):
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.write('ModA.bas', module('ModA', '2.9', ['2.9'], BODY))
        self.commit('at 2.9')
        git(self.d, 'branch', '-f', 'base')
        self.assertEqual(self.change('ModA.bas',
                                     module('ModA', '2.10', ['2.10', '2.9'], body)), 0)

    def test_bump_without_entry_fails(self):
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.assertEqual(self.change('ModA.bas', module('ModA', '1.1', ['1.0'], body)), 1)

    def test_header_only_bump_without_entry_fails(self):
        self.assertEqual(self.change('ModA.bas', module('ModA', '1.1', ['1.0'], BODY)), 1)

    def test_comment_only_change_passes(self):
        body = BODY.replace('say hello', 'say goodbye').replace('trailing note', 'other')
        self.assertEqual(self.change('ModA.bas', module('ModA', '1.0', ['1.0'], body)), 0)

    def test_rem_comment_change_passes(self):
        body = BODY + 'Rem one\n'
        self.write('ModA.bas', module('ModA', '1.0', ['1.0'], body))
        self.commit('rem')
        git(self.d, 'branch', '-f', 'base')
        self.assertEqual(self.change('ModA.bas',
                                     module('ModA', '1.0', ['1.0'], BODY + 'Rem two\n')), 0)

    def test_indent_and_blank_lines_pass(self):
        body = BODY.replace('    MsgBox', '        MsgBox') + '\n\n'
        self.assertEqual(self.change('ModA.bas', module('ModA', '1.0', ['1.0'], body)), 0)

    def test_apostrophe_inside_string_is_code(self):
        body = BODY.replace("it's here", "it's there")
        self.assertEqual(self.change('ModA.bas', module('ModA', '1.0', ['1.0'], body)), 1)

    def test_form_designer_block_change_passes(self):
        text = module('frmA', '1.0', ['1.0'], BODY, 'frm').replace('"Old"', '"New"')
        self.assertEqual(self.change('frmA.frm', text), 0)

    def test_form_code_change_without_bump_fails(self):
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.assertEqual(self.change('frmA.frm',
                                     module('frmA', '1.0', ['1.0'], body, 'frm')), 1)

    def test_msproject_module_is_checked(self):
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.assertEqual(self.change('MSProject/MspA.bas',
                                     module('MspA', '1.0', ['1.0'], body)), 1)

    def test_old_folder_is_skipped(self):
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.assertEqual(self.change('Old/ModOld.bas',
                                     module('ModOld', '1.0', ['1.0'], body)), 0)

    def test_only_the_named_folders_are_checked(self):
        self.write('ModA.bas', module('ModA', '1.0', ['1.0'], CHANGED))
        self.commit('root module, no bump')
        self.assertEqual(self.run_check('--dir', 'MSProject'), 0)
        self.assertEqual(self.run_check('--dir', '.'), 1)

    def test_every_dir_given_is_checked(self):
        self.write('ModA.bas', module('ModA', '1.0', ['1.0'], CHANGED))
        self.commit('root module, no bump')
        self.assertEqual(self.run_check('--dir', '.', '--dir', 'MSProject'), 1)
        self.assertEqual(self.run_check('--dir', 'MSProject', '--dir', '.'), 1)

    def test_folder_name_forms(self):
        self.write('MSProject/MspA.bas', module('MspA', '1.0', ['1.0'], CHANGED))
        self.commit('no bump')
        for name in ('MSProject/', './MSProject', '.\\MSProject\\'):
            self.assertEqual(self.run_check('--dir', name), 1, name)

    def test_missing_folder_fails(self):
        self.assertEqual(self.run_check('--dir', '.', '--dir', 'Modulse'), 1)
        self.assertIn('FAIL Modulse: no such folder', self.out.getvalue())
        self.assertEqual(self.run_check('--dir', '.', '--intake', 'Pendign'), 1)
        self.assertIn('FAIL Pendign: no such folder', self.out.getvalue())

    def test_new_raw_module_in_intake_is_noted_not_checked(self):
        self.assertEqual(self.change('Pending/New.bas', raw('New')), 0)
        self.assertIn('NOTE Pending/New.bas: new in an intake folder', self.out.getvalue())

    def test_new_raw_module_fails_when_the_folder_is_not_intake(self):
        self.write('Pending/New.bas', raw('New'))
        self.commit('new')
        self.assertEqual(self.run_check('--dir', '.', '--dir', 'Pending'), 1)

    def test_intake_code_change_needs_a_bump(self):
        self.assertEqual(self.change('Pending/Kept.bas',
                                     module('Kept', '1.0', ['1.0'], CHANGED)), 1)
        self.assertEqual(self.change('Pending/Kept.bas',
                                     module('Kept', '1.1', ['1.1', '1.0'], CHANGED)), 0)

    def test_intake_raw_module_code_change_needs_a_header(self):
        self.assertEqual(self.change('Pending/Raw.bas', raw('Raw', CHANGED)), 1)
        self.assertEqual(self.change('Pending/Raw.bas',
                                     module('Raw', '1.0', ['1.0'], CHANGED)), 0)

    def test_raw_module_moved_out_of_intake_fails(self):
        self.assertEqual(self.move('Pending/Raw.bas', 'Raw.bas'), 1)
        self.assertIn('module moved from Pending/Raw.bas', self.out.getvalue())

    def test_module_moved_out_of_intake_without_entry_fails(self):
        self.write('Pending/Kept.bas', module('Kept', '1.0', [], BODY))
        self.commit('no entry')
        git(self.d, 'branch', '-f', 'base')
        self.assertEqual(self.move('Pending/Kept.bas', 'Kept.bas'), 1)
        self.assertIn('module moved from Pending/Kept.bas', self.out.getvalue())

    def test_module_with_header_moves_out_of_intake_unbumped(self):
        self.assertEqual(self.move('Pending/Kept.bas', 'Kept.bas'), 0)

    def test_module_changed_while_moving_out_of_intake_needs_bump(self):
        self.assertEqual(self.move('Pending/Kept.bas', 'Kept.bas',
                                   module('Kept', '1.0', ['1.0'], CHANGED)), 1)
        self.assertIn('code changed but Version is still 1.0', self.out.getvalue())

    def test_raw_module_renamed_inside_intake_passes(self):
        self.assertEqual(self.move('Pending/Raw.bas', 'Pending/Raw2.bas'), 0)

    def test_trimmed_change_log_passes(self):
        # VBA-Utilities keeps the newest 10 entries in the header and ends the
        # section with a pointer to ChangeLogs/<Module>.txt
        log = ['1.%d' % n for n in range(12, 2, -1)]
        text = module('ModA', '1.12', log, CHANGED).replace(
            "'       * change\n'====",
            "'       * change\n'   Full wording and older entries: ChangeLogs/ModA.txt "
            "(VBA-Utilities repo)\n'====")
        self.assertIn('Full wording', text)
        self.assertEqual(self.change('ModA.bas', text), 0)

    def test_new_module_without_version_fails(self):
        self.assertEqual(self.change('ModB.bas', 'Attribute VB_Name = "ModB"\n'
                                     'Option Explicit\n' + BODY), 1)

    def test_new_module_without_entry_fails(self):
        self.assertEqual(self.change('ModB.bas', module('ModB', '1.0', [], BODY)), 1)

    def test_new_module_with_header_passes(self):
        self.assertEqual(self.change('ModB.bas', module('ModB', '1.0', ['1.0'], BODY)), 0)

    def test_deleted_module_passes(self):
        os.remove(os.path.join(self.d, 'ModA.bas'))
        self.commit('delete')
        self.assertEqual(self.run_check(), 0)

    def test_renamed_module_needs_bump(self):
        os.remove(os.path.join(self.d, 'ModA.bas'))
        self.assertEqual(self.change('ModRenamed.bas',
                                     module('ModRenamed', '1.0', ['1.0'], BODY)), 1)

    def test_renamed_module_with_bump_passes(self):
        os.remove(os.path.join(self.d, 'ModA.bas'))
        self.assertEqual(self.change('ModRenamed.bas',
                                     module('ModRenamed', '1.1', ['1.1', '1.0'], BODY)), 0)

    def test_uncommitted_change_without_bump_fails(self):
        # a run before the commit reads the files on disk (1.2); 1.1 read
        # HEAD and passed this
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.write('ModA.bas', module('ModA', '1.0', ['1.0'], body))
        self.assertEqual(self.run_check(), 1)

    def test_uncommitted_bump_is_seen(self):
        # committed without a bump, bumped on disk: the disk copy counts
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.write('ModA.bas', module('ModA', '1.0', ['1.0'], body))
        self.commit('no bump')
        self.write('ModA.bas', module('ModA', '1.1', ['1.1', '1.0'], body))
        self.assertEqual(self.run_check(), 0)

    def test_untracked_module_is_noted_not_checked(self):
        self.write('ModNew.bas', 'Attribute VB_Name = "ModNew"\n' + BODY)
        self.assertEqual(self.run_check(), 0)
        self.assertIn('NOTE ModNew.bas: untracked', self.out.getvalue())

    def test_base_moved_on_is_not_blamed(self):
        # main gains a commit after the branch is cut: only the branch's own
        # changes count (merge base). The branch edits a comment in ModA while
        # main changes ModA's code; against main's tip ModA would look changed
        # and unbumped, against the merge base it is a comment edit.
        git(self.d, 'checkout', '-q', '-b', 'work')
        self.write('ModA.bas', module('ModA', '1.0', ['1.0'],
                                      BODY.replace('say hello', 'say hi')))
        self.commit('work')
        git(self.d, 'checkout', '-q', 'base')
        body = BODY.replace('MsgBox', 'Debug.Print')
        self.write('ModA.bas', module('ModA', '1.1', ['1.1', '1.0'], body))
        self.commit('main moves')
        git(self.d, 'checkout', '-q', 'work')
        self.assertEqual(self.run_check(), 0)


if __name__ == '__main__':
    unittest.main()
