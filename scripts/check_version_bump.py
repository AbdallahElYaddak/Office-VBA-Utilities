"""check_version_bump.py - a module whose code changed bumps its Version and logs it.

Version: 1.3
Author : Abdallah Ali

Every tracked .bas/.cls/.frm that differs between the base's merge base and
the files on disk (git diff <merge-base>: commits and uncommitted edits
alike), in the folders named by --dir and --intake (not searched below them),
is read at the merge base and from disk:

  code changed      its code lines differ (comments, blank lines and
                    indentation ignored; a .frm's designer block, before
                    `Attribute VB_Name`, ignored too) -> the header's
                    ' Version: must be higher than at the base
  Version changed   for any reason -> the Change Log must hold an entry for
                    the new version (a line `'   v<version> - ...`)
  new module        must have a ' Version: line and its Change Log entry

An --intake folder takes raw modules: a new module there is not checked, and
is listed on a NOTE line. A later code change to it needs its bump as anywhere
else. A module moved out of an --intake folder into a --dir one must have a
' Version: line and its Change Log entry, also when its code did not change.

A module deleted by the change is not checked. A renamed one is compared with
its old path. An untracked module (never `git add`ed) is not checked: it is
listed on a NOTE line. In CI the checkout has no uncommitted changes, so the
files on disk are HEAD's.

Usage:
    python check_version_bump.py --base origin/main --dir . [--dir MSProject]
                                 [--intake Pending] [--repo <checkout>]

--dir and --intake name folders relative to the repo root; give one per
folder, and at least one --dir. A folder that does not exist is a problem.
--repo is the checkout to check; it defaults to the one this script is in (the
parent of its folder), not the current folder's. Exit code 0 when clean, 1
with a FAIL line per problem. The master copy is VBA-Utilities scripts/; each
repo's CI runs a copy.

Change Log:
  v1.3 - 26-12-30
      * The folders are options, --dir and --intake; they were fixed in the
        script (the root and MSProject). New --intake: a folder whose new
        modules are not checked until their code changes or they move to a
        --dir folder. Master moved to VBA-Utilities
        scripts/.
  v1.2 - 26-12-22
      * Compares the merge base with the files on disk, not with HEAD, so a
        run before the commit sees uncommitted edits. It read HEAD only, and
        an unbumped edit not yet committed passed ("0 problem(s)"). Untracked modules are
        listed on a NOTE line, unchecked.
  v1.1 - 26-12-18
      * Checks the checkout it sits in (new --repo, default ci/'s parent).
        It read the current folder's repo, so run from another checkout it
        passed a branch with an unbumped change ("0 problem(s)"), and outside
        any repo it stopped on rev-parse.
  v1.0 - 26-12-02
      * Original version.
"""
import argparse
import os
import posixpath
import re
import subprocess
import sys

EXTS = ('.bas', '.cls', '.frm')
HEADER_LINES = 60
VERSION_RE = re.compile(r"^'\s*Version:\s*(\S+)", re.I)
LOG_RE = re.compile(r"^'\s*Change Log:", re.I)


def git(*args, ok=(0,)):
    p = subprocess.run(['git'] + list(args), capture_output=True)
    if p.returncode not in ok:
        raise SystemExit('git %s failed: %s'
                         % (' '.join(args), p.stderr.decode('latin-1').strip()))
    return p.returncode, p.stdout.decode('latin-1')


def show(ref, path):
    """The file's text at ref, or None when it does not exist there."""
    rc, text = git('show', '%s:%s' % (ref, path), ok=(0, 128))
    return text if rc == 0 else None


def on_disk(path):
    """The file's text in the working tree."""
    with open(path, 'rb') as f:
        return f.read().decode('latin-1')


def norm(d):
    d = posixpath.normpath(d.replace('\\', '/').strip('/'))
    return '' if d == '.' else d


def folder_of(path):
    return norm(os.path.dirname(path))


def in_scope(path, folders):
    return path.lower().endswith(EXTS) and folder_of(path) in folders


def strip_comment(line):
    """The line without its comment: a ' outside a string, or a leading Rem."""
    if re.match(r'\s*Rem(\s|$)', line, re.I):
        return ''
    in_str = False
    for i, ch in enumerate(line):
        if ch == '"':
            in_str = not in_str
        elif ch == "'" and not in_str:
            return line[:i]
    return line


def code_lines(text, is_form):
    lines = text.replace('\r\n', '\n').replace('\r', '\n').split('\n')
    if is_form:
        for i, line in enumerate(lines):
            if line.startswith('Attribute VB_Name'):
                lines = lines[i:]
                break
    out = []
    for line in lines:
        code = strip_comment(line).strip()
        if code:
            out.append(code)
    return out


def header_version(text):
    for line in text.replace('\r', '').split('\n')[:HEADER_LINES]:
        m = VERSION_RE.match(line)
        if m:
            return m.group(1)
    return None


def has_log_entry(text, version):
    lines = text.replace('\r', '').split('\n')
    entry = re.compile(r"^'\s*v?%s(\s|$|-)" % re.escape(version), re.I)
    in_log = False
    for line in lines:
        if LOG_RE.match(line):
            in_log = True
        elif in_log and entry.match(line):
            return True
    return False


def version_key(v):
    parts = re.findall(r'\d+', v)
    return [int(p) for p in parts] if parts else None


def higher(new, old):
    a, b = version_key(new), version_key(old)
    if a is None or b is None:
        return new != old
    n = max(len(a), len(b))
    return a + [0] * (n - len(a)) > b + [0] * (n - len(b))


def changed_modules(mb, folders):
    """Tracked modules that differ between the merge base and the working tree."""
    _, out = git('diff', '--name-status', '-M', mb)
    for row in out.splitlines():
        parts = row.split('\t')
        status, path = parts[0][0], parts[-1]
        old = parts[1] if status == 'R' else path
        if status == 'D' or not in_scope(path, folders):
            continue
        yield path, old


def untracked_modules(folders):
    _, out = git('ls-files', '--others', '--exclude-standard')
    return [p for p in out.splitlines() if in_scope(p, folders)]


def missing_header(text, version, what):
    """What a module entering a checked folder lacks, or None."""
    if version is None:
        return "%s has no ' Version: line in its header" % what
    if not has_log_entry(text, version):
        return "%s's Change Log has no entry for v%s" % (what, version)
    return None


def check(base, dirs, intake):
    """(problems, notes) of the modules changed since the merge base with base."""
    _, mb = git('merge-base', base, 'HEAD')
    mb = mb.strip()
    problems, notes = [], []
    for path, old in changed_modules(mb, dirs + intake):
        new_text = on_disk(path)
        old_text = show(mb, old)
        new_v = header_version(new_text)
        if old_text is None:
            if folder_of(path) in intake:
                notes.append('%s: new in an intake folder, not checked' % path)
                continue
            lack = missing_header(new_text, new_v, 'new module')
            if lack:
                problems.append('%s: %s' % (path, lack))
            continue
        if folder_of(old) in intake and folder_of(path) not in intake:
            lack = missing_header(new_text, new_v, 'module moved from %s' % old)
            if lack:
                problems.append('%s: %s' % (path, lack))
                continue
        old_v = header_version(old_text)
        is_form = path.lower().endswith('.frm')
        if code_lines(new_text, is_form) != code_lines(old_text, is_form):
            if new_v is None:
                problems.append("%s: code changed and the header has no ' Version: line"
                                % path)
                continue
            if old_v is not None and not higher(new_v, old_v):
                problems.append(
                    "%s: code changed but Version is still %s (was %s at the base): "
                    "bump it and add a Change Log entry for the new version"
                    % (path, new_v, old_v))
                continue
        if new_v is not None and new_v != old_v and not has_log_entry(new_text, new_v):
            problems.append("%s: Version is now %s but the Change Log has no entry "
                            "for v%s" % (path, new_v, new_v))
    return problems, notes


def default_repo():
    """The checkout this script sits in (its folder's parent), whatever the current folder."""
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    ap.add_argument('--base', required=True,
                    help='compare the files on disk with this ref (through its '
                         'merge base with HEAD)')
    ap.add_argument('--dir', action='append', required=True,
                    help='folder of modules to check, relative to the repo root; '
                         'repeat for more')
    ap.add_argument('--intake', action='append', default=[],
                    help='folder to check except for its new modules; repeat for more')
    ap.add_argument('--repo', default=default_repo(),
                    help="the checkout to check (default: the one this script is "
                         "in, never the current folder's)")
    a = ap.parse_args(argv)
    os.chdir(git('-C', a.repo, 'rev-parse', '--show-toplevel')[1].strip())
    dirs = [norm(d) for d in a.dir]
    intake = [norm(d) for d in a.intake]
    problems, notes = check(a.base, dirs, intake)
    problems = ['%s: no such folder' % (d or '.') for d in dirs + intake
                if not os.path.isdir(d or '.')] + problems
    notes += ['%s: untracked, not checked (git add it to check it)' % p
              for p in untracked_modules(dirs + intake)]
    for n in notes:
        print('NOTE ' + n)
    for p in problems:
        print('FAIL ' + p)
    print('%d problem(s); folders: %s%s; against %s'
          % (len(problems), ', '.join(d or '.' for d in dirs),
             '; intake: ' + ', '.join(d or '.' for d in intake) if intake else '',
             a.base))
    return 1 if problems else 0


if __name__ == '__main__':
    sys.exit(main())
