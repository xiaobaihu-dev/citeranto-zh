"""Make the package for users, citeranto-zh.zip.

It holds everything the program needs: the program, its start files, its README, command list and license. A link
in the README to a file that the package does not hold points to the repository instead (repository-code in
CITATION.cff). Attach it to a GitHub release under this name: the README links to it in the latest release.

    python tools/package.py              write it into dist/
    python tools/package.py --out DIR    write it into DIR
    python tools/package.py --check      also unpack it into a new folder and check it
"""
import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# package -> (program, start file, its files in the order they are packed)
PACKAGES = {
    'citeranto-zh.zip': ('citeranto_zh.py', 'start_citeranto_zh.pyw', [
        'citeranto_zh.exe', 'citeranto_zh.py', 'start_citeranto_zh.pyw', 'start_citeranto_zh.command',
        'README.md', 'COMMANDS.zh-CN.txt', 'LICENSE']),
}
EXECUTABLE = ('.exe', '.command')
LINK = re.compile(r'(!?\[[^\]]*\])\(([^)\s]+)\)')


def repository():
    """The repository's address, from CITATION.cff."""
    with open(os.path.join(ROOT, 'CITATION.cff'), encoding='utf-8') as f:
        m = re.search(r'^repository-code:\s*"?([^"\s]+)"?', f.read(), re.M)
    return m.group(1).rstrip('/')


def relink(text, files, repo):
    """Links to files that the package does not hold go to the repository."""
    def one(m):
        label, target = m.groups()
        if target.startswith(('http://', 'https://', 'mailto:', '#')):
            return m.group()
        if target.startswith('../../'):            # GitHub's address of the repository itself (releases ...)
            return '%s(%s/%s)' % (label, repo, target[6:])
        path = target.split('#')[0]
        if path in files:
            return m.group()
        kind = 'tree' if os.path.isdir(os.path.join(ROOT, path)) else 'blob'
        return '%s(%s/%s/main/%s)' % (label, repo, kind, target)
    return LINK.sub(one, text)


def build(out):
    repo = repository()
    os.makedirs(out, exist_ok=True)
    made = []
    for name, (program, start, files) in PACKAGES.items():
        dest = os.path.join(out, name)
        if os.path.exists(dest):
            os.remove(dest)
        with zipfile.ZipFile(dest, 'w', zipfile.ZIP_DEFLATED) as z:
            for f in files:
                path = os.path.join(ROOT, f)
                with open(path, 'rb') as fh:
                    data = fh.read()
                if f.endswith('.md'):
                    data = relink(data.decode('utf-8'), files, repo).encode('utf-8')
                info = zipfile.ZipInfo.from_file(path, f)
                info.external_attr = (0o100000 | (0o755 if f.endswith(EXECUTABLE) else 0o644)) << 16
                info.compress_type = zipfile.ZIP_DEFLATED
                z.writestr(info, data)
        made.append(dest)
    return made


def slug(heading):
    """The anchor GitHub gives a heading."""
    return re.sub(r'[^\w\- ]', '', heading.strip().lower()).replace(' ', '-')


def check(path):
    """Problems of one package, unpacked into a new folder."""
    name = os.path.basename(path)
    program, start, files = PACKAGES[name]
    problems = []
    work = tempfile.mkdtemp(prefix='citeranto-package-')
    try:
        with zipfile.ZipFile(path) as z:
            names = [n for n in z.namelist() if not n.endswith('/')]
            if names != files:
                problems.append('files: %s' % names)
            z.extractall(work)
            modes = {n: z.getinfo(n).external_attr >> 16 & 0o777 for n in names}
        problems += ['%s is not executable' % n for n in names if n.endswith(EXECUTABLE) and modes[n] != 0o755]
        for f in names:
            if not f.endswith('.md'):
                continue
            with open(os.path.join(work, f), encoding='utf-8') as fh:
                text = fh.read()
            anchors = {slug(h) for h in re.findall(r'(?m)^#+ (.+)$', text)}
            for label, target in LINK.findall(text):
                if target.startswith(('http://', 'https://', 'mailto:')):
                    continue
                if target.startswith('#'):
                    if target[1:] not in anchors:
                        problems.append('%s: no heading for %s' % (f, target))
                elif not os.path.exists(os.path.join(work, target.split('#')[0])):
                    problems.append('%s: %s is not in the package' % (f, target))
        # the launcher starts the start file of this package, and the start file imports this package's program
        with open(os.path.join(work, [n for n in names if n.endswith('.exe')][0]), 'rb') as fh:
            if start.encode('utf-16-le') not in fh.read():
                problems.append('the .exe does not start %s' % start)
        with open(os.path.join(work, start), encoding='utf-8') as fh:
            module = os.path.splitext(program)[0]
            if not re.search(r'^\s*import %s\b' % re.escape(module), fh.read(), re.M):
                problems.append('%s does not import %s' % (start, module))
        run = subprocess.run([sys.executable, '-I', os.path.join(work, program), '--version'], cwd=work,
                             stdout=subprocess.PIPE, stderr=subprocess.STDOUT, universal_newlines=True)
        if run.returncode or not run.stdout.startswith('Citeranto '):
            problems.append('%s --version: %s' % (program, run.stdout.strip()[-200:]))
    finally:
        shutil.rmtree(work, ignore_errors=True)
    return problems


def main():
    ap = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    ap.add_argument('--out', default=os.path.join(ROOT, 'dist'), help='folder to write the package into')
    ap.add_argument('--check', action='store_true', help='unpack the package and check it')
    args = ap.parse_args()
    bad = 0
    for path in build(args.out):
        print('Written: %s' % os.path.basename(path))
        if args.check:
            problems = check(path)
            bad += len(problems)
            for p in problems:
                print('  PROBLEM: %s' % p)
            if not problems:
                print('  checked: files, links, start file and launcher, --version')
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
