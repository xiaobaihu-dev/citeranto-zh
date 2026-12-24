"""Run every test script and compare its output with tests/expected/<script>.txt.

    python tests/run_all.py            run all; exit 1 if any output differs
    python tests/run_all.py --update   accept the current outputs as the expected ones
    python tests/run_all.py run_exe    run only the scripts whose names contain these words

Each script builds Word documents and EndNote exports in a work folder (tests/_work, or CS_WORK), runs
Citeranto on them, and prints what came out. Paths, dates and the
version number are replaced by placeholders before outputs are compared.
"""
import difflib
import glob
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.abspath(__file__))
TOOL = os.path.abspath(os.environ.get('CS_TOOL') or os.path.join(os.path.dirname(HERE), 'citeranto_zh.py'))
EXPECTED = os.path.join(HERE, 'expected')
ORDER = ['run_convert', 'run_same', 'run_launch', 'run_window', 'run_exe', 'run_package']


def version():
    m = re.search(r"^VERSION = '([^']+)'", open(TOOL, encoding='utf-8').read(), re.M)
    return m.group(1) if m else '?'


def normalize(text, work):
    for p in sorted({work, os.path.realpath(work)}, key=len, reverse=True):
        text = text.replace(p + os.sep, '<work>/').replace(p, '<work>')
        text = text.replace(p.replace('\\', '/'), '<work>')
    text = text.replace(os.path.dirname(TOOL), '<tool>')
    text = re.sub(r'<(?:work|tool)>[^\s"\'<>|]*', lambda m: m.group(0).replace('\\\\', '/').replace('\\', '/'), text)
    text = re.sub(r'\b20\d\d-\d\d-\d\d\b', '<date>', text)
    text = text.replace(version(), '<version>')
    text = re.sub(r'\d+\.\d+ s\b', '<t> s', text)                # timings
    return '\n'.join(line.rstrip() for line in text.strip().splitlines()) + '\n'


def main(argv):
    update = '--update' in argv
    words = [a for a in argv if not a.startswith('--')]
    scripts = [n for n in ORDER if os.path.isfile(os.path.join(HERE, n + '.py'))]
    scripts += sorted(os.path.basename(p)[:-3] for p in glob.glob(os.path.join(HERE, 'run_*.py'))
                      if os.path.basename(p)[:-3] not in ORDER + ['run_all'])
    if words:
        scripts = [n for n in scripts if any(w in n for w in words)]
    work = os.environ.get('CS_WORK') or tempfile.mkdtemp(prefix='citeranto_tests_')
    env = dict(os.environ, CS_TOOL=TOOL, CS_WORK=work, PYTHONIOENCODING='utf-8')
    env.setdefault('CITERANTO_ZOTERO_DB', 'none')       # never this computer's own Zotero library
    failed = []
    for name in scripts:
        t = time.time()
        r = subprocess.run([sys.executable, os.path.join(HERE, name + '.py')], capture_output=True, text=True,
                           encoding='utf-8', errors='replace', env=env, cwd=HERE)
        got = normalize(r.stdout + r.stderr, work)
        if got.startswith('SKIP:'):
            print('%-14s skipped: %s' % (name, got.splitlines()[0][5:].strip()))
            continue
        path = os.path.join(EXPECTED, name + '.txt')
        if update:
            os.makedirs(EXPECTED, exist_ok=True)
            with open(path, 'w', encoding='utf-8', newline='\n') as f:
                f.write(got)
            print('%-14s written (%.0f s)' % (name, time.time() - t))
            continue
        want = open(path, encoding='utf-8').read() if os.path.isfile(path) else ''
        if got == want:
            print('%-14s ok (%.0f s)' % (name, time.time() - t))
        else:
            failed.append(name)
            print('%-14s DIFFERS (%.0f s)' % (name, time.time() - t))
            diff = list(difflib.unified_diff(want.splitlines(), got.splitlines(), 'expected', 'got', lineterm='', n=1))
            print('\n'.join(diff[:60]) + ('\n…' if len(diff) > 60 else ''))
    if not os.environ.get('CS_WORK'):
        shutil.rmtree(work, ignore_errors=True)
    if failed:
        print('\n%d of %d differ: %s' % (len(failed), len(scripts), ', '.join(failed)))
        return 1
    print('\nAll %d passed.' % len(scripts))
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
