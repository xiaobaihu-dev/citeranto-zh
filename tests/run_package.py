"""The package for users (tools/package.py): what it holds, that its README's links resolve inside it or go to the
repository, and that it works alone, unpacked into a folder of its own: the program converts a document."""
import os
import shutil
import subprocess
import sys
import zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, zfield

ROOT = os.path.dirname(TOOL)
B = os.path.join(WORK, 'package')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)
r = subprocess.run([sys.executable, os.path.join(ROOT, 'tools', 'package.py'), '--out', B, '--check'],
                   capture_output=True, text=True)
print('package.py --check: exit %d' % r.returncode)
print(hide_work(r.stdout + r.stderr).strip())

ART = {'type': 'article-journal', 'title': 'Paper clips in old drawers', 'author': [{'family': 'Rivera', 'given': 'Ana'}],
       'container-title': 'Journal of Test Studies', 'volume': '5', 'page': '10-20', 'issued': {'date-parts': [[2021]]}}
BOOK = {'type': 'book', 'title': 'A short guide to paper sizes', 'author': [{'family': 'Lindqvist', 'given': 'Eva'}],
        'publisher': 'Test Press', 'issued': {'date-parts': [[2019]]}}
name = 'citeranto-zh.zip'
folder = os.path.join(B, name[:-4])
with zipfile.ZipFile(os.path.join(B, name)) as z:
    z.extractall(folder)
    print('%s: %s' % (name, ', '.join(z.namelist())))
make_docx(os.path.join(folder, 'Draft.docx'), [
    zfield([(1, dict(ART), {'locator': '12', 'label': 'page'})], display='(Rivera, 2021, p. 12)'),
    zfield([(2, dict(BOOK), None)], display='(Lindqvist, 2019)')])
for args in (['to-endnote', 'Draft.docx'], ['to-word', 'Draft.docx']):
    run = subprocess.run([sys.executable, '-I', 'citeranto_zh.py'] + args, cwd=folder, capture_output=True, text=True,
                         env=dict(os.environ, PYTHONIOENCODING='utf-8'))
    last = [l for l in run.stdout.splitlines() if l.strip()][-1:] or ['']
    print('  %s: exit %d | %s' % (args[0], run.returncode, hide_work(last[0]).strip()))
print('written: %s' % ', '.join(sorted(f for f in os.listdir(folder) if f.startswith('Draft_') and not f.endswith('.txt'))))
