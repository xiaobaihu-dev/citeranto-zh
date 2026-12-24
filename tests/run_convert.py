"""citeranto_zh.py in every direction: Zotero, EndNote, Mendeley Cite, Citavi and Word citations to each of the
others. For every run: the exit code, the files written and the citations found in the new Word file."""
import os
import re
import shutil
import subprocess
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
import samples
from simulate import endnote_export
import citeranto_zh as cz

YOU = '\u4f60'            # the texts leave the form of address out
B = os.path.join(WORK, 'convert')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)
samples.make(B)


def run(*args):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL] + list(args), capture_output=True, text=True,
                       encoding='utf-8', errors='replace', cwd=B)
    return r.returncode, r.stdout + r.stderr


def case(doc, *args, show=()):
    before = set(os.listdir(B))
    code, out = run(args[0], doc, *args[1:])
    new = sorted(set(os.listdir(B)) - before)
    print('%s: exit %s; %s' % (' '.join((doc,) + args), code, ', '.join(new) or 'no files'))
    for f in new:
        if f.endswith('.docx'):
            path = os.path.join(B, f)
            cites = cz.Reader(cz.Docx(path)).cites
            if not cites:                      # EndNote's temporary citations are plain text
                x = cz.Docx(path).read('word/document.xml')
                cites = re.findall(r'\{[^{}]*#\d+[^{}]*\}', ''.join(re.findall(r'<w:t[^>]*>([^<]*)</w:t>', x)))
            for c in cites:
                print('    ' + (c if isinstance(c, str) else '%s: %s' % (c.source, '; '.join(
                    i.work.label() + (', p. ' + i.locator if i.locator else '') for i in c.items))))
    for pat in show:
        for line in out.splitlines():
            if re.search(pat, line):
                print('    ' + hide_work(line))
    if YOU in out:
        print('    PROBLEM: a text says %s' % YOU)


case('z.docx', 'to-endnote', show=('^文档', '^已写出', '^下一步'))
endnote_export(os.path.join(B, 'z_EndNote_import.xml'), os.path.join(B, 'lib.xml'), first=300)
case('z.docx', 'to-endnote', 'lib.xml', show=('^在库中找到', '^  全部一致'))
case('z.docx', 'to-mendeley', show=('^已写出',))
case('z.docx', 'to-word', show=('^下一步',))
for doc, tasks in (('e.docx', ('to-zotero --tags', 'to-mendeley', 'to-word')),
                   ('m.docx', ('to-zotero', 'to-endnote', 'to-word')),
                   ('c.docx', ('to-zotero --tags', 'to-endnote', 'to-mendeley', 'to-word')),
                   ('z_Word.docx', ('to-zotero', 'to-endnote', 'to-mendeley'))):
    for task in tasks:
        case(doc, *task.split())
case('z.docx', 'inspect', show=('^  1', '^文件', '^没有'))
case('z.docx', 'compare', 'z_Word.docx', show=('^参考文献表', '^正文中的引文'))
print('--help:', ' '.join(run('--help')[1].split()))
print('--version:', run('--version')[1].strip())
helps = [run(c, '--help')[1] for c in ('to-endnote', 'to-zotero', 'to-mendeley', 'to-word', 'compare', 'inspect')]
print('no text addresses the reader directly:', not any(YOU in h for h in helps))

# the window's notes: lines break at spaces and between Chinese characters, never inside a word (Tk alone would cut
# a long run of Chinese wherever the line is full). Widths here count a Chinese character as two letters.
width = lambda s: sum(2 if re.match('[%s]' % cz.WRAP_CJK, c) else 1 for c in s)
cut, notes = [], 0
for name, text in sorted(cz.GUI_TIPS.items()):
    for w in (40, 60, 80):
        notes += 1
        lines = cz.wrap_text(text, width, w).split('\n')
        if ''.join(lines).replace(' ', '') != text.replace('\n', '').replace(' ', ''):
            cut.append((name, w, 'text changed'))
        for x, y in zip(lines, lines[1:]):
            tail, head = re.search(r'[A-Za-z0-9]*$', x).group(), re.match(r'[A-Za-z0-9]*', y).group()
            if tail and head and tail + head in text and tail + ' ' + head not in text:
                cut.append((name, w, x[-12:] + '|' + y[:12]))
print('window notes wrapped: %d, words cut: %s' % (notes, cut or 'none'))
print('\n'.join('    ' + l for l in cz.wrap_text(cz.GUI_TIPS['join'], width, 60).split('\n')))
