"""citeranto_zh.py is up to date with the English version (tools/zh/make_zh.py --check) and converts exactly as it
does: both are run on the same documents, in every direction, and must write the same files. Needs the English
version's folder: CITERANTO_EN, or a folder "citeranto-en" next to this repository; skipped without it."""
import os
import re
import shutil
import subprocess
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL as ZH, WORK
import samples
from simulate import endnote_export

ROOT = os.path.dirname(ZH)
EN_DIR = os.path.abspath(os.environ.get('CITERANTO_EN') or os.path.join(os.path.dirname(ROOT), 'citeranto-en'))
TOOL = os.path.join(EN_DIR, 'citeranto.py')
if not os.path.isfile(TOOL):
    print('SKIP: needs the folder of the English version (CITERANTO_EN)')
    sys.exit()
r = subprocess.run([sys.executable, os.path.join(ROOT, 'tools', 'zh', 'make_zh.py'), EN_DIR, '--check'],
                   capture_output=True, text=True, encoding='utf-8')
print('make_zh.py --check:', r.stdout.strip() or r.stderr.strip()[-300:])
B = os.path.join(WORK, 'same')
shutil.rmtree(B, ignore_errors=True)
src = os.path.join(B, 'src')
os.makedirs(src)
samples.make(src)


def run(tool, folder, *args):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', tool] + list(args), capture_output=True, text=True,
                       encoding='utf-8', errors='replace', cwd=folder)
    return r.returncode, r.stdout + r.stderr


def both(doc, *args, inputs=()):
    """Run the English and the Chinese copy on doc; compare what they write. inputs: other files the run reads."""
    outs, files = {}, {}
    for lang, tool in (('en', TOOL), ('zh', ZH)):
        d = os.path.join(B, lang)
        os.makedirs(d, exist_ok=True)
        before = set(os.listdir(d))
        if not os.path.exists(os.path.join(d, doc)):
            shutil.copy(os.path.join(src, doc) if os.path.exists(os.path.join(src, doc)) else
                        os.path.join(B, 'en', doc), d)
            before.add(doc)
        for a in inputs:
            if not os.path.exists(os.path.join(d, a)):
                shutil.copy(os.path.join(B, 'en', a), d)
                before.add(a)
        code, out = run(tool, d, args[0], doc, *args[1:])
        outs[lang] = (code, out)
        files[lang] = sorted(set(os.listdir(d)) - before)
    written = [f for f in files['en'] if not re.search(r'_report(_\d+)?\.txt$|_compare(_\d+)?\.txt$', f)]
    same = files['en'] == files['zh'] and outs['en'][0] == outs['zh'][0] and all(
        samples.norm(os.path.join(B, 'en', f)) == samples.norm(os.path.join(B, 'zh', f)) for f in written)
    print('%-40s exit %s; %s' % (' '.join((doc,) + args)[:40], outs['zh'][0],
                                 'same files (%d)' % len(written) if same else
                                 'DIFFERENT: %s / %s' % (files['en'], files['zh'])))


both('z.docx', 'to-endnote')
endnote_dir = os.path.join(B, 'en')
endnote_export(os.path.join(endnote_dir, 'z_EndNote_import.xml'), os.path.join(endnote_dir, 'lib.xml'), first=300)
both('z.docx', 'to-endnote', 'lib.xml', inputs=('lib.xml',))
both('z.docx', 'to-mendeley')
both('z.docx', 'to-word')
both('e.docx', 'to-zotero', '--tags')
both('e.docx', 'to-mendeley')
both('e.docx', 'to-word')
both('m.docx', 'to-zotero')
both('m.docx', 'to-endnote')
both('m.docx', 'to-word')
both('c.docx', 'to-zotero', '--tags')
both('c.docx', 'to-endnote')
both('c.docx', 'to-mendeley')
both('c.docx', 'to-word')
both('z_Word.docx', 'to-zotero')
both('z_Word.docx', 'to-endnote')
both('z_Word.docx', 'to-mendeley')
both('z.docx', 'inspect')
both('z.docx', 'compare', 'z_Word.docx', inputs=('z_Word.docx',))
