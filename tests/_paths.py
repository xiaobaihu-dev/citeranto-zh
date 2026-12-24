"""Where the tool is, and where the tests write their files (CS_TOOL / CS_WORK override them)."""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
TOOL = os.path.abspath(os.environ.get('CS_TOOL') or os.path.join(os.path.dirname(HERE), 'citeranto_zh.py'))
WORK = os.path.abspath(os.environ.get('CS_WORK') or os.path.join(HERE, '_work'))
for _p in (HERE, os.path.dirname(TOOL)):
    if _p not in sys.path:
        sys.path.insert(0, _p)
os.makedirs(WORK, exist_ok=True)
# The tests never look for the Zotero database of the computer they run on (tests that need one give it).
os.environ.setdefault('CITERANTO_ZOTERO_DB', 'none')


def hide_work(text):
    """The tool's output with the work folder written as <work>, the same on every computer."""
    import re
    for p in sorted({WORK, os.path.realpath(WORK)}, key=len, reverse=True):
        text = text.replace(p, '<work>').replace(p.replace('\\', '/'), '<work>')
    return re.sub(r'<work>[^\s"\'<>|]*', lambda m: m.group(0).replace('\\', '/'), text)
