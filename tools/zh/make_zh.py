"""Make citeranto_zh.py and its start files from the English version (citeranto.py, start_citeranto.pyw and
start_citeranto.command). SOURCE is the folder that holds those three files; without it, the folder "citeranto-en"
next to this repository is used.

    python tools/zh/make_zh.py [SOURCE]            writes citeranto_zh.py and its start files
    python tools/zh/make_zh.py [SOURCE] --check    checks that they are up to date and every text is translated
    python tools/zh/make_zh.py [SOURCE] --missing  lists the texts that zh_CN.json does not cover yet

citeranto_zh.py is citeranto.py with the texts the user sees replaced by the Chinese ones in zh_CN.json, and the few
functions that build English grammar (plurals, lists) replaced by those in overrides.py. Nothing else differs, so
both copies convert in the same way and write the same files; only what they say differs. Edit citeranto.py and
the files here, never citeranto_zh.py.

zh_CN.json lists every text of citeranto.py that the user may see: "zh" is its Chinese, or null where the text is
data that must stay as it is (EndNote's type names, field labels written into the libraries ...). A Chinese text
must use the same %-placeholders as the English, in the same order; "%.0s" takes a placeholder and shows nothing
(for English grammar words such as "is"/"are").
"""
import ast
import hashlib
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
SOURCE = os.path.abspath(next((a for a in sys.argv[1:] if not a.startswith('--')),
                              os.path.join(os.path.dirname(ROOT), 'citeranto-en')))
SRC = os.path.join(SOURCE, 'citeranto.py')
OUT = os.path.join(ROOT, 'citeranto_zh.py')
CATALOG = os.path.join(HERE, 'zh_CN.json')
OVERRIDES = os.path.join(HERE, 'overrides.py')

# the starters of the Chinese copy, made from the English ones: (English file, Chinese file, [(text, Chinese)])
STARTERS = (
    ('start_citeranto.pyw', 'start_citeranto_zh.pyw', [
        ('"""Double-click this file to open the Citeranto window. Keep it in the same folder as citeranto.py.\n'
         'On Windows a .pyw file opens without a console window; citeranto.exe starts this file and shows the icon.\n'
         'A Word file given as the first argument (dropped onto citeranto.exe) is opened in the window."""',
         '"""双击此文件打开 Citeranto 窗口。请与 citeranto_zh.py 放在同一文件夹。\n'
         'Windows 上 .pyw 文件打开时没有控制台窗口；citeranto_zh.exe 启动此文件并显示图标。\n'
         '作为第一个参数给出的 Word 文件（拖到 citeranto_zh.exe 上的文件）会在窗口中打开。"""'),
        ("os.path.join(HERE, 'citeranto.py')", "os.path.join(HERE, 'citeranto_zh.py')"),
        ("tell('citeranto.py is not in the folder of this file:\\n%s\\n\\nPut both files in the same folder.' % HERE)",
         "tell('citeranto_zh.py 不在此文件所在的文件夹中：\\n%s\\n\\n请把这两个文件放在同一文件夹。' % HERE)"),
        ('citeranto.exe then does not try another way to start', 'citeranto_zh.exe then does not try another way to start'),
        ('    import citeranto\n', '    import citeranto_zh as citeranto\n'),
        ("tell('The window could not open: this Python has no tkinter (Tk), or there is no screen.\\n\\n'\n"
         "             'Install Python from python.org (keep \"tcl/tk and IDLE\" ticked), or run \"py citeranto.py --console\".')",
         "tell('窗口无法打开：这个 Python 没有 tkinter（Tk），或者没有屏幕。\\n\\n'\n"
         "             '请从 python.org 安装 Python（保持勾选“tcl/tk and IDLE”），或运行“py citeranto_zh.py --console”。')"),
        ("tell('Citeranto could not start:\\n\\n' + traceback.format_exc())",
         "tell('Citeranto 无法启动：\\n\\n' + traceback.format_exc())"),
    ]),
    ('start_citeranto.command', 'start_citeranto_zh.command', [
        ('# macOS: double-click to open the Citeranto window. Keep this file next to citeranto.py.\n'
         '# The first time, macOS may refuse to open it: right-click it, choose Open, then Open again.\n',
         '# macOS：双击打开 Citeranto 窗口。请把此文件放在 citeranto_zh.py 旁边。\n'
         '# 第一次 macOS 可能拒绝打开它：右键点它，选“打开”，再点“打开”。\n'),
        ('exec python3 citeranto.py\n', 'exec python3 citeranto_zh.py\n'),
    ]),
)


def starter(name, reps):
    with open(os.path.join(SOURCE, name), encoding='utf-8', newline='') as f:
        text = f.read()
    for en, zh in reps:
        if text.count(en) != 1:
            raise SystemExit('%s: text found %d times, not once (update STARTERS in make_zh.py): %s'
                             % (name, text.count(en), en[:80]))
        text = text.replace(en, zh)
    return text


# calls and keywords whose strings the user sees
UI_CALLS = {'log', 'Stop', 'print', 'say', 'ask', 'input', 'tell', 'Tip', 'help_mark', 'showinfo', 'showerror',
            'showwarning', 'askyesno', 'askokcancel', 'show_info', 'problem', 'no_citations_stop', 'add_parser',
            'ArgumentParser', 'add_argument', 'Label', 'Button', 'Checkbutton', 'Radiobutton', 'LabelFrame'}
UI_KEYWORDS = {'text', 'help', 'description', 'epilog', 'title', 'message', 'label'}
# calls whose strings are patterns or data, never shown
DATA_CALLS = {'compile', 'search', 'match', 'fullmatch', 'sub', 'subn', 'findall', 'finditer', 'split', 'find',
              'rfind', 'startswith', 'endswith', 'get', 'pop', 'setdefault', 'getattr', 'hasattr', 'setattr', 'iter',
              'findtext', 'Element', 'SubElement', 'encode', 'decode', 'strip', 'lstrip', 'rstrip', 'replace',
              'count', 'index', 'rindex', 'read', 'writestr', 'open', 'join_path', 'base_out', 'free_name'}
SPEC = re.compile(r'%(?:\((?P<name>[^)]*)\))?[#0\- +]*(?:\*|\d+)?(?:\.(?:\*|\d+))?[hlL]?(?P<conv>[diouxXeEfFgGcrsa%])')


def text_id(s):
    return hashlib.sha1(s.encode('utf-8', 'surrogatepass')).hexdigest()[:8]


def specs(s):
    return [(m.group('name'), m.group(0)) for m in SPEC.finditer(s) if m.group('conv') != '%']


def spec_problem(en, zh):
    """Why zh cannot replace en in a %-format, or None."""
    a, b = specs(en), specs(zh)
    if any(n for n, _ in a) or any(n for n, _ in b):
        if sorted(n for n, _ in a) != sorted(n for n, _ in b):
            return 'named placeholders differ'
        return None
    if len(a) != len(b):
        return '%d placeholders, not %d' % (len(b), len(a))
    for (_, x), (_, y) in zip(a, b):
        if y != x and y != '%.0s':
            return 'placeholder %s where the English has %s' % (y, x)
    return None


def load_catalog():
    with open(CATALOG, encoding='utf-8') as f:
        data = json.load(f)
    texts = {e['en']: e['zh'] for e in data['texts']}
    return data, texts


def parse(src):
    tree = ast.parse(src)
    for node in ast.walk(tree):
        for ch in ast.iter_child_nodes(node):
            ch._parent = node
    return tree


def is_docstring(node):
    p = getattr(node, '_parent', None)
    return isinstance(p, ast.Expr)


def context(node):
    """(the call or keyword the string sits in, nearest first; the names it is assigned to; inside a comparison)"""
    calls, names, compared = [], [], False
    p = node
    while hasattr(p, '_parent'):
        q = p._parent
        if isinstance(q, ast.Call):
            f = q.func
            calls.append(f.attr if isinstance(f, ast.Attribute) else getattr(f, 'id', '?'))
        elif isinstance(q, ast.keyword):
            calls.append((q.arg or '**') + '=')
        elif isinstance(q, ast.Compare) and not calls:
            compared = True
        elif isinstance(q, (ast.Assign, ast.AnnAssign)):
            for t in (q.targets if isinstance(q, ast.Assign) else [q.target]):
                names.append(ast.unparse(t) if hasattr(ast, 'unparse') else getattr(t, 'id', '?'))
        p = q
    return calls, names, compared


def strings(src):
    """Every str constant of the source except docstrings: [(node, text)]."""
    tree = parse(src)
    out = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Constant) and isinstance(node.value, str) and not is_docstring(node):
            out.append(node)
    out.sort(key=lambda n: (n.lineno, n.col_offset))
    return out


def prose(s):
    return (len(re.findall(r'[A-Za-z]{2,}', s)) >= 2 and ' ' in s.strip()
            and not re.search(r'<\w+:|\\[sdbwSD]|\(\?|\[\^|</?[A-Za-z][\w:.-]*(?:\s|>|/>)', s))


def candidate(node, data_names):
    """Is this a text the user may see? (zh_CN.json must say for each.)"""
    s = node.value
    if not re.search(r'[A-Za-z]', s):
        return False
    calls, names, compared = context(node)
    if any(c.endswith('=') and c[:-1] in UI_KEYWORDS for c in calls[:3]) and ' ' in s.strip() + ' x':
        return True                      # a window text, even inside {...}.get(...)
    if calls and calls[0] in DATA_CALLS:
        return False
    if any(n.split('[')[0].split('.')[-1] in data_names for n in names):
        return False
    if any(n.startswith('GUI_') for n in names):
        return True                      # the window's texts
    if compared:
        return False
    if calls and calls[0] == 'plural':
        return False                     # the nouns of plural(): see overrides.py
    if calls and calls[0].endswith('=') and calls[0][:-1] in UI_KEYWORDS:
        return True
    if calls and calls[0] in UI_CALLS and re.search(r'[\s:\u2026]', s):
        return True
    return prose(s)


def noun_problems(src, overrides):
    """The nouns that plural() is given as text and overrides.py cannot count in Chinese."""
    have = set()
    for node in ast.walk(ast.parse(overrides)):
        if isinstance(node, ast.Assign) and any(getattr(t, 'id', '') == 'ZH_NOUNS' for t in node.targets):
            have = {k.value for k in node.value.keys}
    out = []
    for node in ast.walk(ast.parse(src)):
        if isinstance(node, ast.Call) and getattr(node.func, 'id', '') == 'plural' and len(node.args) > 1:
            w = node.args[1]
            if isinstance(w, ast.Constant) and isinstance(w.value, str) and w.value not in have \
                    and not w.value.endswith(' citation'):
                out.append(w.value)
    return sorted(set(out))


def byte_to_char(line, col):
    return len(line.encode('utf-8')[:col].decode('utf-8'))


# the text at the top of citeranto_zh.py
DOCSTRING = '''"""Citeranto - 在文献管理软件之间转换 Word（.docx）文件中的引文。

MIT 许可证（见 LICENSE）。用 AI 编程助手 Claude（Anthropic）编写。只使用 Python 3.8+ 的标准库。

用法（Windows 上用 py，macOS 和 Linux 上用 python3）：
  py citeranto_zh.py                                             打开窗口
  py citeranto_zh.py to-endnote  Draft.docx [EndNote导出.xml]    转成 EndNote
  py citeranto_zh.py to-zotero   Draft.docx                      转成 Zotero
  py citeranto_zh.py to-mendeley Draft.docx [Mendeley引文.docx]  转成 Mendeley
  py citeranto_zh.py to-word     Draft.docx                      转成 Word 自带引文
  py citeranto_zh.py compare     Draft.docx Draft_EndNote.docx   比较两个 Word 文件的参考文献表
  py citeranto_zh.py inspect     Draft.docx                      列出 Word 文件中的文献

原文件不会被改动。全部命令和选项见 COMMANDS.zh-CN.txt。
"""'''


def apply_patches(src, patches):
    """Code changes for texts that a plain replacement cannot reach (short words that are also data, such as
    'title' as a label and as a field name): each English snippet must occur exactly 'count' times."""
    for p in patches:
        n = src.count(p['en'])
        if n != p.get('count', 1):
            raise SystemExit('Patch found %d times, not %d (update zh_CN.json): %s' % (n, p.get('count', 1),
                                                                                    p['en'][:120]))
        src = src.replace(p['en'], p['zh'])
    return src


def build(src, texts, overrides, patches=()):
    src = apply_patches(src, patches)
    lines = src.splitlines(keepends=True)
    starts = [0]
    for ln in lines:
        starts.append(starts[-1] + len(ln))
    edits = []
    for node in strings(src):
        zh = texts.get(node.value)
        if not zh:
            continue
        a = starts[node.lineno - 1] + byte_to_char(lines[node.lineno - 1], node.col_offset)
        b = starts[node.end_lineno - 1] + byte_to_char(lines[node.end_lineno - 1], node.end_col_offset)
        edits.append((a, b, zh))
    out = src
    for a, b, zh in sorted(edits, reverse=True):
        out = out[:a] + json.dumps(zh, ensure_ascii=False) + out[b:]
    head = '# 由 tools/zh/make_zh.py 生成，请不要直接修改本文件。\n'
    out = out.replace('# SPDX-License-Identifier: MIT  (see LICENSE)\n',
                      '# SPDX-License-Identifier: MIT  (see LICENSE)\n' + head, 1)
    doc = ast.get_source_segment(src, ast.parse(src).body[0])
    out = out.replace(doc, DOCSTRING, 1)
    out = out.replace("\nLANG = 'en'\n", "\nLANG = 'zh'\n", 1)
    main = "\nif __name__ == '__main__':"
    i = out.rindex(main)
    return out[:i] + '\n\n' + overrides.rstrip() + '\n\n' + out[i:]


def main():
    with open(SRC, encoding='utf-8') as f:
        src = f.read()
    data, texts = load_catalog()
    data_names = set(data.get('data_names', []))
    with open(OVERRIDES, encoding='utf-8') as f:
        overrides = f.read()
    missing, bad = [], []
    for node in strings(src):
        if candidate(node, data_names) and node.value not in texts:
            missing.append(node)
    for en, zh in texts.items():
        if zh:
            why = spec_problem(en, zh)
            if why:
                bad.append((en, why))
    nouns = noun_problems(src, overrides)
    for n in nouns:
        bad.append((n, 'plural() noun missing from ZH_NOUNS in overrides.py'))
    if '--missing' in sys.argv:
        seen = set()
        for node in missing:
            if node.value in seen:
                continue
            seen.add(node.value)
            print('%s  line %d: %s' % (text_id(node.value), node.lineno, json.dumps(node.value, ensure_ascii=False)))
        print('%d texts to translate' % len(seen))
        return
    for en, why in bad:
        print('Placeholders: %s\n    %s' % (why, json.dumps(en, ensure_ascii=False)[:160]))
    out = build(src, texts, overrides, data.get('patches', []))
    compile(out, OUT, 'exec')
    starters = [(zh_name, starter(en_name, reps)) for en_name, zh_name, reps in STARTERS]
    if '--check' in sys.argv:
        try:
            with open(OUT, encoding='utf-8') as f:
                same = f.read() == out
            for zh_name, text in starters:
                with open(os.path.join(ROOT, zh_name), encoding='utf-8', newline='') as f:
                    same &= f.read() == text
        except OSError:
            same = False
        n = len({x.value for x in missing})
        print('citeranto_zh.py and its starters %s; %s.' % ('are up to date' if same else
                                                            'are NOT up to date: run tools/zh/make_zh.py',
                                            'every text is translated' if not n else '%d texts are not translated' % n))
        sys.exit(0 if same and not n and not bad else 1)
    if bad:
        sys.exit('Not written: fix the placeholders above.')
    with open(OUT, 'w', encoding='utf-8', newline='\n') as f:
        f.write(out)
    for zh_name, text in starters:
        path = os.path.join(ROOT, zh_name)
        with open(path, 'w', encoding='utf-8', newline='') as f:
            f.write(text)
        if zh_name.endswith('.command'):
            os.chmod(path, 0o755)
    n = len({x.value for x in missing})
    print('Written: citeranto_zh.py, start_citeranto_zh.pyw, start_citeranto_zh.command' + (' (%d texts not translated yet: --missing lists them)' % n if n else ''))


if __name__ == '__main__':
    main()
