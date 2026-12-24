"""citeranto_zh.exe, the Windows file with the icon that opens the window: its source (tools/launcher/launcher.c)
is compiled here against stand-ins for the Windows functions it calls (tests/exe_shim), and each case prints
what it asked Windows to do. Needs a C compiler (cc, gcc or clang)."""
import os, sys, shutil, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(os.path.dirname(TOOL), 'tools', 'launcher', 'launcher.c')
cc = next((shutil.which(c) for c in ('cc', 'gcc', 'clang') if shutil.which(c)), None)
if os.name == 'nt' or not cc:
    print('SKIP: needs a C compiler on Linux or macOS')
    sys.exit()
B = os.path.join(WORK, 'exe')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)
prog = os.path.join(B, 'launcher_test')
r = subprocess.run([cc, '-std=c99', '-Wall', '-Wno-unused-parameter', '-I', os.path.join(HERE, 'exe_shim'),
                    SRC, os.path.join(HERE, 'exe_shim', 'shim.c'), '-o', prog], capture_output=True, text=True)
print('compiled:', r.returncode == 0, ('\n' + r.stderr) if r.returncode or r.stderr.strip() else '')
if r.returncode:
    sys.exit()

DIR = 'C:\\Users\\A User\\Desktop\\Convert 转换'
EXE = DIR + '\\citeranto_zh.exe'
SCRIPT = DIR + '\\start_citeranto_zh.pyw'


def case(title, cmdline, files=(SCRIPT,), programs=('pyw.exe',), assoc='', answer='no', exe=EXE):
    env = dict(os.environ, SHIM_CMDLINE=cmdline, SHIM_EXE=exe, SHIM_FILES='|'.join(files), SHIM_ASSOC=assoc,
               SHIM_PROGRAMS='|'.join(programs), SHIM_ANSWER=answer, LC_ALL='C.UTF-8')
    out = subprocess.run([prog], capture_output=True, text=True, encoding='utf-8', env=env).stdout
    print('---', title)
    print(out.replace(DIR, '<folder>').rstrip())


PYW_OPENER = 'C:\\Windows\\pyw.exe'
case('double-click (.pyw files open with Python)', '"%s"' % EXE, assoc=PYW_OPENER, programs=(SCRIPT,))
case('a Word file dropped onto it (Explorer quotes the path)',
     '"%s" "D:\\My papers\\论文 draft (2).docx"' % EXE, assoc=PYW_OPENER, programs=(SCRIPT,))
case('.pyw files open in an editor, not Python: the "pyw" launcher', '"%s"' % EXE,
     assoc='C:\\Program Files\\Editor\\editor.exe', programs=('pyw.exe',))
case('started from a console without quotes, with a file; no .pyw program', 'citeranto_zh.exe   D:\\a.docx')
case('Python started through the .pyw program quits at once: the next ways are tried', '"%s"' % EXE,
     assoc=PYW_OPENER, programs=(SCRIPT + '=quit 1', 'pyw.exe=quit 1', 'pythonw.exe'))
case('every way quits at once: the user is told what was tried', '"%s"' % EXE,
     assoc=PYW_OPENER, programs=(SCRIPT + '=quit 1', 'pyw.exe=quit 101', 'pythonw.exe=quit 1'))
case('start_citeranto_zh.pyw showed its own message (exit code 3): nothing more', '"%s"' % EXE,
     assoc=PYW_OPENER, programs=(SCRIPT + '=quit 3', 'pyw.exe'))
case('no Python; the user clicks Yes', '"%s"' % EXE, programs=('https://www.python.org/downloads/',),
     answer='yes')
case('no Python; the user clicks No', '"%s"' % EXE, programs=())
case('start_citeranto_zh.pyw is not next to it (e.g. opened inside the .zip)',
     '"C:\\Temp\\Temp1_citeranto-zh.zip\\citeranto_zh.exe"', files=(), exe='C:\\Temp\\Temp1_citeranto-zh.zip\\citeranto_zh.exe')
