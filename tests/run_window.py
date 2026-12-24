"""The window in Chinese: the tasks, what it says about a chosen Word file, the options it shows, the note under the
mouse, and a run. Needs tkinter and, on Linux, Xvfb."""
import os, sys, time, shutil, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import WORK, hide_work

if not sys.platform.startswith('linux') or not shutil.which('Xvfb'):
    print('SKIP: needs Linux with Xvfb (a virtual screen), so that no real window opens')
    sys.exit()
try:
    import tkinter as tk
    from tkinter import ttk
except ImportError:
    print('SKIP: this Python has no tkinter')
    sys.exit()
import samples
B = os.path.join(WORK, 'window')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)
samples.make(B)

if not os.environ.get('CS_WINDOW_CHILD'):
    # Drive the window in a child process: some Tk builds crash on a virtual screen before showing anything
    # (an Xlib/xcb problem of that build, not of this program); that is reported as a skip.
    r = subprocess.run([sys.executable, '-u', os.path.abspath(__file__)], capture_output=True, text=True,
                       encoding='utf-8', errors='replace', env=dict(os.environ, CS_WINDOW_CHILD='1'), timeout=600)
    if not r.stdout.strip() and (r.returncode < 0 or r.returncode == 134 or 'xcb' in r.stderr):
        print('SKIP: Tk crashed on the virtual screen before the window opened (a problem of this Tk build)')
    else:
        print(r.stdout + r.stderr, end='')
    sys.exit()
n = next(i for i in range(90, 140) if not os.path.exists('/tmp/.X11-unix/X%d' % i))
xvfb = subprocess.Popen(['Xvfb', ':%d' % n, '-screen', '0', '1280x1000x24', '-nolisten', 'tcp'],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
for _ in range(600):
    if os.path.exists('/tmp/.X11-unix/X%d' % n):
        break
    time.sleep(0.05)
os.environ['DISPLAY'] = ':%d' % n
err = None
for _ in range(100):                     # wait until the virtual screen accepts windows
    try:
        tk.Tk().destroy()
        err = None
        break
    except tk.TclError as e:
        err = e
        time.sleep(0.1)
if err:
    print('SKIP: Tk cannot start here (%s)' % str(err).strip().splitlines()[0])
    xvfb.terminate()
    sys.exit()
import citeranto_zh as cz


def kids(w):
    out = []
    for c in w.winfo_children():
        out += [c] + kids(c)
    return out


def text(w):
    return str(w.cget('text'))


def wait(root, seconds):
    t0 = time.time()
    while time.time() - t0 < seconds:
        root.update()
        time.sleep(0.05)


def steps(root):
    wait(root, 4)
    radios = [w for w in kids(root) if isinstance(w, ttk.Radiobutton) and w.cget('value') in dict(cz.GUI_MODES)]
    print('tasks:', ' | '.join(text(w).split('  -  ')[0] for w in radios))
    entry = [w for w in kids(root) if isinstance(w, ttk.Entry)][0]
    info = [w for w in entry.master.winfo_children() if isinstance(w, ttk.Label) and w.grid_info().get('row') == 1][0]
    print('line:', hide_work(text(info)))
    seen = set()
    for r in radios:
        r.invoke()
        wait(root, 1.5)
        shown = [text(w) for w in kids(root) if isinstance(w, (ttk.Label, ttk.Checkbutton, ttk.Radiobutton, ttk.Button))
                 and w.winfo_ismapped()]
        seen |= set(shown)
        print('%s: %s' % (text(r).split('  -  ')[0], ' | '.join(
            t for t in (text(w) for w in kids(root) if isinstance(w, (ttk.Checkbutton, ttk.Radiobutton))
                        and w.winfo_ismapped() and w not in radios) if t)))
    print('no text or note of the window addresses the reader directly:', not any(YOU in t for t in seen | set(cz.GUI_TIPS.values())))
    radios[0].invoke()
    wait(root, 1.5)
    [w for w in kids(root) if isinstance(w, ttk.Checkbutton) and text(w).startswith('只检查')][0].invoke()
    run = [w for w in kids(root) if isinstance(w, ttk.Button) and text(w) == '运行'][0]
    status = [w for w in kids(root) if isinstance(w, ttk.Label) and run in w.master.winfo_children()][0]
    run.invoke()
    t0 = time.time()
    while time.time() - t0 < 60 and text(status) == '正在运行…':
        wait(root, 0.1)
    wait(root, 0.3)
    box = [w for w in kids(root) if isinstance(w, tk.Text)][0].get('1.0', 'end')
    print('after a run: %s | %s' % (text(status), next((l.strip() for l in box.splitlines() if '只检查' in l), box[-200:])))


YOU = '\u4f60'            # the texts leave the form of address out
orig = tk.Tk


def patched():
    root = orig()

    def go():
        try:
            steps(root)
        finally:
            root.destroy()
    root.after(200, go)
    return root


tk.Tk = patched
try:
    cz.gui(os.path.join(B, 'z.docx'))
finally:
    tk.Tk = orig
xvfb.terminate()
