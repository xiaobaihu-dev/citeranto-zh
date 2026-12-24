"""双击此文件打开 Citeranto 窗口。请与 citeranto_zh.py 放在同一文件夹。
Windows 上 .pyw 文件打开时没有控制台窗口；citeranto_zh.exe 启动此文件并显示图标。
作为第一个参数给出的 Word 文件（拖到 citeranto_zh.exe 上的文件）会在窗口中打开。"""
import os
import sys
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
TOLD_USER = 3        # exit code after a message: citeranto_zh.exe then does not try another way to start


def tell(message):
    if os.name == 'nt':
        import ctypes
        ctypes.windll.user32.MessageBoxW(None, message, 'Citeranto', 0x10)
    else:
        print(message)


if sys.stderr is None:                      # pythonw has no console to write to
    sys.stderr = open(os.devnull, 'w')
if not os.path.isfile(os.path.join(HERE, 'citeranto_zh.py')):
    tell('citeranto_zh.py 不在此文件所在的文件夹中：\n%s\n\n请把这两个文件放在同一文件夹。' % HERE)
    sys.exit(TOLD_USER)
sys.path.insert(0, HERE)
try:
    import citeranto_zh as citeranto
    if not citeranto.gui(sys.argv[1] if len(sys.argv) > 1 and os.path.isfile(sys.argv[1]) else None):
        tell('窗口无法打开：这个 Python 没有 tkinter（Tk），或者没有屏幕。\n\n'
             '请从 python.org 安装 Python（保持勾选“tcl/tk and IDLE”），或运行“py citeranto_zh.py --console”。')
        sys.exit(TOLD_USER)
except Exception:
    tell('Citeranto 无法启动：\n\n' + traceback.format_exc())
    sys.exit(TOLD_USER)
