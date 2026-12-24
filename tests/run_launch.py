"""The double-click launcher start_citeranto_zh.pyw: its messages when citeranto_zh.py is missing or there is no
window system (Linux only: elsewhere a real window or message box would open and wait)."""
import os, re, sys, shutil, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work

if not sys.platform.startswith('linux'):
    print('SKIP: needs Linux (elsewhere the launcher opens a window or a message box)')
    sys.exit()
B = os.path.join(WORK, 'launch'); shutil.rmtree(B, ignore_errors=True); os.makedirs(B)
LAUNCHER = os.path.join(os.path.dirname(TOOL), 'start_citeranto_zh.pyw')
env = {k: v for k, v in os.environ.items() if k not in ('DISPLAY', 'WAYLAND_DISPLAY')}


def run(path):
    r = subprocess.run([sys.executable, path], capture_output=True, text=True, env=env, timeout=60)
    print('exit', r.returncode, '|', hide_work(r.stdout + r.stderr).strip().replace('\n\n', ' / ').replace('\n', ' '))


shutil.copy(LAUNCHER, B + '/start_citeranto_zh.pyw')
run(B + '/start_citeranto_zh.pyw')                     # citeranto_zh.py is not next to it
shutil.copy(TOOL, B + '/citeranto_zh.py')
run(B + '/start_citeranto_zh.pyw')                     # no window system
for name in ('citeranto_zh.exe', 'start_citeranto_zh.command', 'tools/launcher/launcher.c', 'tools/launcher/citeranto.ico'):
    print(name, 'present:', os.path.isfile(os.path.join(os.path.dirname(TOOL), name)))
import struct
exe = open(os.path.join(os.path.dirname(TOOL), 'citeranto_zh.exe'), 'rb').read()
ico = open(os.path.join(os.path.dirname(TOOL), 'tools', 'launcher', 'citeranto.ico'), 'rb').read()
images = [ico[off:off + size] for _, _, _, _, _, _, size, off in
          (struct.unpack('<BBBBHHII', ico[6 + 16 * i:22 + 16 * i]) for i in range(struct.unpack('<HHH', ico[:6])[2]))]
print('citeranto_zh.exe is a Windows program:', exe[:2] == b'MZ',
      '| holds all %d sizes of the icon:' % len(images), all(im in exe for im in images),
      '| starter version %s:' % re.search(r"^LAUNCHER_VERSION = '([^']+)'", open(os.path.join(
          os.path.dirname(TOOL), 'tools', 'launcher', 'build.py'), encoding='utf-8').read(), re.M).group(1),
      re.search(r"^LAUNCHER_VERSION = '([^']+)'", open(os.path.join(os.path.dirname(TOOL), 'tools', 'launcher',
                                                                     'build.py'), encoding='utf-8').read(), re.M)
      .group(1).encode('utf-16-le') in exe)
