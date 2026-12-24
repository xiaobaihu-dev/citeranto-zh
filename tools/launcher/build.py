"""Build citeranto_zh.exe, the small Windows program that opens the Citeranto window and shows the icon.

    pip install ziglang==0.17.1
    python tools/launcher/build.py            writes it in the main folder and prints its SHA-256
    python tools/launcher/build.py --check    builds it again and checks that it equals the one there

Zig is used as a C compiler for Windows, so the .exe can be built on Windows, macOS or Linux. The same Zig
version gives the same file, byte for byte, so anyone can check that citeranto_zh.exe was built from launcher.c:
build it and compare the SHA-256 with the one in CHANGELOG.md.
"""
import hashlib
import os
import re
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
# The starter's own version. It changes only when launcher.c changes, not with citeranto_zh.py, so a new
# citeranto_zh.py never needs a new citeranto_zh.exe.
LAUNCHER_VERSION = '1.1.0'

RC = r'''#pragma code_page(65001)
#include <windows.h>

1 ICON "citeranto.ico"
1 24 "launcher.manifest"

VS_VERSION_INFO VERSIONINFO
FILEVERSION %(commas)s
PRODUCTVERSION %(commas)s
FILEOS VOS_NT_WINDOWS32
FILETYPE VFT_APP
BEGIN
  BLOCK "StringFileInfo"
  BEGIN
    BLOCK "040904b0"
    BEGIN
      VALUE "FileDescription", "%(description)s"
      VALUE "FileVersion", "%(version)s"
      VALUE "InternalName", "%(name)s"
      VALUE "OriginalFilename", "%(name)s.exe"
      VALUE "ProductName", "Citeranto"
      VALUE "ProductVersion", "%(version)s"
      VALUE "LegalCopyright", "MIT License"
    END
  END
  BLOCK "VarFileInfo"
  BEGIN
    VALUE "Translation", 0x409, 1200
  END
END
'''


def version():
    return LAUNCHER_VERSION


EXE = os.path.join(ROOT, 'citeranto_zh.exe')


def main():
    if '--check' in sys.argv[1:]:
        with tempfile.TemporaryDirectory() as tmp:
            built = build(os.path.join(tmp, 'citeranto.exe'))
        try:
            with open(EXE, 'rb') as f:
                same = f.read() == built
        except OSError:
            same = False
        print('citeranto_zh.exe %s the one built from launcher.c.' % ('is the same as' if same else 'DIFFERS from'))
        sys.exit(0 if same else 1)
    data = build(EXE)
    print('%s  (%d bytes)\nSHA-256 %s' % (EXE, len(data), hashlib.sha256(data).hexdigest()))


def build(out):
    """Build citeranto_zh.exe at out; return its bytes."""
    v = version()
    nums = (v.split('.') + ['0'] * 4)[:4]
    with tempfile.TemporaryDirectory() as tmp:
        for name in ('launcher.c', 'launcher.manifest', 'citeranto.ico'):
            shutil.copy(os.path.join(HERE, name), tmp)
        manifest = os.path.join(tmp, 'launcher.manifest')
        with open(manifest, encoding='utf-8') as f:
            text = f.read()
        with open(manifest, 'w', encoding='utf-8') as f:
            f.write(re.sub(r'(name="citeranto" version=")[0-9.]+', r'\g<1>' + '.'.join(nums), text))
        with open(os.path.join(tmp, 'launcher.rc'), 'w', encoding='utf-8') as f:
            f.write(RC % {'commas': ','.join(nums), 'version': v, 'name': 'citeranto_zh',
                          'description': 'Citeranto - 打开 Citeranto 窗口'})
        cmd = [sys.executable, '-m', 'ziglang', 'build-exe', 'launcher.c', 'launcher.rc',
               '-target', 'x86_64-windows-gnu', '-O', 'ReleaseSmall', '-fstrip', '-lc', '-lshell32', '-lshlwapi',
               '-luser32', '--subsystem', 'windows', '--name', 'citeranto', '-femit-bin=' + os.path.join(tmp, 'citeranto.exe')]
        try:
            subprocess.run(cmd, cwd=tmp, check=True)
        except FileNotFoundError:
            sys.exit('Python was not found to run Zig.')
        except subprocess.CalledProcessError:
            sys.exit('The build failed. Is Zig installed?  pip install ziglang==0.17.1')
        shutil.copy(os.path.join(tmp, 'citeranto.exe'), out)
    with open(out, 'rb') as f:
        return f.read()


if __name__ == '__main__':
    main()
