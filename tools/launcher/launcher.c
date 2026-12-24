/* citeranto_zh.exe - double-click it to open the Citeranto window (Windows).

   It only starts start_citeranto_zh.pyw, which must be in the same folder, and then exits. It tries, in order:
     1. the program Windows uses when start_citeranto_zh.pyw is double-clicked, if that is Python;
     2. Python's "pyw" launcher;
     3. pythonw.
   A way counts only if Python is still running after a few seconds: one that quits at once (for example a
   Python that cannot start) is reported, and the next way is tried. start_citeranto_zh.pyw quits with code 3
   after it has shown the user a message itself. A Word file dropped onto citeranto_zh.exe is passed on, so the
   window opens with it. citeranto_zh.exe exists because Windows shows a program's icon only on an .exe or a
   shortcut, not on a .pyw file.

   Build: pip install ziglang, then: python tools/launcher/build.py
   SPDX-License-Identifier: MIT */
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <shellapi.h>
#include <shlwapi.h>
#include <wchar.h>

#define BIG 32768
#define WAIT_MS 5000          /* how long Python must keep running to count as started */
#define TOLD_USER 3           /* exit code of start_citeranto_zh.pyw after it showed its own message */

/* The texts. */
#define SCRIPT_NAME L"start_citeranto_zh.pyw"
#define T_NOT_FOUND L"- %ls：找不到"
#define T_QUIT L"- %ls：已启动，但立即退出（退出代码 %lu）"
#define T_MISSING \
    L"start_citeranto_zh.pyw 不在 citeranto_zh.exe 旁边。\n\n" \
    L"请把 citeranto_zh.exe、start_citeranto_zh.pyw 和 citeranto_zh.py 放在同一文件夹。" \
    L"如果是在 .zip 文件里打开的 citeranto_zh.exe，请先解压" \
    L"（右键点它 > 全部解压缩），再双击新文件夹中的 citeranto_zh.exe。"
#define T_OPENER L"打开 .pyw 文件的程序"
#define T_PYW L"pyw.exe（Python 启动器）"
#define T_PAGE L"下载页面"
#define T_NO_START \
    L"Citeranto 无法启动 Python。尝试过：\n%ls\n" \
    L"请改为双击 start_citeranto_zh.pyw。要看 Python 的错误信息，" \
    L"请打开“命令提示符”，输入：\n\npy \"%ls\""
#define T_NO_PYTHON \
    L"Citeranto 需要 Python 3.8 或更高版本，但这台电脑上没有找到 Python。\n\n" \
    L"现在打开 Python 下载页面吗？安装 Python 后，再双击 citeranto_zh.exe。"

enum { NOT_FOUND, RUNNING, QUIT, TOLD };

static wchar_t report[4096];  /* what was tried, for the final message */

static void note(const wchar_t *text)
{
    size_t n = wcslen(report);
    if (n < 4000)
        swprintf(report + n, 4096 - n, L"%ls\n", text);
}

/* Start file with params; wait a little to see whether it keeps running. */
static int start(const wchar_t *what, const wchar_t *file, const wchar_t *params, const wchar_t *dir)
{
    SHELLEXECUTEINFOW si;
    wchar_t line[600];
    DWORD code = 0;
    ZeroMemory(&si, sizeof si);
    si.cbSize = sizeof si;
    /* no "Open with" dialog; finish before we exit; give us the process to watch */
    si.fMask = SEE_MASK_FLAG_NO_UI | SEE_MASK_NOASYNC | SEE_MASK_NOCLOSEPROCESS;
    si.lpVerb = L"open";
    si.lpFile = file;
    si.lpParameters = params;
    si.lpDirectory = dir;
    si.nShow = SW_SHOWNORMAL;
    if (!ShellExecuteExW(&si)) {
        swprintf(line, 600, T_NOT_FOUND, what);
        note(line);
        return NOT_FOUND;
    }
    if (!si.hProcess)                         /* started through another process: assume it works */
        return RUNNING;
    if (WaitForSingleObject(si.hProcess, WAIT_MS) == WAIT_TIMEOUT) {
        CloseHandle(si.hProcess);
        return RUNNING;
    }
    GetExitCodeProcess(si.hProcess, &code);
    CloseHandle(si.hProcess);
    if (code == TOLD_USER)
        return TOLD;
    swprintf(line, 600, T_QUIT, what, (unsigned long)code);
    note(line);
    return QUIT;
}

/* The program Windows opens .pyw files with, if it is a Python one (pyw.exe, pythonw.exe, py.exe ...). */
static int pyw_opener_is_python(void)
{
    wchar_t exe[MAX_PATH * 2];
    DWORD len = MAX_PATH * 2;
    const wchar_t *base;
    if (AssocQueryStringW(ASSOCF_NONE, ASSOCSTR_EXECUTABLE, L".pyw", L"open", exe, &len) != S_OK)
        return 0;
    base = wcsrchr(exe, L'\\');
    base = base ? base + 1 : exe;
    return (base[0] == L'p' || base[0] == L'P') && (base[1] == L'y' || base[1] == L'Y');
}

/* The arguments after the program name, as typed (Explorer quotes a dropped file's path). */
static const wchar_t *arguments(void)
{
    const wchar_t *p = GetCommandLineW();
    if (*p == L'"') {
        for (p++; *p && *p != L'"'; p++)
            ;
        if (*p)
            p++;
    } else {
        while (*p && *p != L' ' && *p != L'\t')
            p++;
    }
    while (*p == L' ' || *p == L'\t')
        p++;
    return p;
}

int WINAPI WinMain(HINSTANCE instance, HINSTANCE previous, LPSTR command_line, int show)
{
    static wchar_t dir[BIG], script[BIG + 40], params[2 * BIG + 50], message[6000];
    const wchar_t *args = arguments();
    wchar_t *slash;
    int r, found = 0;
    DWORD n = GetModuleFileNameW(NULL, dir, BIG);
    (void)instance; (void)previous; (void)command_line; (void)show;
    if (n == 0 || n >= BIG)
        return 1;
    slash = wcsrchr(dir, L'\\');
    if (slash)
        *slash = 0;
    swprintf(script, BIG + 40, L"%ls\\" SCRIPT_NAME, dir);
    if (GetFileAttributesW(script) == INVALID_FILE_ATTRIBUTES) {
        MessageBoxW(NULL, T_MISSING, L"Citeranto", MB_OK | MB_ICONERROR);
        return 1;
    }
    swprintf(params, 2 * BIG + 50, *args ? L"\"%ls\" %ls" : L"\"%ls\"", script, args);
    if (pyw_opener_is_python()) {
        r = start(T_OPENER, script, *args ? args : NULL, dir);
        if (r == RUNNING || r == TOLD)
            return r == RUNNING ? 0 : 1;
        found |= r != NOT_FOUND;
    }
    r = start(T_PYW, L"pyw.exe", params, dir);
    if (r == RUNNING || r == TOLD)
        return r == RUNNING ? 0 : 1;
    found |= r != NOT_FOUND;
    r = start(L"pythonw.exe", L"pythonw.exe", params, dir);
    if (r == RUNNING || r == TOLD)
        return r == RUNNING ? 0 : 1;
    found |= r != NOT_FOUND;
    if (found) {
        swprintf(message, 6000, T_NO_START, report, script);
        MessageBoxW(NULL, message, L"Citeranto", MB_OK | MB_ICONERROR);
        return 1;
    }
    if (MessageBoxW(NULL, T_NO_PYTHON, L"Citeranto", MB_YESNO | MB_ICONERROR) == IDYES)
        start(T_PAGE, L"https://www.python.org/downloads/", NULL, NULL);
    return 1;
}
