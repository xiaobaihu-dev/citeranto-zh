/* Imitates the few Windows functions that launcher.c calls, and prints what it asked Windows to do.
   Settings come from environment variables (UTF-8):
     SHIM_CMDLINE   the command line, as Windows gives it
     SHIM_EXE       the full path of citeranto.exe
     SHIM_FILES     files that exist, separated by |
     SHIM_ASSOC     the program Windows opens .pyw files with ("" for none)
     SHIM_PROGRAMS  what starts, separated by |, each "name=run" (keeps running), "name=quit N" (quits at once
                    with exit code N) or "name" (as run); the name is the program, or the .pyw file itself
     SHIM_ANSWER    the button clicked in a Yes/No message: yes or no */
#include <locale.h>
#include <stdlib.h>
#include "windows.h"
#include "shellapi.h"
#include "shlwapi.h"

int WINAPI WinMain(HINSTANCE instance, HINSTANCE previous, LPSTR command_line, int show);

static wchar_t *wide(const char *name)
{
    const char *s = getenv(name);
    size_t n;
    wchar_t *w;
    if (!s)
        s = "";
    n = mbstowcs(NULL, s, 0);
    w = calloc(n + 1, sizeof(wchar_t));
    mbstowcs(w, s, n + 1);
    return w;
}

/* The entry for item in a "|"-separated list: its text after "=" ("" if none), or NULL if absent. */
static const wchar_t *listed(const char *name, LPCWSTR item)
{
    static wchar_t found[200];
    wchar_t *all = wide(name), *p = all, *bar, *eq;
    const wchar_t *out = NULL;
    for (;;) {
        bar = wcschr(p, L'|');
        if (bar)
            *bar = 0;
        eq = wcschr(p, L'=');
        if (eq)
            *eq = 0;
        if (*p && wcscmp(p, item) == 0) {
            wcsncpy(found, eq ? eq + 1 : L"", 199);
            out = found;
        }
        if (!bar || out)
            break;
        p = bar + 1;
    }
    free(all);
    return out;
}

static DWORD exit_code;

LPCWSTR GetCommandLineW(void)
{
    return wide("SHIM_CMDLINE");
}

DWORD GetModuleFileNameW(HINSTANCE module, wchar_t *buffer, DWORD size)
{
    wchar_t *exe = wide("SHIM_EXE");
    DWORD n = (DWORD)wcslen(exe);
    (void)module;
    if (n >= size)
        return size;
    wcscpy(buffer, exe);
    return n;
}

DWORD GetFileAttributesW(LPCWSTR path)
{
    return listed("SHIM_FILES", path) ? 0x20 : INVALID_FILE_ATTRIBUTES;
}

HRESULT AssocQueryStringW(int flags, int str, LPCWSTR assoc, LPCWSTR extra, wchar_t *out, DWORD *len)
{
    wchar_t *exe = wide("SHIM_ASSOC");
    (void)flags; (void)str; (void)extra;
    printf("asks which program opens %ls files: %ls\n", assoc, *exe ? exe : L"(none)");
    if (!*exe || wcslen(exe) >= *len)
        return 1;
    wcscpy(out, exe);
    return S_OK;
}

int MessageBoxW(HWND owner, LPCWSTR text, LPCWSTR title, unsigned type)
{
    const char *answer = getenv("SHIM_ANSWER");
    (void)owner;
    printf("message box [%ls] %s: %ls\n", title, (type & MB_YESNO) ? "Yes/No" : "OK", text);
    if (type & MB_YESNO) {
        printf("  clicked: %s\n", answer && strcmp(answer, "yes") == 0 ? "Yes" : "No");
        return answer && strcmp(answer, "yes") == 0 ? IDYES : IDNO;
    }
    return 1;
}

BOOL ShellExecuteExW(SHELLEXECUTEINFOW *si)
{
    const wchar_t *how = listed("SHIM_PROGRAMS", si->lpFile);
    printf("start %ls | arguments: %ls | folder: %ls | no dialogs: %s, wait: %s, watch: %s -> %ls\n", si->lpFile,
           si->lpParameters ? si->lpParameters : L"(none)", si->lpDirectory ? si->lpDirectory : L"(none)",
           (si->fMask & SEE_MASK_FLAG_NO_UI) ? "yes" : "no", (si->fMask & SEE_MASK_NOASYNC) ? "yes" : "no",
           (si->fMask & SEE_MASK_NOCLOSEPROCESS) ? "yes" : "no",
           !how ? L"not found" : wcsncmp(how, L"quit", 4) == 0 ? L"quits at once" : L"keeps running");
    if (!how)
        return 0;
    exit_code = wcsncmp(how, L"quit", 4) == 0 ? (DWORD)wcstoul(how + 4, NULL, 10) : 0;
    si->hProcess = wcsncmp(how, L"quit", 4) == 0 ? (HANDLE)2 : (HANDLE)1;
    return 1;
}

DWORD WaitForSingleObject(HANDLE h, DWORD ms)
{
    (void)ms;
    return h == (HANDLE)1 ? WAIT_TIMEOUT : 0;
}

BOOL GetExitCodeProcess(HANDLE h, DWORD *code)
{
    (void)h;
    *code = exit_code;
    return 1;
}

BOOL CloseHandle(HANDLE h)
{
    (void)h;
    return 1;
}

int main(void)
{
    int code;
    if (!setlocale(LC_ALL, "C.UTF-8") && !setlocale(LC_ALL, "en_US.UTF-8"))   /* macOS has no C.UTF-8 */
        setlocale(LC_ALL, "");
    code = WinMain(NULL, NULL, "", 1);
    printf("exit code %d\n", code);
    return 0;
}
