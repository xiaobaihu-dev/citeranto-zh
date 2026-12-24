/* A stand-in for <windows.h>, just enough to compile tools/launcher/launcher.c on Linux or macOS for
   tests/run_exe.py. The Windows functions it calls are imitated in shim.c. */
#include <stdint.h>
#include <stdio.h>
#include <string.h>
#include <wchar.h>
typedef unsigned long DWORD;
typedef unsigned long ULONG;
typedef int BOOL;
typedef void *HINSTANCE;
typedef void *HWND;
typedef char *LPSTR;
typedef const wchar_t *LPCWSTR;
typedef intptr_t INT_PTR;
typedef void *HANDLE;
typedef long HRESULT;
#define WINAPI
#define INVALID_FILE_ATTRIBUTES ((DWORD)-1)
#define MB_OK 0x0
#define MB_YESNO 0x4
#define MB_ICONERROR 0x10
#define IDYES 6
#define IDNO 7
#define SW_SHOWNORMAL 1
#define MAX_PATH 260
#define WAIT_TIMEOUT 0x102
#define S_OK 0
#define ZeroMemory(p, n) memset((p), 0, (n))
LPCWSTR GetCommandLineW(void);
DWORD GetModuleFileNameW(HINSTANCE module, wchar_t *buffer, DWORD size);
DWORD GetFileAttributesW(LPCWSTR path);
int MessageBoxW(HWND owner, LPCWSTR text, LPCWSTR title, unsigned type);
DWORD WaitForSingleObject(HANDLE h, DWORD ms);
BOOL GetExitCodeProcess(HANDLE h, DWORD *code);
BOOL CloseHandle(HANDLE h);
