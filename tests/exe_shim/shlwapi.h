/* A stand-in for <shlwapi.h> (see windows.h here). */
#define ASSOCF_NONE 0
#define ASSOCSTR_EXECUTABLE 2
HRESULT AssocQueryStringW(int flags, int str, LPCWSTR assoc, LPCWSTR extra, wchar_t *out, DWORD *len);
