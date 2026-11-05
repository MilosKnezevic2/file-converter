// Zamena za „Konverter fajlova.exe“ u probi menija: upiše svoju komandnu liniju u %KF_STUB_OUT%.
#include <windows.h>
#include <cstdio>

int WINAPI wWinMain(HINSTANCE, HINSTANCE, PWSTR, int) {
    wchar_t out[MAX_PATH * 4];
    if (!GetEnvironmentVariableW(L"KF_STUB_OUT", out, MAX_PATH * 4)) return 1;
    HANDLE h = CreateFileW(out, GENERIC_WRITE, 0, nullptr, CREATE_ALWAYS, 0, nullptr);
    if (h == INVALID_HANDLE_VALUE) return 2;
    const wchar_t* cmd = GetCommandLineW();
    DWORD n = 0;
    WriteFile(h, cmd, (DWORD)(wcslen(cmd) * sizeof(wchar_t)), &n, nullptr);
    CloseHandle(h);
    return 0;
}
