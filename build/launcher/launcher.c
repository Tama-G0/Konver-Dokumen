#include <windows.h>
#include <shlwapi.h>

int WINAPI wWinMain(HINSTANCE h, HINSTANCE p, LPWSTR cmd, int show) {
    wchar_t dir[MAX_PATH], py[MAX_PATH], line[4 * MAX_PATH];
    GetModuleFileNameW(NULL, dir, MAX_PATH);
    PathRemoveFileSpecW(dir);
    wsprintfW(py, L"%s\\python\\pythonw.exe", dir);
    if (GetFileAttributesW(py) == INVALID_FILE_ATTRIBUTES) {
        MessageBoxW(NULL, L"File aplikasi tidak lengkap. Silakan pasang ulang DokuKonverter.",
                    L"DokuKonverter", MB_ICONERROR);
        return 1;
    }
    wsprintfW(line, L"\"%s\" -X utf8 \"%s\\app\\app.py\" --desktop", py, dir);
    STARTUPINFOW si = { sizeof(si) };
    PROCESS_INFORMATION pi;
    SetEnvironmentVariableW(L"PYTHONNOUSERSITE", L"1");
    if (!CreateProcessW(py, line, NULL, NULL, FALSE, CREATE_NO_WINDOW, NULL, dir, &si, &pi)) {
        MessageBoxW(NULL, L"Gagal menjalankan DokuKonverter.", L"DokuKonverter", MB_ICONERROR);
        return 1;
    }
    CloseHandle(pi.hThread); CloseHandle(pi.hProcess);
    return 0;
}
