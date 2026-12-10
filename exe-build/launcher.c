/*
 * Sherkat - Windows launcher
 * سامانه جامع حسابداري حقوق و دستمزد
 *
 * Extracts the embedded standalone offline build of the app to %TEMP%
 * and opens it with the default browser. Single-file, offline, no
 * installation required: double-click and the app runs.
 */
#include <windows.h>
#include <shellapi.h>
#include "payload.h"

#define APP_FILE_NAME L"Sherkat-Offline.html"

static int write_payload_to(const wchar_t *path)
{
    HANDLE h = CreateFileW(
        path,
        GENERIC_WRITE,
        FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
        NULL,
        CREATE_ALWAYS,
        FILE_ATTRIBUTE_NORMAL,
        NULL);
    if (h == INVALID_HANDLE_VALUE) {
        /* Fallback: the file may already be open by the browser.
           Reuse whatever is on disk instead of failing. */
        DWORD attr = GetFileAttributesW(path);
        return (attr != INVALID_FILE_ATTRIBUTES) ? 0 : -1;
    }

    unsigned int remaining = payload_len;
    const unsigned char *src = payload;
    while (remaining > 0) {
        DWORD chunk = remaining > 0x40000000u ? 0x40000000u : remaining;
        DWORD written = 0;
        if (!WriteFile(h, src, chunk, &written, NULL) || written == 0) {
            CloseHandle(h);
            return -1;
        }
        src += written;
        remaining -= written;
    }
    CloseHandle(h);
    return 0;
}

int WINAPI WinMain(HINSTANCE hInstance, HINSTANCE hPrevInstance,
                   LPSTR lpCmdLine, int nCmdShow)
{
    (void)hInstance;
    (void)hPrevInstance;
    (void)lpCmdLine;

    wchar_t dir[MAX_PATH];
    DWORD n = GetTempPathW(MAX_PATH, dir);
    if (n == 0 || n >= MAX_PATH) {
        /* Last resort: current directory */
        if (!GetCurrentDirectoryW(MAX_PATH, dir)) {
            return 1;
        }
    }

    /* Trim a trailing backslash if present (not strictly needed,
       lstrcatW below simply appends the file name). */
    wchar_t path[MAX_PATH];
    size_t dir_len = 0;
    while (dir[dir_len] != L'\0') {
        dir_len++;
    }
    size_t name_len = sizeof(APP_FILE_NAME) / sizeof(APP_FILE_NAME[0]) - 1;
    if (dir_len + name_len + 1 > MAX_PATH) {
        return 2;
    }
    for (size_t i = 0; i < dir_len; i++) {
        path[i] = dir[i];
    }
    for (size_t i = 0; i <= name_len; i++) {
        path[dir_len + i] = APP_FILE_NAME[i];
    }

    write_payload_to(path);

    ShellExecuteW(NULL, L"open", path, NULL, NULL,
                  nCmdShow > 0 ? nCmdShow : SW_SHOWNORMAL);
    return 0;
}
