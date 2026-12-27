/*
 * Office Activation Kit - launcher (portable nested installer do winget)
 *
 * Abre o Activate.cmd que esta na mesma pasta deste executavel, numa nova janela
 * de console. Compilado como GUI subsystem para nao piscar console do proprio
 * launcher. Sem rede, sem registro, sem privilegios.
 *
 * Build (mingw-w64 x64):
 *   gcc -municode -mwindows -O2 -s -o oak-launcher.exe oak_launcher.c
 */
#ifndef UNICODE
#define UNICODE
#endif
#ifndef _UNICODE
#define _UNICODE
#endif
#include <windows.h>
#include <wchar.h>

static void ShowErr(const wchar_t *msg)
{
    MessageBoxW(NULL, msg, L"Office Activation Kit", MB_OK | MB_ICONERROR);
}

int WINAPI wWinMain(HINSTANCE hInst, HINSTANCE hPrev, PWSTR lpCmdLine, int nShow)
{
    wchar_t exePath[MAX_PATH];
    DWORD n = GetModuleFileNameW(NULL, exePath, MAX_PATH);
    if (n == 0 || n >= MAX_PATH) {
        ShowErr(L"Nao foi possivel obter o caminho do launcher.");
        return 1;
    }

    /* pasta do launcher */
    wchar_t dir[MAX_PATH];
    wcscpy_s(dir, MAX_PATH, exePath);
    wchar_t *slash = wcsrchr(dir, L'\\');
    if (!slash) {
        ShowErr(L"Caminho do launcher invalido.");
        return 1;
    }
    *slash = L'\0';

    wchar_t target[MAX_PATH];
    if (swprintf_s(target, MAX_PATH, L"%s\\Activate.cmd", dir) < 0) {
        ShowErr(L"Caminho do Activate.cmd muito longo.");
        return 1;
    }
    if (GetFileAttributesW(target) == INVALID_FILE_ATTRIBUTES) {
        ShowErr(L"Activate.cmd nao encontrado na pasta do kit.");
        return 1;
    }

    /* cmd.exe /c ""C:\...\Activate.cmd""  (aspas duplas externas para caminhos com espaco) */
    wchar_t comspec[MAX_PATH];
    if (GetEnvironmentVariableW(L"ComSpec", comspec, MAX_PATH) == 0) {
        wcscpy_s(comspec, MAX_PATH, L"cmd.exe");
    }
    wchar_t cmdline[MAX_PATH * 2 + 32];
    if (swprintf_s(cmdline, MAX_PATH * 2 + 32, L"\"%s\" /c \"\"%s\"\"", comspec, target) < 0) {
        ShowErr(L"Linha de comando muito longa.");
        return 1;
    }

    STARTUPINFOW si;
    PROCESS_INFORMATION pi;
    ZeroMemory(&si, sizeof(si));
    si.cb = sizeof(si);
    ZeroMemory(&pi, sizeof(pi));

    if (!CreateProcessW(NULL, cmdline, NULL, NULL, FALSE, CREATE_NEW_CONSOLE, NULL, dir, &si, &pi)) {
        ShowErr(L"Nao foi possivel abrir o Activate.cmd.");
        return 1;
    }
    CloseHandle(pi.hThread);
    CloseHandle(pi.hProcess);
    return 0;
}
