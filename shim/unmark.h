// 인터넷에서 받은 표시(Zone.Identifier). 지우는 것은 사용자가 창에서 [예]를 누른 뒤에만 부른다
#pragma once
#include <windows.h>
#include <string>
static bool Marked(const std::wstring& f) { HANDLE z = CreateFileW((f + L":Zone.Identifier").c_str(), GENERIC_READ, FILE_SHARE_READ, 0, OPEN_EXISTING, 0, 0); if (z == INVALID_HANDLE_VALUE) return false; CloseHandle(z); return true; }
// 우리 폴더의 dll, exe 와 forms 안의 완성본만
static void Unmark(const std::wstring& dir, int deep) {
    WIN32_FIND_DATAW d; HANDLE h = FindFirstFileW((dir + L"*").c_str(), &d); if (h == INVALID_HANDLE_VALUE) return;
    do { std::wstring n = d.cFileName; if (n == L"." || n == L".." || (d.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT)) continue;
        if (d.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) { if ((deep == 0 && n == L"forms") || deep == 1) Unmark(dir + n + L"\\", deep + 1); continue; }
        auto has = [&](const wchar_t* s) { return n.find(s) != std::wstring::npos; }; if (deep == 2 || (deep == 0 && (has(L"Coach")) && (has(L".dll") || has(L".exe")))) if (Marked(dir + n)) DeleteFileW((dir + n + L":Zone.Identifier").c_str());
    } while (FindNextFileW(h, &d)); FindClose(h); }
