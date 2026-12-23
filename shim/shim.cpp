// 엑셀·워드·파워포인트의 [COM 추가 기능] > [추가]에서 고르는 파일.
// 고르면 오피스가 DllRegisterServer 를 부르고, 여기서 지금 사용자에게만 등록한다. 설치 프로그램이 필요 없다.
#include <windows.h>
#include <ole2.h>
#include <olectl.h>
#include <string>
static HINSTANCE g;
// 판마다 다른 값: 프로그램 이름, 화면에 보일 이름, 고유 번호 한 자리
#ifndef APP
#error -DAPP=Excel -DNAME=엑셀 -DNO=2 처럼 정해 주세요
#endif
#define W2(x) L##x
#define W1(x) W2(#x)
#define W(x) W1(x)
#define T W(NAME) L" 따라하기"
#define P L"OfficeCoach" W(APP)
#define G(n) L"{5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F" W(NO) L"A" n L"}"
static const wchar_t *FRONT = G(L"10"), *CORE = G(L"01"), *PANE = G(L"02"), *APPS[] = { W(APP) };
#include "unmark.h"
static std::wstring Self() { wchar_t p[1024]; GetModuleFileNameW(g, p, 1024); return p; }
static std::wstring Dir() { auto s = Self(); return s.substr(0, s.find_last_of(L'\\') + 1); }
static bool Put(const std::wstring& k, const wchar_t* n, const std::wstring& v) { HKEY h; if (RegCreateKeyExW(HKEY_CURRENT_USER, k.c_str(), 0, 0, 0, KEY_WRITE, 0, &h, 0)) return false; LONG r = RegSetValueExW(h, n, 0, REG_SZ, (const BYTE*)v.c_str(), (DWORD)(v.size() + 1) * 2); RegCloseKey(h); return !r; }
static bool Num(const std::wstring& k, const wchar_t* n, DWORD v) { HKEY h; if (RegCreateKeyExW(HKEY_CURRENT_USER, k.c_str(), 0, 0, 0, KEY_WRITE, 0, &h, 0)) return false; LONG r = RegSetValueExW(h, n, 0, REG_DWORD, (const BYTE*)&v, 4); RegCloseKey(h); return !r; }
static const std::wstring C = L"Software\\Classes\\";
static bool Managed(const wchar_t* id, const wchar_t* cls) {
    auto k = C + L"CLSID\\" + id + L"\\InprocServer32"; auto url = Dir() + P L".dll"; for (auto& c : url) if (c == L'\\') c = L'/'; bool ok = Put(k, L"", L"mscoree.dll") && Put(k, L"ThreadingModel", L"Both");
    for (auto s : { L"", L"\\2.0.0.0" }) { auto q = k + s; ok = ok && Put(q, L"Class", cls) && Put(q, L"Assembly", P L", Version=2.0.0.0, Culture=neutral, PublicKeyToken=null") && Put(q, L"RuntimeVersion", L"v4.0.30319") && Put(q, L"CodeBase", L"file:///" + url); } return ok;
}
STDAPI DllRegisterServer() {
    if (GetFileAttributesW((Dir() + P L".dll").c_str()) == INVALID_FILE_ATTRIBUTES) { MessageBoxW(GetActiveWindow(), L"같은 폴더에 필요한 파일이 없습니다.\n압축을 먼저 모두 푼 뒤, 푼 폴더 안의 파일을 골라 주세요.", T, MB_ICONWARNING); return SELFREG_E_CLASS; }
    // 인터넷에서 받은 표시가 남아 있으면 윈도우가 본체를 막는다. 사용자에게 묻고, [예]를 누른 때에만 이 폴더의 파일에서 표시를 지운다
    if (Marked(Dir() + P L".dll")) {
        if (MessageBoxW(GetActiveWindow(), L"인터넷에서 받은 파일이라 윈도우가 막아 둔 상태입니다.\n\n직접 받은 파일이 맞으면 [예]를 누르세요.\n이 폴더에 있는 따라하기 파일만 차단을 풀고 계속합니다.", T, MB_YESNO | MB_ICONQUESTION | MB_DEFBUTTON2) != IDYES) return SELFREG_E_CLASS;
        Unmark(Dir(), 0); if (Marked(Dir() + P L".dll")) { MessageBoxW(GetActiveWindow(), L"차단을 풀지 못했습니다.\n폴더를 바탕 화면이나 문서 폴더로 옮긴 뒤 다시 추가해 주세요.", T, MB_ICONWARNING); return SELFREG_E_CLASS; }
    }
    bool ok = Managed(CORE, L"OfficeCoach.Connect") && Managed(PANE, L"OfficeCoach.CoachView"); auto f = C + L"CLSID\\" + FRONT;
    ok = ok && Put(f, L"", T) && Put(f + L"\\InprocServer32", L"", Self()) && Put(f + L"\\InprocServer32", L"ThreadingModel", L"Apartment") && Put(f + L"\\ProgID", L"", P L".Connect") && Put(f + L"\\Programmable", L"", L"");
    ok = ok && Put(C + P L".Connect", L"", T) && Put(C + P L".Connect\\CLSID", L"", FRONT) && Put(C + P L".Pane", L"", P L".Pane") && Put(C + P L".Pane\\CLSID", L"", PANE);
    for (auto a : APPS) { auto k = std::wstring(L"Software\\Microsoft\\Office\\") + a + L"\\Addins\\"; RegDeleteTreeW(HKEY_CURRENT_USER, (k + L"OfficeCoach.Connect").c_str()); k += P L".Connect"; ok = ok && Put(k, L"FriendlyName", T) && Put(k, L"Description", L"정보원과 안보원이 옆에서 한 단계씩 알려 주는 실습") && Num(k, L"LoadBehavior", 3) && Num(k, L"CommandLineSafe", 0); }
    return ok ? S_OK : SELFREG_E_CLASS;
}
STDAPI DllUnregisterServer() {
    for (auto i : { FRONT, CORE, PANE }) RegDeleteTreeW(HKEY_CURRENT_USER, (C + L"CLSID\\" + i).c_str()); for (auto p : { P L".Connect", P L".Pane" }) RegDeleteTreeW(HKEY_CURRENT_USER, (C + p).c_str());
    for (auto a : APPS) RegDeleteTreeW(HKEY_CURRENT_USER, (std::wstring(L"Software\\Microsoft\\Office\\") + a + L"\\Addins\\" P L".Connect").c_str()); return S_OK;
}
// 오피스가 애드인을 찾으면 본체(OfficeCoach.dll)로 넘겨준다
STDAPI DllGetClassObject(REFCLSID c, REFIID r, void** p) { CLSID f, m; CLSIDFromString((LPOLESTR)FRONT, &f); if (c != f) return CLASS_E_CLASSNOTAVAILABLE; CLSIDFromString((LPOLESTR)CORE, &m); return CoGetClassObject(m, CLSCTX_INPROC_SERVER, 0, r, p); }
STDAPI DllCanUnloadNow() { return S_FALSE; }
BOOL WINAPI DllMain(HINSTANCE h, DWORD r, LPVOID) { if (r == DLL_PROCESS_ATTACH) { g = h; DisableThreadLibraryCalls(h); } return TRUE; }
