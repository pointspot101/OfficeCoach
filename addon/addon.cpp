// 한글 리본에 [따라하기] 탭을 만들고, 단추를 누르면 안내 창(HwpCoach.exe)을 여는 애드온
#include <windows.h>
#include <oleauto.h>
#include <string>
#include <vector>
#include <string.h>
#include "../shim/unmark.h"
static HINSTANCE g_inst; static HBITMAP g_on, g_off;
static const char *INIT = "{B91A2981-A001-44a9-933F-5BF70A747967}", *LOAD = "{3E4DC866-051C-4989-820E-DADC1E6264B9}";   // 한글이 정한 이름
static const char *USE = "{6C1D9F68-7B1C-4C9F-A054-3C8C4F702B11}", *FORM = "{6C1D9F68-7B1C-4C9F-A054-3C8C4F702B12}";
static const char *NAMES[] = { INIT, LOAD, USE, FORM };

// 이름으로 부르는 자동화 호출
struct Var { VARIANT v; Var() { VariantInit(&v); } ~Var() { VariantClear(&v); } Var(const Var&) = delete; };
static HRESULT Call(IDispatch* o, const wchar_t* name, WORD kind, std::vector<VARIANT> a, VARIANT* out) {
    if (!o) return E_POINTER; DISPID id; LPOLESTR n = const_cast<LPOLESTR>(name); HRESULT h = o->GetIDsOfNames(IID_NULL, &n, 1, LOCALE_USER_DEFAULT, &id); if (FAILED(h)) return h;
    std::vector<VARIANT> r(a.rbegin(), a.rend()); DISPPARAMS p = { r.empty() ? nullptr : r.data(), nullptr, (UINT)r.size(), 0 }; return o->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, kind, &p, out, nullptr, nullptr);
}
static VARIANT I(long n) { VARIANT v; VariantInit(&v); v.vt = VT_I4; v.lVal = n; return v; }
struct Str { BSTR b; Str(const wchar_t* s) { b = SysAllocString(s); } ~Str() { SysFreeString(b); } VARIANT v() const { VARIANT x; VariantInit(&x); x.vt = VT_BSTR; x.bstrVal = b; return x; } };
struct Obj { IDispatch* p = nullptr; Obj() {} ~Obj() { if (p) p->Release(); } Obj(const Obj&) = delete;
    bool From(IDispatch* o, const wchar_t* n, WORD k, std::vector<VARIANT> a = {}) { Var r; if (FAILED(Call(o, n, k, a, &r.v)) || r.v.vt != VT_DISPATCH || !r.v.pdispVal) return false; p = r.v.pdispVal; p->AddRef(); return true; } };
static bool Ribbon(IDispatch* hwp) {
    Obj ws, w, lay, bar, tab, box, bl, gr; if (!ws.From(hwp, L"XHwpWindows", DISPATCH_PROPERTYGET) || !w.From(ws.p, L"Active_XHwpWindow", DISPATCH_PROPERTYGET) || !lay.From(w.p, L"XHwpToolbarLayout", DISPATCH_PROPERTYGET)) return false;
    Str path(L"OfficeCoach2"); Var r0, r1; Call(lay.p, L"ChangeSerializePath", DISPATCH_METHOD, { path.v() }, &r0.v);
    if (FAILED(Call(lay.p, L"IsNewSerializePath", DISPATCH_METHOD, {}, &r1.v))) return false; VARIANT b; VariantInit(&b); if (SUCCEEDED(VariantChangeType(&b, &r1.v, 0, VT_BOOL)) && b.boolVal == VARIANT_FALSE) return true;   // 이미 만들어 둔 탭
    Str t1(L"{6C1D9F68-7B1C-4C9F-A054-3C8C4F702B21}"), t2(L"따라하기"), b1(L"{6C1D9F68-7B1C-4C9F-A054-3C8C4F702B22}"), b2(L"한글 따라하기"), g1(L"{6C1D9F68-7B1C-4C9F-A054-3C8C4F702B23}");
    if (!bar.From(lay.p, L"GetToolBoxToolBar", DISPATCH_METHOD) || !tab.From(bar.p, L"InsertToolBoxTab", DISPATCH_METHOD, { I(-1), t1.v(), t2.v() }) || !box.From(tab.p, L"InsertToolBox", DISPATCH_METHOD, { I(-1), b1.v(), b2.v() }) || !bl.From(box.p, L"GetLayout", DISPATCH_METHOD, { I(0) }) || !gr.From(bl.p, L"InsertGroup", DISPATCH_METHOD, { I(-1), g1.v(), I(0), I(1), I(2) })) return false;
    const wchar_t* label[] = { L"사용법 배우기", L"서류 양식 만들기" }; const wchar_t* act[] = { L"{6C1D9F68-7B1C-4C9F-A054-3C8C4F702B11}", L"{6C1D9F68-7B1C-4C9F-A054-3C8C4F702B12}" };
    for (int i = 0; i < 2; i++) { Obj bt; Str l(label[i]), a(act[i]); if (!bt.From(bar.p, L"CreateToolBoxItemButtonEx", DISPATCH_METHOD, { l.v(), a.v(), I(1), I(3) })) return false; VARIANT d; VariantInit(&d); d.vt = VT_DISPATCH; d.pdispVal = bt.p; Var r; Call(gr.p, L"InsertItem", DISPATCH_METHOD, { I(-1), d }, &r.v); }
    return true;
}
static bool Launch(bool form) {
    wchar_t p[MAX_PATH]; GetModuleFileNameW(g_inst, p, MAX_PATH); std::wstring e(p); e = e.substr(0, e.find_last_of(L'\\') + 1) + L"HwpCoach.exe";
    if (Marked(e)) { if (MessageBoxW(GetActiveWindow(), L"인터넷에서 받은 파일이라 윈도우가 막아 둔 상태입니다.\n\n직접 받은 파일이 맞으면 [예]를 누르세요.\n이 폴더에 있는 따라하기 파일만 차단을 풀고 계속합니다.", L"한글 따라하기", MB_YESNO | MB_ICONQUESTION | MB_DEFBUTTON2) != IDYES) return false; Unmark(e.substr(0, e.find_last_of(L'\\') + 1), 0); }
    return (INT_PTR)ShellExecuteW(nullptr, L"open", e.c_str(), form ? L"form" : L"use", nullptr, SW_SHOWNORMAL) > 32;
}
struct IHncUserActionModule {
    virtual LPCSTR EnumAction(int n) = 0; virtual BOOL GetActionImage(LPCSTR a, UINT st, HBITMAP* b, int* i) = 0; virtual BOOL UpdateUI(LPCSTR a, LPDISPATCH o, UINT* st) = 0; virtual int DoAction(LPCSTR a, LPDISPATCH o) = 0; };
struct Module : IHncUserActionModule {
    LPCSTR EnumAction(int n) override { return n >= 0 && n < 4 ? NAMES[n] : nullptr; }
    BOOL GetActionImage(LPCSTR a, UINT st, HBITMAP* b, int* i) override { bool u = a && !strcmp(a, USE), f = a && !strcmp(a, FORM); if (!u && !f) return FALSE; HBITMAP h = (st & DFCS_INACTIVE) ? g_off : g_on; if (b) *b = h; if (i) *i = u ? 64 : 65; return h != nullptr; }
    BOOL UpdateUI(LPCSTR a, LPDISPATCH, UINT* st) override { for (auto n : NAMES) if (a && !strcmp(a, n)) { if (st) *st = 0; return TRUE; } return FALSE; }
    int DoAction(LPCSTR a, LPDISPATCH o) override { if (!a) return FALSE; if (!strcmp(a, INIT)) return TRUE; if (!strcmp(a, LOAD)) return Ribbon(o); if (!strcmp(a, USE)) return Launch(false); if (!strcmp(a, FORM)) return Launch(true); return FALSE; } };
static Module g_mod;
extern "C" __declspec(dllexport) IHncUserActionModule* __stdcall QueryUserActionInterface() { return &g_mod; }
// 파일 접근 허용 여부를 묻는 자리. 이 애드온은 파일 접근을 대신 허락하지 않는다
extern "C" __declspec(dllexport) BOOL __stdcall IsAccessiblePath(HWND, LONG, LPCVOID, LPCVOID) { return FALSE; }
BOOL WINAPI DllMain(HINSTANCE h, DWORD r, LPVOID) {
    if (r == DLL_PROCESS_ATTACH) { g_inst = h; DisableThreadLibraryCalls(h); g_on = (HBITMAP)LoadImageW(h, MAKEINTRESOURCEW(101), IMAGE_BITMAP, 0, 0, LR_CREATEDIBSECTION); g_off = (HBITMAP)LoadImageW(h, MAKEINTRESOURCEW(102), IMAGE_BITMAP, 0, 0, LR_CREATEDIBSECTION); }
    return TRUE; }
