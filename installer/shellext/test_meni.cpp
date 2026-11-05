// Proba DLL-a modernog menija bez registracije u Windows-u: DllGetClassObject -> IExplorerCommand,
// naslovi, stanja po vrsti fajla i pokretanje (umesto aplikacije pokreće zamenu koja upiše svoju
// komandnu liniju). Upotreba: test_meni.exe <fascikla sa DLL-om i zamenom> <izlaz.txt> fajl...
#include <windows.h>
#include <shlobj.h>
#include <shobjidl.h>
#include <cstdio>
#include <string>
#include <vector>

#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "shell32.lib")

static const CLSID CLSID_KonverterMeni = {0x7b1d4e2a, 0x6c3f, 0x4a8b, {0x9e, 0x51, 0x2f, 0x0d, 0x6c, 0x8a, 0x4b, 0x17}};
typedef HRESULT(STDAPICALLTYPE* GetClassObject)(REFCLSID, REFIID, void**);

int wmain(int argc, wchar_t** argv) {
    if (argc < 4) return 2;
    CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    std::wstring dll = std::wstring(argv[1]) + L"\\KonverterMeni.dll";
    HMODULE h = LoadLibraryW(dll.c_str());
    if (!h) { wprintf(L"LOAD FAIL %lu\n", GetLastError()); return 3; }
    auto get = (GetClassObject)GetProcAddress(h, "DllGetClassObject");
    IClassFactory* cf = nullptr;
    if (!get || FAILED(get(CLSID_KonverterMeni, IID_IClassFactory, (void**)&cf))) { wprintf(L"FACTORY FAIL\n"); return 4; }
    IExplorerCommand* root = nullptr;
    if (FAILED(cf->CreateInstance(nullptr, IID_IExplorerCommand, (void**)&root))) { wprintf(L"CREATE FAIL\n"); return 5; }

    std::vector<PIDLIST_ABSOLUTE> pidls;
    for (int i = 3; i < argc; ++i) {
        PIDLIST_ABSOLUTE p = nullptr;
        if (SUCCEEDED(SHParseDisplayName(argv[i], nullptr, &p, 0, nullptr))) pidls.push_back(p);
    }
    IShellItemArray* items = nullptr;
    if (FAILED(SHCreateShellItemArrayFromIDLists((UINT)pidls.size(), (PCIDLIST_ABSOLUTE_ARRAY)pidls.data(), &items))) {
        wprintf(L"ITEMS FAIL\n"); return 6;
    }
    LPWSTR title = nullptr;
    root->GetTitle(items, &title);
    EXPCMDSTATE st;
    root->GetState(items, FALSE, &st);
    EXPCMDFLAGS fl;
    root->GetFlags(&fl);
    wprintf(L"ROOT %s state=%d flags=%d\n", title, (int)st, (int)fl);
    CoTaskMemFree(title);
    IEnumExplorerCommand* en = nullptr;
    root->EnumSubCommands(&en);
    IExplorerCommand* sub = nullptr;
    ULONG got = 0;
    IExplorerCommand* first_visible = nullptr;
    while (en && en->Next(1, &sub, &got) == S_OK && got == 1) {
        LPWSTR t = nullptr;
        sub->GetTitle(items, &t);
        sub->GetState(items, FALSE, &st);
        wprintf(L"SUB %s state=%d\n", t, (int)st);
        CoTaskMemFree(t);
        if (st == ECS_ENABLED && !first_visible) { first_visible = sub; first_visible->AddRef(); }
        sub->Release();
    }
    if (first_visible) {
        HRESULT hr = first_visible->Invoke(items, nullptr);
        wprintf(L"INVOKE hr=0x%08lx\n", (unsigned long)hr);
        first_visible->Release();
    }
    if (en) en->Release();
    items->Release();
    root->Release();
    cf->Release();
    for (auto p : pidls) CoTaskMemFree(p);
    return 0;
}
