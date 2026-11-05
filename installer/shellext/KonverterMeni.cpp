// Moderni meni u Explorer-u (Windows 11): „Konvertuj → u PDF / Word / PowerPoint / Excel / slike“.
//
// IExplorerCommand (glavna stavka sa podmenijem) u COM DLL-u koji Windows učitava preko
// „sparse“ MSIX paketa (AppxManifest.xml u istoj fascikli). DLL stoji u fascikli aplikacije:
// klik pokreće „Konverter fajlova.exe“ iz te fascikle sa --u <cilj> --odmah i izabranim fajlovima.
// Tekstovi su na jeziku iz podešavanja aplikacije (%APPDATA%\Konverter\podesavanja.json).
//
// Bez ATL/WRL: ručni IUnknown, da se DLL prevodi samo sa Windows SDK-om (cl + link).

#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <shlobj.h>
#include <shobjidl.h>
#include <shlwapi.h>
#include <new>
#include <string>
#include <vector>

#pragma comment(lib, "shlwapi.lib")
#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "shell32.lib")

// {7B1D4E2A-6C3F-4A8B-9E51-2F0D6C8A4B17}
static const CLSID CLSID_KonverterMeni = {0x7b1d4e2a, 0x6c3f, 0x4a8b, {0x9e, 0x51, 0x2f, 0x0d, 0x6c, 0x8a, 0x4b, 0x17}};

static HMODULE g_module = nullptr;
static LONG g_refs = 0;

// ---------------------------------------------------------------------- pomoćno

static std::wstring ModuleDir() {
    wchar_t buf[MAX_PATH * 4];
    DWORD n = GetModuleFileNameW(g_module, buf, ARRAYSIZE(buf));
    std::wstring p(buf, n);
    size_t slash = p.find_last_of(L"\\/");
    return slash == std::wstring::npos ? L"." : p.substr(0, slash);
}

static std::wstring AppExe() { return ModuleDir() + L"\\Konverter fajlova.exe"; }

static bool English() {
    // podesavanja.json: "jezik": "en" | "sr" | "sistem"
    wchar_t appdata[MAX_PATH];
    if (SUCCEEDED(SHGetFolderPathW(nullptr, CSIDL_APPDATA, nullptr, 0, appdata))) {
        std::wstring path = std::wstring(appdata) + L"\\Konverter\\podesavanja.json";
        HANDLE h = CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr, OPEN_EXISTING, 0, nullptr);
        if (h != INVALID_HANDLE_VALUE) {
            char data[65536];
            DWORD got = 0;
            ReadFile(h, data, sizeof(data) - 1, &got, nullptr);
            CloseHandle(h);
            data[got] = 0;
            std::string s(data);
            size_t k = s.find("\"jezik\"");
            if (k != std::string::npos) {
                size_t v = s.find('"', s.find(':', k) + 1);
                if (v != std::string::npos) {
                    std::string val = s.substr(v + 1, 2);
                    if (val == "en") return true;
                    if (val == "sr") return false;
                }
            }
        }
    }
    LANGID ui = GetUserDefaultUILanguage();
    return PRIMARYLANGID(ui) != 0x1a;   // LANG_SERBIAN/CROATIAN/BOSNIAN
}

static std::wstring Lower(std::wstring s) {
    for (auto& c : s) c = (wchar_t)towlower(c);
    return s;
}

enum Kind { K_PDF, K_OFFICE, K_IMAGE, K_OTHER };

static Kind KindOf(const std::wstring& path) {
    size_t dot = path.find_last_of(L'.');
    if (dot == std::wstring::npos) return K_OTHER;
    std::wstring e = Lower(path.substr(dot + 1));
    if (e == L"pdf") return K_PDF;
    static const wchar_t* office[] = {L"doc", L"docx", L"docm", L"dot", L"dotx", L"rtf", L"odt",
                                      L"ppt", L"pptx", L"pptm", L"pps", L"ppsx", L"pot", L"potx", L"odp",
                                      L"xls", L"xlsx", L"xlsm", L"xlsb", L"xlt", L"xltx", L"csv", L"ods"};
    for (auto o : office) if (e == o) return K_OFFICE;
    static const wchar_t* img[] = {L"png", L"jpg", L"jpeg", L"jfif", L"bmp", L"dib", L"gif", L"tif", L"tiff",
                                   L"webp", L"heic", L"heif"};
    for (auto i : img) if (e == i) return K_IMAGE;
    return K_OTHER;
}

static std::vector<std::wstring> Paths(IShellItemArray* items) {
    std::vector<std::wstring> out;
    if (!items) return out;
    DWORD n = 0;
    if (FAILED(items->GetCount(&n))) return out;
    for (DWORD i = 0; i < n; ++i) {
        IShellItem* it = nullptr;
        if (SUCCEEDED(items->GetItemAt(i, &it))) {
            PWSTR p = nullptr;
            if (SUCCEEDED(it->GetDisplayName(SIGDN_FILESYSPATH, &p))) {
                out.emplace_back(p);
                CoTaskMemFree(p);
            }
            it->Release();
        }
    }
    return out;
}

// ---------------------------------------------------------------------- stavke

struct Target {
    const wchar_t* key;      // --u
    const wchar_t* sr;
    const wchar_t* en;
    bool fromPdf;            // za PDF izvor; inače za Office/slike (cilj je PDF)
};

static const Target TARGETS[] = {
    {L"pdf", L"u PDF", L"to PDF", false},
    {L"docx", L"u Word", L"to Word", true},
    {L"pptx", L"u PowerPoint", L"to PowerPoint", true},
    {L"xlsx", L"u Excel", L"to Excel", true},
    {L"png", L"u slike (PNG)", L"to images (PNG)", true},
};

static bool Applies(const Target& t, const std::vector<std::wstring>& paths) {
    if (paths.empty()) return false;
    for (auto& p : paths) {
        Kind k = KindOf(p);
        if (t.fromPdf ? k != K_PDF : (k != K_OFFICE && k != K_IMAGE)) return false;
    }
    return true;
}

class Command;

class Enum : public IEnumExplorerCommand {
public:
    explicit Enum(std::vector<IExplorerCommand*> items) : items_(std::move(items)) {
        InterlockedIncrement(&g_refs);
    }
    ~Enum() {
        for (auto c : items_) c->Release();
        InterlockedDecrement(&g_refs);
    }
    IFACEMETHODIMP QueryInterface(REFIID riid, void** ppv) override {
        if (riid == IID_IUnknown || riid == IID_IEnumExplorerCommand) {
            *ppv = static_cast<IEnumExplorerCommand*>(this);
            AddRef();
            return S_OK;
        }
        *ppv = nullptr;
        return E_NOINTERFACE;
    }
    IFACEMETHODIMP_(ULONG) AddRef() override { return InterlockedIncrement(&ref_); }
    IFACEMETHODIMP_(ULONG) Release() override {
        LONG r = InterlockedDecrement(&ref_);
        if (!r) delete this;
        return r;
    }
    IFACEMETHODIMP Next(ULONG celt, IExplorerCommand** out, ULONG* fetched) override {
        ULONG n = 0;
        while (n < celt && pos_ < items_.size()) {
            out[n] = items_[pos_++];
            out[n]->AddRef();
            ++n;
        }
        if (fetched) *fetched = n;
        return n == celt ? S_OK : S_FALSE;
    }
    IFACEMETHODIMP Skip(ULONG celt) override {
        pos_ = (std::min)(items_.size(), pos_ + celt);
        return S_OK;
    }
    IFACEMETHODIMP Reset() override {
        pos_ = 0;
        return S_OK;
    }
    IFACEMETHODIMP Clone(IEnumExplorerCommand** out) override {
        *out = nullptr;
        return E_NOTIMPL;
    }

private:
    LONG ref_ = 1;
    std::vector<IExplorerCommand*> items_;
    size_t pos_ = 0;
};

class Command : public IExplorerCommand {
public:
    explicit Command(const Target* target) : target_(target) { InterlockedIncrement(&g_refs); }
    ~Command() { InterlockedDecrement(&g_refs); }

    IFACEMETHODIMP QueryInterface(REFIID riid, void** ppv) override {
        if (riid == IID_IUnknown || riid == IID_IExplorerCommand) {
            *ppv = static_cast<IExplorerCommand*>(this);
            AddRef();
            return S_OK;
        }
        *ppv = nullptr;
        return E_NOINTERFACE;
    }
    IFACEMETHODIMP_(ULONG) AddRef() override { return InterlockedIncrement(&ref_); }
    IFACEMETHODIMP_(ULONG) Release() override {
        LONG r = InterlockedDecrement(&ref_);
        if (!r) delete this;
        return r;
    }

    IFACEMETHODIMP GetTitle(IShellItemArray*, LPWSTR* name) override {
        const wchar_t* t = target_ ? (English() ? target_->en : target_->sr) : (English() ? L"Convert" : L"Konvertuj");
        return SHStrDupW(t, name);
    }
    IFACEMETHODIMP GetIcon(IShellItemArray*, LPWSTR* icon) override {
        if (target_) {
            *icon = nullptr;
            return E_NOTIMPL;
        }
        std::wstring s = AppExe() + L",0";
        return SHStrDupW(s.c_str(), icon);
    }
    IFACEMETHODIMP GetToolTip(IShellItemArray*, LPWSTR* tip) override {
        *tip = nullptr;
        return E_NOTIMPL;
    }
    IFACEMETHODIMP GetCanonicalName(GUID* guid) override {
        *guid = target_ ? GUID_NULL : CLSID_KonverterMeni;
        return S_OK;
    }
    IFACEMETHODIMP GetState(IShellItemArray* items, BOOL, EXPCMDSTATE* state) override {
        auto paths = Paths(items);
        bool show = false;
        if (target_) {
            show = Applies(*target_, paths);
        } else {
            for (auto& t : TARGETS) show = show || Applies(t, paths);
        }
        *state = show ? ECS_ENABLED : ECS_HIDDEN;
        return S_OK;
    }
    IFACEMETHODIMP Invoke(IShellItemArray* items, IBindCtx*) override {
        if (!target_) return E_NOTIMPL;
        auto paths = Paths(items);
        if (paths.empty()) return S_OK;
        std::wstring exe = AppExe();
        std::wstring cmd = L"\"" + exe + L"\" --u " + target_->key + L" --odmah";
        for (auto& p : paths) cmd += L" \"" + p + L"\"";
        STARTUPINFOW si = {sizeof(si)};
        PROCESS_INFORMATION pi = {};
        std::vector<wchar_t> buf(cmd.begin(), cmd.end());
        buf.push_back(0);
        std::wstring dir = ModuleDir();
        if (CreateProcessW(exe.c_str(), buf.data(), nullptr, nullptr, FALSE, 0, nullptr, dir.c_str(), &si, &pi)) {
            CloseHandle(pi.hThread);
            CloseHandle(pi.hProcess);
            return S_OK;
        }
        return HRESULT_FROM_WIN32(GetLastError());
    }
    IFACEMETHODIMP GetFlags(EXPCMDFLAGS* flags) override {
        *flags = target_ ? ECF_DEFAULT : ECF_HASSUBCOMMANDS;
        return S_OK;
    }
    IFACEMETHODIMP EnumSubCommands(IEnumExplorerCommand** out) override {
        *out = nullptr;
        if (target_) return E_NOTIMPL;
        std::vector<IExplorerCommand*> items;
        for (auto& t : TARGETS) {
            auto c = new (std::nothrow) Command(&t);
            if (c) items.push_back(c);
        }
        auto e = new (std::nothrow) Enum(std::move(items));
        if (!e) return E_OUTOFMEMORY;
        *out = e;
        return S_OK;
    }

private:
    LONG ref_ = 1;
    const Target* target_;   // nullptr = glavna stavka „Konvertuj“
};

// ---------------------------------------------------------------------- COM

class Factory : public IClassFactory {
public:
    IFACEMETHODIMP QueryInterface(REFIID riid, void** ppv) override {
        if (riid == IID_IUnknown || riid == IID_IClassFactory) {
            *ppv = static_cast<IClassFactory*>(this);
            AddRef();
            return S_OK;
        }
        *ppv = nullptr;
        return E_NOINTERFACE;
    }
    IFACEMETHODIMP_(ULONG) AddRef() override { return 2; }
    IFACEMETHODIMP_(ULONG) Release() override { return 1; }
    IFACEMETHODIMP CreateInstance(IUnknown* outer, REFIID riid, void** ppv) override {
        *ppv = nullptr;
        if (outer) return CLASS_E_NOAGGREGATION;
        auto c = new (std::nothrow) Command(nullptr);
        if (!c) return E_OUTOFMEMORY;
        HRESULT hr = c->QueryInterface(riid, ppv);
        c->Release();
        return hr;
    }
    IFACEMETHODIMP LockServer(BOOL lock) override {
        lock ? InterlockedIncrement(&g_refs) : InterlockedDecrement(&g_refs);
        return S_OK;
    }
};

static Factory g_factory;

extern "C" BOOL WINAPI DllMain(HINSTANCE inst, DWORD reason, LPVOID) {
    if (reason == DLL_PROCESS_ATTACH) {
        g_module = inst;
        DisableThreadLibraryCalls(inst);
    }
    return TRUE;
}

STDAPI DllGetClassObject(REFCLSID clsid, REFIID riid, void** ppv) {
    if (clsid != CLSID_KonverterMeni) {
        *ppv = nullptr;
        return CLASS_E_CLASSNOTAVAILABLE;
    }
    return g_factory.QueryInterface(riid, ppv);
}

STDAPI DllCanUnloadNow() { return g_refs == 0 ? S_OK : S_FALSE; }
