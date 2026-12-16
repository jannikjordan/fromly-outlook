// Load test host for the Fromly COM add-in: drives it the way Outlook does, with no Outlook.
// Exit code 0 when every call succeeds and GetCustomUI returns well-formed customUI XML.
// Build the x64 and x86 variants with Build-LoadHost.ps1: Outlook ships in both bitnesses and
// each one reads a different registry view.
//
// The Office interfaces are dual, so they derive from IDispatch and list their methods in DispId
// order (see src/Fromly/Interop/OfficeInterfaces.cs). A wrong order makes the calls below fail.
#include <windows.h>
#include <oleauto.h>
#include <msxml6.h>
#include <stdio.h>

static const IID IID_IDTExtensibility2 = {0xB65AD801, 0xABAF, 0x11D0, {0xBB, 0x8B, 0x00, 0xA0, 0xC9, 0x0F, 0x27, 0x44}};
static const IID IID_IRibbonExtensibility = {0x000C0396, 0x0000, 0x0000, {0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46}};

struct IDTExtensibility2 : IDispatch {
    virtual HRESULT STDMETHODCALLTYPE OnConnection(IDispatch* app, int mode, IDispatch* addin, SAFEARRAY** custom) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnDisconnection(int mode, SAFEARRAY** custom) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnAddInsUpdate(SAFEARRAY** custom) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnStartupComplete(SAFEARRAY** custom) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnBeginShutdown(SAFEARRAY** custom) = 0;
};

struct IRibbonExtensibility : IDispatch {
    virtual HRESULT STDMETHODCALLTYPE GetCustomUI(BSTR ribbonId, BSTR* xml) = 0;
};

// Stand-in for Outlook.Application: it answers IDispatch only, so the add-in's cast to
// Outlook.Application fails and OnConnection takes its logged error path.
struct DummyApp : IDispatch {
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** out) override {
        if (riid == IID_IUnknown || riid == IID_IDispatch) { *out = this; return S_OK; }
        *out = nullptr;
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return 2; }
    ULONG STDMETHODCALLTYPE Release() override { return 1; }
    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT* n) override { *n = 0; return S_OK; }
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT, LCID, ITypeInfo**) override { return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID, LPOLESTR*, UINT, LCID, DISPID*) override { return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE Invoke(DISPID, REFIID, LCID, WORD, DISPPARAMS*, VARIANT*, EXCEPINFO*, UINT*) override { return E_NOTIMPL; }
};

static int g_failures = 0;

static HRESULT Report(const char* step, HRESULT hr) {
    printf("%-34s 0x%08lX %s\n", step, static_cast<unsigned long>(hr), SUCCEEDED(hr) ? "ok" : "FAILED");
    if (FAILED(hr)) g_failures++;
    return hr;
}

static void Fail(const char* step, const char* why) {
    printf("%-34s %s\n", step, why);
    g_failures++;
}

static bool IsElevated() {
    HANDLE token = nullptr;
    TOKEN_ELEVATION elevation = {};
    DWORD size = 0;
    bool elevated = false;
    if (OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, &token)) {
        elevated = GetTokenInformation(token, TokenElevation, &elevation, sizeof(elevation), &size) && elevation.TokenIsElevated;
        CloseHandle(token);
    }
    return elevated;
}

// The XML must parse and its root must be customUI, which is what Outlook's ribbon loader needs.
static void CheckRibbonXml(BSTR xml) {
    if (xml == nullptr || SysStringLen(xml) == 0) { Fail("ribbon XML", "FAILED GetCustomUI returned no XML"); return; }
    IXMLDOMDocument2* doc = nullptr;
    HRESULT hr = CoCreateInstance(__uuidof(DOMDocument60), nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&doc));
    if (FAILED(hr)) { Report("create MSXML6 DOMDocument60", hr); return; }
    VARIANT_BOOL ok = VARIANT_FALSE;
    hr = doc->loadXML(xml, &ok);
    IXMLDOMElement* root = nullptr;
    BSTR name = nullptr;
    if (SUCCEEDED(hr) && ok == VARIANT_TRUE && SUCCEEDED(doc->get_documentElement(&root)) && root != nullptr &&
        SUCCEEDED(root->get_nodeName(&name)) && wcscmp(name, L"customUI") == 0) {
        printf("%-34s ok root=customUI, %u chars\n", "ribbon XML", SysStringLen(xml));
    } else {
        Fail("ribbon XML", "FAILED not well-formed or root is not customUI");
    }
    SysFreeString(name);
    if (root) root->Release();
    doc->Release();
}

int wmain() {
#ifdef _WIN64
    const char* arch = "x64";
#else
    const char* arch = "x86";
#endif
    printf("loadhost %s, elevated=%s\n", arch, IsElevated() ? "yes" : "no");

    // The CLR's wrapper may release the app after OnConnection returns (GC, CoUninitialize),
    // so it must outlive the whole COM session, not just the block that uses it.
    DummyApp app;

    if (Report("CoInitializeEx (STA)", CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED)) != S_OK) return 1;

    CLSID clsid;
    IDTExtensibility2* ext = nullptr;
    IRibbonExtensibility* ribbon = nullptr;
    HRESULT hr = Report("CLSIDFromProgID Fromly.Connect", CLSIDFromProgID(L"Fromly.Connect", &clsid));
    if (SUCCEEDED(hr)) hr = Report("CoCreateInstance (in-proc)", CoCreateInstance(clsid, nullptr, CLSCTX_INPROC_SERVER, IID_IDTExtensibility2, reinterpret_cast<void**>(&ext)));
    if (SUCCEEDED(hr)) hr = Report("QueryInterface IRibbonExtensibility", ext->QueryInterface(IID_IRibbonExtensibility, reinterpret_cast<void**>(&ribbon)));

    if (SUCCEEDED(hr)) {
        SAFEARRAY* custom = SafeArrayCreateVector(VT_VARIANT, 0, 0);
        if (custom == nullptr) {
            Fail("SafeArrayCreateVector", "FAILED out of memory");
        } else {
            Report("OnConnection (startup, dummy app)", ext->OnConnection(&app, 1, nullptr, &custom));
            Report("OnStartupComplete", ext->OnStartupComplete(&custom));

            BSTR id = SysAllocString(L"Microsoft.Outlook.Mail.Compose");
            BSTR xml = nullptr;
            if (SUCCEEDED(Report("GetCustomUI", ribbon->GetCustomUI(id, &xml)))) CheckRibbonXml(xml);
            SysFreeString(id);
            SysFreeString(xml);

            Report("OnBeginShutdown", ext->OnBeginShutdown(&custom));
            Report("OnDisconnection (host shutdown)", ext->OnDisconnection(0, &custom));
            SafeArrayDestroy(custom);
        }
    }

    if (ribbon) ribbon->Release();
    if (ext) ext->Release();
    CoUninitialize();
    printf(g_failures == 0 ? "PASS\n" : "FAIL (%d)\n", g_failures);
    return g_failures == 0 ? 0 : 1;
}
