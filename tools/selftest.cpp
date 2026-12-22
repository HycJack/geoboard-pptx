// selftest.cpp - checks the GeoBoard control without PowerPoint.
//
// It creates the control from its CLSID and checks:
//   1. the IGeoBoard dual interface answers the point properties, the
//      read-only values derived from them, Reset, and the view properties;
//   2. the same properties work through IDispatch (the path a script host
//      uses), including GetIDsOfNames and a put followed by a get;
//   3. changing the construction or the view through the interface raises
//      the Change event on the control's connection point, with the right
//      argument; both connection enumerators list the one point and sink;
//   4. IPersistStorage saves and loads the points and the view (a points-only
//      storage loads with the default view), and the EMF the control hands to
//      the slide changes with the view;
//   5. IDataObject says what formats it serves: QueryGetData,
//      EnumFormatEtc (with Skip/Reset/Clone) and GetCanonicalFormatEtc;
//   6. the grid: Snap reads 0, takes a step in [0.05, 5], refuses anything
//      else, survives a save/load round trip (a 24-byte view stream from an
//      older build loads with snapping off), changes the EMF, and
//      TranslateAccelerator takes the control's keys and leaves the rest;
//   7. undo: every change to the construction, the view or the grid is one
//      undo step (a put of the value already there is none), 32 steps deep,
//      through the interface, through IDispatch (CanUndo 16, Undo 102) and
//      with Ctrl+Z through TranslateAccelerator;
//   8. the OLE contract details: QueryGetData/GetData refuse lindex other
//      than -1 and aspects other than content, the DAdvise family answers
//      OLE_E_ADVISENOTSUPPORTED, SetExtent/GetExtent take only a content
//      aspect and only a positive size;
//   9. view advice (IViewObject::SetAdvise/GetAdvise): the aspect and the
//      flags are kept, an aspect the control does not draw is refused,
//      a change calls OnViewChange, ADVF_PRIMEFIRST fires at once and
//      ADVF_ONLYONCE ends the advice after the first change;
//  10. the control half of the OLE contract: FreezeEvents stops the Change
//      events until unfrozen, OnMnemonic answers S_FALSE,
//      DoVerb(OLEIVERB_DISCARDUNDOSTATE) drops the undo history, Draw refuses
//      a null hdc/bounds; and Ctrl+arrows pan the view
//      (TranslateAccelerator, a tenth of the view, a fifth with Shift, undone
//      with one Undo). Draw's lprcBounds is given in HIMETRIC units (the units
//      GetExtent reports, finding 96) and the picture lands at that size on
//      the DC and nowhere else.
//
// Build (x64, from a Developer Command Prompt or with vcvars64.bat called):
//   cl /nologo /EHsc /Fe:selftest.exe tools\selftest.cpp ole32.lib oleaut32.lib gdi32.lib user32.lib
// Run:
//   selftest.exe
// Exit code 0 means every check passed.

#include <windows.h>
#include <ole2.h>
#include <ocidl.h>
#include <olectl.h>
#include <winver.h>
#include <limits.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <wchar.h>
#include <math.h>
#include <initguid.h>

// The GUIDs of geo_ctl.idl. Kept here so the tool does not need GeoBoard.tlb
// to be importable at build time.
DEFINE_GUID(CLSID_GeoBoard, 0xa3f5b2c1, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
DEFINE_GUID(LIBID_GeoBoardLib, 0xa3f5b2c2, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
DEFINE_GUID(CLSID_GeoPropPage, 0xa3f5b2c5, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
DEFINE_GUID(IID_IGeoBoard, 0xa3f5b2c3, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
DEFINE_GUID(IID_IGeoBoardEvents, 0xa3f5b2c4, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
// The two OLE interfaces the property page check uses (defined here so the
// tool does not have to link uuid.lib; the values are the standard ones).
DEFINE_GUID(IID_ISpecifyPropertyPages, 0xb196b28b, 0xbab4, 0x101a, 0xb6, 0x9c, 0x00, 0xaa, 0x00, 0x34, 0x1d, 0x07);
DEFINE_GUID(IID_IPropertyPage, 0xb196b28d, 0xbab4, 0x101a, 0xb6, 0x9c, 0x00, 0xaa, 0x00, 0x34, 0x1d, 0x07);
DEFINE_GUID(IID_IPropertyPageSite, 0xb196b28c, 0xbab4, 0x101a, 0xb6, 0x9c, 0x00, 0xaa, 0x00, 0x34, 0x1d, 0x07);
// The page dialog's field IDs, from src\geo_prop.h.
#define IDC_PROP_AX 1001
#define IDC_PROP_AY 1002
#define IDC_PROP_BX 1003
#define IDC_PROP_BY 1004
#define IDC_PROP_CX 1005
#define IDC_PROP_CY 1006
#define IDC_PROP_DX 1007
#define IDC_PROP_DY 1008
#define IDC_PROP_ZOOM 1009
#define IDC_PROP_VCX 1010
#define IDC_PROP_VCY 1011
#define IDC_PROP_SNAP 1012
#define IDC_PROP_RADIUS 1013
#define IDC_PROP_E 1014
#define IDC_PROP_F 1015

// IGeoBoard, in IDL declaration order (a dual interface also carries the
// IDispatch methods in front of its own).
struct IGeoBoard : public IDispatch {
    virtual HRESULT STDMETHODCALLTYPE get_A_X(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_A_X(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_A_Y(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_A_Y(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_B_X(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_B_X(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_B_Y(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_B_Y(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_C_X(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_C_X(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_C_Y(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_C_Y(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_D_X(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_D_X(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_D_Y(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_D_Y(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_E_X(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_E_Y(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Radius(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE Reset(void) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_ViewCenterX(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_ViewCenterX(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_ViewCenterY(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_ViewCenterY(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Zoom(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_Zoom(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE ResetView(void) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Snap(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_Snap(double v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_CanUndo(VARIANT_BOOL *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE Undo(void) = 0;
    virtual HRESULT STDMETHODCALLTYPE FitView(void) = 0;
    virtual HRESULT STDMETHODCALLTYPE SetPoint(long index, double x, double y) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_HasIntersection(VARIANT_BOOL *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_CanRedo(VARIANT_BOOL *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE Redo(void) = 0;
    virtual HRESULT STDMETHODCALLTYPE SetView(double cx, double cy, double zoom) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_F_X(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_F_Y(double *v) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_HasSecondIntersection(VARIANT_BOOL *v) = 0;
};

static int g_checks, g_failed;

static void check(bool ok, const char *what) {
    ++g_checks;
    if (!ok) ++g_failed;
    printf("%s  %s\n", ok ? "ok  " : "FAIL", what);
    fflush(stdout);   // so a check that hangs shows where it stopped
}

// The version resource of the GeoBoard DLL that is loaded in this process
// (finding 87: PRODUCTVERSION was never bumped, so the fixed ProductVersion
// field said 0.25.0.0 while FileVersion and both strings said the current
// release). Returns the four fixed numbers in `file` and `product`; false when
// the resource cannot be read. The DLL path comes from the loaded module,
// which is the one the CLSID just created the control from.
static bool dll_version_resource(DWORD *fileMS, DWORD *fileLS,
                                 DWORD *prodMS, DWORD *prodLS) {
    HMODULE mod = GetModuleHandleA("GeoBoard.dll");
    char path[MAX_PATH];
    if (!mod || !GetModuleFileNameA(mod, path, MAX_PATH)) return false;
    DWORD dummy = 0;
    DWORD size = GetFileVersionInfoSizeA(path, &dummy);
    if (!size) return false;
    BYTE *data = (BYTE *)malloc(size);
    if (!data) return false;
    bool ok = false;
    if (GetFileVersionInfoA(path, 0, size, data)) {
        VS_FIXEDFILEINFO *fi = NULL;
        UINT n = 0;
        if (VerQueryValueA(data, "\\", (void **)&fi, &n) && fi && n >= sizeof *fi &&
            fi->dwSignature == 0xFEEF04BD) {
            *fileMS = fi->dwFileVersionMS; *fileLS = fi->dwFileVersionLS;
            *prodMS = fi->dwProductVersionMS; *prodLS = fi->dwProductVersionLS;
            ok = true;
        }
    }
    free(data);
    return ok;
}

// The version string the resource holds for one key ("FileVersion" /
// "ProductVersion"), as "a.b.c.d"; empty when it is not there.
static void dll_version_string(const char *key, char *out, size_t n) {
    out[0] = 0;
    HMODULE mod = GetModuleHandleA("GeoBoard.dll");
    char path[MAX_PATH];
    if (!mod || !GetModuleFileNameA(mod, path, MAX_PATH)) return;
    DWORD dummy = 0;
    DWORD size = GetFileVersionInfoSizeA(path, &dummy);
    if (!size) return;
    BYTE *data = (BYTE *)malloc(size);
    if (!data) return;
    if (GetFileVersionInfoA(path, 0, size, data)) {
        char q[128];
        sprintf(q, "\\StringFileInfo\\040904b0\\%s", key);
        char *s = NULL;
        UINT len = 0;
        if (VerQueryValueA(data, q, (void **)&s, &len) && s) {
            strncpy(out, s, n - 1);
            out[n - 1] = 0;
        }
    }
    free(data);
}

static void format_version(DWORD ms, DWORD ls, char *out, size_t n) {
    (void)n;
    sprintf(out, "%u.%u.%u.%u", HIWORD(ms), LOWORD(ms), HIWORD(ls), LOWORD(ls));
}

static bool approx(double a, double b) {
    double d = a - b;
    if (d < 0) d = -d;
    double scale = fabs(a) + fabs(b) + 1.0;
    return d <= 1e-9 * scale;
}

// The bytes of the EMF the control hands to the slide for the given format,
// or NULL when there is none. Free the result with free().
static BYTE *emf_bits(IDataObject *data, const FORMATETC *fe, UINT *size) {
    *size = 0;
    STGMEDIUM m;
    if (FAILED(data->GetData((FORMATETC *)fe, &m))) return NULL;
    if (m.tymed != TYMED_ENHMF || !m.hEnhMetaFile) { ReleaseStgMedium(&m); return NULL; }
    UINT n = GetEnhMetaFileBits(m.hEnhMetaFile, 0, NULL);
    BYTE *buf = n ? (BYTE *)malloc(n) : NULL;
    if (buf) GetEnhMetaFileBits(m.hEnhMetaFile, n, buf);
    ReleaseStgMedium(&m);
    *size = n;
    return buf;
}

// IViewObject::Draw takes lprcBounds in HIMETRIC units (0.01 mm), the same
// units SetExtent/GetExtent exchange, not the device pixels of the DC. This is
// the rectangle that asks for a w x h pixel picture on a DC of this DPI
// (finding 96).
static RECTL himetric_bounds(HDC dc, int w, int h) {
    int dx = dc ? GetDeviceCaps(dc, LOGPIXELSX) : 0;
    int dy = dc ? GetDeviceCaps(dc, LOGPIXELSY) : 0;
    if (dx <= 0) dx = 96;
    if (dy <= 0) dy = 96;
    RECTL r;
    r.left = 0;
    r.top = 0;
    r.right = (LONG)((LONGLONG)w * 2540 / dx);
    r.bottom = (LONG)((LONGLONG)h * 2540 / dy);
    return r;
}

// How many pixels of one colour the control's own picture holds, rendered
// through IViewObject::Draw into a DIB of the given size. The grid is the only
// thing drawn in its own colour (RGB(229,232,238)), so a check can see whether
// the grid is there at all.
static int drawn_pixels(IViewObject *vo, int w, int h, COLORREF col) {
    HDC screen = GetDC(NULL);
    HDC mem = screen ? CreateCompatibleDC(screen) : NULL;
    BITMAPINFO bi;
    ZeroMemory(&bi, sizeof bi);
    bi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bi.bmiHeader.biWidth = w;
    bi.bmiHeader.biHeight = -h;   // top-down, so the rows are in paint order
    bi.bmiHeader.biPlanes = 1;
    bi.bmiHeader.biBitCount = 32;
    bi.bmiHeader.biCompression = BI_RGB;
    void *bits = NULL;
    HBITMAP bmp = mem ? CreateDIBSection(screen, &bi, DIB_RGB_COLORS, &bits, NULL, 0) : NULL;
    int count = 0;
    if (bmp && bits) {
        HGDIOBJ old = SelectObject(mem, bmp);
        RECTL r = himetric_bounds(mem, w, h);
        if (SUCCEEDED(vo->Draw(DVASPECT_CONTENT, -1, NULL, NULL, NULL, mem, &r, NULL, NULL, 0))) {
            DWORD want = ((DWORD)GetRValue(col) << 16) | ((DWORD)GetGValue(col) << 8) |
                         (DWORD)GetBValue(col);
            const DWORD *px = (const DWORD *)bits;
            for (int i = 0; i < w * h; i++)
                if ((px[i] & 0xFFFFFF) == want) ++count;
        }
        SelectObject(mem, old);
    }
    if (bmp) DeleteObject(bmp);
    if (mem) DeleteDC(mem);
    if (screen) ReleaseDC(NULL, screen);
    return count;
}

// How many non-white pixels a Draw of the picture leaves in a DIB of the given
// size (0 when Draw was refused and drew nothing); *hrOut gets Draw's HRESULT.
// Used to see that a refused aspect or index draws nothing at all.
static int drawn_nonwhite(IViewObject *vo, int w, int h, LONG index, HRESULT *hrOut) {
    HDC screen = GetDC(NULL);
    HDC mem = screen ? CreateCompatibleDC(screen) : NULL;
    BITMAPINFO bi;
    ZeroMemory(&bi, sizeof bi);
    bi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bi.bmiHeader.biWidth = w;
    bi.bmiHeader.biHeight = -h;
    bi.bmiHeader.biPlanes = 1;
    bi.bmiHeader.biBitCount = 32;
    bi.bmiHeader.biCompression = BI_RGB;
    void *bits = NULL;
    HBITMAP bmp = mem ? CreateDIBSection(screen, &bi, DIB_RGB_COLORS, &bits, NULL, 0) : NULL;
    int count = 0;
    HRESULT hr = E_FAIL;
    if (bmp && bits) {
        HGDIOBJ old = SelectObject(mem, bmp);
        RECT all = { 0, 0, w, h };
        FillRect(mem, &all, (HBRUSH)GetStockObject(WHITE_BRUSH));
        RECTL r = himetric_bounds(mem, w, h);
        hr = vo->Draw(DVASPECT_CONTENT, index, NULL, NULL, NULL, mem, &r, NULL, NULL, 0);
        if (SUCCEEDED(hr)) {
            const DWORD *px = (const DWORD *)bits;
            for (int i = 0; i < w * h; i++)
                if ((px[i] & 0xFFFFFF) != 0xFFFFFF) ++count;
        }
        SelectObject(mem, old);
    }
    if (bmp) DeleteObject(bmp);
    if (mem) DeleteDC(mem);
    if (screen) ReleaseDC(NULL, screen);
    if (hrOut) *hrOut = hr;
    return count;   // 0 when the request was refused and nothing was drawn
}

// Draw the picture into a white w x h DIB with lprcBounds given in HIMETRIC
// units, and count the non-white pixels inside and outside the rectangle those
// units name in pixels at the DC's DPI (finding 96). *outHr gets Draw's result.
static int drawn_outside_bounds(IViewObject *vo, int w, int h, LONG himW, LONG himH, int *insideOut,
                                HRESULT *outHr) {
    HDC screen = GetDC(NULL);
    HDC mem = screen ? CreateCompatibleDC(screen) : NULL;
    BITMAPINFO bi;
    ZeroMemory(&bi, sizeof bi);
    bi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bi.bmiHeader.biWidth = w;
    bi.bmiHeader.biHeight = -h;
    bi.bmiHeader.biPlanes = 1;
    bi.bmiHeader.biBitCount = 32;
    bi.bmiHeader.biCompression = BI_RGB;
    void *bits = NULL;
    HBITMAP bmp = mem ? CreateDIBSection(screen, &bi, DIB_RGB_COLORS, &bits, NULL, 0) : NULL;
    int inside = 0, outside = 0;
    HRESULT hr = E_FAIL;
    if (bmp && bits) {
        HGDIOBJ old = SelectObject(mem, bmp);
        RECT all = { 0, 0, w, h };
        FillRect(mem, &all, (HBRUSH)GetStockObject(WHITE_BRUSH));
        RECTL r = { 0, 0, himW, himH };
        hr = vo->Draw(DVASPECT_CONTENT, -1, NULL, NULL, NULL, mem, &r, NULL, NULL, 0);
        if (SUCCEEDED(hr)) {
            // Where the bounds land in pixels: the conversion the contract's
            // HIMETRIC units ask for, worked out here from the DC's DPI.
            int dx = GetDeviceCaps(mem, LOGPIXELSX), dy = GetDeviceCaps(mem, LOGPIXELSY);
            if (dx <= 0) dx = 96;
            if (dy <= 0) dy = 96;
            int pw = (int)(((LONGLONG)himW * dx + 1270) / 2540);
            int ph = (int)(((LONGLONG)himH * dy + 1270) / 2540);
            const DWORD *px = (const DWORD *)bits;
            for (int y = 0; y < h; y++)
                for (int x = 0; x < w; x++)
                    if ((px[y * w + x] & 0xFFFFFF) != 0xFFFFFF) {
                        if (x < pw && y < ph) ++inside;
                        else ++outside;
                    }
        }
        SelectObject(mem, old);
    }
    if (bmp) DeleteObject(bmp);
    if (mem) DeleteDC(mem);
    if (screen) ReleaseDC(NULL, screen);
    if (insideOut) *insideOut = inside;
    if (outHr) *outHr = hr;
    return outside;
}
// A scratch IStorage backed by memory, so the persistence checks need no file.
static IStorage *scratch_storage() {
    ILockBytes *lb = NULL;
    if (FAILED(CreateILockBytesOnHGlobal(NULL, TRUE, &lb))) return NULL;
    IStorage *stg = NULL;
    HRESULT hr = StgCreateDocfileOnILockBytes(lb, STGM_CREATE | STGM_READWRITE | STGM_SHARE_EXCLUSIVE, 0, &stg);
    lb->Release();
    return SUCCEEDED(hr) ? stg : NULL;
}

// A sink for IGeoBoardEvents: the event is dispid 1 with one BSTR argument.
class Sink : public IDispatch {
public:
    Sink() : refs(1), changes(0) { last[0] = 0; }
    STDMETHODIMP QueryInterface(REFIID riid, void **out) {
        if (!out) return E_POINTER;
        if (riid == IID_IUnknown || riid == IID_IDispatch) { *out = this; AddRef(); return S_OK; }
        *out = NULL;
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return ++refs; }
    STDMETHODIMP_(ULONG) Release() { ULONG n = --refs; if (n == 0) delete this; return n; }
    STDMETHODIMP GetTypeInfoCount(UINT *count) { if (count) *count = 0; return S_OK; }
    STDMETHODIMP GetTypeInfo(UINT, LCID, ITypeInfo **ti) { if (ti) *ti = NULL; return E_NOTIMPL; }
    STDMETHODIMP GetIDsOfNames(REFIID, LPOLESTR *, UINT, LCID, DISPID *) { return E_NOTIMPL; }
    STDMETHODIMP Invoke(DISPID id, REFIID, LCID, WORD, DISPPARAMS *params,
                        VARIANT *result, EXCEPINFO *, UINT *) {
        if (id == 1 && params && params->cArgs >= 1) {
            VARIANTARG *arg = &params->rgvarg[params->cArgs - 1];
            if (arg->vt == VT_BSTR) {
                last[0] = 0;
                if (arg->bstrVal)
                    WideCharToMultiByte(CP_ACP, 0, arg->bstrVal, -1, last, sizeof(last), NULL, NULL);
            }
            ++changes;
        }
        if (result) VariantInit(result);
        return S_OK;
    }
    int refs;
    int changes;
    char last[64];
};

// A sink for IViewObject::SetAdvise: counts OnViewChange calls and remembers
// the aspect each one named.
class ViewSink : public IAdviseSink {
public:
    ViewSink() : refs(1), views(0), lastAspect(0) {}
    STDMETHODIMP QueryInterface(REFIID riid, void **out) {
        if (!out) return E_POINTER;
        if (riid == IID_IUnknown || riid == IID_IAdviseSink) { *out = this; AddRef(); return S_OK; }
        *out = NULL;
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return ++refs; }
    STDMETHODIMP_(ULONG) Release() { ULONG n = --refs; if (n == 0) delete this; return n; }
    STDMETHODIMP_(void) OnDataChange(FORMATETC *, STGMEDIUM *) {}
    STDMETHODIMP_(void) OnViewChange(DWORD aspect, LONG) { ++views; lastAspect = aspect; }
    STDMETHODIMP_(void) OnRename(LPMONIKER) {}
    STDMETHODIMP_(void) OnSave() {}
    STDMETHODIMP_(void) OnClose() {}
    int refs;
    int views;
    DWORD lastAspect;
};

// A view sink that counts how many of its kind are alive, so a sink freed by
// its own re-advice is observable (finding 66).
static int g_liveSinks = 0;
class LiveViewSink : public IAdviseSink {
public:
    LiveViewSink() : refs(1), views(0) { ++g_liveSinks; }
    STDMETHODIMP QueryInterface(REFIID riid, void **out) {
        if (!out) return E_POINTER;
        if (riid == IID_IUnknown || riid == IID_IAdviseSink) { *out = this; AddRef(); return S_OK; }
        *out = NULL;
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return ++refs; }
    STDMETHODIMP_(ULONG) Release() {
        ULONG n = (ULONG)--refs;
        if (n == 0) { --g_liveSinks; delete this; }
        return n;
    }
    STDMETHODIMP_(void) OnDataChange(FORMATETC *, STGMEDIUM *) {}
    STDMETHODIMP_(void) OnViewChange(DWORD, LONG) { ++views; }
    STDMETHODIMP_(void) OnRename(LPMONIKER) {}
    STDMETHODIMP_(void) OnSave() {}
    STDMETHODIMP_(void) OnClose() {}
    int refs;
    int views;
};

// A view sink that re-enters the control from inside OnViewChange: a container
// is allowed to clear or replace its view advice while it is being notified
// (finding 61).
class ReentrantViewSink : public IAdviseSink {
public:
    explicit ReentrantViewSink(IViewObject *vo)
        : refs(1), views(0), vo(vo), other(NULL), clear(false) {}
    STDMETHODIMP QueryInterface(REFIID riid, void **out) {
        if (!out) return E_POINTER;
        if (riid == IID_IUnknown || riid == IID_IAdviseSink) { *out = this; AddRef(); return S_OK; }
        *out = NULL;
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return ++refs; }
    STDMETHODIMP_(ULONG) Release() { ULONG n = --refs; if (n == 0) delete this; return n; }
    STDMETHODIMP_(void) OnDataChange(FORMATETC *, STGMEDIUM *) {}
    STDMETHODIMP_(void) OnViewChange(DWORD aspect, LONG) {
        ++views;
        if (!vo) return;
        if (clear) vo->SetAdvise(DVASPECT_CONTENT, 0, NULL);
        else if (other) vo->SetAdvise(DVASPECT_CONTENT, 0, other);
    }
    STDMETHODIMP_(void) OnRename(LPMONIKER) {}
    STDMETHODIMP_(void) OnSave() {}
    STDMETHODIMP_(void) OnClose() {}
    int refs;
    int views;
    IViewObject *vo;
    IAdviseSink *other;
    bool clear;
};

// A client site plus its in-place site: the selftest drives the in-place
// activation contract with it (what the control tells the site and in which
// order, and that a change of site leaves the in-place state first). No frame
// is handed out: the control copes with m_frame == NULL.
class FakeSite : public IOleClientSite, public IOleInPlaceSite {
public:
    explicit FakeSite(HWND host) : refs(1), host(host), live(0), uiActive(0),
                                   uiUndoArg(-1), saves(0), failSave(false), canActivate(0) {}
    STDMETHODIMP QueryInterface(REFIID riid, void **out) {
        if (!out) return E_POINTER;
        *out = NULL;
        if (riid == IID_IUnknown || riid == IID_IOleClientSite)
            *out = static_cast<IOleClientSite *>(this);
        else if (riid == IID_IOleInPlaceSite)
            *out = static_cast<IOleInPlaceSite *>(this);
        else if (riid == IID_IOleWindow)
            *out = static_cast<IOleWindow *>(static_cast<IOleInPlaceSite *>(this));
        if (*out) { AddRef(); return S_OK; }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return ++refs; }
    STDMETHODIMP_(ULONG) Release() { ULONG n = --refs; if (n == 0) delete this; return n; }
    // IOleClientSite
    STDMETHODIMP SaveObject() { ++saves; return failSave ? E_FAIL : S_OK; }
    STDMETHODIMP GetMoniker(DWORD, DWORD, IMoniker **m) { if (m) *m = NULL; return E_NOTIMPL; }
    STDMETHODIMP GetContainer(IOleContainer **c) { if (c) *c = NULL; return E_NOINTERFACE; }
    STDMETHODIMP ShowObject() { return S_OK; }
    STDMETHODIMP OnShowWindow(BOOL) { return S_OK; }
    STDMETHODIMP RequestNewObjectLayout() { return E_NOTIMPL; }
    // IOleWindow, through IOleInPlaceSite
    STDMETHODIMP GetWindow(HWND *w) { if (!w) return E_POINTER; *w = host; return S_OK; }
    STDMETHODIMP ContextSensitiveHelp(BOOL) { return E_NOTIMPL; }
    // IOleInPlaceSite
    STDMETHODIMP CanInPlaceActivate() { ++canActivate; return S_OK; }
    STDMETHODIMP OnInPlaceActivate() { ++live; return S_OK; }
    STDMETHODIMP OnInPlaceDeactivate() { --live; return S_OK; }
    STDMETHODIMP GetWindowContext(IOleInPlaceFrame **frame, IOleInPlaceUIWindow **doc,
                                  LPRECT pos, LPRECT clip, LPOLEINPLACEFRAMEINFO fi) {
        if (frame) *frame = NULL;
        if (doc) *doc = NULL;
        if (pos) { pos->left = 0; pos->top = 0; pos->right = 320; pos->bottom = 200; }
        if (clip) *clip = *pos;
        if (fi) fi->cb = sizeof(OLEINPLACEFRAMEINFO);
        return S_OK;
    }
    STDMETHODIMP Scroll(SIZE) { return E_NOTIMPL; }
    STDMETHODIMP OnScroll(SIZE) { return E_NOTIMPL; }
    STDMETHODIMP DiscardUndoState() { return S_OK; }
    STDMETHODIMP DeactivateAndUndo() { return S_OK; }
    STDMETHODIMP OnPosRectChange(LPCRECT) { return S_OK; }
    STDMETHODIMP OnUIActivate() { ++uiActive; return S_OK; }
    STDMETHODIMP OnUIDeactivate(BOOL undo) { --uiActive; uiUndoArg = undo ? 1 : 0; return S_OK; }
    int refs;
    HWND host;
    int live;          // OnInPlaceActivate minus OnInPlaceDeactivate
    int uiActive;      // OnUIActivate minus OnUIDeactivate
    int uiUndoArg;     // the fUndo of the last OnUIDeactivate
    int saves;
    bool failSave;
    int canActivate;
};

// An outer unknown for the aggregation checks (finding 90): counts the
// AddRef/Release an aggregated control passes on to it, and never frees
// itself (it lives on the stack of the check).
class FakeOuter : public IUnknown {
  public:
    FakeOuter() : refs(1) {}
    STDMETHODIMP QueryInterface(REFIID riid, void **out) {
        if (!out) return E_POINTER;
        if (IsEqualIID(riid, IID_IUnknown)) { *out = static_cast<IUnknown *>(this); AddRef(); return S_OK; }
        *out = NULL;
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return (ULONG)InterlockedIncrement(&refs); }
    STDMETHODIMP_(ULONG) Release() { return (ULONG)InterlockedDecrement(&refs); }
    LONG refs;
};

// The container's object-level advise sink (IOleObject::Advise, finding 59):
// counts the notifications the object sends through the OLE advise holder.
class FakeAdviseSink : public IAdviseSink {
  public:
    FakeAdviseSink() : refs(1), saves(0), closes(0), views(0) {}
    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (!ppv) return E_POINTER;
        *ppv = NULL;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IAdviseSink)) {
            *ppv = static_cast<IAdviseSink *>(this);
            AddRef();
            return S_OK;
        }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return (ULONG)InterlockedIncrement(&refs); }
    STDMETHODIMP_(ULONG) Release() {
        LONG n = InterlockedDecrement(&refs);
        if (n == 0) delete this;
        return n > 0 ? (ULONG)n : 0;
    }
    void STDMETHODCALLTYPE OnDataChange(FORMATETC *, STGMEDIUM *) {}
    void STDMETHODCALLTYPE OnViewChange(DWORD, LONG) { ++views; }
    void STDMETHODCALLTYPE OnRename(IMoniker *) {}
    void STDMETHODCALLTYPE OnSave() { ++saves; }
    void STDMETHODCALLTYPE OnClose() { ++closes; }
    LONG refs;
    int saves;
    int closes;
    int views;
};

// The frame's side of a property sheet (IPropertyPageSite, 0.67.0): the page
// reports its state through OnStatusChange. It counts the calls and keeps the
// flags of the last one so the selftest can see what the page said.
class FakePageSite : public IPropertyPageSite {
  public:
    FakePageSite() : refs(1), statusCalls(0), lastFlags(0) {}
    STDMETHODIMP QueryInterface(REFIID riid, void **out) {
        if (!out) return E_POINTER;
        *out = NULL;
        if (riid == IID_IUnknown || riid == IID_IPropertyPageSite) {
            *out = static_cast<IPropertyPageSite *>(this);
            AddRef();
            return S_OK;
        }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return (ULONG)InterlockedIncrement(&refs); }
    STDMETHODIMP_(ULONG) Release() {
        LONG n = InterlockedDecrement(&refs);
        if (n == 0) delete this;
        return n > 0 ? (ULONG)n : 0;
    }
    STDMETHODIMP OnStatusChange(DWORD flags) {
        ++statusCalls;
        lastFlags = flags;
        return S_OK;
    }
    STDMETHODIMP GetLocaleID(LCID *id) {
        if (!id) return E_POINTER;
        *id = LOCALE_USER_DEFAULT;
        return S_OK;
    }
    STDMETHODIMP GetPageContainer(IUnknown **unk) {
        if (!unk) return E_POINTER;
        *unk = NULL;
        return E_NOINTERFACE;
    }
    STDMETHODIMP TranslateAccelerator(MSG *) { return S_FALSE; }
    LONG refs;
    int statusCalls;
    DWORD lastFlags;
};

int main(void) {
    HRESULT hr = CoInitialize(NULL);
    if (FAILED(hr)) { printf("CoInitialize failed 0x%08lX\n", (unsigned long)hr); return 2; }

    IGeoBoard *board = NULL;
    hr = CoCreateInstance(CLSID_GeoBoard, NULL, CLSCTX_INPROC_SERVER, IID_IGeoBoard, (void **)&board);
    check(SUCCEEDED(hr) && board != NULL, "control created from its CLSID");
    if (!board) { CoUninitialize(); return 1; }

    // The DLL's version resource: the fixed FileVersion and ProductVersion
    // fields and the two strings name the same release (finding 87). The
    // PRODUCTVERSION line of the .rc was never bumped, so the fixed
    // ProductVersion stayed 0.25.0.0 while everything else moved on.
    {
        DWORD fms = 0, fls = 0, pms = 0, pls = 0;
        char fnum[32], pnum[32], fstr[64], pstr[64];
        bool got = dll_version_resource(&fms, &fls, &pms, &pls);
        format_version(fms, fls, fnum, sizeof fnum);
        format_version(pms, pls, pnum, sizeof pnum);
        dll_version_string("FileVersion", fstr, sizeof fstr);
        dll_version_string("ProductVersion", pstr, sizeof pstr);
        check(got && fms != 0 && strcmp(fnum, pnum) == 0,
              "the DLL's fixed FileVersion and ProductVersion name the same release");
        check(got && strcmp(fnum, fstr) == 0 && strcmp(pnum, pstr) == 0,
              "the FileVersion and ProductVersion strings match the fixed fields");
    }

    double a_x = 0, b_x = 0, b_x_after = 0, e_x = 0, e_y = 0, radius = 0;
    check(SUCCEEDED(board->get_A_X(&a_x)) && approx(a_x, -1.6), "A_X reads -1.6");
    check(SUCCEEDED(board->put_B_X(2.5)) && SUCCEEDED(board->get_B_X(&b_x)) && approx(b_x, 2.5),
          "B_X accepts 2.5");
    // The values derived from the construction must stay finite and positive
    // where they are distances; their exact values are checked by geo --check
    // in the CUI prototype this control was ported from.
    check(SUCCEEDED(board->get_E_X(&e_x)) && SUCCEEDED(board->get_E_Y(&e_y)) &&
          SUCCEEDED(board->get_Radius(&radius)) &&
          e_x == e_x && e_y == e_y && radius == radius && radius > 0,
          "E and Radius are readable and finite");
    check(SUCCEEDED(board->Reset()) && SUCCEEDED(board->get_B_X(&b_x_after)) &&
          approx(b_x_after, 1.2), "Reset restores B_X = 1.2");

    // A coordinate that is not a number must be refused, like an invalid
    // stored construction (audit finding 9).
    check(board->put_A_X(sqrt(-1.0)) == E_INVALIDARG, "put_A_X(NaN) is refused with E_INVALIDARG");
    check(SUCCEEDED(board->get_A_X(&a_x)) && approx(a_x, -1.6), "A_X is unchanged after the refused put");
    // The same for a finite value that would overflow what the construction
    // derives from it (finding 51): Radius read Infinity and E_X NaN before.
    double r_ok = 0;
    check(board->put_A_X(1e308) == E_INVALIDARG && board->put_B_Y(-1e200) == E_INVALIDARG &&
          SUCCEEDED(board->get_A_X(&a_x)) && approx(a_x, -1.6) &&
          SUCCEEDED(board->get_Radius(&r_ok)) && r_ok == r_ok && r_ok > 0 && r_ok < 1e6,
          "a coordinate too large to keep Radius and E finite is refused");
    check(SUCCEEDED(board->put_A_X(999999.0)) && SUCCEEDED(board->put_A_X(-1.6)),
          "a coordinate inside the bound is accepted");

    // The view: defaults, set, refusals, ResetView.
    double vx = 0, vy = 0, zoom = 0;
    check(SUCCEEDED(board->get_ViewCenterX(&vx)) && approx(vx, 0.0) &&
          SUCCEEDED(board->get_ViewCenterY(&vy)) && approx(vy, -0.7) &&
          SUCCEEDED(board->get_Zoom(&zoom)) && approx(zoom, 1.0),
          "default view is centred on (0, -0.7) at zoom 1");
    check(SUCCEEDED(board->put_Zoom(2.0)) && SUCCEEDED(board->get_Zoom(&zoom)) && approx(zoom, 2.0),
          "Zoom accepts 2");
    check(SUCCEEDED(board->put_ViewCenterX(1.5)) && SUCCEEDED(board->put_ViewCenterY(-0.5)) &&
          SUCCEEDED(board->get_ViewCenterX(&vx)) && approx(vx, 1.5) &&
          SUCCEEDED(board->get_ViewCenterY(&vy)) && approx(vy, -0.5),
          "the view centre can be moved");
    check(FAILED(board->put_Zoom(0.0)) && FAILED(board->put_Zoom(100.0)) &&
          SUCCEEDED(board->get_Zoom(&zoom)) && approx(zoom, 2.0),
          "a zoom outside [0.25, 8] is refused and leaves the zoom alone");
    check(FAILED(board->put_ViewCenterY(sqrt(-1.0))), "a non-finite ViewCenterY is refused");
    // A view centre is bounded like a coordinate (finding 56): at 1e17 the pan
    // step of a tenth of the view is below the precision of the double, so
    // Ctrl+arrows moved nothing at all, and the board was off screen anyway.
    check(FAILED(board->put_ViewCenterX(1e7)) && FAILED(board->put_ViewCenterX(-1e7)) &&
          FAILED(board->put_ViewCenterY(1e300)) &&
          SUCCEEDED(board->get_ViewCenterX(&vx)) && approx(vx, 1.5) &&
          SUCCEEDED(board->get_ViewCenterY(&vy)) && approx(vy, -0.5),
          "a view centre past 1e6 is refused and leaves the view alone");
    check(SUCCEEDED(board->put_ViewCenterX(-999999.0)) &&
          SUCCEEDED(board->put_ViewCenterX(1.5)),
          "a view centre inside the bound is accepted");
    {   // and a pan from inside the bound still moves the view by a tenth of it,
        // while one that would pass the bound stops at the bound itself (finding
        // 75): a view centre past 1e6 is saved in the deck but refused by Load,
        // so the deck reopened at the default view instead of this one.
        double px0 = 0, px1 = 0, pz = 0;
        IOleInPlaceActiveObject *pa = NULL;
        bool ok = SUCCEEDED(board->put_Zoom(1.0)) &&
                  SUCCEEDED(board->put_ViewCenterX(999990.0)) &&
                  SUCCEEDED(board->get_ViewCenterX(&px0)) &&
                  SUCCEEDED(board->get_Zoom(&pz)) &&
                  SUCCEEDED(board->QueryInterface(IID_IOleInPlaceActiveObject, (void **)&pa)) && pa;
        if (ok) {
            BYTE ks[256];
            GetKeyboardState(ks);
            ks[VK_CONTROL] |= 0x80;
            SetKeyboardState(ks);
            MSG m;
            ZeroMemory(&m, sizeof m);
            m.message = WM_KEYDOWN;
            m.wParam = VK_RIGHT;
            pa->TranslateAccelerator(&m);
            BYTE up[256];
            ZeroMemory(up, sizeof up);
            SetKeyboardState(up);
            ok = SUCCEEDED(board->get_ViewCenterX(&px1)) && approx(px1, 999990.0 + 0.1 * 11.6 / pz);
        }
        check(ok, "Ctrl+Right pans a view centred near the bound by a tenth of it");
        if (ok) {
            BYTE ks[256];
            ok = SUCCEEDED(board->put_ViewCenterX(999999.0));
            GetKeyboardState(ks);
            ks[VK_CONTROL] |= 0x80;
            SetKeyboardState(ks);
            MSG m;
            ZeroMemory(&m, sizeof m);
            m.message = WM_KEYDOWN;
            m.wParam = VK_RIGHT;
            pa->TranslateAccelerator(&m);
            BYTE up[256];
            ZeroMemory(up, sizeof up);
            SetKeyboardState(up);
            ok = ok && SUCCEEDED(board->get_ViewCenterX(&px1)) && approx(px1, 1e6);
        }
        check(ok, "a Ctrl+Right pan that would pass the bound stops at it");
        {   // What the control saves is what it loads back: save the view at the
            // bound, reset the view, load the storage again.
            double sx0 = 0, sz0 = 0;
            IPersistStorage *psv = NULL;
            IStorage *stgv = scratch_storage();
            bool ok2 = stgv != NULL &&
                       SUCCEEDED(board->QueryInterface(IID_IPersistStorage, (void **)&psv)) && psv;
            if (ok2) {
                ok2 = SUCCEEDED(psv->Save(stgv, TRUE));
                board->ResetView();
                double midx = 0;
                board->get_ViewCenterX(&midx);
                HRESULT hl = ok2 ? psv->Load(stgv) : E_FAIL;
                ok2 = SUCCEEDED(hl) && approx(midx, 0.0) &&
                      SUCCEEDED(board->get_ViewCenterX(&sx0)) && approx(sx0, 1e6) &&
                      SUCCEEDED(board->get_Zoom(&sz0)) && approx(sz0, 1.0);
            }
            check(ok2, "a view centre the control panned to at the bound saves and loads back");
            if (psv) psv->Release();
            if (stgv) stgv->Release();
        }
        {   // and a pan back inward from the bound still moves the view
            double inx = 0;
            bool ok3 = SUCCEEDED(board->put_ViewCenterX(1e6)) &&
                       SUCCEEDED(board->get_ViewCenterX(&inx)) && approx(inx, 1e6);
            if (ok3) {
                BYTE ks[256];
                GetKeyboardState(ks);
                ks[VK_CONTROL] |= 0x80;
                SetKeyboardState(ks);
                MSG m;
                ZeroMemory(&m, sizeof m);
                m.message = WM_KEYDOWN;
                m.wParam = VK_LEFT;
                pa->TranslateAccelerator(&m);
                BYTE up[256];
                ZeroMemory(up, sizeof up);
                SetKeyboardState(up);
                ok3 = SUCCEEDED(board->get_ViewCenterX(&inx)) && approx(inx, 1e6 - 0.1 * 11.6);
            }
            check(ok3, "Ctrl+Left pans a view centred at the bound back inward");
        }
        if (pa) pa->Release();
        board->put_ViewCenterX(1.5);
    }
    check(SUCCEEDED(board->ResetView()) && SUCCEEDED(board->get_Zoom(&zoom)) && approx(zoom, 1.0) &&
          SUCCEEDED(board->get_ViewCenterX(&vx)) && approx(vx, 0.0) &&
          SUCCEEDED(board->get_ViewCenterY(&vy)) && approx(vy, -0.7),
          "ResetView restores the default view");

    // FitView frames the construction. The expected numbers come from the
    // default board by hand: the circle at A (-1.6, -0.9) with radius
    // |AB| = 3.6235 reaches x in [-5.2235, 2.0235], y in [-4.5235, 2.7235];
    // point C (2.2, -1.6) widens the box to 7.4235 x 7.2471, whose centre is
    // (-1.5118, -0.9), and with a tenth to spare 8.6 / (7.2471 * 1.2) is the
    // zoom that fits the height (0.98891, tighter than the width's 1.30217).
    {
        board->Reset();
        board->ResetView();
        double fx = 0, fy = 0, fz = 0;
        check(SUCCEEDED(board->FitView()) &&
              SUCCEEDED(board->get_ViewCenterX(&fx)) && approx(fx, -1.5117670932) &&
              SUCCEEDED(board->get_ViewCenterY(&fy)) && approx(fy, -0.9) &&
              SUCCEEDED(board->get_Zoom(&fz)) && approx(fz, 0.98890562335),
              "FitView centres the view on the construction and zooms it to fit");
        // Every free point and E lie inside the fitted box, with the margin.
        double ex = 0, ey = 0;
        board->get_E_X(&ex);
        board->get_E_Y(&ey);
        const double hw = 11.6 / 2 / fz, hh = 8.6 / 2 / fz;
        const double px[5] = { -1.6, 1.2, 2.2, -0.4, ex };
        const double py[5] = { -0.9, 1.4, -1.6, 2.6, ey };
        bool inside = true;
        for (int i = 0; i < 5; i++)
            if (px[i] < fx - hw || px[i] > fx + hw || py[i] < fy - hh || py[i] > fy + hh) inside = false;
        check(inside, "every point the construction draws is inside the fitted view");
        // A second FitView changes nothing, so it pushes no undo step.
        VARIANT_BOOL canBefore = VARIANT_FALSE, canAfter = VARIANT_FALSE;
        board->get_CanUndo(&canBefore);
        double fx2 = 0, fy2 = 0, fz2 = 0;
        board->FitView();
        board->get_CanUndo(&canAfter);
        board->get_ViewCenterX(&fx2);
        board->get_ViewCenterY(&fy2);
        board->get_Zoom(&fz2);
        check(canBefore == canAfter && fx2 == fx && fy2 == fy && fz2 == fz,
              "FitView on a view that already frames the construction is a no-op");
        // It is one undo step: Undo puts the view back.
        double ux = 0, uy = 0, uz = 0;
        board->Undo();
        board->get_ViewCenterX(&ux);
        board->get_ViewCenterY(&uy);
        board->get_Zoom(&uz);
        check(approx(ux, 0.0) && approx(uy, -0.7) && approx(uz, 1.0),
              "Undo takes the fitted view back to the default view");
        // A point moved far away is framed again.
        board->put_B_X(6.0);
        board->put_B_Y(5.0);
        board->FitView();
        board->get_ViewCenterX(&fx);
        board->get_ViewCenterY(&fy);
        board->get_Zoom(&fz);
        check(6.0 >= fx - 11.6 / 2 / fz && 6.0 <= fx + 11.6 / 2 / fz &&
              5.0 >= fy - 8.6 / 2 / fz && 5.0 <= fy + 8.6 / 2 / fz,
              "FitView frames a point moved well away from the circle");
        // A degenerate construction (all four points in the same place) does
        // not ask for an infinite zoom: the box is at least two units wide and
        // the zoom stays inside the allowed range.
        board->put_A_X(1.0); board->put_A_Y(1.0);
        board->put_B_X(1.0); board->put_B_Y(1.0);
        board->put_C_X(1.0); board->put_C_Y(1.0);
        board->put_D_X(1.0); board->put_D_Y(1.0);
        board->FitView();
        board->get_Zoom(&fz);
        board->get_ViewCenterX(&fx);
        board->get_ViewCenterY(&fy);
        check(approx(fx, 1.0) && approx(fy, 1.0) && fz >= 0.25 && fz <= 8.0 && fz == fz,
              "FitView keeps a degenerate construction on screen with a finite zoom");
        board->Reset();
        board->ResetView();
        // FitView pushed undo steps of its own: drop the history again so the
        // rounds below start from the same stack they did before (the container
        // does the same with OLEIVERB_DISCARDUNDOSTATE before a save).
        IOleObject *fl = NULL;
        if (SUCCEEDED(board->QueryInterface(IID_IOleObject, (void **)&fl)) && fl) {
            fl->DoVerb(OLEIVERB_DISCARDUNDOSTATE, NULL, NULL, 0, NULL, NULL);
            fl->Release();
        }
    }

    // IDispatch: the path a script host uses.
    IDispatch *disp = NULL;
    hr = board->QueryInterface(IID_IDispatch, (void **)&disp);
    check(SUCCEEDED(hr) && disp != NULL, "IDispatch is available");
    // The property page (ISpecifyPropertyPages, finding 65): the control hands
    // out one page class of its own, the page loads the control's values,
    // writes them back on Apply and refuses a field it cannot keep.
    {
        board->Reset();
        board->ResetView();
        board->put_Snap(0.0);
        ISpecifyPropertyPages *spp = NULL;
        hr = board->QueryInterface(IID_ISpecifyPropertyPages, (void **)&spp);
        check(SUCCEEDED(hr) && spp != NULL, "ISpecifyPropertyPages is available");
        CAUUID pages = { 0, NULL };
        if (spp) {
            hr = spp->GetPages(&pages);
            spp->Release();
        }
        // The page class the control names has to be creatable through the
        // registry: the container creates it from that CLSID, not from the DLL.
        IPropertyPage *page = NULL;
        if (SUCCEEDED(hr) && pages.cElems == 1 && pages.pElems) {
            hr = CoCreateInstance(pages.pElems[0], NULL, CLSCTX_INPROC_SERVER, IID_IPropertyPage,
                                  (void **)&page);
            CoTaskMemFree(pages.pElems);
        }
        check(SUCCEEDED(hr) && page != NULL,
              "ISpecifyPropertyPages names one page whose CLSID creates an IPropertyPage");
        if (page) {
            PROPPAGEINFO info;
            hr = page->GetPageInfo(&info);
            check(SUCCEEDED(hr) && info.pszTitle && info.pszTitle[0] && info.size.cx > 0 &&
                  info.size.cy > 0,
                  "GetPageInfo gives a title and a size");
            if (SUCCEEDED(hr)) {
                if (info.pszTitle) CoTaskMemFree(info.pszTitle);
                if (info.pszDocString) CoTaskMemFree(info.pszDocString);
                if (info.pszHelpFile) CoTaskMemFree(info.pszHelpFile);
            }
            // Finding 73: SetObjects is where the page queries the objects
            // for the interface it needs. An object that is not a GeoBoard is
            // refused with E_NOINTERFACE there, instead of SetObjects answering
            // S_OK and every later Apply failing.
            {
                Sink *notboard = new Sink();
                IUnknown *foreign[1] = { static_cast<IUnknown *>(notboard) };
                IUnknown *withnull[1] = { NULL };
                IUnknown *mixed[2] = { static_cast<IGeoBoard *>(board),
                                       static_cast<IUnknown *>(notboard) };
                check(page->SetObjects(1, foreign) == E_NOINTERFACE,
                      "SetObjects refuses an object that is not a GeoBoard with E_NOINTERFACE");
                check(page->SetObjects(1, withnull) == E_POINTER,
                      "SetObjects refuses a NULL object pointer with E_POINTER");
                check(page->SetObjects(2, mixed) == E_NOINTERFACE,
                      "one foreign object beside the control refuses the whole SetObjects");
                check(FAILED(page->Apply()) && page->IsPageDirty() == S_FALSE,
                      "a refused SetObjects leaves the page holding no object");
                notboard->Release();
            }
            IUnknown *objs[1] = { static_cast<IGeoBoard *>(board) };
            hr = page->SetObjects(1, objs);
            check(SUCCEEDED(hr) && page->IsPageDirty() == S_FALSE,
                  "SetObjects accepts the control and the loaded page is not dirty");
            HWND parent = CreateWindowExA(0, "STATIC", "", WS_OVERLAPPEDWINDOW, 0, 0, 400, 300,
                                          NULL, NULL, GetModuleHandleA(NULL), NULL);
            RECT rc = { 0, 0, 320, 240 };
            hr = parent ? page->Activate(parent, &rc, TRUE) : E_FAIL;
            HWND dlg = SUCCEEDED(hr) ? FindWindowExA(parent, NULL, "#32770", NULL) : NULL;
            char text[64] = "";
            if (dlg) GetDlgItemTextA(dlg, IDC_PROP_BX, text, sizeof text);
            check(SUCCEEDED(hr) && text[0] != 0 && approx(atof(text), 1.2),
                  "the activated page shows the control's B_X (1.2)");
            if (SUCCEEDED(hr) && dlg) {
                // Round 0.53.0: the page also shows what the four points come
                // to — the radius and the intersection E, or "none".
                {
                    double rad = 0;
                    board->get_Radius(&rad);
                    char want[64];
                    sprintf(want, "%.6g", rad);
                    char shown[64] = "";
                    GetDlgItemTextA(dlg, IDC_PROP_RADIUS, shown, sizeof shown);
                    check(shown[0] != 0 && strcmp(shown, want) == 0,
                          "the page shows the circle's radius beside the fields (0.53.0)");
                }
                {
                    double ex = 0, ey = 0;
                    VARIANT_BOOL meets = VARIANT_FALSE;
                    board->get_HasIntersection(&meets);
                    char want[96];
                    if (meets == VARIANT_TRUE) {
                        board->get_E_X(&ex);
                        board->get_E_Y(&ey);
                        sprintf(want, "%.6g, %.6g", ex, ey);
                    } else {
                        lstrcpyA(want, "none");
                    }
                    char shown[96] = "";
                    GetDlgItemTextA(dlg, IDC_PROP_E, shown, sizeof shown);
                    check(meets == VARIANT_TRUE && shown[0] != 0 && strcmp(shown, want) == 0,
                          "the page shows the intersection E beside the fields (0.53.0)");
                }
                {
                    // Round 0.64.0: the other end of the chord, F.
                    double fx = 0, fy = 0;
                    VARIANT_BOOL two = VARIANT_FALSE;
                    board->get_HasSecondIntersection(&two);
                    char want[96];
                    if (two == VARIANT_TRUE) {
                        board->get_F_X(&fx);
                        board->get_F_Y(&fy);
                        sprintf(want, "%.6g, %.6g", fx, fy);
                    } else {
                        lstrcpyA(want, "none");
                    }
                    char shown[96] = "";
                    GetDlgItemTextA(dlg, IDC_PROP_F, shown, sizeof shown);
                    check(two == VARIANT_TRUE && shown[0] != 0 && strcmp(shown, want) == 0,
                          "the page shows the second intersection F beside the fields (0.64.0)");
                }
                board->put_C_X(5.0);
                board->put_C_Y(5.0);
                board->put_D_X(5.0);
                board->put_D_Y(6.0);
                page->SetObjects(1, objs);      // reloads the fields from the control
                {
                    char shown[96] = "";
                    GetDlgItemTextA(dlg, IDC_PROP_E, shown, sizeof shown);
                    VARIANT_BOOL meets = VARIANT_TRUE;
                    board->get_HasIntersection(&meets);
                    check(meets == VARIANT_FALSE && strcmp(shown, "none") == 0,
                          "the page says none when the line misses the circle (0.53.0)");
                    char shownf[96] = "";
                    GetDlgItemTextA(dlg, IDC_PROP_F, shownf, sizeof shownf);
                    check(strcmp(shownf, "none") == 0,
                          "the page says none for F too when the line misses the circle (0.64.0)");
                }
                board->Reset();
                page->SetObjects(1, objs);
                {
                    char shown[96] = "";
                    GetDlgItemTextA(dlg, IDC_PROP_E, shown, sizeof shown);
                    check(shown[0] != 0 && strcmp(shown, "none") != 0,
                          "moving the line back shows E again (0.53.0)");
                    char shownf[96] = "";
                    GetDlgItemTextA(dlg, IDC_PROP_F, shownf, sizeof shownf);
                    check(shownf[0] != 0 && strcmp(shownf, "none") != 0,
                          "moving the line back shows F again too (0.64.0)");
                }
            }
            if (SUCCEEDED(hr) && dlg) {
                SetDlgItemTextA(dlg, IDC_PROP_BX, "3.5");
                check(page->IsPageDirty() == S_OK, "editing a field makes the page dirty");
                double bx = 0;
                hr = page->Apply();
                board->get_B_X(&bx);
                check(SUCCEEDED(hr) && approx(bx, 3.5),
                      "Apply writes the edited field into the control");
                SetDlgItemTextA(dlg, IDC_PROP_ZOOM, "100");
                double zoom = 0, bx2 = 0;
                board->get_Zoom(&zoom);
                hr = page->Apply();
                board->get_B_X(&bx2);
                check(FAILED(hr) && approx(zoom, 1.0) && approx(bx2, 3.5),
                      "a zoom outside the range is refused and nothing is written");
                SetDlgItemTextA(dlg, IDC_PROP_ZOOM, "2");
                SetDlgItemTextA(dlg, IDC_PROP_AX, "abc");
                hr = page->Apply();
                double z2 = 0;
                board->get_Zoom(&z2);
                check(FAILED(hr) && approx(z2, 1.0),
                      "a field that is not a number is refused and nothing is written");
                SetDlgItemTextA(dlg, IDC_PROP_AX, "-1.6");
                SetDlgItemTextA(dlg, IDC_PROP_ZOOM, "2");
                hr = page->Apply();
                board->get_Zoom(&z2);
                check(SUCCEEDED(hr) && approx(z2, 2.0) && page->IsPageDirty() == S_FALSE,
                      "Apply with valid fields writes them and clears the dirty flag");
                // Finding 92: the page tells the frame through the page site
                // what state it is in. An edit reported PROPPAGESTATUS_DIRTY,
                // but a successful Apply reported 0 - no flag at all - so the
                // frame never heard that the page was clean again. The page
                // site is a fake here, counting the calls and keeping the
                // flags of the last one.
                {
                    FakePageSite *site = new FakePageSite();
                    page->SetPageSite(site);
                    page->SetObjects(1, objs);   // reloads the fields
                    check(site->statusCalls == 0,
                          "loading the page's fields tells the page site nothing (finding 92)");
                    SetDlgItemTextA(dlg, IDC_PROP_AX, "0.75");
                    check(site->statusCalls == 1 && site->lastFlags == PROPPAGESTATUS_DIRTY,
                          "editing a field tells the page site the page is dirty (finding 92)");
                    hr = page->Apply();
                    double axSite = 0;
                    board->get_A_X(&axSite);
                    check(SUCCEEDED(hr) && approx(axSite, 0.75) && site->statusCalls == 2 &&
                          site->lastFlags == PROPPAGESTATUS_CLEAN && page->IsPageDirty() == S_FALSE,
                          "Apply tells the page site the page is clean again (finding 92)");
                    // Finding 93: SetObjects loads the fields again and
                    // replaces the dirty page's edit; the site that heard the
                    // edit was DIRTY heard nothing when the edit was dropped.
                    SetDlgItemTextA(dlg, IDC_PROP_AX, "1.25");
                    page->SetObjects(1, objs);
                    double axReload = 0;
                    board->get_A_X(&axReload);
                    char reloaded[64] = "";
                    GetDlgItemTextA(dlg, IDC_PROP_AX, reloaded, sizeof reloaded);
                    check(site->statusCalls == 4 && site->lastFlags == PROPPAGESTATUS_CLEAN &&
                          approx(axReload, 0.75) && page->IsPageDirty() == S_FALSE &&
                          reloaded[0] != 0 && approx(atof(reloaded), 0.75),
                          "SetObjects reloads the fields and tells the page site the page is clean again (finding 93)");
                    page->SetPageSite(NULL);
                    site->Release();
                }
                // Finding 68: the dialog shows the control's values rounded
                // ("%.6g"), so an Apply that writes every field back would
                // round a value the user never edited. Only an edited field
                // may be written.
                board->put_A_X(0.123456789);
                page->SetObjects(1, objs);   // reloads the fields from the control
                char shown[64] = "";
                GetDlgItemTextA(dlg, IDC_PROP_AX, shown, sizeof shown);
                hr = page->Apply();          // OK with nothing edited
                double axKept = 0;
                board->get_A_X(&axKept);
                check(SUCCEEDED(hr) && shown[0] != 0 && atof(shown) != 0.123456789 &&
                      axKept == 0.123456789,
                      "Apply without an edit keeps an unedited value exact (finding 68)");
                SetDlgItemTextA(dlg, IDC_PROP_ZOOM, "2.5");
                hr = page->Apply();
                double zoom3 = 0, axKept2 = 0;
                board->get_Zoom(&zoom3);
                board->get_A_X(&axKept2);
                check(SUCCEEDED(hr) && approx(zoom3, 2.5) && axKept2 == 0.123456789,
                      "editing one field leaves the unedited ones exact (finding 68)");
                // Finding 80: a host sizes the page by PROPPAGEINFO::size. The
                // dialog kept a caption frame (DS_CONTROL was missing) and its
                // template was one DLU shorter than its content, so the last
                // rows (ViewCentreX/Y in the measured case, Snap entirely) were
                // cut off at the size the host actually gives the page.
                {
                    PROPPAGEINFO pi2;
                    ZeroMemory(&pi2, sizeof pi2);
                    if (SUCCEEDED(page->GetPageInfo(&pi2)) && pi2.size.cx > 0 && pi2.size.cy > 0) {
                        RECT pr = { 0, 0, pi2.size.cx * 96 / 2540, pi2.size.cy * 96 / 2540 };
                        page->Move(&pr);
                        RECT cr;
                        GetClientRect(dlg, &cr);
                        static const int ids[15] = {
                            IDC_PROP_AX, IDC_PROP_AY, IDC_PROP_BX, IDC_PROP_BY,
                            IDC_PROP_CX, IDC_PROP_CY, IDC_PROP_DX, IDC_PROP_DY,
                            IDC_PROP_ZOOM, IDC_PROP_VCX, IDC_PROP_VCY, IDC_PROP_SNAP,
                            IDC_PROP_RADIUS, IDC_PROP_E, IDC_PROP_F };
                        bool allIn = true;
                        for (int i = 0; i < 15; i++) {
                            HWND c = GetDlgItem(dlg, ids[i]);
                            RECT r;
                            if (!c || !GetWindowRect(c, &r)) { allIn = false; continue; }
                            POINT p1 = { r.right, r.bottom };
                            ScreenToClient(dlg, &p1);
                            if (p1.x > cr.right || p1.y > cr.bottom) allIn = false;
                        }
                        check(allIn, "all twelve fields and the three derived labels fit inside the page at the size GetPageInfo reports (finding 80, 0.53.0, 0.64.0)");
                        check(cr.right >= pr.right && cr.bottom >= pr.bottom,
                              "the page dialog's client area is the rectangle the host gave it (finding 80)");
                        if (pi2.pszTitle) CoTaskMemFree(pi2.pszTitle);
                        if (pi2.pszDocString) CoTaskMemFree(pi2.pszDocString);
                        if (pi2.pszHelpFile) CoTaskMemFree(pi2.pszHelpFile);
                    }
                }
            }
            // Finding 83: a container that has several GeoBoards selected passes
            // them all to SetObjects and expects an Apply to change them all.
            // The page kept the first target only: the rest were left as they
            // were, silently.
            {
                IGeoBoard *board2 = NULL;
                HRESULT h2 = CoCreateInstance(CLSID_GeoBoard, NULL, CLSCTX_INPROC_SERVER,
                                              IID_IGeoBoard, (void **)&board2);
                if (SUCCEEDED(h2) && board2) {
                    IUnknown *two[2] = { static_cast<IGeoBoard *>(board),
                                         static_cast<IGeoBoard *>(board2) };
                    HRESULT hso = page->SetObjects(2, two);
                    if (dlg) SetDlgItemTextA(dlg, IDC_PROP_BX, "4.25");
                    HRESULT ha = page->Apply();
                    double bx1 = 0, bx2 = 0;
                    board->get_B_X(&bx1);
                    board2->get_B_X(&bx2);
                    check(SUCCEEDED(hso) && SUCCEEDED(ha) && approx(bx1, 4.25) && approx(bx2, 4.25),
                          "Apply writes an edited field into every object the page was given (finding 83)");
                    double z1 = 0, z2 = 0;
                    board->get_Zoom(&z1);
                    board2->get_Zoom(&z2);
                    if (dlg) SetDlgItemTextA(dlg, IDC_PROP_ZOOM, "100");
                    double bx1b = 0, bx2b = 0;
                    HRESULT hb = page->Apply();
                    board->get_B_X(&bx1b);
                    board2->get_B_X(&bx2b);
                    double z1b = 0, z2b = 0;
                    board->get_Zoom(&z1b);
                    board2->get_Zoom(&z2b);
                    check(FAILED(hb) && approx(z1b, z1) && approx(z2b, z2) && approx(bx1b, 4.25) && approx(bx2b, 4.25),
                          "a refused field writes nothing into any of the objects (finding 83)");
                    page->SetObjects(1, objs);
                    board2->Release();
                }
            }
            // Finding 94: a property frame deactivates the page when the user
            // switches to another tab and activates it again on the way back.
            // Deactivate destroyed the dialog and Activate reloaded the fields
            // from the objects, so an edit that had not been applied yet was
            // thrown away while the page went on calling itself dirty and the
            // site was never told; an Apply after the switch wrote nothing.
            {
                FakePageSite *site2 = new FakePageSite();
                page->SetPageSite(site2);
                page->SetObjects(1, objs);
                SetDlgItemTextA(dlg, IDC_PROP_AX, "-0.25");
                int callsBefore = site2->statusCalls;
                int dirtyBefore = (page->IsPageDirty() == S_OK);
                page->Deactivate();
                HWND dlg2 = NULL;
                HRESULT h4 = page->Activate(parent, &rc, TRUE);
                if (SUCCEEDED(h4)) dlg2 = FindWindowExA(parent, NULL, "#32770", NULL);
                char keptText[64] = "";
                if (dlg2) GetDlgItemTextA(dlg2, IDC_PROP_AX, keptText, sizeof keptText);
                check(dlg2 != NULL && keptText[0] != 0 && approx(atof(keptText), -0.25) &&
                      dirtyBefore && page->IsPageDirty() == S_OK &&
                      site2->statusCalls == callsBefore,
                      "Deactivate and Activate keep an unapplied edit and the page stays dirty (finding 94)");
                HRESULT h5 = page->Apply();
                double axKept4 = 0;
                board->get_A_X(&axKept4);
                check(SUCCEEDED(h5) && approx(axKept4, -0.25) &&
                      site2->statusCalls == callsBefore + 1 &&
                      site2->lastFlags == PROPPAGESTATUS_CLEAN && page->IsPageDirty() == S_FALSE,
                      "Apply after the tab switch writes the kept edit and the site hears CLEAN (finding 94)");
                page->SetPageSite(NULL);
                site2->Release();
            }
            page->Deactivate();
            if (parent) DestroyWindow(parent);
            page->SetObjects(0, NULL);
            page->Release();
        }
        board->Reset();
        board->ResetView();
        board->put_Snap(0.0);
    }

    if (disp) {
        LPOLESTR name = (LPOLESTR)L"B_X";
        DISPID id = 0;
        check(SUCCEEDED(disp->GetIDsOfNames(IID_NULL, &name, 1, LOCALE_USER_DEFAULT, &id)) && id == 3,
              "GetIDsOfNames(B_X) gives dispid 3");

        VARIANT arg;
        VariantInit(&arg);
        arg.vt = VT_R8;
        arg.dblVal = 2.5;
        DISPPARAMS params = { &arg, NULL, 1, 0 };
        hr = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &params, NULL, NULL, NULL);
        check(SUCCEEDED(hr), "Invoke DISPATCH_PROPERTYPUT B_X = 2.5");

        VARIANT result;
        VariantInit(&result);
        DISPPARAMS empty = { NULL, NULL, 0, 0 };
        hr = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &empty, &result, NULL, NULL);
        check(SUCCEEDED(hr) && result.vt == VT_R8 && approx(result.dblVal, 2.5),
              "Invoke DISPATCH_PROPERTYGET B_X returns 2.5");
        VariantClear(&result);

        // The same bound through IDispatch: DISP_E_BADPARAMCOUNT, B_X keeps 2.5.
        VARIANT huge_arg;
        VariantInit(&huge_arg);
        huge_arg.vt = VT_R8;
        huge_arg.dblVal = 1e7;
        DISPPARAMS huge_params = { &huge_arg, NULL, 1, 0 };
        hr = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &huge_params, NULL, NULL, NULL);
        double kept = 0;
        check(hr == DISP_E_BADPARAMCOUNT && SUCCEEDED(board->get_B_X(&kept)) && approx(kept, 2.5),
              "Invoke B_X = 1e7 is refused with DISP_E_BADPARAMCOUNT and leaves 2.5");

        // Finding 84: riid is reserved in both GetIDsOfNames and Invoke and must
        // be IID_NULL; any other interface identifier has to be refused with
        // DISP_E_UNKNOWNINTERFACE (one of Invoke's documented return values).
        // The control ignored it: an Invoke naming IID_IDispatch wrote the
        // property and a GetIDsOfNames naming it resolved the name.
        {
            LPOLESTR n1 = (LPOLESTR)L"B_X";
            DISPID idBad = 0;
            HRESULT hg = disp->GetIDsOfNames(IID_IDispatch, &n1, 1, LOCALE_USER_DEFAULT, &idBad);
            check(hg == DISP_E_UNKNOWNINTERFACE && idBad == 0 && approx(kept, 2.5),
                  "GetIDsOfNames with a riid other than IID_NULL is refused with DISP_E_UNKNOWNINTERFACE (finding 84)");
        }
        {
            VARIANT barg;
            VariantInit(&barg);
            barg.vt = VT_R8;
            barg.dblVal = 6.25;
            DISPPARAMS bparams = { &barg, NULL, 1, 0 };
            HRESULT hi = disp->Invoke(3, IID_IDispatch, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT,
                                      &bparams, NULL, NULL, NULL);
            double keptRiid = 0;
            board->get_B_X(&keptRiid);
            check(hi == DISP_E_UNKNOWNINTERFACE && approx(keptRiid, 2.5),
                  "Invoke with a riid other than IID_NULL is refused with DISP_E_UNKNOWNINTERFACE and writes nothing (finding 84)");
            board->put_B_X(2.5);   // the refused put must not have moved it; keep the later checks' baseline
        }

        // Finding 82: the wFlags of IDispatch::Invoke say what kind of call
        // this is, and the object has to refuse a flag that does not describe
        // the member. DISPATCH_PROPERTYPUTREF is a reference assignment and is
        // only valid for a property that takes an object reference; a value
        // property (VT_R8 here) has no putref. An empty wFlags names no kind of
        // call at all. A property called with DISPATCH_METHOD alone is a
        // method call of a name that has no method (the documentation allows
        // METHOD together with PROPERTYGET for a shared name, and that form
        // still reads the property).
        {
            VARIANT refarg;
            VariantInit(&refarg);
            refarg.vt = VT_R8;
            refarg.dblVal = 7.5;
            DISPPARAMS refparams = { &refarg, NULL, 1, 0 };
            double keptRef = 0;
            HRESULT href = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUTREF,
                                         &refparams, NULL, NULL, NULL);
            board->get_B_X(&keptRef);
            check(href == DISP_E_MEMBERNOTFOUND && approx(keptRef, 2.5),
                  "Invoke with DISPATCH_PROPERTYPUTREF on a value property is refused and leaves B_X (finding 82)");
        }
        {
            VARIANT res0;
            VariantInit(&res0);
            HRESULT h0 = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, 0, &empty, &res0, NULL, NULL);
            check(h0 == E_INVALIDARG, "Invoke with no wFlags at all is refused with E_INVALIDARG (finding 82)");
            VariantClear(&res0);
        }
        {
            VARIANT res1;
            VariantInit(&res1);
            HRESULT hm = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &empty, &res1,
                                      NULL, NULL);
            check(hm == DISP_E_MEMBERNOTFOUND,
                  "Invoke calls a value property as a method and gets DISP_E_MEMBERNOTFOUND (finding 82)");
            VariantClear(&res1);
        }
        {
            VARIANT res2;
            VariantInit(&res2);
            HRESULT hmg = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT,
                                       DISPATCH_METHOD | DISPATCH_PROPERTYGET, &empty, &res2, NULL, NULL);
            check(SUCCEEDED(hmg) && res2.vt == VT_R8 && approx(res2.dblVal, 2.5),
                  "Invoke a property with METHOD|PROPERTYGET still reads it (finding 82)");
            VariantClear(&res2);
        }

        // A name that does not exist must fail, not answer.
        LPOLESTR bogus = (LPOLESTR)L"NoSuchProperty";
        DISPID bad = 0;
        check(FAILED(disp->GetIDsOfNames(IID_NULL, &bogus, 1, LOCALE_USER_DEFAULT, &bad)), "GetIDsOfNames(NoSuchProperty) fails");

        // The arguments of GetIDsOfNames are checked the way the IDispatch
        // contract lists them (finding 77): a count of zero and a null name in
        // the array are invalid arguments (E_INVALIDARG), not "null pointer"
        // and certainly not E_OUTOFMEMORY, the answer the caller reads as "the
        // machine ran out of memory" when it passed a bad name. The id array is
        // not written when the call is refused.
        {
            LPOLESTR okname = (LPOLESTR)L"Zoom";
            DISPID untouched = 4242;
            HRESULT h0 = disp->GetIDsOfNames(IID_NULL, &okname, 0, LOCALE_USER_DEFAULT, &untouched);
            check(h0 == E_INVALIDARG && untouched == 4242,
                  "GetIDsOfNames with a count of zero answers E_INVALIDARG and writes no id (finding 77)");
            LPOLESTR nullname[1] = { NULL };
            DISPID afterNull = 4242;
            HRESULT hn = disp->GetIDsOfNames(IID_NULL, nullname, 1, LOCALE_USER_DEFAULT, &afterNull);
            check(hn == E_INVALIDARG && afterNull == 4242,
                  "GetIDsOfNames with a null name answers E_INVALIDARG, not E_OUTOFMEMORY (finding 77)");
            HRESULT hp = disp->GetIDsOfNames(IID_NULL, NULL, 1, LOCALE_USER_DEFAULT, &afterNull);
            DISPID afterEmpty = 4242;
            check(hp == E_POINTER && afterNull == 4242,
                  "GetIDsOfNames with a null name array still answers E_POINTER (finding 77)");
            LPOLESTR emptyname[1] = { (LPOLESTR)L"" };
            HRESULT he = disp->GetIDsOfNames(IID_NULL, emptyname, 1, LOCALE_USER_DEFAULT, &afterEmpty);
            check(he == DISP_E_UNKNOWNNAME,
                  "GetIDsOfNames with an empty name answers DISP_E_UNKNOWNNAME (finding 77)");
        }

        // The view through IDispatch: name, put, get, ResetView.
        LPOLESTR zname = (LPOLESTR)L"Zoom";
        DISPID zid = 0;
        check(SUCCEEDED(disp->GetIDsOfNames(IID_NULL, &zname, 1, LOCALE_USER_DEFAULT, &zid)) && zid == 14,
              "GetIDsOfNames(Zoom) gives dispid 14");
        VARIANT zarg;
        VariantInit(&zarg);
        zarg.vt = VT_R8;
        zarg.dblVal = 3.0;
        DISPPARAMS zparams = { &zarg, NULL, 1, 0 };
        hr = disp->Invoke(14, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &zparams, NULL, NULL, NULL);
        VARIANT zres;
        VariantInit(&zres);
        DISPPARAMS zempty = { NULL, NULL, 0, 0 };
        check(SUCCEEDED(hr) &&
              SUCCEEDED(disp->Invoke(14, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &zempty, &zres, NULL, NULL)) &&
              zres.vt == VT_R8 && approx(zres.dblVal, 3.0),
              "Invoke puts and gets Zoom");
        VariantClear(&zres);
        check(SUCCEEDED(disp->Invoke(101, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &zempty, NULL, NULL, NULL)) &&
              SUCCEEDED(board->get_Zoom(&zoom)) && approx(zoom, 1.0),
              "Invoke DISPATCH_METHOD 101 resets the view");

        // Snap through IDispatch: name, put, get, and an out-of-range put
        // refused with DISP_E_BADPARAMCOUNT.
        LPOLESTR sname = (LPOLESTR)L"Snap";
        DISPID sid = 0;
        check(SUCCEEDED(disp->GetIDsOfNames(IID_NULL, &sname, 1, LOCALE_USER_DEFAULT, &sid)) && sid == 15,
              "GetIDsOfNames(Snap) gives dispid 15");
        VARIANT sarg;
        VariantInit(&sarg);
        sarg.vt = VT_R8;
        sarg.dblVal = 0.5;
        DISPPARAMS sparams = { &sarg, NULL, 1, 0 };
        hr = disp->Invoke(15, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &sparams, NULL, NULL, NULL);
        VARIANT sres;
        VariantInit(&sres);
        check(SUCCEEDED(hr) &&
              SUCCEEDED(disp->Invoke(15, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &zempty, &sres, NULL, NULL)) &&
              sres.vt == VT_R8 && approx(sres.dblVal, 0.5),
              "Invoke puts and gets Snap");
        VariantClear(&sres);
        sarg.dblVal = 9.0;
        double snap_id = -1;
        check(disp->Invoke(15, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &sparams, NULL, NULL, NULL) ==
                  DISP_E_BADPARAMCOUNT &&
              SUCCEEDED(board->get_Snap(&snap_id)) && approx(snap_id, 0.5),
              "Invoke Snap = 9 is refused and leaves 0.5");
        board->put_Snap(0.0);
        // FitView is on the dual interface and reachable by name too (id 103).
        LPOLESTR fname = (LPOLESTR)L"FitView";
        DISPID fid = 0;
        hr = disp->GetIDsOfNames(IID_NULL, &fname, 1, LOCALE_USER_DEFAULT, &fid);
        check(SUCCEEDED(hr) && fid == 103, "GetIDsOfNames(FitView) gives dispid 103");
        board->Reset();
        board->put_Zoom(5.0);
        double fitz = 0;
        check(SUCCEEDED(disp->Invoke(103, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &zempty, NULL, NULL, NULL)) &&
              SUCCEEDED(board->get_Zoom(&fitz)) && approx(fitz, 0.98890562335),
              "Invoke FitView (103) frames the construction like the method call");
        // SetPoint (104): one call moves a free point in both coordinates, one
        // undo step, and a bad index or an unusable coordinate is refused with
        // nothing moved.
        board->ResetView();
        while (board->Undo() == S_OK) {}
        board->Reset();
        while (board->Undo() == S_OK) {}
        // Finding 88: the members are positional and the only named argument
        // this IDispatch knows is the DISPID_PROPERTYPUT entry a property put
        // carries. Any other named argument used to be ignored: a property
        // read with a named argument answered the value, and a method called
        // with one ran. The contract's answer for an implementation without
        // named arguments is DISP_E_NONAMEDARGS.
        {
            VARIANT varg;
            VariantInit(&varg);
            varg.vt = VT_R8;
            varg.dblVal = 2.5;
            DISPID putId = DISPID_PROPERTYPUT;
            DISPPARAMS putParams = { &varg, &putId, 1, 1 };
            HRESULT hstd = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT,
                                        &putParams, NULL, NULL, NULL);
            double keptPut = 0;
            board->get_B_X(&keptPut);
            check(SUCCEEDED(hstd) && approx(keptPut, 2.5),
                  "a property put carrying DISPID_PROPERTYPUT is still accepted (finding 88)");
        }
        {
            VARIANT varg;
            VariantInit(&varg);
            varg.vt = VT_R8;
            varg.dblVal = 6.5;
            DISPID wrongId = 1;   // A_X, not the property-put id
            DISPPARAMS putParams = { &varg, &wrongId, 1, 1 };
            HRESULT hbad = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT,
                                        &putParams, NULL, NULL, NULL);
            double keptNamed = 0;
            board->get_B_X(&keptNamed);
            check(hbad == DISP_E_NONAMEDARGS && approx(keptNamed, 2.5),
                  "a property put whose named argument is not DISPID_PROPERTYPUT is refused with DISP_E_NONAMEDARGS (finding 88)");
        }
        {
            DISPID namedId = 1;   // A_X
            DISPPARAMS namedEmpty = { NULL, &namedId, 0, 1 };
            VARIANT res3;
            VariantInit(&res3);
            HRESULT hget = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET,
                                        &namedEmpty, &res3, NULL, NULL);
            check(hget == DISP_E_NONAMEDARGS && res3.vt == VT_EMPTY,
                  "a property read with a named argument is refused with DISP_E_NONAMEDARGS and answers nothing (finding 88)");
            VariantClear(&res3);
        }
        {
            DISPID namedId = 1;   // A_X
            DISPPARAMS namedEmpty = { NULL, &namedId, 0, 1 };
            HRESULT hreset = disp->Invoke(100, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD,
                                          &namedEmpty, NULL, NULL, NULL);
            double keptAfterNamed = 0;
            board->get_B_X(&keptAfterNamed);
            check(hreset == DISP_E_NONAMEDARGS && approx(keptAfterNamed, 2.5),
                  "a method called with a named argument is refused with DISP_E_NONAMEDARGS and runs nothing (finding 88)");
        }
        // Back to the default construction with an empty history for the checks
        // that follow — a build that ran the refused calls must not carry them
        // into the rest of the test.
        board->Reset();
        while (board->Undo() == S_OK) {}

        {
            LPOLESTR spname = (LPOLESTR)L"SetPoint";
            DISPID spid = 0;
            hr = disp->GetIDsOfNames(IID_NULL, &spname, 1, LOCALE_USER_DEFAULT, &spid);
            check(SUCCEEDED(hr) && spid == 104, "GetIDsOfNames(SetPoint) gives dispid 104");
            double bx = 0, by = 0, ax = 0, ay = 0;
            check(board->SetPoint(1, 2.5, -1.5) == S_OK &&
                  SUCCEEDED(board->get_B_X(&bx)) && SUCCEEDED(board->get_B_Y(&by)) &&
                  approx(bx, 2.5) && approx(by, -1.5),
                  "SetPoint moves B in one call, both coordinates");
            VARIANT_BOOL can = VARIANT_FALSE;
            board->get_CanUndo(&can);
            check(can == VARIANT_TRUE && board->Undo() == S_OK &&
                  SUCCEEDED(board->get_B_X(&bx)) && SUCCEEDED(board->get_B_Y(&by)) &&
                  approx(bx, 1.2) && approx(by, 1.4),
                  "one Undo restores both coordinates (the move was one step)");
            check(board->Undo() == S_FALSE, "SetPoint left no second undo step");
            board->get_A_X(&ax);
            board->get_A_Y(&ay);
            check(board->SetPoint(4, 1.0, 1.0) == E_INVALIDARG &&
                  board->SetPoint(-1, 1.0, 1.0) == E_INVALIDARG &&
                  board->SetPoint(0, 1e9, 0.0) == E_INVALIDARG &&
                  board->SetPoint(0, 0.0, 1e9) == E_INVALIDARG &&
                  SUCCEEDED(board->get_A_X(&ax)) && SUCCEEDED(board->get_A_Y(&ay)) &&
                  approx(ax, -1.6) && approx(ay, -0.9),
                  "SetPoint refuses a bad index or a coordinate it cannot keep, and A stays put");
            // A move to where the point already is is no change at all.
            while (board->Undo() == S_OK) {}
            check(board->SetPoint(3, -0.4, 2.6) == S_OK && SUCCEEDED(board->get_CanUndo(&can)) &&
                  can == VARIANT_FALSE,
                  "SetPoint to the point's own place is a no-op (no undo step)");
            // Through IDispatch: SetPoint(index, x, y) -> rgvarg[0] = y,
            // [1] = x, [2] = index.
            VARIANT spargs[3];
            for (int i = 0; i < 3; i++) VariantInit(&spargs[i]);
            spargs[0].vt = VT_R8; spargs[0].dblVal = 0.5;
            spargs[1].vt = VT_R8; spargs[1].dblVal = 0.25;
            spargs[2].vt = VT_I4; spargs[2].lVal = 0;
            DISPPARAMS spp = { spargs, NULL, 3, 0 };
            hr = disp->Invoke(104, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &spp, NULL, NULL, NULL);
            check(SUCCEEDED(hr) && SUCCEEDED(board->get_A_X(&ax)) && SUCCEEDED(board->get_A_Y(&ay)) &&
                  approx(ax, 0.25) && approx(ay, 0.5),
                  "Invoke SetPoint (104, index x y) moves the point like the method call");
            spp.cArgs = 2;
            check(disp->Invoke(104, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &spp, NULL, NULL, NULL) ==
                      DISP_E_BADPARAMCOUNT &&
                  SUCCEEDED(board->get_A_X(&ax)) && approx(ax, 0.25),
                  "Invoke SetPoint with too few arguments is refused and moves nothing");
        }
        // SetView (106): one call sets the view centre and the zoom, so the
        // whole view is one undo step and one Change("view"), where three
        // property puts leave three of each (and can leave a half-set view
        // when the third value is refused). Added in 0.59.0.
        board->ResetView();
        while (board->Undo() == S_OK) {}
        {
            LPOLESTR svname = (LPOLESTR)L"SetView";
            DISPID svid = 0;
            hr = disp->GetIDsOfNames(IID_NULL, &svname, 1, LOCALE_USER_DEFAULT, &svid);
            check(SUCCEEDED(hr) && svid == 106, "GetIDsOfNames(SetView) gives dispid 106");
            VARIANT svargs[3];
            for (int i = 0; i < 3; i++) VariantInit(&svargs[i]);
            svargs[0].vt = VT_R8; svargs[0].dblVal = 2.0;    // zoom
            svargs[1].vt = VT_R8; svargs[1].dblVal = -0.7;   // cy
            svargs[2].vt = VT_R8; svargs[2].dblVal = 1.5;    // cx
            DISPPARAMS svp = { svargs, NULL, 3, 0 };
            hr = disp->Invoke(106, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &svp, NULL, NULL, NULL);
            double vcx = 0, vcy = 0, vz = 0;
            check(SUCCEEDED(hr) && SUCCEEDED(board->get_ViewCenterX(&vcx)) &&
                  SUCCEEDED(board->get_ViewCenterY(&vcy)) && SUCCEEDED(board->get_Zoom(&vz)) &&
                  approx(vcx, 1.5) && approx(vcy, -0.7) && approx(vz, 2.0),
                  "Invoke SetView (106, cx cy zoom) sets the centre and the zoom in one call");
            VARIANT_BOOL vcan = VARIANT_FALSE;
            board->get_CanUndo(&vcan);
            check(vcan == VARIANT_TRUE && board->Undo() == S_OK &&
                  SUCCEEDED(board->get_ViewCenterX(&vcx)) && SUCCEEDED(board->get_ViewCenterY(&vcy)) &&
                  SUCCEEDED(board->get_Zoom(&vz)) && approx(vcx, 0.0) && approx(vcy, -0.7) &&
                  approx(vz, 1.0) && board->Undo() == S_FALSE,
                  "SetView is one undo step, and Undo restores the view it replaced");
            // A refused value leaves the whole view as it was: nothing is
            // half written.
            svargs[0].dblVal = 9.0;
            DISPPARAMS badzoom = { svargs, NULL, 3, 0 };
            hr = disp->Invoke(106, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &badzoom, NULL, NULL, NULL);
            check(hr == DISP_E_BADPARAMCOUNT && SUCCEEDED(board->get_ViewCenterX(&vcx)) &&
                  SUCCEEDED(board->get_Zoom(&vz)) && approx(vcx, 0.0) && approx(vz, 1.0),
                  "SetView refuses a zoom outside [0.25, 8] and changes nothing");
            svargs[0].dblVal = 2.0;
            svargs[2].dblVal = 1e9;
            DISPPARAMS badcx = { svargs, NULL, 3, 0 };
            hr = disp->Invoke(106, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &badcx, NULL, NULL, NULL);
            check(hr == DISP_E_BADPARAMCOUNT && SUCCEEDED(board->get_ViewCenterX(&vcx)) &&
                  SUCCEEDED(board->get_Zoom(&vz)) && approx(vcx, 0.0) && approx(vz, 1.0),
                  "SetView refuses a centre past 1e6 and changes nothing");
            svargs[2].dblVal = 1.5;
            svp.cArgs = 2;
            hr = disp->Invoke(106, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &svp, NULL, NULL, NULL);
            check(hr == DISP_E_BADPARAMCOUNT && SUCCEEDED(board->get_ViewCenterX(&vcx)) &&
                  approx(vcx, 0.0),
                  "Invoke SetView with too few arguments is refused and changes nothing");
            // Setting the view it already has is no change at all.
            while (board->Undo() == S_OK) {}
            svp.cArgs = 3;
            svargs[0].dblVal = 1.0;
            svargs[1].dblVal = -0.7;
            svargs[2].dblVal = 0.0;
            hr = disp->Invoke(106, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &svp, NULL, NULL, NULL);
            board->get_CanUndo(&vcan);
            check(SUCCEEDED(hr) && vcan == VARIANT_FALSE,
                  "SetView to the view already shown is a no-op (no undo step)");
            // The same method on the dual interface (vtable): the vtable call
            // and the IDispatch call are one implementation.
            check(board->SetView(-2.0, 1.0, 0.5) == S_OK &&
                  SUCCEEDED(board->get_ViewCenterX(&vcx)) && SUCCEEDED(board->get_ViewCenterY(&vcy)) &&
                  SUCCEEDED(board->get_Zoom(&vz)) && approx(vcx, -2.0) && approx(vcy, 1.0) &&
                  approx(vz, 0.5),
                  "SetView on the dual interface sets the centre and the zoom");
            check(board->SetView(0.0, 0.0, 0.1) == E_INVALIDARG &&
                  board->SetView(0.0, 1e9, 1.0) == E_INVALIDARG &&
                  SUCCEEDED(board->get_ViewCenterX(&vcx)) && SUCCEEDED(board->get_Zoom(&vz)) &&
                  approx(vcx, -2.0) && approx(vz, 0.5),
                  "SetView refuses an unusable value with E_INVALIDARG and leaves the view alone");
            board->ResetView();
            while (board->Undo() == S_OK) {}
            for (int i = 0; i < 3; i++) VariantClear(&svargs[i]);
        }
        // HasIntersection (17): a read-only flag that says whether E exists,
        // so a script need not compare the NaN of E_X with itself. Added in
        // 0.41.0; the derived values themselves are unchanged.
        board->Reset();
        {
            VARIANT_BOOL hi = VARIANT_FALSE;
            check(SUCCEEDED(board->get_HasIntersection(&hi)) && hi == VARIANT_TRUE,
                  "HasIntersection is TRUE on the default construction");
            board->put_C_X(100.0);
            board->put_C_Y(100.0);
            board->put_D_X(101.0);
            board->put_D_Y(100.0);
            double hex = 0;
            board->get_E_X(&hex);
            check(SUCCEEDED(board->get_HasIntersection(&hi)) && hi == VARIANT_FALSE && hex != hex,
                  "HasIntersection is FALSE when line CD misses the circle, and E_X is NaN");
            board->put_C_X(2.2); board->put_C_Y(-1.6);
            board->put_D_X(-0.4); board->put_D_Y(2.6);
            check(SUCCEEDED(board->get_HasIntersection(&hi)) && hi == VARIANT_TRUE,
                  "HasIntersection is TRUE again when the line meets the circle");
            LPOLESTR hname = (LPOLESTR)L"HasIntersection";
            DISPID hid = 0;
            hr = disp->GetIDsOfNames(IID_NULL, &hname, 1, LOCALE_USER_DEFAULT, &hid);
            VARIANT hres;
            VariantInit(&hres);
            DISPPARAMS none = { NULL, NULL, 0, 0 };
            HRESULT hv = SUCCEEDED(hr)
                ? disp->Invoke(hid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &none, &hres, NULL, NULL)
                : E_FAIL;
            VARIANT hval;
            VariantInit(&hval);
            hval.vt = VT_BOOL; hval.boolVal = VARIANT_FALSE;
            DISPPARAMS hargs = { &hval, NULL, 1, 0 };
            HRESULT hput = disp->Invoke(17, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &hargs,
                                        NULL, NULL, NULL);
            check(SUCCEEDED(hr) && hid == 17 && SUCCEEDED(hv) && hres.vt == VT_BOOL &&
                  hres.boolVal == VARIANT_TRUE && hput == DISP_E_MEMBERNOTFOUND,
                  "GetIDsOfNames(HasIntersection) gives dispid 17, IDispatch reads VT_BOOL, and a put is refused");
            VariantClear(&hres);
            check(board->get_HasIntersection(NULL) == E_POINTER,
                  "HasIntersection refuses a null out pointer");
        }
        // The second intersection F (0.64.0): a secant meets the circle at two
        // points, and E alone named only one end of the chord. F_X/F_Y (dispids
        // 19/20) and HasSecondIntersection (21) are derived like E: nothing is
        // stored, and a tangent (or a chord shorter than 1e-9 units) has E only.
        board->Reset();
        {
            VARIANT_BOOL first = VARIANT_FALSE, second = VARIANT_FALSE;
            double ax = 0, ay = 0, bx = 0, by = 0, cx = 0, cy = 0, dx = 0, dy = 0;
            double ex = 0, ey = 0, fx = 0, fy = 0;
            board->get_HasIntersection(&first);
            board->get_HasSecondIntersection(&second);
            board->get_A_X(&ax); board->get_A_Y(&ay);
            board->get_B_X(&bx); board->get_B_Y(&by);
            board->get_C_X(&cx); board->get_C_Y(&cy);
            board->get_D_X(&dx); board->get_D_Y(&dy);
            board->get_E_X(&ex); board->get_E_Y(&ey);
            board->get_F_X(&fx); board->get_F_Y(&fy);
            // Expected from the four free points alone: the radius is |AB| and
            // both intersections lie on the circle at A and on line CD.
            double r = sqrt((bx - ax) * (bx - ax) + (by - ay) * (by - ay));
            double de = sqrt((ex - ax) * (ex - ax) + (ey - ay) * (ey - ay)) - r;
            double df = sqrt((fx - ax) * (fx - ax) + (fy - ay) * (fy - ay)) - r;
            double len = sqrt((dx - cx) * (dx - cx) + (dy - cy) * (dy - cy));
            double offe = ((dx - cx) * (ey - cy) - (dy - cy) * (ex - cx)) / len;
            double offf = ((dx - cx) * (fy - cy) - (dy - cy) * (fx - cx)) / len;
            double sep = sqrt((fx - ex) * (fx - ex) + (fy - ey) * (fy - ey));
            check(first == VARIANT_TRUE && second == VARIANT_TRUE &&
                  fabs(de) < 1e-9 && fabs(df) < 1e-9 &&
                  fabs(offe) < 1e-9 && fabs(offf) < 1e-9 && sep > 1.0,
                  "the default construction meets the circle twice: E and F are both on the circle and on line CD (0.64.0)");
            // E is the root the smaller t gives, F the other; on a secant both
            // lie inside the circle's chord, so neither may be reported twice.
            check(fabs(ex - fx) + fabs(ey - fy) > 1.0 && ex == ex && fy == fy,
                  "E and F are two different points and both coordinates are numbers (0.64.0)");
            // A tangent has one point: the line x = A.x + r touches the circle at
            // the one point (A.x + r, A.y), where the two roots coincide.
            board->put_C_X(ax + r);
            board->put_C_Y(ay);
            board->put_D_X(ax + r);
            board->put_D_Y(ay + 1.0);
            double tfx = 0, tey = 0;
            board->get_HasSecondIntersection(&second);
            board->get_HasIntersection(&first);
            board->get_F_X(&tfx);
            board->get_E_Y(&tey);
            check(first == VARIANT_TRUE && second == VARIANT_FALSE && tfx != tfx &&
                  fabs(tey - ay) < 1e-9,
                  "a tangent has one intersection: HasSecondIntersection is FALSE and F_X is NaN (0.64.0)");
            // A line that misses the circle has neither point, and both read NaN.
            board->put_C_X(100.0); board->put_C_Y(100.0);
            board->put_D_X(101.0); board->put_D_Y(100.0);
            double nex = 0, nfx = 0, nfy = 0;
            board->get_HasIntersection(&first);
            board->get_HasSecondIntersection(&second);
            board->get_E_X(&nex); board->get_F_X(&nfx); board->get_F_Y(&nfy);
            check(first == VARIANT_FALSE && second == VARIANT_FALSE &&
                  nex != nex && nfx != nfx && nfy != nfy,
                  "a line that misses the circle has no E and no F, and all three read NaN (0.64.0)");
            board->Reset();
            // IDispatch: the names resolve to the dispatch IDs of the IDL, the
            // gets return VT_R8 / VT_BOOL and a put on them is refused (they
            // are read-only derived values).
            LPOLESTR fname = (LPOLESTR)L"F_X";
            LPOLESTR sname = (LPOLESTR)L"HasSecondIntersection";
            DISPID fid = 0, sid = 0;
            HRESULT hf2 = disp->GetIDsOfNames(IID_NULL, &fname, 1, LOCALE_USER_DEFAULT, &fid);
            HRESULT hs2 = disp->GetIDsOfNames(IID_NULL, &sname, 1, LOCALE_USER_DEFAULT, &sid);
            VARIANT fres, sres;
            VariantInit(&fres);
            VariantInit(&sres);
            DISPPARAMS none = { NULL, NULL, 0, 0 };
            HRESULT hget = SUCCEEDED(hf2)
                ? disp->Invoke(fid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &none,
                               &fres, NULL, NULL) : E_FAIL;
            HRESULT hget2 = SUCCEEDED(hs2)
                ? disp->Invoke(sid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &none,
                               &sres, NULL, NULL) : E_FAIL;
            double fexpect = 0;
            board->get_F_X(&fexpect);
            VARIANT fput;
            VariantInit(&fput);
            fput.vt = VT_R8;
            fput.dblVal = 1.0;
            DISPPARAMS putargs = { &fput, NULL, 1, 0 };
            HRESULT hput2 = disp->Invoke(19, IID_NULL, LOCALE_USER_DEFAULT,
                                        DISPATCH_PROPERTYPUT, &putargs, NULL, NULL, NULL);
            check(SUCCEEDED(hf2) && fid == 19 && SUCCEEDED(hs2) && sid == 21 &&
                  SUCCEEDED(hget) && fres.vt == VT_R8 && fres.dblVal == fexpect &&
                  SUCCEEDED(hget2) && sres.vt == VT_BOOL && sres.boolVal == VARIANT_TRUE,
                  "IDispatch reads F_X (dispid 19, VT_R8) and HasSecondIntersection (dispid 21, VT_BOOL) (0.64.0)");
            check(hput2 == DISP_E_MEMBERNOTFOUND,
                  "IDispatch refuses a put on F_X: the derived values are read-only (0.64.0)");
            VariantClear(&fres);
            VariantClear(&sres);
            check(board->get_F_X(NULL) == E_POINTER &&
                  board->get_F_Y(NULL) == E_POINTER &&
                  board->get_HasSecondIntersection(NULL) == E_POINTER,
                  "F_X, F_Y and HasSecondIntersection refuse a null out pointer (0.64.0)");
            board->Reset();
        }
        // Finding 74: a call with the wrong number of arguments is refused
        // with DISP_E_BADPARAMCOUNT, not carried out with the extras ignored.
        // VBScript's `b.Undo 5` used to undo.
        board->Reset();
        board->ResetView();
        board->put_Snap(0.0);
        while (board->Undo() == S_OK) {}
        {
            board->put_A_X(1.25);
            VARIANT one;
            VariantInit(&one);
            one.vt = VT_R8;
            one.dblVal = 2.0;
            DISPPARAMS onearg = { &one, NULL, 1, 0 };
            HRESULT h1 = disp->Invoke(102, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD,
                                      &onearg, NULL, NULL, NULL);
            double ax = 0;
            board->get_A_X(&ax);
            check(h1 == DISP_E_BADPARAMCOUNT && approx(ax, 1.25),
                  "Invoke Undo with an argument is refused and does not undo");
            VARIANT_BOOL can = VARIANT_FALSE;
            board->get_CanUndo(&can);
            check(can == VARIANT_TRUE,
                  "the refused Undo left the undo history alone");
            board->put_B_X(1.2);
            VARIANT two[2];
            VariantInit(&two[0]);
            VariantInit(&two[1]);
            two[0].vt = VT_R8; two[0].dblVal = 0.5;
            two[1].vt = VT_R8; two[1].dblVal = 0.75;
            DISPPARAMS twoput = { two, NULL, 2, 0 };
            HRESULT hp = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT,
                                      &twoput, NULL, NULL, NULL);
            double bx = 0;
            board->get_B_X(&bx);
            check(hp == DISP_E_BADPARAMCOUNT && approx(bx, 1.2),
                  "Invoke a property put with two values is refused and writes nothing");
            VARIANT gres;
            VariantInit(&gres);
            HRESULT hg = disp->Invoke(3, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET,
                                      &onearg, &gres, NULL, NULL);
            check(hg == DISP_E_BADPARAMCOUNT && gres.vt == VT_EMPTY,
                  "Invoke a property get with an argument is refused");
            VARIANT four[4];
            for (int i = 0; i < 4; i++) {
                VariantInit(&four[i]);
                four[i].vt = VT_R8;
                four[i].dblVal = 0.0;
            }
            four[3].vt = VT_I4; four[3].lVal = 0;
            DISPPARAMS fourargs = { four, NULL, 4, 0 };
            HRESULT h4 = disp->Invoke(104, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD,
                                      &fourargs, NULL, NULL, NULL);
            board->get_A_X(&ax);
            check(h4 == DISP_E_BADPARAMCOUNT && approx(ax, 1.25),
                  "Invoke SetPoint with four arguments is refused and moves nothing");
        }
        board->Reset();
        board->ResetView();
        board->Reset();
        IOleObject *fl = NULL;
        if (SUCCEEDED(board->QueryInterface(IID_IOleObject, (void **)&fl)) && fl) {
            fl->DoVerb(OLEIVERB_DISCARDUNDOSTATE, NULL, NULL, 0, NULL, NULL);
            fl->Release();
        }
        disp->Release();
    }

    // Undo: every change to the construction, the view or the grid can be
    // taken back, one change per Undo, up to 32 deep; a put that changes
    // nothing saves nothing; Reset is undoable too.
    {
        while (board->Undo() == S_OK) {}
        VARIANT_BOOL can = VARIANT_TRUE;
        check(SUCCEEDED(board->get_CanUndo(&can)) && can == VARIANT_FALSE &&
              board->Undo() == S_FALSE,
              "an empty undo stack answers CanUndo = FALSE and Undo = S_FALSE");

        double a0 = 0;
        board->get_A_X(&a0);
        board->put_A_X(a0);   // the same value: nothing to remember
        check(SUCCEEDED(board->get_CanUndo(&can)) && can == VARIANT_FALSE,
              "a put of the value already there adds no undo step");

        board->put_A_X(a0 + 1.0);
        check(SUCCEEDED(board->get_CanUndo(&can)) && can == VARIANT_TRUE &&
              board->Undo() == S_OK &&
              SUCCEEDED(board->get_A_X(&a0)) && approx(a0, -1.6) &&
              SUCCEEDED(board->get_CanUndo(&can)) && can == VARIANT_FALSE,
              "Undo restores A_X to -1.6 and empties the stack");

        // Three changes, three undos, newest first.
        board->get_A_X(&a0);
        board->put_A_X(3.0);
        board->put_A_X(4.0);
        board->put_A_X(5.0);
        double a1 = 0, a2 = 0, a3 = 0;
        board->Undo(); board->get_A_X(&a1);
        board->Undo(); board->get_A_X(&a2);
        board->Undo(); board->get_A_X(&a3);
        check(approx(a1, 4.0) && approx(a2, 3.0) && approx(a3, a0),
              "three puts undo back one at a time");

        // The view and the grid are part of the same undo history.
        board->put_Zoom(2.0);
        board->put_Snap(0.5);
        double z1 = 0, s1 = 0, z2 = 0;
        board->Undo();
        board->get_Zoom(&z1); board->get_Snap(&s1);
        board->Undo();
        board->get_Zoom(&z2);
        check(approx(z1, 2.0) && approx(s1, 0.0) && approx(z2, 1.0),
              "Undo takes back the grid, then the zoom");
        board->put_Snap(0.0);

        // Reset is a change like any other.
        board->put_A_X(2.0);
        board->Reset();
        double az = 0;
        board->get_A_X(&az);
        check(approx(az, -1.6) && board->Undo() == S_OK && SUCCEEDED(board->get_A_X(&az)) &&
              approx(az, 2.0),
              "Undo takes back Reset");

        // Depth: 40 changes, at most 32 can be undone.
        double base = 0;
        board->get_A_X(&base);
        for (int i = 1; i <= 40; i++) board->put_A_X(base + i * 0.1);
        int steps = 0;
        while (board->Undo() == S_OK) ++steps;
        check(steps == 32, "the undo history is 32 steps deep");
        board->Reset();
        while (board->Undo() == S_OK) {}

        // Through IDispatch: names, the boolean property and the method.
        IDispatch *d2 = NULL;
        if (SUCCEEDED(board->QueryInterface(IID_IDispatch, (void **)&d2)) && d2) {
            LPOLESTR uname = (LPOLESTR)L"Undo";
            LPOLESTR cname = (LPOLESTR)L"CanUndo";
            DISPID uids = 0, cids = 0;
            check(SUCCEEDED(d2->GetIDsOfNames(IID_NULL, &uname, 1, LOCALE_USER_DEFAULT, &uids)) && uids == 102 &&
                  SUCCEEDED(d2->GetIDsOfNames(IID_NULL, &cname, 1, LOCALE_USER_DEFAULT, &cids)) && cids == 16,
                  "GetIDsOfNames(Undo) is 102 and CanUndo is 16");
            DISPPARAMS empty = { NULL, NULL, 0, 0 };
            VARIANT res;
            VariantInit(&res);
            check(d2->Invoke(102, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &empty, NULL, NULL, NULL) == S_FALSE,
                  "Invoke Undo with nothing to undo answers S_FALSE");
            board->put_B_X(2.0);
            check(SUCCEEDED(d2->Invoke(102, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &empty, NULL, NULL, NULL)) &&
                  SUCCEEDED(d2->Invoke(16, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &empty, &res, NULL, NULL)) &&
                  res.vt == VT_BOOL && res.boolVal == VARIANT_FALSE,
                  "Invoke Undo takes the change back and CanUndo reads FALSE as a BOOL");
            VariantClear(&res);
            board->put_B_X(2.0);
            VariantInit(&res);
            check(SUCCEEDED(d2->Invoke(16, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &empty, &res, NULL, NULL)) &&
                  res.vt == VT_BOOL && res.boolVal == VARIANT_TRUE,
                  "CanUndo reads TRUE as a BOOL after a change");
            VariantClear(&res);
            d2->Release();
        }

        // Ctrl+Z goes through TranslateAccelerator: the key state of this
        // thread says whether Ctrl is held, so the test can set it.
        IOleInPlaceActiveObject *ipa = NULL;
        if (SUCCEEDED(board->QueryInterface(IID_IOleInPlaceActiveObject, (void **)&ipa)) && ipa) {
            double a_before = 0;
            board->get_A_X(&a_before);
            board->put_A_X(7.0);
            BYTE ks[256];
            GetKeyboardState(ks);
            MSG m;
            ZeroMemory(&m, sizeof m);
            m.message = WM_KEYDOWN;
            m.wParam = 'Z';
            check(ipa->TranslateAccelerator(&m) == S_FALSE,
                  "TranslateAccelerator leaves Ctrl-less Z to the host");
            ks[VK_CONTROL] |= 0x80;
            SetKeyboardState(ks);
            HRESULT hr_z = ipa->TranslateAccelerator(&m);
            BYTE up[256];
            ZeroMemory(up, sizeof up);
            SetKeyboardState(up);
            double a_after = 0;
            board->get_A_X(&a_after);
            check(hr_z == S_OK && approx(a_after, a_before),
                  "TranslateAccelerator takes Ctrl+Z and undoes the last change");
            // Ctrl+arrow pans the view without needing a selection, and one
            // Ctrl+Z takes the pan back.
            double cx0 = 0, cx1 = 0, cy0 = 0, cy1 = 0, zoom = 0;
            board->ResetView();
            if (SUCCEEDED(board->get_ViewCenterX(&cx0)) && SUCCEEDED(board->get_Zoom(&zoom))) {
                ZeroMemory(ks, sizeof ks);
                ks[VK_CONTROL] |= 0x80;
                SetKeyboardState(ks);
                MSG p;
                ZeroMemory(&p, sizeof p);
                p.message = WM_KEYDOWN;
                p.wParam = VK_RIGHT;
                HRESULT hr_p = ipa->TranslateAccelerator(&p);
                ZeroMemory(up, sizeof up);
                SetKeyboardState(up);
                board->get_ViewCenterX(&cx1);
                check(hr_p == S_OK && approx(cx1 - cx0, 0.1 * 11.6 / zoom),
                      "TranslateAccelerator takes Ctrl+Right and pans the view by a tenth of it");
                board->get_ViewCenterY(&cy0);
                ks[VK_CONTROL] |= 0x80;
                ks[VK_SHIFT] |= 0x80;
                SetKeyboardState(ks);
                p.wParam = VK_UP;
                ipa->TranslateAccelerator(&p);
                ZeroMemory(up, sizeof up);
                SetKeyboardState(up);
                board->get_ViewCenterY(&cy1);
                check(approx(cy1 - cy0, 0.2 * 8.6 / zoom),
                      "Ctrl+Shift+Up pans the view by a fifth of its height");
                check(board->Undo() == S_OK && SUCCEEDED(board->get_ViewCenterY(&cy1)) &&
                      approx(cy1, cy0),
                      "one Undo takes the keyboard pan back");
            }
            // Ctrl+Y redoes what Ctrl+Z took back, and Ctrl+Shift+Z does too.
            {
                double a_kb = 0;
                board->get_A_X(&a_kb);
                board->put_A_X(a_kb + 1.0);
                MSG k;
                ZeroMemory(&k, sizeof k);
                k.message = WM_KEYDOWN;
                k.wParam = 'Z';
                ZeroMemory(ks, sizeof ks);
                ks[VK_CONTROL] |= 0x80;
                SetKeyboardState(ks);
                ipa->TranslateAccelerator(&k);
                ZeroMemory(up, sizeof up);
                SetKeyboardState(up);
                double a_undone = 0, a_redone = 0, a_redone2 = 0;
                board->get_A_X(&a_undone);
                ZeroMemory(ks, sizeof ks);
                ks[VK_CONTROL] |= 0x80;
                SetKeyboardState(ks);
                k.wParam = 'Y';
                HRESULT hy = ipa->TranslateAccelerator(&k);
                ZeroMemory(up, sizeof up);
                SetKeyboardState(up);
                board->get_A_X(&a_redone);
                ZeroMemory(ks, sizeof ks);
                ks[VK_CONTROL] |= 0x80;
                ks[VK_SHIFT] |= 0x80;
                SetKeyboardState(ks);
                k.wParam = 'Z';
                HRESULT hsz = ipa->TranslateAccelerator(&k);
                ZeroMemory(up, sizeof up);
                SetKeyboardState(up);
                board->get_A_X(&a_redone2);
                check(approx(a_undone, a_kb) && hy == S_OK && approx(a_redone, a_kb + 1.0) &&
                      hsz == S_FALSE && approx(a_redone2, a_kb + 1.0),
                      "TranslateAccelerator takes Ctrl+Y to redo, and Ctrl+Shift+Z with nothing to redo is the host's");
            }
            ipa->Release();
        }
        board->put_Snap(0.0);
        while (board->Undo() == S_OK) {}

        // Redo (0.42.0): the states Undo pops are kept, so Redo walks forward
        // again; a new change discards that history. Redo is itself undoable.
        {
            double ra = 0, r1 = 0, r2 = 0;
            VARIANT_BOOL rcan = VARIANT_TRUE;
            while (board->Redo() == S_OK) {}
            check(SUCCEEDED(board->get_CanRedo(&rcan)) && rcan == VARIANT_FALSE &&
                  board->Redo() == S_FALSE,
                  "an empty redo stack answers CanRedo = FALSE and Redo = S_FALSE");
            board->get_A_X(&ra);
            board->put_A_X(ra + 1.0);
            board->put_A_X(ra + 2.0);
            board->Undo();
            board->Undo();
            check(SUCCEEDED(board->get_CanRedo(&rcan)) && rcan == VARIANT_TRUE,
                  "Undo leaves the state it replaced available to Redo");
            board->Redo();
            board->get_A_X(&r1);
            board->Redo();
            board->get_A_X(&r2);
            check(approx(r1, ra + 1.0) && approx(r2, ra + 2.0) &&
                  SUCCEEDED(board->get_CanRedo(&rcan)) && rcan == VARIANT_FALSE,
                  "two Redos walk forward again through the two undone puts");
            check(board->Undo() == S_OK && SUCCEEDED(board->get_A_X(&r1)) &&
                  approx(r1, ra + 1.0) && board->Undo() == S_OK &&
                  SUCCEEDED(board->get_A_X(&r2)) && approx(r2, ra),
                  "Undo takes a Redo back, one step at a time");
            board->Redo();
            board->put_A_X(ra + 7.0);
            check(SUCCEEDED(board->get_CanRedo(&rcan)) && rcan == VARIANT_FALSE &&
                  board->Redo() == S_FALSE,
                  "a new change discards the redo history");
            // Through IDispatch: names, the boolean property and the method.
            IDispatch *d3 = NULL;
            if (SUCCEEDED(board->QueryInterface(IID_IDispatch, (void **)&d3)) && d3) {
                LPOLESTR rname = (LPOLESTR)L"Redo";
                LPOLESTR rcanName = (LPOLESTR)L"CanRedo";
                DISPID rids = 0, rcids = 0;
                check(SUCCEEDED(d3->GetIDsOfNames(IID_NULL, &rname, 1, LOCALE_USER_DEFAULT, &rids)) &&
                      rids == 105 &&
                      SUCCEEDED(d3->GetIDsOfNames(IID_NULL, &rcanName, 1, LOCALE_USER_DEFAULT, &rcids)) &&
                      rcids == 18,
                      "GetIDsOfNames(Redo) is 105 and CanRedo is 18");
                DISPPARAMS empty = { NULL, NULL, 0, 0 };
                VARIANT res;
                VariantInit(&res);
                check(d3->Invoke(105, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &empty, NULL, NULL, NULL) ==
                          S_FALSE,
                      "Invoke Redo with nothing to redo answers S_FALSE");
                board->Undo();   // the put_A_X(ra + 7.0) is now on the redo stack
                check(SUCCEEDED(d3->Invoke(105, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &empty, NULL, NULL, NULL)) &&
                      SUCCEEDED(board->get_A_X(&r1)) && approx(r1, ra + 7.0) &&
                      SUCCEEDED(d3->Invoke(18, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &empty, &res, NULL, NULL)) &&
                      res.vt == VT_BOOL && res.boolVal == VARIANT_FALSE,
                      "Invoke Redo restores the change and CanRedo reads FALSE as a BOOL");
                VariantClear(&res);
                board->Undo();
                VariantInit(&res);
                check(SUCCEEDED(d3->Invoke(18, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &empty, &res, NULL, NULL)) &&
                      res.vt == VT_BOOL && res.boolVal == VARIANT_TRUE,
                      "CanRedo reads TRUE as a BOOL with something to redo");
                VariantClear(&res);
                d3->Release();
            }
        }
        while (board->Redo() == S_OK) {}
        while (board->Undo() == S_OK) {}
    }

    // Events: advise a sink and change the construction.
    IConnectionPointContainer *cpc = NULL;
    IConnectionPoint *cp = NULL;
    Sink *sink = new Sink();
    DWORD cookie = 0;
    hr = board->QueryInterface(IID_IConnectionPointContainer, (void **)&cpc);
    check(SUCCEEDED(hr) && cpc != NULL, "IConnectionPointContainer is available");
    if (cpc) {
        hr = cpc->FindConnectionPoint(IID_IGeoBoardEvents, &cp);
        check(SUCCEEDED(hr) && cp != NULL, "connection point IGeoBoardEvents is found");
    }
    if (cp) {
        IID got = GUID_NULL;
        check(SUCCEEDED(cp->GetConnectionInterface(&got)) && IsEqualIID(got, IID_IGeoBoardEvents),
              "GetConnectionInterface reports IGeoBoardEvents");
        hr = cp->Advise((IDispatch *)sink, &cookie);
        check(SUCCEEDED(hr) && cookie != 0, "sink advised");

        // EnumConnections hands out the advised sink and its cookie.
        IEnumConnections *ec = NULL;
        check(SUCCEEDED(cp->EnumConnections(&ec)) && ec != NULL, "EnumConnections is available");
        if (ec) {
            CONNECTDATA data;
            ULONG fetched = 0;
            // finding 72: a Next of zero items is S_FALSE, and two items
            // without a fetched count is E_INVALIDARG; neither advances.
            ULONG zf = 99;
            check(ec->Next(0, &data, &zf) == S_FALSE && zf == 0,
                  "EnumConnections::Next(0) fetches nothing and answers S_FALSE");
            check(ec->Next(2, &data, NULL) == E_INVALIDARG,
                  "EnumConnections::Next(2) without a fetched count is refused with E_INVALIDARG");
            hr = ec->Next(1, &data, &fetched);
            check(hr == S_OK && fetched == 1 && data.pUnk != NULL && data.dwCookie == cookie,
                  "EnumConnections returns the sink and its cookie");
            if (data.pUnk) data.pUnk->Release();
            check(ec->Next(1, &data, &fetched) == S_FALSE && fetched == 0,
                  "EnumConnections is exhausted after one item");
            ec->Reset();
            IEnumConnections *clone = NULL;
            CONNECTDATA cdata;
            ULONG cfetched = 0;
            HRESULT ch = E_FAIL;
            if (SUCCEEDED(ec->Clone(&clone)) && clone) ch = clone->Next(1, &cdata, &cfetched);
            check(ch == S_OK && cfetched == 1 && cdata.pUnk != NULL,
                  "EnumConnections::Clone starts over");
            if (cdata.pUnk) cdata.pUnk->Release();
            if (clone) clone->Release();
            ec->Release();
        }

        // EnumConnectionPoints over the container: one point, then done.
        if (cpc) {
            IEnumConnectionPoints *ep = NULL;
            check(SUCCEEDED(cpc->EnumConnectionPoints(&ep)) && ep != NULL,
                  "EnumConnectionPoints is available");
            if (ep) {
                IConnectionPoint *p1 = NULL, *p2 = NULL;
                ULONG f1 = 0, f2 = 0;
                ULONG zf = 99;
                check(ep->Next(0, &p1, &zf) == S_FALSE && zf == 0 && p1 == NULL,
                      "EnumConnectionPoints::Next(0) fetches nothing and answers S_FALSE");
                check(ep->Next(2, &p1, NULL) == E_INVALIDARG,
                      "EnumConnectionPoints::Next(2) without a fetched count is refused with E_INVALIDARG");
                HRESULT h1 = ep->Next(1, &p1, &f1);
                HRESULT h2 = ep->Next(1, &p2, &f2);
                IID iid = GUID_NULL;
                check(h1 == S_OK && f1 == 1 && p1 != NULL &&
                      SUCCEEDED(p1->GetConnectionInterface(&iid)) && IsEqualIID(iid, IID_IGeoBoardEvents) &&
                      h2 == S_FALSE && f2 == 0,
                      "EnumConnectionPoints lists exactly the IGeoBoardEvents point");
                if (p1) p1->Release();
                if (p2) p2->Release();
                ep->Release();
            }
        }

        DWORD second = 0;
        hr = cp->Advise((IDispatch *)sink, &second);
        check(hr == CONNECT_E_ADVISELIMIT, "a second sink is refused with CONNECT_E_ADVISELIMIT");
        board->put_B_X(1.7);
        check(sink->changes == 1 && lstrcmpA(sink->last, "point") == 0,
              "putting B_X raises Change(\"point\")");
        board->Reset();
        check(sink->changes == 2 && lstrcmpA(sink->last, "reset") == 0,
              "Reset raises Change(\"reset\")");
        board->put_Zoom(1.5);
        check(sink->changes == 3 && lstrcmpA(sink->last, "view") == 0,
              "putting Zoom raises Change(\"view\")");
        // A write that stores the value already there is no change: no event,
        // no undo step, and the control stays clean.
        board->put_B_X(1.2);   // B_X is 1.2 after the Reset above
        board->put_Zoom(1.5);
        board->put_ViewCenterX(0.0);
        board->Reset();        // the construction is already the default one
        check(sink->changes == 3, "writes of the values already stored raise no Change event");
        // Redo (0.42.0) raises its own event, so a client that follows undo
        // also hears the way back.
        board->Undo();
        bool undo_evt = sink->changes == 4 && lstrcmpA(sink->last, "undo") == 0;
        board->Redo();
        check(undo_evt && sink->changes == 5 && lstrcmpA(sink->last, "redo") == 0,
              "Undo then Redo raise Change(\"undo\") then Change(\"redo\")");
        check(SUCCEEDED(cp->Unadvise(cookie)) && FAILED(cp->Unadvise(cookie)),
              "Unadvise succeeds once and fails the second time");
        board->put_B_X(1.9);
        check(sink->changes == 5, "no event after Unadvise");
        cp->Release();
    }
    if (cpc) cpc->Release();
    sink->Release();
    board->ResetView();

    // IViewObject: the advice keeps the aspect and the flags it was given,
    // refuses an aspect the control does not draw, notifies on a change, and
    // honours ADVF_PRIMEFIRST and ADVF_ONLYONCE.
    {
        IViewObject *vo = NULL;
        hr = board->QueryInterface(IID_IViewObject, (void **)&vo);
        check(SUCCEEDED(hr) && vo != NULL, "IViewObject is available");
        if (vo) {
            ViewSink *vs = new ViewSink();
            check(vo->SetAdvise(DVASPECT_THUMBNAIL, 0, (IAdviseSink *)vs) == DV_E_DVASPECT,
                  "SetAdvise refuses an aspect the control does not draw");
            check(SUCCEEDED(vo->SetAdvise(DVASPECT_CONTENT, 0, (IAdviseSink *)vs)),
                  "SetAdvise(DVASPECT_CONTENT) is accepted");
            DWORD asp = 0, adv = 1;
            IAdviseSink *back = NULL;
            check(SUCCEEDED(vo->GetAdvise(&asp, &adv, &back)) && asp == DVASPECT_CONTENT &&
                  adv == 0 && back == (IAdviseSink *)vs,
                  "GetAdvise reports the aspect, the flags and the sink SetAdvise was given");
            if (back) back->Release();
            board->put_B_X(1.5);
            check(vs->views == 1 && vs->lastAspect == DVASPECT_CONTENT,
                  "a change calls OnViewChange(DVASPECT_CONTENT) on the advised sink");
            check(SUCCEEDED(vo->SetAdvise(DVASPECT_CONTENT, ADVF_PRIMEFIRST, (IAdviseSink *)vs)) &&
                  vs->views == 2,
                  "ADVF_PRIMEFIRST fires OnViewChange at once");
            adv = 0;
            check(SUCCEEDED(vo->GetAdvise(&asp, &adv, NULL)) && adv == ADVF_PRIMEFIRST,
                  "GetAdvise reports the ADVF_PRIMEFIRST flag that was set");
            check(SUCCEEDED(vo->SetAdvise(DVASPECT_CONTENT, ADVF_ONLYONCE, (IAdviseSink *)vs)) &&
                  vs->views == 2,
                  "SetAdvise(ADVF_ONLYONCE) does not fire by itself");
            board->put_B_X(2.1);
            board->put_B_X(2.2);
            check(vs->views == 3, "ADVF_ONLYONCE ends the advice after the first change");
            back = (IAdviseSink *)vs;
            check(SUCCEEDED(vo->GetAdvise(NULL, NULL, &back)) && back == NULL,
                  "GetAdvise answers no sink after ADVF_ONLYONCE ended the advice");
            check(SUCCEEDED(vo->SetAdvise(DVASPECT_CONTENT, 0, NULL)),
                  "SetAdvise(NULL) clears the advice");
            vs->Release();
            vo->Release();
        }
    }

    // IViewObject advice re-entrancy: the sink may call SetAdvise from inside
    // OnViewChange (finding 61). Before, notify_view_change used m_advise after
    // the call: with ADVF_ONLYONCE it would release the cleared (NULL) pointer,
    // or the newly installed sink it never hooked for ADVF_ONLYONCE.
    {
        IViewObject *vo2 = NULL;
        hr = board->QueryInterface(IID_IViewObject, (void **)&vo2);
        if (SUCCEEDED(hr) && vo2) {
            ReentrantViewSink *rs = new ReentrantViewSink(vo2);
            rs->clear = true;
            check(SUCCEEDED(vo2->SetAdvise(DVASPECT_CONTENT, ADVF_ONLYONCE, (IAdviseSink *)rs)),
                  "ADVF_ONLYONCE advice is accepted on the re-entrant sink");
            board->put_B_X(2.3);
            IAdviseSink *back = (IAdviseSink *)rs;
            check(rs->views == 1 &&
                  SUCCEEDED(vo2->GetAdvise(NULL, NULL, &back)) && back == NULL,
                  "a sink that clears the advice inside OnViewChange leaves the advice cleared");
            if (back) back->Release();
            board->put_B_X(2.35);
            check(rs->views == 1, "after that the cleared sink hears no further OnViewChange");
            rs->Release();
            // Replacing the advice from inside the call: the new sink is the
            // one notified next, the old one is not released by the ONLYONCE
            // path (it is not the advised sink any more).
            ViewSink *v2 = new ViewSink();
            ReentrantViewSink *rs2 = new ReentrantViewSink(vo2);
            rs2->other = (IAdviseSink *)v2;
            check(SUCCEEDED(vo2->SetAdvise(DVASPECT_CONTENT, ADVF_ONLYONCE, (IAdviseSink *)rs2)),
                  "ADVF_ONLYONCE advice is accepted on the swapping sink");
            board->put_B_X(2.4);
            back = (IAdviseSink *)rs2;
            DWORD advf = 1;
            check(rs2->views == 1 && SUCCEEDED(vo2->GetAdvise(NULL, &advf, &back)) &&
                  back == (IAdviseSink *)v2 && advf == 0,
                  "a sink that replaces the advice inside OnViewChange leaves the new sink advised");
            if (back) back->Release();
            board->put_B_X(2.5);
            check(rs2->views == 1 && v2->views == 1,
                  "the replaced sink is the one notified next, the old one is not");
            board->put_B_X(2.6);
            check(rs2->views == 1 && v2->views == 2,
                  "the replacement advice stays in force (no ADVF_ONLYONCE on it)");
            vo2->SetAdvise(DVASPECT_CONTENT, 0, NULL);
            vo2->Release();
            rs2->Release();
            v2->Release();
            board->Reset();
        }
    }

    // SetAdvise: the new sink is held before the old one is dropped, so
    // re-advising the very sink the control already advises does not free it;
    // and the ADVF_PRIMEFIRST call is the one change ADVF_ONLYONCE allows, so
    // the advice ends there (finding 66).
    {
        IViewObject *vo3 = NULL;
        hr = board->QueryInterface(IID_IViewObject, (void **)&vo3);
        if (SUCCEEDED(hr) && vo3) {
            g_liveSinks = 0;
            LiveViewSink *ls = new LiveViewSink();
            check(SUCCEEDED(vo3->SetAdvise(DVASPECT_CONTENT, 0, (IAdviseSink *)ls)),
                  "SetAdvise accepts a sink the control is to hold");
            ls->Release();                       // the control holds the last reference now
            check(g_liveSinks == 1, "the advised sink is alive while the control holds it");
            check(SUCCEEDED(vo3->SetAdvise(DVASPECT_CONTENT, 0, (IAdviseSink *)ls)),
                  "re-advising the sink the control already advises succeeds");
            check(g_liveSinks == 1,
                  "re-advising a sink does not release the last reference to it (finding 66)");
            board->put_B_X(2.6);
            check(g_liveSinks == 1 && ls->views == 1,
                  "the re-advised sink is still called on a change");
            check(SUCCEEDED(vo3->SetAdvise(DVASPECT_CONTENT, 0, NULL)) && g_liveSinks == 0,
                  "SetAdvise(NULL) releases the last reference to the advised sink");
            // The prime fire with ADVF_ONLYONCE: that call is the only one.
            LiveViewSink *ls2 = new LiveViewSink();
            check(SUCCEEDED(vo3->SetAdvise(DVASPECT_CONTENT, ADVF_PRIMEFIRST | ADVF_ONLYONCE,
                                           (IAdviseSink *)ls2)) &&
                  ls2->views == 1,
                  "ADVF_PRIMEFIRST fires OnViewChange at once with ADVF_ONLYONCE");
            board->put_B_X(2.7);
            IAdviseSink *back = (IAdviseSink *)ls2;
            check(ls2->views == 1 && SUCCEEDED(vo3->GetAdvise(NULL, NULL, &back)) && back == NULL,
                  "the prime fire is the one change ADVF_ONLYONCE allows");
            ls2->Release();
            // A sink that clears the advice from inside the prime fire: it is
            // called once, stays alive for the call, and the advice ends cleared.
            ReentrantViewSink *rs3 = new ReentrantViewSink(vo3);
            rs3->clear = true;
            check(SUCCEEDED(vo3->SetAdvise(DVASPECT_CONTENT, ADVF_PRIMEFIRST,
                                           (IAdviseSink *)rs3)) &&
                  rs3->views == 1,
                  "a sink that clears the advice during the prime fire is called once");
            back = (IAdviseSink *)rs3;
            check(SUCCEEDED(vo3->GetAdvise(NULL, NULL, &back)) && back == NULL,
                  "the advice cleared during the prime fire stays cleared");
            if (back) back->Release();
            rs3->Release();
            check(g_liveSinks == 0, "no view sink outlives its advice");
            vo3->Release();
        }
    }

    // IOleControl::FreezeEvents stops the Change events while the container has
    // them frozen; OLEIVERB_DISCARDUNDOSTATE drops the undo history; OnMnemonic
    // answers S_FALSE (no mnemonics); Draw refuses a null pointer with
    // E_POINTER and a wrong aspect with DV_E_DVASPECT.
    {
        Sink *s2 = new Sink();
        IConnectionPointContainer *cpc2 = NULL;
        IConnectionPoint *cp2 = NULL;
        DWORD ck2 = 0;
        if (SUCCEEDED(board->QueryInterface(IID_IConnectionPointContainer, (void **)&cpc2)) && cpc2 &&
            SUCCEEDED(cpc2->FindConnectionPoint(IID_IGeoBoardEvents, &cp2)) && cp2 &&
            SUCCEEDED(cp2->Advise((IDispatch *)s2, &ck2))) {
            IOleControl *oc = NULL;
            if (SUCCEEDED(board->QueryInterface(IID_IOleControl, (void **)&oc)) && oc) {
                board->put_B_X(1.5);
                int before = s2->changes;
                check(SUCCEEDED(oc->FreezeEvents(TRUE)), "FreezeEvents(TRUE) succeeds");
                board->put_B_X(1.6);
                check(s2->changes == before, "no Change event while the container has events frozen");
                oc->FreezeEvents(FALSE);
                board->put_B_X(1.7);
                check(s2->changes == before + 1, "events fire again after FreezeEvents(FALSE)");
                MSG mn;
                ZeroMemory(&mn, sizeof mn);
                mn.message = WM_KEYDOWN;
                mn.wParam = 'A';
                check(oc->OnMnemonic(&mn) == S_FALSE, "OnMnemonic answers S_FALSE (no mnemonics)");
                oc->Release();
            }
            IOleObject *olv2 = NULL;
            if (SUCCEEDED(board->QueryInterface(IID_IOleObject, (void **)&olv2)) && olv2) {
                board->put_B_X(1.8);
                VARIANT_BOOL uc = VARIANT_FALSE;
                check(SUCCEEDED(board->get_CanUndo(&uc)) && uc == VARIANT_TRUE &&
                      olv2->DoVerb(OLEIVERB_DISCARDUNDOSTATE, NULL, NULL, 0, NULL, NULL) == S_OK &&
                      SUCCEEDED(board->get_CanUndo(&uc)) && uc == VARIANT_FALSE,
                      "DoVerb(OLEIVERB_DISCARDUNDOSTATE) drops the undo history");
                olv2->Release();
            }
            IViewObject *vo2 = NULL;
            if (SUCCEEDED(board->QueryInterface(IID_IViewObject, (void **)&vo2)) && vo2) {
                RECTL r = { 0, 0, 100, 80 };
                HDC dc = GetDC(NULL);
                check(vo2->Draw(DVASPECT_CONTENT, -1, NULL, NULL, NULL, NULL, &r, NULL, NULL, 0) == E_POINTER,
                      "Draw refuses a null HDC with E_POINTER");
                check(vo2->Draw(DVASPECT_CONTENT, -1, NULL, NULL, NULL, dc, NULL, NULL, NULL, 0) == E_POINTER,
                      "Draw refuses a null bounds with E_POINTER");
                check(vo2->Draw(DVASPECT_THUMBNAIL, -1, NULL, NULL, NULL, dc, &r, NULL, NULL, 0) == DV_E_DVASPECT,
                      "Draw refuses another aspect with DV_E_DVASPECT");
                // Finding 79: lindex is part of the request. Only -1 (the
                // whole aspect) exists, and the documented answer for any other
                // index is DV_E_LINDEX; answering S_OK and drawing the same
                // picture hid the mistake, as it did for GetData (finding 33).
                check(vo2->Draw(DVASPECT_CONTENT, 0, NULL, NULL, NULL, dc, &r, NULL, NULL, 0) == DV_E_LINDEX,
                      "Draw refuses lindex 0 with DV_E_LINDEX (finding 79)");
                check(vo2->Draw(DVASPECT_CONTENT, 5, NULL, NULL, NULL, dc, &r, NULL, NULL, 0) == DV_E_LINDEX,
                      "Draw refuses lindex 5 with DV_E_LINDEX (finding 79)");
                {
                    HRESULT dhr = S_OK;
                    int nw = drawn_nonwhite(vo2, 200, 150, 0, &dhr);
                    check(dhr == DV_E_LINDEX && nw == 0,
                          "a refused lindex draws nothing onto the DC (finding 79)");
                    int ok = drawn_nonwhite(vo2, 200, 150, -1, &dhr);
                    check(dhr == S_OK && ok > 0,
                          "lindex -1 still draws the picture (finding 79)");
                }
                {
                    // Finding 96: lprcBounds is in HIMETRIC units (0.01 mm),
                    // not device pixels. 800 x 600 HIMETRIC is about 30 x 22
                    // pixels at 96 dpi: the picture belongs in that corner and
                    // the rest of the 400 x 300 DIB stays white. Read as
                    // pixels, the rectangle was filled with the picture.
                    int inside = 0;
                    HRESULT bhr = E_FAIL;
                    int out = drawn_outside_bounds(vo2, 400, 300, 800, 600, &inside, &bhr);
                    check(bhr == S_OK && inside > 0 && out == 0,
                          "Draw fits the picture into the HIMETRIC rectangle lprcBounds names and leaves the rest of the DC white (finding 96)");
                }
                ReleaseDC(NULL, dc);
                vo2->Release();
            }
            cp2->Unadvise(ck2);
            cp2->Release();
        }
        if (cpc2) cpc2->Release();
        s2->Release();
    }

    // Grid snapping: off by default, a step in [0.05, 5] accepted, anything
    // else refused, and the value survives a save/load round trip.
    double snap = -1;
    check(SUCCEEDED(board->get_Snap(&snap)) && approx(snap, 0.0), "Snap reads 0 by default");
    check(SUCCEEDED(board->put_Snap(0.5)) && SUCCEEDED(board->get_Snap(&snap)) && approx(snap, 0.5),
          "Snap = 0.5 is accepted");
    check(FAILED(board->put_Snap(0.01)) && FAILED(board->put_Snap(6.0)) &&
          FAILED(board->put_Snap(sqrt(-1.0))) && FAILED(board->put_Snap(-1.0)) &&
          SUCCEEDED(board->get_Snap(&snap)) && approx(snap, 0.5),
          "Snap 0.01, 6, NaN and -1 are refused and leave 0.5");
    check(SUCCEEDED(board->put_Snap(0.0)) && SUCCEEDED(board->get_Snap(&snap)) && approx(snap, 0.0),
          "Snap = 0 turns snapping off");

    // The grid is drawn at any zoom (finding 78): when the view would need more
    // than 400 lines at the grid step the whole grid was skipped, so a 0.05
    // step at zoom 0.25 (the finest step in the widest view: 928 lines) showed
    // no grid at all, though snapping was on and the drags landed on it. The
    // grid is now drawn at every k-th line so it stays a grid instead of a
    // wash or nothing.
    {
        IViewObject *vo3 = NULL;
        if (SUCCEEDED(board->QueryInterface(IID_IViewObject, (void **)&vo3)) && vo3) {
            const int GW = 560, GH = 360;
            const COLORREF gridcol = RGB(229, 232, 238);
            board->put_Zoom(1.0);
            board->put_ViewCenterX(0.0);
            board->put_ViewCenterY(-0.7);
            board->put_Snap(0.5);
            int n0 = drawn_pixels(vo3, GW, GH, gridcol);
            check(n0 > 0, "the grid is drawn at the default view with a 0.5 step");
            board->put_Zoom(0.25);
            board->put_Snap(0.05);
            int n1 = drawn_pixels(vo3, GW, GH, gridcol);
            check(n1 > 0, "the grid is still drawn at zoom 0.25 with a 0.05 step (finding 78)");
            // and it is drawn as a grid: every 13th line (6 px apart), not a
            // wash over the whole picture
            check(n1 < GW * GH / 2, "the grid at 0.05 in the wide view is spaced, not a wash (finding 78)");
            board->put_Snap(0.0);
            int n2 = drawn_pixels(vo3, GW, GH, gridcol);
            check(n2 == 0, "with the grid off the picture holds no grid-colour pixel (finding 78)");
            vo3->Release();
            board->ResetView();
            board->put_Snap(0.0);
        }
    }

    // TranslateAccelerator: the container hands the control each key it is
    // about to process. The control's own keys are consumed, the rest left
    // to the host. With no window the zoom runs about the default client.
    {
        IOleInPlaceActiveObject *ipa = NULL;
        hr = board->QueryInterface(IID_IOleInPlaceActiveObject, (void **)&ipa);
        check(SUCCEEDED(hr) && ipa != NULL, "IOleInPlaceActiveObject is available");
        if (ipa) {
            MSG m;
            ZeroMemory(&m, sizeof m);
            m.message = WM_KEYDOWN;
            board->ResetView();
            m.wParam = VK_OEM_PLUS;
            HRESULT hplus = ipa->TranslateAccelerator(&m);
            double zacc = 0;
            check(hplus == S_OK && SUCCEEDED(board->get_Zoom(&zacc)) && approx(zacc, 1.2),
                  "TranslateAccelerator handles + (S_OK, zoom 1.2)");
            m.wParam = 'G';
            HRESULT hg = ipa->TranslateAccelerator(&m);
            double sg = 0;
            check(hg == S_OK && SUCCEEDED(board->get_Snap(&sg)) && approx(sg, 0.5),
                  "TranslateAccelerator handles G (S_OK, snap 0.5)");
            m.wParam = 'G';
            ipa->TranslateAccelerator(&m);
            m.wParam = VK_LEFT;          // no selection: the host gets it
            check(ipa->TranslateAccelerator(&m) == S_FALSE, "TranslateAccelerator leaves an arrow key with no selection to the host");
            m.wParam = 'X';
            check(ipa->TranslateAccelerator(&m) == S_FALSE, "TranslateAccelerator leaves an unknown key to the host");
            // F frames the construction: the view moves away from the default
            // and back to the fitted one without a script.
            double f0 = 0, f1 = 0, f2 = 0;
            board->Reset();
            board->put_Zoom(4.0);
            board->put_ViewCenterX(3.0);
            board->get_Zoom(&f0);
            m.wParam = 'F';
            HRESULT hf = ipa->TranslateAccelerator(&m);
            board->get_Zoom(&f1);
            check(hf == S_OK && approx(f0, 4.0) && approx(f1, 0.98890562335),
                  "TranslateAccelerator handles F (S_OK, the view framed)");
            board->ResetView();
            board->get_Zoom(&f2);
            check(approx(f2, 1.0), "ResetView takes the framed view back to the default");
            m.message = WM_KEYUP;
            m.wParam = '0';
            check(ipa->TranslateAccelerator(&m) == S_FALSE, "TranslateAccelerator ignores key-up messages");
            board->ResetView();
            // A Ctrl or Alt the control does not use hands the key back to the
            // host (finding 60): TranslateAccelerator runs before the host's
            // own message loop, so Ctrl+F, Ctrl+R, Ctrl+0 and Alt+F were taken
            // for this control's F/R/0 and the host never saw them.
            {
                m.message = WM_KEYDOWN;
                BYTE ks[256], oldks[256];
                GetKeyboardState(ks);
                memcpy(oldks, ks, sizeof ks);
                ks[VK_CONTROL] |= 0x80;
                ks[VK_LCONTROL] |= 0x80;
                ks[VK_SHIFT] = 0;
                ks[VK_LSHIFT] = 0;
                SetKeyboardState(ks);
                double z0 = 0, zc = 0, zr = 0, zf = 0;
                board->put_Zoom(3.0);
                board->put_ViewCenterX(2.0);
                board->get_Zoom(&z0);
                m.wParam = '0';
                HRESULT hc0 = ipa->TranslateAccelerator(&m);
                board->get_Zoom(&zc);
                m.wParam = 'R';
                HRESULT hcr = ipa->TranslateAccelerator(&m);
                board->get_ViewCenterX(&zr);
                m.wParam = 'F';
                HRESULT hcf = ipa->TranslateAccelerator(&m);
                board->get_Zoom(&zf);
                check(hc0 == S_FALSE && hcr == S_FALSE && hcf == S_FALSE &&
                      approx(zc, 3.0) && approx(zr, 2.0) && approx(zf, 3.0),
                      "Ctrl+0, Ctrl+R and Ctrl+F are left to the host and change nothing here");
                // Alt asks the same: the letters stay the host's.
                ks[VK_CONTROL] = 0;
                ks[VK_LCONTROL] = 0;
                ks[VK_MENU] |= 0x80;
                ks[VK_LMENU] |= 0x80;
                SetKeyboardState(ks);
                double sa = 0;
                m.wParam = 'G';
                HRESULT hcg = ipa->TranslateAccelerator(&m);
                board->get_Snap(&sa);
                check(hcg == S_FALSE && approx(sa, 0.0),
                      "Alt+G is left to the host (no grid toggle)");
                // Ctrl+Shift+Z is not this control's Undo either: without a
                // modifier it is, so Ctrl alone must not be enough.
                ks[VK_MENU] = 0;
                ks[VK_LMENU] = 0;
                ks[VK_CONTROL] |= 0x80;
                ks[VK_LCONTROL] |= 0x80;
                SetKeyboardState(ks);
                m.wParam = 'Z';
                board->put_B_X(2.5);
                HRESULT hcz = ipa->TranslateAccelerator(&m);
                double bz = 0;
                board->get_B_X(&bz);
                ks[VK_CONTROL] = 0;
                ks[VK_LCONTROL] = 0;
                SetKeyboardState(ks);
                check(hcz == S_OK && approx(bz, 1.2),
                      "Ctrl+Z still undoes (the one Ctrl key the control uses)");
                SetKeyboardState(oldks);
                board->Reset();
                board->ResetView();
            }
            ipa->Release();
        }
    }

    // IPersistStorage: the NULL-storage save is allowed and clears the dirty
    // flag (the container does that before closing).
    IPersistStorage *ps = NULL;
    hr = board->QueryInterface(IID_IPersistStorage, (void **)&ps);
    check(SUCCEEDED(hr) && ps != NULL, "IPersistStorage is available");
    if (ps) {
        board->put_B_X(1.5);
        check(ps->IsDirty() == S_OK, "IsDirty is S_OK after a change");
        check(SUCCEEDED(ps->Save(NULL, TRUE)) && ps->IsDirty() == S_FALSE,
              "Save(NULL) succeeds and clears the dirty flag");
        double same = 0;
        board->get_B_X(&same);
        board->put_B_X(same);
        board->put_Zoom(1.0);
        check(ps->IsDirty() == S_FALSE,
              "a write of the values already stored leaves the control clean");

        // Save and Load through a real storage: points and view come back.
        IStorage *stg = NULL;
        stg = scratch_storage();
        check(stg != NULL, "a scratch IStorage can be created");
        if (stg) {
            board->put_B_X(2.25);
            board->put_Zoom(2.0);
            board->put_ViewCenterX(1.25);
            board->put_ViewCenterY(-0.25);
            board->put_Snap(0.5);
            check(SUCCEEDED(ps->Save(stg, TRUE)), "Save writes the board into the storage");
            board->Reset();
            board->ResetView();
            board->put_Snap(0.0);
            double lb = 0, lz = 0, lx = 0, ly = 0, ls = -1;
            check(SUCCEEDED(ps->Load(stg)) &&
                  SUCCEEDED(board->get_B_X(&lb)) && approx(lb, 2.25) &&
                  SUCCEEDED(board->get_Zoom(&lz)) && approx(lz, 2.0) &&
                  SUCCEEDED(board->get_ViewCenterX(&lx)) && approx(lx, 1.25) &&
                  SUCCEEDED(board->get_ViewCenterY(&ly)) && approx(ly, -0.25),
                  "Load restores the points and the view");
            check(SUCCEEDED(board->get_Snap(&ls)) && approx(ls, 0.5), "Load restores the snap step");
            VARIANT_BOOL lc = VARIANT_TRUE;
            check(SUCCEEDED(board->get_CanUndo(&lc)) && lc == VARIANT_FALSE,
                  "Load starts with an empty undo history");
            board->put_Snap(0.0);
            stg->Release();
        }

        // A storage with only the points stream (a deck saved by an older
        // build): the points load and the view is the default one.
        IStorage *old = NULL;
        old = scratch_storage();
        if (old) {
            IStream *pack = NULL;
            double pts[8] = { -1.0, -0.5, 0.5, 1.0, 1.5, -1.0, 0.0, 2.0 };
            if (SUCCEEDED(old->CreateStream(L"GeoBoard", STGM_CREATE | STGM_WRITE | STGM_SHARE_EXCLUSIVE, 0, 0, &pack)) && pack) {
                pack->Write(pts, sizeof pts, NULL);
                pack->Commit(STGC_DEFAULT);
                pack->Release();
            }
            board->put_Zoom(4.0);
            double ld = 0, lz = 0;
            check(SUCCEEDED(ps->Load(old)) &&
                  SUCCEEDED(board->get_D_X(&ld)) && approx(ld, 0.0) &&
                  SUCCEEDED(board->get_Zoom(&lz)) && approx(lz, 1.0),
                  "a points-only storage loads and leaves the default view");
            old->Release();
        }

        // A storage with a 24-byte view stream (a deck saved before the snap
        // step existed): the view loads and snapping stays off.
        IStorage *prev = NULL;
        prev = scratch_storage();
        if (prev) {
            IStream *pack = NULL;
            double pts[8] = { -1.0, -0.5, 0.5, 1.0, 1.5, -1.0, 0.0, 2.0 };
            double view[3] = { 0.5, -0.2, 2.0 };
            if (SUCCEEDED(prev->CreateStream(L"GeoBoard", STGM_CREATE | STGM_WRITE | STGM_SHARE_EXCLUSIVE, 0, 0, &pack)) && pack) {
                pack->Write(pts, sizeof pts, NULL);
                pack->Commit(STGC_DEFAULT);
                pack->Release();
            }
            pack = NULL;
            if (SUCCEEDED(prev->CreateStream(L"GeoBoardView", STGM_CREATE | STGM_WRITE | STGM_SHARE_EXCLUSIVE, 0, 0, &pack)) && pack) {
                pack->Write(view, sizeof view, NULL);
                pack->Commit(STGC_DEFAULT);
                pack->Release();
            }
            board->put_Snap(0.5);
            double vz = 0, vx = 0, lsn = -1;
            check(SUCCEEDED(ps->Load(prev)) &&
                  SUCCEEDED(board->get_Zoom(&vz)) && approx(vz, 2.0) &&
                  SUCCEEDED(board->get_ViewCenterX(&vx)) && approx(vx, 0.5) &&
                  SUCCEEDED(board->get_Snap(&lsn)) && approx(lsn, 0.0),
                  "a 24-byte view stream loads the view with snapping off");
            prev->Release();
        }

        // A storage with no points stream, and one whose points are not
        // finite: Load puts the default construction in, never the points the
        // control happened to hold before.
        IStorage *empty = scratch_storage();
        if (empty) {
            board->put_A_X(4.0);
            double ea = 0;
            check(SUCCEEDED(ps->Load(empty)) &&
                  SUCCEEDED(board->get_A_X(&ea)) && approx(ea, -1.6),
                  "a storage with no points stream loads the default construction");
            empty->Release();
        }
        IStorage *bad = scratch_storage();
        if (bad) {
            IStream *pack = NULL;
            double pts[8] = { -1.0, -0.5, 0.5, 1.0, 1.5, -1.0, 0.0, 2.0 };
            pts[0] = sqrt(-1.0);   // NaN: not a point
            if (SUCCEEDED(bad->CreateStream(L"GeoBoard", STGM_CREATE | STGM_WRITE | STGM_SHARE_EXCLUSIVE, 0, 0, &pack)) && pack) {
                pack->Write(pts, sizeof pts, NULL);
                pack->Commit(STGC_DEFAULT);
                pack->Release();
            }
            board->put_A_X(4.0);
            double ba = 0;
            check(SUCCEEDED(ps->Load(bad)) &&
                  SUCCEEDED(board->get_A_X(&ba)) && approx(ba, -1.6),
                  "a points stream with NaN loads the default construction");
            bad->Release();
        }
        // Same for a finite coordinate too large to keep Radius finite: a
        // stream written by an older build (or by hand) cannot bring the
        // Infinity back in (finding 51).
        IStorage *huge = scratch_storage();
        if (huge) {
            IStream *pack = NULL;
            double pts[8] = { -1.0, -0.5, 0.5, 1.0, 1.5, -1.0, 0.0, 2.0 };
            pts[0] = 1e308;
            if (SUCCEEDED(huge->CreateStream(L"GeoBoard", STGM_CREATE | STGM_WRITE | STGM_SHARE_EXCLUSIVE, 0, 0, &pack)) && pack) {
                pack->Write(pts, sizeof pts, NULL);
                pack->Commit(STGC_DEFAULT);
                pack->Release();
            }
            board->put_A_X(4.0);
            double ha = 0, hr2 = 0;
            check(SUCCEEDED(ps->Load(huge)) &&
                  SUCCEEDED(board->get_A_X(&ha)) && approx(ha, -1.6) &&
                  SUCCEEDED(board->get_Radius(&hr2)) && hr2 == hr2 && hr2 > 0 && hr2 < 1e6,
                  "a points stream with a coordinate too large loads the default construction");
            huge->Release();
        }
        // A view stream whose centre is past the bound (finding 56): loading
        // it would leave a view no key can pan. The whole view stream is
        // ignored and the default view stays.
        IStorage *offview = scratch_storage();
        if (offview) {
            IStream *pack = NULL;
            double pts[8] = { -1.0, -0.5, 0.5, 1.0, 1.5, -1.0, 0.0, 2.0 };
            double view[4] = { 1e300, -0.2, 2.0, 0.0 };
            if (SUCCEEDED(offview->CreateStream(L"GeoBoard", STGM_CREATE | STGM_WRITE | STGM_SHARE_EXCLUSIVE, 0, 0, &pack)) && pack) {
                pack->Write(pts, sizeof pts, NULL);
                pack->Commit(STGC_DEFAULT);
                pack->Release();
            }
            pack = NULL;
            if (SUCCEEDED(offview->CreateStream(L"GeoBoardView", STGM_CREATE | STGM_WRITE | STGM_SHARE_EXCLUSIVE, 0, 0, &pack)) && pack) {
                pack->Write(view, sizeof view, NULL);
                pack->Commit(STGC_DEFAULT);
                pack->Release();
            }
            double ovx = 0, ovz = 0;
            check(SUCCEEDED(ps->Load(offview)) &&
                  SUCCEEDED(board->get_ViewCenterX(&ovx)) && approx(ovx, 0.0) &&
                  SUCCEEDED(board->get_Zoom(&ovz)) && approx(ovz, 1.0),
                  "a view stream with a centre past 1e6 loads the default view");
            offview->Release();
        }

        // InitNew puts a used object back in its initial state and marks it
        // dirty so the container saves it.
        IStorage *fresh = scratch_storage();
        if (fresh) {
            board->put_A_X(4.0);
            board->put_Zoom(2.0);
            board->put_Snap(0.5);
            double ia = 0, iz = 0, isn = -1;
            VARIANT_BOOL ic = VARIANT_TRUE;
            check(SUCCEEDED(ps->InitNew(fresh)) &&
                  SUCCEEDED(board->get_A_X(&ia)) && approx(ia, -1.6) &&
                  SUCCEEDED(board->get_Zoom(&iz)) && approx(iz, 1.0) &&
                  SUCCEEDED(board->get_Snap(&isn)) && approx(isn, 0.0) &&
                  SUCCEEDED(board->get_CanUndo(&ic)) && ic == VARIANT_FALSE &&
                  ps->IsDirty() == S_OK,
                  "InitNew resets the object to the default state and marks it dirty");
            fresh->Release();
        }
        ps->Release();
    }

    // The picture handed to the slide (EMF through IDataObject) follows the view.
    IDataObject *data = NULL;
    hr = board->QueryInterface(IID_IDataObject, (void **)&data);
    check(SUCCEEDED(hr) && data != NULL, "IDataObject is available");
    if (data) {
        FORMATETC fe = { (CLIPFORMAT)CF_ENHMETAFILE, NULL, DVASPECT_CONTENT, -1, TYMED_ENHMF };
        board->ResetView();
        UINT n1 = 0, n2 = 0;
        BYTE *b1 = emf_bits(data, &fe, &n1);
        board->put_Zoom(2.0);
        BYTE *b2 = emf_bits(data, &fe, &n2);
        check(b1 && b2 && n1 > 0 && n2 > 0, "the control renders an EMF at both zooms");
        check(b1 && b2 && (n1 != n2 || memcmp(b1, b2, n1) != 0),
              "the EMF differs between zoom 1 and zoom 2");
        if (b1) free(b1);
        if (b2) free(b2);
        board->ResetView();
        // The grid is part of the picture the slide holds: with snapping on
        // the EMF differs from the same view with snapping off.
        UINT n3 = 0, n4 = 0;
        board->put_Snap(0.0);
        BYTE *b3 = emf_bits(data, &fe, &n3);
        board->put_Snap(0.5);
        BYTE *b4 = emf_bits(data, &fe, &n4);
        check(b3 && b4 && n3 > 0 && n4 > 0 && (n3 != n4 || memcmp(b3, b4, n3) != 0),
              "the EMF differs with the grid on and off");
        board->put_Snap(0.0);
        if (b3) free(b3);
        if (b4) free(b4);
        // A point 1e6 units from the view (the bound of finding 51) must not
        // turn into a pixel coordinate that overflows an int: the picture is
        // still drawn, and Draw into a client DC still works (finding 53).
        board->put_A_X(1e6);
        board->put_Zoom(8.0);
        board->put_ViewCenterX(1.2);
        board->put_ViewCenterY(1.0);
        UINT n5 = 0;
        BYTE *b5 = emf_bits(data, &fe, &n5);
        check(b5 && n5 > 0, "the EMF is drawn with a point 1e6 units away");
        if (b5) free(b5);
        IViewObject2 *vo = NULL;
        bool drew = false;
        if (SUCCEEDED(board->QueryInterface(IID_IViewObject2, (void **)&vo)) && vo) {
            HDC screen = GetDC(NULL);
            HDC mem = CreateCompatibleDC(screen);
            HBITMAP bmp = CreateCompatibleBitmap(screen, 560, 360);
            HGDIOBJ oldb = SelectObject(mem, bmp);
            // Finding 96: the rectangle is HIMETRIC, so the 560 x 360 pixels
            // are asked for in HIMETRIC units; the picture fills that many
            // pixels of the DC again. The view is centred on B (1.2, 1.0),
            // which therefore sits at the middle of the 560x360 picture: its
            // point dot must be there instead of a blank canvas.
            RECTL br = himetric_bounds(mem, 560, 360);
            drew = vo->Draw(DVASPECT_CONTENT, -1, NULL, NULL, NULL, mem, &br, NULL, NULL, 0) == S_OK;
            COLORREF c = GetPixel(mem, 280, 180);
            drew = drew && c == RGB(37, 99, 235);
            SelectObject(mem, oldb);
            DeleteObject(bmp);
            // The rectangle that asks for the picture at the size the control
            // itself reports through GetExtent: drawing at that HIMETRIC size
            // has to fill the picture and stay inside it (finding 96). Read as
            // pixels, the extent's 14816 x 9525 would have been a bitmap of
            // that many pixels - nothing drawn at all.
            {
                SIZEL ext = { 0, 0 };
                HRESULT ehr = vo->GetExtent(DVASPECT_CONTENT, -1, NULL, &ext);
                int inside = 0;
                HRESULT dhr2 = E_FAIL;
                int out2 = ehr == S_OK && ext.cx > 0 && ext.cy > 0
                               ? drawn_outside_bounds(vo, 560, 360, ext.cx, ext.cy, &inside, &dhr2)
                               : -1;
                check(ehr == S_OK && dhr2 == S_OK && inside > 0 && out2 == 0,
                      "Draw at the HIMETRIC size GetExtent reports paints the picture at that size and no further (finding 96)");
            }
            DeleteDC(mem);
            ReleaseDC(NULL, screen);
            // IViewObject2::GetExtent: the content size for the aspect the
            // control draws, and refusal for any other, like Draw and GetData
            // (finding 70).
            SIZEL esz = { 0, 0 };
            HRESULT eh = vo->GetExtent(DVASPECT_CONTENT, -1, NULL, &esz);
            SIZEL esz2 = { 0, 0 };
            HRESULT eh2 = vo->GetExtent(DVASPECT_THUMBNAIL, -1, NULL, &esz2);
            HRESULT eh3 = vo->GetExtent(DVASPECT_CONTENT, -1, NULL, NULL);
            check(SUCCEEDED(eh) && esz.cx > 0 && esz.cy > 0,
                  "IViewObject2::GetExtent returns the content size for DVASPECT_CONTENT");
            check(eh2 == DV_E_DVASPECT && esz2.cx == 0 && esz2.cy == 0,
                  "IViewObject2::GetExtent refuses an aspect it does not draw");
            check(eh3 == E_POINTER, "IViewObject2::GetExtent refuses a null size");
            vo->Release();
        }
        check(drew, "Draw into a client DC still paints with a point far outside the view");
        board->Reset();
        board->ResetView();
        data->Release();
    }

    // QueryGetData / EnumFormatEtc / GetCanonicalFormatEtc: what the control
    // says it can hand out, and the canonical form of a request.
    IDataObject *d2 = NULL;
    hr = board->QueryInterface(IID_IDataObject, (void **)&d2);
    if (SUCCEEDED(hr) && d2) {
        FORMATETC emf = { (CLIPFORMAT)CF_ENHMETAFILE, NULL, DVASPECT_CONTENT, -1, TYMED_ENHMF };
        FORMATETC wmf = { (CLIPFORMAT)CF_METAFILEPICT, NULL, DVASPECT_CONTENT, -1, TYMED_MFPICT };
        FORMATETC bmp = { (CLIPFORMAT)CF_BITMAP, NULL, DVASPECT_CONTENT, -1, TYMED_GDI };
        check(SUCCEEDED(d2->QueryGetData(&emf)) && SUCCEEDED(d2->QueryGetData(&wmf)) &&
              d2->QueryGetData(&bmp) == DV_E_FORMATETC,
              "QueryGetData accepts the two metafile formats and refuses CF_BITMAP");
        IEnumFORMATETC *fe = NULL;
        check(SUCCEEDED(d2->EnumFormatEtc(DATADIR_GET, &fe)) && fe != NULL, "EnumFormatEtc(DATADIR_GET) is available");
        if (fe) {
            FORMATETC got[2];
            ULONG fetched = 0;
            // The enumerator contract details (finding 72): a Next of zero
            // items fetches nothing and answers S_FALSE (it is not a full
            // fetch), and a multi-item fetch without room to report how many
            // arrived is E_INVALIDARG. Neither may advance the enumerator.
            {
                FORMATETC zero;
                ULONG zf = 99;
                HRESULT hz = fe->Next(0, &zero, &zf);
                HRESULT h2n = fe->Next(2, got, NULL);
                check(hz == S_FALSE && zf == 0,
                      "EnumFormatEtc::Next(0) fetches nothing and answers S_FALSE");
                check(h2n == E_INVALIDARG,
                      "EnumFormatEtc::Next(2) without a fetched count is refused with E_INVALIDARG");
            }
            HRESULT h1 = fe->Next(2, got, &fetched);
            check(h1 == S_OK && fetched == 2 &&
                  got[0].cfFormat == CF_ENHMETAFILE && got[0].tymed == TYMED_ENHMF &&
                  got[0].dwAspect == DVASPECT_CONTENT && got[0].lindex == -1 && got[0].ptd == NULL &&
                  got[1].cfFormat == CF_METAFILEPICT && got[1].tymed == TYMED_MFPICT,
                  "EnumFormatEtc lists the EMF then the metafile picture, content aspect, lindex -1");
            FORMATETC extra;
            check(fe->Next(1, &extra, &fetched) == S_FALSE && fetched == 0,
                  "EnumFormatEtc is exhausted after two formats");
            fe->Reset();
            check(fe->Next(1, &extra, &fetched) == S_OK && fetched == 1 && extra.cfFormat == CF_ENHMETAFILE,
                  "EnumFormatEtc::Reset starts over");
            IEnumFORMATETC *fc = NULL;
            FORMATETC cget;
            ULONG cfetched = 0;
            HRESULT ch = E_FAIL;
            if (SUCCEEDED(fe->Clone(&fc)) && fc) ch = fc->Next(1, &cget, &cfetched);
            check(ch == S_OK && cfetched == 1 && cget.cfFormat == CF_METAFILEPICT,
                  "EnumFormatEtc::Clone starts at the same place");
            if (fc) fc->Release();
            fe->Release();
            IEnumFORMATETC *none = NULL;
            check(d2->EnumFormatEtc(DATADIR_SET, &none) == E_NOTIMPL && none == NULL,
                  "EnumFormatEtc(DATADIR_SET) is refused");
            // Finding 86: the documented results of IDataObject::EnumFormatEtc
            // separate E_INVALIDARG (a direction that is not a direction at
            // all) from E_NOTIMPL (a valid direction the object does not
            // support, DATADIR_SET here). Answering E_NOTIMPL for 7 or 3 told
            // the caller the direction was understood and not offered, when it
            // was never a direction.
            IEnumFORMATETC *badDir = NULL;
            check(d2->EnumFormatEtc(3, &badDir) == E_INVALIDARG && badDir == NULL,
                  "EnumFormatEtc refuses a direction that is neither GET nor SET with E_INVALIDARG (finding 86)");
            badDir = NULL;
            check(d2->EnumFormatEtc(7, &badDir) == E_INVALIDARG && badDir == NULL,
                  "EnumFormatEtc refuses an undefined direction value with E_INVALIDARG (finding 86)");
        }
        FORMATETC canon;
        FORMATETC withptd = emf;
        withptd.ptd = (DVTARGETDEVICE *)1;   // any non-NULL: not a real device
        check(SUCCEEDED(d2->GetCanonicalFormatEtc(&emf, &canon)) && canon.ptd == NULL &&
              canon.cfFormat == CF_ENHMETAFILE && canon.tymed == TYMED_ENHMF,
              "GetCanonicalFormatEtc returns the same format with ptd cleared");
        check(d2->GetCanonicalFormatEtc(&withptd, &canon) == DATA_S_SAMEFORMATETC && canon.ptd == NULL,
              "GetCanonicalFormatEtc reports DATA_S_SAMEFORMATETC when a device was given");
        // Finding 85: the documented simple implementation of
        // GetCanonicalFormatEtc is "copy the input, store NULL in ptd, return
        // DATA_S_SAMEFORMATETC" - the answer is that the canonical format is
        // the same, whether or not the caller passed a device. The control
        // answered S_OK (i.e. "the output differs from the input") exactly
        // when ptd was already NULL, and never checked lindex (only -1 is
        // valid, for which the documented answer is DV_E_LINDEX).
        check(d2->GetCanonicalFormatEtc(&emf, &canon) == DATA_S_SAMEFORMATETC && canon.ptd == NULL &&
              canon.cfFormat == CF_ENHMETAFILE,
              "GetCanonicalFormatEtc reports DATA_S_SAMEFORMATETC when no device was given (finding 85)");
        FORMATETC indexedCanon = emf;
        indexedCanon.lindex = 0;
        check(d2->GetCanonicalFormatEtc(&indexedCanon, &canon) == DV_E_LINDEX,
              "GetCanonicalFormatEtc refuses an lindex other than -1 with DV_E_LINDEX (finding 85)");
        // The OLE contract details: only lindex -1 is the picture, another
        // index is refused by QueryGetData and GetData alike; a data-advise
        // request gets OLE_E_ADVISENOTSUPPORTED, not a generic E_NOTIMPL;
        // the other aspects are refused by QueryGetData.
        FORMATETC indexed = emf;
        indexed.lindex = 0;
        STGMEDIUM sm;
        ZeroMemory(&sm, sizeof sm);
        check(d2->QueryGetData(&indexed) == DV_E_FORMATETC &&
              d2->GetData(&indexed, &sm) == DV_E_FORMATETC && sm.tymed == 0,
              "QueryGetData and GetData refuse a format with lindex other than -1");
        DWORD cookie = 0;
        check(d2->DAdvise(&emf, 0, NULL, &cookie) == OLE_E_ADVISENOTSUPPORTED &&
              d2->DUnadvise(1) == OLE_E_ADVISENOTSUPPORTED &&
              d2->EnumDAdvise(NULL) == OLE_E_ADVISENOTSUPPORTED,
              "the data-advise family answers OLE_E_ADVISENOTSUPPORTED");
        FORMATETC printed = emf;
        printed.dwAspect = DVASPECT_DOCPRINT;
        check(d2->QueryGetData(&printed) == DV_E_DVASPECT,
              "QueryGetData refuses an aspect other than content");
        // The second format, CF_METAFILEPICT: a classic container asks for it
        // and draws the HMETAFILE inside. GetData has to hand out a picture
        // that really draws the board; nothing exercised this path before
        // (finding 69).
        {
            STGMEDIUM mp;
            ZeroMemory(&mp, sizeof mp);
            HRESULT hm = d2->GetData(&wmf, &mp);
            bool ok = false, drew = false;
            long extx = 0, exty = 0, mode = 0;
            if (SUCCEEDED(hm) && mp.tymed == TYMED_MFPICT && mp.hGlobal) {
                METAFILEPICT *mfp = (METAFILEPICT *)GlobalLock(mp.hGlobal);
                if (mfp) {
                    mode = mfp->mm;
                    extx = mfp->xExt;
                    exty = mfp->yExt;
                    ok = mfp->hMF != NULL && mfp->mm == MM_ANISOTROPIC && mfp->xExt > 0 && mfp->yExt > 0;
                    if (mfp->hMF) {
                        // Draw it the way a container does: the suggested size
                        // (HIMETRIC) mapped onto a 200x200 pixel square.
                        HDC screen = GetDC(NULL);
                        HDC dc = CreateCompatibleDC(screen);
                        HBITMAP bmp = CreateCompatibleBitmap(screen, 200, 200);
                        HGDIOBJ old = SelectObject(dc, bmp);
                        HBRUSH white = CreateSolidBrush(RGB(255, 255, 255));
                        RECT all = { 0, 0, 200, 200 };
                        FillRect(dc, &all, white);
                        DeleteObject(white);
                        SetMapMode(dc, MM_ANISOTROPIC);
                        SetWindowExtEx(dc, mfp->xExt, mfp->yExt, NULL);
                        SetViewportExtEx(dc, 200, 200, NULL);
                        PlayMetaFile(dc, mfp->hMF);
                        GdiFlush();
                        for (int py = 0; py < 200 && !drew; py += 4)
                            for (int px = 0; px < 200 && !drew; px += 4)
                                if (GetPixel(dc, px, py) != RGB(255, 255, 255)) drew = true;
                        SelectObject(dc, old);
                        DeleteObject(bmp);
                        DeleteDC(dc);
                        ReleaseDC(NULL, screen);
                    }
                    GlobalUnlock(mp.hGlobal);
                }
                ReleaseStgMedium(&mp);
            }
            char msg[220];
            sprintf(msg, "GetData(CF_METAFILEPICT) returns a METAFILEPICT (mm=%ld xExt=%ld yExt=%ld) that draws the board",
                    mode, extx, exty);
            check(SUCCEEDED(hm) && ok && drew, msg);
        }
        d2->Release();
    }

    // SetExtent / GetExtent: HIMETRIC, and only the content aspect has a size.
    IOleObject *ole = NULL;
    hr = board->QueryInterface(IID_IOleObject, (void **)&ole);
    if (SUCCEEDED(hr) && ole) {
        SIZEL sz = { 0, 0 };
        hr = ole->GetExtent(DVASPECT_CONTENT, &sz);
        check(SUCCEEDED(hr) && sz.cx > 0 && sz.cy > 0, "GetExtent returns a content size");
        SIZEL want = { 1693, 1270 };
        hr = ole->SetExtent(DVASPECT_CONTENT, &want);
        SIZEL back = { 0, 0 };
        check(SUCCEEDED(hr) && SUCCEEDED(ole->GetExtent(DVASPECT_CONTENT, &back)) &&
              back.cx == 1693 && back.cy == 1270,
              "SetExtent then GetExtent round-trips the size");
        SIZEL before = back;
        SIZEL untouched = { 0, 0 };
        check(ole->SetExtent(DVASPECT_DOCPRINT, &want) == DV_E_DVASPECT &&
              ole->GetExtent(DVASPECT_DOCPRINT, &untouched) == DV_E_DVASPECT &&
              untouched.cx == 0,
              "SetExtent and GetExtent refuse an aspect other than content");
        SIZEL zero = { 0, 0 };
        check(ole->SetExtent(DVASPECT_CONTENT, &zero) == E_INVALIDARG &&
              SUCCEEDED(ole->GetExtent(DVASPECT_CONTENT, &back)) &&
              back.cx == before.cx && back.cy == before.cy,
              "SetExtent refuses a zero size and keeps the old one");
        // A huge extent must not overflow the pixel arithmetic (finding 53):
        // LONG_MAX * 96 wrapped to a negative width, which pixel_size clamped
        // to a 16-pixel square. The picture is capped at 8192 px a side.
        {
            SIZEL huge = { LONG_MAX, LONG_MAX };
            IDataObject *d = NULL;
            bool accepted = SUCCEEDED(ole->SetExtent(DVASPECT_CONTENT, &huge));
            bool framed = false;
            if (accepted && SUCCEEDED(board->QueryInterface(IID_IDataObject, (void **)&d)) && d) {
                FORMATETC fe = { (CLIPFORMAT)CF_ENHMETAFILE, NULL, DVASPECT_CONTENT, -1, TYMED_ENHMF };
                STGMEDIUM m;
                memset(&m, 0, sizeof m);
                if (SUCCEEDED(d->GetData(&fe, &m)) && m.tymed == TYMED_ENHMF && m.hEnhMetaFile) {
                    ENHMETAHEADER eh;
                    memset(&eh, 0, sizeof eh);
                    if (GetEnhMetaFileHeader(m.hEnhMetaFile, sizeof eh, &eh) > 0) {
                        long fw = eh.rclFrame.right - eh.rclFrame.left;
                        long fh2 = eh.rclFrame.bottom - eh.rclFrame.top;
                        // 8192 px at 96 dpi in 0.01 mm units, plus rounding.
                        framed = fw > 0 && fw <= 8192L * 2540 / 96 + 1 &&
                                 fh2 > 0 && fh2 <= 8192L * 2540 / 96 + 1;
                    }
                    ReleaseStgMedium(&m);
                }
                d->Release();
            }
            check(accepted && framed,
                  "a LONG_MAX extent draws a capped picture, not a 16-pixel square");
            ole->SetExtent(DVASPECT_CONTENT, &want);   // back for the checks below
        }
        ole->Release();
    }

    // DoVerb: a verb the control cannot do answers OLE_E_NOTSUPPORTED, and
    // SetClientSite(NULL) is accepted with no site attached.
    IOleObject *olv = NULL;
    hr = board->QueryInterface(IID_IOleObject, (void **)&olv);
    if (SUCCEEDED(hr) && olv) {
        check(olv->DoVerb(OLEIVERB_OPEN, NULL, NULL, 0, NULL, NULL) == E_NOTIMPL,
              "DoVerb(OLEIVERB_OPEN) answers E_NOTIMPL");
        check(SUCCEEDED(olv->SetClientSite(NULL)) && olv->GetClientSite(NULL) == E_POINTER,
              "SetClientSite(NULL) succeeds and GetClientSite refuses a null out parameter");
        // Finding 81: GetUserType ignored dwFormOfType and answered the same
        // string for all three forms, so a container asking for the short name
        // or the application name was told the class name.
        {
            LPOLESTR full = NULL, shrt = NULL, app = NULL, odd = NULL;
            HRESULT hf = olv->GetUserType(USERCLASSTYPE_FULL, &full);
            HRESULT hs = olv->GetUserType(USERCLASSTYPE_SHORT, &shrt);
            HRESULT ha = olv->GetUserType(USERCLASSTYPE_APPNAME, &app);
            check(SUCCEEDED(hf) && full && wcscmp(full, L"GeoBoard Control") == 0,
                  "GetUserType(FULL) answers the full class name (finding 81)");
            check(SUCCEEDED(hs) && shrt && wcscmp(shrt, L"GeoBoard") == 0 &&
                  wcslen(shrt) <= 15,
                  "GetUserType(SHORT) answers the short name, at most 15 characters (finding 81)");
            check(SUCCEEDED(ha) && app && wcscmp(app, L"GeoBoard") == 0,
                  "GetUserType(APPNAME) answers the application name (finding 81)");
            check(full && shrt && wcscmp(full, shrt) != 0,
                  "the full and short names differ (finding 81)");
            HRESULT ho = olv->GetUserType(99, &odd);
            check(SUCCEEDED(ho) && odd && full && wcscmp(odd, full) == 0,
                  "an unknown form falls back to the full name (finding 81)");
            check(olv->GetUserType(USERCLASSTYPE_FULL, NULL) == E_POINTER,
                  "GetUserType refuses a null out pointer");
            if (full) CoTaskMemFree(full);
            if (shrt) CoTaskMemFree(shrt);
            if (app) CoTaskMemFree(app);
            if (odd) CoTaskMemFree(odd);
        }
        olv->Release();
    }

    // In-place activation, driven through a fake client site. This is the part
    // of the OLE contract PowerPoint was otherwise the only witness of: what
    // the site is told, in what order, and that a change of site leaves the
    // in-place state first (finding 54; 43, 44 and 48 against the same path).
    {
        HWND host = CreateWindowExA(0, "STATIC", "GeoBoardTestHost", WS_POPUP, 0, 0, 640, 480,
                                    NULL, NULL, NULL, NULL);
        IOleObject *act = NULL;
        IOleInPlaceObject *ipo = NULL;
        hr = board->QueryInterface(IID_IOleObject, (void **)&act);
        board->QueryInterface(IID_IOleInPlaceObject, (void **)&ipo);
        if (host && SUCCEEDED(hr) && act && ipo) {
            FakeSite *site = new FakeSite(host);
            HWND wnd = NULL;
            char cls[64] = { 0 };
            HRESULT h = act->DoVerb(OLEIVERB_INPLACEACTIVATE, NULL, site, 0, NULL, NULL);
            if (ipo->GetWindow(&wnd) == S_OK && wnd) GetClassNameA(wnd, cls, sizeof cls);
            check(SUCCEEDED(h) && site->live == 1 && site->uiActive == 1,
                  "DoVerb(INPLACEACTIVATE) tells the site OnInPlaceActivate then OnUIActivate");
            check(wnd != NULL && IsWindow(wnd) && GetParent(wnd) == host &&
                  strcmp(cls, "GeoBoardControlWindow") == 0,
                  "in-place activation creates the control window under the site's window");
            IOleClientSite *got = NULL;
            check(SUCCEEDED(act->GetClientSite(&got)) &&
                  got == static_cast<IOleClientSite *>(site),
                  "GetClientSite returns the site the control was activated with");
            if (got) got->Release();
            RECT nr = { 10, 20, 310, 220 };
            RECT cr = { 0, 0, 0, 0 };
            POINT org = { 0, 0 };
            HRESULT sr = ipo->SetObjectRects(&nr, &nr);
            if (wnd) {
                GetClientRect(wnd, &cr);
                MapWindowPoints(wnd, host, &org, 1);
            }
            check(SUCCEEDED(sr) && cr.right - cr.left == 300 && cr.bottom - cr.top == 200 &&
                  org.x == 10 && org.y == 20,
                  "SetObjectRects moves and sizes the control window inside the site's window");
            // A container may clip the object: the window keeps the position
            // rect and its region is the intersection with the clip rect
            // (finding 71). The region is in window coordinates.
            HRGN rgn = CreateRectRgn(0, 0, 0, 0);
            RECT cliprc = { 60, 60, 160, 140 };
            HRESULT sc = ipo->SetObjectRects(&nr, &cliprc);
            int rtype = (wnd && rgn) ? GetWindowRgn(wnd, rgn) : ERROR;
            RECT rbox = { -1, -1, -1, -1 };
            if (rtype == SIMPLEREGION) GetRgnBox(rgn, &rbox);
            check(SUCCEEDED(sc) && rtype == SIMPLEREGION && rbox.left == 50 && rbox.top == 40 &&
                  rbox.right == 150 && rbox.bottom == 120,
                  "SetObjectRects clips the control window to the intersection with the clip rect");
            // A clip rect that does not meet the position rect at all: nothing
            // of the object is visible, so the window's region is empty
            // (finding 91). Before, the empty intersection took the "no clip"
            // branch and the whole window stayed on screen, drawn over the
            // part of the host the container had clipped it to.
            RECT offrc = { 400, 400, 500, 500 };
            sc = ipo->SetObjectRects(&nr, &offrc);
            rtype = (wnd && rgn) ? GetWindowRgn(wnd, rgn) : RGN_ERROR;
            check(SUCCEEDED(sc) && rtype == NULLREGION,
                  "SetObjectRects gives the window an empty region when the clip does not meet the position rect (finding 91)");
            sc = ipo->SetObjectRects(&nr, &nr);
            rtype = (wnd && rgn) ? GetWindowRgn(wnd, rgn) : RGN_ERROR;
            check(SUCCEEDED(sc) && rtype == ERROR,
                  "SetObjectRects drops the clip region when the clip covers the position rect");
            if (rgn) DeleteObject(rgn);
            check(ipo->SetObjectRects(NULL, NULL) == E_POINTER,
                  "SetObjectRects refuses a null position");
            h = act->SetClientSite(site);
            check(SUCCEEDED(h) && site->live == 1 && site->uiActive == 1 && IsWindow(wnd),
                  "SetClientSite with the same site leaves the object in place active");
            FakeSite *site2 = new FakeSite(host);
            h = act->SetClientSite(site2);
            HWND after = NULL;
            HRESULT gw = ipo->GetWindow(&after);
            check(SUCCEEDED(h) && site->live == 0 && site->uiActive == 0 && site->uiUndoArg == 0 &&
                  gw == E_FAIL && !IsWindow(wnd) && site2->live == 0,
                  "SetClientSite with another site leaves the in-place state first (finding 54)");
            h = act->DoVerb(OLEIVERB_UIACTIVATE, NULL, site2, 0, NULL, NULL);
            HWND wnd2 = NULL;
            ipo->GetWindow(&wnd2);
            check(SUCCEEDED(h) && site2->live == 1 && site2->uiActive == 1 &&
                  wnd2 != NULL && IsWindow(wnd2) && GetParent(wnd2) == host,
                  "the object activates again with the new site");
            // A container may UI-deactivate without deactivating the object and
            // then ask for UIACTIVATE again: the object has to become UI-active
            // again (finding 58). Before, ActivateInPlace found its window and
            // answered S_OK while m_uiActive stayed false.
            HRESULT hd = ipo->UIDeactivate();
            int uiAfterDeactivate = site2->uiActive;
            HRESULT hu = act->DoVerb(OLEIVERB_UIACTIVATE, NULL, NULL, 0, NULL, NULL);
            check(SUCCEEDED(hd) && uiAfterDeactivate == 0 && SUCCEEDED(hu) &&
                  site2->uiActive == 1 && site2->live == 1 && IsWindow(wnd2),
                  "DoVerb(UIACTIVATE) makes an in-place active object UI-active again (finding 58)");
            // A gesture that is in progress ends when Undo replaces the state
            // it was changing (finding 62): the drag's snapshot is popped, so
            // the next mouse move must not go on dragging the point.
            {
                board->Reset();
                board->ResetView();
                board->put_Snap(0.0);
                while (board->Undo() == S_OK) {}
                RECT r2 = { 10, 20, 310, 220 };
                ipo->SetObjectRects(&r2, &r2);
                // The client pixel of A for a 300x200 client at the default
                // view (the same arithmetic as make_view in geo_ctl.cpp).
                double cw = 300, ch = 200, s;
                double sx = cw / 11.6, sy = ch / 8.6;
                s = (sx < sy ? sx : sy) * 0.92;
                double x0 = -5.8, x1 = 5.8, y0 = -5.0, y1 = 3.6;
                int ax = (int)((-1.6 - x0) * s + (cw - (x1 - x0) * s) / 2 + 0.5);
                int ay = (int)((y1 - (-0.9)) * s + (ch - (y1 - y0) * s) / 2 + 0.5);
                SendMessageA(wnd2, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(ax, ay));
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(ax + 40, ay - 20));
                double dragA = 0;
                board->get_A_X(&dragA);
                HRESULT hu2 = board->Undo();
                double undoA = 0;
                board->get_A_X(&undoA);
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(ax + 80, ay - 40));
                double afterA = 0;
                board->get_A_X(&afterA);
                SendMessageA(wnd2, WM_LBUTTONUP, 0, MAKELPARAM(ax + 80, ay - 40));
                check(SUCCEEDED(hu2) && !approx(dragA, -1.6) && approx(undoA, -1.6) &&
                      approx(afterA, -1.6),
                      "Undo during a drag takes it back and ends it: the next mouse move moves nothing");
            }
            // The same for a key or the wheel while the mouse button is still
            // down (finding 64): '+' zooms the view, which replaces the state
            // the drag was changing, so the drag ends there and the next mouse
            // move must not go on moving the point on a stale snapshot.
            {
                board->Reset();
                board->ResetView();
                board->put_Snap(0.0);
                while (board->Undo() == S_OK) {}
                RECT r4 = { 10, 20, 310, 220 };
                ipo->SetObjectRects(&r4, &r4);
                double cw = 300, ch = 200, s;
                double sx = cw / 11.6, sy = ch / 8.6;
                s = (sx < sy ? sx : sy) * 0.92;
                double x0 = -5.8, x1 = 5.8, y0 = -5.0, y1 = 3.6;
                int ax = (int)((-1.6 - x0) * s + (cw - (x1 - x0) * s) / 2 + 0.5);
                int ay = (int)((y1 - (-0.9)) * s + (ch - (y1 - y0) * s) / 2 + 0.5);
                SendMessageA(wnd2, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(ax, ay));
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(ax + 40, ay - 20));
                double dragA = 0;
                board->get_A_X(&dragA);
                SendMessageA(wnd2, WM_KEYDOWN, VK_OEM_PLUS, 0);
                double afterKey = 0, zoomKey = 0;
                board->get_A_X(&afterKey);
                board->get_Zoom(&zoomKey);
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(ax + 90, ay - 60));
                double afterMore = 0;
                board->get_A_X(&afterMore);
                SendMessageA(wnd2, WM_LBUTTONUP, 0, MAKELPARAM(ax + 90, ay - 60));
                check(!approx(dragA, -1.6) && approx(afterKey, dragA) &&
                      approx(afterMore, dragA) && zoomKey > 1.0,
                      "a key pressed during a drag ends the drag: the next mouse move moves nothing (finding 64)");
                // The drag and the zoom are two steps, not one: the first Undo
                // takes the zoom back and leaves A where the drag left it, the
                // second takes the drag back.
                board->Undo();
                double afterU1 = 0, zoomU1 = 0;
                board->get_A_X(&afterU1);
                board->get_Zoom(&zoomU1);
                board->Undo();
                double afterU2 = 0;
                board->get_A_X(&afterU2);
                check(approx(afterU1, dragA) && approx(zoomU1, 1.0) && approx(afterU2, -1.6),
                      "a key that ends a drag is one undo step of its own (finding 64)");
            }
            // The same for a view change made through automation or the
            // property page while the button is down (finding 67): put_Zoom
            // replaces the view the drag is running against, so the drag ends
            // there; the next mouse move must not go on moving the point.
            {
                board->Reset();
                board->ResetView();
                board->put_Snap(0.0);
                while (board->Undo() == S_OK) {}
                RECT r5 = { 10, 20, 310, 220 };
                ipo->SetObjectRects(&r5, &r5);
                double cw = 300, ch = 200, s;
                double sx = cw / 11.6, sy = ch / 8.6;
                s = (sx < sy ? sx : sy) * 0.92;
                double x0 = -5.8, x1 = 5.8, y0 = -5.0, y1 = 3.6;
                int ax = (int)((-1.6 - x0) * s + (cw - (x1 - x0) * s) / 2 + 0.5);
                int ay = (int)((y1 - (-0.9)) * s + (ch - (y1 - y0) * s) / 2 + 0.5);
                SendMessageA(wnd2, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(ax, ay));
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(ax + 40, ay - 20));
                double dragA = 0;
                board->get_A_X(&dragA);
                HRESULT hz = board->put_Zoom(2.0);
                double afterPut = 0, zoomPut = 0;
                board->get_A_X(&afterPut);
                board->get_Zoom(&zoomPut);
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(ax + 90, ay - 60));
                double afterMore = 0;
                board->get_A_X(&afterMore);
                SendMessageA(wnd2, WM_LBUTTONUP, 0, MAKELPARAM(ax + 90, ay - 60));
                check(SUCCEEDED(hz) && approx(zoomPut, 2.0) && approx(afterPut, dragA) &&
                      approx(afterMore, dragA),
                      "a view change through automation during a drag ends the drag (finding 67)");
                board->Undo();
                double afterU1 = 0, zoomU1 = 0;
                board->get_A_X(&afterU1);
                board->get_Zoom(&zoomU1);
                board->Undo();
                double afterU2 = 0;
                board->get_A_X(&afterU2);
                check(approx(afterU1, dragA) && approx(zoomU1, 1.0) && approx(afterU2, -1.6),
                      "the automation zoom and the drag are two undo steps (finding 67)");
            }
            // A pan or a zoom moves the view centre the way a property put does,
            // and to the same bound (finding 75): a centre past 1e6 is saved in
            // the deck and then refused by Load, so the deck reopened at the
            // default view.
            {
                board->Reset();
                board->ResetView();
                board->put_Snap(0.0);
                double px = 0, pz = 0;
                bool okm = SUCCEEDED(board->put_Zoom(1.0)) &&
                           SUCCEEDED(board->put_ViewCenterX(1e6)) &&
                           SUCCEEDED(board->get_Zoom(&pz)) && approx(pz, 1.0);
                VARIANT_BOOL cuBefore = VARIANT_FALSE, cuAfter = VARIANT_TRUE;
                board->get_CanUndo(&cuBefore);
                RECT r6 = { 10, 20, 310, 220 };
                ipo->SetObjectRects(&r6, &r6);
                // a middle drag to the left would carry the centre past the bound
                SendMessageA(wnd2, WM_MBUTTONDOWN, MK_MBUTTON, MAKELPARAM(150, 100));
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_MBUTTON, MAKELPARAM(50, 100));
                SendMessageA(wnd2, WM_MBUTTONUP, 0, MAKELPARAM(50, 100));
                board->get_ViewCenterX(&px);
                board->get_Zoom(&pz);
                board->get_CanUndo(&cuAfter);
                check(okm && approx(px, 1e6) && approx(pz, 1.0) && cuAfter == cuBefore,
                      "a middle-button pan out of a view centred at the bound stops at the bound");
                // the wheel about the right edge: zoom 1.2 about a cursor more
                // than half a view to the right would carry the centre past it
                POINT wpt = { 299, 100 };
                ClientToScreen(wnd2, &wpt);
                SendMessageA(wnd2, WM_MOUSEWHEEL, MAKEWPARAM(0, WHEEL_DELTA),
                             MAKELPARAM(wpt.x, wpt.y));
                board->get_ViewCenterX(&px);
                board->get_Zoom(&pz);
                check(approx(px, 1e6) && approx(pz, 1.2),
                      "a wheel zoom about the edge of a view centred at the bound keeps the centre at the bound");
            }
            // A drag or an arrow-key nudge moves a free point the way a
            // property put does, and to the same bound (finding 76): a
            // coordinate past 1e6 is saved in the deck and then refused by
            // Load, which drops the whole construction back to the default one.
            {
                board->Reset();
                board->ResetView();
                board->put_Snap(0.0);
                while (board->Undo() == S_OK) {}
                RECT r7 = { 10, 20, 310, 220 };
                ipo->SetObjectRects(&r7, &r7);
                double zoom0 = 0.25, cw = 300, ch = 200;
                double halfw = 11.6 / (2 * zoom0), halfh = 8.6 / (2 * zoom0);
                double s = ((cw * zoom0 / 11.6 < ch * zoom0 / 8.6)
                                ? cw * zoom0 / 11.6 : ch * zoom0 / 8.6) * 0.92;
                double x0 = 1e6 - halfw, y1 = -0.9 + halfh;
                double offx = (cw - 2 * halfw * s) / 2, offy = (ch - 2 * halfh * s) / 2;
                bool okb = SUCCEEDED(board->put_Zoom(zoom0)) &&
                           SUCCEEDED(board->put_ViewCenterX(1e6)) &&
                           SUCCEEDED(board->put_ViewCenterY(-0.9)) &&
                           SUCCEEDED(board->put_A_X(999999.5)) &&
                           SUCCEEDED(board->put_A_Y(-0.9));
                int axp = (int)((999999.5 - x0) * s + offx + 0.5);
                int ayp = (int)((y1 - (-0.9)) * s + offy + 0.5);
                SendMessageA(wnd2, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(axp, ayp));
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(299, ayp));
                SendMessageA(wnd2, WM_LBUTTONUP, 0, MAKELPARAM(299, ayp));
                double dax = 0, day = 0;
                board->get_A_X(&dax);
                board->get_A_Y(&day);
                check(okb && approx(dax, 1e6) && approx(day, -0.9),
                      "a drag past the coordinate bound stops at it (finding 76)");
                IPersistStorage *psx = NULL;
                IStorage *stgx = scratch_storage();
                bool okx = stgx && SUCCEEDED(board->QueryInterface(IID_IPersistStorage, (void **)&psx)) && psx;
                if (okx) {
                    okx = SUCCEEDED(psx->Save(stgx, TRUE));
                    board->Reset();
                    double midx = 0;
                    board->get_A_X(&midx);
                    HRESULT hlx = okx ? psx->Load(stgx) : E_FAIL;
                    double lax = 0, lay = 0;
                    okx = SUCCEEDED(hlx) && approx(midx, -1.6) &&
                          SUCCEEDED(board->get_A_X(&lax)) && approx(lax, 1e6) &&
                          SUCCEEDED(board->get_A_Y(&lay)) && approx(lay, -0.9);
                }
                check(okx, "a point dragged to the bound saves and loads back (finding 76)");
                if (psx) psx->Release();
                if (stgx) stgx->Release();
                // and an arrow key at the bound does not nudge the point past it
                int axc = (int)((1e6 - x0) * s + offx + 0.5);
                SendMessageA(wnd2, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(axc, ayp));
                SendMessageA(wnd2, WM_LBUTTONUP, 0, MAKELPARAM(axc, ayp));
                SendMessageA(wnd2, WM_KEYDOWN, VK_RIGHT, 0);
                double nax = 0;
                board->get_A_X(&nax);
                check(approx(nax, 1e6),
                      "an arrow key at the coordinate bound does not nudge a point past it (finding 76)");
            }
            // A mouse gesture that starts while another one is running
            // (finding 89): the middle button pressed during a left drag
            // panned the view and took the capture, so the release of the
            // left button never reached the drag; the next mouse move then
            // went on dragging the point with no button held. And a left
            // press during a middle-button pan released the capture, so the
            // pan stopped although the middle button was still down.
            {
                // The history is drained first: Undo walks back to the state
                // the first change replaced, so draining after a Reset would
                // put the old board and view back.
                while (board->Undo() == S_OK) {}
                board->Reset();
                board->ResetView();
                board->put_Snap(0.0);
                RECT r8 = { 10, 20, 310, 220 };
                ipo->SetObjectRects(&r8, &r8);
                double cw = 300, ch = 200, s;
                double sx = cw / 11.6, sy = ch / 8.6;
                s = (sx < sy ? sx : sy) * 0.92;
                double x0 = -5.8, x1 = 5.8, y0 = -5.0, y1 = 3.6;
                int ax = (int)((-1.6 - x0) * s + (cw - (x1 - x0) * s) / 2 + 0.5);
                int ay = (int)((y1 - (-0.9)) * s + (ch - (y1 - y0) * s) / 2 + 0.5);
                SendMessageA(wnd2, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(ax, ay));
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(ax + 40, ay - 20));
                double dragA = 0;
                board->get_A_X(&dragA);
                SendMessageA(wnd2, WM_MBUTTONDOWN, MK_MBUTTON, MAKELPARAM(150, 100));
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_MBUTTON, MAKELPARAM(120, 100));
                double panCx = 0;
                board->get_ViewCenterX(&panCx);
                SendMessageA(wnd2, WM_MBUTTONUP, 0, MAKELPARAM(120, 100));
                double afterPan = 0;
                board->get_A_X(&afterPan);
                SendMessageA(wnd2, WM_MOUSEMOVE, 0, MAKELPARAM(ax + 90, ay - 60));
                double afterMove = 0;
                board->get_A_X(&afterMove);
                SendMessageA(wnd2, WM_LBUTTONUP, 0, MAKELPARAM(ax + 90, ay - 60));
                check(!approx(dragA, -1.6) && !approx(panCx, 0.0) &&
                      approx(afterPan, dragA) && approx(afterMove, dragA),
                      "a middle-button pan during a drag ends the drag: no mouse move after the buttons are up moves the point (finding 89)");
                while (board->Undo() == S_OK) {}
                board->Reset();
                board->ResetView();
                board->put_Snap(0.0);
                ipo->SetObjectRects(&r8, &r8);
                SendMessageA(wnd2, WM_MBUTTONDOWN, MK_MBUTTON, MAKELPARAM(250, 100));
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_MBUTTON, MAKELPARAM(200, 100));
                double panCx2 = 0;
                board->get_ViewCenterX(&panCx2);
                SendMessageA(wnd2, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(3, 3));
                double cxAfterLeft = 0;
                board->get_ViewCenterX(&cxAfterLeft);
                SendMessageA(wnd2, WM_MOUSEMOVE, MK_MBUTTON, MAKELPARAM(100, 100));
                double cxAfterMove = 0;
                board->get_ViewCenterX(&cxAfterMove);
                SendMessageA(wnd2, WM_LBUTTONUP, 0, MAKELPARAM(100, 100));
                SendMessageA(wnd2, WM_MBUTTONUP, 0, MAKELPARAM(100, 100));
                check(!approx(panCx2, 0.0) && approx(cxAfterLeft, panCx2) &&
                      approx(cxAfterMove, panCx2),
                      "a left press during a middle-button pan ends the pan: the middle drag no longer moves the view (finding 89)");
            }
            board->Reset();
            board->ResetView();
            { RECT r3 = { 10, 20, 310, 220 }; ipo->SetObjectRects(&r3, &r3); }
            h = act->SetClientSite(NULL);
            check(SUCCEEDED(h) && site2->live == 0 && site2->uiActive == 0 && !IsWindow(wnd2),
                  "SetClientSite(NULL) deactivates the in-place object before dropping the site");
            h = act->DoVerb(OLEIVERB_INPLACEACTIVATE, NULL, site2, 0, NULL, NULL);
            HRESULT hh = act->DoVerb(OLEIVERB_HIDE, NULL, NULL, 0, NULL, NULL);
            check(SUCCEEDED(h) && SUCCEEDED(hh) && site2->live == 0 && site2->uiActive == 0,
                  "DoVerb(OLEIVERB_HIDE) leaves the in-place state");
            // The OLE rule for an unknown verb (DoVerb notes to implementers):
            // a positive one is carried out as the primary verb and answered
            // OLEOBJ_S_INVALIDVERB, a negative one is ignored with E_NOTIMPL
            // (finding 57). Answering S_OK for both said the verb happened.
            h = act->DoVerb(42, NULL, site2, 0, NULL, NULL);
            HRESULT hn = act->DoVerb(-42, NULL, NULL, 0, NULL, NULL);
            check(h == OLEOBJ_S_INVALIDVERB && site2->live == 1 && site2->uiActive == 1 &&
                  hn == E_NOTIMPL && site2->live == 1,
                  "an unknown positive verb activates as the primary with OLEOBJ_S_INVALIDVERB, a negative one answers E_NOTIMPL");
            act->DoVerb(OLEIVERB_HIDE, NULL, NULL, 0, NULL, NULL);
            HWND none = NULL;
            check(ipo->InPlaceDeactivate() == S_OK && ipo->GetWindow(&none) == E_FAIL,
                  "InPlaceDeactivate on an inactive object succeeds and is a no-op");
            h = act->DoVerb(OLEIVERB_INPLACEACTIVATE, NULL, site2, 0, NULL, NULL);
            HRESULT hc = act->Close(OLECLOSE_NOSAVE);
            IOleClientSite *cs = (IOleClientSite *)-1;
            check(SUCCEEDED(h) && SUCCEEDED(hc) && site2->live == 0 && site2->uiActive == 0 &&
                  SUCCEEDED(act->GetClientSite(&cs)) && cs == NULL,
                  "Close deactivates the object and drops the client site");
            site->Release();
            site2->Release();
        }
        if (ipo) ipo->Release();
        if (act) act->Release();
        if (host) DestroyWindow(host);
    }

    // IOleObject::Close honours its dwSaveOption (finding 95). Asking for the
    // changes to be saved on close (OLECLOSE_SAVEIFDIRTY, or
    // OLECLOSE_PROMPTSAVE) must go through IOleClientSite::SaveObject while
    // the object is still running; the control deactivated and dropped the
    // site for every option, so a dirty object's edit was lost and the
    // container was never told there was anything to keep.
    {
        HWND hostc = CreateWindowA("STATIC", "csv", WS_OVERLAPPED | WS_VISIBLE, 0, 0, 320, 220,
                                   NULL, NULL, GetModuleHandleA(NULL), NULL);
        IStorage *stc = scratch_storage();
        // A dirty object: InitNew marks it so.
        FakeSite *cs1 = new FakeSite(hostc);
        IOleObject *olo1 = NULL;
        IPersistStorage *ps1 = NULL;
        HRESULT h1 = hostc && stc &&
                     SUCCEEDED(CoCreateInstance(CLSID_GeoBoard, NULL, CLSCTX_INPROC_SERVER,
                                                IID_IOleObject, (void **)&olo1)) && olo1 &&
                     SUCCEEDED(olo1->QueryInterface(IID_IPersistStorage, (void **)&ps1)) && ps1 &&
                     SUCCEEDED(ps1->InitNew(stc)) && SUCCEEDED(olo1->SetClientSite(cs1));
        HRESULT hc1 = h1 ? olo1->Close(OLECLOSE_SAVEIFDIRTY) : E_FAIL;
        IOleClientSite *left = (IOleClientSite *)-1;
        bool dropped1 = olo1 && SUCCEEDED(olo1->GetClientSite(&left)) && left == NULL;
        check(SUCCEEDED(h1) && SUCCEEDED(hc1) && cs1->saves == 1 && dropped1,
              "Close(OLECLOSE_SAVEIFDIRTY) asks the client site to save a dirty object before dropping it (finding 95)");
        if (ps1) ps1->Release();
        if (olo1) olo1->Release();
        // A clean object has nothing to save, and NOSAVE saves nothing even
        // when the object is dirty.
        FakeSite *cs2 = new FakeSite(hostc);
        IOleObject *olo2 = NULL;
        IPersistStorage *ps2 = NULL;
        HRESULT h2 = hostc && stc &&
                     SUCCEEDED(CoCreateInstance(CLSID_GeoBoard, NULL, CLSCTX_INPROC_SERVER,
                                                IID_IOleObject, (void **)&olo2)) && olo2 &&
                     SUCCEEDED(olo2->QueryInterface(IID_IPersistStorage, (void **)&ps2)) && ps2 &&
                     SUCCEEDED(ps2->InitNew(stc)) && SUCCEEDED(olo2->SetClientSite(cs2));
        HRESULT hc2 = h2 ? olo2->Close(OLECLOSE_NOSAVE) : E_FAIL;
        check(SUCCEEDED(h2) && SUCCEEDED(hc2) && cs2->saves == 0,
              "Close(OLECLOSE_NOSAVE) saves nothing even for a dirty object (finding 95)");
        if (ps2) { ps2->Release(); ps2 = NULL; }
        if (olo2) olo2->Release();
        // A clean object has nothing to save: Save(NULL) clears the dirty flag.
        FakeSite *cs4 = new FakeSite(hostc);
        IOleObject *olo4 = NULL;
        IPersistStorage *ps4 = NULL;
        HRESULT h4 = hostc && stc &&
                     SUCCEEDED(CoCreateInstance(CLSID_GeoBoard, NULL, CLSCTX_INPROC_SERVER,
                                                IID_IOleObject, (void **)&olo4)) && olo4 &&
                     SUCCEEDED(olo4->QueryInterface(IID_IPersistStorage, (void **)&ps4)) && ps4 &&
                     SUCCEEDED(ps4->InitNew(stc)) && SUCCEEDED(ps4->Save(NULL, TRUE)) &&
                     SUCCEEDED(olo4->SetClientSite(cs4));
        HRESULT hc4 = h4 ? olo4->Close(OLECLOSE_SAVEIFDIRTY) : E_FAIL;
        check(SUCCEEDED(h4) && SUCCEEDED(hc4) && cs4->saves == 0,
              "Close(OLECLOSE_SAVEIFDIRTY) asks for no save when the object is not dirty (finding 95)");
        if (ps4) { ps4->Release(); ps4 = NULL; }
        if (olo4) olo4->Release();
        FakeSite *cs3 = new FakeSite(hostc);
        IOleObject *olo3 = NULL;
        IPersistStorage *ps3 = NULL;
        bool ok3 = hostc && stc &&
                   SUCCEEDED(CoCreateInstance(CLSID_GeoBoard, NULL, CLSCTX_INPROC_SERVER,
                                              IID_IOleObject, (void **)&olo3)) && olo3 &&
                   SUCCEEDED(olo3->QueryInterface(IID_IPersistStorage, (void **)&ps3)) && ps3 &&
                   SUCCEEDED(ps3->InitNew(stc)) && SUCCEEDED(olo3->SetClientSite(cs3)) &&
                   SUCCEEDED(olo3->DoVerb(OLEIVERB_INPLACEACTIVATE, NULL, cs3, 0, NULL, NULL));
        cs3->failSave = true;
        HRESULT hc3 = ok3 ? olo3->Close(OLECLOSE_PROMPTSAVE) : E_FAIL;
        IOleClientSite *kept = NULL;
        bool held = olo3 && SUCCEEDED(olo3->GetClientSite(&kept)) &&
                    kept == static_cast<IOleClientSite *>(cs3);
        check(ok3 && hc3 == E_FAIL && cs3->saves == 1 && cs3->live == 1 && held,
              "a refused SaveObject on Close(PROMPTSAVE) leaves the object running and returns the failure (finding 95)");
        if (ok3) olo3->Close(OLECLOSE_NOSAVE);
        if (ps3) ps3->Release();
        if (olo3) { olo3->Release(); olo3 = NULL; }
        if (cs1) cs1->Release();
        if (cs2) cs2->Release();
        if (cs3) cs3->Release();
        if (cs4) cs4->Release();
        if (stc) stc->Release();
        if (hostc) DestroyWindow(hostc);
    }

    // IOleObject::Advise: the container registers its advise sink and hears
    // that the object was saved and closed (finding 59). The connections are
    // enumerated for the container and ended when the object closes.
    {
        FakeAdviseSink *sink1 = new FakeAdviseSink();
        FakeAdviseSink *sink2 = new FakeAdviseSink();
        IOleObject *olo = NULL;
        hr = board->QueryInterface(IID_IOleObject, (void **)&olo);
        if (SUCCEEDED(hr) && olo) {
            DWORD cookie = 0, cookie2 = 0;
            HRESULT ha = olo->Advise(sink1, &cookie);
            check(SUCCEEDED(ha) && cookie != 0, "IOleObject::Advise returns a nonzero connection token");
            check(olo->Advise(NULL, &cookie2) == E_POINTER &&
                  olo->Advise(sink1, NULL) == E_POINTER,
                  "IOleObject::Advise refuses a null sink or a null token");
            check(olo->Advise(sink2, &cookie2) == S_OK && cookie2 != 0 && cookie2 != cookie,
                  "a second Advise gets its own token");
            // EnumAdvise lists both connections with their tokens.
            IEnumSTATDATA *en = NULL;
            HRESULT he = olo->EnumAdvise(&en);
            int listed = 0;
            bool tokensok = false;
            if (SUCCEEDED(he) && en) {
                STATDATA sd;
                ULONG got = 0;
                ULONG zf = 99;
                check(en->Next(0, &sd, &zf) == S_FALSE && zf == 0,
                      "EnumAdvise::Next(0) fetches nothing and answers S_FALSE");
                while (en->Next(1, &sd, &got) == S_OK && got == 1) {
                    ++listed;
                    if ((sd.pAdvSink == static_cast<IAdviseSink *>(sink1) && sd.dwConnection == cookie) ||
                        (sd.pAdvSink == static_cast<IAdviseSink *>(sink2) && sd.dwConnection == cookie2))
                        tokensok = true;
                    if (sd.pAdvSink) sd.pAdvSink->Release();
                }
                en->Release();
            }
            check(listed == 2 && tokensok, "EnumAdvise lists the two advisory connections with their tokens");
            // Save with a storage tells every sink OnSave; the null-storage save
            // (save for shutdown) saved nothing and tells them nothing.
            IPersistStorage *ps2 = NULL;
            IStorage *stg2 = scratch_storage();
            hr = board->QueryInterface(IID_IPersistStorage, (void **)&ps2);
            HRESULT hs = ps2 ? ps2->Save(stg2, TRUE) : E_FAIL;
            check(SUCCEEDED(hs) && sink1->saves == 1 && sink2->saves == 1,
                  "Save tells both advise sinks OnSave once");
            hs = ps2 ? ps2->Save(NULL, TRUE) : E_FAIL;
            check(SUCCEEDED(hs) && sink1->saves == 1 && sink2->saves == 1,
                  "Save(NULL) (save for shutdown) raises no OnSave");
            if (stg2) stg2->Release();
            if (ps2) ps2->Release();
            check(olo->Unadvise(cookie2) == S_OK && olo->Unadvise(cookie2) == OLE_E_NOCONNECTION,
                  "Unadvise takes a token once and then answers OLE_E_NOCONNECTION");
            olo->Close(OLECLOSE_NOSAVE);
            check(sink1->closes == 1 && sink2->closes == 0,
                  "Close tells the remaining advise sink OnClose (the unadvised one hears nothing)");
            check(olo->Unadvise(cookie) == OLE_E_NOCONNECTION,
                  "Close ends the advisory connections, as the OLE advise holder does");
            olo->Close(OLECLOSE_NOSAVE);
            check(sink1->closes == 1, "a second Close with no connection tells no one");
            IEnumSTATDATA *none = (IEnumSTATDATA *)-1;
            check(SUCCEEDED(olo->EnumAdvise(&none)) && none == NULL,
                  "EnumAdvise with no connection answers S_OK and a NULL enumerator");
            check(olo->EnumAdvise(NULL) == E_POINTER, "EnumAdvise refuses a null out parameter");
            olo->Release();
        }
        sink1->Release();
        sink2->Release();
    }
    // The registered type library and the implementation (0.66.0). The dual
    // interface's vtable order is written down twice — in geo_ctl.idl and as
    // the class's pure virtuals — and a third time as the struct above that
    // the tests call through. A member added in the wrong place compiles and
    // then calls the wrong function at run time. This walks the IGeoBoard
    // functions of the type library in vtable order, compares each name and
    // DISPID with the list below, and then reads every value twice — once
    // through the interface pointer, once through IDispatch at the DISPID the
    // registered library contributes — expecting the same number each time.
    {
        ITypeLib *lib = NULL;
        ITypeInfo *ti = NULL;
        HRESULT hl = LoadRegTypeLib(LIBID_GeoBoardLib, 1, 0, LOCALE_USER_DEFAULT, &lib);
        if (SUCCEEDED(hl) && lib) lib->GetTypeInfoOfGuid(IID_IGeoBoard, &ti);
        check(ti != NULL, "the registered type library describes IGeoBoard");
        if (ti) {
            static const wchar_t *const wantName[40] = {
                L"A_X", L"A_X", L"A_Y", L"A_Y", L"B_X", L"B_X", L"B_Y", L"B_Y",
                L"C_X", L"C_X", L"C_Y", L"C_Y", L"D_X", L"D_X", L"D_Y", L"D_Y",
                L"E_X", L"E_Y", L"Radius", L"Reset",
                L"ViewCenterX", L"ViewCenterX", L"ViewCenterY", L"ViewCenterY",
                L"Zoom", L"Zoom", L"ResetView", L"Snap", L"Snap", L"CanUndo",
                L"Undo", L"FitView", L"SetPoint", L"HasIntersection", L"CanRedo",
                L"Redo", L"SetView", L"F_X", L"F_Y", L"HasSecondIntersection" };
            static const int wantId[40] = {
                1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 10, 11, 100,
                12, 12, 13, 13, 14, 14, 101, 15, 15, 16, 102, 103, 104, 17, 18,
                105, 106, 19, 20, 21 };
            // The three IUnknown and four IDispatch methods come first in a
            // dual interface's type information; the control's own 40 follow.
            static const wchar_t *const baseName[7] = {
                L"QueryInterface", L"AddRef", L"Release", L"GetTypeInfoCount",
                L"GetTypeInfo", L"GetIDsOfNames", L"Invoke" };
            TYPEATTR *ta = NULL;
            HRESULT ha = ti->GetTypeAttr(&ta);
            check(SUCCEEDED(ha) && ta && ta->cFuncs == 47,
                  "the type library declares the 40 functions of IGeoBoard after the 7 inherited ones (0.66.0)");
            int badNameAt = -1, badIdAt = -1, badSplitAt = -1, nPuts = 0;
            if (SUCCEEDED(ha) && ta && ta->cFuncs == 47) {
                for (int i = 0; i < 47; i++) {
                    FUNCDESC *fd = NULL;
                    if (FAILED(ti->GetFuncDesc(i, &fd)) || !fd) {
                        badNameAt = i;
                        break;
                    }
                    BSTR nm = NULL;
                    UINT gotNames = 0;
                    bool named = SUCCEEDED(ti->GetNames(fd->memid, &nm, 1, &gotNames)) &&
                                 gotNames == 1 && nm != NULL;
                    const wchar_t *want = i < 7 ? baseName[i] : wantName[i - 7];
                    if (badNameAt < 0 && (!named || wcscmp(nm, want) != 0)) badNameAt = i;
                    if (i >= 7 && badIdAt < 0 && (int)fd->memid != wantId[i - 7]) badIdAt = i;
                    // A writable property is declared twice, a get and a put
                    // with the same DISPID; a read-only one and a method are
                    // declared once. The writable DISPIDs are the eight point
                    // coordinates, the view centre, the zoom and the grid
                    // step (1-8, 12-15). A put anywhere else is a wrong row.
                    if (i >= 7 && badSplitAt < 0) {
                        bool writable = ((int)fd->memid >= 1 && (int)fd->memid <= 8) ||
                                        ((int)fd->memid >= 12 && (int)fd->memid <= 15);
                        bool isPut = fd->invkind == INVOKE_PROPERTYPUT ||
                                     fd->invkind == INVOKE_PROPERTYPUTREF;
                        if (isPut) { nPuts++; if (!writable) badSplitAt = i; }
                    }
                    if (nm) SysFreeString(nm);
                    ti->ReleaseFuncDesc(fd);
                }
            }
            if (ta) ti->ReleaseTypeAttr(ta);
            char msg[200];
            sprintf(msg,
                    "every IGeoBoard function in the type library is the expected member, in vtable order (0.66.0): first mismatch at %d",
                    badNameAt);
            check(badNameAt < 0, msg);
            sprintf(msg,
                    "every IGeoBoard function carries the DISPID the documentation names (0.66.0): first mismatch at %d",
                    badIdAt);
            check(badIdAt < 0, msg);
            // Every put in the library names a property the control accepts a
            // write to, and there are twelve of them — the eight point
            // coordinates and the four view/grid settings.
            sprintf(msg,
                    "a put in the type library exists only for a writable property, and there are twelve (%d) (0.66.0): first wrong row at %d",
                    nPuts, badSplitAt);
            check(badSplitAt < 0 && nPuts == 12, msg);

            // Read every value twice: through the interface and through
            // IDispatch at the DISPID the library gives that name. All the
            // numbers are set apart first, so a member swapped with another
            // can not go unnoticed.
            board->SetPoint(0, -1.11, -1.22);
            board->SetPoint(1, 2.33, 2.44);
            board->SetPoint(2, 3.55, -3.66);
            board->SetPoint(3, -4.77, 4.88);
            board->put_Zoom(1.9);
            board->put_ViewCenterX(0.11);
            board->put_ViewCenterY(0.22);
            board->put_Snap(0.45);
            double d_AX = 0, d_AY = 0, d_BX = 0, d_BY = 0, d_CX = 0, d_CY = 0, d_DX = 0, d_DY = 0;
            double d_EX = 0, d_EY = 0, d_FX = 0, d_FY = 0, d_R = 0, d_VCX = 0, d_VCY = 0;
            double d_Z = 0, d_S = 0;
            board->get_A_X(&d_AX); board->get_A_Y(&d_AY);
            board->get_B_X(&d_BX); board->get_B_Y(&d_BY);
            board->get_C_X(&d_CX); board->get_C_Y(&d_CY);
            board->get_D_X(&d_DX); board->get_D_Y(&d_DY);
            board->get_E_X(&d_EX); board->get_E_Y(&d_EY);
            board->get_F_X(&d_FX); board->get_F_Y(&d_FY);
            board->get_Radius(&d_R);
            board->get_ViewCenterX(&d_VCX); board->get_ViewCenterY(&d_VCY);
            board->get_Zoom(&d_Z); board->get_Snap(&d_S);
            static const struct { const wchar_t *name; double value; } pairs[17] = {
                { L"A_X", d_AX }, { L"A_Y", d_AY }, { L"B_X", d_BX }, { L"B_Y", d_BY },
                { L"C_X", d_CX }, { L"C_Y", d_CY }, { L"D_X", d_DX }, { L"D_Y", d_DY },
                { L"E_X", d_EX }, { L"E_Y", d_EY }, { L"F_X", d_FX }, { L"F_Y", d_FY },
                { L"Radius", d_R }, { L"ViewCenterX", d_VCX }, { L"ViewCenterY", d_VCY },
                { L"Zoom", d_Z }, { L"Snap", d_S } };
            int sw = -1;
            IDispatch *dsp = NULL;
            bool haveDisp = SUCCEEDED(board->QueryInterface(IID_IDispatch, (void **)&dsp)) && dsp != NULL;
            if (haveDisp) {
                for (int i = 0; i < 17; i++) {
                    BSTR b = SysAllocString(pairs[i].name);
                    DISPID id = -1;
                    HRESULT hg = dsp->GetIDsOfNames(IID_NULL, &b, 1, LOCALE_USER_DEFAULT, &id);
                    SysFreeString(b);
                    if (FAILED(hg)) { sw = i; break; }
                    DISPPARAMS dp = { NULL, NULL, 0, 0 };
                    VARIANT out;
                    VariantInit(&out);
                    HRESULT hv = dsp->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET,
                                             &dp, &out, NULL, NULL);
                    bool same = SUCCEEDED(hv) && out.vt == VT_R8 &&
                                (out.dblVal == pairs[i].value ||
                                 (out.dblVal != out.dblVal && pairs[i].value != pairs[i].value));
                    VariantClear(&out);
                    if (!same) { sw = i; break; }
                }
                dsp->Release();
            }
            sprintf(msg,
                    "a value read through IDispatch at the library's DISPID is the value the interface reads (0.66.0): first mismatch at %d",
                    sw);
            check(haveDisp && sw < 0, msg);
            board->Reset();
            board->ResetView();
            board->put_Snap(0.0);
        }
        if (ti) ti->Release();
        if (lib) lib->Release();
    }
    board->Release();

    // DllCanUnloadNow: a class factory is an object the DLL manages (finding
    // 63). Before, the factory was not counted, so with a factory outstanding
    // and no instance alive the DLL reported S_OK and CoFreeUnusedLibraries
    // could unload it under the caller's next CreateInstance.
    {
        HMODULE mod = GetModuleHandleA("GeoBoard.dll");
        typedef HRESULT (STDAPICALLTYPE *CanUnloadFn)(void);
        CanUnloadFn canUnload = mod ? (CanUnloadFn)GetProcAddress(mod, "DllCanUnloadNow") : NULL;
        check(canUnload != NULL, "GeoBoard.dll exports DllCanUnloadNow");
        if (canUnload) {
            check(canUnload() == S_OK,
                  "DllCanUnloadNow says yes with no object and no class factory alive");
            IClassFactory *fac = NULL;
            HRESULT hf = CoGetClassObject(CLSID_GeoBoard, CLSCTX_INPROC_SERVER, NULL,
                                          IID_IClassFactory, (void **)&fac);
            check(SUCCEEDED(hf) && fac != NULL, "CoGetClassObject hands out the class factory");
            check(canUnload() == S_FALSE,
                  "DllCanUnloadNow says no while a class factory is held");
            IUnknown *ob = NULL;
            HRESULT hc = fac ? fac->CreateInstance(NULL, IID_IUnknown, (void **)&ob) : E_FAIL;
            check(SUCCEEDED(hc) && ob != NULL && canUnload() == S_FALSE,
                  "DllCanUnloadNow says no while an instance is alive");
            if (ob) ob->Release();
            check(canUnload() == S_FALSE,
                  "the released instance leaves the factory still counted");
            if (fac) fac->Release();
            check(canUnload() == S_OK,
                  "DllCanUnloadNow says yes once the factory and the instance are released");
        }
    }

    // Aggregation through IClassFactory::CreateInstance (finding 90). The COM
    // aggregation rules: an object that does not support aggregation answers
    // CLASS_E_NOAGGREGATION when an outer unknown is passed, and when any
    // interface other than IID_IUnknown is requested of an aggregable object
    // the creation must fail with E_NOINTERFACE.
    {
        FakeOuter outer;
        IClassFactory *fac = NULL;
        HRESULT hf = CoGetClassObject(CLSID_GeoBoard, CLSCTX_INPROC_SERVER, NULL,
                                      IID_IClassFactory, (void **)&fac);
        IUnknown *ob = (IUnknown *)-1;
        HRESULT ha = (SUCCEEDED(hf) && fac)
                         ? fac->CreateInstance((IUnknown *)&outer, IID_IGeoBoard, (void **)&ob) : E_FAIL;
        check(SUCCEEDED(hf) && fac && ha == E_NOINTERFACE && ob == NULL,
              "an aggregated creation that asks for an interface other than IUnknown answers E_NOINTERFACE (finding 90)");
        ob = NULL;
        HRESULT hb = (SUCCEEDED(hf) && fac)
                         ? fac->CreateInstance((IUnknown *)&outer, IID_IUnknown, (void **)&ob) : E_FAIL;
        check(SUCCEEDED(hb) && ob != NULL,
              "an aggregated creation that asks for IUnknown of the control succeeds (finding 90)");
        if (ob) ob->Release();
        if (fac) fac->Release();
        IClassFactory *facp = NULL;
        HRESULT hfp = CoGetClassObject(CLSID_GeoPropPage, CLSCTX_INPROC_SERVER, NULL,
                                       IID_IClassFactory, (void **)&facp);
        ob = (IUnknown *)-1;
        HRESULT hp = (SUCCEEDED(hfp) && facp)
                         ? facp->CreateInstance((IUnknown *)&outer, IID_IUnknown, (void **)&ob) : E_FAIL;
        check(SUCCEEDED(hfp) && facp && hp == CLASS_E_NOAGGREGATION && ob == NULL,
              "the property page class does not aggregate: CreateInstance with an outer unknown answers CLASS_E_NOAGGREGATION (finding 90)");
        if (ob && ob != (IUnknown *)-1) ob->Release();
        if (facp) facp->Release();
    }
    CoUninitialize();

    printf("\n%d checks, %d failed\n", g_checks, g_failed);
    return g_failed == 0 ? 0 : 1;
}





