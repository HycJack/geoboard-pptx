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
//      EnumFormatEtc (with Skip/Reset/Clone) and GetCanonicalFormatEtc.
//
// Build (x64, from a Developer Command Prompt or with vcvars64.bat called):
//   cl /nologo /EHsc /Fe:selftest.exe tools\selftest.cpp ole32.lib oleaut32.lib gdi32.lib
// Run:
//   selftest.exe
// Exit code 0 means every check passed.

#include <windows.h>
#include <ole2.h>
#include <ocidl.h>
#include <olectl.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>
#include <initguid.h>

// The GUIDs of geo_ctl.idl. Kept here so the tool does not need GeoBoard.tlb
// to be importable at build time.
DEFINE_GUID(CLSID_GeoBoard, 0xa3f5b2c1, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
DEFINE_GUID(IID_IGeoBoard, 0xa3f5b2c3, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
DEFINE_GUID(IID_IGeoBoardEvents, 0xa3f5b2c4, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);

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
};

static int g_checks, g_failed;

static void check(bool ok, const char *what) {
    ++g_checks;
    if (!ok) ++g_failed;
    printf("%s  %s\n", ok ? "ok  " : "FAIL", what);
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

int main(void) {
    HRESULT hr = CoInitialize(NULL);
    if (FAILED(hr)) { printf("CoInitialize failed 0x%08lX\n", (unsigned long)hr); return 2; }

    IGeoBoard *board = NULL;
    hr = CoCreateInstance(CLSID_GeoBoard, NULL, CLSCTX_INPROC_SERVER, IID_IGeoBoard, (void **)&board);
    check(SUCCEEDED(hr) && board != NULL, "control created from its CLSID");
    if (!board) { CoUninitialize(); return 1; }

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
    check(FAILED(board->put_A_X(sqrt(-1.0))), "put_A_X(NaN) is refused");
    check(SUCCEEDED(board->get_A_X(&a_x)) && approx(a_x, -1.6), "A_X is unchanged after the refused put");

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
    check(SUCCEEDED(board->ResetView()) && SUCCEEDED(board->get_Zoom(&zoom)) && approx(zoom, 1.0) &&
          SUCCEEDED(board->get_ViewCenterX(&vx)) && approx(vx, 0.0) &&
          SUCCEEDED(board->get_ViewCenterY(&vy)) && approx(vy, -0.7),
          "ResetView restores the default view");

    // IDispatch: the path a script host uses.
    IDispatch *disp = NULL;
    hr = board->QueryInterface(IID_IDispatch, (void **)&disp);
    check(SUCCEEDED(hr) && disp != NULL, "IDispatch is available");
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

        // A name that does not exist must fail, not answer.
        LPOLESTR bogus = (LPOLESTR)L"NoSuchProperty";
        DISPID bad = 0;
        check(FAILED(disp->GetIDsOfNames(IID_NULL, &bogus, 1, LOCALE_USER_DEFAULT, &bad)), "GetIDsOfNames(NoSuchProperty) fails");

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
        disp->Release();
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
        check(SUCCEEDED(cp->Unadvise(cookie)) && FAILED(cp->Unadvise(cookie)),
              "Unadvise succeeds once and fails the second time");
        board->put_B_X(1.9);
        check(sink->changes == 3, "no event after Unadvise");
        cp->Release();
    }
    if (cpc) cpc->Release();
    sink->Release();
    board->ResetView();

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

        // Save and Load through a real storage: points and view come back.
        IStorage *stg = NULL;
        stg = scratch_storage();
        check(stg != NULL, "a scratch IStorage can be created");
        if (stg) {
            board->put_B_X(2.25);
            board->put_Zoom(2.0);
            board->put_ViewCenterX(1.25);
            board->put_ViewCenterY(-0.25);
            check(SUCCEEDED(ps->Save(stg, TRUE)), "Save writes the board into the storage");
            board->Reset();
            board->ResetView();
            double lb = 0, lz = 0, lx = 0, ly = 0;
            check(SUCCEEDED(ps->Load(stg)) &&
                  SUCCEEDED(board->get_B_X(&lb)) && approx(lb, 2.25) &&
                  SUCCEEDED(board->get_Zoom(&lz)) && approx(lz, 2.0) &&
                  SUCCEEDED(board->get_ViewCenterX(&lx)) && approx(lx, 1.25) &&
                  SUCCEEDED(board->get_ViewCenterY(&ly)) && approx(ly, -0.25),
                  "Load restores the points and the view");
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
        }
        FORMATETC canon;
        FORMATETC withptd = emf;
        withptd.ptd = (DVTARGETDEVICE *)1;   // any non-NULL: not a real device
        check(SUCCEEDED(d2->GetCanonicalFormatEtc(&emf, &canon)) && canon.ptd == NULL &&
              canon.cfFormat == CF_ENHMETAFILE && canon.tymed == TYMED_ENHMF,
              "GetCanonicalFormatEtc returns the same format with ptd cleared");
        check(d2->GetCanonicalFormatEtc(&withptd, &canon) == DATA_S_SAMEFORMATETC && canon.ptd == NULL,
              "GetCanonicalFormatEtc reports DATA_S_SAMEFORMATETC when a device was given");
        d2->Release();
    }

    board->Release();
    CoUninitialize();

    printf("\n%d checks, %d failed\n", g_checks, g_failed);
    return g_failed == 0 ? 0 : 1;
}





