// GeoBoard: an ActiveX control that draws a small geometry construction inside a
// PowerPoint slide, so a point can be dragged during a presentation.
//
// Build (x64, matching a 64-bit Office) from the repository root:
//   build.cmd     (midl, rc, then cl; see build.cmd for the exact commands)
// Register (current user, HKCU):  register.cmd  or  regsvr32 GeoBoard.dll
//
// The control keeps four free points (A, B, C, D), a segment AB, a line through C
// and D, and a circle centred at A through B. E and F are the intersections of
// the line and the circle (a tangent has E only) and recompute whenever a free
// point moves.

#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <ole2.h>
#include <olectl.h>
#include <ocidl.h>
#include <stdio.h>
#include <math.h>
#include <float.h>
#include <string.h>
#include <new>

#include <initguid.h>
// {A3F5B2C1-7D4E-4A9B-9C2D-6E1F0B3A5C7D}
DEFINE_GUID(CLSID_GeoBoard, 0xa3f5b2c1, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
// {A3F5B2C2-7D4E-4A9B-9C2D-6E1F0B3A5C7D}
DEFINE_GUID(LIBID_GeoBoardLib, 0xa3f5b2c2, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
// {A3F5B2C3-7D4E-4A9B-9C2D-6E1F0B3A5C7D}
DEFINE_GUID(IID_IGeoBoard, 0xa3f5b2c3, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
// {A3F5B2C4-7D4E-4A9B-9C2D-6E1F0B3A5C7D}
DEFINE_GUID(IID_IGeoBoardEvents, 0xa3f5b2c4, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);
// {A3F5B2C5-7D4E-4A9B-9C2D-6E1F0B3A5C7D} the control's property page (ISpecifyPropertyPages)
DEFINE_GUID(CLSID_GeoPropPage, 0xa3f5b2c5, 0x7d4e, 0x4a9b, 0x9c, 0x2d, 0x6e, 0x1f, 0x0b, 0x3a, 0x5c, 0x7d);

#include "geo_prop.h"

// DISPIDs, matching geo_ctl.idl.
enum {
    DISPID_A_X = 1, DISPID_A_Y, DISPID_B_X, DISPID_B_Y,
    DISPID_C_X, DISPID_C_Y, DISPID_D_X, DISPID_D_Y,
    DISPID_E_X, DISPID_E_Y, DISPID_RADIUS,
    DISPID_VIEW_CX, DISPID_VIEW_CY, DISPID_ZOOM, DISPID_SNAP, DISPID_CAN_UNDO,
    DISPID_HAS_INTERSECTION = 17,
    DISPID_CAN_REDO = 18,
    DISPID_F_X = 19,
    DISPID_F_Y = 20,
    DISPID_HAS_SECOND_INTERSECTION = 21,
    DISPID_RESET = 100, DISPID_RESET_VIEW, DISPID_UNDO, DISPID_FIT_VIEW, DISPID_SET_POINT,
    DISPID_REDO = 105,
    DISPID_SET_VIEW = 106
};

static const char *kProgID = "GeoBoard.Control";
// Type library and interface GUIDs from geo_ctl.idl.
static const char *kLibID = "{A3F5B2C2-7D4E-4A9B-9C2D-6E1F0B3A5C7D}";
static const char *kClassName = "GeoBoardControlWindow";
static HINSTANCE g_hinst;
static LONG g_locks;
static LONG g_objects;

// ---- the construction ----------------------------------------------------

struct Pt { double x, y; };

struct Board {
    Pt A{ -1.6, -0.9 }, B{ 1.2, 1.4 }, C{ 2.2, -1.6 }, D{ -0.4, 2.6 };
};

static double circle_radius(const Board &b) {
    double dx = b.B.x - b.A.x, dy = b.B.y - b.A.y;
    return sqrt(dx * dx + dy * dy);
}

// The intersections of the line through C and D with the circle at A. A secant
// meets the circle twice (first, second), a tangent once (first only) and a
// line that misses it not at all; the count is the return value. The two roots
// are told apart by the chord between them: at a tangent they differ, in
// floating point, by rounding only, so a chord shorter than 1e-9 world units
// counts as the single point it is. E is the first (smaller t along C -> D),
// F the second (0.64.0).
static int line_circle_both(const Board &b, Pt *first, Pt *second) {
    double r = circle_radius(b);
    double dx = b.D.x - b.C.x, dy = b.D.y - b.C.y;
    double fx = b.C.x - b.A.x, fy = b.C.y - b.A.y;
    double a = dx * dx + dy * dy;
    if (a < 1e-12) return 0;
    double bq = 2 * (fx * dx + fy * dy);
    double c = fx * fx + fy * fy - r * r;
    double disc = bq * bq - 4 * a * c;
    if (disc < 0) return 0;
    double s = sqrt(disc);
    double t = (-bq - s) / (2 * a);
    if (first) { first->x = b.C.x + t * dx; first->y = b.C.y + t * dy; }
    if (s / sqrt(a) <= 1e-9) return 1;          // tangent: the two roots coincide
    double t2 = (-bq + s) / (2 * a);
    if (second) { second->x = b.C.x + t2 * dx; second->y = b.C.y + t2 * dy; }
    return 2;
}

// the first intersection of the line through C and D with the circle at A
static bool line_circle(const Board &b, Pt *out) {
    return line_circle_both(b, out, NULL) > 0;
}

// ---- rendering -----------------------------------------------------------

// The view: which part of the world the control shows. With a zoom of 1 the
// world box is [-5.8, 5.8] x [-5.0, 3.6], centred on (0, -0.7).
struct ViewState {
    double cx, cy;   // world point at the centre of the view
    double zoom;     // 1 = the default box, larger shows less of the world
};
static const double kViewW = 11.6, kViewH = 8.6;
static const double kViewDefaultCx = 0.0, kViewDefaultCy = -0.7, kViewDefaultZoom = 1.0;
static const double kZoomMin = 0.25, kZoomMax = 8.0;
// Grid snapping: 0 is off, otherwise the step in world units. kSnapToggle is
// the grid the G key turns on.
static const double kSnapMin = 0.05, kSnapMax = 5.0, kSnapToggle = 0.5;

// A coordinate rounded to the nearest multiple of a step; the step is a
// constant of the control, so floor/ceil here are not on the world origin.
static double snap_coord(double v, double step) {
    if (step <= 0) return v;
    return floor(v / step + 0.5) * step;
}
static bool snap_usable(double v) {
    return _finite(v) && (v == 0.0 || (v >= kSnapMin && v <= kSnapMax));
}
// A free point's coordinate: finite and small enough that the derived values
// stay finite. The radius is a square root of a square, so a magnitude near
// 1e200 overflows it to infinity and turns E into NaN (a write of 1e308 did
// exactly that: Radius read Infinity, E_X read NaN). The view is 11.6 wide at
// zoom 1, so 1e6 is far outside anything a board draws.
static const double kCoordMax = 1e6;
static bool coord_usable(double v) { return _finite(v) && v >= -kCoordMax && v <= kCoordMax; }
// A view centre the control moves itself (a pan or a zoom) is held to the same
// bound a property put is (finding 56): a centre past it would be saved into
// the presentation and then refused by Load, so the deck would reopen at the
// default view instead of the one the user left (finding 75).
static double clamped_center(double v) {
    if (v > kCoordMax) return kCoordMax;
    if (v < -kCoordMax) return -kCoordMax;
    return v;
}
// A coordinate a drag or an arrow key moves a point to is held to the same
// bound (finding 76): a point past it is saved in the deck and then refused by
// Load, which drops the whole construction back to the default one.
static double clamped_coord(double v) {
    if (v > kCoordMax) return kCoordMax;
    if (v < -kCoordMax) return -kCoordMax;
    return v;
}

// Undo: the previous construction, view and grid step. The stack lives in the
// control (not in the slide), so it survives a save but not a reload.
static const int kUndoDepth = 32;
static bool same_point(const Pt &a, const Pt &b) { return a.x == b.x && a.y == b.y; }
static bool same_board(const Board &a, const Board &b) {
    return same_point(a.A, b.A) && same_point(a.B, b.B) &&
           same_point(a.C, b.C) && same_point(a.D, b.D);
}

struct View {
    double x0, y0, x1, y1;   // world box shown
    int w, h;
    float s;                 // pixels per unit

    // A world point can be 1e6 units from the view (finding 51 allows that),
    // and at zoom 8 a wide window turns that into more than 2^31 pixels: the
    // cast to int then overflows and GDI gets a random coordinate. The pixel
    // is clamped to a range an int holds; the point is off the canvas either
    // way.
    static const double kPixelLimit;
    float px(double x) const {
        double v = (x - x0) * s + (w - (x1 - x0) * s) / 2;
        if (v > kPixelLimit) v = kPixelLimit;
        if (v < -kPixelLimit) v = -kPixelLimit;
        return (float)v;
    }
    float py(double y) const {
        double v = (y1 - y) * s + (h - (y1 - y0) * s) / 2;
        if (v > kPixelLimit) v = kPixelLimit;
        if (v < -kPixelLimit) v = -kPixelLimit;
        return (float)v;
    }
};
const double View::kPixelLimit = 1e7;

// pixels per world unit for a zoom; independent of the centre
static double view_scale(int w, int h, double zoom) {
    double sx = w * zoom / kViewW, sy = h * zoom / kViewH;
    return (sx < sy ? sx : sy) * 0.92;
}

static View make_view(int w, int h, const ViewState &vs) {
    View v;
    v.w = w;
    v.h = h;
    double halfw = kViewW / (2 * vs.zoom), halfh = kViewH / (2 * vs.zoom);
    v.x0 = vs.cx - halfw; v.x1 = vs.cx + halfw;
    v.y0 = vs.cy - halfh; v.y1 = vs.cy + halfh;
    v.s = (float)view_scale(w, h, vs.zoom);
    return v;
}

static void stroke_line(HDC dc, const View &v, double ax, double ay, double bx, double by) {
    MoveToEx(dc, (int)v.px(ax), (int)v.py(ay), NULL);
    LineTo(dc, (int)v.px(bx), (int)v.py(by));
}

// pixel to world, the inverse of View::px/py
static Pt view_to_world(const View &v, int x, int y) {
    Pt p;
    p.x = v.x0 + (x - (v.w - (v.x1 - v.x0) * v.s) / 2) / v.s;
    p.y = v.y1 - (y - (v.h - (v.y1 - v.y0) * v.s) / 2) / v.s;
    return p;
}

// the part of an infinite line inside a box
static bool clip_line(double ax, double ay, double bx, double by,
                      double x0, double y0, double x1, double y1,
                      double *ox, double *oy, double *ex, double *ey) {
    double dx = bx - ax, dy = by - ay;
    double t0 = -1e18, t1 = 1e18;
    if (fabs(dx) < 1e-12) {
        if (ax < x0 || ax > x1) return false;
    } else {
        double a = (x0 - ax) / dx, b = (x1 - ax) / dx;
        if (a > b) { double t = a; a = b; b = t; }
        if (a > t0) t0 = a;
        if (b < t1) t1 = b;
    }
    if (fabs(dy) < 1e-12) {
        if (ay < y0 || ay > y1) return false;
    } else {
        double a = (y0 - ay) / dy, b = (y1 - ay) / dy;
        if (a > b) { double t = a; a = b; b = t; }
        if (a > t0) t0 = a;
        if (b < t1) t1 = b;
    }
    if (t0 > t1) return false;
    *ox = ax + t0 * dx; *oy = ay + t0 * dy;
    *ex = ax + t1 * dx; *ey = ay + t1 * dy;
    return true;
}

// How many grid steps one drawn line spans (finding 78): 1 while the lines
// both fit (at most `max` across a span of `span` world units) and are far
// enough apart to be seen (`minpx` pixels at `scale` pixels per unit), else
// every k-th line: the smallest k that meets both, so the grid stays a grid
// instead of a wash or nothing.
static int grid_stride(double span, double snap, double scale, int max, double minpx) {
    double n = span / snap;
    int k = 1;
    if (n > max) k = (int)ceil(n / max);
    if (scale > 0 && snap * scale < minpx) {
        int kp = (int)ceil(minpx / (snap * scale));
        if (kp > k) k = kp;
    }
    return k < 1 ? 1 : k;
}

static void draw_board(const Board &b, const ViewState &vs, int sel, double snap, HDC dc, int w, int h) {
    View v = make_view(w, h, vs);
    RECT all = { 0, 0, w, h };
    FillRect(dc, &all, (HBRUSH)GetStockObject(WHITE_BRUSH));
    SetBkMode(dc, TRANSPARENT);

    // grid: light lines every snap units when snapping is on
    if (snap > 0) {
        HPEN gpen = CreatePen(PS_SOLID, 1, RGB(229, 232, 238));
        HGDIOBJ gold = SelectObject(dc, gpen);
        // The grid is drawn at any zoom (finding 78): a step that would need
        // more than 400 lines across the view was skipped altogether, so the
        // finest step (0.05) at the widest view (zoom 0.25: 928 lines) showed
        // no grid at all although snapping was on and the drags landed on it.
        // Every k-th line is drawn instead, and never closer than six pixels
        // apart (0.05 at zoom 0.25 is 0.48 px per line, a wash if drawn).
        static const int kGridMax = 400;
        static const double kGridMinPx = 6.0;
        double stepx = snap * grid_stride(v.x1 - v.x0, snap, v.s, kGridMax, kGridMinPx);
        double stepy = snap * grid_stride(v.y1 - v.y0, snap, v.s, kGridMax, kGridMinPx);
        double x = ceil(v.x0 / stepx) * stepx;
        for (; x <= v.x1 + 1e-9; x += stepx) stroke_line(dc, v, x, v.y0, x, v.y1);
        double y = ceil(v.y0 / stepy) * stepy;
        for (; y <= v.y1 + 1e-9; y += stepy) stroke_line(dc, v, v.x0, y, v.x1, y);
        SelectObject(dc, gold);
        DeleteObject(gpen);
    }

    // axes
    HPEN axis = CreatePen(PS_SOLID, 1, RGB(210, 214, 220));
    HGDIOBJ old = SelectObject(dc, axis);
    stroke_line(dc, v, v.x0, 0, v.x1, 0);
    stroke_line(dc, v, 0, v.y0, 0, v.y1);
    SelectObject(dc, old);
    DeleteObject(axis);

    HPEN pen = CreatePen(PS_SOLID, 2, RGB(37, 99, 235));
    old = SelectObject(dc, pen);
    HGDIOBJ oldBrush = SelectObject(dc, GetStockObject(NULL_BRUSH));

    // circle, segment, line
    double r = circle_radius(b);
    Ellipse(dc, (int)v.px(b.A.x - r), (int)v.py(b.A.y + r), (int)v.px(b.A.x + r), (int)v.py(b.A.y - r));
    stroke_line(dc, v, b.A.x, b.A.y, b.B.x, b.B.y);
    double ax, ay, bx, by;
    if (clip_line(b.C.x, b.C.y, b.D.x, b.D.y, v.x0, v.y0, v.x1, v.y1, &ax, &ay, &bx, &by))
        stroke_line(dc, v, ax, ay, bx, by);

    SelectObject(dc, oldBrush);
    SelectObject(dc, old);
    DeleteObject(pen);

    HFONT font = CreateFontA(-16, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE, DEFAULT_CHARSET,
                             OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
                             DEFAULT_PITCH, "Segoe UI");
    HGDIOBJ oldFont = font ? SelectObject(dc, font) : NULL;
    SetTextColor(dc, RGB(17, 24, 39));

    Pt pts[4] = { b.A, b.B, b.C, b.D };
    const char *names[4] = { "A", "B", "C", "D" };
    for (int i = 0; i < 4; i++) {
        HBRUSH br = CreateSolidBrush(RGB(37, 99, 235));
        HGDIOBJ ob = SelectObject(dc, br);
        HGDIOBJ op = SelectObject(dc, GetStockObject(NULL_PEN));
        int cx = (int)v.px(pts[i].x), cy = (int)v.py(pts[i].y);
        Ellipse(dc, cx - 5, cy - 5, cx + 5, cy + 5);
        SelectObject(dc, op);
        SelectObject(dc, ob);
        DeleteObject(br);
        // The point picked with a click, and moved by the arrow keys, is
        // ringed. The ring is drawn in the window only (not in the EMF).
        if (i == sel) {
            HPEN ring = CreatePen(PS_SOLID, 2, RGB(245, 158, 11));
            HGDIOBJ rp = SelectObject(dc, ring);
            HGDIOBJ rb = SelectObject(dc, GetStockObject(NULL_BRUSH));
            Ellipse(dc, cx - 9, cy - 9, cx + 9, cy + 9);
            SelectObject(dc, rb);
            SelectObject(dc, rp);
            DeleteObject(ring);
        }
        TextOutA(dc, cx + 8, cy - 20, names[i], 1);
    }

    Pt e;
    if (line_circle(b, &e)) {
        HBRUSH br = CreateSolidBrush(RGB(14, 165, 233));
        HGDIOBJ ob = SelectObject(dc, br);
        HGDIOBJ op = SelectObject(dc, GetStockObject(NULL_PEN));
        int cx = (int)v.px(e.x), cy = (int)v.py(e.y);
        Ellipse(dc, cx - 5, cy - 5, cx + 5, cy + 5);
        SelectObject(dc, op);
        SelectObject(dc, ob);
        DeleteObject(br);
        TextOutA(dc, cx + 8, cy - 20, "E", 1);
    }
    // The second intersection F (0.64.0), when the line is a secant: drawn like
    // E in a different colour so the two ends of the chord can be told apart.
    Pt f;
    if (line_circle_both(b, NULL, &f) == 2) {
        HBRUSH br = CreateSolidBrush(RGB(147, 51, 234));
        HGDIOBJ ob = SelectObject(dc, br);
        HGDIOBJ op = SelectObject(dc, GetStockObject(NULL_PEN));
        int cx = (int)v.px(f.x), cy = (int)v.py(f.y);
        Ellipse(dc, cx - 5, cy - 5, cx + 5, cy + 5);
        SelectObject(dc, op);
        SelectObject(dc, ob);
        DeleteObject(br);
        TextOutA(dc, cx + 8, cy - 20, "F", 1);
    }

    if (oldFont) SelectObject(dc, oldFont);
    if (font) DeleteObject(font);
}

// ---- the control ---------------------------------------------------------

static void note(const char *what);
static void note_iid(const char *what, REFIID riid);
static void ensure_window_class();

// The dual interface from geo_ctl.idl: IDispatch followed by the members in
// declaration order (each property's get, then its put).
struct IGeoBoard : public IDispatch {
    virtual HRESULT STDMETHODCALLTYPE get_A_X(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_A_X(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_A_Y(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_A_Y(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_B_X(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_B_X(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_B_Y(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_B_Y(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_C_X(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_C_X(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_C_Y(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_C_Y(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_D_X(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_D_X(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_D_Y(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_D_Y(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_E_X(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_E_Y(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Radius(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE Reset(void) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_ViewCenterX(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_ViewCenterX(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_ViewCenterY(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_ViewCenterY(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Zoom(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_Zoom(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE ResetView(void) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Snap(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE put_Snap(double value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_CanUndo(VARIANT_BOOL *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE Undo(void) = 0;
    virtual HRESULT STDMETHODCALLTYPE FitView(void) = 0;
    virtual HRESULT STDMETHODCALLTYPE SetPoint(long index, double x, double y) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_HasIntersection(VARIANT_BOOL *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_CanRedo(VARIANT_BOOL *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE Redo(void) = 0;
    virtual HRESULT STDMETHODCALLTYPE SetView(double cx, double cy, double zoom) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_F_X(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_F_Y(double *value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_HasSecondIntersection(VARIANT_BOOL *value) = 0;
};

class GeoCtl;
class CtlEventPoint;

// IEnumFORMATETC over the two formats GetData serves: the enhanced metafile
// PowerPoint draws the slide from, and the metafile picture a classic
// container asks for. It is a snapshot of two constants and keeps no pointer
// into the control, so it stays valid after the control is gone.
class CtlFormatEnum : public IEnumFORMATETC {
  public:
    CtlFormatEnum() : m_ref(1), m_next(0) {}
    static FORMATETC FormatAt(ULONG i) {
        FORMATETC f;
        ZeroMemory(&f, sizeof f);
        f.cfFormat = (CLIPFORMAT)(i == 0 ? CF_ENHMETAFILE : CF_METAFILEPICT);
        f.ptd = NULL;
        f.dwAspect = DVASPECT_CONTENT;
        f.lindex = -1;
        f.tymed = (DWORD)(i == 0 ? TYMED_ENHMF : TYMED_MFPICT);
        return f;
    }
    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (!ppv) return E_POINTER;
        *ppv = NULL;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IEnumFORMATETC)) {
            *ppv = static_cast<IEnumFORMATETC *>(this);
            AddRef();
            return S_OK;
        }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return (ULONG)InterlockedIncrement(&m_ref); }
    STDMETHODIMP_(ULONG) Release() {
        LONG n = InterlockedDecrement(&m_ref);
        if (n == 0) delete this;
        return n > 0 ? (ULONG)n : 0;
    }
    STDMETHODIMP Next(ULONG count, FORMATETC *out, ULONG *fetched) {
        if (count == 0) { if (fetched) *fetched = 0; return S_FALSE; }   // finding 72
        if (!out) return E_POINTER;
        if (count > 1 && !fetched) return E_INVALIDARG;
        if (fetched) *fetched = 0;
        ULONG n = 0;
        while (n < count && m_next < 2) {
            out[n++] = FormatAt(m_next);
            ++m_next;
        }
        if (fetched) *fetched = n;
        return n == count ? S_OK : S_FALSE;
    }
    STDMETHODIMP Skip(ULONG count) {
        if (count <= 2 - m_next) { m_next += count; return S_OK; }
        m_next = 2;
        return S_FALSE;
    }
    STDMETHODIMP Reset() { m_next = 0; return S_OK; }
    STDMETHODIMP Clone(IEnumFORMATETC **clone) {
        if (!clone) return E_POINTER;
        *clone = NULL;
        CtlFormatEnum *c = new (std::nothrow) CtlFormatEnum();
        if (!c) return E_OUTOFMEMORY;
        c->m_next = m_next;
        *clone = c;
        return S_OK;
    }

  private:
    LONG m_ref;
    ULONG m_next;
};

// IEnumSTATDATA over a snapshot of the object-level advisory connections
// registered through IOleObject::Advise (finding 59). Only pAdvSink and
// dwConnection are meaningful for that enumerator, per the OLE contract.
static const int kMaxOleAdvise = 8;

class CtlAdviseEnum : public IEnumSTATDATA {
  public:
    CtlAdviseEnum() : m_ref(1), m_next(0), m_n(0) {}
    ~CtlAdviseEnum() {
        for (int i = 0; i < m_n; i++)
            if (m_data[i].pAdvSink) m_data[i].pAdvSink->Release();
    }
    void Set(const STATDATA *d, int n) {
        m_n = n < kMaxOleAdvise ? n : kMaxOleAdvise;
        for (int i = 0; i < m_n; i++) {
            m_data[i] = d[i];
            if (m_data[i].pAdvSink) m_data[i].pAdvSink->AddRef();
        }
    }
    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (!ppv) return E_POINTER;
        *ppv = NULL;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IEnumSTATDATA)) {
            *ppv = static_cast<IEnumSTATDATA *>(this);
            AddRef();
            return S_OK;
        }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return (ULONG)InterlockedIncrement(&m_ref); }
    STDMETHODIMP_(ULONG) Release() {
        LONG n = InterlockedDecrement(&m_ref);
        if (n == 0) delete this;
        return n > 0 ? (ULONG)n : 0;
    }
    STDMETHODIMP Next(ULONG celt, STATDATA *rgelt, ULONG *fetched) {
        if (celt == 0) { if (fetched) *fetched = 0; return S_FALSE; }   // finding 72
        if (!rgelt) return E_POINTER;
        if (celt > 1 && !fetched) return E_INVALIDARG;
        if (fetched) *fetched = 0;
        ULONG n = 0;
        while (n < celt && m_next < (ULONG)m_n) {
            rgelt[n] = m_data[m_next];
            if (rgelt[n].pAdvSink) rgelt[n].pAdvSink->AddRef();
            ++n;
            ++m_next;
        }
        if (fetched) *fetched = n;
        return n == celt ? S_OK : S_FALSE;
    }
    STDMETHODIMP Skip(ULONG celt) {
        if (celt <= (ULONG)m_n - m_next) { m_next += celt; return S_OK; }
        m_next = (ULONG)m_n;
        return S_FALSE;
    }
    STDMETHODIMP Reset() { m_next = 0; return S_OK; }
    STDMETHODIMP Clone(IEnumSTATDATA **clone) {
        if (!clone) return E_POINTER;
        *clone = NULL;
        CtlAdviseEnum *c = new (std::nothrow) CtlAdviseEnum();
        if (!c) return E_OUTOFMEMORY;
        c->Set(m_data, m_n);
        c->m_next = m_next;
        *clone = c;
        return S_OK;
    }

  private:
    LONG m_ref;
    ULONG m_next;
    int m_n;
    STATDATA m_data[kMaxOleAdvise];
};

// One object-level advisory connection: the container's sink and its token.
struct OleAdvise {
    IAdviseSink *sink;
    DWORD cookie;
};

class GeoCtl : public IOleObject,
               public IOleControl,
               public IOleInPlaceObject,
               public IOleInPlaceActiveObject,
               public IViewObject2,
               public IPersistStorage,
               public IDataObject,
               public IProvideClassInfo2,
               public IConnectionPointContainer,
               public ISpecifyPropertyPages,
               public IGeoBoard {
  public:
    GeoCtl(IUnknown *outer) : m_ref(1), m_outer(outer), m_site(NULL), m_inPlaceSite(NULL),
                             m_frame(NULL), m_hwnd(NULL), m_active(FALSE), m_uiActive(FALSE), m_dirty(FALSE),
                             m_typeInfo(NULL) {
        SetRectEmpty(&m_rect);
        // Extents are HIMETRIC (0.01 mm), as GetExtent/SetExtent exchange them.
        m_extent.cx = 560 * 2540 / 96;
        m_extent.cy = 360 * 2540 / 96;
        InterlockedIncrement(&g_objects);
    }

    // IUnknown. Office creates controls aggregated (non-NULL outer, IID_IUnknown),
    // so the inner unknown is the controlling unknown and refs go to the outer.
    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (!ppv) return E_POINTER;
        *ppv = NULL;
        note_iid("QI", riid);
        if (IsEqualIID(riid, IID_IUnknown)) {
            *ppv = static_cast<IUnknown *>(static_cast<IOleObject *>(this));
            AddRef();
            return S_OK;
        }
        if (IsEqualIID(riid, IID_IOleObject))
            *ppv = static_cast<IOleObject *>(this);
        else if (IsEqualIID(riid, IID_IOleControl))
            *ppv = static_cast<IOleControl *>(this);
        else if (IsEqualIID(riid, IID_IOleInPlaceObject) || IsEqualIID(riid, IID_IOleWindow))
            *ppv = static_cast<IOleInPlaceObject *>(this);
        else if (IsEqualIID(riid, IID_IOleInPlaceActiveObject))
            *ppv = static_cast<IOleInPlaceActiveObject *>(this);
        else if (IsEqualIID(riid, IID_IViewObject2) || IsEqualIID(riid, IID_IViewObject))
            *ppv = static_cast<IViewObject2 *>(this);
        else if (IsEqualIID(riid, IID_IPersistStorage) || IsEqualIID(riid, IID_IPersist))
            *ppv = static_cast<IPersistStorage *>(this);
        else if (IsEqualIID(riid, IID_IDataObject))
            *ppv = static_cast<IDataObject *>(this);
        else if (IsEqualIID(riid, IID_IProvideClassInfo2) || IsEqualIID(riid, IID_IProvideClassInfo))
            *ppv = static_cast<IProvideClassInfo2 *>(this);
        else if (IsEqualIID(riid, IID_IConnectionPointContainer))
            *ppv = static_cast<IConnectionPointContainer *>(this);
        else if (IsEqualIID(riid, IID_ISpecifyPropertyPages))
            *ppv = static_cast<ISpecifyPropertyPages *>(this);
        else if (IsEqualIID(riid, IID_IDispatch))
            *ppv = static_cast<IDispatch *>(this);
        else if (IsEqualIID(riid, IID_IGeoBoard))
            *ppv = static_cast<IGeoBoard *>(this);
        if (*ppv) {
            AddRef();
            return S_OK;
        }
        // Not delegating to the outer: an outer that forwards back to us would
        // bounce forever (stack overflow seen in OLEAUT32).
        note_iid("QI-E_NOINTERFACE", riid);
        return E_NOINTERFACE;
    }
    // Aggregated: the inner's AddRef/Release belong to the outer unknown, which
    // owns our lifetime. Tracking them on our own count freed the inner right
    // after the factory returned (while the outer still pointed at it) and
    // crashed PowerPoint.
    STDMETHODIMP_(ULONG) AddRef() {
        if (m_outer) { note("AddRef->outer"); return m_outer->AddRef(); }
        return (ULONG)InterlockedIncrement(&m_ref);
    }
    STDMETHODIMP_(ULONG) Release() {
        if (m_outer) { note("Release->outer"); ULONG r = m_outer->Release(); note("Release->outer done"); return r; }
        LONG n = InterlockedDecrement(&m_ref);
        if (n == 0) delete this;
        return n > 0 ? (ULONG)n : 0;
    }

    // IOleObject
    STDMETHODIMP SetClientSite(IOleClientSite *site) {
        note("SetClientSite");
        // A different site means the old one is gone (the container detaches
        // us with SetClientSite(NULL) or hands us to another container); an
        // object that is in-place active then has to leave the in-place state
        // first, or the control's window, its frame and its in-place site all
        // keep pointing at the old container (finding 54). Setting the same
        // site again is not a change and must not deactivate.
        if (m_site != site && m_hwnd) InPlaceDeactivate();
        if (m_site) m_site->Release();
        m_site = site;
        if (m_site) m_site->AddRef();
        return S_OK;
    }
    STDMETHODIMP GetClientSite(IOleClientSite **site) {
        note("GetClientSite");
        if (!site) return E_POINTER;
        *site = m_site;
        if (m_site) m_site->AddRef();
        return S_OK;
    }
    STDMETHODIMP SetHostNames(LPCOLESTR, LPCOLESTR) { return S_OK; }
    STDMETHODIMP Close(DWORD saveOption) {
        // dwSaveOption says what happens to the object's changes on the way
        // from the running to the loaded state (finding 95). SAVEIFDIRTY asks
        // for a dirty object to be saved: the container is asked through
        // IOleClientSite::SaveObject before the object leaves the running
        // state, and a refused save leaves it running and returns the failure
        // (the container can still decide what to do). PROMPTSAVE means the
        // same here without a prompt, which is the OLE 2 user model's own
        // recommendation for in-place objects. NOSAVE drops the changes and
        // asks nothing. Answering S_OK for every option and just closing lost
        // an unapplied edit the container had asked to keep.
        if (saveOption != OLECLOSE_NOSAVE && m_dirty && m_site) {
            HRESULT hs = m_site->SaveObject();
            if (FAILED(hs)) return hs;
        }
        InPlaceDeactivate();
        if (m_site) { m_site->Release(); m_site = NULL; }
        // The container asked the object to close: its advise sinks hear it
        // (finding 59). Closing ends the connections, as the OLE advise holder
        // does, so a later Unadvise answers OLE_E_NOCONNECTION.
        notify_ole(1);
        return S_OK;
    }
    STDMETHODIMP SetMoniker(DWORD, IMoniker *) { return E_NOTIMPL; }
    STDMETHODIMP GetMoniker(DWORD, DWORD, IMoniker **) { return E_NOTIMPL; }
    STDMETHODIMP InitFromData(IDataObject *, BOOL, DWORD) { return E_NOTIMPL; }
    STDMETHODIMP GetClipboardData(DWORD, IDataObject **) { return E_NOTIMPL; }
    STDMETHODIMP DoVerb(LONG verb, LPMSG msg, IOleClientSite *site, LONG, HWND, LPCRECT) {
        char buf[64];
        sprintf(buf, "DoVerb %ld", (long)verb);
        note(buf);
        if (site) SetClientSite(site);
        switch (verb) {
        case OLEIVERB_SHOW:
        case OLEIVERB_INPLACEACTIVATE:
            return ActivateInPlace();
        case OLEIVERB_UIACTIVATE:
        case OLEIVERB_PRIMARY: {
            // Both mean the object has to end up UI-active. If it is already in
            // place active but was UI-deactivated before, ActivateInPlace alone
            // answered S_OK and left it without the UI state the verb asks for
            // (finding 58).
            HRESULT hr = ActivateInPlace();
            if (SUCCEEDED(hr) && m_hwnd && !m_uiActive) make_ui_active();
            return hr;
        }
        case OLEIVERB_HIDE:
            InPlaceDeactivate();
            return S_OK;
        case OLEIVERB_OPEN:
            // The control has no open (separate window) activation; saying so
            // is better than S_OK, which leaves a host believing the verb
            // worked (the Windows SDK has no OLE_E_NOT_SUPPORTED to return).
            return E_NOTIMPL;
        case OLEIVERB_DISCARDUNDOSTATE:
            // The container is about to save the object and asks it to drop its
            // undo state; the history lives in the control, so this is where it
            // goes (finding 47).
            m_undoN = 0;
            m_redoN = 0;
            return S_OK;
        }
        // Any other verb follows the OLE rule for implementers: an unknown
        // positive verb is carried out as the primary verb and answered
        // OLEOBJ_S_INVALIDVERB, an unknown negative one is ignored and answered
        // E_NOTIMPL. Answering S_OK for both (what this did) told a container
        // the verb it asked for had been carried out (finding 57).
        if (verb > 0) {
            HRESULT hr = ActivateInPlace();
            if (SUCCEEDED(hr) && m_hwnd && !m_uiActive) make_ui_active();
            return OLEOBJ_S_INVALIDVERB;
        }
        return E_NOTIMPL;
    }
    STDMETHODIMP EnumVerbs(IEnumOLEVERB **) { return E_NOTIMPL; }
    STDMETHODIMP Update() { note("Update"); Invalidate(); return S_OK; }
    STDMETHODIMP IsUpToDate() { return S_OK; }
    STDMETHODIMP GetUserClassID(CLSID *clsid) { if (!clsid) return E_POINTER; *clsid = CLSID_GeoBoard; return S_OK; }
    STDMETHODIMP GetUserType(DWORD form, LPOLESTR *type) {
        if (!type) return E_POINTER;
        *type = NULL;
        // The three USERCLASSTYPE forms name the same class for three different
        // places in the user interface: the full name in the Insert Object
        // list, the short one (at most 15 characters) in popup menus and the
        // Links dialog, the application name in result text. Answering the
        // class name for every form told a menu and a dialog the same thing
        // (finding 81). The default handler keys the registry by the CLSID and
        // the form and falls back to the lowest-numbered entry (the full name)
        // when the form does not match, so an unknown form gets the full name.
        const wchar_t *name = L"GeoBoard Control";
        if (form == USERCLASSTYPE_SHORT || form == USERCLASSTYPE_APPNAME) name = L"GeoBoard";
        size_t n = (wcslen(name) + 1) * sizeof(wchar_t);
        *type = (LPOLESTR)CoTaskMemAlloc(n);
        if (!*type) return E_OUTOFMEMORY;
        memcpy(*type, name, n);
        return S_OK;
    }
    STDMETHODIMP SetExtent(DWORD aspect, SIZEL *size) {
        if (size) {
            char buf[80];
            sprintf(buf, "SetExtent cx=%ld cy=%ld", (long)size->cx, (long)size->cy);
            note(buf);
        }
        if (!size) return E_POINTER;
        // The control has one presentation, so only DVASPECT_CONTENT has a
        // size; the OLE contract says the other aspects are refused with
        // DV_E_DVASPECT rather than silently accepted (selftest checks it).
        if (aspect != DVASPECT_CONTENT) return DV_E_DVASPECT;
        if (size->cx <= 0 || size->cy <= 0) return E_INVALIDARG;
        m_extent = *size;
        if (m_hwnd) {
            int w = 0, h = 0;
            pixel_size(&w, &h);
            SetWindowPos(m_hwnd, NULL, 0, 0, w, h, SWP_NOMOVE | SWP_NOZORDER);
        }
        Invalidate();
        return S_OK;
    }
    STDMETHODIMP GetExtent(DWORD aspect, SIZEL *size) {
        note("GetExtent");
        if (!size) return E_POINTER;
        if (aspect != DVASPECT_CONTENT) return DV_E_DVASPECT;
        *size = m_extent;
        return S_OK;
    }
    STDMETHODIMP Advise(IAdviseSink *sink, DWORD *cookie) {
        if (!cookie) return E_POINTER;
        *cookie = 0;
        if (!sink) return E_POINTER;
        // The object-level advisory connection (OnSave, OnClose): the container
        // registers its sink here and is told when the object is saved or
        // closed (finding 59). Before, Advise answered E_NOTIMPL and a
        // container that registered its advise sink never heard either. The
        // connections are kept here instead of in CreateOleAdviseHolder because
        // the Windows holder answers E_NOTIMPL to EnumAdvise, which the
        // container uses to find what it still has to release.
        if (m_oleAdvN >= kMaxOleAdvise) return E_OUTOFMEMORY;
        DWORD token = m_oleAdvNext++;
        if (m_oleAdvNext == 0) m_oleAdvNext = 1;
        sink->AddRef();
        m_oleAdv[m_oleAdvN].sink = sink;
        m_oleAdv[m_oleAdvN].cookie = token;
        ++m_oleAdvN;
        *cookie = token;
        return S_OK;
    }
    STDMETHODIMP Unadvise(DWORD cookie) {
        for (int i = 0; i < m_oleAdvN; i++) {
            if (m_oleAdv[i].cookie != cookie) continue;
            m_oleAdv[i].sink->Release();
            for (int j = i + 1; j < m_oleAdvN; j++) m_oleAdv[j - 1] = m_oleAdv[j];
            --m_oleAdvN;
            return S_OK;
        }
        return OLE_E_NOCONNECTION;
    }
    STDMETHODIMP EnumAdvise(IEnumSTATDATA **out) {
        if (!out) return E_POINTER;
        *out = NULL;
        // The contract asks for a NULL enumerator when there is no connection
        // (not for an error); S_OK then tells the container there is nothing
        // to release.
        if (m_oleAdvN == 0) return S_OK;
        STATDATA data[kMaxOleAdvise];
        ZeroMemory(data, sizeof data);
        for (int i = 0; i < m_oleAdvN; i++) {
            data[i].pAdvSink = m_oleAdv[i].sink;
            data[i].dwConnection = m_oleAdv[i].cookie;
        }
        CtlAdviseEnum *e = new (std::nothrow) CtlAdviseEnum();
        if (!e) return E_OUTOFMEMORY;
        e->Set(data, m_oleAdvN);
        *out = e;
        return S_OK;
    }
    // Tell every object-level advise sink the object was saved (OnSave) or
    // closed (OnClose). A snapshot holds each sink for the call: a sink may
    // Unadvise from inside its notification, or release the control. Closing
    // ends the connections, as the OLE advise holder does.
    void notify_ole(int close) {
        IAdviseSink *list[kMaxOleAdvise];
        int n = m_oleAdvN;
        for (int i = 0; i < n; i++) {
            list[i] = m_oleAdv[i].sink;
            list[i]->AddRef();
        }
        if (close) {
            for (int i = 0; i < m_oleAdvN; i++) m_oleAdv[i].sink->Release();
            m_oleAdvN = 0;
        }
        for (int i = 0; i < n; i++) {
            if (close) list[i]->OnClose();
            else list[i]->OnSave();
            list[i]->Release();
        }
    }
    // The three "standard" OLEMISC flags for this control:
    // RECOMPOSEONRESIZE | INSIDEOUT | ACTIVATEWHENVISIBLE | SETCLIENTSITEFIRST.
    static const DWORD kMiscStatus = OLEMISC_RECOMPOSEONRESIZE | OLEMISC_INSIDEOUT |
                                     OLEMISC_ACTIVATEWHENVISIBLE | OLEMISC_SETCLIENTSITEFIRST;
    STDMETHODIMP GetMiscStatus(DWORD aspect, DWORD *status) {
        note("GetMiscStatus");
        if (!status) return E_POINTER;
        *status = aspect == DVASPECT_CONTENT ? kMiscStatus : 0;
        return S_OK;
    }
    STDMETHODIMP SetColorScheme(LOGPALETTE *) { return E_NOTIMPL; }

    // IOleControl: no mnemonics, no ambient-property behaviour yet.
    STDMETHODIMP GetControlInfo(CONTROLINFO *info) {
        if (!info) return E_POINTER;
        info->cb = sizeof(CONTROLINFO);
        info->hAccel = NULL;
        info->cAccel = 0;
        info->dwFlags = 0;
        return S_OK;
    }
    STDMETHODIMP OnMnemonic(MSG *) { return S_FALSE; }   // the control has no mnemonics
    STDMETHODIMP OnAmbientPropertyChange(DISPID) { return S_OK; }
    STDMETHODIMP FreezeEvents(BOOL freeze) {
        // IOleControl::FreezeEvents: while the container is initializing (or
        // otherwise busy) the control must not fire its events; the calls nest.
        if (freeze) ++m_frozen;
        else if (m_frozen > 0) --m_frozen;
        return S_OK;
    }

    // IDispatch: the free points are read/write doubles (A_X ... D_Y), E and the
    // radius are read-only, and Reset() restores the starting construction.
    ITypeInfo *type_info() {
        if (m_typeInfo) return m_typeInfo;
        ITypeLib *lib = NULL;
        HRESULT hr = LoadRegTypeLib(LIBID_GeoBoardLib, 1, 0, LOCALE_USER_DEFAULT, &lib);
        if (FAILED(hr) || !lib) {
            // Fall back to the type library embedded in this DLL (resource id 1).
            char path[MAX_PATH];
            if (GetModuleFileNameA(g_hinst, path, MAX_PATH)) {
                wchar_t wpath[MAX_PATH];
                MultiByteToWideChar(CP_ACP, 0, path, -1, wpath, MAX_PATH);
                LoadTypeLib(wpath, &lib);
            }
        }
        if (lib) {
            lib->GetTypeInfoOfGuid(IID_IGeoBoard, &m_typeInfo);
            lib->Release();
        }
        return m_typeInfo;
    }
    double coord_value(int id) const {
        if (id == DISPID_VIEW_CX) return m_view.cx;
        if (id == DISPID_VIEW_CY) return m_view.cy;
        if (id == DISPID_ZOOM) return m_view.zoom;
        const Pt p[4] = { m_board.A, m_board.B, m_board.C, m_board.D };
        if (id >= DISPID_A_X && id <= DISPID_D_Y) {
            const Pt &q = p[(id - DISPID_A_X) / 2];
            return ((id - DISPID_A_X) % 2 == 0) ? q.x : q.y;
        }
        if (id == DISPID_E_X || id == DISPID_E_Y) {
            Pt e;
            if (!line_circle(m_board, &e)) return NAN;
            return id == DISPID_E_X ? e.x : e.y;
        }
        // The second intersection (0.64.0): NaN unless the line is a secant, so
        // a script asks HasSecondIntersection first, as it does for E.
        if (id == DISPID_F_X || id == DISPID_F_Y) {
            Pt e, f;
            if (line_circle_both(m_board, &e, &f) < 2) return NAN;
            return id == DISPID_F_X ? f.x : f.y;
        }
        if (id == DISPID_RADIUS) return circle_radius(m_board);
        if (id == DISPID_SNAP) return m_snap;
        return 0.0;
    }
    // Change the view; false when the value is not usable (not finite, or a
    // zoom outside [kZoomMin, kZoomMax]). The view is redrawn and the client
    // is told, exactly as after a drag.
    bool set_view_value(int id, double v) {
        if (!_finite(v)) return false;
        if (id == DISPID_ZOOM) {
            if (v < kZoomMin || v > kZoomMax) return false;
            if (v == m_view.zoom) return true;   // nothing changed: no undo, no event
            cancel_gesture();
            push_undo();
            m_view.zoom = v;
        } else if (id == DISPID_VIEW_CX) {
            // The centre is bounded like a coordinate (finding 56): far beyond
            // any board the doubling of a pan step is below the precision of
            // the double, so Ctrl+arrows and the middle drag would move the
            // view by nothing at all, and the board is off screen anyway.
            if (!coord_usable(v)) return false;
            if (v == m_view.cx) return true;
            cancel_gesture();
            push_undo();
            m_view.cx = v;
        } else if (id == DISPID_VIEW_CY) {
            if (!coord_usable(v)) return false;
            if (v == m_view.cy) return true;
            cancel_gesture();
            push_undo();
            m_view.cy = v;
        } else {
            return false;
        }
        changed_view();
        return true;
    }
    // The whole view in one call (SetView, id 106): the centre and the zoom are
    // checked first and written together, so a refused value leaves the view as
    // it was, and the change is one undo step and one Change("view") where
    // three property puts would leave three of each. A view that is already
    // the one asked for is no change at all (as each single put is).
    bool set_view(double cx, double cy, double zoom) {
        if (!coord_usable(cx) || !coord_usable(cy)) return false;
        if (!(zoom >= kZoomMin && zoom <= kZoomMax)) return false;
        if (cx == m_view.cx && cy == m_view.cy && zoom == m_view.zoom) return true;
        cancel_gesture();
        push_undo();
        m_view.cx = cx;
        m_view.cy = cy;
        m_view.zoom = zoom;
        changed_view();
        return true;
    }
    // Grid step from automation: 0 turns snapping off, a value in
    // [kSnapMin, kSnapMax] rounds dragged and nudged points to it.
    bool set_snap_value(double v) {
        if (!snap_usable(v)) return false;
        if (v == m_snap) return true;
        cancel_gesture();
        push_undo();
        m_snap = v;
        changed_view();
        return true;
    }
    // Keyboard pan: the view moves by a tenth of what it shows (a fifth with
    // Shift) in the direction of the key, so a show can be looked around
    // without a middle button. One undo step, one Change("view").
    bool pan_view(double dx, double dy) {
        double nx = clamped_center(m_view.cx + dx * (kViewW / m_view.zoom));
        double ny = clamped_center(m_view.cy + dy * (kViewH / m_view.zoom));
        if (nx == m_view.cx && ny == m_view.cy) return false;
        cancel_gesture();
        push_undo();
        m_view.cx = nx;
        m_view.cy = ny;
        changed_view();
        return true;
    }

    // Undo. Every change to the construction, the view or the grid saves the
    // state it replaces (one snapshot per gesture: a drag saves once, when it
    // first moves a point). Ctrl+Z and the Undo automation method pop one.
    // Redo (0.42.0) keeps the states Undo popped, so Ctrl+Y or Redo walks
    // forward again until a new change discards that history.
    struct Snapshot {
        Board b;
        ViewState v;
        double snap;
    };
    void push_snap(Snapshot *stack, int &n) {
        if (n == kUndoDepth) {
            memmove(&stack[0], &stack[1], sizeof(Snapshot) * (kUndoDepth - 1));
            --n;
        }
        stack[n].b = m_board;
        stack[n].v = m_view;
        stack[n].snap = m_snap;
        ++n;
    }
    void push_undo() {
        // A new change replaces the future: what Redo could have restored no
        // longer follows from the state the change makes.
        m_redoN = 0;
        push_snap(m_undo, m_undoN);
    }
    // A gesture in progress ends when the state it was changing is replaced
    // from elsewhere (Undo, Reset, a load): the snapshot the drag/pan pushed is
    // gone with the change, so carrying on would write a drag that can no
    // longer be undone and would end with a Change("drag") for a change that
    // was already taken back (finding 62). The mouse may still be down; its
    // release then sees no gesture.
    void cancel_gesture() {
        if (m_drag >= 0) {
            m_drag = -1;
            m_dragPushed = false;
            if (m_hwnd && GetCapture() == m_hwnd) ReleaseCapture();
        }
        if (m_pan) {
            m_pan = 0;
            m_panPushed = false;
            if (m_hwnd && GetCapture() == m_hwnd) ReleaseCapture();
        }
    }
    bool pop_undo() {
        cancel_gesture();
        if (m_undoN <= 0) return false;
        // The state Undo is about to replace is the one Redo puts back, and
        // the undo snapshot is used up.
        push_snap(m_redo, m_redoN);
        --m_undoN;
        m_board = m_undo[m_undoN].b;
        m_view = m_undo[m_undoN].v;
        m_snap = m_undo[m_undoN].snap;
        m_dirty = TRUE;
        Invalidate();
        notify_view_change();
        fire_change("undo");
        return true;
    }
    // Redo: the inverse of pop_undo. The state it replaces goes back on the
    // undo stack (without discarding the rest of the redo history), and the
    // newest redo snapshot is restored.
    bool redo() {
        cancel_gesture();
        if (m_redoN <= 0) return false;
        push_snap(m_undo, m_undoN);
        --m_redoN;
        m_board = m_redo[m_redoN].b;
        m_view = m_redo[m_redoN].v;
        m_snap = m_redo[m_redoN].snap;
        m_dirty = TRUE;
        Invalidate();
        notify_view_change();
        fire_change("redo");
        return true;
    }
    // Frame the construction: the circle at A through B and the four free
    // points (E too, while the line through C and D meets the circle) are all
    // inside the view with a tenth of the box to spare. The line itself is
    // infinite, so it is not framed; the four points that define it are. One
    // undo step and one Change("view"), and a view that already frames it is
    // no change at all.
    void fit_view() {
        cancel_gesture();
        double r = circle_radius(m_board);
        double x0 = m_board.A.x - r, x1 = m_board.A.x + r;
        double y0 = m_board.A.y - r, y1 = m_board.A.y + r;
        const Pt pts[4] = { m_board.A, m_board.B, m_board.C, m_board.D };
        for (int i = 0; i < 4; i++) {
            if (pts[i].x < x0) x0 = pts[i].x;
            if (pts[i].x > x1) x1 = pts[i].x;
            if (pts[i].y < y0) y0 = pts[i].y;
            if (pts[i].y > y1) y1 = pts[i].y;
        }
        Pt e;
        if (line_circle(m_board, &e)) {
            if (e.x < x0) x0 = e.x;
            if (e.x > x1) x1 = e.x;
            if (e.y < y0) y0 = e.y;
            if (e.y > y1) y1 = e.y;
        }
        double w = x1 - x0, h = y1 - y0;
        // A degenerate construction (every point in one place) would ask for an
        // infinite zoom: two units across is the smallest box that is framed.
        if (w < 2) w = 2;
        if (h < 2) h = 2;
        double zoom = kZoomMin;
        double zx = kViewW / (w * 1.2), zy = kViewH / (h * 1.2);
        zoom = zx < zy ? zx : zy;
        if (zoom > kZoomMax) zoom = kZoomMax;
        if (zoom < kZoomMin) zoom = kZoomMin;
        double cx = (x0 + x1) / 2, cy = (y0 + y1) / 2;
        if (cx == m_view.cx && cy == m_view.cy && zoom == m_view.zoom) return;
        push_undo();
        m_view.cx = cx;
        m_view.cy = cy;
        m_view.zoom = zoom;
        changed_view();
    }
    void changed_view() {
        m_dirty = TRUE;
        Invalidate();
        notify_view_change();
        fire_change("view");
    }
    // Zoom about a pixel of the client area: the world point under the cursor
    // stays under the cursor.
    void zoom_about(int w, int h, int x, int y, double zoom) {
        if (zoom < kZoomMin) zoom = kZoomMin;
        if (zoom > kZoomMax) zoom = kZoomMax;
        if (zoom == m_view.zoom) return;
        cancel_gesture();
        push_undo();
        Pt anchor = view_to_world(make_view(w, h, m_view), x, y);
        double s = view_scale(w, h, zoom);
        double halfw = kViewW / (2 * zoom), halfh = kViewH / (2 * zoom);
        double offx = (w - 2 * halfw * s) / 2, offy = (h - 2 * halfh * s) / 2;
        m_view.zoom = zoom;
        m_view.cx = clamped_center(anchor.x + halfw - (x - offx) / s);
        m_view.cy = clamped_center(anchor.y - halfh + (y - offy) / s);
        changed_view();
    }
    // A change that leaves the state as it was is no change: no undo step, no
    // dirty flag on the slide and no Change event. A host that writes the value
    // it has just read must not make PowerPoint ask to save the deck.
    void reset_view() {
        cancel_gesture();
        if (m_view.cx == kViewDefaultCx && m_view.cy == kViewDefaultCy && m_view.zoom == kViewDefaultZoom)
            return;
        push_undo();
        m_view.cx = kViewDefaultCx;
        m_view.cy = kViewDefaultCy;
        m_view.zoom = kViewDefaultZoom;
        changed_view();
    }
    // Arrow keys move the point selected with a click (or Tab) by a step in
    // world units. It goes through the same notification as an automation put,
    // so the slide and any client see the moved point.
    bool nudge_sel(double dx, double dy) {
        Pt *p[4] = { &m_board.A, &m_board.B, &m_board.C, &m_board.D };
        if (m_sel < 0 || m_sel > 3) return false;
        Pt next;
        next.x = clamped_coord(snap_coord(p[m_sel]->x + dx, m_snap));
        next.y = clamped_coord(snap_coord(p[m_sel]->y + dy, m_snap));
        // With a grid on, a point already on a grid line can move by a grid
        // step to itself (a point off the line is snapped first). The key was
        // used (it must not turn the slide), but nothing changed: no undo step
        // and no event.
        if (same_point(*p[m_sel], next)) return true;
        cancel_gesture();
        push_undo();
        *p[m_sel] = next;
        m_dirty = TRUE;
        Invalidate();
        notify_view_change();
        fire_change("point");
        return true;
    }
    void set_coord_value(int id, double v) {
        Pt *p[4] = { &m_board.A, &m_board.B, &m_board.C, &m_board.D };
        if (id < DISPID_A_X || id > DISPID_D_Y) return;
        Pt *q = p[(id - DISPID_A_X) / 2];
        double *field = ((id - DISPID_A_X) % 2 == 0) ? &q->x : &q->y;
        if (*field == v) return;
        cancel_gesture();
        push_undo();
        *field = v;
        m_dirty = TRUE;
        Invalidate();
        notify_view_change();
        fire_change("point");
    }
    // Move one free point (0 = A .. 3 = D) to (x, y) as one change: one undo
    // step and one Change("point") event, where two property puts leave two of
    // each and can leave a half-moved point when the second value is refused.
    // Returns false for an index outside 0..3 or a coordinate the board cannot
    // keep finite; both values are checked before anything is written.
    bool set_point(int index, double x, double y) {
        if (index < 0 || index > 3) return false;
        if (!coord_usable(x) || !coord_usable(y)) return false;
        Pt *p[4] = { &m_board.A, &m_board.B, &m_board.C, &m_board.D };
        Pt next;
        next.x = x;
        next.y = y;
        if (same_point(*p[index], next)) return true;   // nothing changed: no undo, no event
        cancel_gesture();
        push_undo();
        *p[index] = next;
        m_dirty = TRUE;
        Invalidate();
        notify_view_change();
        fire_change("point");
        return true;
    }
    void reset_board() {
        cancel_gesture();
        if (same_board(m_board, Board())) return;
        push_undo();
        m_board = Board();
        m_dirty = TRUE;
        Invalidate();
        notify_view_change();
        fire_change("reset");
    }
    // The keys the control itself acts on: arrows (with a selected point),
    // Ctrl+arrows (pan the view), Tab (picks a point when nothing is
    // selected), +/-, 0, R, G, Esc (a selection) and Ctrl+Z (with something to
    // undo). True when the key was used, false when it belongs to the host.
    bool key_command(WPARAM vk) {
        // With a grid on, an arrow press moves the selected point by one grid
        // step (two with Shift) so it lands on the next grid line; otherwise
        // the free step is 0.1 units and 0.5 with Shift.
        bool shift = (GetKeyState(VK_SHIFT) & 0x8000) != 0;
        double step = m_snap > 0 ? m_snap * (shift ? 2 : 1) : (shift ? 0.5 : 0.1);
        // Ctrl+Z undoes the last change, as long as there is one: with an empty
        // stack the key belongs to the host again.
        if ((GetKeyState(VK_CONTROL) & 0x8000) && !shift && (vk == 'Z' || vk == 'z'))
            return pop_undo();
        // Ctrl+Y and Ctrl+Shift+Z undo the undo (redo), again only while there
        // is something to redo; otherwise the key goes back to the host.
        if ((GetKeyState(VK_CONTROL) & 0x8000) &&
            ((!shift && (vk == 'Y' || vk == 'y')) || (shift && (vk == 'Z' || vk == 'z'))))
            return redo();
        // Ctrl+arrow pans the view (Shift for a larger step). It does not need
        // a selection: panning is looking around, not moving a point.
        if (GetKeyState(VK_CONTROL) & 0x8000) {
            double pan = shift ? 0.2 : 0.1;
            switch (vk) {
            case VK_LEFT:  pan_view(-pan, 0); return true;
            case VK_RIGHT: pan_view(pan, 0); return true;
            case VK_UP:    pan_view(0, pan); return true;
            case VK_DOWN:  pan_view(0, -pan); return true;
            }
        }
        // A modifier the control does not use means the key belongs to the
        // host. TranslateAccelerator is called before the host's own message
        // loop sees the key, so taking Ctrl+F, Ctrl+R, Alt+F, Ctrl+0 and the
        // like for this control's F/R/0 made the host's accelerators vanish
        // (finding 60).
        if ((GetKeyState(VK_CONTROL) & 0x8000) || (GetKeyState(VK_MENU) & 0x8000))
            return false;
        switch (vk) {
        case VK_LEFT:
        case VK_RIGHT:
        case VK_UP:
        case VK_DOWN:
            if (m_sel < 0) return false;
            nudge_sel(vk == VK_LEFT ? -step : vk == VK_RIGHT ? step : 0,
                      vk == VK_UP ? step : vk == VK_DOWN ? -step : 0);
            return true;
        case VK_TAB:
            m_sel = shift ? (m_sel <= 0 ? 3 : m_sel - 1) : (m_sel + 1) % 4;
            InvalidateRect(m_hwnd, NULL, FALSE);
            return true;
        // View and reset from the keyboard, so a slide show needs no mouse.
        case VK_OEM_PLUS:
        case VK_ADD: {
            int cw = 560, ch = 360;
            client_size(&cw, &ch);
            zoom_about(cw, ch, cw / 2, ch / 2, m_view.zoom * 1.2);
            return true;
        }
        case VK_OEM_MINUS:
        case VK_SUBTRACT: {
            int cw = 560, ch = 360;
            client_size(&cw, &ch);
            zoom_about(cw, ch, cw / 2, ch / 2, m_view.zoom / 1.2);
            return true;
        }
        case '0':
            reset_view();
            return true;
        // F frames the construction again: a show that zoomed or panned away
        // from it can come back without a script.
        case 'F':
            fit_view();
            return true;
        case 'R':
            reset_board();
            m_sel = -1;
            release_focus();
            InvalidateRect(m_hwnd, NULL, FALSE);
            return true;
        // G turns the 0.5 grid on and off, so a show can be presented without
        // scripting: drags and the arrow keys then land on grid lines.
        case 'G':
            set_snap_value(m_snap > 0 ? 0.0 : kSnapToggle);
            return true;
        case VK_ESCAPE:
            if (m_sel < 0) return false;
            m_sel = -1;
            release_focus();
            InvalidateRect(m_hwnd, NULL, FALSE);
            return true;
        }
        return false;
    }
    STDMETHODIMP GetTypeInfoCount(UINT *count) {
        note("GetTypeInfoCount");
        if (!count) return E_POINTER;
        *count = 1;
        return S_OK;
    }
    STDMETHODIMP GetTypeInfo(UINT index, LCID, ITypeInfo **info) {
        note("GetTypeInfo");
        if (!info) return E_POINTER;
        *info = NULL;
        if (index != 0) return DISP_E_BADINDEX;
        ITypeInfo *ti = type_info();
        if (!ti) return E_FAIL;
        *info = ti;
        ti->AddRef();
        return S_OK;
    }
    STDMETHODIMP GetIDsOfNames(REFIID riid, LPOLESTR *names, UINT count, LCID, DISPID *ids) {
        note("GetIDsOfNames");
        // riid is reserved and must be IID_NULL in both IDispatch lookups
        // (finding 84): the control answered any other interface identifier as
        // if it were the right one, where the contract's answer is
        // DISP_E_UNKNOWNINTERFACE.
        if (!IsEqualIID(riid, IID_NULL)) return DISP_E_UNKNOWNINTERFACE;
        // The arguments are checked against the IDispatch contract (finding
        // 77). A count of zero and a null name in the array are invalid
        // arguments: E_INVALIDARG and nothing written, instead of E_POINTER
        // for the zero count and E_OUTOFMEMORY - "the machine is out of
        // memory" - for a null name, which is what DispGetIDsOfNames answered.
        // A null array pointer is still E_POINTER.
        if (!names || !ids) return E_POINTER;
        if (count == 0) return E_INVALIDARG;
        for (UINT i = 0; i < count; i++)
            if (!names[i]) return E_INVALIDARG;
        ITypeInfo *ti = type_info();
        if (!ti) return E_FAIL;
        return DispGetIDsOfNames(ti, names, count, ids);
    }
    STDMETHODIMP Invoke(DISPID id, REFIID riid, LCID, WORD flags, DISPPARAMS *dp, VARIANT *result,
                        EXCEPINFO *, UINT *) {
        {
            char buf[64];
            sprintf(buf, "Invoke dispid=%ld flags=0x%X", (long)id, (unsigned)flags);
            note(buf);
        }
        // riid must be IID_NULL; any other identifier is DISP_E_UNKNOWNINTERFACE
        // (finding 84), before any work is done.
        if (!IsEqualIID(riid, IID_NULL)) return DISP_E_UNKNOWNINTERFACE;
        // The flags say what kind of call this is (finding 82): with none of
        // the four bits there is no call to make, and DISPATCH_PROPERTYPUTREF
        // is a reference assignment, valid only for a property that takes an
        // object reference. Every property here is a VT_R8 value, so a putref
        // names something the object does not have.
        if (!(flags & (DISPATCH_METHOD | DISPATCH_PROPERTYGET | DISPATCH_PROPERTYPUT |
                       DISPATCH_PROPERTYPUTREF)))
            return E_INVALIDARG;
        if (flags & DISPATCH_PROPERTYPUTREF) return DISP_E_MEMBERNOTFOUND;
        // Named arguments (finding 88): every member is positional and the one
        // named argument this IDispatch knows is the DISPID_PROPERTYPUT entry a
        // property put carries. Any other named argument was ignored: a read
        // carrying a name answered the value and a method carrying one ran.
        // The contract's answer for an implementation without named arguments
        // is DISP_E_NONAMEDARGS; a bare put (no named argument at all) is still
        // taken, since a minimal host may not fill the put entry in.
        if (dp && dp->cNamedArgs > 0) {
            bool putForm = (flags & DISPATCH_PROPERTYPUT) && dp->cNamedArgs == 1 &&
                           dp->rgdispidNamedArgs &&
                           dp->rgdispidNamedArgs[0] == DISPID_PROPERTYPUT;
            if (!putForm) return DISP_E_NONAMEDARGS;
        }
        if (flags & DISPATCH_METHOD) {
            // A method called with arguments it does not take is a wrong call
            // and is refused (finding 74): answering S_OK after doing the work
            // hid the mistake (VBScript's `b.Undo 5` used to undo).
            const bool noargs = id == DISPID_RESET || id == DISPID_RESET_VIEW ||
                                id == DISPID_UNDO || id == DISPID_REDO || id == DISPID_FIT_VIEW;
            if (noargs && dp && dp->cArgs != 0) return DISP_E_BADPARAMCOUNT;
            if (id == DISPID_RESET) {
                reset_board();
                if (result) VariantInit(result);
                return S_OK;
            }
            if (id == DISPID_RESET_VIEW) {
                reset_view();
                if (result) VariantInit(result);
                return S_OK;
            }
            if (id == DISPID_UNDO) {
                bool undone = pop_undo();
                if (result) VariantInit(result);
                return undone ? S_OK : S_FALSE;
            }
            if (id == DISPID_REDO) {
                if (result) VariantInit(result);
                return redo() ? S_OK : S_FALSE;
            }
            if (id == DISPID_FIT_VIEW) {
                fit_view();
                if (result) VariantInit(result);
                return S_OK;
            }
            if (id == DISPID_SET_POINT) {
                // SetPoint(index, x, y): IDispatch hands the arguments in
                // reverse order, so rgvarg[2] is the index, [1] x and [0] y.
                if (!dp || dp->cArgs != 3 || !dp->rgvarg) return DISP_E_BADPARAMCOUNT;
                VARIANT vi, vx, vy;
                VariantInit(&vi);
                VariantInit(&vx);
                VariantInit(&vy);
                HRESULT h1 = VariantChangeType(&vi, &dp->rgvarg[2], 0, VT_I4);
                HRESULT h2 = h1 == S_OK ? VariantChangeType(&vx, &dp->rgvarg[1], 0, VT_R8) : h1;
                HRESULT h3 = h2 == S_OK ? VariantChangeType(&vy, &dp->rgvarg[0], 0, VT_R8) : h2;
                bool ok = false;
                if (h3 == S_OK) ok = set_point((int)vi.lVal, vx.dblVal, vy.dblVal);
                VariantClear(&vi);
                VariantClear(&vx);
                VariantClear(&vy);
                if (h3 != S_OK) return DISP_E_BADPARAMCOUNT;
                if (!ok) return DISP_E_BADPARAMCOUNT;
                if (result) VariantInit(result);
                return S_OK;
            }
            if (id == DISPID_SET_VIEW) {
                // SetView(cx, cy, zoom): IDispatch hands the arguments in
                // reverse order, so rgvarg[2] is cx, [1] cy and [0] zoom.
                if (!dp || dp->cArgs != 3 || !dp->rgvarg) return DISP_E_BADPARAMCOUNT;
                VARIANT vx, vy, vz;
                VariantInit(&vx);
                VariantInit(&vy);
                VariantInit(&vz);
                HRESULT h1 = VariantChangeType(&vx, &dp->rgvarg[2], 0, VT_R8);
                HRESULT h2 = h1 == S_OK ? VariantChangeType(&vy, &dp->rgvarg[1], 0, VT_R8) : h1;
                HRESULT h3 = h2 == S_OK ? VariantChangeType(&vz, &dp->rgvarg[0], 0, VT_R8) : h2;
                bool ok = false;
                if (h3 == S_OK) ok = set_view(vx.dblVal, vy.dblVal, vz.dblVal);
                VariantClear(&vx);
                VariantClear(&vy);
                VariantClear(&vz);
                if (h3 != S_OK) return DISP_E_BADPARAMCOUNT;
                if (!ok) return DISP_E_BADPARAMCOUNT;
                if (result) VariantInit(result);
                return S_OK;
            }
        }
        if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
            bool point = id >= DISPID_A_X && id <= DISPID_D_Y;
            bool view = id >= DISPID_VIEW_CX && id <= DISPID_ZOOM;
            if (!point && !view && id != DISPID_SNAP) return DISP_E_MEMBERNOTFOUND;
            if (!dp || dp->cArgs != 1 || !dp->rgvarg) return DISP_E_BADPARAMCOUNT;
            VARIANT val;
            VariantInit(&val);
            HRESULT hr = VariantChangeType(&val, &dp->rgvarg[0], 0, VT_R8);
            if (FAILED(hr)) return hr;
            double v = val.dblVal;
            VariantClear(&val);
            if (!_finite(v)) return DISP_E_BADPARAMCOUNT;
            if (point) {
                // Same bound as the interface: a magnitude the construction
                // cannot keep finite is refused, not stored (finding 51).
                if (!coord_usable(v)) return DISP_E_BADPARAMCOUNT;
                set_coord_value((int)id, v);
            } else if (id == DISPID_SNAP) {
                if (!set_snap_value(v)) return DISP_E_BADPARAMCOUNT;
            } else if (!set_view_value((int)id, v)) {
                return DISP_E_BADPARAMCOUNT;
            }
            return S_OK;
        }
        // The property gets take no argument either (finding 74).
        if (dp && dp->cArgs != 0) return DISP_E_BADPARAMCOUNT;
        // DISPATCH_METHOD alone is a method call: the method branch above has
        // already answered every real method, so whatever is left is a
        // property called as a method, which no member of that name has
        // (finding 82). METHOD together with PROPERTYGET is the documented
        // form for a property and falls through to the get below.
        if ((flags & DISPATCH_METHOD) && !(flags & DISPATCH_PROPERTYGET))
            return DISP_E_MEMBERNOTFOUND;
        if (id == DISPID_CAN_UNDO) {
            if (result) {
                VariantInit(result);
                result->vt = VT_BOOL;
                result->boolVal = m_undoN > 0 ? VARIANT_TRUE : VARIANT_FALSE;
            }
            return S_OK;
        }
        if (id == DISPID_CAN_REDO) {
            if (result) {
                VariantInit(result);
                result->vt = VT_BOOL;
                result->boolVal = m_redoN > 0 ? VARIANT_TRUE : VARIANT_FALSE;
            }
            return S_OK;
        }
        if (id == DISPID_HAS_INTERSECTION) {
            if (result) {
                VARIANT_BOOL b = VARIANT_FALSE;
                get_HasIntersection(&b);
                VariantInit(result);
                result->vt = VT_BOOL;
                result->boolVal = b;
            }
            return S_OK;
        }
        if (id == DISPID_HAS_SECOND_INTERSECTION) {
            if (result) {
                VARIANT_BOOL b = VARIANT_FALSE;
                get_HasSecondIntersection(&b);
                VariantInit(result);
                result->vt = VT_BOOL;
                result->boolVal = b;
            }
            return S_OK;
        }
        if ((id >= DISPID_A_X && id <= DISPID_ZOOM) || id == DISPID_SNAP ||
            id == DISPID_F_X || id == DISPID_F_Y) {
            if (result) {
                VariantInit(result);
                result->vt = VT_R8;
                result->dblVal = coord_value((int)id);
            }
            return S_OK;
        }
        return DISP_E_MEMBERNOTFOUND;
    }

    // IGeoBoard (dual interface): the same values Invoke serves, called directly.
    HRESULT get_value(int id, double *value) {
        if (!value) return E_POINTER;
        *value = coord_value(id);
        return S_OK;
    }
    HRESULT put_value(int id, double value) {
        // A coordinate from automation is checked like a loaded one: NaN,
        // infinite, or a magnitude that would overflow the derived values is
        // refused. The interface answers E_INVALIDARG, which is what the
        // documented contract says (put_Zoom and put_Snap answer the same);
        // IDispatch maps the same refusal to DISP_E_BADPARAMCOUNT.
        if (!coord_usable(value)) return E_INVALIDARG;
        set_coord_value(id, value);
        return S_OK;
    }
    STDMETHODIMP get_A_X(double *v) { return get_value(DISPID_A_X, v); }
    STDMETHODIMP put_A_X(double v) { return put_value(DISPID_A_X, v); }
    STDMETHODIMP get_A_Y(double *v) { return get_value(DISPID_A_Y, v); }
    STDMETHODIMP put_A_Y(double v) { return put_value(DISPID_A_Y, v); }
    STDMETHODIMP get_B_X(double *v) { return get_value(DISPID_B_X, v); }
    STDMETHODIMP put_B_X(double v) { return put_value(DISPID_B_X, v); }
    STDMETHODIMP get_B_Y(double *v) { return get_value(DISPID_B_Y, v); }
    STDMETHODIMP put_B_Y(double v) { return put_value(DISPID_B_Y, v); }
    STDMETHODIMP get_C_X(double *v) { return get_value(DISPID_C_X, v); }
    STDMETHODIMP put_C_X(double v) { return put_value(DISPID_C_X, v); }
    STDMETHODIMP get_C_Y(double *v) { return get_value(DISPID_C_Y, v); }
    STDMETHODIMP put_C_Y(double v) { return put_value(DISPID_C_Y, v); }
    STDMETHODIMP get_D_X(double *v) { return get_value(DISPID_D_X, v); }
    STDMETHODIMP put_D_X(double v) { return put_value(DISPID_D_X, v); }
    STDMETHODIMP get_D_Y(double *v) { return get_value(DISPID_D_Y, v); }
    STDMETHODIMP put_D_Y(double v) { return put_value(DISPID_D_Y, v); }
    STDMETHODIMP get_E_X(double *v) { return get_value(DISPID_E_X, v); }
    STDMETHODIMP get_E_Y(double *v) { return get_value(DISPID_E_Y, v); }
    STDMETHODIMP get_Radius(double *v) { return get_value(DISPID_RADIUS, v); }
    STDMETHODIMP Reset(void) {
        reset_board();
        return S_OK;
    }
    STDMETHODIMP get_ViewCenterX(double *v) { return get_value(DISPID_VIEW_CX, v); }
    STDMETHODIMP put_ViewCenterX(double v) {
        return set_view_value(DISPID_VIEW_CX, v) ? S_OK : E_INVALIDARG;
    }
    STDMETHODIMP get_ViewCenterY(double *v) { return get_value(DISPID_VIEW_CY, v); }
    STDMETHODIMP put_ViewCenterY(double v) {
        return set_view_value(DISPID_VIEW_CY, v) ? S_OK : E_INVALIDARG;
    }
    STDMETHODIMP get_Zoom(double *v) { return get_value(DISPID_ZOOM, v); }
    STDMETHODIMP put_Zoom(double v) { return set_view_value(DISPID_ZOOM, v) ? S_OK : E_INVALIDARG; }
    STDMETHODIMP ResetView(void) {
        reset_view();
        return S_OK;
    }
    STDMETHODIMP get_Snap(double *v) { return get_value(DISPID_SNAP, v); }
    STDMETHODIMP put_Snap(double v) { return set_snap_value(v) ? S_OK : E_INVALIDARG; }
    STDMETHODIMP get_CanUndo(VARIANT_BOOL *v) {
        if (!v) return E_POINTER;
        *v = m_undoN > 0 ? VARIANT_TRUE : VARIANT_FALSE;
        return S_OK;
    }
    STDMETHODIMP Undo(void) { return pop_undo() ? S_OK : S_FALSE; }
    STDMETHODIMP get_CanRedo(VARIANT_BOOL *v) {
        if (!v) return E_POINTER;
        *v = m_redoN > 0 ? VARIANT_TRUE : VARIANT_FALSE;
        return S_OK;
    }
    STDMETHODIMP Redo(void) { return redo() ? S_OK : S_FALSE; }
    STDMETHODIMP FitView(void) {
        fit_view();
        return S_OK;
    }
    STDMETHODIMP SetPoint(long index, double x, double y) {
        return set_point((int)index, x, y) ? S_OK : E_INVALIDARG;
    }
    // Whether line CD meets the circle at A through B. E_X and E_Y read NaN
    // when it does not, so a script can ask this first instead of comparing
    // the coordinate with itself. Recomputed from the four free points; no
    // state of its own, so nothing to persist or undo.
    STDMETHODIMP get_HasIntersection(VARIANT_BOOL *v) {
        if (!v) return E_POINTER;
        Pt e;
        *v = line_circle(m_board, &e) ? VARIANT_TRUE : VARIANT_FALSE;
        return S_OK;
    }
    // The second intersection F (0.64.0): a secant meets the circle twice, a
    // tangent once. F_X and F_Y read NaN unless this is TRUE, and like E they
    // are derived from the four free points: nothing to persist or undo.
    STDMETHODIMP get_HasSecondIntersection(VARIANT_BOOL *v) {
        if (!v) return E_POINTER;
        *v = line_circle_both(m_board, NULL, NULL) >= 2 ? VARIANT_TRUE : VARIANT_FALSE;
        return S_OK;
    }
    STDMETHODIMP get_F_X(double *v) { return get_value(DISPID_F_X, v); }
    STDMETHODIMP get_F_Y(double *v) { return get_value(DISPID_F_Y, v); }
    // The view (centre and zoom) in one call: one undo step and one
    // Change("view"). A centre past the bound or a zoom outside [0.25, 8] is
    // E_INVALIDARG with the view left as it was.
    STDMETHODIMP SetView(double cx, double cy, double zoom) {
        return set_view(cx, cy, zoom) ? S_OK : E_INVALIDARG;
    }
    // ISpecifyPropertyPages: the control has one page of its own (the points,
    // the view and the grid step), so a property sheet shows those values
    // instead of an empty generic one.
    STDMETHODIMP GetPages(CAUUID *pages) {
        if (!pages) return E_POINTER;
        pages->cElems = 1;
        pages->pElems = (GUID *)CoTaskMemAlloc(sizeof(GUID));
        if (!pages->pElems) { pages->cElems = 0; return E_OUTOFMEMORY; }
        pages->pElems[0] = CLSID_GeoPropPage;
        return S_OK;
    }

    // IProvideClassInfo2: hosts that expose a control to automation ask for
    // the coclass type info (FindConnectionPoint / OLEFormat.Object use it).
    ITypeInfo *class_info() {
        if (m_classInfo) return m_classInfo;
        ITypeLib *lib = NULL;
        HRESULT hr = LoadRegTypeLib(LIBID_GeoBoardLib, 1, 0, LOCALE_USER_DEFAULT, &lib);
        if (FAILED(hr) || !lib) {
            char path[MAX_PATH];
            if (GetModuleFileNameA(g_hinst, path, MAX_PATH)) {
                wchar_t wpath[MAX_PATH];
                MultiByteToWideChar(CP_ACP, 0, path, -1, wpath, MAX_PATH);
                LoadTypeLib(wpath, &lib);
            }
        }
        if (lib) {
            lib->GetTypeInfoOfGuid(CLSID_GeoBoard, &m_classInfo);
            lib->Release();
        }
        return m_classInfo;
    }
    STDMETHODIMP GetClassInfo(ITypeInfo **info) {
        note("GetClassInfo");
        if (!info) return E_POINTER;
        *info = NULL;
        ITypeInfo *ti = class_info();
        if (!ti) return E_FAIL;
        *info = ti;
        ti->AddRef();
        return S_OK;
    }
    STDMETHODIMP GetGUID(DWORD kind, GUID *guid) {
        if (!guid) return E_POINTER;
        if (kind != GUIDKIND_DEFAULT_SOURCE_DISP_IID) return E_INVALIDARG;
        *guid = IID_IGeoBoardEvents;
        return S_OK;
    }

    // IConnectionPointContainer: one connection point, IGeoBoardEvents.
    STDMETHODIMP EnumConnectionPoints(IEnumConnectionPoints **points);
    STDMETHODIMP FindConnectionPoint(REFIID riid, IConnectionPoint **point);
    void fire_change(const char *what);

    // IOleWindow (through both in-place interfaces)
    STDMETHODIMP GetWindow(HWND *wnd) {
        note("GetWindow");
        if (!wnd) return E_POINTER;
        *wnd = m_hwnd;
        return m_hwnd ? S_OK : E_FAIL;
    }
    STDMETHODIMP ContextSensitiveHelp(BOOL) { return E_NOTIMPL; }

    // IOleInPlaceObject
    STDMETHODIMP InPlaceDeactivate() {
        if (!m_hwnd) {
            if (m_inPlaceSite) { m_inPlaceSite->Release(); m_inPlaceSite = NULL; }
            return S_OK;
        }
        // A gesture still in progress ends with the window. A drag keeps what
        // was dragged so far (end_drag notifies); a pan must be dropped, or the
        // next mouse move after reactivation goes on panning the view with no
        // button held (the middle button was released while the window was
        // gone). Both used to stay set across deactivate: the pan probe in
        // docs/audit.md found the view at (-2.12, 0.54) with only moves posted.
        if (m_drag >= 0) end_drag(true);
        // A pan that never moved the view is no change (finding 39):
        // changed_view() only when the pan really moved it.
        if (m_pan) end_pan(true);
        // Remember whether the control held the keyboard so the next window
        // can take it back: PowerPoint does not put the focus back into a
        // reactivated control, so keys (Ctrl+Z, the arrows) would go to the
        // slide show instead of the board.
        m_restoreFocus = (GetFocus() == m_hwnd);
        // Leave UI-active state while the frame pointer is still valid. A
        // container may answer OnUIDeactivate by deactivating us itself; then
        // the nested call has already done the rest of this.
        UIDeactivate();
        if (!m_hwnd) return S_OK;
        if (m_frame) { m_frame->Release(); m_frame = NULL; }
        DestroyWindow(m_hwnd);
        m_hwnd = NULL;
        m_active = FALSE;
        m_drag = -1;
        if (m_inPlaceSite) {
            m_inPlaceSite->OnInPlaceDeactivate();
            m_inPlaceSite->Release();
            m_inPlaceSite = NULL;
        }
        return S_OK;
    }
    STDMETHODIMP UIDeactivate() {
        if (m_uiActive) {
            m_uiActive = FALSE;
            if (m_frame) m_frame->SetActiveObject(NULL, NULL);
            // The partner of OnUIActivate: the site learns the object has given
            // the frame's UI back.
            if (m_inPlaceSite) m_inPlaceSite->OnUIDeactivate(FALSE);
        }
        return S_OK;
    }
    STDMETHODIMP SetObjectRects(LPCRECT pos, LPCRECT clip) {
        note("SetObjectRects");
        if (!pos) return E_POINTER;
        {
            char buf[200];
            if (clip)
                sprintf(buf, "  pos=%ld,%ld,%ld,%ld clip=%ld,%ld,%ld,%ld", pos->left, pos->top,
                        pos->right, pos->bottom, clip->left, clip->top, clip->right, clip->bottom);
            else
                sprintf(buf, "  pos=%ld,%ld,%ld,%ld clip=NULL", pos->left, pos->top, pos->right,
                        pos->bottom);
            note(buf);
        }
        m_rect = *pos;
        if (m_hwnd) {
            SetWindowPos(m_hwnd, NULL, pos->left, pos->top, pos->right - pos->left,
                         pos->bottom - pos->top, SWP_NOZORDER | SWP_NOACTIVATE);
            // The container may show only the part of the object's rectangle
            // that lies inside lprcClipRect (a partly covered or scrolling
            // container). The window keeps the position rect, so the picture
            // and the pointer mapping stay in its coordinates, and its region
            // is the intersection: the rest is clipped away instead of being
            // drawn over the host (finding 71). A clip that covers the
            // position rect, or no clip at all, drops the region again.
            RECT inter = { 0, 0, 0, 0 };
            bool meets = clip && IntersectRect(&inter, pos, clip);
            if (!clip || (meets && EqualRect(&inter, pos))) {
                SetWindowRgn(m_hwnd, NULL, TRUE);
            } else if (!meets) {
                // The clip rect does not meet the position rect at all: none
                // of the object is visible. The empty intersection used to
                // take the "no clip" branch above, so the whole window stayed
                // visible and was drawn where the container had clipped it
                // away (finding 91). An empty region hides all of it.
                HRGN rgn = CreateRectRgn(0, 0, 0, 0);
                if (rgn && !SetWindowRgn(m_hwnd, rgn, TRUE)) DeleteObject(rgn);
            } else {
                RECT rel = { inter.left - pos->left, inter.top - pos->top,
                             inter.right - pos->left, inter.bottom - pos->top };
                if (rel.right < rel.left) rel.right = rel.left;
                if (rel.bottom < rel.top) rel.bottom = rel.top;
                HRGN rgn = CreateRectRgn(rel.left, rel.top, rel.right, rel.bottom);
                if (rgn && !SetWindowRgn(m_hwnd, rgn, TRUE)) DeleteObject(rgn);
            }
        }
        Invalidate();
        return S_OK;
    }
    STDMETHODIMP ReactivateAndUndo() { return E_NOTIMPL; }

    // IOleInPlaceActiveObject: the container's message loop sends a key here
    // before its own window sees it, so the control's keys work whether or not
    // the control itself holds the focus. A key the control does not use is
    // left to the host (next slide, Esc to end the show).
    STDMETHODIMP TranslateAccelerator(LPMSG msg) {
        if (!msg) return S_FALSE;
        if ((msg->message == WM_KEYDOWN || msg->message == WM_SYSKEYDOWN) && key_command(msg->wParam))
            return S_OK;
        return S_FALSE;
    }
    STDMETHODIMP OnFrameWindowActivate(BOOL) { return S_OK; }
    STDMETHODIMP OnDocWindowActivate(BOOL) { return S_OK; }
    STDMETHODIMP ResizeBorder(LPCRECT, IOleInPlaceUIWindow *, BOOL) { return S_OK; }
    STDMETHODIMP EnableModeless(BOOL) { return S_OK; }

    // IViewObject2
    STDMETHODIMP Draw(DWORD aspect, LONG lindex, void *, DVTARGETDEVICE *, HDC, HDC hdc, LPCRECTL bounds,
                      LPCRECTL, BOOL(STDMETHODCALLTYPE *)(ULONG_PTR), ULONG_PTR) {
        note("Draw");
        if (!hdc || !bounds) return E_POINTER;
        if (aspect != DVASPECT_CONTENT) return DV_E_DVASPECT;
        // There is one picture and no portion list: lindex other than -1 names
        // something the control cannot draw. The documented answer is
        // DV_E_LINDEX; answering S_OK and drawing the whole picture anyway
        // told the container it had drawn the part it asked for (finding 79,
        // the Draw counterpart of the GetData lindex check of finding 33).
        if (lindex != -1) return DV_E_LINDEX;
        // lprcBounds is in HIMETRIC units (0.01 mm) - the units SetExtent and
        // GetExtent exchange - while the DC and the control's own drawing are
        // in device pixels. The rectangle used to be handed on as pixels, so a
        // container asking for the 560 x 360 pixel control (the default extent
        // is 14816 x 9525 HIMETRIC) got a 14816 x 9525 pixel picture of which
        // the DC showed the top-left corner, and a small HIMETRIC rectangle
        // got the whole picture squeezed into that corner (finding 96).
        int dx = GetDeviceCaps(hdc, LOGPIXELSX), dy = GetDeviceCaps(hdc, LOGPIXELSY);
        if (dx <= 0) dx = 96;
        if (dy <= 0) dy = 96;
        LONGLONG tw = ((LONGLONG)bounds->right - bounds->left) * dx / 2540;
        LONGLONG th = ((LONGLONG)bounds->bottom - bounds->top) * dy / 2540;
        LONGLONG tx = (LONGLONG)bounds->left * dx / 2540;
        LONGLONG ty = (LONGLONG)bounds->top * dy / 2540;
        // The largest picture the control draws is kMaxPixels a side (see
        // pixel_size); a rectangle past that cannot be drawn into a compatible
        // bitmap anyway, so it is capped rather than refused. The position is
        // held to the same range so the integer rectangle cannot overflow.
        if (tw > kMaxPixels) tw = kMaxPixels;
        if (th > kMaxPixels) th = kMaxPixels;
        if (tx > kMaxPixels || tx < -kMaxPixels) tx = tx < 0 ? -kMaxPixels : kMaxPixels;
        if (ty > kMaxPixels || ty < -kMaxPixels) ty = ty < 0 ? -kMaxPixels : kMaxPixels;
        if (tw <= 0 || th <= 0) return S_OK;   // an empty rectangle draws nothing
        RECT rc = { (LONG)tx, (LONG)ty, (LONG)(tx + tw), (LONG)(ty + th) };
        RenderToDC(hdc, &rc);
        return S_OK;
    }
    STDMETHODIMP GetColorSet(DWORD, LONG, void *, DVTARGETDEVICE *, HDC, LOGPALETTE **palette) {
        if (palette) *palette = NULL;
        return S_FALSE;
    }
    STDMETHODIMP Freeze(DWORD, LONG, void *, DWORD *) { return E_NOTIMPL; }
    STDMETHODIMP Unfreeze(DWORD) { return E_NOTIMPL; }
    STDMETHODIMP SetAdvise(DWORD aspect, DWORD advf, IAdviseSink *sink) {
        note("SetAdvise");
        // IViewObject::SetAdvise: one aspect only (the picture), and the advf
        // flags are kept so GetAdvise reports what was set. ADVF_PRIMEFIRST
        // asks for an OnViewChange right away; that call counts as one change,
        // so with ADVF_ONLYONCE the advice ends there too (finding 66).
        // The new sink is referenced before the old one is released: a
        // container may re-advise the very sink the control already holds, and
        // releasing the old reference first freed that sink (finding 66).
        if (aspect != DVASPECT_CONTENT) return DV_E_DVASPECT;
        if (sink) sink->AddRef();
        IAdviseSink *old = m_advise;
        m_advise = sink;
        m_adviseAspect = aspect;
        m_adviseAdvf = advf;
        if (old) old->Release();
        if (sink && (advf & ADVF_PRIMEFIRST)) {
            sink->OnViewChange(aspect, -1);
            if ((advf & ADVF_ONLYONCE) && m_advise == sink) {
                m_advise->Release();
                m_advise = NULL;
                m_adviseAdvf = 0;
            }
        }
        return S_OK;
    }

    // Tell the client the cached picture (its EMF) is stale. The sink is held
    // by a local reference across the call: OnViewChange may re-enter and call
    // SetAdvise(NULL) or SetAdvise(other), and the code below must neither
    // dereference a cleared m_advise nor release a sink it never hooked for
    // ADVF_ONLYONCE (finding 61).
    void notify_view_change() {
        if (m_advise) {
            IAdviseSink *sink = m_advise;
            DWORD advf = m_adviseAdvf;
            sink->AddRef();
            sink->OnViewChange(m_adviseAspect, -1);
            if ((advf & ADVF_ONLYONCE) && m_advise == sink) {
                m_advise->Release();
                m_advise = NULL;
                m_adviseAdvf = 0;
            }
            sink->Release();
        }
        if (m_site) m_site->SaveObject();
    }
    STDMETHODIMP GetAdvise(DWORD *aspect, DWORD *advf, IAdviseSink **sink) {
        // Whatever SetAdvise was given, and nothing more: a host that sets
        // ADVF_PRIMEFIRST and reads it back must see the flag it set.
        if (aspect) *aspect = m_advise ? m_adviseAspect : DVASPECT_CONTENT;
        if (advf) *advf = m_advise ? m_adviseAdvf : 0;
        if (sink) {
            *sink = m_advise;
            if (m_advise) m_advise->AddRef();
        }
        return S_OK;
    }
    STDMETHODIMP GetExtent(DWORD aspect, LONG, DVTARGETDEVICE *, LPSIZEL size) {
        note("GetExtent2");
        if (!size) return E_POINTER;
        // One presentation, as in Draw and GetData: a container asking for the
        // icon or thumbnail size must be told the aspect is not there, not
        // handed the content size as if it could draw it (finding 70).
        if (aspect != DVASPECT_CONTENT) return DV_E_DVASPECT;
        *size = m_extent;
        return S_OK;
    }

    // IPersistStorage
    STDMETHODIMP GetClassID(CLSID *clsid) { note("GetClassID"); if (!clsid) return E_POINTER; *clsid = CLSID_GeoBoard; return S_OK; }
    STDMETHODIMP IsDirty() { note("IsDirty"); return m_dirty ? S_OK : S_FALSE; }
    // A new object (InitNew) and a newly loaded one start from the same state:
    // the default construction, the default view, snapping off, an empty undo
    // history, no selection and no gesture in progress.
    void start_fresh() {
        cancel_gesture();
        m_board = Board();
        m_view.cx = kViewDefaultCx;
        m_view.cy = kViewDefaultCy;
        m_view.zoom = kViewDefaultZoom;
        m_snap = 0.0;
        m_undoN = 0;
        m_redoN = 0;
        m_sel = -1;
        m_drag = -1;
        m_dragPushed = false;
        m_pan = 0;
        m_panPushed = false;
    }
    STDMETHODIMP InitNew(IStorage *) {
        note("InitNew");
        // OLE calls InitNew when a container creates the object; the object
        // must leave it in its initial state, whether or not the instance was
        // used before, and mark itself dirty so the container saves it.
        start_fresh();
        m_dirty = TRUE;
        Invalidate();
        return S_OK;
    }
    STDMETHODIMP Load(IStorage *storage) {
        note("Load");
        if (!storage) return E_POINTER;
        // A load replaces the whole state: a storage without a points stream,
        // or one whose points are not finite, must load the default
        // construction rather than keep the points of whatever the control
        // showed before (Load on an already used instance is what the self
        // test does, and what a host does when it reuses the object).
        start_fresh();
        IStream *st = NULL;
        if (SUCCEEDED(storage->OpenStream(L"GeoBoard", NULL, STGM_READ | STGM_SHARE_EXCLUSIVE, 0, &st)) && st) {
            Pt pts[4];
            ULONG read = 0;
            if (SUCCEEDED(st->Read(pts, sizeof pts, &read)) && read == sizeof pts) {
                bool ok = true;
                for (int i = 0; i < 4; i++)
                    if (!coord_usable(pts[i].x) || !coord_usable(pts[i].y)) ok = false;
                if (ok) {
                    m_board.A = pts[0]; m_board.B = pts[1]; m_board.C = pts[2]; m_board.D = pts[3];
                }
            }
            st->Release();
        }
        // The view lives in its own stream so a presentation saved by a build
        // without one still loads, with the default view.
        st = NULL;
        if (SUCCEEDED(storage->OpenStream(L"GeoBoardView", NULL, STGM_READ | STGM_SHARE_EXCLUSIVE, 0, &st)) && st) {
            // {cx, cy, zoom} since the view stream exists; a fourth double
            // (the snap step) was added later, so a 24-byte stream is read
            // with snapping off.
            double v[4] = { 0, 0, 0, 0 };
            ULONG read = 0;
            if (SUCCEEDED(st->Read(v, sizeof v, &read)) &&
                (read == 3 * sizeof(double) || read == sizeof v) &&
                coord_usable(v[0]) && coord_usable(v[1]) && _finite(v[2]) &&
                v[2] >= kZoomMin && v[2] <= kZoomMax) {
                m_view.cx = v[0]; m_view.cy = v[1]; m_view.zoom = v[2];
                if (read == sizeof v && snap_usable(v[3])) m_snap = v[3];
            }
            st->Release();
        }
        // A load is a new starting state: the history and the selection
        // belong to the document that was there before, not to this one.
        m_dirty = FALSE;
        Invalidate();
        return S_OK;
    }
    STDMETHODIMP Save(IStorage *storage, BOOL) {
        note("Save");
        // pStgSave is NULL when the container saves for a later shutdown (or
        // is out of memory); the object must not write, and must succeed so
        // the container can finish. The same call also follows a SaveCompleted
        // that never came, so the dirty flag is cleared here too.
        if (!storage) { m_dirty = FALSE; return S_OK; }
        // Both streams are written and checked: a write or commit that fails
        // must be reported, or the container believes it stored a board it did
        // not store. The view stream is optional only when it cannot be
        // created; once created it is part of the save.
        IStream *st = NULL;
        if (FAILED(storage->CreateStream(L"GeoBoard", STGM_CREATE | STGM_WRITE | STGM_SHARE_EXCLUSIVE, 0, 0, &st)) || !st)
            return E_FAIL;
        Pt pts[4] = { m_board.A, m_board.B, m_board.C, m_board.D };
        ULONG wrote = 0;
        HRESULT whr = st->Write(pts, sizeof pts, &wrote);
        if (SUCCEEDED(whr)) whr = st->Commit(STGC_DEFAULT);
        st->Release();
        if (FAILED(whr) || wrote != sizeof pts) return E_FAIL;
        IStream *vs = NULL;
        HRESULT vhr = storage->CreateStream(L"GeoBoardView", STGM_CREATE | STGM_WRITE | STGM_SHARE_EXCLUSIVE, 0, 0, &vs);
        if (SUCCEEDED(vhr) && vs) {
            double v[4] = { m_view.cx, m_view.cy, m_view.zoom, m_snap };
            ULONG vwrote = 0;
            vhr = vs->Write(v, sizeof v, &vwrote);
            if (SUCCEEDED(vhr)) vhr = vs->Commit(STGC_DEFAULT);
            vs->Release();
            if (FAILED(vhr) || vwrote != sizeof v) return E_FAIL;
        } else if (FAILED(vhr)) {
            return E_FAIL;
        }
        m_dirty = FALSE;
        // The object is saved: the container's advise sink is told so
        // (finding 59). A Save(NULL) above saved nothing and says nothing.
        notify_ole(0);
        return S_OK;
    }
    STDMETHODIMP SaveCompleted(IStorage *) { return S_OK; }
    STDMETHODIMP HandsOffStorage() { return S_OK; }

    // IDataObject: PowerPoint renders the control on a slide from the
    // presentation data (EMF / metafile picture) it asks for here; refusing
    // showed the red-X placeholder.
    static HENHMETAFILE render_emf(const Board &b, const ViewState &vs, double snap, int w, int h) {
        HDC ref = GetDC(NULL);
        // rclFrame is in 0.01 mm units; the pixels are at 96 dpi.
        RECT rc = { 0, 0, w * 2540 / 96, h * 2540 / 96 };
        HDC dc = CreateEnhMetaFileA(ref, NULL, &rc, "GeoBoard\0\0");
        if (!dc) { ReleaseDC(NULL, ref); return NULL; }
        draw_board(b, vs, -1, snap, dc, w, h);
        HENHMETAFILE emf = CloseEnhMetaFile(dc);
        ReleaseDC(NULL, ref);
        return emf;
    }
    // The picture the slide holds: the extent in HIMETRIC (0.01 mm) at 96 dpi.
    // The arithmetic is done in 64 bits and the result is capped at 8192 px a
    // side: an extent of LONG_MAX (finding 53) overflowed the 32-bit
    // multiplication and a negative pixel width was clamped to 16, so the
    // picture the host asked a huge size for came out a 16-pixel square. 8192
    // px is 2.17 m, more than the largest slide.
    static const long kMaxPixels = 8192;
    void pixel_size(int *w, int *h) const {
        LONGLONG cx = m_extent.cx, cy = m_extent.cy;
        if (cx <= 0) cx = 560LL * 2540 / 96;
        if (cy <= 0) cy = 360LL * 2540 / 96;
        LONGLONG pw = cx * 96 / 2540, ph = cy * 96 / 2540;
        if (pw < 16) pw = 16;
        if (ph < 16) ph = 16;
        if (pw > kMaxPixels) pw = kMaxPixels;
        if (ph > kMaxPixels) ph = kMaxPixels;
        *w = (int)pw;
        *h = (int)ph;
    }
    STDMETHODIMP GetData(FORMATETC *fmt, STGMEDIUM *stg) {
        if (!fmt || !stg) return E_POINTER;
        {
            char buf[96];
            sprintf(buf, "GetData cf=%u tymed=0x%lX aspect=%lu", (unsigned)fmt->cfFormat,
                    (unsigned long)fmt->tymed, (unsigned long)fmt->dwAspect);
            note(buf);
        }
        if (fmt->dwAspect != DVASPECT_CONTENT) return DV_E_DVASPECT;
        // There is one datum (the picture of the board): any lindex but -1
        // names something the control cannot supply, and the OLE contract
        // asks for DV_E_FORMATETC rather than a copy of the same picture.
        if (fmt->lindex != -1) return DV_E_FORMATETC;
        int w, h;
        pixel_size(&w, &h);
        if (fmt->cfFormat == CF_ENHMETAFILE && (fmt->tymed & TYMED_ENHMF)) {
            HENHMETAFILE emf = render_emf(m_board, m_view, m_snap, w, h);
            if (!emf) return E_FAIL;
            stg->tymed = TYMED_ENHMF;
            stg->hEnhMetaFile = emf;
            stg->pUnkForRelease = NULL;
            return S_OK;
        }
        if (fmt->cfFormat == CF_METAFILEPICT && (fmt->tymed & TYMED_MFPICT)) {
            HENHMETAFILE emf = render_emf(m_board, m_view, m_snap, w, h);
            if (!emf) return E_FAIL;
            HDC ref = GetDC(NULL);
            HMETAFILE hmf = NULL;
            UINT bytes = GetWinMetaFileBits(emf, 0, NULL, MM_ANISOTROPIC, ref);
            if (bytes) {
                // The buffer is GlobalAlloc(GMEM_MOVEABLE), so its handle is not
                // the address of the bytes: GlobalLock hands out the pointer the
                // conversion writes to. Writing at the handle (what this did
                // with GMEM_MOVEABLE) overwrote the block header and corrupted
                // the heap on the GlobalFree: the first caller that asked for
                // the metafile picture hung in the allocator (finding 69).
                HGLOBAL hg = GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT, bytes);
                BYTE *buf = hg ? (BYTE *)GlobalLock(hg) : NULL;
                if (buf) {
                    // The WMF bits go straight into an HMETAFILE for METAFILEPICT.
                    GetWinMetaFileBits(emf, bytes, buf, MM_ANISOTROPIC, ref);
                    hmf = SetMetaFileBitsEx(bytes, buf);
                    GlobalUnlock(hg);
                }
                if (hg) GlobalFree(hg);
            }
            ReleaseDC(NULL, ref);
            DeleteEnhMetaFile(emf);
            if (!hmf) return E_FAIL;
            HGLOBAL glob = GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT, sizeof(METAFILEPICT));
            if (!glob) { DeleteMetaFile(hmf); return E_OUTOFMEMORY; }
            METAFILEPICT *mfp = (METAFILEPICT *)GlobalLock(glob);
            if (!mfp) { GlobalFree(glob); DeleteMetaFile(hmf); return E_OUTOFMEMORY; }
            mfp->mm = MM_ANISOTROPIC;
            mfp->xExt = m_extent.cx;
            mfp->yExt = m_extent.cy;
            mfp->hMF = hmf;
            GlobalUnlock(glob);
            stg->tymed = TYMED_MFPICT;
            stg->hGlobal = glob;
            stg->pUnkForRelease = NULL;
            return S_OK;
        }
        return DV_E_FORMATETC;
    }
    STDMETHODIMP GetDataHere(FORMATETC *, STGMEDIUM *) { return E_NOTIMPL; }
    STDMETHODIMP QueryGetData(FORMATETC *fmt) {
        if (!fmt) return E_POINTER;
        {
            char buf[96];
            sprintf(buf, "QueryGetData cf=%u tymed=0x%lX aspect=%lu", (unsigned)fmt->cfFormat,
                    (unsigned long)fmt->tymed, (unsigned long)fmt->dwAspect);
            note(buf);
        }
        if (fmt->dwAspect != DVASPECT_CONTENT) return DV_E_DVASPECT;
        if (fmt->lindex != -1) return DV_E_FORMATETC;
        if ((fmt->cfFormat == CF_ENHMETAFILE && (fmt->tymed & TYMED_ENHMF)) ||
            (fmt->cfFormat == CF_METAFILEPICT && (fmt->tymed & TYMED_MFPICT)))
            return S_OK;
        return DV_E_FORMATETC;
    }
    STDMETHODIMP GetCanonicalFormatEtc(FORMATETC *fmt, FORMATETC *out) {
        if (!out) return E_POINTER;
        ZeroMemory(out, sizeof *out);
        if (!fmt) return E_POINTER;
        // The documented simple implementation for an object with no
        // device-specific renderings is: copy the input, store NULL in ptd and
        // return DATA_S_SAMEFORMATETC (finding 85). Answering S_OK when ptd was
        // already NULL told the caller the canonical format was different from
        // what it asked for, when the copy is the same format. Only lindex -1
        // is valid, and the documented answer for another one is DV_E_LINDEX.
        if (fmt->lindex != -1) return DV_E_LINDEX;
        *out = *fmt;
        out->ptd = NULL;
        return DATA_S_SAMEFORMATETC;
    }
    STDMETHODIMP SetData(FORMATETC *, STGMEDIUM *, BOOL) { return E_NOTIMPL; }
    STDMETHODIMP EnumFormatEtc(DWORD direction, IEnumFORMATETC **out) {
        note("EnumFormatEtc");
        if (!out) return E_POINTER;
        *out = NULL;
        // The documented results separate the two refusals: a direction that
        // is not a direction at all (DATADIR_GET | DATADIR_SET, or any other
        // value) is E_INVALIDARG; a valid direction the control has nothing to
        // list for — DATADIR_SET, since SetData is not implemented — is
        // E_NOTIMPL. Answering E_NOTIMPL for 3 or 7 told the caller the
        // direction was understood (finding 86).
        if (direction != DATADIR_GET && direction != DATADIR_SET) return E_INVALIDARG;
        if (direction != DATADIR_GET) return E_NOTIMPL;
        CtlFormatEnum *e = new (std::nothrow) CtlFormatEnum();
        if (!e) return E_OUTOFMEMORY;
        *out = e;
        return S_OK;
    }
    // The data-advise family is not supported: OLE's own answer for that is
    // OLE_E_ADVISENOTSUPPORTED (not E_NOTIMPL), which is what a container
    // testing for it looks for.
    STDMETHODIMP DAdvise(FORMATETC *, DWORD, IAdviseSink *, DWORD *) { return OLE_E_ADVISENOTSUPPORTED; }
    STDMETHODIMP DUnadvise(DWORD) { return OLE_E_ADVISENOTSUPPORTED; }
    STDMETHODIMP EnumDAdvise(IEnumSTATDATA **out) {
        if (out) *out = NULL;
        return OLE_E_ADVISENOTSUPPORTED;
    }

  public:
    ~GeoCtl();

    HRESULT ActivateInPlace() {
        note("ActivateInPlace");
        if (!m_site) { note("  no site"); return E_FAIL; }
        if (m_hwnd) return S_OK;
        if (!m_inPlaceSite && FAILED(m_site->QueryInterface(IID_IOleInPlaceSite, (void **)&m_inPlaceSite))) {
            note("  site has no IOleInPlaceSite");
            return E_FAIL;
        }
        HWND parent = NULL;
        m_inPlaceSite->GetWindow(&parent);
        m_parent = parent;
        note("  got parent window");

        // GetWindowContext's clip rect and frame info are required out params;
        // passing NULL there crashed PowerPoint on the second activation.
        int start_w = 0, start_h = 0;
        pixel_size(&start_w, &start_h);
        RECT pos = { 0, 0, start_w, start_h };
        RECT clip = pos;
        OLEINPLACEFRAMEINFO fi;
        memset(&fi, 0, sizeof fi);
        fi.cb = sizeof fi;
        IOleInPlaceUIWindow *doc = NULL;
        HRESULT hr = m_inPlaceSite->GetWindowContext(&m_frame, &doc, &pos, &clip, &fi);
        if (doc) doc->Release();
        if (FAILED(hr)) {
            note("  GetWindowContext failed");
            return hr;
        }
        m_inPlaceSite->OnInPlaceActivate();
        ensure_window_class();
        m_hwnd = CreateWindowExA(0, kClassName, "", WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN,
                                 pos.left, pos.top, pos.right - pos.left, pos.bottom - pos.top,
                                 parent, NULL, g_hinst, this);
        note(m_hwnd ? "  window created" : "  CreateWindow failed");
        if (!m_hwnd) {
            // We already told the site we were activating: take that back, or
            // the site believes an in-place object lives where there is none.
            m_inPlaceSite->OnInPlaceDeactivate();
            if (m_frame) { m_frame->Release(); m_frame = NULL; }
            return E_FAIL;
        }
        m_active = TRUE;
        m_rect = pos;
        // OLE's order for becoming UI-active: tell the site (so it knows the
        // object is taking the frame's UI), then hand ourselves to the frame as
        // its active object. UIDeactivate undoes both.
        make_ui_active();
        ShowWindow(m_hwnd, SW_SHOW);
        Invalidate();
        if (m_restoreFocus) {
            SetFocus(m_hwnd);
            m_restoreFocus = FALSE;
        }
        return S_OK;
    }

    void Invalidate() {
        if (m_hwnd) InvalidateRect(m_hwnd, NULL, FALSE);
    }

    // Become UI-active (idempotent). The UI-active state is the site's answer
    // to OnUIActivate, not the frame's: a container that hands out no frame
    // (GetWindowContext returns a null one) still heard OnUIActivate and must
    // be told OnUIDeactivate (finding 55), so the flag follows the call, not
    // m_frame.
    void make_ui_active() {
        if (m_uiActive || !m_inPlaceSite) return;
        m_inPlaceSite->OnUIActivate();
        m_uiActive = TRUE;
        if (m_frame)
            m_frame->SetActiveObject(static_cast<IOleInPlaceActiveObject *>(this), L"GeoBoard");
    }

    // The window that hosts the control: its parent when Windows knows one,
    // else the window IOleInPlaceSite::GetWindow gave us at activation
    // (PowerPoint's slide show has no parent window, see pass_key).
    HWND host_window() const {
        HWND parent = m_hwnd ? GetParent(m_hwnd) : NULL;
        if (!parent) parent = m_parent;
        return parent;
    }
    // Give the keyboard back to the container: focus returns to the window
    // that hosts the control, so the host's own keys (next slide, Esc to end
    // the show) work again instead of reaching a control that ignores them.
    // The host window comes from host_window(): GetParent alone is NULL in a
    // slide show, and then the focus stayed on a control that ignores the key
    // and the host never saw it (finding 50).
    void release_focus() {
        if (m_hwnd && GetFocus() == m_hwnd) {
            HWND host = host_window();
            if (host) SetFocus(host);
        }
    }
    // A key the control does not use goes to the host window; while the
    // control has the focus the host would otherwise never see it.
    void pass_key(UINT msg, WPARAM wp, LPARAM lp) {
        HWND host = host_window();
        if (host) PostMessageA(host, msg, wp, lp);
    }

    void client_size(int *w, int *h) const {
        RECT rc;
        if (!m_hwnd || !GetClientRect(m_hwnd, &rc) || rc.right <= rc.left || rc.bottom <= rc.top) {
            *w = 560;
            *h = 360;
            return;
        }
        *w = rc.right - rc.left;
        *h = rc.bottom - rc.top;
    }

    void end_drag(bool notify) {
        if (m_drag < 0) return;
        {
            char buf[160];
            sprintf(buf, "drag end A=(%.2f,%.2f) B=(%.2f,%.2f) C=(%.2f,%.2f) D=(%.2f,%.2f)",
                    m_board.A.x, m_board.A.y, m_board.B.x, m_board.B.y,
                    m_board.C.x, m_board.C.y, m_board.D.x, m_board.D.y);
            note(buf);
        }
        bool moved = m_dragPushed;
        m_drag = -1;
        m_dragPushed = false;
        if (GetCapture() == m_hwnd) ReleaseCapture();
        // A click that picked a point and let go without moving it changed
        // nothing on the board: no Change("drag") and no save request for the
        // selection ring alone.
        if (notify && moved) {
            notify_view_change();
            fire_change("drag");
        }
    }
    // End a middle-button pan. A pan that never moved the view is no change
    // (finding 39): changed_view() only when the pan really moved it.
    void end_pan(bool notify) {
        if (!m_pan) return;
        bool moved = m_panPushed;
        m_pan = 0;
        m_panPushed = false;
        if (GetCapture() == m_hwnd) ReleaseCapture();
        if (notify && moved) changed_view();
    }

    void RenderToDC(HDC target, const RECT *rc) {
        if (!target || !rc) return;
        int w = rc->right - rc->left, h = rc->bottom - rc->top;
        if (w <= 0 || h <= 0) return;
        HDC mem = CreateCompatibleDC(target);
        if (!mem) return;
        HBITMAP bmp = CreateCompatibleBitmap(target, w, h);
        if (!bmp) { DeleteDC(mem); return; }
        HGDIOBJ old = SelectObject(mem, bmp);
        draw_board(m_board, m_view, m_sel, m_snap, mem, w, h);
        BitBlt(target, rc->left, rc->top, w, h, mem, 0, 0, SRCCOPY);
        SelectObject(mem, old);
        DeleteObject(bmp);
        DeleteDC(mem);
    }

    static LRESULT CALLBACK WndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);
    LRESULT Handle(UINT msg, WPARAM wp, LPARAM lp);

    LONG m_ref;
    IUnknown *m_outer;
    IOleClientSite *m_site;
    IOleInPlaceSite *m_inPlaceSite;
    IOleInPlaceFrame *m_frame;
    HWND m_hwnd;
    HWND m_parent = NULL;   // the host window IOleInPlaceSite gave us
    BOOL m_active, m_uiActive, m_dirty;
    RECT m_rect;
    SIZEL m_extent;
    Board m_board;
    ViewState m_view = { kViewDefaultCx, kViewDefaultCy, kViewDefaultZoom };
    double m_snap = 0.0;    // grid step, 0 = off
    int m_drag = -1;
    int m_sel = -1;         // point picked by a click; the arrow keys move it
    int m_pan = 0;          // middle-button pan in progress
    int m_panx = 0, m_pany = 0;  // last cursor position while panning
    Snapshot m_undo[kUndoDepth];
    int m_undoN = 0;
    Snapshot m_redo[kUndoDepth];
    int m_redoN = 0;
    bool m_dragPushed = false;  // the drag in progress already saved its undo state
    bool m_panPushed = false;
    BOOL m_restoreFocus = FALSE;  // the window had the focus when it was deactivated
    IAdviseSink *m_advise = NULL;
    OleAdvise m_oleAdv[kMaxOleAdvise];  // IOleObject::Advise connections (finding 59)
    int m_oleAdvN = 0;
    DWORD m_oleAdvNext = 1;
    int m_frozen = 0;   // IOleControl::FreezeEvents depth
    DWORD m_adviseAspect = DVASPECT_CONTENT;  // what SetAdvise was given
    DWORD m_adviseAdvf = 0;
    ITypeInfo *m_typeInfo;
    ITypeInfo *m_classInfo = NULL;
    CtlEventPoint *m_evtPoint = NULL;
};

// IEnumConnections over the (at most one) connection currently advised.
// It holds a snapshot, so it stays valid if the sink is unadvised later.
class CtlConnectEnum : public IEnumConnections {
  public:
    CtlConnectEnum() : m_ref(1), m_next(0), m_count(0) {
        m_data.pUnk = NULL;
        m_data.dwCookie = 0;
    }
    ~CtlConnectEnum() { if (m_data.pUnk) m_data.pUnk->Release(); }
    void Set(const CONNECTDATA &data) {
        m_data = data;
        m_count = data.pUnk ? 1 : 0;
        m_next = 0;
    }
    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (!ppv) return E_POINTER;
        *ppv = NULL;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IEnumConnections)) {
            *ppv = static_cast<IEnumConnections *>(this);
            AddRef();
            return S_OK;
        }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return (ULONG)InterlockedIncrement(&m_ref); }
    STDMETHODIMP_(ULONG) Release() {
        LONG n = InterlockedDecrement(&m_ref);
        if (n == 0) delete this;
        return n > 0 ? (ULONG)n : 0;
    }
    STDMETHODIMP Next(ULONG count, CONNECTDATA *out, ULONG *fetched) {
        if (count == 0) { if (fetched) *fetched = 0; return S_FALSE; }   // finding 72
        if (!out) return E_POINTER;
        if (count > 1 && !fetched) return E_INVALIDARG;
        if (fetched) *fetched = 0;
        ULONG n = 0;
        while (n < count && m_next < m_count) {
            out[n++] = m_data;
            if (m_data.pUnk) m_data.pUnk->AddRef();
            ++m_next;
        }
        if (fetched) *fetched = n;
        return n == count ? S_OK : S_FALSE;
    }
    STDMETHODIMP Skip(ULONG count) {
        if (count <= m_count - m_next) { m_next += count; return S_OK; }
        m_next = m_count;
        return S_FALSE;
    }
    STDMETHODIMP Reset() { m_next = 0; return S_OK; }
    STDMETHODIMP Clone(IEnumConnections **clone) {
        if (!clone) return E_POINTER;
        *clone = NULL;
        CtlConnectEnum *c = new (std::nothrow) CtlConnectEnum();
        if (!c) return E_OUTOFMEMORY;
        CONNECTDATA data = m_data;
        if (data.pUnk) data.pUnk->AddRef();
        c->Set(data);
        c->m_next = m_next;
        *clone = c;
        return S_OK;
    }

  private:
    LONG m_ref;
    ULONG m_next, m_count;
    CONNECTDATA m_data;
};

// IEnumConnectionPoints over the control's single connection point.
class CtlConnPointEnum : public IEnumConnectionPoints {
  public:
    explicit CtlConnPointEnum(IConnectionPoint *point) : m_ref(1), m_next(0), m_count(0) {
        m_point = point;
        if (m_point) { m_point->AddRef(); m_count = 1; }
    }
    ~CtlConnPointEnum() { if (m_point) m_point->Release(); }
    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (!ppv) return E_POINTER;
        *ppv = NULL;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IEnumConnectionPoints)) {
            *ppv = static_cast<IEnumConnectionPoints *>(this);
            AddRef();
            return S_OK;
        }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return (ULONG)InterlockedIncrement(&m_ref); }
    STDMETHODIMP_(ULONG) Release() {
        LONG n = InterlockedDecrement(&m_ref);
        if (n == 0) delete this;
        return n > 0 ? (ULONG)n : 0;
    }
    STDMETHODIMP Next(ULONG count, IConnectionPoint **out, ULONG *fetched) {
        if (count == 0) { if (fetched) *fetched = 0; return S_FALSE; }   // finding 72
        if (!out) return E_POINTER;
        if (count > 1 && !fetched) return E_INVALIDARG;
        if (fetched) *fetched = 0;
        ULONG n = 0;
        while (n < count && m_next < m_count) {
            out[n++] = m_point;
            m_point->AddRef();
            ++m_next;
        }
        if (fetched) *fetched = n;
        return n == count ? S_OK : S_FALSE;
    }
    STDMETHODIMP Skip(ULONG count) {
        if (count <= m_count - m_next) { m_next += count; return S_OK; }
        m_next = m_count;
        return S_FALSE;
    }
    STDMETHODIMP Reset() { m_next = 0; return S_OK; }
    STDMETHODIMP Clone(IEnumConnectionPoints **clone) {
        if (!clone) return E_POINTER;
        *clone = NULL;
        CtlConnPointEnum *c = new (std::nothrow) CtlConnPointEnum(m_point);
        if (!c) return E_OUTOFMEMORY;
        c->m_next = m_next;
        *clone = c;
        return S_OK;
    }

  private:
    LONG m_ref;
    ULONG m_next, m_count;
    IConnectionPoint *m_point;
};

// One connection point for IGeoBoardEvents. The sink is the host's IDispatch
// (a VBA WithEvents variable or a container that asked for the events).
class CtlEventPoint : public IConnectionPoint {
  public:
    explicit CtlEventPoint(GeoCtl *owner) : m_ref(1), m_owner(owner), m_sink(NULL), m_cookie(0) {}
    ~CtlEventPoint() {
        if (m_sink) { m_sink->Release(); m_sink = NULL; }
    }
    // Called from ~GeoCtl: the control is going away, the host may still hold
    // this object. Drop the sink (it must not be called any more) and the
    // back pointer; the object itself stays alive for whoever still has it.
    void DetachOwner() {
        if (m_sink) { m_sink->Release(); m_sink = NULL; }
        m_cookie = 0;
        m_owner = NULL;
    }

    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (!ppv) return E_POINTER;
        *ppv = NULL;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IConnectionPoint)) {
            *ppv = static_cast<IConnectionPoint *>(this);
            AddRef();
            return S_OK;
        }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return (ULONG)InterlockedIncrement(&m_ref); }
    STDMETHODIMP_(ULONG) Release() {
        LONG n = InterlockedDecrement(&m_ref);
        if (n == 0) delete this;
        return n > 0 ? (ULONG)n : 0;
    }
    STDMETHODIMP GetConnectionInterface(IID *iid) {
        if (!iid) return E_POINTER;
        *iid = IID_IGeoBoardEvents;
        return S_OK;
    }
    STDMETHODIMP GetConnectionPointContainer(IConnectionPointContainer **container) {
        if (!container) return E_POINTER;
        *container = NULL;
        if (!m_owner) return E_FAIL;
        return m_owner->QueryInterface(IID_IConnectionPointContainer, (void **)container);
    }
    STDMETHODIMP Advise(IUnknown *sink, DWORD *cookie) {
        if (!cookie) return E_POINTER;
        if (!sink) return E_POINTER;
        if (m_sink) return CONNECT_E_ADVISELIMIT;
        IDispatch *d = NULL;
        if (FAILED(sink->QueryInterface(IID_IDispatch, (void **)&d)) || !d) return CONNECT_E_CANNOTCONNECT;
        m_sink = d;  // keeps the AddRef from QueryInterface
        m_cookie = 1;
        *cookie = m_cookie;
        return S_OK;
    }
    STDMETHODIMP Unadvise(DWORD cookie) {
        if (!m_sink || cookie != m_cookie) return CONNECT_E_NOCONNECTION;
        m_sink->Release();
        m_sink = NULL;
        m_cookie = 0;
        return S_OK;
    }
    STDMETHODIMP EnumConnections(IEnumConnections **enumerator) {
        if (!enumerator) return E_POINTER;
        *enumerator = NULL;
        // One connection at most: hand out a snapshot of the current sink.
        CONNECTDATA data;
        data.pUnk = m_sink;
        data.dwCookie = m_cookie;
        if (data.pUnk) data.pUnk->AddRef();
        CtlConnectEnum *e = new (std::nothrow) CtlConnectEnum();
        if (!e) { if (data.pUnk) data.pUnk->Release(); return E_OUTOFMEMORY; }
        e->Set(data);
        *enumerator = e;
        return S_OK;
    }
    // Raise Change(what) on the connected sink. Safe with no sink. The sink is
    // held for the whole call: its Invoke may Unadvise, or the control may even
    // be released while the event is running.
    void fire(const char *what) {
        IDispatch *sink = m_sink;
        if (!sink) return;
        sink->AddRef();
        wchar_t wbuf[32];
        MultiByteToWideChar(CP_ACP, 0, what, -1, wbuf, 32);
        BSTR arg = SysAllocString(wbuf);
        if (arg) {
            VARIANT v;
            VariantInit(&v);
            v.vt = VT_BSTR;
            v.bstrVal = arg;
            DISPPARAMS dp = { &v, NULL, 1, 0 };
            sink->Invoke(1, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dp, NULL, NULL, NULL);
            VariantClear(&v);
        }
        sink->Release();
    }

  private:
    LONG m_ref;
    GeoCtl *m_owner;
    IDispatch *m_sink;
    DWORD m_cookie;
};

GeoCtl::~GeoCtl() {
    InPlaceDeactivate();
    if (m_site) { m_site->Release(); m_site = NULL; }
    if (m_advise) m_advise->Release();
    for (int i = 0; i < m_oleAdvN; i++) m_oleAdv[i].sink->Release();
    m_oleAdvN = 0;
    if (m_typeInfo) m_typeInfo->Release();
    if (m_classInfo) m_classInfo->Release();
    // A host may still hold the connection point. Detach it (drops the sink
    // and the back pointer) and release our reference instead of deleting it
    // out from under that caller.
    if (m_evtPoint) {
        m_evtPoint->DetachOwner();
        m_evtPoint->Release();
        m_evtPoint = NULL;
    }
    InterlockedDecrement(&g_objects);
}

STDMETHODIMP GeoCtl::FindConnectionPoint(REFIID riid, IConnectionPoint **point) {
    if (!point) return E_POINTER;
    *point = NULL;
    if (!IsEqualIID(riid, IID_IGeoBoardEvents)) return CONNECT_E_NOCONNECTION;
    if (!m_evtPoint) m_evtPoint = new (std::nothrow) CtlEventPoint(this);
    if (!m_evtPoint) return E_OUTOFMEMORY;
    *point = m_evtPoint;
    m_evtPoint->AddRef();
    return S_OK;
}

STDMETHODIMP GeoCtl::EnumConnectionPoints(IEnumConnectionPoints **points) {
    if (!points) return E_POINTER;
    *points = NULL;
    if (!m_evtPoint) m_evtPoint = new (std::nothrow) CtlEventPoint(this);
    if (!m_evtPoint) return E_OUTOFMEMORY;
    CtlConnPointEnum *e = new (std::nothrow) CtlConnPointEnum(m_evtPoint);
    if (!e) return E_OUTOFMEMORY;
    *points = e;
    return S_OK;
}

void GeoCtl::fire_change(const char *what) {
    if (m_frozen) return;   // the container froze events (finding 48)
    if (m_evtPoint) m_evtPoint->fire(what);
}

static Pt *free_points(Board &b, Pt *pts) {
    pts[0] = b.A; pts[1] = b.B; pts[2] = b.C; pts[3] = b.D;
    return pts;
}

LRESULT CALLBACK GeoCtl::WndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    GeoCtl *self = (GeoCtl *)GetWindowLongPtrA(hwnd, GWLP_USERDATA);
    if (msg == WM_CREATE) {
        CREATESTRUCTA *cs = (CREATESTRUCTA *)lp;
        self = (GeoCtl *)cs->lpCreateParams;
        SetWindowLongPtrA(hwnd, GWLP_USERDATA, (LONG_PTR)self);
    }
    if (!self) return DefWindowProcA(hwnd, msg, wp, lp);
    return self->Handle(msg, wp, lp);
}

LRESULT GeoCtl::Handle(UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(m_hwnd, &ps);
        RECT rc;
        GetClientRect(m_hwnd, &rc);
        RenderToDC(dc, &rc);
        EndPaint(m_hwnd, &ps);
        return 0;
    }
    case WM_ERASEBKGND:
        return 1;
    case WM_SIZE: {
        InvalidateRect(m_hwnd, NULL, FALSE);
        return 0;
    }
    case WM_LBUTTONDOWN: {
        // A left click while a middle-button pan is running ends the pan
        // first (finding 89): the selection below takes over the capture and
        // the pan would otherwise carry on moving the view with no middle
        // button held.
        end_pan(true);
        int cw = 560, ch = 360;
        client_size(&cw, &ch);
        View v = make_view(cw, ch, m_view);
        int x = (int)(short)LOWORD(lp), y = (int)(short)HIWORD(lp);
        Pt pts[4];
        free_points(m_board, pts);
        m_drag = -1;
        for (int i = 0; i < 4; i++) {
            float dx = (float)x - v.px(pts[i].x), dy = (float)y - v.py(pts[i].y);
            if (dx * dx + dy * dy < 12 * 12) { m_drag = i; break; }
        }
        m_sel = m_drag;   // a click selects the point under the cursor
        if (m_drag >= 0) SetFocus(m_hwnd);
        else release_focus();   // an empty click gives the keys back to the host
        InvalidateRect(m_hwnd, NULL, FALSE);
        if (m_drag >= 0) {
            char buf[64];
            sprintf(buf, "drag start idx=%d at %d,%d", m_drag, x, y);
            note(buf);
            m_dragPushed = false;
            SetCapture(m_hwnd);
        }
        return 0;
    }
    case WM_MOUSEMOVE: {
        if (m_pan) {
            int cw = 560, ch = 360;
            client_size(&cw, &ch);
            View v = make_view(cw, ch, m_view);
            int x = (int)(short)LOWORD(lp), y = (int)(short)HIWORD(lp);
            if (x == m_panx && y == m_pany) return 0;
            // The centre is clamped like one from automation (finding 75); a
            // pan that cannot move the view any further is no change, so it
            // takes no undo step and raises no Change("view").
            double nx = clamped_center(m_view.cx - (x - m_panx) / v.s);
            double ny = clamped_center(m_view.cy + (y - m_pany) / v.s);
            m_panx = x; m_pany = y;
            if (nx == m_view.cx && ny == m_view.cy) return 0;
            if (!m_panPushed) { push_undo(); m_panPushed = true; }
            m_view.cx = nx;
            m_view.cy = ny;
            m_dirty = TRUE;
            InvalidateRect(m_hwnd, NULL, FALSE);
            return 0;
        }
        if (m_drag < 0) return 0;
        int cw = 560, ch = 360;
        client_size(&cw, &ch);
        View v = make_view(cw, ch, m_view);
        int x = (int)(short)LOWORD(lp), y = (int)(short)HIWORD(lp);
        Pt p = view_to_world(v, x, y);
        p.x = clamped_coord(snap_coord(p.x, m_snap));
        p.y = clamped_coord(snap_coord(p.y, m_snap));
        // A move that snaps to the spot the point is already on changes
        // nothing, so it must not cost an undo step: the snapshot is taken
        // when the point really leaves its old place, not on the first move.
        Pt *dragpts[4] = { &m_board.A, &m_board.B, &m_board.C, &m_board.D };
        Pt *q = dragpts[m_drag];
        if (same_point(*q, p)) return 0;
        if (!m_dragPushed) { push_undo(); m_dragPushed = true; }
        *q = p;
        m_dirty = TRUE;
        InvalidateRect(m_hwnd, NULL, FALSE);
        return 0;
    }
    case WM_LBUTTONUP:
        end_drag(true);
        return 0;
    // Middle-button drag pans the view; the wheel zooms about the cursor.
    case WM_MBUTTONDOWN: {
        // A middle-button press while a left drag is moving a point ends the
        // drag there (finding 89): the drag's capture is taken over by the
        // pan, so the left button's release never reached it and the next
        // mouse move went on dragging the point with no button held.
        if (m_drag >= 0) end_drag(true);
        m_pan = 1;
        m_panPushed = false;
        m_panx = (int)(short)LOWORD(lp);
        m_pany = (int)(short)HIWORD(lp);
        SetCapture(m_hwnd);
        return 0;
    }
    case WM_MBUTTONUP:
        end_pan(true);   // a middle click without a move is no change
        return 0;
    case WM_MOUSEWHEEL: {
        int cw = 560, ch = 360;
        client_size(&cw, &ch);
        POINT p;
        p.x = (int)(short)LOWORD(lp);
        p.y = (int)(short)HIWORD(lp);
        ScreenToClient(m_hwnd, &p);
        double steps = GET_WHEEL_DELTA_WPARAM(wp) / (double)WHEEL_DELTA;
        zoom_about(cw, ch, p.x, p.y, m_view.zoom * pow(1.2, steps));
        return 0;
    }
    // Lost capture (Alt-Tab, another window grabbed the mouse) or a modal loop
    // ended the drag: keep what was dragged so far and tell the client.
    case WM_CAPTURECHANGED:
    case WM_CANCELMODE:
        end_drag(true);
        end_pan(true);
        return 0;
    // The arrow keys move the selected point; Tab moves the selection on.
    // Tab is always the control's (it is how a keyboard-only user gets a
    // selection at all, so it has to work with none); the arrows ask the
    // dialog manager only while there is a selection, otherwise they belong
    // to the host (next slide in a slide show).
    case WM_GETDLGCODE:
        return m_sel >= 0 ? (DLGC_WANTARROWS | DLGC_WANTTAB) : DLGC_WANTTAB;
    case WM_KEYDOWN: {
        {
            char kbuf[48];
            sprintf(kbuf, "WM_KEYDOWN vk=0x%X snap=%.3f sel=%d", (unsigned)wp, m_snap, m_sel);
            note(kbuf);
        }
        if (key_command(wp)) return 0;
        pass_key(msg, wp, lp);
        return 0;
    }
    case WM_SETCURSOR: {
        if (LOWORD(lp) != HTCLIENT) return DefWindowProcA(m_hwnd, msg, wp, lp);
        int cw = 560, ch = 360;
        client_size(&cw, &ch);
        View v = make_view(cw, ch, m_view);
        POINT p;
        GetCursorPos(&p);
        ScreenToClient(m_hwnd, &p);
        Pt pts[4];
        free_points(m_board, pts);
        bool over = false;
        for (int i = 0; i < 4; i++) {
            float dx = (float)p.x - v.px(pts[i].x), dy = (float)p.y - v.py(pts[i].y);
            if (dx * dx + dy * dy < 12 * 12) over = true;
        }
        SetCursor(LoadCursor(NULL, over ? IDC_HAND : IDC_ARROW));
        return TRUE;
    }
    }
    return DefWindowProcA(m_hwnd, msg, wp, lp);
}

// ---- property page -------------------------------------------------------
// The control's page (ISpecifyPropertyPages): the four points (X and Y each),
// the view (zoom and centre) and the grid step in one dialog. It reads the
// values through IGeoBoard when the dialog is created and writes back on
// Apply only the fields the user edited, one property put each (so each one
// is its own undo step and Change event, as scripting would make them, and a
// value shown rounded is not written back unchanged). Every field is
// validated first: a field that is not a number, a zoom outside [kZoomMin,
// kZoomMax], a coordinate the board cannot keep, refuses the whole Apply and
// changes nothing.
class GeoPropPage : public IPropertyPage {
  public:
    GeoPropPage() : m_ref(1), m_site(NULL), m_objects(NULL), m_nObjects(0), m_dlg(NULL),
                    m_dirty(false), m_loading(false) {
        for (int i = 0; i < 12; i++) { m_edited[i] = false; m_keepSet[i] = false; }
        InterlockedIncrement(&g_objects);
    }
    ~GeoPropPage() {
        if (m_dlg) { HWND d = m_dlg; m_dlg = NULL; DestroyWindow(d); }
        drop_objects();
        if (m_site) { m_site->Release(); m_site = NULL; }
        InterlockedDecrement(&g_objects);
    }
    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (!ppv) return E_POINTER;
        *ppv = NULL;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IPropertyPage))
            *ppv = static_cast<IPropertyPage *>(this);
        if (*ppv) { AddRef(); return S_OK; }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return (ULONG)InterlockedIncrement(&m_ref); }
    STDMETHODIMP_(ULONG) Release() {
        LONG n = InterlockedDecrement(&m_ref);
        if (n == 0) delete this;
        return n > 0 ? (ULONG)n : 0;
    }
    STDMETHODIMP SetPageSite(IPropertyPageSite *site) {
        if (m_site) { m_site->Release(); m_site = NULL; }
        m_site = site;
        if (m_site) m_site->AddRef();
        return S_OK;
    }
    STDMETHODIMP Activate(HWND parent, LPCRECT rc, BOOL) {
        if (!parent || !rc) return E_POINTER;
        if (!m_dlg) {
            m_dlg = CreateDialogParamA(g_hinst, MAKEINTRESOURCEA(IDD_GEOPROP), parent, DlgProc,
                                       (LPARAM)this);
            if (!m_dlg) return E_FAIL;
            // WM_INITDIALOG above has loaded every field from the objects.
            // What the user had typed before the page was deactivated is the
            // page's own state and is put back over that load (finding 94).
            // The edit flags are set here, not left to EN_CHANGE, which the
            // load's own text sets would otherwise turn into a dirty report
            // the site already heard when the user typed.
            const int *ids = field_ids();
            bool kept = false;
            for (int i = 0; i < 12; i++) if (m_keepSet[i]) kept = true;
            if (kept) {
                m_loading = true;
                for (int i = 0; i < 12; i++) {
                    if (!m_keepSet[i]) continue;
                    SetDlgItemTextA(m_dlg, ids[i], m_keep[i]);
                    m_edited[i] = true;
                }
                m_loading = false;
            }
            for (int i = 0; i < 12; i++) m_keepSet[i] = false;
        }
        SetWindowPos(m_dlg, NULL, rc->left, rc->top, rc->right - rc->left, rc->bottom - rc->top,
                     SWP_NOZORDER | SWP_NOACTIVATE);
        return S_OK;
    }
    STDMETHODIMP Deactivate() {
        if (m_dlg) {
            // The frame destroys the dialog when the user switches to another
            // tab and calls Activate again on the way back. A value typed but
            // not applied yet belongs to the page, not to the dialog: it used
            // to go away with the window while the page went on reporting
            // itself dirty and the site was never told, so an Apply after the
            // switch wrote nothing (finding 94). The edited fields are
            // remembered here and put back by Activate; the others are loaded
            // from the objects again.
            const int *ids = field_ids();
            for (int i = 0; i < 12; i++) {
                m_keepSet[i] = m_edited[i];
                if (!m_keepSet[i]) continue;
                m_keep[i][0] = 0;
                GetDlgItemTextA(m_dlg, ids[i], m_keep[i], sizeof m_keep[i]);
            }
            HWND d = m_dlg;
            m_dlg = NULL;
            DestroyWindow(d);
        }
        return S_OK;
    }
    STDMETHODIMP GetPageInfo(PROPPAGEINFO *info) {
        if (!info) return E_POINTER;
        ZeroMemory(info, sizeof *info);
        info->cb = sizeof *info;
        info->pszTitle = clone_wide(L"GeoBoard");
        info->pszDocString = clone_wide(L"The four points, the view and the grid step");
        if (!info->pszTitle || !info->pszDocString) {
            free_info(info);
            return E_OUTOFMEMORY;
        }
        // PROPPAGEINFO::size is HIMETRIC: measure the dialog in pixels and
        // convert at 96 dpi. A temporary dialog answers the dialog-unit size.
        HWND tmp = CreateDialogParamA(g_hinst, MAKEINTRESOURCEA(IDD_GEOPROP), GetDesktopWindow(),
                                      SizeDlgProc, 0);
        RECT rc = { 0, 0, kPropDluW, kPropDluH };
        if (tmp && MapDialogRect(tmp, &rc)) {
            info->size.cx = MulDiv(rc.right, 2540, 96);
            info->size.cy = MulDiv(rc.bottom, 2540, 96);
        }
        if (tmp) DestroyWindow(tmp);
        return S_OK;
    }
    STDMETHODIMP SetObjects(ULONG n, IUnknown **objs) {
        if (n && !objs) return E_POINTER;
        // SetObjects is where the page queries the objects for the interface
        // it needs and says so when one does not support it (finding 73):
        // answering S_OK for an object that is not a GeoBoard only fails
        // later, at Apply, where the frame has no way to leave the page out.
        for (ULONG i = 0; i < n; i++)
            if (!objs[i]) { drop_objects(); return E_POINTER; }
        for (ULONG i = 0; i < n; i++) {
            IGeoBoard *b = NULL;
            HRESULT q = objs[i]->QueryInterface(IID_IGeoBoard, (void **)&b);
            if (b) b->Release();
            if (FAILED(q) || !b) { drop_objects(); return E_NOINTERFACE; }
        }
        drop_objects();
        if (n) {
            m_objects = (IUnknown **)CoTaskMemAlloc(sizeof(IUnknown *) * n);
            if (!m_objects) return E_OUTOFMEMORY;
            for (ULONG i = 0; i < n; i++) {
                m_objects[i] = objs[i];
                if (m_objects[i]) m_objects[i]->AddRef();
            }
            m_nObjects = n;
        }
        // A reload replaces whatever the user had typed: the page shows the
        // objects' values again. A frame that heard PROPPAGESTATUS_DIRTY is
        // told the page is clean (finding 93); a page that was already clean
        // tells nothing.
        bool was_dirty = m_dirty;
        m_dirty = false;
        // The reload replaces the edits, including any kept across a
        // Deactivate: a later Activate has nothing to put back (finding 94).
        for (int i = 0; i < 12; i++) m_keepSet[i] = false;
        load_fields();
        if (was_dirty && m_site) m_site->OnStatusChange(PROPPAGESTATUS_CLEAN);
        return S_OK;
    }
    STDMETHODIMP Show(UINT cmd) {
        if (m_dlg) ShowWindow(m_dlg, (int)cmd);
        return S_OK;
    }
    STDMETHODIMP Move(LPCRECT rc) {
        if (m_dlg && rc)
            SetWindowPos(m_dlg, NULL, rc->left, rc->top, rc->right - rc->left, rc->bottom - rc->top,
                         SWP_NOZORDER | SWP_NOACTIVATE);
        return S_OK;
    }
    STDMETHODIMP IsPageDirty() { return m_dirty ? S_OK : S_FALSE; }
    STDMETHODIMP Apply() {
        // IPropertyPage::Apply changes every object the frame passed to
        // SetObjects: a container with two GeoBoards selected gives the page
        // both and expects both to take the edit. Keeping only the first target
        // left the other controls as they were, silently (finding 83). The page
        // shows the first object's values; every object is written.
        ULONG usable = 0;
        for (ULONG i = 0; i < m_nObjects; i++) {
            IGeoBoard *b = NULL;
            if (m_objects && m_objects[i] &&
                SUCCEEDED(m_objects[i]->QueryInterface(IID_IGeoBoard, (void **)&b)) && b) {
                b->Release();
                usable++;
            }
        }
        if (usable == 0) return E_FAIL;
        const int *ids = field_ids();
        double v[12];
        bool ok = m_dlg != NULL;
        for (int i = 0; i < 12 && ok; i++) {
            char buf[64];
            if (!m_dlg || GetDlgItemTextA(m_dlg, ids[i], buf, sizeof buf) == 0) { ok = false; break; }
            char *end = NULL;
            double d = strtod(buf, &end);
            while (end && (*end == ' ' || *end == '\t')) ++end;
            if (end == buf || (end && *end) || !_finite(d)) ok = false;
            else v[i] = d;
        }
        // The ranges the control can keep, checked before anything is written.
        for (int i = 0; i < 8 && ok; i++)
            if (!coord_usable(v[i])) ok = false;
        if (ok && !(v[8] >= kZoomMin && v[8] <= kZoomMax)) ok = false;
        if (ok && (!coord_usable(v[9]) || !coord_usable(v[10]))) ok = false;
        if (ok && !snap_usable(v[11])) ok = false;
        if (ok) {
            // Only a field the user edited is written: the dialog shows the
            // values rounded to six significant digits, so writing every
            // field back on OK would round a value no one changed (finding
            // 68). Each edited field is one property put, so it is its own
            // undo step and Change event, as scripting would make it.
            for (ULONG k = 0; k < m_nObjects; k++) {
                IGeoBoard *b = NULL;
                if (!m_objects || !m_objects[k] ||
                    FAILED(m_objects[k]->QueryInterface(IID_IGeoBoard, (void **)&b)) || !b)
                    continue;
                if (m_edited[0]) b->put_A_X(v[0]);
                if (m_edited[1]) b->put_A_Y(v[1]);
                if (m_edited[2]) b->put_B_X(v[2]);
                if (m_edited[3]) b->put_B_Y(v[3]);
                if (m_edited[4]) b->put_C_X(v[4]);
                if (m_edited[5]) b->put_C_Y(v[5]);
                if (m_edited[6]) b->put_D_X(v[6]);
                if (m_edited[7]) b->put_D_Y(v[7]);
                if (m_edited[8]) b->put_Zoom(v[8]);
                if (m_edited[9]) b->put_ViewCenterX(v[9]);
                if (m_edited[10]) b->put_ViewCenterY(v[10]);
                if (m_edited[11]) b->put_Snap(v[11]);
                b->Release();
            }
        }
        if (!ok) return E_FAIL;
        m_dirty = false;
        load_fields();
        // The page is clean again: the frame is told with
        // PROPPAGESTATUS_CLEAN, not 0. A flag of 0 is a no-op to the site and
        // leaves the frame believing the page is still dirty (finding 92).
        if (m_site) m_site->OnStatusChange(PROPPAGESTATUS_CLEAN);
        return S_OK;
    }
    STDMETHODIMP Help(LPCOLESTR) { return E_NOTIMPL; }
    // No accelerators of its own: every key goes to the dialog.
    STDMETHODIMP TranslateAcceleratorA(MSG *) { return S_FALSE; }

  private:
    static LPOLESTR clone_wide(const wchar_t *s) {
        size_t n = (wcslen(s) + 1) * sizeof(wchar_t);
        LPOLESTR p = (LPOLESTR)CoTaskMemAlloc(n);
        if (p) memcpy(p, s, n);
        return p;
    }
    static void free_info(PROPPAGEINFO *info) {
        if (info->pszTitle) { CoTaskMemFree(info->pszTitle); info->pszTitle = NULL; }
        if (info->pszDocString) { CoTaskMemFree(info->pszDocString); info->pszDocString = NULL; }
    }
    void drop_objects() {
        if (m_objects) {
            for (ULONG i = 0; i < m_nObjects; i++)
                if (m_objects[i]) m_objects[i]->Release();
            CoTaskMemFree(m_objects);
            m_objects = NULL;
        }
        m_nObjects = 0;
    }
    HRESULT target(IGeoBoard **out) {
        *out = NULL;
        if (!m_objects || m_nObjects == 0 || !m_objects[0]) return E_FAIL;
        return m_objects[0]->QueryInterface(IID_IGeoBoard, (void **)out);
    }
    void set_num(int id, double v) {
        char buf[64];
        sprintf(buf, "%.6g", v);
        SetDlgItemTextA(m_dlg, id, buf);
    }
    // The twelve editable fields, in the order m_edited and the parse in
    // Apply use.
    static const int *field_ids() {
        static const int ids[12] = { IDC_PROP_AX, IDC_PROP_AY, IDC_PROP_BX, IDC_PROP_BY,
                                     IDC_PROP_CX, IDC_PROP_CY, IDC_PROP_DX, IDC_PROP_DY,
                                     IDC_PROP_ZOOM, IDC_PROP_VCX, IDC_PROP_VCY, IDC_PROP_SNAP };
        return ids;
    }
    // Show the control's current values. The edits' EN_CHANGE messages must not
    // mark the page dirty: only what the user types does.
    void load_fields() {
        if (!m_dlg) return;
        IGeoBoard *b = NULL;
        if (FAILED(target(&b)) || !b) return;
        m_loading = true;
        // The fields as shown are the control's values now: whatever the user
        // had edited before is either applied or gone (finding 68).
        for (int i = 0; i < 12; i++) m_edited[i] = false;
        double v = 0;
        b->get_A_X(&v); set_num(IDC_PROP_AX, v);
        b->get_A_Y(&v); set_num(IDC_PROP_AY, v);
        b->get_B_X(&v); set_num(IDC_PROP_BX, v);
        b->get_B_Y(&v); set_num(IDC_PROP_BY, v);
        b->get_C_X(&v); set_num(IDC_PROP_CX, v);
        b->get_C_Y(&v); set_num(IDC_PROP_CY, v);
        b->get_D_X(&v); set_num(IDC_PROP_DX, v);
        b->get_D_Y(&v); set_num(IDC_PROP_DY, v);
        b->get_Zoom(&v); set_num(IDC_PROP_ZOOM, v);
        b->get_ViewCenterX(&v); set_num(IDC_PROP_VCX, v);
        b->get_ViewCenterY(&v); set_num(IDC_PROP_VCY, v);
        b->get_Snap(&v); set_num(IDC_PROP_SNAP, v);
        // The derived values: what the four points come to right now. They are
        // shown, not edited (the picture's answer to "is E there, and where"),
        // so the page is a single place to read the construction from
        // (round 0.53.0).
        {
            char text[80];
            b->get_Radius(&v);
            sprintf(text, "%.6g", v);
            if (m_dlg) SetDlgItemTextA(m_dlg, IDC_PROP_RADIUS, text);
            VARIANT_BOOL meets = VARIANT_FALSE;
            b->get_HasIntersection(&meets);
            if (meets == VARIANT_TRUE) {
                double ex = 0, ey = 0;
                b->get_E_X(&ex);
                b->get_E_Y(&ey);
                sprintf(text, "%.6g, %.6g", ex, ey);
            } else {
                lstrcpyA(text, "none");
            }
            if (m_dlg) SetDlgItemTextA(m_dlg, IDC_PROP_E, text);
            // The second intersection F (0.64.0): a secant has both, a tangent
            // or a line that misses the circle says "none".
            VARIANT_BOOL second = VARIANT_FALSE;
            b->get_HasSecondIntersection(&second);
            if (second == VARIANT_TRUE) {
                double fx2 = 0, fy2 = 0;
                b->get_F_X(&fx2);
                b->get_F_Y(&fy2);
                sprintf(text, "%.6g, %.6g", fx2, fy2);
            } else {
                lstrcpyA(text, "none");
            }
            if (m_dlg) SetDlgItemTextA(m_dlg, IDC_PROP_F, text);
        }
        m_loading = false;
        b->Release();
    }
    void mark_dirty() {
        m_dirty = true;
        if (m_site) m_site->OnStatusChange(PROPPAGESTATUS_DIRTY);
    }
    static INT_PTR CALLBACK DlgProc(HWND dlg, UINT msg, WPARAM wp, LPARAM lp);
    static INT_PTR CALLBACK SizeDlgProc(HWND, UINT, WPARAM, LPARAM) { return FALSE; }

    LONG m_ref;
    IPropertyPageSite *m_site;
    IUnknown **m_objects;
    ULONG m_nObjects;
    HWND m_dlg;
    bool m_dirty;
    bool m_loading;
    bool m_edited[12];   // the field was typed in since the dialog was loaded
    char m_keep[12][40]; // the edited fields' text, kept across Deactivate (94)
    bool m_keepSet[12];
};

INT_PTR CALLBACK GeoPropPage::DlgProc(HWND dlg, UINT msg, WPARAM wp, LPARAM lp) {
    GeoPropPage *page = (GeoPropPage *)GetWindowLongPtrA(dlg, DWLP_USER);
    if (msg == WM_INITDIALOG) {
        page = (GeoPropPage *)lp;
        SetWindowLongPtrA(dlg, DWLP_USER, (LONG_PTR)page);
        // WM_INITDIALOG arrives inside CreateDialogParam, before Activate's
        // m_dlg is assigned: the dialog is this page's dialog from here on, so
        // load_fields (which writes through m_dlg) can fill it now.
        if (page) {
            page->m_dlg = dlg;
            page->load_fields();
        }
        return TRUE;
    }
    if (!page) return FALSE;
    switch (msg) {
    case WM_COMMAND: {
        int id = LOWORD(wp);
        if (id >= IDC_PROP_AX && id <= IDC_PROP_SNAP && HIWORD(wp) == EN_CHANGE && !page->m_loading) {
            page->m_edited[id - IDC_PROP_AX] = true;   // finding 68
            page->mark_dirty();
        }
        return TRUE;
    }
    case WM_NCDESTROY:
        if (page->m_dlg == dlg) page->m_dlg = NULL;
        return FALSE;
    }
    return FALSE;
}

// ---- class factory and exports -------------------------------------------

// The class factory serves both classes of the DLL: the control itself and its
// property page (finding 65). Each is made by a creator function.
typedef IUnknown *(*MakeObject)(IUnknown *outer);
static IUnknown *make_control(IUnknown *outer) {
    return static_cast<IUnknown *>(static_cast<IOleObject *>(new GeoCtl(outer)));
}
static IUnknown *make_page(IUnknown *) {
    return static_cast<IUnknown *>(new (std::nothrow) GeoPropPage());
}

class Factory : public IClassFactory {
  public:
    // aggregable: whether the class this factory makes supports aggregation
    // (only the control does, finding 90). A class that does not must refuse
    // an outer unknown with CLASS_E_NOAGGREGATION.
    Factory(MakeObject make, bool aggregable)
        : m_ref(1), m_make(make), m_aggregable(aggregable) { InterlockedIncrement(&g_objects); }
    STDMETHODIMP QueryInterface(REFIID riid, void **ppv) {
        if (!ppv) return E_POINTER;
        *ppv = NULL;
        note_iid("factory QI", riid);
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IClassFactory))
            *ppv = static_cast<IClassFactory *>(this);
        if (*ppv) { AddRef(); return S_OK; }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() { return (ULONG)InterlockedIncrement(&m_ref); }
    STDMETHODIMP_(ULONG) Release() {
        LONG n = InterlockedDecrement(&m_ref);
        if (n == 0) {
            // A class factory is an object the DLL manages too: DllCanUnloadNow
            // must keep the DLL loaded while a caller still holds one, or the
            // caller's next CreateInstance calls into unloaded code (finding
            // 63, the class factory does not count as a DLL object).
            delete this;
            InterlockedDecrement(&g_objects);
        }
        return n > 0 ? (ULONG)n : 0;
    }
  private:
    LONG m_ref;
    MakeObject m_make;
    bool m_aggregable;
  public:
    STDMETHODIMP CreateInstance(IUnknown *outer, REFIID riid, void **ppv) {
        note("CreateInstance entry");
        {
            char buf[96];
            sprintf(buf, "  outer=%p", (void *)outer);
            note(buf);
            note_iid("  CreateInstance riid", riid);
        }
        // The caller's pointer is cleared first: every refusal below (and a
        // failed QueryInterface) must leave *ppv NULL rather than a value the
        // caller may mistake for a created object.
        if (!ppv) return E_POINTER;
        *ppv = NULL;
        // Aggregation (finding 90). IClassFactory::CreateInstance: a class
        // that does not support aggregation answers CLASS_E_NOAGGREGATION for
        // an outer unknown (the property page class ignored it and handed back
        // a plain object, which the caller then released through an outer that
        // never knew it); and for an aggregation the COM rules require the
        // requested interface to be IID_IUnknown - the outer asks for the
        // inner's IUnknown and nothing else - so any other request fails with
        // E_NOINTERFACE instead of handing out an interface of the inner.
        if (outer) {
            if (!m_aggregable) return CLASS_E_NOAGGREGATION;
            if (!IsEqualIID(riid, IID_IUnknown)) return E_NOINTERFACE;
        }
        if (outer) note("  outer present: aggregating");
        IUnknown *obj = m_make ? m_make(outer) : NULL;
        note(obj ? "  new object ok" : "  new object null");
        if (!obj) return E_OUTOFMEMORY;
        HRESULT hr = obj->QueryInterface(riid, ppv);
        char buf[64];
        sprintf(buf, "CreateInstance -> 0x%08lX", (unsigned long)hr);
        note(buf);
        obj->Release();
        return hr;
    }
    STDMETHODIMP LockServer(BOOL lock) { note("LockServer"); if (lock) InterlockedIncrement(&g_locks); else InterlockedDecrement(&g_locks); return S_OK; }
};

static void ensure_window_class() {
    static bool done = false;
    if (done) return;
    WNDCLASSEXA wc = { sizeof wc };
    wc.style = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = GeoCtl::WndProc;
    wc.hInstance = g_hinst;
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)GetStockObject(WHITE_BRUSH);
    wc.lpszClassName = kClassName;
    if (RegisterClassExA(&wc) || GetLastError() == ERROR_CLASS_ALREADY_EXISTS) done = true;
}

// Tracing is off in normal builds; define GEOCTL_TRACE to write the call log
// to %TEMP%\GeoBoard-ctl.log (used to diagnose Office's activation sequence).
#ifdef GEOCTL_TRACE
// Where the trace goes: $GEOCTL_LOG if set (a full file path), else
// %TEMP%\GeoBoard-ctl.log. The variable exists because some sandboxed
// processes can write to the current directory but not to %TEMP%.
static void trace_path(char *path) {
    DWORD n = GetEnvironmentVariableA("GEOCTL_LOG", path, MAX_PATH);
    if (n > 0 && n < MAX_PATH) return;
    n = GetTempPathA(MAX_PATH, path);
    if (n == 0 || n + 16 >= MAX_PATH) { path[0] = 0; return; }
    lstrcatA(path, "GeoBoard-ctl.log");
}

static void note(const char *what) {
    char path[MAX_PATH];
    trace_path(path);
    if (!path[0]) return;
    FILE *f = fopen(path, "a");
    if (!f) return;
    fprintf(f, "%lu %s\n", GetCurrentProcessId(), what);
    fclose(f);
}

static void note_iid(const char *what, REFIID riid) {
    char buf[160];
    sprintf(buf, "%s {%08lX-%04X-%04X-%02X%02X-%02X%02X%02X%02X%02X%02X}", what,
            (unsigned long)riid.Data1, riid.Data2, riid.Data3,
            riid.Data4[0], riid.Data4[1], riid.Data4[2], riid.Data4[3],
            riid.Data4[4], riid.Data4[5], riid.Data4[6], riid.Data4[7]);
    note(buf);
}
#else
static void note(const char *) {}
static void note_iid(const char *, REFIID) {}
#endif

BOOL APIENTRY DllMain(HINSTANCE inst, DWORD reason, LPVOID) {
    if (reason == DLL_PROCESS_ATTACH) {
        g_hinst = inst;
        DisableThreadLibraryCalls(inst);
        note("loaded");
    }
    return TRUE;
}

STDAPI DllGetClassObject(REFCLSID clsid, REFIID riid, void **ppv) {
    note("DllGetClassObject");
    note_iid("DllGetClassObject riid", riid);
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    MakeObject make = NULL;
    if (IsEqualCLSID(clsid, CLSID_GeoBoard)) make = make_control;
    else if (IsEqualCLSID(clsid, CLSID_GeoPropPage)) make = make_page;
    if (!make) return CLASS_E_CLASSNOTAVAILABLE;
    Factory *f = new Factory(make, IsEqualCLSID(clsid, CLSID_GeoBoard));
    if (!f) return E_OUTOFMEMORY;
    HRESULT hr = f->QueryInterface(riid, ppv);
    f->Release();                 // drop our own reference; *ppv holds one if it succeeded
    return hr;
}

STDAPI DllCanUnloadNow() { return (g_locks == 0 && g_objects == 0) ? S_OK : S_FALSE; }

static LONG set_key(HKEY root, const char *path, const char *value, const char *data) {
    HKEY key;
    LONG rc = RegCreateKeyExA(root, path, 0, NULL, 0, KEY_WRITE, NULL, &key, NULL);
    if (rc != ERROR_SUCCESS) return rc;
    rc = RegSetValueExA(key, value, 0, REG_SZ, (const BYTE *)data, (DWORD)strlen(data) + 1);
    RegCloseKey(key);
    return rc;
}

STDAPI DllRegisterServer() {
    char dll[MAX_PATH];
    GetModuleFileNameA(g_hinst, dll, MAX_PATH);
    char clsid[64];
    sprintf(clsid, "{%08lX-%04X-%04X-%02X%02X-%02X%02X%02X%02X%02X%02X}",
            (unsigned long)CLSID_GeoBoard.Data1, CLSID_GeoBoard.Data2, CLSID_GeoBoard.Data3,
            CLSID_GeoBoard.Data4[0], CLSID_GeoBoard.Data4[1], CLSID_GeoBoard.Data4[2],
            CLSID_GeoBoard.Data4[3], CLSID_GeoBoard.Data4[4], CLSID_GeoBoard.Data4[5],
            CLSID_GeoBoard.Data4[6], CLSID_GeoBoard.Data4[7]);
    char path[512];
    sprintf(path, "Software\\Classes\\CLSID\\%s", clsid);
    // The class's user-type name, the same string GetUserType(USERCLASSTYPE_FULL)
    // answers (finding 81): a host that reads the registry instead of asking the
    // object shows the same name in its Insert Object list.
    set_key(HKEY_CURRENT_USER, path, NULL, "GeoBoard Control");
    char sub[600];
    sprintf(sub, "%s\\InprocServer32", path);
    set_key(HKEY_CURRENT_USER, sub, NULL, dll);
    set_key(HKEY_CURRENT_USER, sub, "ThreadingModel", "Apartment");
    sprintf(sub, "%s\\Control", path);
    set_key(HKEY_CURRENT_USER, sub, NULL, "");
    sprintf(sub, "%s\\Insertable", path);
    set_key(HKEY_CURRENT_USER, sub, NULL, "");
    sprintf(sub, "%s\\MiscStatus", path);
    {
        // Keep the registry in step with GetMiscStatus.
        char misc[32];
        sprintf(misc, "%lu", (unsigned long)(OLEMISC_RECOMPOSEONRESIZE | OLEMISC_INSIDEOUT |
                                             OLEMISC_ACTIVATEWHENVISIBLE | OLEMISC_SETCLIENTSITEFIRST));
        set_key(HKEY_CURRENT_USER, sub, NULL, misc);
    }
    sprintf(sub, "%s\\ProgID", path);
    set_key(HKEY_CURRENT_USER, sub, NULL, kProgID);
    sprintf(sub, "%s\\Version", path);
    set_key(HKEY_CURRENT_USER, sub, NULL, "1.0");
    sprintf(sub, "%s\\TypeLib", path);
    set_key(HKEY_CURRENT_USER, sub, NULL, kLibID);
    sprintf(path, "Software\\Classes\\%s", kProgID);
    set_key(HKEY_CURRENT_USER, path, NULL, "GeoBoard Control");
    sprintf(sub, "%s\\CLSID", path);
    set_key(HKEY_CURRENT_USER, sub, NULL, clsid);
    // Register the type library so LoadTypeLib / the Object Browser can find it.
    // It has to be usable through the registry lookup a host performs
    // (LoadRegTypeLib with its own locale), not just by loading the DLL:
    // RegisterTypeLibForUser only writes the locale-neutral (0) key, and a
    // machine-wide entry under another locale (typically 409, written by an
    // earlier installer) then wins for the locale a host actually asks for.
    // A host that gets that other type library back sees a coclass whose GUID
    // is not the registered CLSID and fails with TYPE_E_ELEMENTNOTFOUND.
    {
        wchar_t wpath[MAX_PATH];
        MultiByteToWideChar(CP_ACP, 0, dll, -1, wpath, MAX_PATH);
        ITypeLib *lib = NULL;
        if (SUCCEEDED(LoadTypeLibEx(wpath, REGKIND_NONE, &lib)) && lib) {
            RegisterTypeLibForUser(lib, wpath, NULL);
            lib->Release();
        }
        sprintf(path, "Software\\Classes\\TypeLib\\%s\\1.0", kLibID);
        set_key(HKEY_CURRENT_USER, path, NULL, "GeoBoard Type Library");
        // 0 is locale-neutral, 409 is the neutral English locale used by most
        // type libraries (and by the stale machine-wide entry on this kind of
        // install), then this user's and this machine's own locales.
        char locales[4][8];
        lstrcpyA(locales[0], "0");
        lstrcpyA(locales[1], "409");
        sprintf(locales[2], "%x", (unsigned)GetUserDefaultLCID());
        sprintf(locales[3], "%x", (unsigned)GetSystemDefaultLCID());
        for (int i = 0; i < 4; ++i) {
            sprintf(sub, "%s\\%s\\win64", path, locales[i]);
            set_key(HKEY_CURRENT_USER, sub, NULL, dll);
            sprintf(sub, "%s\\%s\\win32", path, locales[i]);
            set_key(HKEY_CURRENT_USER, sub, NULL, dll);
        }
    }
    // The property page class: ISpecifyPropertyPages hands its CLSID out, and
    // the container creates it through the registry like any other object.
    sprintf(clsid, "{%08lX-%04X-%04X-%02X%02X-%02X%02X%02X%02X%02X%02X}",
            (unsigned long)CLSID_GeoPropPage.Data1, CLSID_GeoPropPage.Data2, CLSID_GeoPropPage.Data3,
            CLSID_GeoPropPage.Data4[0], CLSID_GeoPropPage.Data4[1], CLSID_GeoPropPage.Data4[2],
            CLSID_GeoPropPage.Data4[3], CLSID_GeoPropPage.Data4[4], CLSID_GeoPropPage.Data4[5],
            CLSID_GeoPropPage.Data4[6], CLSID_GeoPropPage.Data4[7]);
    sprintf(path, "Software\\Classes\\CLSID\\%s", clsid);
    set_key(HKEY_CURRENT_USER, path, NULL, "GeoBoard Property Page");
    sprintf(sub, "%s\\InprocServer32", path);
    set_key(HKEY_CURRENT_USER, sub, NULL, dll);
    set_key(HKEY_CURRENT_USER, sub, "ThreadingModel", "Apartment");
    return S_OK;
}

STDAPI DllUnregisterServer() {
    char clsid[64];
    sprintf(clsid, "{%08lX-%04X-%04X-%02X%02X-%02X%02X%02X%02X%02X%02X}",
            (unsigned long)CLSID_GeoBoard.Data1, CLSID_GeoBoard.Data2, CLSID_GeoBoard.Data3,
            CLSID_GeoBoard.Data4[0], CLSID_GeoBoard.Data4[1], CLSID_GeoBoard.Data4[2],
            CLSID_GeoBoard.Data4[3], CLSID_GeoBoard.Data4[4], CLSID_GeoBoard.Data4[5],
            CLSID_GeoBoard.Data4[6], CLSID_GeoBoard.Data4[7]);
    char path[512];
    sprintf(path, "Software\\Classes\\CLSID\\%s", clsid);
    RegDeleteTreeA(HKEY_CURRENT_USER, path);
    sprintf(path, "Software\\Classes\\%s", kProgID);
    RegDeleteTreeA(HKEY_CURRENT_USER, path);
    sprintf(path, "Software\\Classes\\TypeLib\\%s", kLibID);
    RegDeleteTreeA(HKEY_CURRENT_USER, path);
    sprintf(clsid, "{%08lX-%04X-%04X-%02X%02X-%02X%02X%02X%02X%02X%02X}",
            (unsigned long)CLSID_GeoPropPage.Data1, CLSID_GeoPropPage.Data2, CLSID_GeoPropPage.Data3,
            CLSID_GeoPropPage.Data4[0], CLSID_GeoPropPage.Data4[1], CLSID_GeoPropPage.Data4[2],
            CLSID_GeoPropPage.Data4[3], CLSID_GeoPropPage.Data4[4], CLSID_GeoPropPage.Data4[5],
            CLSID_GeoPropPage.Data4[6], CLSID_GeoPropPage.Data4[7]);
    sprintf(path, "Software\\Classes\\CLSID\\%s", clsid);
    RegDeleteTreeA(HKEY_CURRENT_USER, path);
    UnRegisterTypeLibForUser(LIBID_GeoBoardLib, 1, 0, LOCALE_NEUTRAL, SYS_WIN64);
    UnRegisterTypeLibForUser(LIBID_GeoBoardLib, 1, 0, LOCALE_NEUTRAL, SYS_WIN32);
    return S_OK;
}





