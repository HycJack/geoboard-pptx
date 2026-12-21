# How the control is put together

## The model

One `Board` struct holds four free points; everything else is derived:

| Object | Definition |
|---|---|
| A, B, C, D | free points, stored in the presentation |
| segment AB | between A and B |
| line CD | infinite line through C and D, clipped to the view |
| circle | centre A, radius \|AB\| |
| E | first intersection of line CD with the circle |

`line_circle()` solves the quadratic; it returns the parameter `t` nearer the
line's start, so E is the "first" intersection and moves continuously with the
line. When the line misses the circle, E simply is not drawn.

The view (`make_view`) maps a fixed world box (`x` in [-5.8, 5.8], `y` in
[-5.0, 3.6], y up) into the client rectangle, keeping the aspect ratio with
0.92 margin. Rendering (`draw_board`) goes straight to a `HDC`: GDI shapes,
stock brushes, a Segoe UI label font. It is used for three things: the screen
(`WM_PAINT` through an off-screen bitmap), `IViewObject2::Draw`, and the EMF
PowerPoint asks for.

## The COM contract Office actually uses

Found by tracing every call (build with `/DGEOCTL_TRACE`):

- Office calls `LoadLibrary` on the DLL itself and then `DllGetClassObject`
  directly, not through `CoGetClassObject`.
- It creates the control **aggregated**: `IClassFactory::CreateInstance` gets a
  non-NULL outer and `IID_IUnknown`. The inner's `AddRef`/`Release` therefore
  forward to the outer, and `QueryInterface(IID_IUnknown)` returns the inner
  unknown — the object's own controlling unknown. Unknown interface IDs are
  *not* delegated to the outer: an outer that forwards back to the inner
  bounced forever and overflowed the stack inside OLEAUT32.
- The control must implement `IOleControl` (even with empty methods);
  without it `Shapes.AddOLEObject` fails with `E_FAIL`.
- `GetObject`-style registration keys `TypeLib` and `Version` are **subkeys**
  of the CLSID (`CLSID\{...}\TypeLib` with the LIBID as default value, etc.).
  As values of the same name Office fails with `REGDB_E_READREGDB`.
- PowerPoint renders the slide picture from `IDataObject::GetData` for
  `CF_ENHMETAFILE` (14, `TYMED_ENHMF`) and `CF_METAFILEPICT` (3,
  `TYMED_MFPICT`). Refusing both shows the red-X placeholder. `CreateEnhMetaFile`
  takes its frame in **0.01 mm**, not pixels.
- In a slide show PowerPoint calls `DoVerb(-5)` (`OLEIVERB_INPLACEACTIVATE`),
  which activates in place through `IOleInPlaceSite::GetWindowContext`. Its
  clip rect and `OLEINPLACEFRAMEINFO` are required out parameters; NULL there
  crashed the second activation (`RPC_E_SERVERFAULT`, stack overflow).
- In Normal view PowerPoint never calls `DoVerb`; the control's window is never
  created, so there is nothing to drag.
- `GetMiscStatus` returns `0x20181`: `INSIDEOUT`, `ACTIVATEWHENVISIBLE`,
  `SETCLIENTSITEFIRST`, `RECOMPOSEONRESIZE`.
- `SetExtent`/`GetExtent` exchange **HIMETRIC** (0.01 mm). The extent drives
  the EMF size (`pixel_size`).

## Persistence

`IPersistStorage::Save` writes the four points as raw `Pt[4]` into the stream
`GeoBoard` of the control's storage inside the `.pptx`; `Load` reads them back.
`InitNew` starts the default construction the first time.

## Drag handling

The control window receives `WM_LBUTTONDOWN` / `WM_MOUSEMOVE` /
`WM_LBUTTONUP`. A point is grabbed if the click is within 12 px of its screen
position. While dragging, the point follows the cursor in world coordinates
(the same mapping `make_view` uses); `WM_LBUTTONUP` ends the drag, marks the
control dirty and tells the client through `IAdviseSink::OnViewChange` and
`IOleClientSite::SaveObject`, so the slide keeps the new state.

## Files

- `src/geo_ctl.cpp` — everything: model, drawing, the COM object, the class
  factory, registration.
- `src/geo_ctl.idl` — the type library. `IGeoBoard` is an empty dispinterface
  for now; the coclass links CLSID, LIBID and the names.
- `src/geo_ctl.def` — exports `DllGetClassObject`, `DllCanUnloadNow`,
  `DllRegisterServer`, `DllUnregisterServer` as `PRIVATE`.
- `src/geo_ctl.rc` — resource id 1 is the type library, plus version info.
