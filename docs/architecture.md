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
| F | second intersection of line CD with the circle (a secant only) |

`line_circle_both()` solves the quadratic and returns 0, 1 or 2 points; the
two roots are told apart by the chord between them, so a chord shorter than
`1e-9` world units counts as the single point it is (a tangent). `E` is the
root with the smaller parameter `t` along C → D and `F` the other; `line_circle()`
is `line_circle_both(...) > 0`, so E keeps its meaning. When the line misses
the circle neither is drawn; a tangent draws E only.

The view (`make_view`) maps a fixed world box (`x` in [-5.8, 5.8], `y` in
[-5.0, 3.6], y up) into the client rectangle, keeping the aspect ratio with
0.92 margin. Rendering (`draw_board`) goes straight to a `HDC`: GDI shapes,
stock brushes, a Segoe UI label font. It is used for three things: the screen
(`WM_PAINT` through an off-screen bitmap), `IViewObject2::Draw`, and the EMF
PowerPoint asks for. `draw_board` also takes the grid step `snap`: when it is
non-zero a light grid at that step is drawn behind the construction. It is
drawn at every zoom (finding 78): `grid_stride` picks how many steps one line
spans, so there are at most 400 lines per axis and none closer than six pixels
(`0.05` at zoom `0.25` is 0.48 px per line, a wash if drawn step by step). A
step that would need more lines than that used to skip the whole grid, so the
finest step in the widest view showed no grid although snapping was on. Every
caller passes `m_snap`, so the screen, the metafile and the slide picture
agree.

## The COM contract Office actually uses

Found by tracing every call (build with `/DGEOCTL_TRACE`):

- Office calls `LoadLibrary` on the DLL itself and then `DllGetClassObject`
  directly, not through `CoGetClassObject`.
- `DllCanUnloadNow` counts instances **and** class factories in one counter
  (`g_objects`) plus `LockServer` locks (`g_locks`); a factory that is still
  held keeps the DLL loaded (finding 63).
- It creates the control **aggregated**: `IClassFactory::CreateInstance` gets a
  non-NULL outer and `IID_IUnknown`. The inner's `AddRef`/`Release` therefore
  forward to the outer, and `QueryInterface(IID_IUnknown)` returns the inner
  unknown — the object's own controlling unknown. Unknown interface IDs are
  *not* delegated to the outer: an outer that forwards back to the inner
  bounced forever and overflowed the stack inside OLEAUT32. The factory keeps
  the aggregation rules itself (finding 90): `CreateInstance` clears `*ppv`
  first, answers `CLASS_E_NOAGGREGATION` for an outer unknown on the property
  page class (which does not aggregate) and `E_NOINTERFACE` when an aggregated
  creation asks for any interface but `IID_IUnknown`.
- The control must implement `IOleControl` (even with empty methods);
  without it `Shapes.AddOLEObject` fails with `E_FAIL`.
- `GetObject`-style registration keys `TypeLib` and `Version` are **subkeys**
  of the CLSID (`CLSID\{...}\TypeLib` with the LIBID as default value, etc.).
  As values of the same name Office fails with `REGDB_E_READREGDB`.
- PowerPoint renders the slide picture from `IDataObject::GetData` for
  `CF_ENHMETAFILE` (14, `TYMED_ENHMF`) and `CF_METAFILEPICT` (3,
  `TYMED_MFPICT`). Refusing both shows the red-X placeholder. `CreateEnhMetaFile`
  takes its frame in **0.01 mm**, not pixels. The metafile picture is the
  EMF converted with `GetWinMetaFileBits`; the conversion writes into the
  pointer `GlobalLock` returns from the `GMEM_MOVEABLE` buffer, never at the
  handle itself (finding 69).
- `IDataObject::EnumFormatEtc(DATADIR_GET)` lists those two formats (EMF
  first), `GetCanonicalFormatEtc` returns the requested format with `ptd`
  cleared and answers `DATA_S_SAMEFORMATETC` in both `ptd` cases, refusing an
  `lindex` other than -1 with `DV_E_LINDEX` (finding 85), and
  `QueryGetData` accepts exactly what `GetData` serves: `DVASPECT_CONTENT`,
  `lindex = -1` and the format's TYMED. A direction that is neither
  `DATADIR_GET` nor `DATADIR_SET` answers `E_INVALIDARG`, the documented
  answer for a value that is not a direction (finding 86);
  `SetData`, `GetDataHere` and `EnumFormatEtc(DATADIR_SET)` remain
  `E_NOTIMPL`; the `DAdvise` family answers `OLE_E_ADVISENOTSUPPORTED`.
- In a slide show PowerPoint calls `DoVerb(-5)` (`OLEIVERB_INPLACEACTIVATE`),
  which activates in place through `IOleInPlaceSite::GetWindowContext`. Its
  clip rect and `OLEINPLACEFRAMEINFO` are required out parameters; NULL there
  crashed the second activation (`RPC_E_SERVERFAULT`, stack overflow).
  Activation tells the site in OLE's order: `OnInPlaceActivate` (and takes it
  back with `OnInPlaceDeactivate` when the window cannot be created),
  `SetObjectRects` keeps the position rectangle on the window and sets its
  region to the intersection with the clip rectangle (a clip that covers it
  drops the region again, finding 71; a clip that misses it altogether gives
  an empty region and hides the window, finding 91),
  `OnUIActivate` before `IOleInPlaceFrame::SetActiveObject`, and
  `UIDeactivate` reports `OnUIDeactivate` after dropping the frame's active
  object. If a container answers `OnUIDeactivate` by deactivating the object
  itself, `InPlaceDeactivate` sees the window already gone and returns.
- In Normal view PowerPoint never calls `DoVerb`; the control's window is never
  created, so there is nothing to drag.
- `GetMiscStatus` returns `0x20181`: `INSIDEOUT`, `ACTIVATEWHENVISIBLE`,
  `SETCLIENTSITEFIRST`, `RECOMPOSEONRESIZE`.
- `GetUserType` answers the three `USERCLASSTYPE` forms differently: `FULL`
  is "GeoBoard Control", `SHORT` (≤ 15 characters) and `APPNAME` are
  "GeoBoard", and an unknown form falls back to the full name as the default
  handler's registry lookup does (finding 81). The registry's class name is
  the same full string.
- `SetExtent`/`GetExtent` exchange **HIMETRIC** (0.01 mm) for
  `DVASPECT_CONTENT` only (other aspects answer `DV_E_DVASPECT`, a non-positive
  size `E_INVALIDARG`). The extent drives the EMF size (`pixel_size`: 64-bit math, capped at 8192 px a side so a `LONG_MAX` extent cannot overflow it, finding 53).
- `SetClientSite(NULL)` deactivates an in-place control before dropping the
  site, so its window never outlives the site. `DoVerb(OLEIVERB_OPEN)` answers
  `E_NOTIMPL` (the control has no separate-window activation); the other verbs
  answer `S_OK`.
- `IViewObject2` serves `DVASPECT_CONTENT` only: `Draw` refuses another aspect
  (`DV_E_DVASPECT`), a null `hdc`/`bounds` (`E_POINTER`), and an `lindex` other
  than -1 (`DV_E_LINDEX`, finding 79 — there is one picture and no portion
  list, as for `IDataObject::GetData` in finding 33). `lprcBounds` is in
  HIMETRIC units (0.01 mm), the units `SetExtent`/`GetExtent` exchange; `Draw`
  converts the rectangle to pixels with the DC's DPI before handing it to
  `RenderToDC` (finding 96), so the picture lands at the size the container
  asked for. `GetExtent`
  answers the content size for `DVASPECT_CONTENT` and refuses another aspect
  the same way (finding 70), `SetAdvise` keeps
  the aspect and the `advf` flags and refuses another aspect, `GetAdvise`
  reports them, `ADVF_PRIMEFIRST` fires `OnViewChange` at once and
  `ADVF_ONLYONCE` drops the sink after the first change
  (`notify_view_change`). `SetAdvise` references the new sink before releasing
  the old one (a container may re-advise the sink the control already holds),
  and the prime fire counts as the first change for `ADVF_ONLYONCE`
  (finding 66).
- `IOleControl::FreezeEvents` suppresses the `Change` events while it is
  frozen (nested count, `m_frozen`); the view advice and `SaveObject` are not
  control events and still run. `OnMnemonic` answers `S_FALSE`: the control has
  no mnemonics. `DoVerb(OLEIVERB_DISCARDUNDOSTATE)` clears the undo history.
- `ISpecifyPropertyPages::GetPages` returns one page class of the control's own
  (`CLSID_GeoPropPage`, `{A3F5B2C5-…}`). The container creates that class from
  the registry, so `DllRegisterServer` writes its CLSID key too and
  `DllGetClassObject` serves both classes: its class factory is built with a
  creator function (`make_control` / `make_page`), not hard-wired to the
  control. The page is an `IPropertyPage` around a dialog template
  (`src/geo_ctl.rc` `IDD_GEOPROP`, IDs in `src/geo_prop.h`): it reads the
  control's values through `IGeoBoard` on `Activate`, marks itself dirty
  through the page site on an edit (`PROPPAGESTATUS_DIRTY`) and reports
  `PROPPAGESTATUS_CLEAN` after a successful `Apply` (finding 92) or a
  `SetObjects` that reloads a page that was dirty (finding 93), keeps an
  unapplied edit across a `Deactivate`/`Activate` tab switch (finding 94),
  validates
  every field before writing, and writes the changed ones one property put
  each on `Apply` (finding 65).
  `Apply` writes every object `SetObjects` was given, not only the first
  (finding 83): the page shows the first object's values and validates the
  fields once, then puts each changed value into every target that answers
  `IGeoBoard`.
  "Changed" means a field the user typed in: the dialog shows values rounded
  to six significant digits, so `Apply` writes only the fields whose
  `EN_CHANGE` arrived since the load (finding 68).
  `WM_INITDIALOG` fires inside `CreateDialogParam`, so the dialog procedure
  records the handle before it loads the values. `SetObjects` queries each
  object for `IGeoBoard` before storing it and answers `E_NOINTERFACE` for
  one that does not have it (finding 73), so the frame can leave the page out
  rather than show one whose every `Apply` fails. The template carries
  `DS_CONTROL` and is 168 DLU tall (`kPropDluH`): a page has no frame of its
  own, and its fields must fit the size `PROPPAGEINFO::size` reports, because
  the host sizes the page to exactly that (finding 80). The bottom rows hold
  three read-only `LTEXT` labels — the circle's radius and the intersections E
  and F (`x, y`, or `none` when line CD misses the circle, and `none` for F at
  a tangent) — filled by the same
  `load_fields()` that fills the edit fields, from `get_Radius`,
  `get_HasIntersection`, `get_E_X` and `get_E_Y`, `get_HasSecondIntersection`,
  `get_F_X` and `get_F_Y` (0.53.0, 0.64.0). They are outside
  the `EN_CHANGE` range, so they never make the page dirty, and `Apply` writes
  no value for them.

## Automation and events

`IGeoBoard` is a **dual** interface (`[dual, oleautomation]` in the IDL): its
vtable carries the `IDispatch` methods first and then `get_A_X`/`put_A_X` …
`get_Radius`/`Reset`, in declaration order. `Invoke` refuses a `riid` other than `IID_NULL` with `DISP_E_UNKNOWNINTERFACE` (finding 84) and checks the argument count of every call before doing any work (finding 74), and it checks what `wFlags` says the call is: none of the four dispatch bits is `E_INVALIDARG`, `DISPATCH_PROPERTYPUTREF` is `DISP_E_MEMBERNOTFOUND` (nothing here takes an object reference), and a property called with `DISPATCH_METHOD` alone is `DISP_E_MEMBERNOTFOUND`; `METHOD|PROPERTYGET` is the documented form for a property and still reads it (finding 82). Named arguments are refused with `DISP_E_NONAMEDARGS` unless the call is the documented property-put form (`cNamedArgs == 1`, `rgdispidNamedArgs[0] == DISPID_PROPERTYPUT`); a bare put with no named argument is still accepted (finding 88). The C++ declaration of the
interface has to follow the IDL order exactly, because a caller using the
vtable from the type library indexes straight into it; the class
(`GeoCtl`) implements the get/put pairs as ordinary virtual methods and the
four `IDispatch` methods dispatch by DISPID onto the same helpers
(`coord_value`, `set_coord_value`, `reset_board`). Methods that take
arguments (`SetPoint(index, x, y)`, DISPID 104) read them from
`DISPPARAMS::rgvarg` in reverse order and run through one helper
(`set_point`), which validates everything before writing, pushes one undo
snapshot and raises one `Change("point")`. `SetView(cx, cy, zoom)` (DISPID
106, added in 0.59.0) works the same way through `set_view`: the centre and
the zoom are validated together and written as one change — one undo step and
one `Change("view")` — and a view that is already the one asked for is no
change at all.

`HasIntersection` (DISPID 17, added in 0.41.0) is a read-only computed flag:
it runs `line_circle` and answers `VARIANT_TRUE`/`VARIANT_FALSE`, so the
`NaN` of `E_X`/`E_Y` does not have to be compared with itself. It has no
state, so nothing to persist or undo; `GetIDsOfNames` finds it through the
type library, whose `propget`-only declaration makes a `DISPATCH_PROPERTYPUT`
answer `DISP_E_MEMBERNOTFOUND`. `F_X`/`F_Y` (DISPID 19, 20) and
`HasSecondIntersection` (DISPID 21) are the same kind of computed value for
the second intersection (0.64.0): `F_X`/`F_Y` read `NaN` unless
`line_circle_both` returns two points, and `HasSecondIntersection` says when
they are numbers.

`GetTypeInfo`/`GetTypeInfoCount` load the control's own type library through`LoadRegTypeLib(LIBID_GeoBoardLib, 1, 0, LOCALE_USER_DEFAULT)`, falling back to
`LoadTypeLib` on the DLL itself, and answer with the `IGeoBoard` or the coclass
type info (`IProvideClassInfo2::GetClassInfo`, `GetGUID` → event IID).
`GetIDsOfNames` checks its own arguments before delegating to
`DispGetIDsOfNames` (finding 77): a null name array or id array is `E_POINTER`,
a count of zero or a null element of the name array is `E_INVALIDARG` with
nothing written, and the lookup itself (which is what makes the names
case-insensitive) still comes from the type library.

The event source is a small `IConnectionPoint` implementation holding one
`IDispatch*` sink. `Advise` asks the sink for `IDispatch` and answers
`CONNECT_E_ADVISELIMIT`/`CONNECT_E_CANNOTCONNECT` as appropriate. `fire_change`
calls `Invoke(1, …, DISPATCH_METHOD, [BSTR what])`; it is raised by
`end_drag(true)` ("drag", only when the drag moved the point — `m_dragPushed`,
finding 42), `set_coord_value` ("point") and `reset_board`
("reset"), after the state has changed and before the client is notified.

The object-level advisory connections (`IOleObject::Advise`, finding 59) are
a separate table of `IAdviseSink*` + token (up to 8), not the view advice
(`IViewObject2::SetAdvise`) and not the event connection point. `Save` with a
storage calls `OnSave` on each sink; `Close` honours its `dwSaveOption`
(finding 95): for `OLECLOSE_SAVEIFDIRTY` and `OLECLOSE_PROMPTSAVE` a dirty
object calls `IOleClientSite::SaveObject` while it is still running, and a
refused save returns that failure with the object still running and its site
still held; `OLECLOSE_NOSAVE` asks nothing and a clean object is never asked.
`Close` then calls `OnClose` and ends the connections (as the OLE advise
holder does, so a later `Unadvise` answers `OLE_E_NOCONNECTION`). `EnumAdvise` hands out an `IEnumSTATDATA` over a
snapshot, or `S_OK` with a NULL enumerator when nothing is connected — the
Windows `IOleAdviseHolder` answers `E_NOTIMPL` to that call, which is why the
connections are kept here instead of in the holder.

`notify_view_change` (the view advice from `IViewObject::SetAdvise`) holds the
sink and the `advf` flags in locals across the `OnViewChange` call: a sink may
call `SetAdvise` from inside the notification, so the ONLYONCE cleanup runs
only when `m_advise` is still that sink (finding 61).

A drag or pan pushes one undo snapshot when it first changes something. Any
change that replaces the state from outside the gesture — `pop_undo`,
`reset_board`, `reset_view`, `fit_view`, `set_coord_value`, `set_point`,
`start_fresh`, the arrow-key nudge, the wheel/`+`/`-` zoom, the keyboard pan,
`Snap` and a view property put (`set_view_value`) — calls `cancel_gesture()`
first, which clears the drag/pan state and releases the mouse capture
(findings 62, 64 and 67): the gesture's snapshot is gone with the change, so
the mouse can no longer go on dragging a point that could not be undone.
The two gestures are also exclusive of each other (finding 89):
`WM_MBUTTONDOWN` ends a running drag (`end_drag(true)`) before the pan takes
the capture, and `WM_LBUTTONDOWN` ends a running pan (`end_pan(true)`) before
the click selects. Without that, a pan started during a drag took the capture
and the left button's release never reached the drag, and a left press during
a pan released the capture and stopped the pan with the middle button still
down.

## Registration and the type library

`DllRegisterServer` writes the CLSID, `InprocServer32`, `Control`,
`Insertable`, `MiscStatus`, `ProgID`, `Version`, `TypeLib` and the ProgID key
under `HKCU\Software\Classes`, and registers the type library with
`RegisterTypeLibForUser` plus explicit `1.0\{0,409,user,system}\win32|win64`
entries. The explicit locale keys are not redundant: `RegisterTypeLibForUser`
writes only the neutral `0` key, and a machine-wide (HKLM) entry for another
locale — which happens when an older build of this control was installed
machine-wide — then wins for the locale a host asks for. The host gets the
stale library, whose coclass GUID no longer matches the registered CLSID, and
insertion fails with `TYPE_E_ELEMENTNOTFOUND` (0x8002802B). That failure was
seen here with a renamed CLSID and is fixed by writing the locale keys.

## Persistence

`IPersistStorage::Save` writes the four points as raw `Pt[4]` into the stream
`GeoBoard` of the control's storage inside the `.pptx`, and the view
(`cx`, `cy`, `zoom` and the grid step `snap` as four doubles) into
`GeoBoardView`; `Load` reads both back. `Load` starts from the default
construction and the default view, so a storage without the points stream, or
with a non-finite or out-of-bound point (`coord_usable`: finite and
|v| <= 1e6, the bound an automation write is held to as well), loads the
defaults rather than keeping what the
control held before (findings 38 and 51). The view stream is optional: a deck
written by an older build has only `GeoBoard`, loads its points and gets the
default view. A 24-byte view stream (three doubles, written before the grid
existed) loads its view with the grid off. A non-finite value, a view centre
past 1e6 (`coord_usable`, finding 56), a zoom outside
`[0.25, 8]` or a grid step `snap_usable` rejects (negative, finite but below
0.05 or above 5) in either stream is ignored, not trusted.
`Save` checks `Write` and `Commit` on both streams and answers `E_FAIL` when
either fails (a container that reads `S_OK` must be able to trust the deck).
`InitNew` and `Load` both call `start_fresh()`: default construction and view,
snapping off, empty history, no selection, no drag or pan in progress;
`InitNew` then marks the object dirty so the container saves it.

## The view

`ViewState { cx, cy, zoom }` feeds `make_view(w, h, vs)`: the world box is
`kViewW / zoom` by `kViewH / zoom` around the centre, and `view_scale` gives
pixels per unit. `px`/`py` place a world point in the client area with the
letterbox offset; the result is clamped to ±1e7 px so a point arbitrarily far
outside the view cannot overflow the cast to `int` (finding 53). `view_to_world` is their inverse, used by
dragging and by zoom-about-cursor. `zoom_about(w, h, x, y, zoom)` computes
the world point under the pixel first, then sets the centre so that point
stays under it; the wheel scales the zoom by `1.2^steps`, and a middle-button
drag shifts the centre by the cursor delta divided by the scale. A centre the
control moves itself is held to `±1e6` by `clamped_center` (finding 75): a
centre past the bound would be written to the presentation and then refused by
`Load`, so the deck would reopen at the default view. A pan that cannot move
the view any further (already at the bound) is no change: no undo step and no
`Change("view")`.

## Drag handling

The control window receives `WM_LBUTTONDOWN` / `WM_MOUSEMOVE` /
`WM_LBUTTONUP`. A point is grabbed if the click is within 12 px of its screen
position. While dragging, the point follows the cursor in world coordinates
(the same mapping `make_view` uses); `WM_LBUTTONUP` ends the drag, marks the
control dirty and tells the client through `IAdviseSink::OnViewChange` and
`IOleClientSite::SaveObject`, so the slide keeps the new state. With a grid
on (`m_snap > 0`) the dragged point is rounded to the nearest grid line on
every mouse move (`snap_coord`: `floor(v/step + 0.5) * step`), so the
selection marker never shows a half-grid position. The result is held to
±1e6 by `clamped_coord` (finding 76); so is the result of an arrow-key nudge,
so a point the user moves can never exceed what `Load` accepts (a coordinate
past the bound used to be saved and then refused on load, which dropped the
whole construction back to the default).

A click (or `WM_KEYDOWN` with Tab and Shift-Tab) selects a point into `m_sel`;
`draw_board` rings the selection in the window only (the EMF passes `-1`).
`WM_KEYDOWN` with an arrow moves the selected point by 0.1 world units (0.5
with Shift held) — one grid step (two with Shift) while the grid is on — and
also snaps the result, dirties the control and raises `Change("point")` the
same way an automation put does. `WM_GETDLGCODE` returns `DLGC_WANTARROWS | DLGC_WANTTAB` while a selection
exists and `DLGC_WANTTAB` alone when there is none: Tab is how a keyboard-only
user gets a selection at all, so the dialog manager must not take it first,
while the arrows stay the show's keys (next slide) until something is selected.
`+`/`-` zoom about the centre of the client area through `zoom_about`, `0`
calls `reset_view()`, `R` calls `reset_board()` and clears the selection, `G`
turns a 0.5 grid on and off, `F` calls `fit_view()` (the circle and the four
points inside the view with a tenth to spare; one undo step, no-op when
already framed), `Ctrl`+arrows pan the view through `pan_view`
(a tenth of the visible width/height, a fifth with Shift; no selection needed,
and it takes precedence over nudging, so `Ctrl`+arrow with a selection pans
instead of moving the point), `Esc` clears the selection, `Ctrl+Z` pops the
undo stack (left to the host when the stack is empty). A key with Ctrl or Alt
held other than those two (`Ctrl+Z`, `Ctrl`+arrows) is left to the host as
well (finding 60): the container's `TranslateAccelerator` runs before its own
message loop, so Ctrl+F, Ctrl+R, Ctrl+0 or Alt+F must not be taken by the
board.

Focus: a click on a point gives the control the focus (`SetFocus`); a click
away from the points, `R` and `Esc` (with a selection) hand it back to the
parent through `release_focus()`. A key the control does not use is reposted
to the parent (`pass_key`), so the slide window still gets the show's keys;
the host window comes from `host_window()`: `GetParent(m_hwnd)`, falling back
to the window `IOleInPlaceSite::GetWindow` gave us (`m_parent`) because in a
slide show the control's window has no parent (finding 29). `release_focus`
uses the same helper, so the focus really leaves the control in that case
(finding 50).
`IOleInPlaceActiveObject::TranslateAccelerator` sends the message to the same
key handler (`key_command`) the window uses: a key the control acts on is
consumed (`S_OK`) whether or not the control holds the focus, so the show's
keys work after a click that handed the focus back; a key it does not use
answers `S_FALSE` and the container handles it (next slide, Esc to end). That
is the path a container's message loop takes before its own window sees a
key, and it is the one that works when the container keeps the focus (verified
with `GetGUIThreadInfo` and with the smoke test's `G` key after `R`).

A gesture still in progress when the window is destroyed: `InPlaceDeactivate`
ends a drag through `end_drag(true)` (keeping what was dragged) and drops a
pan (`m_pan = 0`, capture released, `changed_view()` only when the pan really
moved the view — `m_panPushed`), before destroying the window. Otherwise a
middle-button pan cut short by a slide change went on
panning the view on mouse moves with no button held after the control was
reactivated (finding 27 in [`audit.md`](audit.md)).

The focus across a reactivation: `InPlaceDeactivate` records whether the
control's window held the keyboard (`m_restoreFocus = GetFocus() == m_hwnd`);
`ActivateInPlace`, after `ShowWindow`, calls `SetFocus(m_hwnd)` when it did.
PowerPoint does not put the focus back into the new window it asks for, so
without this every key after a slide change went to the slide show instead of
the board (finding 28).

## Undo

`Snapshot { Board b; ViewState v; double snap; }` and a fixed ring of
`kUndoDepth = 32` snapshots (`m_undo`, `m_undoN`). `push_undo()` saves the
state a change is about to replace and drops the oldest snapshot when the ring
is full; `pop_undo()` restores all three parts, marks the control dirty,
invalidates, notifies the view change and raises `Change("undo")`; with an
empty stack it returns false, which lets the key fall through to the host
(`Ctrl+Z` in `key_command`) and makes `Undo()` answer `S_FALSE`. Every change
point calls `push_undo()` only when the value really changes (`set_coord_value`,
`set_view_value`, `set_snap_value`, `zoom_about`, `reset_view`, `reset_board`,
`nudge_sel`), and the same "only when it changes" rule covers the rest of the
notification: a no-op write raises no `Change`, marks nothing dirty and does
not call `OnViewChange`/`SaveObject` (finding 35). A drag or a pan is one gesture and one undo step: the first
`WM_MOUSEMOVE` that really moves the point or the view pushes
(`m_dragPushed` / `m_panPushed`, cleared in `WM_LBUTTONDOWN` / `WM_MBUTTONDOWN`),
and the rest of the gesture does not. With a grid on the snapped point is
compared with the point being dragged first (`same_point`), so a drag that
stays inside one cell pushes nothing and costs no undo step (finding 30). The
stack lives in the control, not in the slide: `IPersistStorage` stores the
construction and the view, not the history, and `Load` clears the history and
the selection once it has read the streams (finding 31).

Redo (0.42.0) is a second ring of the same size (`m_redo`, `m_redoN`) that
`pop_undo()` fills with the state it replaces before restoring the undo
snapshot; `redo()` moves the state it replaces onto the undo ring and
restores the newest redo snapshot, raising `Change("redo")` with the same
dirty/invalidate/view notification as undo. `push_undo()` clears the redo
ring on every new change (there is no more future to walk into), and
`DISCARDUNDOSTATE`, `InitNew` and `Load` clear both. `Ctrl+Y` and
`Ctrl+Shift+Z` in `key_command` call `redo()` and fall through to the host
when the ring is empty, the same rule `Ctrl+Z` follows.

## Files

- `src/geo_ctl.cpp` — everything: model, drawing, the COM object, the
  automation surface and event source, the class factory, registration.
- `src/geo_ctl.idl` — the type library: dual `IGeoBoard`, the
  `IGeoBoardEvents` source, the coclass linking CLSID, LIBID and the names.
- `src/geo_ctl.def` — exports `DllGetClassObject`, `DllCanUnloadNow`,
  `DllRegisterServer`, `DllUnregisterServer` as `PRIVATE`.
- `src/geo_ctl.rc` — resource id 1 is the type library, plus version info and
  the property page dialog `IDD_GEOPROP`. The version info's fixed
  `FILEVERSION` and `PRODUCTVERSION` fields are bumped together with the two
  strings (finding 87: `PRODUCTVERSION` was left at 0.25.0.0 while everything
  else moved on).
- `src/geo_prop.h` — the page dialog's `IDD_GEOPROP` and field IDs, included
  by both the resource script and the code so they cannot drift apart.
