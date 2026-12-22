# Code audit

Reviewed `src/geo_ctl.cpp` end to end against the COM contracts Office uses
(see `architecture.md`). Each finding lists what was wrong, how it was fixed,
and how it was checked.

The findings are in the order they were written: 1-19 were the first pass and
the scripting round, then each later round added its own block at the top of
the file (findings 20-96, newest first; feature rounds are titled `Added` and
carry no finding number).

## Fixed (HIMETRIC bounds round)

### 96. IViewObject::Draw took lprcBounds as device pixels instead of HIMETRIC units

`IViewObject::Draw` receives `lprcBounds` in **HIMETRIC** units (0.01 mm) —
the same units `IOleObject::SetExtent` and `IViewObject2::GetExtent` exchange.
The control passed the rectangle straight to `RenderToDC` as device pixels.
A container that asked for the control at its own reported extent (the
default is 14816 × 9525 HIMETRIC, about 560 × 360 pixels at 96 dpi) was given
a 14816 × 9525 pixel picture, of which the DC showed only the top-left
corner; a container asking for a small HIMETRIC rectangle (800 × 600, about
30 × 22 pixels) got the whole picture squeezed into that corner and the rest
of its DC painted over. The picture was the right size only when the
rectangle happened to be given in pixels, which is not the contract.

- Fix: `Draw` converts the rectangle's position and size from HIMETRIC to
  pixels with the DC's DPI (`GetDeviceCaps(LOGPIXELSX/Y)`, 96 dpi when a DC
  reports nothing) before calling `RenderToDC`, with 64-bit intermediate math
  so a `LONG_MAX` rectangle cannot overflow. The size is capped at
  `kMaxPixels` a side (the limit `pixel_size` already applies) and the
  position is held to the same range, so the integer rectangle cannot
  overflow either; a rectangle of zero size draws nothing and answers `S_OK`.
  The `DV_E_LINDEX`, `DV_E_DVASPECT` and `E_POINTER` refusals are unchanged
  and still happen before any conversion.
- Checked: `tools\selftest.cpp` gains `himetric_bounds` (the pixel request
  written in HIMETRIC) and `drawn_outside_bounds` (draws, then counts
  non-white pixels inside and outside the rectangle's pixel size). A
  400 × 300 DIB drawn with 800 × 600 HIMETRIC has pixels inside that ~30 ×
  22 area and none outside; drawing at the size `GetExtent` reports
  (14816 × 9525) fills the 560 × 360 DIB and leaves nothing outside. The
  Draw checks that already existed now ask in HIMETRIC as well: the four
  Draw-using checks (grid at the default view, grid at zoom 0.25, the
  client-DC paint with a far-away point, `lindex -1`) all failed against the
  old DLL (`353 checks, 6 failed`) and pass with the conversion
  (`353 checks, 0 failed`, was 351). `scripts\smoke-test.ps1` re-run in
  PowerPoint after register: all twenty-one checks `True`.


### 95. Close ignored its dwSaveOption: a dirty object was closed without ever asking the container to save it

`IOleObject::Close(DWORD dwSaveOption)` says what is to happen to the
object's changes on the way from the running state to the loaded state.
`OLECLOSE_SAVEIFDIRTY` asks for a dirty object to be saved first,
`OLECLOSE_PROMPTSAVE` asks the object to prompt (Office's own user model: for
an in-place object, prompt through the container), and `OLECLOSE_NOSAVE`
drops the changes. The control ignored the argument completely: it
deactivated, dropped its client site and answered `S_OK` for every value. A
container that asked for a save on close was never told
(`IOleClientSite::SaveObject`) that the object still had changes, and the
unapplied edit went away with the object.

- Fix: `Close` looks at `saveOption`. When the object is dirty and the option
  is not `OLECLOSE_NOSAVE`, it calls `IOleClientSite::SaveObject` **before**
  leaving the running state, and returns the failure without closing when the
  container refuses the save (the container decides what to do, as the OLE 2
  user model describes; `OLE_E_PROMPTSAVECANCELLED` is the container's own
  way of saying the user cancelled). A clean object asks for nothing, and
  `OLECLOSE_NOSAVE` never calls the container. Deactivation, dropping the site
  and the `OnClose` advise notification are unchanged.
- Checked: `tools\selftest.cpp` creates fresh instances
  (`CoCreateInstance(CLSID_GeoBoard, …)`), marks them dirty with `InitNew`
  and gives them a fake client site. `Close(OLECLOSE_SAVEIFDIRTY)` on a dirty
  object makes the site hear exactly one `SaveObject`, and the site is gone
  afterwards; `Close(OLECLOSE_NOSAVE)` on a dirty object hears none; a clean
  object (`Save(NULL)` clears the flag) hears none for `SAVEIFDIRTY` too; with
  the site refusing the save, `Close(OLECLOSE_PROMPTSAVE)` returns `E_FAIL`,
  the object is still in place active and its client site is still there.
  With the save call disabled the build fails two checks
  (`351 checks, 2 failed`); with the fix `351 checks, 0 failed` (was 347).
  `scripts\smoke-test.ps1` re-run in PowerPoint after register: all
  twenty-one checks `True`. One earlier run of the same build reported 15
  `True`; repeating the script on the unchanged DLL gave 21, so the smoke's
  posted input, not this fix, was the variable.

## Fixed (page tab switch round)

### 94. Deactivate threw away an edit that had not been applied yet, and Activate reloaded the old value over it

A property frame deactivates a page when the user switches to another tab and
activates it again on the way back. `Deactivate` destroyed the dialog and
`Activate` reloaded every field from the objects, so a value typed but not yet
applied was gone. The page still called itself dirty (`IsPageDirty` answered
`S_OK`) and the page site had heard `PROPPAGESTATUS_DIRTY` on the edit and
nothing since, so an `Apply` after the switch re-read the reloaded fields and
wrote nothing, while the frame believed there were changes pending.

- Fix: `Deactivate` remembers the text of each field the user had edited
  (`m_keep`/`m_keepSet`) before the dialog goes; `Activate` lets the dialog
  load the objects' values as before and then puts the kept text back, with
  the edited flags set again and no further `PROPPAGESTATUS_DIRTY` (the site
  already heard it when the user typed). `SetObjects` clears the kept values:
  a reload of different objects replaces the edits. `Apply` still parses the
  dialog's text, so a kept value that is not a number is still refused there.
- Checked: `tools\selftest.cpp` after the finding-83 block edits `A_X` to
  `-0.25`, calls `Deactivate` and `Activate`: the field shows `-0.25`, the
  page is still dirty and the fake page site got no new `OnStatusChange`
  call; `Apply` then writes `-0.25` into the control and the site hears
  `PROPPAGESTATUS_CLEAN`. With the keep disabled the build fails both checks
  (`347 checks, 2 failed`); with the fix `347 checks, 0 failed` (was 345).
  `scripts\smoke-test.ps1` re-run in PowerPoint: all twenty-one checks `True`.

## Fixed (page reload round)

### 93. SetObjects dropped a dirty page's edits without telling the page site the page was clean again

`GeoPropPage::SetObjects` clears `m_dirty` and reloads the fields from the
objects, which replaces whatever the user had typed. A frame that had heard
`PROPPAGESTATUS_DIRTY` on the edit heard nothing when the edit was discarded:
it went on showing the page as having unsaved changes, and the next OK in the
sheet would act on that stale state. Finding 92 had fixed the same silence
after `Apply`; this is the other place the page clears its own dirty flag.

- Fix: `SetObjects` remembers whether the page was dirty, clears the flag and
  loads the fields, then reports `PROPPAGESTATUS_CLEAN` to the page site when
  the page had been dirty. A page that was already clean (the ordinary load
  after `Activate`) tells the site nothing, so no needless status change is
  sent.
- Checked: in the same `FakePageSite` block of `tools\selftest.cpp`, after the
  finding-92 sequence: an edit makes the site hear `DIRTY` (call 3), then
  `SetObjects(1, objs)` makes it hear `CLEAN` (call 4), with the field loaded
  back from the control (`0.75`) and `IsPageDirty() == S_FALSE`. Without the
  status call the build fails only this check (`345 checks, 1 failed`); with
  the fix `345 checks, 0 failed` (was 344). `scripts\smoke-test.ps1` re-run
  in PowerPoint: all twenty-one checks `True`.

## Fixed (page status round)

### 92. A successful Apply told the page site the page was clean with a flag of zero, which says nothing

`GeoPropPage::Apply` cleared its own `m_dirty` and then called
`m_site->OnStatusChange(0)`. `IPropertyPageSite::OnStatusChange` takes a
`PROPPAGESTATUS` bitmask: `PROPPAGESTATUS_DIRTY` (0x1) while the page has
unsaved edits, `PROPPAGESTATUS_VALIDATE` (0x2), `PROPPAGESTATUS_CLEAN` (0x4)
once the edits have been applied. `mark_dirty()` passed `DIRTY`, so a frame
heard that the page became dirty; after `Apply` it heard zero — no flag at all
— and a frame that follows the status instead of calling `IsPageDirty` kept
the page marked as having unsaved changes. `tools\selftest.cpp` had no page
site at all, so nothing tested what the page reports.

- Fix: `Apply` reports `PROPPAGESTATUS_CLEAN` (0x4) after a successful apply.
  A refused apply still reports nothing and the page stays dirty.
- Checked: a fake page site (`FakePageSite`, implementing
  `IPropertyPageSite`) in `tools\selftest.cpp` counts the `OnStatusChange`
  calls and keeps the flags of the last one: loading the fields through
  `SetObjects` tells the site nothing (0 calls), editing a field tells it
  `PROPPAGESTATUS_DIRTY` (1 call), and a successful `Apply` tells it
  `PROPPAGESTATUS_CLEAN` (2 calls), with the value written into the control
  (0.75) and `IsPageDirty() == S_FALSE`. With `OnStatusChange(0)` put back the
  build fails only the clean check (`344 checks, 1 failed`); with the fix
  `344 checks, 0 failed` (was 341). `scripts\smoke-test.ps1` re-run in
  PowerPoint: all twenty-one checks `True`.

## Added (type library round)

The control's surface is written down three times: in `geo_ctl.idl`, as the
class's pure virtuals in `geo_ctl.cpp`, and as the struct `tools\selftest.cpp`
calls through. Nothing checked that the registered type library agrees with
either, so a member inserted in the wrong place — which still compiles — would
call the neighbouring function from a script and no test would notice.

- New check in `tools\selftest.cpp` (335 → 341 checks): the registered type
  library is loaded with `LoadRegTypeLib` (the lookup a host performs, not the
  DLL's own file), and `IGeoBoard`'s 47 functions are walked with
  `GetFuncDesc`/`GetNames`: the 7 `IUnknown`/`IDispatch` methods first, then
  the control's own 40 in vtable order, comparing each name and DISPID with
  the list the documentation names. Every `put` must belong to a writable
  property (the eight point coordinates, the view centre, the zoom, the grid
  step), and there must be twelve of them — a put of a read-only member or a
  missing get/put pair is a wrong row.
- Also checked: with the four free points, the view and the grid set to
  distinct values, every one of the 17 readable numeric properties read
  through the interface pointer equals the same property read through
  `IDispatch::Invoke` at the DISPID `GetIDsOfNames` gave, so a member swapped
  for its neighbour in the IDL can not pass.
- `tools\selftest.cpp` 341 checks, 0 failed. Smoke all twenty-one checks
  `True`.

## Fixed (clip rect round)

### 91. `SetObjectRects` showed the whole control when the clip rect missed it

`IOleInPlaceObject::SetObjectRects` must clip the in-place window to the
intersection of the position rectangle and the clip rectangle. Finding 71 gave
the window a region for a partial clip, but the test for "the clip changes
anything" was `IntersectRect(...) && !EqualRect(...)`: when the clip rectangle
did not meet the position rectangle at all, the empty intersection was read as
"no clip", the region was dropped (`SetWindowRgn(m_hwnd, NULL, TRUE)`) and the
whole window stayed on screen — drawn over the part of the host the container
had clipped it to.

- Fix: the three cases are told apart in `SetObjectRects` now. No clip, or a
  clip that covers the position rect, drops the region; a clip that meets the
  position rect sets the intersection's region (as before); a clip that does
  not meet it sets an empty region (`CreateRectRgn(0, 0, 0, 0)`), which hides
  the window until a later call gives it one back.
- Checked: `tools\selftest.cpp` (334 → 335 checks): position (10,20)-(310,220)
  with the clip rect (400,400)-(500,500) — `GetWindowRgn` answers `NULLREGION`
  instead of `ERROR`. The check **fails without the fix** (`335 checks, 1
  failed` against the 0.64.0.0 DLL); with it `335 checks, 0 failed`.
  `scripts\smoke-test.ps1` re-run: twenty-one checks `True`.
- Also this round: `SetObjectRects` writes the two rectangles it was given to
  the `GEOCTL_TRACE` log, the switch that is how this was looked at.

## Added (second intersection round)

### 0.64.0 — the second intersection F of line CD with the circle

Not a fix: a secant meets the circle at two points, and `E_X`/`E_Y` named only
the first end of the chord (the root with the smaller parameter along C → D).
A lesson about chords, the power of a point or the two intersections of a
line and a circle could not say where the other one is.

- Change: three new read-only `propget`s, declared after `SetView` in
  `geo_ctl.idl` and the class so the existing vtable slots keep their order:
  `F_X` (DISPID 19), `F_Y` (DISPID 20) and `HasSecondIntersection` (DISPID 21,
  `VARIANT_BOOL`). `F_X`/`F_Y` read `NaN` when the line is a tangent (E only)
  or misses the circle; like `E_X`/`E_Y` they are derived from the four free
  points and store nothing, so nothing changes in the persistence streams, the
  undo history or the `Change` events.
- The roots are told apart by the chord between them: at a chord shorter than
  `1e-9` world units (a tangent, up to rounding) there is one intersection and
  `HasSecondIntersection` is `FALSE`. `line_circle` now calls
  `line_circle_both`, so `E` and `HasIntersection` keep their old answers.
- Drawn: the second intersection is a filled dot in a different colour
  (`RGB(147, 51, 234)`) with the label `F`, only when the line is a secant
  (E is unchanged). The property page gains a read-only `F` row below `E`
  (`x, y` at `%.6g` or `none`), filled by `load_fields()`. The template grows
  from 152 to 168 DLU and `kPropDluH` with it.
- Checked: `tools\selftest.cpp` (324 → 334 checks, 0 failed): on the default
  construction both E and F lie on the circle at A and on line CD (derived from
  the four coordinates alone) and are apart; a tangent gives
  `HasSecondIntersection = FALSE`, `F_X` NaN and E on the circle; a line that
  misses the circle gives all three NaN; `GetIDsOfNames` 19/21 and `Invoke`
  read `VT_R8` / `VT_BOOL`, a put on `F_X` is refused with
  `DISP_E_MEMBERNOTFOUND`, and a null out pointer gives `E_POINTER`; the page
  shows F as `x, y`, `none` when the line misses the circle, and again after
  `Reset()`; the layout check covers the fifteen children inside the size
  `GetPageInfo` reports. Smoke re-run: twenty-one checks `True`.

## Fixed (aggregation round)

### 90. `IClassFactory::CreateInstance` ignored the COM aggregation rules

The control is created aggregated by Office, and the COM rules for aggregation
are explicit: an object that does not support aggregation must answer
`CLASS_E_NOAGGREGATION` when an outer unknown is passed, and when an aggregable
object is created with an outer, the requested interface must be
`IID_IUnknown` — the creation must fail with `E_NOINTERFACE` for anything else.
The factory did neither.

- The property page class (`CLSID_GeoPropPage`) was created through the same
  factory, which ignored `pUnkOuter` for it: `CreateInstance(outer,
  IID_IUnknown, ...)` handed back a plain, non-aggregated page object, and the
  caller then released it through an outer unknown that never knew about it.
- An aggregable control created with `CreateInstance(outer, IID_IGeoBoard,
  ...)` answered `S_OK` and handed out an interface of the inner object; the
  rules say the creation must fail with `E_NOINTERFACE` when the requested
  interface is not `IID_IUnknown`.
- A refusal did not clear `*ppvObject`: a caller's always-initialise-your-out-
  parameters host read a stale pointer as if it were a created object. The
  contract says `*ppvObject` is set to `NULL` when the object does not support
  the request.
- Fix: the factory knows whether the class it makes supports aggregation
  (`Factory(make, aggregable)`, true for the control, false for the property
  page). `CreateInstance` sets `*ppv = NULL` first, returns
  `CLASS_E_NOAGGREGATION` for an outer unknown on the page class and
  `E_NOINTERFACE` for an outer unknown with any interface but `IID_IUnknown`,
  before any object is created.
- Checked: `tools\selftest.cpp` (321 → 324 checks): a `FakeOuter` passed to the
  control's factory with `IID_IGeoBoard` answers `E_NOINTERFACE` and leaves
  the out pointer `NULL`; the same outer with `IID_IUnknown` succeeds; the page
  class with the same outer answers `CLASS_E_NOAGGREGATION`. Against the
  0.62.0.0 DLL the first and the third fail (`324 checks, 2 failed`: the
  aggregated creation asked for an interface other than IUnknown was
  accepted, and the page class accepted an outer unknown). With the fix
  `324 checks, 0 failed`. Smoke re-run: twenty-one checks `True`.

## Fixed (gesture round)

### 89. A mouse gesture started during another one left the first one running

The control has two mouse gestures: a left-button drag that moves a point
(`m_drag`) and a middle-button pan that moves the view (`m_pan`). Neither start
looked at the other, so pressing one button while the other gesture was running
mixed the two.

- A middle-button press during a left drag started the pan and took the mouse
  capture; the pan ended when the middle button came up, and the drag was only
  cleared as a side effect of the capture loss. Worse, the pan that replaced
  the drag's state ran with the drag's snapshot: moving the middle button
  moved the view, and the left button's release never reached the drag (its
  capture was gone).
- A left-button press during a middle-button pan ended the pan (the release of
  the capture on the click) although the middle button was still down: the
  middle drag no longer moved the view.
- Fix: a gesture ends when the other one starts. `WM_MBUTTONDOWN` ends a
  running drag with `end_drag(true)` (the point keeps where it was dragged to,
  and `Change("drag")` fires if it moved) before the pan takes the capture;
  `WM_LBUTTONDOWN` ends a running pan with the new helper `end_pan(true)` (the
  view keeps where it was panned to, one `Change("view")` if it moved) before
  the click selects. `end_pan` replaces the three copies of the pan-ending
  code (`WM_MBUTTONUP`, `WM_CAPTURECHANGED`/`WM_CANCELMODE`, and
  `InPlaceDeactivate`), which kept finding 39's rule that a pan that never
  moved the view is no change.
- Checked: `tools\selftest.cpp` (319 → 321 checks) drags A with the left
  button, presses the middle button and pans, lets both buttons up, then sends
  a plain mouse move: the point must not move again. The second check starts a
  middle-button pan, presses the left button, and moves with the middle button:
  the view must not move. Against the 0.61.0.0 DLL both fail (`321 checks, 2
  failed`: the plain move after the pan dragged A to the cursor, and the middle
  move panning again moved `ViewCenterX` from 2.34 to 7.01). With the fix
  `321 checks, 0 failed`. Smoke re-run: twenty-one checks `True`.

## Fixed (named arguments round)

### 88. IDispatch::Invoke ignored named arguments

Every member of `IGeoBoard` is positional, and the one named argument the
IDispatch contract defines is the `DISPID_PROPERTYPUT` entry every property put
carries. The control never looked at `DISPPARAMS::cNamedArgs` or
`rgdispidNamedArgs`, so a call that carried a named argument was treated as a
positional one: `Invoke(B_X, PROPERTYGET)` with a named argument answered
`S_OK` and the value (the name was silently dropped), `Invoke(Reset, METHOD)`
with a named argument ran `Reset` and moved the construction, and a put whose
named argument was not `DISPID_PROPERTYPUT` wrote the value anyway. The
contract's answer for an implementation without named arguments is
`DISP_E_NONAMEDARGS`.

- Fix: `Invoke` refuses a call whose `cNamedArgs` is not the property-put form
  (`cNamedArgs == 1` with `rgdispidNamedArgs[0] == DISPID_PROPERTYPUT` on a
  `DISPATCH_PROPERTYPUT`) with `DISP_E_NONAMEDARGS`, before any work is done.
  A bare put with `cNamedArgs == 0` is still accepted, because a minimal host
  may not fill the put entry in.
- Checked: `tools\selftest.cpp` (315 → 319 checks) puts a property, reads a
  property and calls `Reset` with named arguments. Against the 0.60.0.0 DLL
  three of the four fail (`319 checks, 3 failed`: the misnamed put was written,
  the named read answered `S_OK` with a value, the named `Reset` ran); the
  fourth — the canonical `DISPID_PROPERTYPUT` put — passes before and after and
  guards the lenient form. With the fix `319 checks, 0 failed`. Smoke re-run:
  twenty-one checks `True`.

## Fixed (version resource round)

### 87. The fixed ProductVersion field of the DLL said 0.25.0.0

The version resource's two strings (`FileVersion`, `ProductVersion`) were
bumped with every release, and so was the fixed `FILEVERSION` field, but the
fixed `PRODUCTVERSION` line of `geo_ctl.rc` was never touched after 0.25.0.0.
`GetFileVersionInfo` + `VerQueryValue("\\")` on a 0.59.0.0 DLL returned
`dwProductVersion` = 0.25.0.0 while `dwFileVersion` and both strings said
0.59.0.0 — a tool comparing the two, or reading only the binary field (the
Windows Details tab and installers do read both), saw a version from forty
releases earlier.

- Fix: `PRODUCTVERSION` is bumped with `FILEVERSION` and the strings. This
  release is 0.60.0.0 in all four places.
- Checked: `tools\selftest.cpp` (313 → 315 checks) reads the loaded DLL's own
  version resource and checks that the fixed `FileVersion` and `ProductVersion`
  fields name the same release, and that the two strings match the fixed
  fields. Against the 0.59.0.0 DLL both checks fail (`315 checks, 2 failed`:
  fixed FileVersion 0.59.0.0 vs ProductVersion 0.25.0.0, and the ProductVersion
  string 0.59.0.0 vs its field); with the bump `315 checks, 0 failed`. The
  selftest now links `version.lib`. Smoke re-run: twenty-one checks `True`.

## Added (view batch round)

### `SetView(cx, cy, zoom)`: the whole view in one call (0.59.0)

The view is three separate properties (`ViewCenterX`, `ViewCenterY`, `Zoom`).
A script that frames a construction has to make three puts: three undo steps
and three `Change("view")` events, and a refused third value (a zoom outside
[0.25, 8], say) leaves the first two already written — a half-set view that
no single `Undo` takes back. `SetPoint` (0.40) solved the same problem for a
point's two coordinates.

- Added: `SetView([in] double cx, [in] double cy, [in] double zoom)`, DISPID
  106, declared after `Redo` in `geo_ctl.idl` so the existing vtable slots
  keep their order. The values are checked first (`coord_usable` on both
  coordinates, the zoom in [0.25, 8]) and written together: one undo snapshot,
  one `Change("view")`. A view already equal to the one asked for is a no-op,
  like each single put. `E_INVALIDARG` through the interface and
  `DISP_E_BADPARAMCOUNT` through `IDispatch` for a refused value; `IDispatch`
  reads the arguments in reverse order like `SetPoint`.
- Checked: `tools\selftest.cpp` (304 → 313 checks, 0 failed): `GetIDsOfNames`
  finds `SetView` at 106, `Invoke` sets the centre and zoom in one call, one
  `Undo` restores the previous view with no second undo step, a zoom of 9 or
  a centre of 1e9 is refused with the view unchanged, two arguments are
  `DISP_E_BADPARAMCOUNT` with nothing changed, the view already shown is a
  no-op, and the vtable call sets and refuses the same way. Against the 0.58.0
  DLL the four `IDispatch` checks fail (`311 checks, 4 failed` — the method is
  not in the type library at all, so the name lookup fails and the invoke
  answers `DISP_E_MEMBERNOTFOUND`). Smoke re-run: twenty-one checks `True`.

## Fixed (enumeration direction round)

### 86. `EnumFormatEtc` answered `E_NOTIMPL` for a direction that is not a direction

`IDataObject::EnumFormatEtc` documents two different refusals: `E_INVALIDARG`
for a `dwDirection` that is not one of the defined values, and `E_NOTIMPL` for
a valid direction the object does not support. The control tested only
`direction != DATADIR_GET` and answered `E_NOTIMPL` for everything else, so a
caller that passed 3 or 7 was told the direction had been understood and simply
was not offered.

- Fix: `EnumFormatEtc` answers `E_INVALIDARG` (with `*ppem` set to `NULL`)
  unless the direction is `DATADIR_GET` or `DATADIR_SET`; `DATADIR_SET` still
  answers `E_NOTIMPL`, because `SetData` is not implemented.
- Checked: `tools\selftest.cpp` (302 → 304 checks, 0 failed): directions 3 and
  7 both answer `E_INVALIDARG` and leave the out pointer `NULL`. Against the
  0.57.0 DLL both fail (`304 checks, 2 failed`: both answered `E_NOTIMPL`).
  Smoke re-run: twenty-one checks `True`.

## Fixed (canonical format round)

### 85. `GetCanonicalFormatEtc` said the format differed when the copy was the same, and never checked `lindex`

The documented simple implementation of `GetCanonicalFormatEtc` for an object
with no device-specific renderings is: copy the input, store `NULL` in `ptd`,
return `DATA_S_SAMEFORMATETC`. The control answered `S_OK` — "the returned
format differs from the one passed" — exactly when the input's `ptd` was already
`NULL`, while returning `DATA_S_SAMEFORMATETC` only when a device was given: the
two cases were swapped. It also copied any `lindex` through, where the
documented answer for a value other than -1 is `DV_E_LINDEX`.

- Fix: `GetCanonicalFormatEtc` refuses `lindex != -1` with `DV_E_LINDEX`
  (output zeroed, nothing else written), and otherwise copies the input, clears
  `ptd` and answers `DATA_S_SAMEFORMATETC` for both `ptd` cases.
- Checked: `tools\selftest.cpp` (300 → 302 checks, 0 failed): an input with no
  device is answered `DATA_S_SAMEFORMATETC` with the format copied and `ptd`
  cleared, and an input with `lindex` 0 gets `DV_E_LINDEX`. Against the 0.56.0
  DLL both fail (`302 checks, 2 failed`: `S_OK` for the first, `S_OK` with a
  copy for the second). Smoke re-run: twenty-one checks `True`.

## Fixed (riid round)

### 84. `GetIDsOfNames` and `Invoke` ignored `riid`

Both `IDispatch` entry points take an interface identifier that the contract
reserves: it must be `IID_NULL`, and `Invoke`'s documented return list has
`DISP_E_UNKNOWNINTERFACE` for any other value. The control ignored the
parameter in both methods: an `Invoke` naming `IID_IDispatch` put the property
and a `GetIDsOfNames` naming it resolved the name, so a caller that passed the
wrong identifier was told the call had been made on an interface it never
named.

- Fix: `GetIDsOfNames` and `Invoke` both answer `DISP_E_UNKNOWNINTERFACE` for a
  `riid` other than `IID_NULL`, checked before any lookup or write.
- Checked: `tools\selftest.cpp` (298 → 300 checks, 0 failed): a `GetIDsOfNames`
  with `IID_IDispatch` writes no DISPID and answers `DISP_E_UNKNOWNINTERFACE`,
  and an `Invoke` put with `IID_IDispatch` answers the same and leaves `B_X` at
  its value. Against the 0.55.0 DLL both fail (`300 checks, 2 failed`: the
  lookup resolved and the put wrote 6.25). Smoke re-run: twenty-one checks
  `True`.

## Fixed (multi-object apply round)

### 83. The property page wrote only the first of the objects it was given

`IPropertyPage::SetObjects` takes every object the frame has selected; a
container with two GeoBoards selected in one slide gives the page both, and
`Apply` is expected to write the edit into all of them. The page kept the
whole array but `Apply` then went through `target()`, which is the first
object only: the second control took nothing and nothing said so. `load_fields`
had the same bias (it showed the first, which is right) but `Apply` copied
that.

- Fix: `Apply` validates the fields once and then writes every object in
  `m_objects` that answers `IGeoBoard` (each put into each object, so each one
  gets its own undo step and `Change`, as scripting would make them), after
  first making sure at least one target exists. Nothing is written when a field
  is refused, for any object.
- Checked: `tools\selftest.cpp` (296 → 298 checks, 0 failed): with the page
  given the control and a second instance, an edited field reaches both, and a
  refused zoom writes nothing into either (both keep their own zoom and the
  edited value). Against the 0.54.0 DLL both fail (`298 checks, 2 failed`): the
  second instance kept its old value. Smoke re-run after the fix: twenty-one
  checks `True`.

## Fixed (Invoke flags round)

### 82. `IDispatch::Invoke` accepted `wFlags` values that describe no member

`Invoke` looked at the flags only to pick a branch and ignored the rest of
what they mean: a call with `DISPATCH_PROPERTYPUTREF` was treated exactly like
`DISPATCH_PROPERTYPUT`, so a reference assignment to a `VT_R8` property wrote
the number (a putref is only valid for a property that takes an object
reference); a call with an empty `wFlags` fell through to the property gets
and returned the value — a call that says nothing about what it wants
answering as a get; and a property named with `DISPATCH_METHOD` alone ran no
method and answered `S_OK` with an empty result, where `DISP_E_MEMBERNOTFOUND`
is what that name has. A probe against the 0.53.0 DLL showed the difference:
for a put of `2` with flags `0x8` (putref), `0x1` (method) and `0x0` (nothing)
the control answered `S_OK` and `B_X` read back `2`, while the same calls
through `ITypeInfo::Invoke` answered `DISP_E_MEMBERNOTFOUND`,
`DISP_E_MEMBERNOTFOUND` and `E_INVALIDARG`.

- Fix: `Invoke` refuses a `wFlags` with none of the four dispatch bits
  (`E_INVALIDARG`), refuses `DISPATCH_PROPERTYPUTREF` on every member
  (`DISP_E_MEMBERNOTFOUND` — no property of this control is an object
  reference), and refuses a property called with `DISPATCH_METHOD` alone after
  the method branch has had its run (`DISP_E_MEMBERNOTFOUND`). `METHOD |
  PROPERTYGET` on a property still reads it, which is the form the
  documentation allows for a property that also has a method of the same name.
- Checked: `tools\selftest.cpp` (292 → 296 checks, 0 failed): putref on `B_X`
  is refused and `B_X` keeps its value, `wFlags` 0 answers `E_INVALIDARG`,
  `METHOD` alone on a property answers `DISP_E_MEMBERNOTFOUND`, and
  `METHOD|PROPERTYGET` still returns the property. Against the 0.53.0 DLL all
  four fail (`296 checks, 4 failed`, every one answered `S_OK`). Smoke re-run:
  twenty-one checks `True`.

## Added (derived values round)

### The property page now shows the radius and E

The page edited the four points, the view and the grid step, but two values
it already had the data for were missing: the radius of the circle (from A
and B) and the intersection E of line CD with it. A teacher opening the page
could see where the points were but not what they come to — the picture has
to be looked at for that, and `E_X`/`E_Y` are `NaN` when the line misses the
circle, which a script had to test through `HasIntersection` first.

- Change: the dialog gains two rows at the bottom — `Radius` (one
  `LTEXT`, `%.6g`) and `E` (`x, y` at the same precision, or `none` when
  `HasIntersection` is `VARIANT_FALSE`). The labels are read-only: they carry
  `LTEXT`, so `WM_COMMAND` never sees an `EN_CHANGE` for them and they are
  not in the `m_edited` range, so no `Apply` writes them. Both are filled by
  `load_fields()`, which runs whenever the page loads its object, is
  activated, or has just applied — the values always describe the control as
  it is now. Reaching them needed only the existing `IGeoBoard`: `Radius`,
  `HasIntersection`, `E_X`, `E_Y`.
- The template grows from 140 to 152 DLU and `kPropDluH` with it, so
  `PROPPAGEINFO::size` still contains every row; the extra rows are checked
  against that size too.
- Checked: `tools\selftest.cpp` (288 → 292 checks, 0 failed): the page shows
  the radius as `Radius` reads it, shows E in the `x, y` form, says `none`
  when C and D are moved to miss the circle, and shows E again after
  `Reset()`. Against the 0.52.0 DLL all four fail (`292 checks, 4 failed`:
  the labels were empty). The layout check now covers fourteen children at the
  size `GetPageInfo` reports; smoke re-run: twenty-one checks `True`.

## Fixed (user type name round)

### 81. `IOleObject::GetUserType` ignored `dwFormOfType`

`GetUserType` discarded its first parameter and answered `"GeoBoard"` for
every form. The three `USERCLASSTYPE` forms exist for three different places
in the user interface — the full name in an Insert Object list, a short name
(at most 15 characters) for popup menus and the Links dialog, the name of the
application servicing the class for result text — and the contract's own
fallback is the *lowest-numbered* entry, i.e. the full name, for a form the
registry has no entry for. A container that asked for the full name of the
class was told the same string as the one the menu shows.

- Fix: `FULL` answers `"GeoBoard Control"`, `SHORT` and `APPNAME` answer
  `"GeoBoard"`, and an unknown form falls back to the full name (the default
  handler's registry rule). The class's registry key keeps the same full name
  (`Software\Classes\CLSID\{…}` and `Software\Classes\GeoBoard.Control`,
  default values), so a host that reads the registry rather than calling the
  object shows the same string in its Insert Object list.
- Checked: `tools\selftest.cpp` (282 → 288 checks, 0 failed): the three forms
  answer their strings, the short one is at most 15 characters, full and short
  differ, an unknown form (99) gives the full name, and a null out pointer is
  `E_POINTER`. Against the 0.51.0 DLL two fail (`288 checks, 2 failed`):
  FULL answered `"GeoBoard"` and full == short. Smoke re-run: twenty-one checks
  `True`.

## Fixed (property page layout round)

### 80. The property page was clipped at the size the host gives it

The page answered `PROPPAGEINFO::size` = 7699×5689 HIMETRIC (290×215 px) and
the host sizes the page by exactly that. Measured on 0.50.0: the dialog the
page creates was 274×176 px **client** (290×215 px window), because its template
lacked `DS_CONTROL` and so kept a caption frame the page does not want
(`WS_CHILD | DS_SETFONT | DS_FIXEDSYS` only), and the template was 132 DLU
tall while its last row (grid step, `EDITTEXT` at y = 120, height 13) ends at
133 DLU. At the size the host gives, the last three edit fields were outside
the client area: `ViewCentreX` and `ViewCentreY` (y 169–190) and `Snap`
(y 195–216) of a 176-px client, with their labels — 6 of the page's children
cut off. A user opening Properties saw a page whose bottom rows could not be
reached or edited, and `Snap` never at all.

- Fix: the template has `DS_CONTROL` (a page sits inside the frame the host
  gives it, no caption frame of its own) and is 140 DLU tall; `kPropDluH` is
  140 so `PROPPAGEINFO::size` matches the template. Measured after: the dialog
  window and its client are both 290×228 px — the rectangle the host set — and
  all twelve fields end at y ≤ 216 or x ≤ 282, inside the client.
- Checked: `tools\selftest.cpp` (280 → 282 checks, 0 failed) calls
  `GetPageInfo`, moves the activated page to exactly that rectangle and checks
  every one of the twelve fields lies inside the client, and that the client is
  the rectangle the host gave. Against the 0.50.0 DLL both fail
  (`282 checks, 2 failed`). Smoke re-run: twenty-one checks `True`.

## Fixed (draw index round)

### 79. `IViewObject::Draw` ignored `lindex`, so every index drew the same picture

`Draw` took the aspect, the DC and the bounds, and never looked at `lindex`:
`Draw(DVASPECT_CONTENT, 0, …)` on a white 200×150 DIB answered `S_OK` and left
the picture on it, the same for index 5. The documented
return codes for `IViewObject::Draw` list `DV_E_LINDEX` for "invalid value for
lindex; currently only -1 is supported", so a container asking for a portion of
a presentation that has exactly one picture was told the portion was drawn. It
is the `Draw` counterpart of finding 33 (`GetData` and `QueryGetData` already
refuse `lindex` other than -1 with `DV_E_FORMATETC`).

- Fix: `Draw` takes `lindex` and answers `DV_E_LINDEX` unless it is -1, after
  the aspect and null-argument checks; nothing is drawn. `IViewObject2::GetExtent`
  keeps its signature: its reference describes `lindex` as "only possible -1"
  but names no error for another value, unlike `Draw`.
- Checked: `tools\selftest.cpp` (276 → 280 checks, 0 failed): index 0 and
  index 5 answer `DV_E_LINDEX`, a refused index leaves a white 200×150 DIB
  untouched (`drawn_nonwhite` = 0), and index -1 still draws the picture.
  Against the 0.49.0 DLL three of the four fail (`280 checks, 3 failed`). Smoke
  re-run: twenty-one checks `True`.

## Fixed (grid drawing round)

### 78. The grid was not drawn at all for a fine step in a wide view

`draw_board` skipped a grid axis when `(x1 - x0) / snap` was above 400, so
that a tiny step could not flood the drawing. Measured with a `0.05` step (the
finest `Snap` accepts) at zoom `0.25` (the widest view): `(46.4) / 0.05 = 928`
lines, both axes over the limit, and the picture was drawn **without any grid
at all** — a `Draw` of 560×360 held 0 pixels of the grid colour RGB(229,232,238)
(with a 0.5 step at zoom 1 it held 14 140). Snapping was on, drags landed on
the grid, and the user saw no grid; `G` and a small `Snap` from a script both
hit it.

- Fix: `grid_stride(span, snap, scale, max, minpx)` chooses how many steps one
  drawn line spans — 1 while the lines both fit (≤ 400 per axis) and are at
  least six pixels apart, otherwise the smallest k that meets both — and the
  grid is always drawn. A first cut that only limited the count (k = 13 at
  0.05/zoom 0.25) drew lines 0.48 px apart because the count was per axis, not
  per pixel: measured 148 267 grid pixels (74 % of the picture), a wash. With
  the pixel guard the same view holds 44 638 (22 %), spaced 6 px apart.
- Checked: `tools\selftest.cpp` (272 → 276 checks, 0 failed) draws the control
  through `IViewObject::Draw` into a 560×360 DIB at zoom 0.25 with a 0.05 step
  and counts grid-colour pixels: non-zero after the fix, zero before; the
  default view with a 0.5 step still draws a grid, the 0.05/0.25 grid is
  spaced (fewer than half the picture) and the grid off holds none. Against
  the 0.48.0 DLL one of the four fails (`276 checks, 1 failed`). Smoke re-run:
  twenty-one checks `True`.

## Fixed (IDispatch name lookup round)

### 77. `GetIDsOfNames` answered `E_OUTOFMEMORY` for a null name and `E_POINTER` for a count of zero

`GetIDsOfNames` guarded its arguments with `if (!names || !ids || count == 0)
return E_POINTER;` and then handed the rest to `DispGetIDsOfNames`. Measured on
the 0.48.0 build before the fix, through `IDispatch`:

| call | answered | should be |
|---|---|---|
| `count = 0` | `E_POINTER` (0x80004003) | `E_INVALIDARG` |
| `names[0] = NULL` | `E_OUTOFMEMORY` (0x8007000e) | `E_INVALIDARG` |
| `names = NULL` | `E_POINTER` | `E_POINTER` (unchanged) |
| `names[0] = L""` | `DISP_E_UNKNOWNNAME` | `DISP_E_UNKNOWNNAME` (unchanged) |

A null name in the array reached `DispGetIDsOfNames`, which turns the access
violation into `E_OUTOFMEMORY` — the caller is told the machine ran out of
memory when all it did was pass a bad name — and it also wrote `-1` into the id
array, so a caller that had a valid id there lost it. A count of zero is not a
null pointer either; the documented answer for an invalid argument is
`E_INVALIDARG`.

- Fix: the array pointers are checked first (`E_POINTER`), then a zero count and
  a null name are `E_INVALIDARG` before anything is looked up or written.
- Checked: `tools\selftest.cpp` (268 → 272 checks, 0 failed) — a zero count is
  `E_INVALIDARG` and writes no id, a null name is `E_INVALIDARG` with the id
  left at 4242, a null array is still `E_POINTER`, an empty name is still
  `DISP_E_UNKNOWNNAME`. Against the 0.47.0 DLL three of the four fail
  (`272 checks, 3 failed`). Smoke re-run: twenty-one checks `True`.
- Names stay case-insensitive (`zoom` and `ZOOM` both answer 14), as the
  `ITypeInfo` lookup the control delegates to makes them.

## Fixed (point bound round)

### 76. A drag or an arrow key could move a point past the coordinate bound

Coordinates are held to ±1e6 by every property put (`coord_usable`), and `Load`
ignores a points stream with a coordinate outside it. The two paths the user
drives did not hold to it: with the view at zoom 0.25 and its centre at 1e6,
dragging A to the right edge of the control set `A_X = 1000027.8`, and the
right-arrow key from `A_X = 1e6` set `1000000.1`. The control saved such a
point, and the next `Load` refused the whole stream, so the deck reopened with
the *default* construction (-1.6 etc.) — measured: after save and load,
`A_X` was -1.6 instead of the dragged value.

- Fix: `clamped_coord` holds the coordinate a drag and an arrow-key nudge
  produce to ±1e6 (after snapping). A move that is already at the bound and
  cannot go further is no change at all (no undo step, no `Change`).
- Checked: `tools\selftest.cpp` (265 → 268 checks, 0 failed) — a drag from
  999999.5 to the right edge lands on 1e6 with A_Y unchanged, that point saves
  and loads back as 1e6, and the right-arrow key at 1e6 leaves `A_X` at 1e6.
  Against the 0.46.0 DLL all three fail (`268 checks, 3 failed`). Smoke
  re-run: twenty-one checks `True`.

## Fixed (view bound round)

### 75. A pan or zoom past the view bound produced a view the deck could not load back

`ViewCenterX`/`ViewCenterY` are bounded to ±1e6 (finding 56), and `Load`
ignores a view stream whose centre is outside it. The operations that move the
view themselves did not hold to that bound: `Ctrl`+Right from
`ViewCenterX = 999999` set 1000000.16, a middle drag or a wheel zoom about the
edge moved the centre further the same way. The control then saved a view it
refuses on load, so the deck reopened at the default view instead of the one
the user left — measured in the self test: the storage held 1000000.16 and
after `Load` the centre was back at 0.0 at zoom 1.

- Fix: `clamped_center` holds the centre to ±1e6 in `pan_view`, `zoom_about`
  and the middle-drag `WM_MOUSEMOVE`; a pan that cannot move the view any
  further is no change at all (no undo step, no `Change("view")`).
- Checked: `tools\selftest.cpp` (255 → 265 checks, 0 failed) — a pan from
  inside the bound still moves by a tenth, a `Ctrl`+Right pan that would pass
  the bound stops at 1e6, the view at the bound saves and loads back, a
  `Ctrl`+Left from the bound moves inward, a middle-button drag and a wheel
  zoom about the edge of a view at the bound both keep the centre at 1e6 (the
  wheel still zooms to 1.2). Against the 0.45.0 DLL four of the five fail
  (`265 checks, 4 failed`). Smoke re-run: twenty-one checks `True`.

## Fixed (IDispatch arguments round)

### 74. `IDispatch::Invoke` ignored extra arguments

The methods that take no argument (`Reset`, `ResetView`, `Undo`, `Redo`,
`FitView`) acted whatever `DISPPARAMS::cArgs` said, so a script that called
one with an argument was carried out and told `S_OK`; `SetPoint` accepted
four arguments (it read three), a property put accepted two values (it used
one) and a property get accepted an argument at all. Observed from a real
script host: VBScript's `b.Undo 5` silently undid the last change; after the
fix the same line is a script error (450, wrong number of arguments) and the
board stays where it was.

- Fix: each `Invoke` path checks the count before doing any work. The
  no-argument methods refuse a non-zero `cArgs`, a property put requires
  exactly one value, a property get requires none, and `SetPoint` requires
  exactly three (`cArgs < 3` accepted 4 or more).
- Checked: `tools\selftest.cpp` (255 → 260 checks, 0 failed) — `Undo` with an
  argument answers `DISP_E_BADPARAMCOUNT` and leaves the undo history and the
  value alone; a put with two values answers `DISP_E_BADPARAMCOUNT` and writes
  nothing; a get with an argument answers `DISP_E_BADPARAMCOUNT`; `SetPoint`
  with four arguments answers `DISP_E_BADPARAMCOUNT` and moves nothing.
  Against the 0.44.0 DLL all five fail (`260 checks, 5 failed`). The VBScript
  probe was re-run (error 450, A stays (1,1)). Smoke re-run: twenty-one
  checks `True`.

## Fixed (property page round)

### 73. `IPropertyPage::SetObjects` answered `S_OK` for an object the page cannot read

The page reads and writes its fields through `IGeoBoard`, queried from the
object it is given in `SetObjects` (finding 65). `SetObjects` only stored the
pointers and answered `S_OK` for anything: a foreign object's
`QueryInterface` failed later, inside `load_fields` (which gives up silently)
and inside `Apply` (which then answered `E_FAIL`). The contract asks the page
to query for the interfaces it needs *in SetObjects* and to answer
`E_NOINTERFACE` when one object does not support them, so the frame can leave
the page out instead of showing a page where every Apply fails; a `NULL`
element in the array is `E_POINTER`.

- Fix: before storing them, every object is queried for `IGeoBoard`
  (released again); a `NULL` element answers `E_POINTER` and an object that is
  not a GeoBoard answers `E_NOINTERFACE`, and the page then holds no object at
  all (any previous set is dropped, not kept).
- Checked: `tools\selftest.cpp` (251 → 255 checks, 0 failed) — one foreign
  object is `E_NOINTERFACE`, a `NULL` element is `E_POINTER`, a foreign object
  beside the control refuses the whole call, and a refused call leaves the
  page with nothing to Apply to. Against the 0.43.0 DLL three of the four fail
  (`255 checks, 3 failed`; the "nothing to Apply to" check passes there
  because the page has not been activated yet, so Apply fails for that reason
  instead). Smoke re-run: twenty-one checks `True`.

## Fixed (enumerator round)

### 72. Every `IEnum*::Next` answered `S_OK` for a zero-item fetch

`IEnumFORMATETC::Next`, `IEnumSTATDATA::Next` (`EnumAdvise`),
`IEnumConnections::Next` and `IEnumConnectionPoints::Next` all computed
`n == count ? S_OK : S_FALSE`. With `count == 0` the loop fetched nothing
and `0 == 0` was true, so a caller that asked for zero items was told the
request had been fulfilled (`S_OK`) instead of `S_FALSE`; the SDK's
enumerator contract is explicit that `S_FALSE` is the answer whenever fewer
than `celt` items are returned, and zero is always fewer.

- Fix: each `Next` answers `S_FALSE` at the top when the requested count is
  zero, after writing `*fetched = 0` if the caller supplied a count — a zero
  fetch must still report that it fetched nothing. The enumerator position is
  not advanced by a zero fetch, so the next real `Next` still starts at the
  first item.
- Also this round: `IEnumConnections::Next` and `IEnumConnectionPoints::Next`
  now check `count > 1 && !fetched` and answer `E_INVALIDARG`, as
  `IEnumFORMATETC` and `IEnumSTATDATA` already did.
- Checked: `tools\selftest.cpp` (244 → 251 checks, 0 failed) — four checks,
  one per enumerator, that `Next(0)` fetches nothing and answers `S_FALSE`
  (run against the unpatched DLL they all four fail, `251 checks, 4 failed`),
  and two that `Next(2)` without a fetched count is `E_INVALIDARG` for the
  connection enumerators; the refused and empty calls do not advance the
  enumerator. `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## Added (redo round)

### 0.42.0 — Redo, the inverse of Undo

Not a fix: `Undo` popped the last snapshot and threw it away, so once a
change was undone there was no way back to it except doing it again.
`Undo` now also keeps the state it replaced on a second stack (32 deep,
like the undo stack) and the new `Redo` / `CanRedo` (DISPID 105 / 18, and
`Ctrl+Y` / `Ctrl+Shift+Z` in a slide show) walk forward again:

- `Undo` pushes the state it replaces onto the redo stack, then restores the
  undo snapshot; `Redo` pushes the state it replaces onto the undo stack
  (without discarding the rest of the redo history) and restores the newest
  redo snapshot. Neither clears the other stack it is not touching, so a
  Redo is itself undoable.
- A new change (`push_undo`) clears the redo stack: what Redo could restore
  no longer follows from the new state. `DISCARDUNDOSTATE`, `InitNew` and
  `Load` clear both stacks.
- `Redo` raises `Change("redo")`, so a client that follows undo hears the
  way back too. With nothing to redo `Redo` answers `S_FALSE` and `Ctrl+Y`
  leaves the key to the host, the same rule `Ctrl+Z` already had.
- Declared after `HasIntersection` in the IDL and the class, so the existing
  vtable slots keep their order.

Checked in `tools\selftest.cpp` (233 → 244 checks, 0 failed): an empty redo
stack answers `CanRedo = FALSE` / `Redo = S_FALSE`; `Undo` leaves the state
it replaced available to `Redo`; two Redos walk forward through two undone
puts; `Undo` takes a Redo back one step at a time; a new change discards the
redo history; `GetIDsOfNames` gives 105 and 18; `Invoke` Redo restores with
`S_FALSE` when empty and `CanRedo` reads `VT_BOOL`; `TranslateAccelerator`
takes `Ctrl+Y` and leaves `Ctrl+Shift+Z` with nothing to redo to the host;
`Undo` then `Redo` raise `Change("undo")` then `Change("redo")`.
`scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## Added (intersection flag round)

### 0.41.0 — `HasIntersection`, a read-only flag for E

Not a fix: `E_X`/`E_Y` read `NaN` when line CD misses the circle, and a
script had to test that by comparing the coordinate with itself. The new
`propget`-only `HasIntersection` (DISPID 17, `VARIANT_BOOL`, declared after
`SetPoint` so the existing vtable slots keep their order) runs `line_circle`
and answers the question directly. It has no state, so nothing to persist
or undo, and the `Change` events, the stored streams and the derived values
are unchanged. Checked in `tools\selftest.cpp` (228 → 233 checks, 0 failed):
TRUE on the default construction, FALSE with `E_X` NaN after the line is
moved off the circle, TRUE again after it moves back, `GetIDsOfNames` 17 +
`DISPATCH_PROPERTYGET` → `VT_BOOL`, a put refused with
`DISP_E_MEMBERNOTFOUND`, and a null out pointer refused with `E_POINTER`.
Smoke re-run: 21 `True`.

## Fixed (object rects round)

### 71. SetObjectRects ignored the clip rectangle

`IOleInPlaceObject::SetObjectRects` took the position rectangle and dropped
the clip rectangle on the floor. The OLE contract says the object must size
its in-place window to the intersection of the two (and the SDK remarks that
the clip rect may change while the position rect does not), and PowerPoint
uses that for its own slide-show overlays: the window was made the full
position rect, so it could draw outside the visible part the container
asked for.

- Fix: the window keeps the position rectangle — the picture and the
  pointer-to-world mapping stay in its coordinates — and its region is set
  to the clip intersection in window coordinates (`CreateRectRgn` +
  `SetWindowRgn`). A clip that covers the position rectangle, or no clip at
  all, drops the region (`SetWindowRgn(m_hwnd, NULL, TRUE)`) so a later
  unclipped rect is not left clipped.
- Checked: `tools\selftest.cpp`, the in-place block:
  `SetObjectRects clips the control window to the intersection with the clip
  rect` (position (10,20)-(310,220), clip (60,60)-(160,140) → the window's
  region is the rectangle (50,40)-(150,120) in window coordinates) and
  `SetObjectRects drops the clip region when the clip covers the position
  rect` (region `ERROR` again). The first **fails without the fix**
  (`228 checks, 1 failed`); with it `228 checks, 0 failed` (was 226).
  `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.
- Also this round: the local `HGLOBAL h` the 0.38.0 fix introduced inside
  `GetData` shadowed the block's `int h` (MSVC `/analyze` C6246); renamed to
  `hg`. The IDL comment on `Zoom` said "clamped by the control" while the
  code refuses out-of-range values (`E_INVALIDARG` / `DISP_E_BADPARAMCOUNT`);
  the comment now says "must be in [0.25, 8] (a value outside is refused)".

## Fixed (view extent round)

### 70. IViewObject2::GetExtent answered the content size for every aspect

`IViewObject2::GetExtent` returned `m_extent` whatever aspect it was asked
for. The control has one presentation — the content picture — and `Draw`,
`GetData` and `QueryGetData` all refuse `DVASPECT_THUMBNAIL` and the other
aspects with `DV_E_DVASPECT`. A container asking for the icon or thumbnail
size (the "Change Picture"/icon path in Office) was told S_OK and given the
content size, so it believed the control could draw that aspect and went on
to call `Draw` with it.

- Fix: `GetExtent` refuses any aspect but `DVASPECT_CONTENT` with
  `DV_E_DVASPECT`, as `Draw` and `GetData` do.
- Checked: `tools\selftest.cpp`, in the `IViewObject2` block (finding 53
  checks): `IViewObject2::GetExtent returns the content size for
  DVASPECT_CONTENT`, `IViewObject2::GetExtent refuses an aspect it does not
  draw` (and leaves the out struct zeroed), `IViewObject2::GetExtent refuses
  a null size`. The middle one **fails without the fix** (`226 checks, 1
  failed`); with it `226 checks, 0 failed` (was 223). `scripts\smoke-test.ps1`
  re-run: all twenty-one checks `True`.

## Fixed (metafile picture round)

### 69. GetData(CF_METAFILEPICT) wrote the WMF bits at a GMEM_MOVEABLE handle and corrupted the heap

The second format the control serves — `CF_METAFILEPICT`, what a classic
container asks for — converted the EMF with `GetWinMetaFileBits` into a
buffer from `GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT, bytes)` and handed
that same value on as the `LPBYTE` to fill. A `GMEM_MOVEABLE` handle is not
the address of the bytes (it is a block header; `GlobalLock` returns the
pointer), so the conversion wrote over the header. The following
`GlobalFree` then hit a corrupted heap: the first caller that asked for the
format hung inside the allocator, because the heap lock was taken and never
released. Nothing in the selftest asked for `CF_METAFILEPICT` — only the
format enumerator and `QueryGetData` did — so the path was never run.

- How it was found: a new check that calls `GetData(CF_METAFILEPICT)` and
  plays the resulting `hMF` into a bitmap never printed its result. A
  standalone probe (`GetData` alone) blocked in the same place, and a step
  by step probe of the conversion showed the block's `GlobalFree` as the
  last statement reached (exit `0xC0000374`, `STATUS_HEAP_CORRUPTION`); the
  same sequence with a `calloc` buffer, or without `SetMetaFileBitsEx`,
  finished cleanly, which pinned it on the moveable handle.
- Fix: `GlobalAlloc` the buffer, `GlobalLock` it, pass the locked pointer
  to `GetWinMetaFileBits` and `SetMetaFileBitsEx`, then `GlobalUnlock` and
  `GlobalFree`; the `METAFILEPICT` block's own `GlobalLock` is now checked
  for NULL and releases both the block and the `hMF` on failure.
- Checked: `tools\selftest.cpp`, in the data object block:
  `GetData(CF_METAFILEPICT) returns a METAFILEPICT (mm=8 xExt=14816 yExt=9525)
  that draws the board` — the `METAFILEPICT` has `MM_ANISOTROPIC`, a positive
  HIMETRIC extent and a non-NULL `hMF`, and playing it into a 200x200 bitmap
  with the extent as the window origin paints the board (non-white pixels).
  Before the fix the check never returned (the process hung; the run was
  killed after 20 s with the line before it as the last output); with it
  `223 checks, 0 failed` (was 222). The tool also flushes stdout after every
  check now, so a hung check shows where it stopped. `scripts\smoke-test.ps1`
  re-run: all twenty-one checks `True`.

## Fixed (property page apply round)

### 68. Pressing OK in the property page wrote back every field from text rounded to six digits

`GeoPropPage::Apply` wrote all twelve fields into the control, whether or
not the user had touched them, and `load_fields` shows each value with
`"%.6g"`. So opening the properties dialog on a board and pressing OK — a
no-op — silently rewrote coordinates, the zoom and the grid step from the
rounded text: `A_X = 0.123456789` became `0.123457`, and the rewrite was a
real change (dirty flag, `Change("point")`).

- Fix: the page keeps one flag per field (`m_edited[12]`), set in the
  dialog's `EN_CHANGE` handler (when not loading) and cleared by
  `load_fields`; `Apply` writes only the fields that were edited. Editing one
  field no longer touches the others.
- Checked: `tools\selftest.cpp` property page block, after the existing
  Apply checks: `put_A_X(0.123456789)`, `SetObjects` to reload (the field
  shows `0.123457`), `Apply` with nothing edited leaves `A_X` bit-exact
  (`Apply without an edit keeps an unedited value exact (finding 68)`), and
  editing only `Zoom` to 2.5 leaves `A_X` exact
  (`editing one field leaves the unedited ones exact (finding 68)`). Both
  fail before the fix (`222 checks, 2 failed`); with it `222 checks, 0 failed`
  (was 220). `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## Fixed (view put round)

### 67. A view property put from automation or the property page during a drag left the drag running

`set_view_value` (`Zoom`, `ViewCenterX`, `ViewCenterY` written through
`IGeoBoard`, `IDispatch` or the property page) pushed its own undo snapshot
without `cancel_gesture()`, the one `push_undo` site that still did (the
other paths were fixed in findings 62 and 64). A drag under way continued on
the new view: the mouse went on moving the point without a snapshot, so the
drag's continuation was not an undo step of its own.

- Fix: `set_view_value` calls `cancel_gesture()` before it pushes, after the
  no-op guard, for all three properties.
- Checked: `tools\selftest.cpp` (inside the `FakeSite` block, after the
  finding-64 block): `WM_LBUTTONDOWN` on A, a moving `WM_MOUSEMOVE`,
  `put_Zoom(2.0)`, a further `WM_MOUSEMOVE`, `WM_LBUTTONUP`. The zoom applies
  (`Zoom` reads 2.0), the further move leaves A where the drag left it (`a
  view change through automation during a drag ends the drag (finding 67)`),
  and two `Undo` calls take the zoom back (`Zoom` 1.0, A still at the dragged
  value) and then the drag (`A` back to -1.6): `the automation zoom and the
  drag are two undo steps (finding 67)`. The first check **fails without the
  fix** (`220 checks, 1 failed`); with it `220 checks, 0 failed` (was 218).
  `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## Fixed (view advice round)

### 66. SetAdvise released the old sink before it referenced the new one, and a PRIMEFIRST with ONLYONCE did not end the advice

`IViewObject::SetAdvise` did `m_advise->Release()` before it did
`m_advise = sink; m_advise->AddRef();`. A container re-advising the very sink
the control already holds (same pointer) therefore dropped the only remaining
reference and then used the freed object — the new test made the run hang
(use-after-free in the heap). The `ADVF_PRIMEFIRST` call also went straight to
`OnViewChange` without the `ADVF_ONLYONCE` bookkeeping `notify_view_change`
does, so a sink that asked for `ADVF_PRIMEFIRST | ADVF_ONLYONCE` got a second
notification on the next change.

- Fix: `SetAdvise` takes its reference on the new sink before releasing the
  old one, and its prime `OnViewChange` is treated as one change: under
  `ADVF_ONLYONCE` the advice ends there (sink released unless the call already
  re-advised it).
- Checked: `tools\selftest.cpp` (new block after the view-advice re-entrancy
  block, with a `LiveViewSink` that counts live instances): re-advising the
  held sink keeps it alive and it still hears a change, `SetAdvise(NULL)`
  releases it, `PRIMEFIRST | ONLYONCE` fires once and the advice is gone
  (`GetAdvise` answers no sink), and a sink that clears the advice from inside
  the prime fire is called once and leaves the advice cleared, with no view
  sink outliving its advice. Probes: with the `ONLYONCE` handling removed,
  `218 checks, 1 failed` (`the prime fire is the one change ADVF_ONLYONCE
  allows`); with the old release-then-reference ordering the run does not
  finish (killed after 20 s). With the fix: `218 checks, 0 failed` (was 207).
  `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## Fixed (property page round)

### 65. The control had no property page, so PowerPoint's Properties command showed a generic sheet

The control implemented no `ISpecifyPropertyPages`, and nothing answered the
`GeoBoard` page class the container would create from that interface's CLSID.
`Format Control` therefore had nothing of the control's own to show or edit:
the points, the view and the grid step could only be changed by script, and
the values were invisible to a teacher on a slide.

- Fix: the control now implements `ISpecifyPropertyPages` and returns one
  class of its own, `CLSID_GeoPropPage`
  (`{A3F5B2C5-7D4E-4A9B-9C2D-6E1F0B3A5C7D}`), registered under `HKCU` next to
  the control's CLSID (registers with `DllRegisterServer`, removed by
  `DllUnregisterServer`). `DllGetClassObject` serves both classes: the class
  factory is now created with a creator function (`make_control` /
  `make_page`) instead of always constructing a `GeoCtl`.
- The page (`geo_ctl.cpp`, dialog template in `geo_ctl.rc`, IDs in
  `src/geo_prop.h` so template and code share one set): four points × (X, Y),
  `Zoom`, `Centre X`, `Centre Y` and `Grid step`. It reads the values through
  `IGeoBoard` when the dialog is created, writes them back on `Apply` as one
  property put per field (so each changed field is its own undo step and
  `Change` event), and validates every field before writing anything: a field
  that is not a number, a zoom outside `[0.25, 8]`, a coordinate the board
  cannot keep or a grid step `snap_usable` refuses makes `Apply` fail with
  nothing changed. `EN_CHANGE` marks the page dirty through the page site
  (`PROPPAGESTATUS_DIRTY`), except while the page loads the values itself.
  `GetPageInfo` reports the title and the dialog's size in HIMETRIC.
- Checked: `tools\selftest.cpp` (new block after the direct-property checks):
  `ISpecifyPropertyPages` is available, its one CLSID **creates an
  `IPropertyPage` through the registry**, `GetPageInfo` gives a title and a
  non-zero size, `SetObjects` loads the control without making the page
  dirty, the activated page shows the control's `B_X` (`1.2`, read back from
  the page's own edit control), editing marks it dirty, `Apply` writes the
  edited field into the control (`3.5`), a zoom of `100` and a field `abc` are
  each refused with everything left as it was, and a valid `Apply` writes and
  clears the dirty flag. The first run showed the page empty after `Activate`
  (`207 checks, 4 failed`): `WM_INITDIALOG` arrives inside
  `CreateDialogParam`, before `Activate` stores the dialog handle, so
  `load_fields` was skipped; the dialog procedure now records the handle
  before loading. With that: `207 checks, 0 failed` (was 197).
  `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## Fixed (gesture round)

### 64. A key or the wheel during a drag replaced the state the drag was changing without ending the drag

Finding 62 ended a drag when Undo replaced its state, but four other changes
still pushed an undo snapshot while `m_drag`/`m_dragPushed` were set: an arrow
key nudging the selected point (`nudge_sel`), the wheel or `+`/`-` zooming
(`zoom_about`), Ctrl+arrows panning (`pan_view`) and `G` toggling the grid
(`set_snap_value`). The drag went on afterwards on top of the new state: the
mouse moved the point again without pushing a snapshot, so one drag became
two or more undo steps and part of it could not be undone on its own.

- Fix: those four paths call `cancel_gesture()` before they push their own
  snapshot, as the changes fixed in finding 62 already do. A key or a wheel
  turned during a drag now ends the drag there; the mouse-up sees no gesture.
- Checked: `tools\selftest.cpp` (inside the `FakeSite` activation block, real
  `GeoBoardControlWindow`): `WM_LBUTTONDOWN` on A, a moving `WM_MOUSEMOVE`,
  `WM_KEYDOWN VK_OEM_PLUS` (zoom in), a further `WM_MOUSEMOVE`, `WM_LBUTTONUP`.
  The zoom is applied (`Zoom > 1`), the further move leaves A where the drag
  left it (`a key pressed during a drag ends the drag: the next mouse move
  moves nothing (finding 64)`), and the drag and the zoom are two undo steps
  (`a key that ends a drag is one undo step of its own (finding 64)`). The
  first check **fails without the fix** (`197 checks, 1 failed` with
  `cancel_gesture()` removed from `zoom_about` alone); with it
  `197 checks, 0 failed` (was 195). `scripts\smoke-test.ps1` re-run: all
  twenty-one checks `True`.

## Fixed (class factory round)

### 63. DllCanUnloadNow did not count the class factory, so the DLL could say it was unloadable while one was held

`DllCanUnloadNow` answered `S_OK` when `g_objects == 0` and `g_locks == 0`, and
`g_objects` counted `GeoCtl` instances only. A class factory handed out by
`DllGetClassObject`/`CoGetClassObject` is an object the DLL manages too; the
COM documentation says `DllCanUnloadNow` has to answer `S_FALSE` for "any
existing references to objects that the DLL manages". With no live instance
but a factory still held (a container that caches its factory, as many do),
the DLL reported `S_OK`, and `CoFreeUnusedLibraries` could unload the DLL
under the caller's next `CreateInstance`. Worse, the `GeoCtl` destructor
counts down after a factory that was never counted: the first released
instance after a held factory made `g_objects` go to -1, which reads as "not
zero" only by accident and never reaches zero again in a 32-bit `LONG` sense
until enough instances are released.

- Fix: `Factory`'s constructor and last `Release` now increment/decrement
  `g_objects` (the same counter `GeoCtl` uses), so a held factory keeps the
  DLL loaded and releases its count when destroyed.
- Checked: `tools\selftest.cpp` (after `board->Release()`): `DllCanUnloadNow`
  with nothing alive is `S_OK`; `CoGetClassObject` hands out a factory;
  `DllCanUnloadNow` is `S_FALSE` while that factory is held; still
  `S_FALSE` after `CreateInstance` creates an instance; still `S_FALSE` after
  the instance is released; `S_OK` again after the factory is released.
  **Before the fix:** with the `Factory` count removed from the constructor
  and destructor, `195 checks, 3 failed` (`DllCanUnloadNow says yes with no
  object and no class factory alive`, `... says no while an instance is
  alive`, `... says yes once the factory and the instance are released`);
  with the counting in the constructor only, `195 checks, 2 failed`. With the
  fix `195 checks, 0 failed` (was 188). `scripts\smoke-test.ps1` re-run: all
  twenty-one checks `True`.

## Fixed (gesture round)

### 62. Undo (or Reset, Load, a put) during a drag left the drag running on a popped snapshot

A drag pushes one snapshot the first time the point really moves
(`m_dragPushed = true`), and the moves after that do not push again. Undo
(`Ctrl+Z` through `TranslateAccelerator`, or the automation `Undo()`) called
while the mouse button was still down popped that snapshot and restored the
board, but left `m_drag` and `m_dragPushed` set. The next mouse move therefore
went on dragging the point from the restored place **without** pushing a
snapshot: the rest of the drag could no longer be undone, and the mouse-up
raised `Change("drag")` for a gesture whose earlier half had already been
taken back. `Reset`/`FitView`/a coordinate put/a `Load` during a drag had the
same stale `m_dragPushed`/`m_panPushed`; a pan during a `Reset` kept panning
after the view had been replaced.

- Fix: `cancel_gesture()` (new): ends a drag and a pan in progress — clears
  `m_drag`/`m_dragPushed`, `m_pan`/`m_panPushed` and releases the mouse
  capture — and is called by every change that replaces the state from
  outside the gesture: `pop_undo`, `reset_board`, `reset_view`, `fit_view`,
  `set_coord_value`, `set_point`, and `start_fresh` (`Load`/`InitNew`). The
  mouse button may still be down; its release then sees no gesture.
- Checked: `tools\selftest.cpp` — inside the `FakeSite` activation block (a
  real `GeoBoardControlWindow`, 300x200): `WM_LBUTTONDOWN` on A, a moving
  `WM_MOUSEMOVE`, then `Undo()` → A is back at -1.6 and a further
  `WM_MOUSEMOVE` moves nothing (`Undo during a drag takes it back and ends it:
  the next mouse move moves nothing`). **Before the fix the same check failed**
  (probe: with `cancel_gesture()` removed from `pop_undo`, `188 checks, 1
  failed` on exactly that line); with it `188 checks, 0 failed` (was 187).
  `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## Fixed (re-entrancy round)

### 61. notify_view_change used m_advise after OnViewChange, so a sink that re-entered could crash it

`notify_view_change` called `m_advise->OnViewChange(...)` and then read
`m_advise` and `m_adviseAdvf` again for the `ADVF_ONLYONCE` cleanup. A sink is
entitled to call `IViewObject::SetAdvise(NULL)` or `SetAdvise(other)` from
inside `OnViewChange` (that is how a container drops its advice while being
told the picture is stale). Two failures followed:

- with `ADVF_ONLYONCE`, `SetAdvise(NULL)` left `m_advise == NULL` and the code
  did `m_advise->Release()` on it — null pointer dereference;
- `SetAdvise(other)` from inside the call left `m_advise` pointing at the
  **new** sink, and the ONLYONCE path released the new sink (and cleared the
  advice that the sink had just set, dropping its `advf`).

- Fix: `notify_view_change` takes a local reference on the sink and a copy of
  the `advf` flags before the call, and only runs the ONLYONCE cleanup when
  `m_advise` is still that sink. The reused sink is held by the local
  reference across the call, so a `SetAdvise` from inside cannot delete it
  under the call.
- Checked: `tools\selftest.cpp` — `ReentrantViewSink` (calls `SetAdvise` from
  `OnViewChange`): `a sink that clears the advice inside OnViewChange leaves
  the advice cleared`, `after that the cleared sink hears no further
  OnViewChange`, `a sink that replaces the advice inside OnViewChange leaves
  the new sink advised`, `the replaced sink is the one notified next, the old
  one is not`, `the replacement advice stays in force (no ADVF_ONLYONCE on
  it)`; `179 checks, 0 failed` (was 172). `scripts\smoke-test.ps1` re-runs all
  twenty-one checks `True`.

## Fixed (key round)

### 60. Ctrl+F, Ctrl+R, Ctrl+0 and Alt+F were taken by the control and never reached the host

`key_command` checked Ctrl+Z and Ctrl+arrows, then fell through to the plain
switch on `vk` — the F/R/0/G cases matched whatever modifiers were held. The
container calls `IOleInPlaceActiveObject::TranslateAccelerator` **before** its
own message loop processes the key, so Ctrl+F (find), Ctrl+R (reload),
Ctrl+0 (view reset in a browser, for example) and Alt+F (menu) were consumed
by the board and answered `S_OK`, and the container never saw its own
accelerators. `Ctrl+Shift+Z` (redo in many hosts) also undid the board.

- Fix: after the Ctrl+Z and Ctrl+arrow branches, `key_command` returns false
  when Ctrl or Alt is held — the key goes back to the host
  (`TranslateAccelerator` → `S_FALSE`). Shift stays the control's (it selects
  the larger nudge/pan step and Shift+Tab walks the selection back).
- Checked: `tools\selftest.cpp` — `Ctrl+0, Ctrl+R and Ctrl+F are left to the
  host and change nothing here` (with `VK_CONTROL` set in the thread keyboard
  state), `Alt+G is left to the host (no grid toggle)`, `Ctrl+Z still undoes
  (the one Ctrl key the control uses)`; `172 checks, 0 failed` (was 169).

## Fixed (advise round)

### 59. IOleObject::Advise answered E_NOTIMPL, so a container never heard the object saved or closed

`IOleObject::Advise`/`Unadvise`/`EnumAdvise` all returned `E_NOTIMPL`. The OLE
contract has the container register its `IAdviseSink` there as part of
initializing an object, and the object tells it `OnSave` and `OnClose` through
that connection (and `OnRename`, which this control never does). Returning
`E_NOTIMPL` left a container's advise sink never hearing either; `Save` and
`Close` did not notify anyone.

- Fix: the object keeps its own table of advisory connections
  (`OleAdvise{ IAdviseSink*, DWORD cookie }`, up to 8; `Advise` refuses a
  null sink or token and gives each connection its own nonzero token;
  `Unadvise` answers `OLE_E_NOCONNECTION` for an unknown or already ended
  token). `Save` with a storage (not `Save(NULL)`, which stores nothing and is
  the shutdown path) calls `OnSave` on every sink; `Close` calls `OnClose`
  and ends the connections, as the OLE advise holder does. `EnumAdvise`
  returns an `IEnumSTATDATA` over a snapshot of the connections
  (`pAdvSink` + `dwConnection`), or `S_OK` with a NULL enumerator when there
  is none. The connections are kept here rather than in
  `CreateOleAdviseHolder` because the Windows holder answers `E_NOTIMPL` to
  `EnumAdvise` (observed: `Advise`/`Unadvise`/`SendOnSave`/`SendOnClose` work
  in it, `EnumAdvise` does not), and the container uses `EnumAdvise` to find
  what it still has to release.
- Checked: `tools\selftest.cpp` — a `FakeAdviseSink` (`OnSave`/`OnClose`
  counters): `IOleObject::Advise returns a nonzero connection token`, null
  sink/token refused, `a second Advise gets its own token`, `EnumAdvise lists
  the two advisory connections with their tokens`, `Save tells both advise
  sinks OnSave once`, `Save(NULL) (save for shutdown) raises no OnSave`,
  `Unadvise takes a token once and then answers OLE_E_NOCONNECTION`, `Close
  tells the remaining advise sink OnClose (the unadvised one hears nothing)`,
  `Close ends the advisory connections, as the OLE advise holder does`, `a
  second Close with no connection tells no one`, `EnumAdvise with no
  connection answers S_OK and a NULL enumerator`, `EnumAdvise refuses a null
  out parameter`; `169 checks, 0 failed` (was 157). `scripts\smoke-test.ps1`
  re-run: all twenty-one checks `True`.

## Fixed (verb round)

### 58. DoVerb(OLEIVERB_UIACTIVATE) on an object that was already in place active answered S_OK without making it UI-active

A container may UI-deactivate an object without deactivating it in place
(`IOleInPlaceObject::UIDeactivate`, or `OLEIVERB_HIDE`'s sibling paths), then
ask for `OLEIVERB_UIACTIVATE` (or the primary verb) again. `DoVerb` sent both
through `ActivateInPlace`, which returns early with `S_OK` when the window
already exists — so `m_uiActive` stayed false, the site was never told
`OnUIActivate` again, the frame was never handed the active object, and the
object looked UI-active to the host while it had no UI state. The control's
keyboard path and focus restore (`m_restoreFocus`) depend on that state.

- Fix: the `OnUIActivate` + `SetActiveObject` sequence moved into an
  idempotent `make_ui_active()`, called from `ActivateInPlace` and again from
  `DoVerb` when `ActivateInPlace` succeeded but `m_uiActive` is false. A
  `SetActiveObject`/`OnUIActivate` pair is now told to the site once per
  `UIDeactivate` cycle.
- Checked: `tools\selftest.cpp` — `DoVerb(UIACTIVATE) makes an in-place active
  object UI-active again (finding 58)` (FakeSite: `uid` → `UIDeactivate`,
  `uiActive` back to 0, then `DoVerb(UIACTIVATE)` → `OnUIActivate` again,
  `live` stays 1, window still alive).

### 57. An unknown verb answered S_OK and a positive one did not run the primary verb

`IOleObject::DoVerb` fell through to `return S_OK` for every verb it did not
know. The OLE rule for implementers (the DoVerb reference, "Notes to
Implementers") is: an unknown positive verb is carried out as the primary verb
and answered `OLEOBJ_S_INVALIDVERB`; an unknown negative verb is ignored and
answered `E_NOTIMPL`. Answering `S_OK` told a container the verb it asked for
had been carried out, and an unknown positive verb did not even activate the
object.

- Fix: `DoVerb` now handles an unknown `verb > 0` as the primary verb (the
  same activation `OLEIVERB_PRIMARY` does) and returns `OLEOBJ_S_INVALIDVERB`;
  an unknown `verb < 0` answers `E_NOTIMPL`. The known verbs keep their
  existing answers (`OLEIVERB_OPEN` → `E_NOTIMPL` since the control has no open
  activation, `OLEIVERB_HIDE` → deactivate, `OLEIVERB_DISCARDUNDOSTATE` →
  drop the undo history).
- Checked: `tools\selftest.cpp` — `an unknown positive verb activates as the
  primary with OLEOBJ_S_INVALIDVERB, a negative one answers E_NOTIMPL`
  (`DoVerb(42)` → `OLEOBJ_S_INVALIDVERB` with the site activated, `DoVerb(-42)`
  → `E_NOTIMPL` and the in-place state untouched).

## Fixed (view round)

### 56. A view centre past 1e15 could not be panned, and one past 1e300 ran the picture off the edge

`set_view_value` refused only a non-finite `ViewCenterX`/`ViewCenterY`; a
script could write 1e17 or 1e300. At 1e17 the ulp of the double is above the
pan step (a tenth of the 11.6-wide view, 1.16 units), so `Ctrl`+arrows and a
middle drag computed `cx + 1.16 == cx` in double precision and moved the view
by nothing at all — the board itself also sat off screen — and `Load` accepted
a view stream with such a centre, so a saved deck could reopen in that state.
Every other number the control accepts from outside (a coordinate, a zoom, a
grid step) is bounded; the view centre alone was not.

- Fix: `ViewCenterX`/`ViewCenterY` are refused unless `coord_usable` (finite
  and ±1e6, the same bound as a coordinate, finding 51); `Load` validates the
  view stream's `cx`/`cy` the same way and ignores the stream when it fails,
  leaving the default view.
- Checked: `tools\selftest.cpp` — `a view centre past 1e6 is refused and leaves
  the view alone` (1e7, -1e7 and 1e300 refused; cx 1.5 and cy -0.5 stay),
  `a view centre inside the bound is accepted`, `Ctrl+Right pans a view centred
  at the bound by a tenth of it` (999999 → 999999 + 1.16), `a view stream with
  a centre past 1e6 loads the default view`; `145 checks, 0 failed` (was 141).
  `scripts\smoke-test.ps1` re-run: all eighteen checks `True`.

## Fixed (in-place round)

### 55. The site heard OnUIActivate and never OnUIDeactivate when it gave no frame

`ActivateInPlace` called `IOleInPlaceSite::OnUIActivate` unconditionally, then
set `m_uiActive` only inside `if (m_frame)`. A container whose
`GetWindowContext` hands out a null frame (allowed: the frame is only needed
for the control's own menus and toolbars, and this control has none) was told
the object had taken the UI and then never told it had given it back, because
`UIDeactivate` does nothing while `m_uiActive` is false. The UI-active state is
the site's answer to `OnUIActivate`, not a side effect of having a frame.

- Fix: `m_uiActive = TRUE` right after `OnUIActivate`; `SetActiveObject` is
  still only called when there is a frame. `UIDeactivate` now undoes the
  notification the site actually got.
- Checked: `tools\selftest.cpp` — a fake `IOleClientSite`/`IOleInPlaceSite`
  (`FakeSite`, no frame) counts the calls:
  `DoVerb(INPLACEACTIVATE) tells the site OnInPlaceActivate then OnUIActivate`,
  and the SetClientSite/Close checks below count `OnUIDeactivate` back to zero;
  `141 checks, 0 failed` (was 129).

### 54. SetClientSite only left the in-place state for a NULL site

`SetClientSite` called `InPlaceDeactivate` only when the new site was NULL. A
container that hands the object to another site — PowerPoint does this when a
control moves between slides or the object is re-sited — therefore left the
control in place active with its window parented to the old container's window,
its frame pointer in the old container and its `m_inPlaceSite` pointing at the
old site. The next paint or key went into a window the old container owned.
Setting the *same* site again, which OLE does on reactivation, is not a change
and must leave the object alone.

- Fix: `if (m_site != site && m_hwnd) InPlaceDeactivate();` — a different site
  (including NULL) tears the in-place state down first; the same site is a
  no-op.
- Checked: the `FakeSite` block in `tools\selftest.cpp` drives the whole
  in-place contract: activation creates a `GeoBoardControlWindow` child of the
  site's window; `SetObjectRects` moves and resizes it (`SetObjectRects refuses
  a null position`); `SetClientSite` with the same site keeps it active;
  `SetClientSite` with another site leaves the in-place state first (window
  destroyed, `GetWindow` answers `E_FAIL`, the old site told
  `OnInPlaceDeactivate` and `OnUIDeactivate`), and the object activates again
  with the new site; `SetClientSite(NULL)` deactivates first;
  `DoVerb(OLEIVERB_HIDE)` leaves the in-place state; `InPlaceDeactivate` on an
  inactive object succeeds; `Close` deactivates and drops the site.
  `141 checks, 0 failed` (was 129); `scripts\smoke-test.ps1` re-run against
  this build: all eighteen checks `True`.

## Fixed (size round)

### 53. Huge extents and far points overflowed the pixel arithmetic

`pixel_size` computed `cx * 96 / 2540` in 32-bit `long`: with an extent of
`LONG_MAX` (a corrupted or hand-written storage, or a host that passes it)
the product wrapped to -96, the pixel width became 0, and the old clamp turned
the picture the host asked a huge size for into a 16-pixel square. The same
class of overflow waited in the drawing: since finding 51 allows a coordinate
of 1e6, a point 1e6 units from the view at zoom 8 in a tall window is more
than 2^31 pixels away, so `(int)v.px(...)` overflowed and GDI received an
arbitrary coordinate.

- Fix: `pixel_size` uses `LONGLONG` and caps the picture at 8192 px a side
  (2.17 m, more than the largest slide); `View::px`/`py` clamp the pixel to
  `±1e7`, which an `int` holds. On-screen points are unaffected (the clamp is
  far outside any window).
- Checked: `tools\selftest.cpp` — `a LONG_MAX extent draws a capped picture,
  not a 16-pixel square` (the EMF header frame is read back and must be at
  most 8192 px of 0.01 mm), `the EMF is drawn with a point 1e6 units away`,
  `Draw into a client DC still paints with a point far outside the view`
  (the view is centred on B and the pixel at the middle of the 560x360
  picture must be B's dot colour, not white); `129 checks, 0 failed` (was 126).
  `scripts\smoke-test.ps1` re-run: all eighteen checks `True`.
- Round summary: `tools\selftest.exe` → `129 checks, 0 failed`.

## Fixed (bounds round)


### 52. A refused coordinate answered two different codes

`put_A_X` (and the other three points) went through `put_value`, which
answered `DISP_E_BADPARAMCOUNT` for a non-finite value even when called
through the interface's vtable, while `put_Zoom` and `put_Snap` answered
`E_INVALIDARG` on the same kind of refusal, and `docs/automation.md` documents
`E_INVALIDARG` for the interface. A caller distinguishing the two could not
rely on either.

- Fix: `put_value` answers `E_INVALIDARG`; `IDispatch::Invoke` keeps
  `DISP_E_BADPARAMCOUNT` for the same refusal.
- Checked: `tools\selftest.cpp` — `put_A_X(NaN) is refused with E_INVALIDARG`
  (was `FAILED(...)`, which did not check the code); `126 checks, 0 failed`.

### 51. A huge finite coordinate turned Radius into Infinity and E into NaN

Writes were checked for finiteness only, so `A_X = 1e308` was accepted and the
circle radius (a square root of a sum of squares) came out `Infinity` while
`E_X` read `NaN` — the same garbage the NaN check was meant to prevent, only
arriving from a finite number. The load path had the same hole: a points
stream with such a value loaded it.

- Fix: `coord_usable(v)` (finite and |v| <= 1e6) is used by the interface
  (`put_value` → `E_INVALIDARG`), by `IDispatch::Invoke`
  (`DISP_E_BADPARAMCOUNT`) and by `Load` (the stream loads the default
  construction, like the NaN stream). The view is 11.6 wide at zoom 1, so
  1e6 is far outside anything the board shows.
- Checked: `tools\selftest.cpp` — `a coordinate too large to keep Radius and E
  finite is refused` (A_X = 1e308 and B_Y = -1e200 refused, A_X stays -1.6,
  Radius stays finite and positive), `a coordinate inside the bound is
  accepted` (999999.0), `Invoke B_X = 1e7 is refused with
  DISP_E_BADPARAMCOUNT and leaves 2.5`, `a points stream with a coordinate too
  large loads the default construction`; `126 checks, 0 failed`. Before the
  fix, the COM probe read `radius=Infinity ex=NaN` after `A_X = 1e308`.
  `scripts\smoke-test.ps1` re-run: all eighteen checks `True`.
- Round summary: `tools\selftest.exe` → `126 checks, 0 failed` (was 122).

## Fixed (focus/pan round)


### 50. release_focus looked for the host with GetParent alone

`pass_key` already knew that in a slide show the control's window has no
parent (`GetParent(m_hwnd)` is NULL; the host window is the one
`IOleInPlaceSite::GetWindow` gave at activation, kept in `m_parent`), but
`release_focus` still used `GetParent` alone. So in exactly the host where a
click away from the points, `R` or `Esc` is meant to hand the keyboard back,
there was no parent to hand it to: the focus stayed on the control, which
ignores the show's keys, and the key went nowhere.

- Fix: one helper `host_window()` (`GetParent(m_hwnd)`, else `m_parent`) is
  used by `pass_key` and by `release_focus`.
- Checked: code review against the slide-show path; `tools\selftest.exe` →
  `122 checks, 0 failed`; `scripts\smoke-test.ps1` re-run, all eighteen checks
  `True`. The slide-show case (no parent window) still has no automated check:
  the smoke test drives a real show but cannot read which window holds the
  focus.

### Feature: Ctrl+arrows pan the view

A show could be zoomed with `+` but only panned with the middle button, so a
keyboard-only presentation could not look around a zoomed board. `Ctrl`+arrow
now pans `ViewCenterX`/`ViewCenterY` by a tenth of the visible width or height
(a fifth with `Shift`), one undo step and one `Change("view")`. It needs no
selection and takes precedence over nudging a selected point.

- Checked: `tools\selftest.cpp` — `TranslateAccelerator takes Ctrl+Right and
  pans the view by a tenth of it`, `Ctrl+Shift+Up pans the view by a fifth of
  its height`, `one Undo takes the keyboard pan back`; `122 checks, 0 failed`.
  `scripts\smoke-test.ps1` — `Ctrl+Right pans ViewCenterX from -1 to 0.16:
  True` (the view was at -1 after the middle-button pan; a tenth of the 11.6
  wide view at zoom 1 is 1.16).
- Round summary: `tools\selftest.exe` → `122 checks, 0 failed` (was 119);
  `scripts\smoke-test.ps1` → eighteen checks, all `True`.

## Fixed (control round)


### 49. IViewObject::Draw called a null pointer a wrong aspect

`Draw` answered `DV_E_DVASPECT` both for an aspect it does not draw and for a
null `bounds`; a null `hdc` was not checked at all and reached
`CreateCompatibleBitmap(NULL, …)`, whose failure was ignored, so the function
went on drawing into a memory DC with no bitmap and bit-blt-ed to nowhere.
`RenderToDC` now also refuses a null target and a failed DC or bitmap.

- Fix: `Draw` checks `hdc` and `bounds` first (`E_POINTER`), then the aspect
  (`DV_E_DVASPECT`); `RenderToDC` returns early when the DC or the bitmap
  cannot be created.
- Checked: `tools\selftest.cpp` — `Draw refuses a null HDC with E_POINTER`,
  `Draw refuses a null bounds with E_POINTER`, `Draw refuses another aspect
  with DV_E_DVASPECT`; `119 checks, 0 failed`.

### 48. IOleControl::FreezeEvents was ignored

`FreezeEvents` answered `S_OK` and did nothing, so a container that froze the
control's events while it was initializing (the documented use) still got
`Change` events in the middle of its own setup. `OnMnemonic` answered `S_OK`
for every key, telling the container it had consumed a mnemonic the control
does not have.

- Fix: `FreezeEvents` counts nested freezes and `fire_change` skips the sink
  while the count is above zero (the view advice and `SaveObject` are not
  control events and still happen); `OnMnemonic` answers `S_FALSE`.
- Checked: `tools\selftest.cpp` — `FreezeEvents(TRUE) succeeds`,
  `no Change event while the container has events frozen`,
  `events fire again after FreezeEvents(FALSE)`,
  `OnMnemonic answers S_FALSE (no mnemonics)`; `119 checks, 0 failed`.

### 47. OLEIVERB_DISCARDUNDOSTATE did nothing

The verb means "the container is saving the object; discard the undo state".
`DoVerb` fell through to `S_OK` for it, so the history stayed in the control
after PowerPoint had saved the deck, and `Ctrl+Z` could still take the slide
back to a state the saved file no longer described.

- Fix: `DoVerb` handles `OLEIVERB_DISCARDUNDOSTATE` by clearing `m_undoN`.
- Checked: `tools\selftest.cpp` — `DoVerb(OLEIVERB_DISCARDUNDOSTATE) drops the
  undo history` (`CanUndo` true before, false after); `119 checks, 0 failed`.
  PowerPoint smoke test re-run: all seventeen checks `True`.
- Round summary: `tools\selftest.exe` → `119 checks, 0 failed` (was 111).

## Fixed (view-advise round)


### 46. IViewObject::SetAdvise took anything and GetAdvise said something else

`SetAdvise` accepted any aspect and any `advf` and threw them away;
`GetAdvise` always answered `DVASPECT_CONTENT` and `0`. So a host that set
`ADVF_PRIMEFIRST` was never called back, one that asked for
`DVASPECT_THUMBNAIL` was told `S_OK` for a picture the control never draws,
and reading the advice back gave a different pair from the one it had set.

- Fix: `SetAdvise` refuses an aspect other than `DVASPECT_CONTENT` with
  `DV_E_DVASPECT`; it keeps the aspect and the flags and `GetAdvise` reports
  them. `ADVF_PRIMEFIRST` calls `OnViewChange` at once and `ADVF_ONLYONCE`
  drops the sink after the first change (in `notify_view_change`, which still
  asks the site to save).
- Checked: `tools\selftest.cpp` — `SetAdvise refuses an aspect the control does
  not draw`, `GetAdvise reports the aspect, the flags and the sink SetAdvise
  was given`, `a change calls OnViewChange(DVASPECT_CONTENT) on the advised
  sink`, `ADVF_PRIMEFIRST fires OnViewChange at once`, `GetAdvise reports the
  ADVF_PRIMEFIRST flag that was set`, `SetAdvise(ADVF_ONLYONCE) does not fire
  by itself`, `ADVF_ONLYONCE ends the advice after the first change`,
  `GetAdvise answers no sink after ADVF_ONLYONCE ended the advice`,
  `SetAdvise(NULL) clears the advice`; `111 checks, 0 failed` (was 100).
  `scripts\smoke-test.ps1` re-run: all seventeen checks `True`.
- Round summary: `tools\selftest.exe` → `111 checks, 0 failed`.

## Fixed (UI-active round)


### 45. InPlaceDeactivate still changed the view for a pan that never moved

The same no-op rule as finding 39, in the one place the round before forgot:
InPlaceDeactivate still called changed_view() for any pan in progress when
the window went away, so leaving a slide right after pressing the middle button
marked the deck dirty and raised Change("view") without the view having moved.

- Fix: InPlaceDeactivate calls changed_view() only when m_panPushed (the
  pan actually moved) and clears the flag there too.
- Checked: the code path is the one the smoke test drives when it leaves the
  slide mid-pan (the pan has moved, so the view change still happens:
  saved ViewCenterX = -1 after the pan: True, … still -1 after the slide
  round trip: True); 	ools\selftest.exe → 100 checks, 0 failed.

### 44. UIDeactivate did not tell the site it had left UI-active state

Activating in place called IOleInPlaceSite::OnInPlaceActivate and gave
ourselves to the frame (SetActiveObject), but never called
OnUIActivate, and UIDeactivate dropped the frame's active object without
OnUIDeactivate. A container that tracks which object owns the frame's UI (a
frame that shows the object's menus/toolbars, a host that keys its keyboard
handling off that state) saw the object's UI-active state change without being
told.

- Fix: ActivateInPlace calls m_inPlaceSite->OnUIActivate() before
  SetActiveObject, and UIDeactivate calls
  m_inPlaceSite->OnUIDeactivate(FALSE) after clearing the frame's object.
- Checked: PowerPoint smoke test re-run against the new build: all seventeen
  checks True (insert, slide show, drag, arrows, zoom, reset, grid, pan, undo,
  and the three Presentation.Saved checks); 	ools\selftest.exe → 100 checks,
  0 failed.

### 43. A failed CreateWindow left the site in the in-place active state

ActivateInPlace called OnInPlaceActivate() and then returned E_FAIL when
CreateWindowExA failed, without OnInPlaceDeactivate(). The site then
believed an in-place object existed where there was no window, and a later
InPlaceDeactivate found no window to tear down (if (!m_hwnd) early return)
so the site's state was never corrected.

- Fix: a failed window creation calls m_inPlaceSite->OnInPlaceDeactivate(),
  releases the frame, and leaves m_active FALSE.
- Checked: reviewed against the activation path; 	ools\selftest.exe → 100
  checks, 0 failed; PowerPoint smoke test re-run, all seventeen checks True.

## Fixed (click round)


### 42. A click that only selected a point raised Change("drag") and asked the slide to save

`end_drag(true)` ran on every left-button release that had picked a point,
whether or not the drag moved it. It called `notify_view_change()`
(`OnViewChange` + `IOleClientSite::SaveObject`) and raised `Change("drag")`. So
a single click on a point — the normal way to select it for the arrow keys —
told PowerPoint the deck had changed and made the presenter save a document
that was identical to the one on disk.

- Fix: `end_drag` keeps the decision `m_dragPushed`, the flag that already
  guards the undo step, clears it when the gesture ends, and calls
  `notify_view_change()` + `fire_change("drag")` only when the point really
  moved. The selection ring still repaints (the click already invalidated the
  window).
- Checked: `scripts\smoke-test.ps1` saves a deck, then clicks A and reads
  `Presentation.Saved` (`msoTrue` = -1):
  `the deck is saved before the no-op clicks: True`,
  `still saved after a click that only selects a point: True`,
  `still saved after a middle click without a move: True`; the fourteen
  saved-storage checks still all `True` (a real drag still saves).
  `tools\selftest.exe` → `100 checks, 0 failed`.

## Fixed (save/init round)

### 41. InitNew left the previous state in a used object

`InitNew` only set the dirty flag. OLE calls it when a container creates the
object, and the object is supposed to be in its initial state afterwards; a
control that had been loaded or edited before kept its construction, view,
grid step, history and selection. `Load` had the same list of resets written
out by hand, which is how the two drifted apart.

- Fix: one `start_fresh()` helper (default construction and view, snapping
  off, empty history, no selection, no drag or pan in progress) is called by
  both `InitNew` and `Load`; `InitNew` still marks the object dirty.
- Checked: `tools\selftest.cpp` — `InitNew resets the object to the default
  state and marks it dirty` (after `put_A_X(4.0)`, `put_Zoom(2.0)` and
  `put_Snap(0.5)`: `A_X = -1.6`, zoom `1.0`, snap off, `CanUndo` false,
  `IsDirty` `S_OK`); `100 checks, 0 failed`.

### 40. A failed write was reported as a successful save

`Save` ignored the results of `Write` and `Commit` on the points stream, and
skipped the view stream altogether when it could not be created — both while
returning `S_OK`. A container that reads `S_OK` believes the deck holds the
board it was never given.

- Fix: `Save` checks `Write` (including the byte count) and `Commit` on both
  streams and answers `E_FAIL` when either fails or the view stream cannot be
  created. Only the `NULL` storage case (save for shutdown, finding 19) still
  does nothing and succeeds.
- Checked: `tools\selftest.cpp` — the save/load round trip through a scratch
  storage still passes (`Save writes the board into the storage`), `100 checks,
  0 failed`; `scripts\smoke-test.ps1` re-run: all fourteen saved-storage checks
  `True`.

### 39. A middle click without a move raised Change("view") and dirtying the slide

A pan is one gesture, and `WM_MBUTTONUP` always called `changed_view()`, which
marks the control dirty, asks the container to save and raises
`Change("view")`. Pressing and releasing the middle button on the board
without moving therefore made PowerPoint think the slide had changed. A pan
interrupted by `WM_CAPTURECHANGED` / `WM_CANCELMODE` did the same.

- Fix: both paths call `changed_view()` only when the pan actually moved the
  view (`m_panPushed`, the same flag that guards the undo step), and clear it
  when the gesture ends. The mouse-move path already set the dirty flag only
  when the cursor position changed.
- Checked: `tools\selftest.cpp` — `100 checks, 0 failed`; `scripts\smoke-test.ps1`
  re-run: `saved ViewCenterX = -1 after the pan` and the slide round trip
  `True` (a real pan still changes and saves the view).
- Round summary: `tools\selftest.exe` → `100 checks, 0 failed` (was 99).

## Fixed (load round)

### 38. Load left the previous construction in place when the stream was missing or bad

`Load` reset the view and the grid to their defaults but only overwrote the
points when the `GeoBoard` stream existed and held four finite points. A
storage without that stream, or one whose first point was `NaN`, therefore
loaded whatever construction the control had before, while the view described
the stored document: the picture on the slide and the view in the stream came
from two different decks.

- Fix: `Load` assigns the default construction before reading the points
  stream, and an invalid stream leaves those defaults.
- Checked: `tools\selftest.cpp` — `a storage with no points stream loads the
  default construction` and `a points stream with NaN loads the default
  construction` (both set `A_X = 4` first and read `-1.6` back);
  `99 checks, 0 failed`. `scripts\smoke-test.ps1` re-run: all fourteen
  saved-storage checks `True`.
- Round summary: `tools\selftest.exe` → `99 checks, 0 failed` (was 97).

## Fixed (no-op round)

### 37. DoVerb said S_OK for a verb it did not do

`DoVerb` handled the activation verbs and returned `S_OK` for everything
else, including `OLEIVERB_OPEN`: a host that asked for a separate-window
activation was told it had worked, with no window in sight.

- Fix: `OLEIVERB_OPEN` answers `E_NOTIMPL` (the Windows SDK has no
  `OLE_E_NOT_SUPPORTED` to return; `OLEIVERB_DISCARDUNDOSTATE` and anything
  else still answers `S_OK`, which is the right answer for them).
- Checked: `tools\selftest.cpp` — `DoVerb(OLEIVERB_OPEN) answers E_NOTIMPL`.

### 36. SetClientSite(NULL) left the control in place

`SetClientSite` only swapped the pointer. OLE calls it with `NULL` when the
container detaches the object; an object that is in-place active must leave
the in-place state at that point. Ours kept its window and its
`IOleInPlaceSite` (whose parent, the site itself, was just released), so the
next mouse message, `SetObjectRects`, `InPlaceDeactivate` or `SaveObject`
reached a site the container had already let go.

- Fix: `SetClientSite(NULL)` deactivates in place first when the window
  exists.
- Checked: `tools\selftest.cpp` — `SetClientSite(NULL) succeeds and
  GetClientSite refuses a null out parameter`; the PowerPoint smoke test
  still passes end to end (its activation path is unchanged).

### 35. A write of the value already stored dirtied the slide and raised an event

`set_coord_value`, `set_view_value`, `reset_board` and `reset_view` marked the
control dirty, told the client (`OnViewChange` + `SaveObject`) and raised
`Change` whether or not anything changed. The self test showed `IsDirty` was
`S_OK` after a put of the value that was already there; `Reset` on an untouched
construction did the same. The undo stack already skipped a no-op (finding
30's sibling), so the history and the dirty flag disagreed. So did
`nudge_sel` when the snapped target was the point itself.

- Fix: each of the five returns early when the state it would store equals the
  state it has (no undo step, no dirty flag, no `OnViewChange`/`SaveObject`,
  no `Change` event). `nudge_sel` still reports the key as used in that case,
  so an arrow press with a selection does not turn the slide.
- Checked: `tools\selftest.cpp` — `writes of the values already stored raise no
  Change event` (sink count stays 3 after `put_B_X(1.2)`, `put_Zoom(1.5)`,
  `put_ViewCenterX(0.0)` and `Reset()` on the default construction), `a write
  of the values already stored leaves the control clean` (`IsDirty` is
  `S_FALSE` after `Save(NULL)`), and `97 checks, 0 failed`.
  `scripts\smoke-test.ps1` re-run: all fourteen saved-storage checks `True`.
- Round summary: `tools\selftest.exe` → `97 checks, 0 failed` (was 93).

## Fixed (protocol round)

### 34. The data-advise family answered E_NOTIMPL

`IDataObject::DAdvise`, `DUnadvise` and `EnumDAdvise` returned `E_NOTIMPL`.
OLE defines `OLE_E_ADVISENOTSUPPORTED` for a data object that does not offer
data-change advice, and a container testing for that code (or passing the
result on to its own caller) saw a generic "not implemented" instead of the
documented answer.

- Fix: the three methods answer `OLE_E_ADVISENOTSUPPORTED`; `EnumDAdvise`
  still clears its out parameter first.
- Checked: `tools\selftest.cpp` calls all three and gets
  `OLE_E_ADVISENOTSUPPORTED` (`the data-advise family answers
  OLE_E_ADVISENOTSUPPORTED`).

### 33. lindex was ignored, so every index was "the picture"

`GetData` and `QueryGetData` checked the clipboard format, the aspect and the
TYMED but not `FORMATETC::lindex`. The self test's format enumeration lists
`lindex = -1`, and the control serves exactly one datum (the picture of the
board), but a request for `lindex = 0` was answered the same way. OLE's
contract says a data object returns `DV_E_FORMATETC` for an index it does not
hold.

- Fix: both methods refuse `lindex != -1` with `DV_E_FORMATETC`.
- Checked: `tools\selftest.cpp` — `QueryGetData and GetData refuse a format
  with lindex other than -1` (and the storage medium stays untouched, `tymed`
  0).

### 32. SetExtent/GetExtent took and returned a size for any aspect

`GetExtent` returned the stored size and `SetExtent` stored whatever it was
given, regardless of `dwAspect` and of the values. OLE says only
`DVASPECT_CONTENT` has a size (the other aspects answer `DV_E_DVASPECT`), and
a zero or negative extent is not a size: `pixel_size` quietly drew at the
default 560x360 while the extent the host held was 0, so the picture and the
shape's extent disagreed.

- Fix: `SetExtent`/`GetExtent` refuse any aspect other than `DVASPECT_CONTENT`
  with `DV_E_DVASPECT`, and `SetExtent` refuses a non-positive `cx`/`cy` with
  `E_INVALIDARG`, keeping the old extent.
- Checked: `tools\selftest.cpp` — `GetExtent returns a content size`, `SetExtent
  then GetExtent round-trips the size` (1693 x 1270), `SetExtent and GetExtent
  refuse an aspect other than content`, `SetExtent refuses a zero size and
  keeps the old one`. `scripts\smoke-test.ps1` re-run against the new build:
  all fourteen saved-storage checks still `True`, so PowerPoint's own
  activation still goes through (it never asked for another aspect).
- Round summary: `tools\selftest.exe` → `93 checks, 0 failed` (was 86).

## Fixed (undo round 2)

### 31. A load kept the undo history of the previous document

`Load` replaced the construction, the view and the grid step but left the undo
stack alone, and the selection index with it. The control's own `Load` is
what runs when a host loads a stored object into an existing instance (and
what the self test's save/load round trip calls), so `Undo()` after a load
restored a state from before the load: a point, a view or a grid that was
never saved in this document, and Ctrl+Z took away what the load had just put
back.

- Fix: `Load` clears the undo history (`m_undoN = 0`), drops the selection and
  the per-gesture flags once the streams are read.
- Checked: `tools\selftest.cpp`, after a save and a load that restores the
  points, the view and the snap step: `Load starts with an empty undo history`
  (`CanUndo` reads `FALSE`); `86 checks, 0 failed`.

### 30. A drag that snapped back onto the same spot cost an undo step

`WM_MOUSEMOVE` pushed the undo snapshot on the first move of a drag, before it
knew whether the snapped point landed anywhere new. With a grid on, a drag
that stays inside one cell (`2.5, 0.5` dragged to `2.6, 0.52`, expecting
`2.5, 0.5`) pushed a snapshot identical to the state already standing there,
so `Undo()` and Ctrl+Z did nothing visible and took two undos to get back to
the change before the drag. The same first-move push in the pan branch cost a
step for a move that reported the same cursor position.

- Fix: the drag branch snaps first, compares the snapped point with the point
  being dragged (`same_point`) and returns when they are equal; `push_undo()`
  runs only when the point really leaves its place, and `m_dragPushed` is set
  then. The pan branch returns on a zero delta and pushes on the first move
  that moves the view.
- Checked: `scripts\smoke-test.ps1` drags A from `(2.5, 0.5)` to `(2.6, 0.52)`
  with the 0.5 grid on, saves `board-drag-same.pptx` (the saved construction
  is still `2.5, 0.5`), sends Ctrl+Z and saves `board-drag-same-undo.pptx`:
  `A is still 2.5 after a drag that snaps back to the same spot: True`,
  `Ctrl+Z after that no-op drag takes back the real drag (A = -1.6): True`,
  `and leaves no 2.5 behind: True`. The deck stream confirms it:
  `board-drag-same.pptx` holds `2.5 0.5 1.2 1.4 2.2000 -1.6 -0.4 2.6`,
  `board-drag-same-undo.pptx` holds `-1.6 -0.9 1.2 1.4 2.2 -1.6 -0.4 2.6`
  with the same view `0 -0.7 1.0 0.5`.

## Fixed (undo round)

### 29. A forwarded key was posted to a window that was not there

`pass_key` handed a key the control does not use to `GetParent(m_hwnd)`. In
PowerPoint's slide show that is `NULL` for the control's window (the probe
printed `posted 0x27 to 7539412 (parent 0)`), so the forwarded key was
dropped silently: while the control held the focus, the host's own keys had
no way through the `WM_KEYDOWN` path at all.

- Fix: `ActivateInPlace` remembers the window `IOleInPlaceSite::GetWindow`
  returned in `m_parent`, and `pass_key` falls back to it when
  `GetParent(m_hwnd)` is `NULL`.
- Checked: the trace log shows the stored parent (`parent=0000000000600938`
  from `GetWindow`). In a slide show, an `N` posted to the control with
  nothing selected moved the show to slide 2 (`position after N posted to the
  control: 2`). With the control holding the focus (a click on A), the same
  posted `N` left the show on slide 1 (`position after N with the control
  focused: 1`), so the end-to-end delivery of a key forwarded *from a focused
  control window* is still open; this session has no foreground window, so
  real input cannot be tried here. What is certain is that the old code posted
  to `NULL` and the new code posts to the host window PowerPoint gave us.

### 28. The keyboard went dead after leaving and rejoining the slide

PowerPoint does not put the focus back into a control that was deactivated and
reactivated by a slide change. `InPlaceDeactivate` destroyed the window and
`ActivateInPlace` created a new one, but the new window never took the
keyboard back: focus stayed on the slide show window, and every key posted to
the control window after the round trip did nothing. In the smoke test three
`+` presses after the pan round trip left `Zoom = 1` (`zoom = 1.728 after
three Plus presses: False`), where the same press before the round trip
changed the zoom.

- Fix: `InPlaceDeactivate` records whether the control held the focus
  (`m_restoreFocus = GetFocus() == m_hwnd`); `ActivateInPlace`, after
  `ShowWindow`, calls `SetFocus(m_hwnd)` when it did.
- Checked: `scripts\smoke-test.ps1` presses `+` three times after the slide
  round trip and saves the deck; `zoom = 1.728 after three Plus presses: True`
  (it was `False` before). The run then sends `Ctrl+Z` twice and saves a deck
  after each: `zoom = 1.44 after Ctrl+Z: True`,
  `zoom is no longer 1.728 after Ctrl+Z: True`,
  `zoom is no longer 1.44 after a second Ctrl+Z: True`; the `GeoBoardView`
  stream of the three decks holds 1.728, 1.44 and 1.2. `Ctrl+Z` in the smoke
  test is posted to the control window with `VK_CONTROL` set in that thread's
  keyboard state (`AttachThreadInput` + `SetKeyboardState`), because this
  session has no foreground window for `keybd_event` to reach. The trace log
  showed focus on the control window again after `ActivateInPlace`, which is
  why the key messages arrive at all.
- Round summary: `tools\selftest.exe` → `85 checks, 0 failed` (was 72);
  `scripts\smoke-test.ps1` → all saved-storage checks `True`.

## Fixed (pan round)

### 27. A pan in progress survived the control's window

A middle-button pan sets `m_pan` in `WM_MBUTTONDOWN` and clears it in
`WM_MBUTTONUP`; `WM_CAPTURECHANGED`/`WM_CANCELMODE` clear it too. None of
those fire when the control's window is destroyed under the gesture:
`InPlaceDeactivate` (a slide change, leaving the show, closing the slide)
destroyed the window with `m_pan` still set. The next mouse move after the
control was reactivated went on panning the view with no button held, and the
view moved by every cursor move until a button was pressed and released again.

Seen in a slide show: middle button down, a move, `GotoSlide(2)`,
`GotoSlide(1)`, then two bare mouse moves with no button: the saved
`GeoBoardView` stream held `ViewCenterX = -2.1191`, which is the pan before
the slide change (-1.0596) minus 60 px of the bare moves. After the fix the
same sequence leaves `ViewCenterX` at -1.0596 (the pan that really happened).

- Fix: `InPlaceDeactivate`, before destroying the window, ends a drag still in
  progress through `end_drag(true)` (keeping what was dragged and notifying)
  and drops a pan (`m_pan = 0`, release capture if held, `changed_view()`).
- Checked: `scripts\smoke-test.ps1` now pans by one world unit with the middle
  button (57 px in a 714x536 client) and never releases it, saves
  `board-pan.pptx`, switches to slide 2 and back, posts two bare moves, saves
  `board-return.pptx`, and scans both for `ViewCenterX = -1`: both report
  `True` (`saved ViewCenterX = -1 after the pan: True`,
  `saved ViewCenterX is still -1 after the slide round trip: True`).
  `tools\selftest.exe` is unchanged at `72 checks, 0 failed`.

## Fixed (grid round)

### 26. The keyboard worked only while the control held the focus

Finding 24 made `TranslateAccelerator` take the focus back when a key reached
the control through the container's message loop, and left the actual key
handling in `WM_KEYDOWN`. The new `G` key exposed the gap: after `R` hands the
focus back to the slide window (`release_focus`), a posted key never arrived —
the trace log showed no `WM_KEYDOWN` for `G` at all, and a saved deck after
`G` and a drag still had snapping off (the drag stored 2.33 / 0.41 instead of
grid points). In other words, every key but the one that sets the grid worked
only after the user clicked a point first, which is exactly the order a
presenter does not use.

- Fix: the key handling moved into `key_command(vk)` and both paths call it:
  `WM_KEYDOWN` on the control's own window and
  `IOleInPlaceActiveObject::TranslateAccelerator`, which returns `S_OK` for a
  key the control acts on and `S_FALSE` otherwise. The container calls
  `TranslateAccelerator` before its own window sees the key, so the show's keys
  work whether or not the control holds the focus, and a key the control does
  not use (no selection, an unknown key, Esc with nothing selected) still
  reaches the slide. `give_focus` is gone: taking the focus is no longer what
  makes the keys work. `key_command` is also the natural place for the
  snap-aware arrow step: with a grid on, an arrow moves the selection by one
  grid step (two with Shift), and the moved point is snapped.
- Checked: `selftest.exe` now has `TranslateAccelerator` checks — `+` gives
  `S_OK` and `Zoom = 1.2`, `G` gives `S_OK` and `Snap = 0.5`, an arrow key with
  no selection and an unknown key give `S_FALSE`, a key-up gives `S_FALSE` —
  and the total is `72 checks, 0 failed`. `scripts\smoke-test.ps1` presses `0`
  (view back to the default), clicks A, presses `G`, drags A to (2.33, 0.42)
  and the saved `GeoBoard` stream holds (2.5, 0.5); the script's own scan
  reports `saved A_X = 2.5 with the grid on (drag to 2.33): True` and
  `saved A_Y = 0.5 with the grid on (drag to 0.42): True`. Before the fix the
  same two lines reported `False` and the stream held 2.331 / 0.4125. The
  trace log during the failing run had `drag start idx=0` with no `WM_KEYDOWN`
  after the `R` key, which is the evidence for the diagnosis.

## Fixed

### 1. Window class registered inside `DllMain`

`DllMain` called `RegisterClassExA`, which loads user32 work under the loader
lock. Loader-lock callbacks are the classic way a COM DLL deadlocks in a host
that is starting other DLLs at the same time.

- Fix: `ensure_window_class()` now runs lazily from `ActivateInPlace`, right
  before `CreateWindowExA`, and treats `ERROR_CLASS_ALREADY_EXISTS` as success.
- `DllMain` now only stores the HINSTANCE and disables thread notifications.

### 2. `InPlaceDeactivate` released the frame before leaving UI-active state

`m_frame->Release()` ran first, so the following `UIDeactivate()` saw a NULL
`m_frame` and never told the container `SetActiveObject(NULL)`. It also never
called `IOleInPlaceSite::OnInPlaceDeactivate`, which the site expects once the
object has deactivated itself.

- Fix: `UIDeactivate()` first, then release the frame, destroy the window,
  then `m_inPlaceSite->OnInPlaceDeactivate()` and release the site. A drag in
  progress is cancelled.

### 3. Destructor left the window and site behind

The destructor only released the advise sink. If the object was destroyed
without a prior `IOleObject::Close`, the child window (owned by another
window) and the site reference leaked.

- Fix: the destructor calls `InPlaceDeactivate()` and releases `m_site`.

### 4. Drag was not ended when capture was lost

`WM_LBUTTONUP` ended a drag, but Alt-Tab, a modal dialog or another window
stealing the mouse produced `WM_CAPTURECHANGED`/`WM_CANCELMODE` while `m_drag`
stayed set. The next mouse move over the control kept moving the point without
a button held, and the new position was never saved to the client.

- Fix: one `end_drag(bool notify)` path used by `WM_LBUTTONUP`,
  `WM_CAPTURECHANGED` and `WM_CANCELMODE`; it logs, clears the drag, releases
  capture only if still held, and notifies when asked.

### 5. `WM_SETCURSOR` overrode the hand cursor everywhere

The handler answered every `WM_SETCURSOR`, including the non-client area
(caption, borders, scroll bars if any), so the resize and arrow cursors were
replaced by a hand/arrow decided from client coordinates.

- Fix: only handle `HTCLIENT`; everything else goes to `DefWindowProc`.

### 6. `GetAdvise` always reported no sink

`IViewObject2::GetAdvise` returned `S_OK` with `NULL` and did not fill the
aspect or flags, although `SetAdvise` had stored the sink.

- Fix: returns the stored sink (AddRef'd), `DVASPECT_CONTENT` and advf 0.

### 7. Registered `MiscStatus` disagreed with `GetMiscStatus`

The registry said `131473` (`0x20191`, which includes `OLEMISC_CANTLINKINSIDE`);
`GetMiscStatus` returned `0x20181`
(`RECOMPOSEONRESIZE|INSIDEOUT|ACTIVATEWHENVISIBLE|SETCLIENTSITEFIRST`). OLE
reads the registry value at insert time.

- Fix: `DllRegisterServer` formats the same constant the interface returns, so
  they cannot drift again.

### 8. `pixel_size` jumped to a default size for small extents

Any extent under 64 px in one dimension was replaced by 560×360, so shrinking
the control in PowerPoint could suddenly render at a different size than the
shape. Zero or negative extents also produced a zero-sized EMF.

- Fix: non-positive extents fall back to the default 560×360; positive small
  ones are clamped to 16 px. The same helper is now used by `SetExtent`,
  `ActivateInPlace` and `GetData`.

### 9. Loaded points were not validated

`IPersistStorage::Load` accepted any 32 bytes as four points, including NaN or
infinite coordinates, which would later be drawn or draggable as garbage.

- Fix: all four points must be finite (`_finite`); otherwise the defaults stay.

### 10. `CreateFontA` failure was not checked

`SelectObject(dc, NULL)` would leave the previous font and then `DeleteObject`
was called on NULL. Not fatal, but sloppy.

- Fix: restore and delete only what was created.

### 11. Drag coordinate mapping duplicated the view maths

`WM_MOUSEMOVE` recomputed the inverse of `View::px`/`py` inline.

- Fix: `view_to_world(v, x, y)` is the single inverse; the drawing and hit
  testing use the same `View` and pixel size source.

### 12. Trace log path was hard-coded to the author's machine

`/DGEOCTL_TRACE` wrote to an absolute path under the CUI checkout.

- Fix: the log is `%TEMP%\GeoBoard-ctl.log`.

## Fixed (scripting round)

### 13. `IDispatch` exposed nothing

`IGeoBoard` was an empty dispinterface and there was no event source, so no
host could read a point, move one, or learn that a drag had changed the
construction.

- Fix: `IGeoBoard` is now a dual interface with the four points read/write,
  `E_X`, `E_Y`, `Radius` read-only and `Reset` (DISPIDs 1–11, 100); the
  methods dispatch onto the same helpers the vtable uses. A
  `IConnectionPointContainer` plus `IGeoBoardEvents::Change(BSTR)` raise
  `"point"`, `"reset"` and `"drag"` after the state has changed.
- Checked: `tools/selftest.exe` (30 checks, 0 failed) — direct interface,
  `GetIDsOfNames`/`Invoke` put and get, an unknown name failing, the
  connection point advised and both `Change("point")` and `Change("reset")`
  received.

### 14. Type library registered only under the neutral locale key

`RegisterTypeLibForUser` writes `TypeLib\{LIBID}\1.0\0\win32|win64` but not
the locale-specific keys. `LoadRegTypeLib` with a locale (PowerPoint uses
`LOCALE_USER_DEFAULT`, an English Office may use 409) then falls back to a
machine-wide HKLM entry for the same LIBID — here an older build under
`C:\...\CUI\geo-ctl\GeoBoard.tlb` that cannot be deleted without elevation.
That library's coclass still has the old CLSID, so once any GUID changed, host
insertion failed with `TYPE_E_ELEMENTNOTFOUND` while direct automation of the
DLL itself still worked.

- Fix: `DllRegisterServer` keeps the `RegisterTypeLibForUser` call and also
  writes `1.0\{0,409,user,system}\win32|win64` for the DLL, so the per-user
  keys shadow the stale machine-wide entry for every locale a host asks for.
- Checked: `LoadRegTypeLib(LIBID_GeoBoardLib, 1, 0, lcid)` for lcid 0x400,
  0, 0x409, 0x804, 0x800 now all return the control's own library
  (`IGeoBoard funcs=27`; before the fix the first four returned `funcs=0`),
  and `Shapes.AddOLEObject(..., "GeoBoard.Control")` inserts `GeoBoard1`
  again.

### 15. Trace log could not be written under a sandboxed host

`/DGEOCTL_TRACE` always wrote `%TEMP%\GeoBoard-ctl.log`; a process that may
write its working directory but not `%TEMP%` (this audit was run in one)
silently produced no log, which made "no output" indistinguishable from "the
DLL never loaded".

- Fix: `GEOCTL_LOG` overrides the path (a full file path); `%TEMP%` stays the
  default. `docs/architecture.md` and the README say so.

### 16. The connection point was deleted while a host could still hold it

`~GeoCtl` did `delete m_evtPoint`, so a host that had asked for the connection
point and still had a reference would later call into freed memory; and the
connection point had no destructor, so the advised sink was leaked when the
control went away.

- Fix: `CtlEventPoint::DetachOwner()` drops the sink and the back pointer;
  `~GeoCtl` calls it and then `Release()`s its own reference instead of
  deleting. `GetConnectionPointContainer` fails once detached. `fire()` holds
  the sink for the duration of the call so a handler that unadvises (or
  releases the control) cannot pull it out from under the call.
- Checked: `selftest.exe` — second `Advise` refused, `Unadvise` once, no event
  after it; the control is released in the same run with no crash.

### 17. Automation accepted a non-finite coordinate

Finding 9 validated points loaded from storage, but a value written through
`IGeoBoard` or `IDispatch` went straight into the board, so `NaN` or an
infinite number could be set and drawn.

- Fix: the put path (both the vtable method and `Invoke`) refuses a
  non-finite value before it reaches the board; `set_coord_value` also checks
  that the DISPID is one of the eight writable point properties.
- Checked: `selftest.exe` — `put_A_X(NaN)` fails and `A_X` stays `-1.6`.

### 18. The connection enumerators were `E_NOTIMPL`

`IConnectionPoint::EnumConnections` and
`IConnectionPointContainer::EnumConnectionPoints` returned `E_NOTIMPL`, which
is legal for a container but makes advise-finding code paths fail: a host
that walks the connection points to find the one it knows the IID of, or
lists its connected sinks to unadvise them, got no list.

- Fix: both enumerators are implemented over one-element snapshots
  (`CtlConnectEnum`, `CtlConnPointEnum`); `Clone` copies the position, `Skip`
  returns `S_OK` only when it stayed inside the list, and the connection
  snapshot holds a reference on the sink so it stays valid after an unadvise.
- Checked: `selftest.exe` — `EnumConnections` returns the advised sink and its
  cookie, is exhausted afterwards, and its clone starts over;
  `EnumConnectionPoints` returns exactly one point whose IID is
  `IGeoBoardEvents`.

### 19. `IPersistStorage::Save(NULL)` returned `E_POINTER`

The container may call `Save` with a NULL storage (it is about to close and
just wants the dirty flag cleared, or it is out of memory). Returning a
failure there makes the container report the save as failed while closing.

- Fix: `Save(NULL, …)` now clears the dirty flag and succeeds, as the
  contract asks; a real save is unchanged.
- Checked: `selftest.exe` — `IsDirty() == S_OK` after a change, `Save(NULL)`
  succeeds and `IsDirty() == S_FALSE` afterwards.

## Fixed (version round)

### 25. The resource file claimed version 1.0.0.0

`src/geo_ctl.rc` carried `FILEVERSION 1,0,0,0` and the strings `"1.0.0.0"`
while the project's own history is in [`CHANGELOG.md`](../CHANGELOG.md)
(0.8.0 at this point). A reader comparing Properties > Details of the DLL
with the changelog saw two different answers, and the version resource is
the one thing Windows shows to a user.

- Fix: `FILEVERSION`/`PRODUCTVERSION` and the `FileVersion`/`ProductVersion`
  strings are now 0.9.0.0, tracking the changelog (the release this change
  ships in). The type library version
  (`1.0`, in the IDL and in `LoadRegTypeLib`) and the control's `Version`
  registry value (`1.0`, an OLE class version, not a product release) stay
  as they are; the README says so.
- Checked: after `build.cmd` and `register.cmd`,
  `(Get-Item src\GeoBoard.dll).VersionInfo` reports `FileVersion 0.9.0.0`,
  `ProductVersion 0.9.0.0`; `tools\selftest.exe` still prints
  `56 checks, 0 failed`.

## Fixed (focus round)

### 24. The keyboard keys could not work, and could not get out of the way

The arrow-key round called `SetFocus` on `WM_LBUTTONDOWN` and asked
`WM_GETDLGCODE` for arrows unconditionally. In a slide show PowerPoint's slide
window keeps the focus after the mouse activation, so a key the user pressed
went to the slide, not to the control; and the control never had a way to give
the keyboard back once it had it, so the show's own keys (next slide, Esc to
end) would stop working after a look at the board.

- Fix: the click that starts a drag takes the focus; a click away from the
  points, `R` and `Esc` (when a selection exists) give it back to the parent
  window (`release_focus`); keys the control does not use are reposted to the
  parent (`pass_key`); `WM_GETDLGCODE` asks for arrows and Tab only while
  `m_sel >= 0`; `TranslateAccelerator` sees a keyboard message through the
  container's loop and calls `give_focus`, which takes the focus back for the
  next key.
- Checked: `selftest.exe` (56 checks, 0 failed), `scripts\smoke-test.ps1`
  again (click A, three Right → `A_X = -1.3`; `+` twice → `Zoom = 1.44`; `R`
  → `A_X = -1.6`; all three saved storages matched), and a
  `GetGUIThreadInfo` probe in a slide show: `focus=parent` before any click,
  `focus=control` after a click on A, `focus=parent` after `R` and after an
  empty click, `focus=control` after clicking A again. A captured frame
  shows the orange selection ring on A.
- Later revision (finding 26): the key handling itself moved into
  `TranslateAccelerator` through a shared `key_command`, so keys no longer
  depend on the focus at all and `give_focus` was removed; `release_focus`,
  `pass_key` and `WM_GETDLGCODE` stay as described.

## Fixed (data-object round)

### 23. The data object refused to say what formats it serves

`EnumFormatEtc` returned `E_NOTIMPL` on both directions and
`GetCanonicalFormatEtc` returned `E_NOTIMPL` with only `ptd` cleared. A
container that discovers formats by enumerating them (the documented
`IDataObject` route, and what clipboard and drag-drop code uses) could not
learn that the control offers an EMF and a metafile picture; the
`GetCanonicalFormatEtc` result was also missing its documented
`DATA_S_SAMEFORMATETC` / `S_OK` results.

- Fix: `CtlFormatEnum` implements `IEnumFORMATETC` over the two formats
  `GetData` serves (`CF_ENHMETAFILE`/`TYMED_ENHMF`, then
  `CF_METAFILEPICT`/`TYMED_MFPICT`, `DVASPECT_CONTENT`, `lindex -1`,
  `ptd NULL`) with `Next` (which refuses `celt > 1` and a NULL `fetched`),
  `Skip`, `Reset` and `Clone`; `EnumFormatEtc(DATADIR_GET)` returns it,
  `DATADIR_SET` stays `E_NOTIMPL`. `GetCanonicalFormatEtc` copies the
  request, clears `ptd`, and returns `S_OK` (`DATA_S_SAMEFORMATETC` when the
  request named a device).
- Checked: `tools\selftest.exe` (56 checks, 0 failed) — `QueryGetData` on
  both metafile formats and `CF_BITMAP` refused, the enumerator listing EMF
  then WMF, exhaustion, `Reset`, `Clone` continuing at the same place,
  `DATADIR_SET` refused, and both `GetCanonicalFormatEtc` results. The
  PowerPoint smoke test was re-run after the change and still inserts,
  drags, nudges, zooms and saves.

## Fixed (keyboard rounds)

### 22. Zoom and reset were mouse-only

The wheel and the `Reset` button (or `Reset()` from a script) were the only
way to change the view or restart the construction; a slide show driven from
the keyboard could not zoom back after a stray wheel turn and could not undo
a drag.

- Fix: `+`/`-` zoom about the centre of the client through `zoom_about`
  (the same code the wheel uses, `1.2` per press, clamped to [0.25, 8]); `0`
  calls `reset_view()`, `R` calls `reset_board()` and clears the selection,
  `Esc` clears the selection.
- Checked: `scripts\smoke-test.ps1` saves the deck after the drag and the
  arrow nudge (`A_X = -1.3`), after two `+` presses (`Zoom = 1.44`) and after
  `R` (`A_X = -1.6`), and reads each saved `ppt/activeX/activeX1.bin` to
  confirm the value is in the storage: all three printed `True`.

### 21. A point could only be moved with the mouse

A presentation is often driven from a lectern: an arrow key is a safer way to
move a point by a known amount than a mouse drag, and a click left no mark of
what would move.

- Fix: a click stores the point in `m_sel` and `draw_board` rings it (window
  only; the EMF passes `-1`). `WM_KEYDOWN` moves the selection by 0.1 world
  units, 0.5 with Shift, and Tab/Shift-Tab walks the four points.
  `WM_GETDLGCODE` returns `DLGC_WANTARROWS | DLGC_WANTTAB`. The move goes
  through `nudge_sel`, which dirties the control, invalidates, calls
  `notify_view_change` and raises `Change("point")` like an automation put.
- Checked: `scripts\smoke-test.ps1` posts a click on A and three
  `WM_KEYDOWN`/`VK_RIGHT` in a slide show; the saved deck's `GeoBoard` stream
  holds `A_X = -1.3` (`saved A_X = -1.3 after three Right presses: True`).
  The check scans for a double close to `-1.3`, because the nudge accumulates
  rounding. `selftest.exe` is unchanged (it creates the control without a
  window, so it cannot exercise keys).

## Fixed (view round)

### 20. The view was hard-coded into `make_view`

The world box was four literals in `make_view`; there was no way to zoom or
pan, and the EMF the slide shows was always the whole box.

- Fix: `View { x0, y0, x1, y1 }` is computed from `ViewState { cx, cy, zoom }`
  (`make_view(w, h, vs)`), `view_to_world` is its inverse for dragging,
  `zoom_about` keeps the world point under the cursor when the wheel turns,
  and a middle-button drag pans. `draw_board` and the EMF render both take
  the view state, so the picture on the slide follows. `Zoom`,
  `ViewCenterX`, `ViewCenterY` and `ResetView` expose the same values to
  automation and the view is saved in its own `GeoBoardView` stream.
- Checked: `selftest.exe` (47 checks, 0 failed) — defaults, set, a zoom
  outside [0.25, 8] refused, a non-finite centre refused, a save/load
  round-trip through a real `IStorage`, a points-only storage (older deck)
  loading with the default view, and the EMF changing between zoom 1 and
  2. In PowerPoint, a posted `WM_MOUSEWHEEL` in a slide show was saved into
  `ppt/activeX/activeX1.bin`: the `GeoBoardView` stream exists and holds
  `zoom = 1.2` and the shifted centre (`cy = -0.69999999999999996`).

## Not changed (deliberately)

- `IEnumOLEVERB` stays `E_NOTIMPL`; PowerPoint does not ask.
- `GetData` is only implemented for the two metafile formats PowerPoint asks
  for; `SetData`, `GetDataHere`, the `DAdvise` family and
  `EnumFormatEtc(DATADIR_SET)` stay `E_NOTIMPL`.
- The zoom limits [0.25, 8] are fixed constants; the property page shows and
  edits zoom, the points and the grid step, but there is still no field for
  the limits themselves.
- The arrow-key step (0.1 / 0.5) is a constant too; the selection is not
  shown in the EMF, only in the control window.
- `EnumConnectionPoints` still returns one connection point; adding a second
  source is a later change.
- `GEOCTL_TRACE` still uses `fopen` per call; it is a debug switch, not a
  shipping path.
- PowerPoint's `OLEFormat.Object` shell exposes only `IDispatch`'s methods and
  a fixed set of `Shape`-like properties, for any ActiveX control; the
  control's own scripting is reached through its CLSID (see
  `docs/automation.md`). Left as a PowerPoint behaviour, not worked around.

## How this was checked

- `build.cmd` (MSVC 2022 x64) builds with no warnings after the fixes.
- `register.cmd` then writes `MiscStatus` `131457` (verified with `reg query`).
- `scripts\insert-slide.ps1` equivalent automation inserts `GeoBoard1` and
  saves `board.pptx`.
- Slide-show drag and reopen were re-run after the fixes (see README
  "Verified").
- View round: a posted WM_MOUSEWHEEL in a slide show left `zoom = 1.2` in the
  saved deck's `GeoBoardView` stream; `selftest.exe` → `47 checks, 0 failed`.
- Scripting round: `tools\selftest.exe` → `30 checks, 0 failed`; the CLSID
  automation in a PowerShell host reads `A_X = -1.6`, sets `B_X = 2.5`,
  `Reset()` restores `B_X = 1.2`; `LoadRegTypeLib` resolves the control's
  library for all five locales tried.
