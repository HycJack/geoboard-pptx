# Changelog

## Office.js add-in: panel blank in the IE engine

- `docs/addin/demo.html` rewritten for the engine PowerPoint 2016 actually
  uses (MSHTML, no WebView2 on this machine): ES5 only, no `Math.hypot`, plain
  mouse/touch events instead of `PointerEvent`, no flexbox, no CSS custom
  properties for layout, and `office.js` appended after the board draws so a
  blocked CDN cannot keep the panel blank. Uncaught errors print into the
  status line. `Math.hypot` -> local `hypot()`; screenshot refreshed.
- `docs/addin/selftest.html` drives the page with plain mouse events; 16 PASS,
  0 failed, three runs in a row after the rewrite.
- `docs/officejs-addin.md`: the IE-engine finding, the manifest validator
  result (`office-addin-manifest` 3.0.1: valid on the filled-in copy), and the
  blank-panel paragraph, the page verified in the real IE 11, and the
  sideload/`My Add-ins` note (this 2016 build lists only `GeoGebra for
  PowerPoint` and has no Upload button).
- `docs/index.html`: a small Pages landing page (the `/` root was a 404 because
  the folder had no index).

## Office.js content add-in demo — 2026-12-22

- `docs/addin/` — the same construction as a live web page placed on a slide:
  `demo.html` (canvas drawing, drag, Tab/arrows, Reset, Fit), `manifest.xml`
  (a `ContentApp` add-in for PowerPoint), `selftest.html` (headless checks),
  and `index.html` (setup). `Office.context.document.settings` keeps the
  construction in the presentation; a plain browser falls back to
  `localStorage`. Software, not the control: the DLL and its 353 checks are
  unchanged.
- `docs/addin/selftest.html` drives `demo.html` with real pointer and keyboard
  events; 16 PASS, 0 failed, three runs in a row in Chrome 157 headless
  (plain browser, `localStorage`). The manifest parses as XML; the official
  validator was not run.
- Not tested yet: mouse input during a slide show in PowerPoint, the
  `settings` round-trip in a real deck, and loading a CUI export. See
  `docs/officejs-addin.md`.
- README: a section pointing at the add-in demo.

## 0.71.0 — 2026-12-22

- `IViewObject::Draw` took its `lprcBounds` rectangle as device pixels, while
  the contract gives it in HIMETRIC units (0.01 mm) — the units `SetExtent` and
  `GetExtent` exchange (finding 96). A container asking for the control at its
  own reported extent (14816 × 9525 HIMETRIC, about 560 × 360 pixels at 96 dpi)
  got a 14816 × 9525 pixel picture of which the DC showed the top-left corner,
  and a small HIMETRIC rectangle got the whole picture in that corner. `Draw`
  now converts the rectangle with the DC's DPI before drawing, caps it at
  `kMaxPixels` a side with 64-bit math, and draws nothing for an empty
  rectangle.
- `tools\selftest.cpp` 351 → 353 checks: a 400 × 300 DIB drawn with 800 × 600
  HIMETRIC has pixels inside its ~30 × 22 pixel area and none outside, and
  drawing at the size `GetExtent` reports fills a 560 × 360 DIB with nothing
  outside it; the four Draw checks that already existed now ask in HIMETRIC.
  Against the old DLL the build reported `353 checks, 6 failed`.
- 353 checks, 0 failed. Smoke all twenty-one checks `True`.

## 0.70.0 — 2026-12-22

- `IOleObject::Close` ignored its `dwSaveOption` argument and closed the object
  for every value, so a container that asked for the changes to be saved on
  close (`OLECLOSE_SAVEIFDIRTY`) was never asked to save them
  (`IOleClientSite::SaveObject`) and the unapplied edit went away with the
  object (finding 95). `Close` now saves a dirty object through the client site
  before it leaves the running state, returns the failure without closing when
  the save is refused, and asks nothing for `OLECLOSE_NOSAVE` or a clean
  object.
- `tools\selftest.cpp` 347 → 351 checks: fresh instances marked dirty with
  `InitNew` and given a fake client site; `Close(OLECLOSE_SAVEIFDIRTY)` makes
  the site hear exactly one `SaveObject`, `Close(OLECLOSE_NOSAVE)` hears none,
  a clean object hears none, and a refused save on `OLECLOSE_PROMPTSAVE`
  returns `E_FAIL` with the object still in place active. With the save call
  disabled the build fails two checks (`351 checks, 2 failed`).
- 351 checks, 0 failed. Smoke all twenty-one checks `True`.

## 0.69.0 — 2026-12-22

- `GeoPropPage::Deactivate` destroyed the dialog and `Activate` reloaded every
  field from the objects, so an edit that had not been applied yet was lost
  when the user switched to another property tab and back, while the page went
  on reporting itself dirty and the page site was never told; an Apply after
  the switch wrote nothing (finding 94). The edited fields are now kept on
  `Deactivate` and put back over the load on `Activate` without a second
  `DIRTY` report, and `SetObjects` (a reload of other objects) discards them.
- `tools\selftest.cpp` 345 → 347 checks: edit `A_X`, `Deactivate`, `Activate`,
  the field and the dirty flag and the site's call count are unchanged; `Apply`
  then writes the kept edit and the site hears `PROPPAGESTATUS_CLEAN`. Without
  the keep, both checks fail (`347 checks, 2 failed`).
- 347 checks, 0 failed. Smoke all twenty-one checks `True`.

## 0.68.0 — 2026-12-22

- `GeoPropPage::SetObjects` cleared the page's dirty flag and reloaded the
  fields from the objects without telling the page site (finding 93): a frame
  that had heard `PROPPAGESTATUS_DIRTY` never heard that the edit was
  dropped. It now reports `PROPPAGESTATUS_CLEAN` when the page had been
  dirty; a page that was already clean tells the site nothing.
- `tools\selftest.cpp` 344 → 345 checks: after an edit (`DIRTY`),
  `SetObjects` reports `CLEAN` to the fake page site and loads the field
  back from the control. Without the call the build fails only this check
  (`345 checks, 1 failed`).
- 345 checks, 0 failed. Smoke all twenty-one checks `True`.

## 0.67.0 — 2026-12-22

- `GeoPropPage::Apply` told the page site `OnStatusChange(0)` after applying
  the fields (finding 92): a zero flag says nothing, so a frame following the
  page status never heard that the page was clean again. It now reports
  `PROPPAGESTATUS_CLEAN` (0x4); a refused `Apply` still reports nothing and the
  page stays dirty.
- `tools\selftest.cpp` 341 → 344 checks: a fake `IPropertyPageSite` counts the
  `OnStatusChange` calls and keeps their flags — nothing while the page loads
  its fields, `PROPPAGESTATUS_DIRTY` on an edit, `PROPPAGESTATUS_CLEAN` after
  a successful `Apply`. With the old `OnStatusChange(0)` the build fails the
  clean check (`344 checks, 1 failed`).
- 344 checks, 0 failed. Smoke all twenty-one checks `True`.

## 0.66.0 — 2026-12-22

- `tools\selftest.cpp` 335 → 341 checks: the registered type library is read
  back through `LoadRegTypeLib` and `IGeoBoard`'s 47 functions (7 inherited,
  40 of the control's own) are compared name by name and DISPID by DISPID with
  the documented list, so a member put in the wrong place in the IDL no longer
  goes unnoticed; every `put` must be one of the twelve writable properties;
  and every readable value is compared between the interface pointer and
  `IDispatch::Invoke` at the DISPID the library gives that name.
- 341 checks, 0 failed. Smoke all twenty-one checks `True`.

## 0.65.0 — 2026-12-22

- `IOleInPlaceObject::SetObjectRects` showed the whole control window when the
  clip rect did not meet the position rect at all (finding 91): the empty
  intersection took the "no clip" branch, so the window's region was dropped
  and the control was drawn where the container had clipped it away. It now
  gets an empty region and stays hidden until a later rect gives it one back.
- `SetObjectRects` logs the position and clip rectangles under
  `GEOCTL_TRACE`.
- `tools\selftest.cpp` 334 → 335 checks, 0 failed (the new check fails against
  the 0.64.0.0 DLL). Smoke all twenty-one checks `True`.

## 0.64.0 — 2026-12-22

- The second intersection F of line CD with the circle: a secant meets the
  circle twice and `E_X`/`E_Y` named only one end of the chord. New read-only
  properties `F_X` (DISPID 19), `F_Y` (20) and `HasSecondIntersection` (21,
  `VARIANT_BOOL`), declared after `SetView` so the vtable slots keep their
  order. `F_X`/`F_Y` read `NaN` at a tangent (within 1e-9 units) or when the
  line misses the circle; nothing is stored, so the streams, the undo history
  and the `Change` events are unchanged. The second point is drawn as a dot
  labelled `F` in a second colour, and the property page gains a read-only `F`
  row below `E` (template 152 → 168 DLU).
- `tools\selftest.cpp` 324 → 334 checks, 0 failed. Smoke all twenty-one checks
  `True`.

## 0.63.0 — 2026-12-22

- `IClassFactory::CreateInstance` ignored the COM aggregation rules
  (finding 90): the property page class accepted an outer unknown and handed
  back a plain page object; the control accepted an aggregated creation that
  asked for an interface other than `IID_IUnknown`; and a refusal left the
  caller's out pointer untouched. The factory now knows whether its class
  aggregates and answers `CLASS_E_NOAGGREGATION` / `E_NOINTERFACE` as the
  contract requires, clearing `*ppv` first.
- `tools\selftest.cpp` 321 → 324 checks, 0 failed (two fail against the
  0.62.0.0 DLL). Smoke all twenty-one checks `True`.

## 0.62.0 — 2026-12-22

- A mouse gesture started while another was running left the first one going
  (finding 89): a middle-button pan during a left drag took the capture, so
  the left button's release never reached the drag and the next mouse move
  dragged the point with no button held; a left press during a
  middle-button pan ended the pan although the middle button was still down.
  Each start now ends the other gesture first (the drag keeps the point where
  it was dragged to, the pan keeps the view where it was panned to), and the
  pan-ending code is one helper.
- `tools\selftest.cpp` 319 → 321 checks, 0 failed (both new checks fail
  against the 0.61.0.0 DLL). Smoke all twenty-one checks `True`.

## 0.61.0 — 2026-12-22

- `IDispatch::Invoke` ignored named arguments (finding 88): a property read
  with a named argument answered the value and a method called with one ran,
  though the interface has no named parameters. A call whose `cNamedArgs` is
  not the property-put form (`cNamedArgs == 1`, `DISPID_PROPERTYPUT`) is now
  refused with `DISP_E_NONAMEDARGS` before it does anything; a bare put is
  still accepted.
- `tools\selftest.cpp` 315 → 319 checks, 0 failed (three fail against the
  0.60.0.0 DLL). Smoke all twenty-one checks `True`.

## 0.60.0 — 2026-12-22

- The version resource's fixed `PRODUCTVERSION` field was left at 0.25.0.0
  while `FILEVERSION` and both strings moved on (finding 87): a tool reading
  the binary field saw a version forty releases old. All four now say
  0.60.0.0, and `tools\selftest.cpp` checks that the fixed fields and the
  strings agree.
- `tools\selftest.cpp` 313 → 315 checks, 0 failed (both fail against the
  0.59.0.0 DLL). The selftest now links `version.lib`. Smoke all twenty-one
  checks `True`.

## 0.59.0 — 2026-12-22

- `SetView(cx, cy, zoom)` (DISPID 106) sets the whole view in one call: one
  undo step and one `Change("view")`, where three property puts left three of
  each and could leave a half-set view when the last value was refused. A
  refused value changes nothing; a view already shown is a no-op.
- `tools\selftest.cpp` 304 → 313 checks, 0 failed (four fail against the 0.58.0
  DLL: `311 checks, 4 failed`). Smoke all twenty-one checks `True`.

## 0.58.0 — 2026-12-22

- `EnumFormatEtc` now answers `E_INVALIDARG` for a direction that is neither
  `DATADIR_GET` nor `DATADIR_SET` (finding 86); it used to answer `E_NOTIMPL`
  for every value except `DATADIR_GET`, telling a caller its invalid direction
  was understood. `DATADIR_SET` still answers `E_NOTIMPL`.
- `tools\selftest.cpp` 302 → 304 checks, 0 failed (both fail against the
  0.57.0 DLL: `304 checks, 2 failed`). Smoke all twenty-one checks `True`.

## 0.57.0 — 2026-12-22

- `GetCanonicalFormatEtc` now answers `DATA_S_SAMEFORMATETC` in both `ptd`
  cases (the copy it returns is always the same format) and refuses an
  `lindex` other than -1 with `DV_E_LINDEX` (finding 85). It used to answer
  `S_OK` when no device was given and copy a bad index through.
- `tools\selftest.cpp` 300 → 302 checks, 0 failed (both fail against the
  0.56.0 DLL: `302 checks, 2 failed`). Smoke all twenty-one checks `True`.

## 0.56.0 — 2026-12-22

- `GetIDsOfNames` and `Invoke` now refuse a `riid` other than `IID_NULL` with
  `DISP_E_UNKNOWNINTERFACE` (finding 84). The parameter was ignored, so an
  `Invoke` naming `IID_IDispatch` wrote the property and a `GetIDsOfNames`
  naming it resolved the name.
- `tools\selftest.cpp` 298 → 300 checks, 0 failed (both fail against the
  0.55.0 DLL: `300 checks, 2 failed`). Smoke all twenty-one checks `True`.

## 0.55.0 — 2026-12-22

- `IPropertyPage::Apply` now writes every object the frame handed to
  `SetObjects` (finding 83), not just the first. With two GeoBoards selected,
  the second control used to keep its old values silently.
- `tools\selftest.cpp` 296 → 298 checks, 0 failed (both fail against the
  0.54.0 DLL: `298 checks, 2 failed`). Smoke all twenty-one checks `True`.

## 0.54.0 — 2026-12-22

- `IDispatch::Invoke` now honours what `wFlags` says (finding 82):
  `DISPATCH_PROPERTYPUTREF` (a reference assignment, valid only for a
  property that takes an object reference) is refused with
  `DISP_E_MEMBERNOTFOUND` instead of writing a `VT_R8` property, an empty
  `wFlags` is refused with `E_INVALIDARG` instead of being answered as a get,
  and a property called with `DISPATCH_METHOD` alone answers
  `DISP_E_MEMBERNOTFOUND` (a method of that name does not exist) instead of
  `S_OK` with an empty result. `METHOD|PROPERTYGET` on a property still reads
  it, the form the documentation allows for a shared name.
- `tools\selftest.cpp` 292 → 296 checks, 0 failed (four fail against the
  0.53.0 DLL: `296 checks, 4 failed`, each had answered `S_OK`). Smoke all
  twenty-one checks `True`.

## 0.53.0 — 2026-12-22

- The property page shows two read-only derived values under the fields: the
  circle's `Radius` and the intersection `E` of line CD with it (`x, y` at
  the same six significant digits as the fields, or `none` when
  `HasIntersection` is false). They are `LTEXT` labels, so editing them is
  impossible, they never mark the page dirty, and `Apply` writes none of them.
- The page template grows from 140 to 152 DLU to hold the new row; the
  `GetPageInfo` layout check now covers fourteen children.
- `tools\selftest.cpp` 288 → 292 checks, 0 failed (four fail against the
  0.52.0 DLL: `292 checks, 4 failed`, the labels were empty). Smoke all
  twenty-one checks `True`.

## 0.52.0 — 2026-12-22

- `IOleObject::GetUserType` now honours `dwFormOfType` (finding 81):
  `USERCLASSTYPE_FULL` answers "GeoBoard Control", `SHORT` and `APPNAME`
  answer "GeoBoard", and an unknown form falls back to the full name the way
  the default handler's registry lookup does.
- The class's registry name (`CLSID\{…}` and `GeoBoard.Control` default
  values) is "GeoBoard Control", in step with the full user type, so a host
  that reads the registry shows the same name.
- `tools\selftest.cpp` 282 → 288 checks, 0 failed (two fail against the
  0.51.0 DLL: `288 checks, 2 failed`). Smoke all twenty-one checks `True`.

## 0.51.0 — 2026-12-22

- The property page is no longer clipped at the size it reports
  (finding 80). Its template lacked `DS_CONTROL` and so kept a caption frame
  (a 274×176 px client inside the 290×215 px page the host gives), and it was
  one DLU shorter than its content: `ViewCentreX`, `ViewCentreY` and `Snap`
  were outside the client. The page now has `DS_CONTROL`, the template is
  140 DLU tall (`kPropDluH`), and all twelve fields fit inside the page at
  `PROPPAGEINFO::size`.
- `tools\selftest.cpp` 280 → 282 checks, 0 failed (both fail against the
  0.50.0 DLL: `282 checks, 2 failed`): all twelve fields inside the page at the
  reported size, and the client area equal to the rectangle the host set.
  Smoke all twenty-one checks `True`.

## 0.50.0 — 2026-12-22

- `IViewObject::Draw` now refuses an `lindex` other than -1 with `DV_E_LINDEX`
  instead of answering `S_OK` and drawing the whole picture anyway
  (finding 79). It is the `Draw` counterpart of the `GetData`/`QueryGetData`
  lindex check. A refused index draws nothing.
- `tools\selftest.cpp` 276 → 280 checks, 0 failed (three fail against the
  0.49.0 DLL: `280 checks, 3 failed`), counting the pixels a refused index
  leaves on a DIB. Smoke all twenty-one checks `True`.

## 0.49.0 — 2026-12-22

- The grid is drawn at every zoom (finding 78). A step that would need more
  than 400 lines across the view used to skip the grid completely, so `Snap =
  0.05` at zoom `0.25` showed no grid at all although snapping was on. Lines
  are now drawn every k-th step, at most 400 per axis and never closer than six
  pixels apart, so the grid stays a grid.
- `tools\selftest.cpp` 272 → 276 checks, 0 failed (one fails against the
  0.48.0 DLL: `276 checks, 1 failed`), counting grid-colour pixels of a
  `IViewObject::Draw` frame. Smoke all twenty-one checks `True`.

## 0.48.0 — 2026-12-22

- `GetIDsOfNames` now checks its arguments against the `IDispatch` contract
  (finding 77): a count of zero and a null name in the array answer
  `E_INVALIDARG` (they were `E_POINTER` and `E_OUTOFMEMORY`), and the id array
  is left alone when the call is refused. A null array pointer is still
  `E_POINTER`; names remain case-insensitive.
- `tools\selftest.cpp` 268 → 272 checks, 0 failed (three fail against the
  0.47.0 DLL: `272 checks, 3 failed`). Smoke all twenty-one checks `True`.

## 0.47.0 — 2026-12-22

- A drag or an arrow-key nudge now stops a free point at the ±1e6 coordinate
  bound a property put and `Load` hold to (finding 76). Before, the point could
  be dragged past it, saved, and then refused on load, so the deck reopened
  with the default construction.
- `tools\selftest.cpp` 265 → 268 checks, 0 failed (three fail against the
  0.46.0 DLL: `268 checks, 3 failed`). Smoke all twenty-one checks `True`.

## 0.46.0 — 2026-12-22

- A pan (`Ctrl`+arrows or a middle-button drag) or a wheel zoom about the
  cursor now stops the view centre at the ±1e6 bound a property put and `Load`
  hold to (finding 75). Before, the control could set a centre past the bound,
  save it into the presentation, and then refuse it on load, so the deck
  reopened at the default view; a pan at the bound is now no change (no undo
  step, no event).
- `tools\selftest.cpp` 255 → 265 checks, 0 failed (four fail against the
  0.45.0 DLL: `265 checks, 4 failed`). Smoke all twenty-one checks `True`.

## 0.45.0 — 2026-12-22

- `IDispatch::Invoke` now checks the argument count before doing any work
  (finding 74): the no-argument methods (`Reset`, `ResetView`, `Undo`, `Redo`,
  `FitView`) refuse a non-zero argument count, a property put requires exactly
  one value, a property get none, and `SetPoint` exactly three. Before,
  VBScript's `b.Undo 5` silently undid the last change.
- `tools\selftest.cpp` 255 → 260 checks, 0 failed (all five fail against the
  0.44.0 DLL: `260 checks, 5 failed`). Smoke all twenty-one checks `True`.

## 0.44.0 — 2026-12-22

- `IPropertyPage::SetObjects` now queries every object for `IGeoBoard` and
  refuses with `E_NOINTERFACE` when one does not support it (finding 73); a
  NULL element is `E_POINTER`. A refused call leaves the page holding no
  object. Before, SetObjects answered `S_OK` for anything and every later
  Apply failed.
- `tools\selftest.cpp` 251 → 255 checks, 0 failed (three of the four fail
  against the 0.43.0 DLL: `255 checks, 3 failed`). Smoke all twenty-one
  checks `True`.

## 0.43.0 — 2026-12-22

- Every enumerator's `Next` now answers `S_FALSE` for a zero-item fetch
  (finding 72): `IEnumFORMATETC`, `IEnumSTATDATA` (from `EnumAdvise`),
  `IEnumConnections` and `IEnumConnectionPoints` returned `S_OK` because
  `0 == 0` looked like a full fetch. The requested count is still reported
  as `*fetched = 0`, and the position is not advanced. The two connection
  enumerators also answer `E_INVALIDARG` for more than one item without a
  place to report the count, like the other two.
- `tools\selftest.cpp` 244 → 251 checks, 0 failed (the four `Next(0)` checks
  fail against the unpatched DLL: `251 checks, 4 failed`).
  `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## 0.42.0 — 2026-12-22

- Redo: new read-only `CanRedo` (DISPID 18, `VARIANT_BOOL`) and method
  `Redo` (DISPID 105), and `Ctrl+Y` / `Ctrl+Shift+Z` in a slide show. `Undo`
  now keeps the state it replaced on a second stack (32 deep like the undo
  stack), so `Redo` walks forward again; a new change discards that history,
  a Redo raises `Change("redo")`, and Undo undoes a Redo. `DISCARDUNDOSTATE`,
  `InitNew` and `Load` clear both stacks. Declared after `HasIntersection` so
  the existing vtable slots keep their order.
- `tools\selftest.cpp` 233 → 244 checks, 0 failed. `scripts\smoke-test.ps1`
  re-run: all twenty-one checks `True`.

## 0.41.0 — 2026-12-22

- New read-only property `HasIntersection` (DISPID 17, `VARIANT_BOOL`): TRUE
  while the line through CD meets the circle at A through B, so `E_X`/`E_Y`
  are numbers and not `NaN`. A script can ask the control instead of
  comparing a coordinate with itself. It is `propget` only in the type
  library, carries no state (recomputed from the four free points), and is
  declared after `SetPoint` so existing vtable slots keep their order.
- `tools\selftest.cpp` 228 → 233 checks, 0 failed: the flag on the default
  board, FALSE with `E_X` NaN when the line misses, TRUE again after the
  line moves back, `GetIDsOfNames` 17 + `DISPATCH_PROPERTYGET` returning
  `VT_BOOL`, a put refused with `DISP_E_MEMBERNOTFOUND`, and a null out
  pointer refused with `E_POINTER`. `scripts\smoke-test.ps1` re-run: all
  twenty-one checks `True`.

## 0.40.0 — 2026-12-22

- `IOleInPlaceObject::SetObjectRects` now clips the control window to the
  intersection of the position and clip rectangles (finding 71): the clip
  rectangle was ignored, so the in-place window was the full position rect
  and could draw outside the visible part the container asked for. The
  window keeps the position rect; its region is the intersection, and a clip
  that covers it (or none) drops the region again.
- `tools\selftest.cpp` 226 → 228 checks, 0 failed (the clip check fails
  without the fix); `scripts\smoke-test.ps1` re-run: all twenty-one checks
  `True`.
- Housekeeping: the local `HGLOBAL` in `GetData` renamed from `h` to `hg`
  (it shadowed the block's `int h`; MSVC `/analyze` C6246), and the IDL
  comment on `Zoom` now says out-of-range values are refused rather than
  clamped, which is what the code does.

## 0.39.0 — 2026-12-22

- `IViewObject2::GetExtent` now refuses any aspect but `DVASPECT_CONTENT`
  with `DV_E_DVASPECT` (finding 70): it used to return the content size for
  an icon or thumbnail request, telling the container the control could draw
  an aspect that `Draw` and `GetData` refuse.
- `tools\selftest.cpp` 223 → 226 checks, 0 failed (the aspect check fails
  without the fix); `scripts\smoke-test.ps1` re-run: all twenty-one checks
  `True`.

## 0.38.0 — 2026-12-22

- `GetData(CF_METAFILEPICT)` no longer corrupts the heap (finding 69): the
  WMF bits were written at a `GMEM_MOVEABLE` handle instead of the pointer
  `GlobalLock` returns, so the block header was overwritten and the
  `GlobalFree` that followed hung inside the allocator. The first caller
  that asked for the metafile picture stalled the host.
- `tools\selftest.cpp` 222 → 223 checks, 0 failed: the metafile picture is
  requested, its `MM_ANISOTROPIC` extent and `hMF` checked, and played into
  a bitmap to confirm it draws the board; `check()` flushes stdout so a hung
  check shows where it stopped. `scripts\smoke-test.ps1` re-run: all
  twenty-one checks `True`.

## 0.37.0 — 2026-12-22

- The property page writes back only the fields the user edited (finding
  68): before, `Apply` wrote all twelve fields from text shown rounded to six
  significant digits, so pressing OK without editing rounded a coordinate,
  the zoom or the grid step. `tools\selftest.cpp` 220 → 222 checks, 0 failed
  (both new checks fail without the fix); `scripts\smoke-test.ps1` re-run:
  all twenty-one checks `True`.

## 0.36.0 — 2026-12-22

- `Zoom`, `ViewCenterX` and `ViewCenterY` written through the interface,
  `IDispatch` or the property page now end a drag in progress
  (`set_view_value` calls `cancel_gesture()` before it pushes its snapshot):
  the last `push_undo` site that missed it (finding 67).
- `tools\selftest.cpp` 218 → 220 checks, 0 failed (the drag check fails
  without the fix); `scripts\smoke-test.ps1` re-run: all twenty-one checks
  `True`.

## 0.35.0 — 2026-12-22

- `IViewObject::SetAdvise` takes its reference on the new sink before it
  releases the old one, so re-advising the sink the control already holds no
  longer frees it, and an `ADVF_PRIMEFIRST` call counts as the one change
  `ADVF_ONLYONCE` allows (finding 66).
- `tools\selftest.cpp` 207 → 218 checks, 0 failed (the ONLYONCE check fails
  with that handling removed; the old ordering hangs the run);
  `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## 0.34.0 — 2026-12-22

- The control has a property page of its own (finding 65): `ISpecifyPropertyPages`
  returns `CLSID_GeoPropPage` (`{A3F5B2C5-…}`), registered with the control and
  served by `DllGetClassObject` (a class factory now creates the control or the
  page from a creator function). The page edits the four points (X and Y),
  `Zoom`, `Centre X`, `Centre Y` and `Grid step`; it loads through `IGeoBoard`,
  validates every field before writing (`Apply` fails with nothing changed on
  a non-number, a zoom outside `[0.25, 8]`, an unkeepable coordinate or grid
  step), marks itself dirty through the page site and clears the flag after a
  successful apply.
- New resource `src\geo_ctl.rc` dialog `IDD_GEOPROP`, IDs shared through
  `src\geo_prop.h`.
- `tools\selftest.cpp` 197 → 207 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: all twenty-one checks `True`.

## 0.33.0 — 2026-12-22

- A key or the wheel turned during a drag now ends the drag: the arrow keys,
  `+`/`-` zoom, Ctrl+arrows pan and `G` call `cancel_gesture()` before they
  push their snapshot, so a drag no longer continues on a stale snapshot and
  one drag stays one undo step (finding 64).
- `tools\selftest.cpp` 195 → 197 checks, 0 failed (the first new check fails
  without the fix); `scripts\smoke-test.ps1` re-run: all twenty-one checks
  `True`.

## 0.32.0 — 2026-12-22

- `DllCanUnloadNow` now counts the class factory: a factory still held keeps
  the DLL loaded, and releasing it brings the count back (finding 63). Before,
  a cached factory with no live instance reported `S_OK`, so the DLL could be
  unloaded under the caller's next `CreateInstance`.
- `tools\selftest.cpp` 188 → 195 checks, 0 failed (the new checks fail without
  the fix); `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## 0.31.0 — 2026-12-22

- Undo, Reset, FitView, a coordinate put or a Load while a drag or pan is in
  progress now ends that gesture (`cancel_gesture()`): before, the drag kept
  writing after its undo snapshot had been popped, so the rest of the drag
  could not be undone and the mouse-up raised `Change("drag")` for a change
  already taken back (finding 62).
- `tools\selftest.cpp` 187 → 188 checks, 0 failed (the new check fails without
  the fix); `scripts\smoke-test.ps1` re-run: all twenty-one checks `True`.

## 0.30.0 — 2026-12-22

- New automation method `SetPoint(index, x, y)` (DISPID 104): moves one free
  point (0 = A, 1 = B, 2 = C, 3 = D) in both coordinates as one change — one
  undo step and one `Change("point")`, where two property puts leave two of
  each and can leave a half-moved point when the second value is refused. A
  bad index, a non-finite coordinate or one above 1e6 is refused
  (`E_INVALIDARG`, `DISP_E_BADPARAMCOUNT` through `IDispatch`) with nothing
  moved; a move to the point's own place saves nothing.
- `tools\selftest.cpp` 179 → 187 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: all twenty-one checks `True`.

## 0.29.0 — 2026-12-22

- A view sink that calls `IViewObject::SetAdvise` from inside `OnViewChange`
  no longer crashes or loses its advice: `notify_view_change` snapshots the
  sink and its `advf` flags before the call and runs the `ADVF_ONLYONCE`
  cleanup only if the sink is still the advised one (finding 61).
- `tools\selftest.cpp` 172 → 179 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: all twenty-one checks `True`.

## 0.28.0 — 2026-12-22

- Ctrl+F, Ctrl+R, Ctrl+0 and Alt+F are left to the host again: `key_command`
  now refuses a key with Ctrl or Alt held other than `Ctrl+Z` and
  `Ctrl`+arrows, so the container's own accelerators are no longer swallowed
  (finding 60).
- `tools\selftest.cpp` 169 → 172 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: all twenty-one checks `True`.

## 0.27.0 — 2026-12-22

- `IOleObject::Advise`/`Unadvise`/`EnumAdvise` are implemented instead of
  answering `E_NOTIMPL`: up to eight object-level advise sinks, each with its
  own token; `Save` with a storage calls `OnSave`, `Close` calls `OnClose`
  and ends the connections, and `EnumAdvise` lists them for the container
  (the Windows `IOleAdviseHolder` answers `E_NOTIMPL` to that call). Finding
  59.
- `tools\selftest.cpp` 157 → 169 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: all twenty-one checks `True`.

## 0.26.0 — 2026-12-22

- `FitView()` (DISPID 103, dual interface and `IDispatch`) and the `F` key:
  centre and zoom the view so the circle, the four free points and E fit with
  a tenth to spare. One undo step, a no-op when the view already frames the
  construction, a finite zoom for a degenerate construction.
- `DoVerb(OLEIVERB_UIACTIVATE)` / the primary verb on an object that is
  in-place active but UI-deactivated now becomes UI-active again (the
  `OnUIActivate` + `SetActiveObject` sequence is idempotent in
  `make_ui_active`; finding 58).
- An unknown positive verb runs the primary verb and answers
  `OLEOBJ_S_INVALIDVERB`; an unknown negative one answers `E_NOTIMPL` instead
  of `S_OK` (finding 57).
- `tools\selftest.cpp` 145 → 157 checks, 0 failed; `scripts\smoke-test.ps1`
  gains `F fits Zoom = 0.98891`, `F fits ViewCenterX = -1.51177` and
  `F fits ViewCenterY = -0.9`, all `True`.

## 0.25.0 — 2026-12-22

- `ViewCenterX`/`ViewCenterY` are bounded to ±1e6 like a coordinate: a centre
  at 1e17 made the pan step vanish in double precision, so `Ctrl`+arrows and a
  middle drag moved nothing, and a saved view stream with such a centre is now
  ignored (finding 56).
- `tools\selftest.cpp` 141 → 145 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: all eighteen checks `True`.

## 0.24.0 — 2026-12-22

- `SetClientSite` leaves the in-place state whenever the site is a *different*
  one (including NULL), not only for NULL: a control re-sited to another
  container no longer keeps its window, frame and in-place site pointing at the
  old one (finding 54).
- The UI-active flag now follows `OnUIActivate` instead of the frame pointer:
  a container whose `GetWindowContext` returns a null frame is told
  `OnUIDeactivate` like every other site (finding 55).
- `tools\selftest.cpp` drives the in-place activation contract through a fake
  `IOleClientSite`/`IOleInPlaceSite`: 129 → 141 checks, 0 failed;
  `scripts\smoke-test.ps1` re-run: all eighteen checks `True`.

## 0.23.0 — 2026-12-22

- `pixel_size` no longer overflows on a huge extent: it works in 64 bits and
  caps the picture at 8192 px a side, so a `LONG_MAX` extent draws a capped
  picture instead of a 16-pixel square (finding 53).
- `View::px`/`py` clamp the pixel coordinate to ±1e7: a point 1e6 units from
  the view at zoom 8 would otherwise overflow the cast to `int`.
- `tools\selftest.cpp` 126 → 129 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: all eighteen checks `True`.

## 0.22.0 — 2026-12-22

- A coordinate write is refused when |v| > 1e6: at 1e308 the radius came out
  `Infinity` and `E_X` read `NaN` (finding 51). `coord_usable` is used by the
  interface, by `IDispatch::Invoke` and by `Load` (a stream holding such a
  point loads the default construction).
- `put_A_X` … `put_D_Y` refuse a bad value with `E_INVALIDARG` like `put_Zoom`
  and `put_Snap`, instead of `DISP_E_BADPARAMCOUNT` from the vtable
  (finding 52); `IDispatch::Invoke` keeps `DISP_E_BADPARAMCOUNT`.
- `tools\selftest.cpp` 122 → 126 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: all eighteen checks `True`.

## 0.21.0 — 2026-12-22

- `Ctrl`+arrows pan the view by a tenth of its visible width or height (a fifth
  with `Shift`), one undo step, no selection needed: a keyboard-only show can
  look around a zoomed board. `Ctrl`+arrow pans even with a selected point.
- `release_focus` uses the same host-window fallback as `pass_key`
  (`host_window()`): in a slide show the control's window has no parent, so
  the focus was never handed back and the show's keys were lost (finding 50).
- `tools\selftest.cpp` 119 → 122 checks, 0 failed; `scripts\smoke-test.ps1`
  17 → 18 checks, all `True` (`Ctrl+Right pans ViewCenterX from -1 to 0.16`).

## 0.20.0 — 2026-12-21

- `IOleControl::FreezeEvents` is honoured: no `Change` event reaches the sink
  while the container has events frozen (nested), and `OnMnemonic` answers
  `S_FALSE` because the control has no mnemonics (finding 48).
- `DoVerb(OLEIVERB_DISCARDUNDOSTATE)` drops the undo history, which is what the
  verb is for (finding 47).
- `IViewObject::Draw` refuses a null `hdc` or `bounds` with `E_POINTER` (it
  used to answer `DV_E_DVASPECT` for a null bounds and ignore a null `hdc`);
  `RenderToDC` refuses a null target and a failed DC or bitmap (finding 49).
- `tools\selftest.cpp` 111 → 119 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: all seventeen checks `True`.

## 0.19.0 — 2026-12-21

- `IViewObject::SetAdvise` refuses an aspect other than `DVASPECT_CONTENT`
  (`DV_E_DVASPECT`), keeps the aspect and the `advf` flags, and honours
  `ADVF_PRIMEFIRST` (calls `OnViewChange` at once) and `ADVF_ONLYONCE` (drops
  the sink after the first change); `GetAdvise` reports what was set (finding
  46).
- `tools\selftest.cpp` 100 → 111 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: all seventeen checks `True`.

## 0.18.0 — 2026-12-21

- Activation follows OLE's order with the site: `OnUIActivate` before
  `IOleInPlaceFrame::SetActiveObject`, `OnUIDeactivate` from `UIDeactivate`
  (finding 44); a `CreateWindowExA` failure takes back `OnInPlaceActivate`
  with `OnInPlaceDeactivate` (finding 43); `InPlaceDeactivate` only changes the
  view for a pan that really moved it (finding 45).
- PowerPoint smoke test re-run against the new build: all seventeen checks
  `True`; `tools\selftest.exe` → 100 checks, 0 failed.

## 0.17.0 — 2026-12-21

- A click that only selects a point no longer raises `Change("drag")` or asks
  PowerPoint to save the deck: `end_drag` notifies only when the drag really
  moved the point (finding 42).
- `scripts\smoke-test.ps1` checks that the deck stays saved (`Saved`) after a
  plain click and after a middle click that never moves the view, alongside its
  fourteen saved-storage checks.

## 0.16.0 — 2026-12-21

- `InitNew` puts the object back in its initial state (default construction and
  view, snapping off, empty history, no selection, no gesture) through the
  same `start_fresh()` that `Load` uses (finding 41).
- `Save` checks `Write` and `Commit` on both streams and answers `E_FAIL` when
  they fail instead of reporting a save it did not do (finding 40).
- A middle click that does not move the view — or a pan cut short by a lost
  capture or a modal loop — no longer marks the slide dirty or raises
  `Change("view")` (finding 39).
- `tools\selftest.cpp` 99 → 100 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: every saved-storage check still `True`.

## 0.15.0 — 2026-12-21

- `Load` puts the default construction in before reading the points stream, so
  a storage without one (or with a non-finite point) loads the default
  construction instead of keeping the points the control had before (finding
  38).
- `tools\selftest.cpp` 97 → 99 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: every saved-storage check still `True`.

## 0.14.0 — 2026-12-21

- A write of the value already stored — a coordinate, the view, the grid, a
  `Reset` on the default construction, a `ResetView` on the default view — no
  longer marks the control dirty, tells the slide to save or raises `Change`;
  `nudge_sel` likewise does nothing (but still uses the key) when the snapped
  target is the point itself (finding 35).
- `SetClientSite(NULL)` leaves the in-place state first, so the control's
  window does not outlive the site (finding 36).
- `DoVerb(OLEIVERB_OPEN)` answers `E_NOTIMPL` instead of `S_OK` (finding 37).
- `tools\selftest.cpp` 93 → 97 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: every saved-storage check still `True`.
## 0.13.0 — 2026-12-21

- `IDataObject::DAdvise`/`DUnadvise`/`EnumDAdvise` answer
  `OLE_E_ADVISENOTSUPPORTED` (the OLE answer for a data object without data
  advice) instead of `E_NOTIMPL` (finding 34).
- `IDataObject::GetData` and `QueryGetData` refuse a `FORMATETC::lindex` other
  than -1 with `DV_E_FORMATETC`; the control serves one datum (finding 33).
- `IOleObject::SetExtent`/`GetExtent` refuse an aspect other than
  `DVASPECT_CONTENT` with `DV_E_DVASPECT`, and `SetExtent` refuses a zero or
  negative size with `E_INVALIDARG` and keeps the old extent (finding 32).
- `tools\selftest.cpp` 86 → 93 checks, 0 failed; `scripts\smoke-test.ps1`
  re-run: every saved-storage check still `True`.

## 0.12.0 — 2026-12-21

- Undo: the control keeps the last 32 states it replaced (the four points, the
  view and the grid step). `CanUndo` (DISPID 16, get) and `Undo()` (DISPID 102,
  `S_FALSE` on an empty stack) are on `IGeoBoard`, `Ctrl+Z` in a slide show
  does the same through `key_command`, and an undo raises `Change("undo")`.
  One snapshot is saved per gesture: a drag or a pan pushes only when it first
  moves something, and a write or `Reset` that changes nothing saves nothing.
  The stack lives in the control, not in the slide.
- Tab now asks the dialog manager for the key even with no selection
  (`WM_GETDLGCODE` returns `DLGC_WANTTAB`), so a keyboard-only user can pick a
  point; the arrows are still only the control's while a selection exists.
- PowerPoint does not put the keyboard back into a control after a slide
  change deactivated and reactivated it. `InPlaceDeactivate` records whether
  the control held the focus and `ActivateInPlace` takes it again; keys posted
  to the control after the round trip did nothing before (`zoom = 1.728 after
  three Plus presses: False`, now `True`). Finding 28 in
  [`docs/audit.md`](docs/audit.md).
- `pass_key` fell back to `GetParent(m_hwnd)`, which is `NULL` in a slide
  show, so a key the control does not use was dropped while the control held
  the focus. `ActivateInPlace` now remembers the window
  `IOleInPlaceSite::GetWindow` returned and `pass_key` uses it (finding 29).
- `tools\selftest.cpp` now has 86 checks (was 72): `CanUndo`, `Undo`, an empty
  stack, same-value writes, one state per change, grid/view/reset undone, the
  32-step depth, the `IDispatch` names 16 and 102, `Ctrl+Z` through
  `TranslateAccelerator`, and `Load` starting with an empty history.
- `scripts\smoke-test.ps1`: after the slide round trip it presses `+` three
  times, sends `Ctrl+Z` twice (attaching to the control window's thread and
  setting `VK_CONTROL` there), saves a deck at each step, and checks the saved
  `GeoBoardView` streams: zoom 1.728, 1.44, 1.2 — all `True`, and the earlier
  `ViewCenterX = -1` checks still `True`. It also drags A onto the same grid
  cell and checks that this no-op drag leaves A at `2.5, 0.5`, then sends
  Ctrl+Z and finds `A_X = -1.6` (the drag before it undone, not a snapshot of
  the state that was already there — finding 30).
- A drag or pan whose first move ends on the spot the point already occupies
  no longer costs an undo step (finding 30), and `Load` clears the undo
  history and the selection (finding 31).
- The DLL's version resource is 0.12.0.0.

## 0.11.0 — 2026-12-21

- `InPlaceDeactivate` now ends a drag still in progress through `end_drag(true)`
  and drops a middle-button pan (`m_pan = 0`, release capture, `changed_view`)
  before it destroys the window. A pan cut short by a slide change or leaving
  the show used to leave `m_pan` set, so mouse moves with no button held went
  on panning the view after the control was reactivated. Finding 27 in
  [`docs/audit.md`](docs/audit.md).
- `scripts\smoke-test.ps1` now adds a second slide, pans with the middle
  button without releasing it, switches to slide 2 and back, posts two bare
  mouse moves, and checks `ViewCenterX = -1` in both decks saved around the
  round trip (both report `True`).

## 0.10.0 — 2026-12-21

- Grid snapping: `Snap` (DISPID 15, get/put, double) is the grid step in world
  units, 0 = off. A write takes any finite value in [0.05, 5] and refuses
  anything else; the grid is drawn behind the construction, and a drag or an
  arrow-key nudge lands on a grid line. The arrow step becomes one grid step
  (two with Shift) while the grid is on. `G` in a slide show toggles a 0.5
  grid. `Snap` is stored as the fourth double of the `GeoBoardView` stream
  (a 24-byte stream from an older build loads with snapping off).
- Keyboard: the key handling moved into one `key_command`, called by both
  `WM_KEYDOWN` and `IOleInPlaceActiveObject::TranslateAccelerator`
  (`S_OK` for a key the control acts on, `S_FALSE` to leave it to the
  container). The control's keys now work whether or not the control holds
  the keyboard focus; `give_focus` is removed. Finding 26 in
  [`docs/audit.md`](docs/audit.md).
- `tools\selftest.cpp` now has 72 checks: `Snap` defaults, refusals,
  persistence and the EMF, a 24-byte view stream, and `TranslateAccelerator`.
- `scripts\smoke-test.ps1` presses `0`, clicks A, presses `G` and drags A to
  an off-grid place; the saved deck must hold the snapped (2.5, 0.5).

## 0.9.0 — 2026-12-21

- The DLL's version resource (`src/geo_ctl.rc`) now follows this changelog
  (`FileVersion`/`ProductVersion` 0.9.0.0) instead of saying 1.0.0.0; the
  type library version and the control's COM `Version` value stay 1.0.

## 0.8.0 — 2026-12-21

- Focus: in a slide show a click on a point takes the keyboard focus for the
  control, an empty click / `R` / `Esc` (with a selection) gives it back to
  the slide window, keys the control does not use are reposted to the parent,
  and `TranslateAccelerator` takes the focus back when a key reaches the
  control through the container's message loop. `WM_GETDLGCODE` asks for
  arrows and Tab only while a point is selected.

## 0.7.0 — 2026-12-21

- `IDataObject::EnumFormatEtc(DATADIR_GET)` now lists the two formats
  `GetData` serves (EMF, then metafile picture) through an `IEnumFORMATETC`
  with `Next`/`Skip`/`Reset`/`Clone`; `GetCanonicalFormatEtc` returns the
  canonical form with `S_OK` or `DATA_S_SAMEFORMATETC` instead of
  `E_NOTIMPL`.
- `tools\selftest.cpp` now has 56 checks, adding the data-object formats.

## 0.6.0 — 2026-12-21

- `docs/screenshot.png`: the control as it appears in a slide show, captured
  with `PrintWindow` by the new `scripts/screenshot.ps1`; shown at the top of
  the README.
- README: the tools table lists the smoke test and the screenshot script.

## 0.5.0 — 2026-12-21

- Keyboard view and reset: `+`/`-` zoom about the centre, `0` resets the
  view, `R` resets the construction, `Esc` clears the selection.
- `scripts\smoke-test.ps1` now saves the deck after the drag and nudge, after
  the zoom and after the reset (board-nudge/zoom/reset.pptx) and checks each
  saved ActiveX storage: `A_X = -1.3`, `Zoom = 1.44`, `A_X = -1.6`.

## 0.4.0 — 2026-12-21

- Keyboard: a click selects a point and rings it (window only, not in the
  EMF); the arrow keys move the selected point by 0.1 world units (0.5 with
  Shift), Tab and Shift-Tab walk the four points. The move raises
  `Change("point")` and is saved like a drag.
- `scripts\smoke-test.ps1` now also posts a click and three Right presses
  and checks that the saved deck holds `A_X = -1.3`.

## 0.3.0 — 2026-12-21

- View: `ViewCenterX`, `ViewCenterY`, `Zoom` (read/write) and `ResetView`
  on `IGeoBoard`; the wheel zooms about the cursor and a middle-button drag
  pans in a slide show.
- The view is persisted in its own `GeoBoardView` stream; a deck saved by an
  older build loads its points and gets the default view.
- `Change(what)` also reports `"view"` when the wheel, a pan or automation
  changes the view.
- `tools/selftest.cpp` now has 47 checks, including a save/load round-trip
  through a scratch `IStorage` and the EMF changing with the zoom.

## 0.2.0 — 2026-12-21

- `IGeoBoard` is a dual interface: `A_X`…`D_Y` read/write, `E_X`, `E_Y`,
  `Radius` read-only, `Reset()`. The type library carries the property names,
  so `GetIDsOfNames`/`Invoke` and vtable callers both work.
- New event source `IGeoBoardEvents::Change(what)` with `"point"`, `"reset"`
  and `"drag"`, reachable through `IConnectionPointContainer`.
- `IConnectionPoint::EnumConnections` and
  `IConnectionPointContainer::EnumConnectionPoints` list the one connection
  point and its sink instead of returning `E_NOTIMPL`.
- `IPersistStorage::Save(NULL, …)` succeeds and clears the dirty flag, as the
  contract expects when the container closes.
- `tools/selftest.cpp`: checks the interface, `IDispatch` and the event
  connection without PowerPoint.
- `register.cmd` now registers the type library under the locale keys a host
  asks for (`0`, `409`, the user's and the machine's locale), not only the
  neutral one; this avoids a stale machine-wide type library winning the
  lookup and `TYPE_E_ELEMENTNOTFOUND`.
- `GEOCTL_TRACE` builds write to `GEOCTL_LOG` when it is set.

## 0.1.0 — 2026-12-20

- First public version: `GeoBoard.Control` ActiveX control for PowerPoint,
  four free points, segment AB, line CD, circle through B centred at A,
  intersection E; in-place activation, drag in a slide show, EMF rendering,
  `IPersistStorage` persistence, per-user registration.
