# GeoBoard: a geometry board inside PowerPoint

GeoBoard is a small ActiveX control for Windows that turns a PowerPoint slide
into an interactive construction. Four free points **A**, **B**, **C**, **D**,
the segment AB, the line through C and D, the circle centred at A through B,
and **E** and **F**, the two intersections of that line and the circle (a
tangent has one, E). In a slide show
you drag a free point with the mouse and everything built on it follows.

It is the PowerPoint counterpart of the geometry board prototype in
[`examples/geo.c`](https://github.com/yappologistic/CUI/blob/master/examples/geo.c)
of the CUI UI library: a single C++ file, hand-written COM, GDI drawing, no
dependencies beyond the Windows SDK.

![The control in a slide show: the circle at A through B, the line through C
and D, and their intersection E](docs/screenshot.png)

## Quick start

```bat
build.cmd        rem needs the x64 MSVC build tools (cl, midl, rc)
register.cmd     rem per-user registration, no administrator rights
powershell -ExecutionPolicy Bypass -File scripts\insert-slide.ps1
```

`insert-slide.ps1` creates `board.pptx` next to the script with the control on
its first slide. Open it, press **F5**, and drag A, B, C or D.

`powershell -ExecutionPolicy Bypass -File scripts\smoke-test.ps1` does the
same automatically, runs the show, posts mouse messages to the control to drag
B from (1.2, 1.4) to (3.0, 0.0), clicks A and nudges it with the arrow keys,
zooms with `+`, resets with `R`, turns the grid on with `G` and drags A to an
off-grid place, saves the deck after each step and checks the saved storages
for the values that should have been persisted (the grid drag must come out
snapped: 2.5 / 0.5). Some machines'
group policy blocks running local `.ps1` files even with
`-ExecutionPolicy Bypass`; in that case run the same commands from the
PowerShell console or through `-EncodedCommand`. Build with
`set GEOCTL_TRACE=1` before `build.cmd` to record the control's COM calls in
`%TEMP%\GeoBoard-ctl.log` (a normal build is silent).

`scripts\screenshot.ps1` runs the control in a slide show and captures its
window to `docs\screenshot.png` with `PrintWindow` (the picture at the top of
this file).

## Only in a slide show

PowerPoint hands mouse input to an ActiveX control only while the slide show
is running. In Normal view a click selects or moves the whole shape and the
control's child window is not created. Start the show with **F5** and drag
there. This is PowerPoint's behaviour, not a limitation of the control.

## What works

- Insert the control into a slide (ProgID `GeoBoard.Control`).
- In a slide show (F5), drag A, B, C or D; the circle, the line and E follow.
- Click a point and the arrow keys move it (0.1 world units, 0.5 with Shift;
  Tab picks the next point, and works with nothing selected so a keyboard-only
  user can get a selection at all); the selected point is ringed. `+`/`-`
  zoom, `0` resets the view, `F` frames the construction (the circle and the
  four points at the centre of the view), `R` resets the construction, `G`
  toggles a 0.5
  grid, `Ctrl`+arrows pan the view by a tenth of it (a fifth with Shift), `Esc`
  drops the selection, `Ctrl+Z` undoes. The control's keys reach
  it through the container's `TranslateAccelerator`, so they work whether or
  not the control holds the keyboard focus; a key the control does not use is
  left to the container, so the show's own keys (next slide, Esc to end) still
  work. A middle-button pan and a drag end when the control's window goes away
  (slide change, leaving the show), so a gesture cut short does not keep moving
  things afterwards; a middle click that never moved the view changes nothing
  (no undo step, no save request, no `Change` event). On the way back the
  control takes the keyboard again: the
  window PowerPoint creates for the reactivated control does not get the focus
  on its own, so keys after a slide round trip used to do nothing.
- The four points are stored in the presentation (`IPersistStorage`), so a
  saved deck reopens with the dragged construction.
- Outside a slide show, PowerPoint shows the control as a still picture (an EMF
  it asks for through `IDataObject::GetData`); the picture is refreshed when a
  drag ends.
- The construction is scriptable: `IGeoBoard` exposes the four points
  read/write, `E_X`, `E_Y`, `Radius` read-only and `Reset()`, plus the view
  (`ViewCenterX`, `ViewCenterY`, `Zoom`, `ResetView()`), and the control
  raises a `Change(what)` event. `SetView(cx, cy, zoom)` sets the centre and
  the zoom in one call, with one undo step and one `Change("view")` (the
  single view properties give one step and one event each). `SetPoint(index, x, y)` moves one free point
  in both coordinates in one call, with one undo step and one event.
  `HasIntersection` is a read-only flag that says whether line CD meets the
  circle, because `E_X`/`E_Y` read `NaN` when it does not; `F_X`/`F_Y` and
  `HasSecondIntersection` give the other end of the chord (0.64.0). See
  [`docs/automation.md`](docs/automation.md) for the property table, the event
  and how to reach them.
- In a slide show the wheel zooms about the cursor and a middle-button drag
  pans; the view is stored in the presentation, so a saved deck reopens with
  it.
- Grid snapping: press `G` in the show (or set `Snap` from a script) to turn a
  0.5-unit grid on; a grid is drawn, and every point the user drags or nudges
  lands on a grid line. `G` again turns it off. `Snap` takes any step from
  0.05 to 5, and is stored in the presentation too. The grid is drawn at every
  zoom: a step too fine to see at the current zoom is thinned (every k-th
  line, at most 400 per axis and never closer than six pixels), so a fine
  step neither makes the grid vanish nor turns it into a wash.
- Undo: `Ctrl+Z` in the show, or `Undo()` / `CanUndo` from a script, takes
  back the last change to the construction, the view or the grid (32 steps);
  `Ctrl+Y` / `Ctrl+Shift+Z` or `Redo()` / `CanRedo` walks forward again, and
  a new change discards that redo history.
  One snapshot is kept per gesture, so one drag or one pan is one undo step,
  and a drag that ends where it started is no step at all. The undo stack
  lives in the control, not in the slide: saving and reopening the deck
  restores the construction and the view, but a fresh control starts with
  nothing to undo, and loading a stored object clears the history.
- The control's property page (the container's Properties command) edits the
  four points, the view and the grid step, and shows the circle's radius and
  the intersections E and F (`x, y`, or `none` when line CD misses the circle,
  and `none` for F at a tangent) as read-only labels.

## Office.js content add-in

The interactive route that does not depend on Microsoft's deprecated ActiveX
is a content add-in: the same construction as a live web page placed on a
slide. `docs/addin/` holds a working demo — `demo.html` (canvas drawing, drag,
Tab/arrows, Reset, Fit), `manifest.xml` (the add-in), `selftest.html`
(headless checks, 16 PASS in a browser). `Office.context.document.settings`
keeps the construction inside the presentation. See
[`docs/officejs-addin.md`](docs/officejs-addin.md) for what is checked and the
one thing left to measure in PowerPoint (mouse input during a slide show).

## What does not

- The construction is fixed: four points, the circle, the line and its two
  intersections E and F. No further objects can be added.
- The picture on the slide is refreshed when a drag or view change ends, not
  while it runs.
- `Slide.Shapes("GeoBoard1").OLEFormat.Object` in PowerPoint returns a shell
  object without the control's own properties (PowerPoint's wrapper, not the
  control's scripting: the same call through the CLSID works). Details in
  [`docs/automation.md`](docs/automation.md).

## How it is built

| File | What it is |
|---|---|
| `src/geo_ctl.cpp` | The control: COM interfaces, the automation surface and events, GDI drawing, drag handling, registration |
| `src/geo_ctl.idl` | Type library: the dual `IGeoBoard` interface, the `IGeoBoardEvents` source and the `GeoBoard` coclass |
| `src/geo_ctl.rc`, `src/geo_ctl.def` | Typelib and version resources; the COM exports |
| `build.cmd`, `register.cmd` | Build and register for the current user |
| `scripts/insert-slide.ps1` | Create a one-slide `.pptx` holding the control |
| `scripts/smoke-test.ps1` | End-to-end check in a slide show: drag, arrows, zoom, reset, and the saved storage |
| `scripts/screenshot.ps1` | Capture the control in a slide show to `docs/screenshot.png` |
| `tools/selftest.cpp` | Checks the scripting surface and the event source without PowerPoint |
| `docs/architecture.md` | The COM contract Office actually uses, and the code layout |
| `docs/automation.md` | Properties, the `Change` event, and what PowerPoint's wrapper hides |
| `docs/audit.md` | Findings from the code audit, with what was fixed |

Build outputs (`GeoBoard.dll`, `GeoBoard.tlb`, `*.obj`, `*.res`) are not
tracked.

## Register

`register.cmd` runs `regsvr32 /s GeoBoard.dll`. `DllRegisterServer` writes
under `HKCU\Software\Classes`, which Office reads, so no administrator rights
are needed. It registers the CLSID
`{A3F5B2C1-7D4E-4A9B-9C2D-6E1F0B3A5C7D}`, the ProgID `GeoBoard.Control` and
the type library `{A3F5B2C2-7D4E-4A9B-9C2D-6E1F0B3A5C7D}` 1.0. Unregister with
`regsvr32 /u GeoBoard.dll`.

The DLL's file/product version follows [`CHANGELOG.md`](CHANGELOG.md) (0.71.0.0
at the time of writing); the type library version and the control's `Version`
registry value stay `1.0`, which is the OLE/typelib version, not the product
release. See finding 25 in [`docs/audit.md`](docs/audit.md).

The type library is registered for the locale-neutral key (`0`) **and** for
the locales a host actually asks for (`409`, the user's and the machine's own
locale). That matters on a machine that has an older GeoBoard type library
under `HKLM`: a host that resolves the library by locale would otherwise get
the stale one back and fail with `TYPE_E_ELEMENTNOTFOUND` because its coclass
no longer matches the registered CLSID. See finding 14 in
[`docs/audit.md`](docs/audit.md).

## Debug tracing

A normal build is silent. Compile with `/DGEOCTL_TRACE` (or
`set GEOCTL_TRACE=1` before `build.cmd`) to have the control append every COM
call it sees to `%TEMP%\GeoBoard-ctl.log`; the log shows what Office asks for,
which is how the contract in `docs/architecture.md` was found. Set `GEOCTL_LOG`
to a full file path to write the log elsewhere (a sandboxed process can be
allowed to write to its working directory but not to `%TEMP%`).

## Verified

Windows, 64-bit PowerPoint 16.0.4266.1001, MSVC 2022 build tools:

- `AddOLEObject(60, 60, 400, 300, "GeoBoard.Control")` inserts `GeoBoard1`.
- In a slide show, mouse input drags B; the saved deck keeps the moved
  construction (`scripts\smoke-test.ps1` reports the drag and the saved file).
- A posted `WM_MOUSEWHEEL` in a slide show zooms to 1.2 about the cursor, and
  the saved deck's `GeoBoardView` stream holds the new zoom and centre
  (checked by reading `ppt/activeX/activeX1.bin` from the saved `.pptx`).
- A posted click on A followed by three posted `WM_KEYDOWN`/`VK_RIGHT` in a
  slide show moves A to `-1.3`, and the saved deck's `GeoBoard` stream holds
  that value (`scripts\smoke-test.ps1` prints it). The same script then
  posts `+` twice and `R` and finds `Zoom = 1.44` and `A_X = -1.6` in the
  decks saved after each step. It then presses `0`, clicks A, presses `G` and
  drags A to (2.33, 0.42): the saved `GeoBoard` stream holds (2.5, 0.5) — the
  nearest grid point — which is also what the smoke-test's own scan for
  `2.5` and `0.5` in the saved file reports.
- Leaving the slide in the middle of a middle-button pan: the smoke test pans
  one world unit (57 px), never releases the button, switches to slide 2 and
  back, posts two bare mouse moves, and finds `ViewCenterX = -1` in the decks
  saved before and after the round trip — the pan that happened, and nothing
  from the moves with no button held.
- The grid's `G` key is consumed through the container's `TranslateAccelerator`
  path even after `R` has handed the keyboard focus back to the slide window;
  posted `WM_KEYDOWN` messages alone did not reach the control then (the
  trace log showed no `WM_KEYDOWN` for `G` until the control had the focus
  again).
- Focus in a slide show (read with `GetGUIThreadInfo`): the parent slide
  window has the focus before any click; a click on A gives it to the control,
  `R` and an empty click give it back, and a click on A again takes it again.
- In Normal view, single and double clicks do not call `DoVerb`; in a slide
  show PowerPoint calls `DoVerb(-5)` and creates the control window.
- Undo in a slide show: after the slide round trip the smoke test presses `+`
  three times (saving the deck) and sends `Ctrl+Z` twice, saving a deck after
  each. The `GeoBoardView` stream of the three decks holds zoom 1.728, then
  1.44, then 1.2. The key events are posted to the control window with
  `VK_CONTROL` set in that window's thread keyboard state (this session has no
  foreground window for `keybd_event`). The `Ctrl+Z` through the container's
  `TranslateAccelerator` path is covered by `tools\selftest.exe`.
- A drag that snaps back onto the same spot costs no undo step: with the 0.5
  grid on, the smoke test drags A from (2.5, 0.5) to (2.6, 0.52), saves a deck
  (the construction is still 2.5, 0.5), sends `Ctrl+Z` and saves another. The
  second deck's `GeoBoard` stream holds `A = (-1.6, -0.9)`: the drag before it
  undone, not a copy of the state that was already there (finding 30).
- The focus on a reactivated control: PowerPoint does not put the keyboard
  back into a control that a slide change deactivated and reactivated, so keys
  posted to its new window did nothing (`zoom = 1.728 …: False` before the
  fix). The control now remembers that it held the focus and takes it back
  when it is activated again (`zoom = 1.728 …: True`).
- A click that only selects a point, and a middle click with no movement,
  leave the deck saved: the smoke test reads `Presentation.Saved` after each
  (`the deck is saved before the no-op clicks: True`, `still saved after a
  click that only selects a point: True`, `still saved after a middle click
  without a move: True`), where before the click made PowerPoint save a deck
  that had not changed (finding 42).
- `tools\selftest.exe`: 353 checks, 0 failed — the DLL's own version resource
  (fixed `FileVersion`/`ProductVersion` fields and the two strings all name the
  same release, finding 87), direct interface, `IDispatch`
  name lookup/invoke, a refused `NaN` write, the grid (`Snap`, refused values,
  persistence, the EMF), undo (`CanUndo`, `Undo`, an empty stack, one state
  per change, the 32-step depth, `Ctrl+Z` through `TranslateAccelerator`),
  redo (`CanRedo`, `Redo`, the redo history discarded by a new change,
  `Ctrl+Y`), and every enumerator's `Next` for a zero-item fetch answering
  `S_FALSE` (finding 72), the
  `Change` event for a put, for `Reset` and for `Undo` through the connection
  point, and the data object's contract details (`lindex`, the `DAdvise`
  family, `SetExtent`/`GetExtent` aspects and sizes), plus a write of the value
  already stored leaving the control clean and raising no event, and
  `DoVerb(OLEIVERB_OPEN)` / `SetClientSite(NULL)`; `Load` starting from the
  default construction and `InitNew` putting a used object back in its initial
  state; and view advice (`SetAdvise` aspect and flags, `GetAdvise`, an aspect
  it does not draw refused, `OnViewChange` on a change, `ADVF_PRIMEFIRST`,
  `ADVF_ONLYONCE`); plus `FreezeEvents` suppressing events, `OnMnemonic`
  answering `S_FALSE`, `OLEIVERB_DISCARDUNDOSTATE` clearing the history and
  `Draw` refusing a null `hdc`/`bounds` and an `lindex` other than -1 (`DV_E_LINDEX`, finding 79), `GetUserType` answering its three forms differently (finding 81), `IViewObject2::GetExtent` giving the content size only for `DVASPECT_CONTENT` and refusing other aspects (finding 70), and `Draw` fitting the picture into the HIMETRIC rectangle `lprcBounds` names (finding 96); and the in-place activation contract
  through a fake client/in-place site (`FakeSite`, no frame): activation
  creates a `GeoBoardControlWindow` under the site's window, `SetObjectRects`
  moves and resizes it and clips the window to the intersection with the
  clip rect (and drops the region when the clip covers it, finding 71), a
  *different* `SetClientSite` leaves the in-place state
  first, `OLEIVERB_HIDE`, `InPlaceDeactivate` and `Close` deactivate, and the
  site's `OnUIActivate`/`OnUIDeactivate` are balanced; and the view-centre
  bound (`ViewCenterX` 1e7 refused, a pan from 999990 still moves the view, a
  pan, middle drag or wheel zoom that would pass 1e6 stops at the bound and
  the view there saves and loads back, finding 75, and a drag or arrow-key
  nudge that would pass 1e6 stops at the coordinate bound and saves/loads
  there too, finding 76, a
  view stream past the bound loads the default view); and `FitView` (the view
  it centres on and the zoom it picks, all five points inside the box, a
  second call a no-op, one undo step, a degenerate construction kept finite)
  plus the verb rules (`DoVerb(UIACTIVATE)` on an in-place active object makes
  it UI-active again, an unknown positive verb runs the primary and answers
  `OLEOBJ_S_INVALIDVERB`, a negative one answers `E_NOTIMPL`); and the
  object-level advise connections (`IOleObject::Advise` token, `EnumAdvise`
  listing, `OnSave` on a storage save, `OnClose` on `Close`, connections ended
  at close); plus the modifier rule (Ctrl+0, Ctrl+R, Ctrl+F and Alt+G left to
  the host, Ctrl+Z still undoing) and the re-entrant view advice (a sink that
  clears or replaces its advice inside `OnViewChange`); and `SetPoint` (id 104,
  both coordinates in one call, one undo step, bad index and out-of-range
  coordinate refused, a move to the same place a no-op, the `IDispatch`
  argument order); plus an `Undo` during a drag ending the gesture (a mouse
  move after it moves nothing); the property page (ISpecifyPropertyPages) naming a page whose CLSID creates an IPropertyPage and whose Apply writes, or refuses, the fields (finding 65), and Apply writing only the fields that were edited, so an OK with nothing changed keeps a value shown rounded (finding 68), the two read-only labels showing the radius and E (or `none`) as the control has them (0.53.0), and Apply writing into both objects when SetObjects was given two (finding 83), and the page telling a fake `IPropertyPageSite` that it is dirty on an edit and clean (`PROPPAGESTATUS_CLEAN`) after Apply (finding 92) and after SetObjects reloads a dirty page (finding 93), and an unapplied edit surviving a Deactivate/Activate tab switch and then being written by Apply (finding 94); and `IOleObject::Close` honouring its save option (finding 95): `OLECLOSE_SAVEIFDIRTY` asks the client site to save a dirty object once before the site goes, `OLECLOSE_NOSAVE` never asks, a clean object is not asked, and a refused `SaveObject` on `OLECLOSE_PROMPTSAVE` returns the failure with the object still in place active; a key pressed during a drag ending the drag
  and costing one undo step of its own (finding 64); plus `DllCanUnloadNow`
  counting a held class factory (finding 63).
- Scripting from a PowerShell host by CLSID: `A_X` reads `-1.6`, setting
  `B_X = 2.5` changes `E_X` and `Radius`, `Reset()` restores `B_X = 1.2`.
- `LoadRegTypeLib` for the LIBID resolves the control's own type library for
  every locale tried (user default, 0, 409, 804, system default): 47 functions
  on `IGeoBoard` (7 inherited from `IUnknown`/`IDispatch`, 40 of the control's
  own), where the stale machine-wide library answered 0. The registered
  library is also read back and compared member by member with the documented
  list (0.66.0).

## Licence

MIT, see [LICENSE](LICENSE).
