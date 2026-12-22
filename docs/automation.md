# Scripting the control

The control exposes one dual (vtable + `IDispatch`) interface, `IGeoBoard`,
and one event source, `IGeoBoardEvents`. Both are described in
`src/geo_ctl.idl`; the type library carries them under the LIBID
`{A3F5B2C2-7D4E-4A9B-9C2D-6E1F0B3A5C7D}`. `tools\selftest.cpp` reads that
registered library back and checks that `IGeoBoard` names these members in
this order with these DISPIDs, so the table below and the library cannot
drift apart (0.66.0).

## Properties

All coordinates are in the board's world units (the same units the view in
`make_view` uses, y pointing up). The four free points are read/write; the
values derived from them are read-only.

| Name | DISPID | Type | Access | Meaning |
|---|---|---|---|---|
| `A_X`, `A_Y` | 1, 2 | double | get/put | free point A |
| `B_X`, `B_Y` | 3, 4 | double | get/put | free point B |
| `C_X`, `C_Y` | 5, 6 | double | get/put | free point C |
| `D_X`, `D_Y` | 7, 8 | double | get/put | free point D |
| `E_X`, `E_Y` | 9, 10 | double | get | intersection E of line CD and the circle |
| `Radius` | 11 | double | get | radius of the circle, \|AB\|
| `Reset` | 100 | method | call | restore the starting construction |
| `ViewCenterX`, `ViewCenterY` | 12, 13 | double | get/put | world point at the centre of the view |
| `Zoom` | 14 | double | get/put | zoom, 1 = the default box; refused outside [0.25, 8] |
| `ResetView` | 101 | method | call | restore the default view |
| `Snap` | 15 | double | get/put | grid step, 0 = off; a value in [0.05, 5] is accepted, the grid is drawn and drags/nudges land on it |
| `CanUndo` | 16 | VARIANT_BOOL | get | true while there is a change to undo |
| `Undo` | 102 | method | call | undo the last change; `S_FALSE` (DISP_ID 102 through `IDispatch` returns `S_FALSE`) when the stack is empty |
| `CanRedo` | 18 | VARIANT_BOOL | get | true while there is an undone change `Redo` can restore |
| `Redo` | 105 | method | call | redo the change `Undo` took back; `S_FALSE` when there is nothing to redo; a new change clears what Redo could restore |
| `FitView` | 103 | method | call | centre and zoom the view so the circle and the four points (and E, while the line meets the circle) all fit, with a tenth to spare; one undo step, no-op when the view already frames it |
| `SetPoint` | 104 | method | call | move one free point (0 = A, 1 = B, 2 = C, 3 = D) to (x, y) in one call: one undo step and one `Change("point")`; a bad index, a non-finite or out-of-range coordinate is refused (`E_INVALIDARG`, `DISP_E_BADPARAMCOUNT` through `IDispatch`) with nothing moved, and a move to the point's own place is a no-op |
| `HasIntersection` | 17 | VARIANT_BOOL | get | true while line CD meets the circle at A through B, so `E_X`/`E_Y` are numbers rather than `NaN`; read-only |
| `SetView` | 106 | method | call | set the centre and the zoom in one call: one undo step and one `Change("view")`; a centre past 1e6 or a zoom outside [0.25, 8] is refused (`E_INVALIDARG`, `DISP_E_BADPARAMCOUNT` through `IDispatch`) with the view left as it was, and a view already shown is a no-op |
| `F_X`, `F_Y` | 19, 20 | double | get | second intersection F of line CD and the circle (the other end of the chord); `NaN` at a tangent or when the line misses the circle |
| `HasSecondIntersection` | 21 | VARIANT_BOOL | get | true when line CD meets the circle at two points, so `F_X`/`F_Y` are numbers; read-only |

The view properties describe which part of the world the control shows. With
`Zoom = 1` the box is `[-5.8, 5.8] x [-5.0, 3.6]`, centred on `(0, -0.7)`.
`ViewCenterX`/`ViewCenterY` are refused (`E_INVALIDARG`) outside ±1e6 for the
same reason a coordinate is: at 1e17 the pan step of a tenth of the view is
below the precision of a double, so `Ctrl`+arrows and the middle drag moved
nothing at all and the board was off screen. A view stream in a saved deck
whose centre is past 1e6 loads the default view instead. A pan (middle drag or
`Ctrl`+arrows) or a zoom about the cursor that would take the centre past the
bound stops at the bound instead (finding 75), so a view the user moves never
exceeds what a save can load back.
A slide-show user can also pan with a middle-button drag (which moves
`ViewCenterX`/`ViewCenterY`) or with `Ctrl`+arrows (a tenth of the visible
width or height per press, a fifth with Shift; one undo step), and zoom with
the wheel about the cursor (which changes `Zoom`), and `F` (or `FitView`)
frames the construction again; the view is stored in the
presentation (stream `GeoBoardView`) so a saved deck reopens with it, and a
deck saved by an older build opens with the default view.

`SetView(cx, cy, zoom)` sets the whole view in one call (DISPID 106): the
centre and the zoom are checked first and then written together, so one
`Undo` takes the whole view back and one `Change("view")` is raised, where
three property puts would leave three of each and could leave a half-set view
when the third value is refused. A view that is already the one asked for is a
no-op, like each single property put.

`Snap` is the grid step (in world units); 0 means no grid. A write is refused
(`E_INVALIDARG` through the interface, `DISP_E_BADPARAMCOUNT` through
`IDispatch`) for a non-finite value, a negative value, or a value outside
[0.05, 5], and the old value stays. It is stored after the view in the
`GeoBoardView` stream, so a deck saved by an older build opens with snapping
off.

Writing a coordinate moves that point and updates everything derived from it.
A write or `Reset` that changes something raises the event below and marks the
control dirty (the slide is told to save the new state just like after a drag).
A write of the value already stored, a `Reset` on the default construction and
a `ResetView` on the default view do nothing at all: no event, no undo step,
and the control stays clean.

A write is refused (`E_INVALIDARG` through the interface, `DISP_E_BADPARAMCOUNT`
through `IDispatch`) when the value is not finite or its magnitude is above
1e6 (the radius is a square root of a square, so a larger coordinate would
overflow it to infinity and turn E into NaN); the old value stays and `NaN`
never reaches the board. Reading `E_X`/`E_Y` when line CD misses the circle
gives `NaN`, the same way the drawing omits E in that case; `HasIntersection`
answers `VARIANT_TRUE`/`VARIANT_FALSE` for that case without comparing a
coordinate with itself, and a put through `IDispatch` answers
`DISP_E_MEMBERNOTFOUND` (the type library declares it `propget` only). The
second intersection `F_X`/`F_Y` (DISPID 19, 20) is the other end of the
chord: `NaN` when the line is a tangent (a chord shorter than 1e-9 world
units) or misses the circle, and `HasSecondIntersection` (DISPID 21) answers
when it is a number, the same way as `HasIntersection` for E (0.64.0).

The event has one sink at a time: a second `Advise` answers
`CONNECT_E_ADVISELIMIT`, and `Unadvise` must be called with the cookie returned
by `Advise`. If the control is destroyed while a sink is advised, the
connection point is detached (the sink is released and is not called again)
rather than deleted under the caller that still holds it.

## IDispatch details

Every member is positional. The only named argument `Invoke` knows is the
`DISPID_PROPERTYPUT` entry a property put carries
(`cNamedArgs == 1`, `rgdispidNamedArgs[0] == DISPID_PROPERTYPUT`); any other
named argument — a name on a property read, on a method call, or a differing
name on a put — is refused with `DISP_E_NONAMEDARGS` before anything is read,
written or run (finding 88). A bare put with `cNamedArgs == 0` is still
accepted, because a minimal host may not fill the put entry in.

## Undo

The control keeps a stack of the last 32 states it replaced (the four points,
the view and the grid step). One snapshot is saved per gesture: a drag or a
pan saves once, when it first moves something. `Undo` pops one state and
restores all three parts; the change raises `Change("undo")` and marks the
control dirty. `Undo` keeps the state it replaced on a second stack of 32, so
`Redo` (or `Ctrl+Y`, or `Ctrl+Shift+Z` in a slide show) walks forward again
through what was undone and raises `Change("redo")`. A new change discards
that redo history, and `Undo` undoes a `Redo` like any other change. A write
that stores the same value (`A_X = -1.6` when A is
already there) and a `Reset` on an unchanged construction save nothing. In a
slide show `Ctrl+Z` does the same through the keyboard path the other keys
use (`key_command`); with an empty stack the key is left to the host, so the
host's own undo still works until the board has something to undo (the same
for `Ctrl+Y` with nothing to redo). A drag
that ends on the point where it started — with a grid on, a drag inside one
cell — is no step at all. The stack lives in the control, not in the slide:
saving and reopening the deck restores the construction and the view, but a
fresh control starts with an empty stack, and `Load` (a host loading a stored
object into an existing instance) clears the history and the selection. A
storage without a points stream, or one whose points are not finite, loads the
default construction — never the points the control held before. `InitNew`
puts a used object back in the same initial state (default construction and
view, snapping off, empty history, no selection) and marks it dirty.

## Events

`IGeoBoardEvents` is a dispatch interface with a single event:

```
[id(1)] void Change([in] BSTR what);
```

`what` is one of:

- `"point"` — a coordinate was set from automation,
- `"reset"` — `Reset` was called,
- `"view"` — the view or the grid was changed by automation, the wheel, a pan
  or the `G` key,
- `"drag"` — a drag in a slide show moved a point and ended (a click that only
  selects a point moves nothing: no event, and no save request to the slide),
- `"undo"` — `Undo` or `Ctrl+Z` restored a snapshot,
- `"redo"` — `Redo`, `Ctrl+Y` or `Ctrl+Shift+Z` put back a state `Undo` had
  taken back.

The event source is reachable through `IConnectionPointContainer`; the
connection point's IID is `{A3F5B2C4-7D4E-4A9B-9C2D-6E1F0B3A5C7D}` and the
coclass declares it `[default, source]`, so containers that use the coclass
type information find it without asking. Both connection enumerators
(`EnumConnectionPoints`, `EnumConnections`) are implemented over the single
connection point, so a host can also find the point or its advised sink by
listing them.

## From a script host

`CreateObject`/`New-Object -ComObject` with the ProgID, or `CreateInstance`
with the CLSID:

```powershell
$t = [Type]::GetTypeFromCLSID([Guid]"{A3F5B2C1-7D4E-4A9B-9C2D-6E1F0B3A5C7D}")
$b = [Activator]::CreateInstance($t)
$b.A_X            # -1.6
$b.B_X = 2.5      # moves B, raises Change("point")
$b.E_X; $b.Radius # derived values follow
$b.Reset()        # raises Change("reset")
$b.Zoom = 2       # raises Change("view")
$b.Snap = 0.5     # a 0.5 grid: drawn, and drags/nudges snap to it
$b.ResetView()    # raises Change("view")
$b.CanUndo        # true
$b.Undo()         # back to Zoom = 2, raises Change("undo")
$b.SetPoint(1, 2.5, -1.5)  # B to (2.5, -1.5): one undo step, one event
```

In VBA the same interface is available from the type library (Tools >
References > GeoBoard Type Library) as `GeoBoard.IGeoBoard`, and the event as
`GeoBoard.IGeoBoardEvents` for a `WithEvents` variable.

## What PowerPoint will not hand you

`Slide.Shapes("GeoBoard1").OLEFormat.Object` in PowerPoint does **not** return
the control's own dispatch: it returns a shell object whose type information
has only `IDispatch`'s four methods plus `Visible`, `Left`, `Top`, `Height`,
`Width`, `ZOrderPosition`, `Name` and `AltHTML` — the same set for any ActiveX
control (checked with a type-information dump of the returned object, and with
the same result for a Microsoft Forms control). Setting a custom property
through that shell fails with error 438 ("object does not support this
property or method"), while the very same property works through the control's
CLSID as shown above. That wrapper is PowerPoint's, not the control's; the
control's `IDispatch` is verified by `tools/selftest.cpp`, which goes through
`GetIDsOfNames`/`Invoke` directly.

## The self test

`tools/selftest.cpp` checks the whole surface without PowerPoint: direct
vtable calls, `IDispatch` name lookup and invoke, the refused `NaN` write,
the view (defaults, set, out-of-range zoom refused, `ResetView`, a
save/load round-trip through a scratch `IStorage`, a points-only storage
from an older build), the connection point (advise, a refused second sink,
`Change("point")`, `Change("reset")` and `Change("view")` to an advised
sink, unadvise, both connection enumerators), `IPersistStorage` (`IsDirty`,
a `Save(NULL)` that clears it) and `IDataObject` (`QueryGetData`,
`EnumFormatEtc` with its `Reset`/`Clone`, `GetCanonicalFormatEtc`, and the
EMF changing with the zoom). The grid is checked too: `Snap` reads 0, takes
0.5, refuses 0.01, 6, NaN and -1, turns off again with 0, survives a
save/load round-trip, and a 24-byte view stream from an older build loads
with snapping off; the EMF differs with the grid on and off;
`TranslateAccelerator` takes `+` and `G` and leaves an arrow key with no
selection, an unknown key and key-up messages to the host. Undo is checked
too: an empty stack (`CanUndo` false, `Undo` returns `S_FALSE`), a write of
the value already stored saving nothing, `Undo` restoring a coordinate, the
grid and the view one at a time, `Reset` undone, the depth (32 states, the
oldest dropped), the three names through `IDispatch`, and `Ctrl+Z` through
`TranslateAccelerator`. The data object's contract details are checked as
well: a format with `lindex` other than -1 is refused by `QueryGetData` and
`GetData`, the `DAdvise` family answers `OLE_E_ADVISENOTSUPPORTED`, and
`SetExtent`/`GetExtent` refuse another aspect and a zero size, and
`GetUserType` answers `FULL` "GeoBoard Control", `SHORT`/`APPNAME`
"GeoBoard", an unknown form the full name (finding 81). A write of a
value the control already stores raises no `Change` event (the sink count stays
put) and leaves `IsDirty` at `S_FALSE`; `DoVerb(OLEIVERB_OPEN)` answers
`E_NOTIMPL`; `SetClientSite(NULL)` succeeds; a storage with no points stream
and one with a `NaN` point both load the default construction; `InitNew` puts
a used object back in its initial state; and view advice: `SetAdvise` refuses
another aspect, `GetAdvise` reports the aspect, the flags and the sink that
were set, a change calls `OnViewChange(DVASPECT_CONTENT)`, `ADVF_PRIMEFIRST`
fires at once and `ADVF_ONLYONCE` ends the advice after the first change.
`FreezeEvents(TRUE)` stops `Change` events until `FreezeEvents(FALSE)`;
`OnMnemonic` answers `S_FALSE`; `DoVerb(OLEIVERB_DISCARDUNDOSTATE)` drops the
undo history; `Draw` refuses a null `hdc` or `bounds` with `E_POINTER`,
another aspect with `DV_E_DVASPECT` and an `lindex` other than -1 with
`DV_E_LINDEX` (finding 79, drawing nothing into a white DIB), takes its
`lprcBounds` rectangle in HIMETRIC units and fits the picture into the
rectangle those units name at the DC's DPI (finding 96 — an 800 × 600 HIMETRIC
rectangle on a 400 × 300 DIB paints inside its ~30 × 22 pixels and leaves the
rest white, and drawing at the size `GetExtent` reports fills a 560 × 360 DIB
with nothing outside it); `Ctrl`+arrows pan the view through
`TranslateAccelerator` (a tenth of it, a fifth with Shift, one undo step).
A coordinate write is refused with `E_INVALIDARG` for `NaN` and for a
magnitude above 1e6 (which would overflow the radius); through `IDispatch`
the same refusal is `DISP_E_BADPARAMCOUNT`; a view centre past 1e6 is refused
the same way and a view stream past it loads the default view. `SetPoint`
(id 104) is checked both as a method and through `IDispatch` (its arguments
arrive reversed): both coordinates move in one call, one `Undo` takes the move
back, it leaves no second undo step, a bad index or a coordinate above 1e6 is
refused with nothing moved, a move to the point's own place saves nothing, and
too few arguments answer `DISP_E_BADPARAMCOUNT`. `SetView` (id 106) is checked
the same way: the centre and the zoom change in one call through `IDispatch`
and through the vtable, one `Undo` restores the view it replaced with no second
step, an unusable zoom or centre is refused with the view left alone, too few
arguments answer `DISP_E_BADPARAMCOUNT`, and setting the view already shown is
a no-op (0.59.0). An `Undo` during a drag is
checked too: it takes the drag back and ends the gesture, so the next mouse
move moves nothing (finding 62). The metafile picture format is requested and played back, too: it used to hang the caller (finding 69). IViewObject2::GetExtent is checked for the content size and for refusing an aspect it does not draw (finding 70). SetObjectRects is checked for clipping the window to the intersection with the clip rect and dropping the region again (finding 71), and for a clip rect that does not meet the position rect at all, which leaves the window with an empty region (finding 91). HasIntersection (id 17) is checked as TRUE on the default board, FALSE with E_X NaN when line CD misses the circle, TRUE again after the line is moved back, read through IDispatch as VT_BOOL with a put refused. Redo is checked too (0.42.0): an empty redo stack answers S_FALSE, Undo leaves the state it replaced available to Redo, two Redos walk back forward, Undo undoes a Redo, a new change discards the redo history, names 105/18 through IDispatch, and Ctrl+Y redoes while Ctrl+Shift+Z with nothing to redo goes to the host; Undo then Redo raise Change("undo") then Change("redo"). Every enumerator Next is checked for a zero-item fetch answering S_FALSE without advancing (finding 72). EnumFormatEtc is checked to answer E_INVALIDARG for a direction that is neither DATADIR_GET nor DATADIR_SET (finding 86). The DLL's own version resource is read with `GetFileVersionInfo` and checked: the fixed `FileVersion` and `ProductVersion` fields name the same release and match the two strings (finding 87). A call through `IDispatch` that carries a named argument other than the standard `DISPID_PROPERTYPUT` entry of a property put is checked to be refused with `DISP_E_NONAMEDARGS` and to change nothing (finding 88). A mouse
gesture started while another is running is checked too (finding 89): a
middle-button pan during a left drag ends the drag, and a left press during a
middle-button pan ends the pan. `IClassFactory::CreateInstance` is checked for the aggregation rules (finding 90): an outer unknown with an interface other than `IID_IUnknown` answers `E_NOINTERFACE`, an outer unknown with `IID_IUnknown` creates the control, and the property page class answers `CLASS_E_NOAGGREGATION`. A Zoom put during a drag is checked too: it ends the drag (finding 67). Re-advising the held view sink and ADVF_PRIMEFIRST with ADVF_ONLYONCE are checked too (finding 66). The property page is checked too: ISpecifyPropertyPages names a page class that creates an IPropertyPage through the registry, the page shows the control's values, Apply writes an edited field and refuses fields it cannot keep (finding 65), SetObjects refuses an object that is not a GeoBoard (finding 73), and IDispatch refuses calls with the wrong argument count (finding 74), refuses a riid other than IID_NULL with DISP_E_UNKNOWNINTERFACE (finding 84), and Apply writes only edited fields, so an OK without changes keeps a value shown rounded (finding 68), SetObjects takes several objects and Apply writes an edited field into all of them (finding 83), and the two read-only labels show the radius and E (or `none` when the line misses the circle) as the control has them (0.53.0). A fake `IPropertyPageSite` is checked too: the page tells the site nothing while it loads its fields, `PROPPAGESTATUS_DIRTY` when a field is edited, and `PROPPAGESTATUS_CLEAN` after a successful Apply (finding 92) and after SetObjects reloads the fields of a page that was dirty (finding 93); a Deactivate and Activate round trip keeps an unapplied edit, stays dirty and tells the site nothing new, and the Apply after the switch writes it and reports CLEAN (finding 94). `IOleObject::Close` is checked for its save option too (finding 95): `OLECLOSE_SAVEIFDIRTY` on a dirty object calls `IOleClientSite::SaveObject` once before the site goes, `OLECLOSE_NOSAVE` calls it not at all, a clean object is not asked, and a refused `SaveObject` on `OLECLOSE_PROMPTSAVE` returns the failure with the object still in place active and its client site held. A key pressed during a drag (zoom, nudge,
pan, grid) ends it too (finding 64). `DllCanUnloadNow` is checked too: a held
class factory keeps the DLL loaded until it is released (finding 63). It
prints one line per check (353 checks) and exits non-zero if any failed. It
flushes after each line, so a check that hangs leaves its own name as the
last output and the line before it as the place it stopped.

```
cl /nologo /EHsc /Fe:selftest.exe tools\selftest.cpp ole32.lib oleaut32.lib gdi32.lib user32.lib version.lib
selftest.exe
```
