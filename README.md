# GeoBoard: a geometry board inside PowerPoint

GeoBoard is a small ActiveX control for Windows that turns a PowerPoint slide
into an interactive construction. Four free points **A**, **B**, **C**, **D**,
the segment AB, the line through C and D, the circle centred at A through B,
and **E**, the first intersection of that line and the circle. In a slide show
you drag a free point with the mouse and everything built on it follows.

It is the PowerPoint counterpart of the geometry board prototype in
[`examples/geo.c`](https://github.com/yappologistic/CUI/blob/master/examples/geo.c)
of the CUI UI library: a single C++ file, hand-written COM, GDI drawing, no
dependencies beyond the Windows SDK.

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
B from (1.2, 1.4) to (3.0, 0.0), saves the deck, and reports the saved file.
Some machines' group policy blocks running local `.ps1` files even with
`-ExecutionPolicy Bypass`; in that case run the same commands from the
PowerShell console or through `-EncodedCommand`. Build with
`set GEOCTL_TRACE=1` before `build.cmd` to record the control's COM calls in
`%TEMP%\GeoBoard-ctl.log` (a normal build is silent).

## Only in a slide show

PowerPoint hands mouse input to an ActiveX control only while the slide show
is running. In Normal view a click selects or moves the whole shape and the
control's child window is not created. Start the show with **F5** and drag
there. This is PowerPoint's behaviour, not a limitation of the control.

## What works

- Insert the control into a slide (ProgID `GeoBoard.Control`).
- In a slide show (F5), drag A, B, C or D; the circle, the line and E follow.
- The four points are stored in the presentation (`IPersistStorage`), so a
  saved deck reopens with the dragged construction.
- Outside a slide show, PowerPoint shows the control as a still picture (an EMF
  it asks for through `IDataObject::GetData`); the picture is refreshed when a
  drag ends.

## What does not

- The construction is fixed: four points, the circle, the line and E. No zoom,
  panning or new objects yet.
- No events and no scriptable properties yet; `IDispatch` is implemented but
  exposes nothing (a type library is registered for later use).
- The picture on the slide is refreshed when a drag ends, not while it runs.

## How it is built

| File | What it is |
|---|---|
| `src/geo_ctl.cpp` | The control: COM interfaces, GDI drawing, drag handling, registration |
| `src/geo_ctl.idl` | Type library: the empty `IGeoBoard` dispinterface and the `GeoBoard` coclass |
| `src/geo_ctl.rc`, `src/geo_ctl.def` | Typelib and version resources; the COM exports |
| `build.cmd`, `register.cmd` | Build and register for the current user |
| `scripts/insert-slide.ps1` | Create a one-slide `.pptx` holding the control |
| `docs/architecture.md` | The COM contract Office actually uses, and the code layout |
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

## Debug tracing

A normal build is silent. Compile with `/DGEOCTL_TRACE` to have the control
append every COM call it sees to `%TEMP%\GeoBoard-ctl.log`; the log shows what
Office asks for, which is how the contract in `docs/architecture.md` was
found.

## Verified

Windows, 64-bit PowerPoint 16.0.4266.1001, MSVC 2022 build tools:

- `AddOLEObject(60, 60, 400, 300, "GeoBoard.Control")` inserts `GeoBoard1`.
- In a slide show, mouse input drags B; the exported slide shows the moved
  construction, and saving and reopening restores the dragged points.
- In Normal view, single and double clicks do not call `DoVerb`; in a slide
  show PowerPoint calls `DoVerb(-5)` and creates the control window.

## Licence

MIT, see [LICENSE](LICENSE).
