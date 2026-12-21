# Code audit

Reviewed `src/geo_ctl.cpp` end to end against the COM contracts Office uses
(see `architecture.md`). Each finding lists what was wrong, how it was fixed,
and how it was checked.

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

## Not changed (deliberately)

- `IDispatch` still exposes nothing; that is the next feature, not a bug.
- `IEnumOLEVERB`/`EnumFormatEtc` stay `E_NOTIMPL`; PowerPoint does not ask.
- `GetData` is only implemented for the two metafile formats PowerPoint asks
  for; `SetData` stays `E_NOTIMPL`.
- `GEOCTL_TRACE` still uses `fopen` per call; it is a debug switch, not a
  shipping path.

## How this was checked

- `build.cmd` (MSVC 2022 x64) builds with no warnings after the fixes.
- `register.cmd` then writes `MiscStatus` `131457` (verified with `reg query`).
- `scripts\insert-slide.ps1` equivalent automation inserts `GeoBoard1` and
  saves `board.pptx`.
- Slide-show drag and reopen were re-run after the fixes (see README
  "Verified").
