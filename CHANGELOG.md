# Changelog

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
