# Office.js content add-in demo

A geometry board that lives **on a slide** and is a live web page: the
interactive direction of the project, the successor to the ActiveX control in
the root of this repository.

![The demo page in a browser](addin/screenshot.png)

## What is in this folder

| File | What it is |
|---|---|
| `demo.html` | The add-in page. Draws the same construction as the ActiveX control (free points A-D, segment AB, line CD, circle at A through B, E and F) on a canvas, drags points, Tab/arrows nudge, Reset and Fit. |
| `manifest.xml` | The Office Add-in manifest (`ContentApp`): the page URL, the icon, the host (PowerPoint). |
| `selftest.html` | Headless checks for `demo.html` in a browser, results written into the page. |
| `index.html` | Setup page describing the same steps. |
| `icon-32.png`, `icon-64.png`, `screenshot.png` | Icon and a picture of the page. |

A content add-in is a plain HTTPS page placed on a slide. PowerPoint does not
need Web Viewer: the manifest points **at our page directly**. Web Viewer is a
different, built-in add-in that merely embeds a URL you type and gives the page
no Office.js access and no place to store data in the document.

## What Office.js is used for

Three things, each a few lines in `demo.html`:

1. `Office.onReady` - learn the host (`PowerPoint`) and that we run inside a
   document, rather than in a browser tab.
2. `Office.context.document.settings` - keep the construction (the four points
   and the view) **in the presentation**, under the key `geoboard`, so it
   travels with the `.pptx` and comes back on the next open.
3. `settings.saveAsync()` - flush that copy when the container saves.

The drawing itself uses no Office API at all: a 2D canvas and plain JavaScript.
The same page runs in a normal browser, where the construction is kept in
`localStorage` instead.

## Run it in PowerPoint

1. Publish this folder to any HTTPS host, for example GitHub Pages
   (Pages serving the repository's `/docs` folder puts these files at
   `https://<user>.github.io/geoboard-pptx/addin/`).
2. Edit `manifest.xml`: replace `ADDIN-ORIGIN` with the origin
   (`https://<user>.github.io`) and `ADDIN-BASE` with the folder the files are
   served from (`https://<user>.github.io/geoboard-pptx/addin`).
3. PowerPoint -> **Insert** -> **My Add-ins** -> **Upload My Add-in**, pick
   `manifest.xml`. (On the 2016 build tested here there is no Upload button;
   the developer sideload path is the `WEF\Developer` registry key described
   below.)
4. On a slide: **Insert** -> **My Add-ins** -> **GeoBoard**. Resize the frame,
   press **F5** to start the slide show, and drag A, B, C or D.
5. Save the deck. Reopen it: the construction is restored from the document
   settings.

On Windows PowerPoint the add-in page runs in WebView2; on Mac in WKWebView;
in PowerPoint on the web in an iframe. **This machine's PowerPoint 2016
(16.0.4266) has no WebView2: it loads the page in the old IE engine** (checked
with `Get-Process POWERPNT | Modules`: `mshtml.dll`, `jscript9.dll`,
`ieframe.dll`; no `msedgewebview2.exe` child process while the add-in is
inserted). `demo.html` therefore has to stay within what that engine can do:

- ES5 only (no `let`/`const`, arrow functions, template literals).
- No `Math.hypot` (a small local `hypot()` is used), no `PointerEvent`
  (plain `mousedown`/`mousemove`/`mouseup` and `touch*` listeners).
- No flexbox: plain blocks, and the canvas is sized from the window.
- No CSS custom properties (`var(--x)`) for the layout: each colour is written
  out, with the `var()` line kept after it for the newer engines.
- No `<script>` tag in `<head>`: `office.js` is appended to the head after the
  board has drawn, so a slow or blocked CDN cannot keep the panel blank.
- Uncaught errors are printed into the status line (`window.onerror`) instead of
  leaving a blank panel.

## What has been checked, and what has not

Run the headless checks (Chrome or Chromium required; the page is served by any
static server):

```sh
python -m http.server 8099 --directory docs/addin
chrome --headless=new --dump-dom http://127.0.0.1:8099/selftest.html
```

They open `demo.html` in an iframe and drive it with real mouse and keyboard
events. The last run, in a plain browser, gave 16 PASS lines and 0 failures:

```
PASS page ready  (plain browser · localStorage · no selection)
PASS runs outside PowerPoint as a plain page  (plain browser · localStorage · no selection)
PASS E and F lie on the circle and the line
PASS drag moves B  ({"x":2.1977728285077958,"y":1.8988864142538975})
PASS B is the selected point after the drag  (selected=1)
PASS dragging B leaves A, C, D alone
PASS E/F recompute to the circle of the moved B
PASS E follows the construction  ({"x":2.807771088742109,"y":-2.581784066429561})
PASS the drag is saved
PASS Tab selects a point when nothing is selected  (selected=0)
PASS ArrowRight nudges the selected point by 0.1  (0.100)
PASS Shift+ArrowLeft nudges by 0.5  (-0.500)
PASS Fit sets a view that frames the construction  (0.427)
PASS Reset restores A = (-1.6, -0.9)
PASS Reset restores the view
PASS all checks done  (0 failed)
```

The manifest was validated with the official `office-addin-manifest` 3.0.1
(`node cli.js validate`) on the filled-in copy: **"The manifest is valid."**
The repository copy still contains the two placeholders, so the validator
reports a malformed icon URL on it until they are replaced. PowerPoint's
`My Add-ins` dialog is the real check of the upload.

### First try in this PowerPoint: blank panel

The panel came up blank when the add-in was inserted on this machine's
PowerPoint 2016. Page and manifest were both served (200) and the manifest
passed the validator, so the page was reaching the host but the old IE engine
was choking on the ES6/flex/CSS-variable page (and on `<script>` in `<head>`
blocking the first paint). The page has since been rewritten to ES5 with plain
block layout, mouse events and the deferred `office.js` load described above.
A browser run after the rewrite: 16 PASS, 0 failed, three times in a row.

The rewritten page was then opened in the real **Internet Explorer 11**
(`iexplore.exe`, the same engine PowerPoint 2016 embeds) at
`https://hycjack.github.io/geoboard-pptx/addin/demo.html`: the board draws
(circle at A through B, segment AB, line CD, E and F), the status line reads
`plain browser - localStorage - no selection`, and the layout is intact.

**Still open in PowerPoint itself**: on this build's **Insert -> My Add-ins**
dialog only `GeoGebra for PowerPoint` is listed; the sideloaded manifest
(registered under `HKCU\Software\Microsoft\Office\16.0\WEF\Developer`) does
not appear there, and in this build **My Add-ins** opens straight into the
list - there is no "Upload My Add-in" button and no developer tab entry. So it
is not confirmed that a previous insert picked our manifest at all; if the
blank panel was `GeoGebra for PowerPoint` (it also shows an empty area), the
IE rewrite is unrelated to it. The next attempt should be: insert GeoBoard
again, and if it is still blank, note which add-in was inserted and what the
status line (`#meta`) says - it now prints the JavaScript error instead of
staying empty.

The developer sideload key used for the attempt (value name = the manifest's
`Id`, value data = full path of `manifest.xml`; restart PowerPoint after
changing it):

```powershell
$k = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
New-ItemProperty -Path $k -Name 'C9BEAC17-C511-4535-80CA-E0849F4CCDA0' `
  -Value 'C:\Users\huangyicao\OfficeAddinApps\GeoBoard\manifest.xml' -PropertyType String -Force
```

### Still to test in PowerPoint

- **Mouse input during a slide show.** This is the one thing the browser checks
  cannot answer: whether PowerPoint forwards pointer events to a content
  add-in while the show is running, and it differs by platform and Office
  version. Start the show (F5), drag a point, and record the result. If the
  show does not forward input, the add-in still works in Normal view, and the
  presentation-mode path is the one to revisit (a desktop add-in with a
  WebView2 window, or the ActiveX control).
- **That `settings` really round-trips in PowerPoint.** The browser run shows
  `localStorage`, not `settings`; the same code path is used for both, but only
  a real deck proves the save-and-reopen.
- **Loading the CUI JSON.** The page currently uses the same construction as
  the ActiveX control, hard-coded. Loading a CUI export (`examples/geo.c` with
  the dependency fields discussed for the control) is the step after the
  slide-show path is confirmed.

## Differences from the ActiveX control

| | ActiveX control (root of this repo) | Office.js content add-in (this folder) |
|---|---|---|
| Where | Windows desktop PowerPoint only | Windows, Mac, iPad, PowerPoint on the web |
| Install | `regsvr32` a DLL, HKCU registration | add-in manifest, uploaded or deployed |
| Runtime | Win32 GDI in a COM control | HTML/Canvas in WebView2 / WKWebView / iframe |
| Data | `IPersistStorage` streams inside the pptx | `Office.context.document.settings` inside the pptx |
| Outlook | Microsoft is deprecating ActiveX; newer builds block it by default | supported, actively developed |
| Outside a slide show | still a still picture of the board (EMF) | the page is live already in Normal view |
| Offline | no network needed | page and its resources must be reachable |
