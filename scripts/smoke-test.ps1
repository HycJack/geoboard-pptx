<#
.SYNOPSIS
  End-to-end smoke test: insert, run the slide show, drag B with posted mouse
  messages, leave the show, save, and report the exported slide.
.NOTES
  Needs GeoBoard registered and PowerPoint installed. Uses a fresh
  Board.ppt? file next to the repository root. Set $env:GEOBOARD_TRACE=1 and
  build with /DGEOCTL_TRACE to also capture %TEMP%\GeoBoard-ctl.log.
#>
$ErrorActionPreference = 'Stop'
$root = if ($PSScriptRoot) { Split-Path $PSScriptRoot -Parent } else { $PWD.Path }

Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies System.Drawing, System.Windows.Forms -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

public static class GeoTest {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int left, top, right, bottom; }
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
    [DllImport("user32.dll", CharSet=CharSet.Ansi)] public static extern int GetClassNameA(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll", CharSet=CharSet.Ansi)] public static extern IntPtr FindWindowA(string c, string t);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr wp, IntPtr lp);
    [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr h, uint msg, IntPtr wp, IntPtr lp);
    [DllImport("user32.dll")] public static extern bool GetClientRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);

    static string Name(IntPtr h) {
        var sb = new StringBuilder(128);
        GetClassNameA(h, sb, sb.Capacity);
        return sb.ToString();
    }
    public static IntPtr FindControl() {
        IntPtr found = IntPtr.Zero;
        EnumWindows((h, l) => {
            if (Name(h) == "GeoBoardControlWindow") { found = h; return false; }
            EnumChildWindows(h, (c, l2) => {
                if (Name(c) == "GeoBoardControlWindow") { found = c; return false; }
                return true;
            }, IntPtr.Zero);
            return found == IntPtr.Zero;
        }, IntPtr.Zero);
        return found;
    }
    // client pixel of a world point, the same mapping the control uses
    static int[] Pixel(IntPtr hwnd, double wx, double wy) {
        RECT rc; GetClientRect(hwnd, out rc);
        double w = rc.right - rc.left, h = rc.bottom - rc.top;
        double s = Math.Min(w / 11.6, h / 8.6) * 0.92;
        int x = (int)Math.Round((wx + 5.8) * s + (w - 11.6 * s) / 2);
        int y = (int)Math.Round((3.6 - wy) * s + (h - 8.6 * s) / 2);
        return new int[] { x, y };
    }
    // A click without movement: selects the point under the cursor.
    public static void Click(IntPtr hwnd, double wx, double wy) {
        int[] p = Pixel(hwnd, wx, wy);
        IntPtr lp = (IntPtr)((p[1] << 16) | (p[0] & 0xFFFF));
        PostMessage(hwnd, 0x0201, (IntPtr)1, lp);
        System.Threading.Thread.Sleep(120);
        PostMessage(hwnd, 0x0202, IntPtr.Zero, lp);
        System.Threading.Thread.Sleep(150);
        Console.WriteLine("posted click at {0},{1} (world {2},{3})", p[0], p[1], wx, wy);
    }
    // Key presses to the control window; the arrow keys move the selection.
    public static void Press(IntPtr hwnd, WKeys key, int times) {
        for (int i = 0; i < times; i++) {
            PostMessage(hwnd, 0x0100, (IntPtr)(int)key, IntPtr.Zero);
            System.Threading.Thread.Sleep(80);
            PostMessage(hwnd, 0x0101, (IntPtr)(int)key, IntPtr.Zero);
            System.Threading.Thread.Sleep(80);
        }
        Console.WriteLine("posted {0} x{1}", key, times);
    }
    public enum WKeys { Left = 0x25, Up = 0x26, Right = 0x27, Down = 0x28, Plus = 0xBB, R = 0x52, G = 0x47, Zero = 0x30, Tab = 0x09, F = 0x46 }
    [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
    [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint attach, uint attachTo, bool yes);
    [DllImport("user32.dll")] public static extern bool SetKeyboardState(byte[] state);
    [DllImport("user32.dll")] public static extern bool GetKeyboardState(byte[] state);
    [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
    // Ctrl+Z the way a presenter's keyboard reaches the control: the key goes
    // down in the thread that owns the control window with VK_CONTROL set in
    // that thread's keyboard state (a posted key message does not update it,
    // and this session has no foreground window, so keybd_event goes nowhere).
    public static void CtrlZ(IntPtr hwnd) {
        CtrlKey(hwnd, 0x5A);
    }
    // Ctrl+arrow: the keyboard pan. The same key-state route as Ctrl+Z, with
    // the arrow's virtual key.
    public static void CtrlArrow(IntPtr hwnd, WKeys key) {
        CtrlKey(hwnd, (int)key);
    }
    static void CtrlKey(IntPtr hwnd, int vk) {
        uint pid;
        uint tid = GetWindowThreadProcessId(hwnd, out pid);
        uint mine = GetCurrentThreadId();
        byte[] old = new byte[256];
        GetKeyboardState(old);
        AttachThreadInput(mine, tid, true);
        byte[] st = new byte[256];
        st[0x11] = 0x80;   // VK_CONTROL
        st[0xA2] = 0x80;   // VK_LCONTROL
        SetKeyboardState(st);
        SendMessage(hwnd, 0x0100, (IntPtr)vk, IntPtr.Zero);
        System.Threading.Thread.Sleep(80);
        SendMessage(hwnd, 0x0101, (IntPtr)vk, IntPtr.Zero);
        System.Threading.Thread.Sleep(80);
        SetKeyboardState(old);
        AttachThreadInput(mine, tid, false);
        System.Threading.Thread.Sleep(200);
        Console.WriteLine("sent Ctrl+0x{0:X} to the control window {1}", vk, hwnd);
    }
    // world -> client pixel at the default view
    public static void Drag(IntPtr hwnd, double fromX, double fromY, double toX, double toY) {
        RECT rc; GetClientRect(hwnd, out rc);
        double w = rc.right - rc.left, h = rc.bottom - rc.top;
        double s = Math.Min(w / 11.6, h / 8.6) * 0.92;
        Func<double, double> px = x => (x + 5.8) * s + (w - 11.6 * s) / 2;
        Func<double, double> py = y => (3.6 - y) * s + (h - 8.6 * s) / 2;
        int x0 = (int)Math.Round(px(fromX)), y0 = (int)Math.Round(py(fromY));
        int x1 = (int)Math.Round(px(toX)), y1 = (int)Math.Round(py(toY));
        PostMessage(hwnd, 0x0201, (IntPtr)1, (IntPtr)((y0 << 16) | (x0 & 0xFFFF)));
        System.Threading.Thread.Sleep(120);
        PostMessage(hwnd, 0x0200, (IntPtr)1, (IntPtr)((y1 << 16) | (x1 & 0xFFFF)));
        System.Threading.Thread.Sleep(120);
        PostMessage(hwnd, 0x0202, IntPtr.Zero, (IntPtr)((y1 << 16) | (x1 & 0xFFFF)));
        Console.WriteLine("posted drag {0},{1} -> {2},{3} in a {4}x{5} client", x0, y0, x1, y1, (int)w, (int)h);
    }
    // middle-button pan: press, move, and never release (the show is about to
    // leave the slide, which is what loses the button up)
    public static void Pan(IntPtr hwnd, int x0, int y0, int x1, int y1) {
        IntPtr lp0 = (IntPtr)((y0 << 16) | (x0 & 0xFFFF));
        IntPtr lp1 = (IntPtr)((y1 << 16) | (x1 & 0xFFFF));
        PostMessage(hwnd, 0x0207, (IntPtr)0x10, lp0);
        System.Threading.Thread.Sleep(120);
        PostMessage(hwnd, 0x0200, (IntPtr)0x10, lp1);
        System.Threading.Thread.Sleep(150);
        Console.WriteLine("posted middle press {0},{1} then move to {2},{3} (not released)", x0, y0, x1, y1);
    }
    // a bare mouse move with no button held
    public static void Move(IntPtr hwnd, int x, int y) {
        PostMessage(hwnd, 0x0200, IntPtr.Zero, (IntPtr)((y << 16) | (x & 0xFFFF)));
        System.Threading.Thread.Sleep(200);
        Console.WriteLine("posted move (no button) to {0},{1}", x, y);
    }
    public static int[] Client(IntPtr hwnd) {
        RECT rc; GetClientRect(hwnd, out rc);
        return new int[] { rc.right - rc.left, rc.bottom - rc.top };
    }
}
'@

$app = New-Object -ComObject PowerPoint.Application
$app.Visible = -1
try {
    $pres = $app.Presentations.Add($false)
    $slide = $pres.Slides.Add(1, 12)
    $shape = $slide.Shapes.AddOLEObject(60, 60, 400, 300, 'GeoBoard.Control')
    if (-not $shape) { throw 'AddOLEObject failed: is GeoBoard.Control registered?' }
    $slide2 = $pres.Slides.Add(2, 12)   # a second slide for the round-trip later
    Write-Output "inserted $($shape.Name)"
    $pptx = Join-Path $root 'board.pptx'
    if (Test-Path $pptx) { Remove-Item $pptx -Force }
    $pres.SaveAs($pptx)
    Write-Output "saved initial deck $pptx"

    $show = $pres.SlideShowSettings.Run()
    $hwnd = [IntPtr]::Zero
    for ($i = 0; $i -lt 60 -and $hwnd -eq [IntPtr]::Zero; $i++) {
        Start-Sleep -Milliseconds 250
        $hwnd = [GeoTest]::FindControl()
    }
    if ($hwnd -eq [IntPtr]::Zero) { throw 'control window not created in slide show' }
    Write-Output "control window $hwnd"

    [GeoTest]::SetForegroundWindow([GeoTest]::FindWindowA('PPTFrameClass', $null)) | Out-Null
    Start-Sleep -Milliseconds 300
    [GeoTest]::Drag($hwnd, 1.2, 1.4, 3.0, 0.0)
    Start-Sleep -Milliseconds 400
    # Click A (still at its default place), then nudge it right three times.
    [GeoTest]::Click($hwnd, -1.6, -0.9)
    [GeoTest]::Press($hwnd, [GeoTest+WKeys]::Right, 3)
    Start-Sleep -Milliseconds 400


    # Save, zoom with "+" twice, save, reset with "R", save: all in one show,
    # because leaving the show invalidates the presentation object here.
    $a = Join-Path $root 'board-nudge.pptx'
    $b = Join-Path $root 'board-zoom.pptx'
    $c = Join-Path $root 'board-reset.pptx'
    $pres.SaveAs($a)
    Write-Output "saved $a (after the drag and three Right presses)"
    [GeoTest]::Press($hwnd, [GeoTest+WKeys]::Plus, 2)
    Start-Sleep -Milliseconds 400
    $pres.SaveAs($b)
    Write-Output "saved $b (after two Plus presses)"
    [GeoTest]::Press($hwnd, [GeoTest+WKeys]::R, 1)
    Start-Sleep -Milliseconds 400
    $pres.SaveAs($c)
    Write-Output "saved $c (after R)"
    # G turns the 0.5 grid on; a drag to an off-grid place then lands on a
    # grid point (2.33, 0.42 -> 2.5, 0.5). "0" first puts the view back to
    # the default so the pixel mapping above still holds; the click gives the
    # control the keyboard focus again (R handed it back to the slide window).
    [GeoTest]::Press($hwnd, [GeoTest+WKeys]::Zero, 1)
    Start-Sleep -Milliseconds 200
    [GeoTest]::Click($hwnd, -1.6, -0.9)
    [GeoTest]::Press($hwnd, [GeoTest+WKeys]::G, 1)
    Start-Sleep -Milliseconds 250
    [GeoTest]::Drag($hwnd, -1.6, -0.9, 2.33, 0.42)
    Start-Sleep -Milliseconds 400
    $d = Join-Path $root 'board-snap.pptx'
    $pres.SaveAs($d)
    Write-Output "saved $d (after G and a drag with the grid on)"

    # A drag that snaps back onto the same grid cell changes nothing, so it
    # must not cost an undo step: Ctrl+Z has to take back the drag before it
    # (A back to its default -1.6), not a snapshot of the state already
    # standing there.
    [GeoTest]::Drag($hwnd, 2.5, 0.5, 2.6, 0.52)
    $ds = Join-Path $root 'board-drag-same.pptx'
    $pres.SaveAs($ds)
    Write-Output "saved $ds (after a drag that snaps back to the same spot)"
    [GeoTest]::CtrlZ($hwnd)
    $du = Join-Path $root 'board-drag-same-undo.pptx'
    $pres.SaveAs($du)
    Write-Output "saved $du (after Ctrl+Z on that drag)"

    # A click that only selects a point changes nothing on the board, and so
    # does a middle click that never moves the view: neither may ask PowerPoint
    # to save the deck. The deck was just saved, so it has to stay saved.
    Write-Output "the deck is saved before the no-op clicks: $($pres.Saved -eq -1)"
    [GeoTest]::Click($hwnd, -1.6, -0.9)
    Start-Sleep -Milliseconds 300
    Write-Output "still saved after a click that only selects a point: $($pres.Saved -eq -1)"
    [GeoTest]::PostMessage($hwnd, 0x0207, [IntPtr]0x10, [IntPtr]((250 -shl 16) -bor 300)) | Out-Null
    Start-Sleep -Milliseconds 150
    [GeoTest]::PostMessage($hwnd, 0x0208, [IntPtr]0, [IntPtr]((250 -shl 16) -bor 300)) | Out-Null
    Start-Sleep -Milliseconds 300
    Write-Output "still saved after a middle click without a move: $($pres.Saved -eq -1)"

    # A gesture cut short by leaving the slide: press the middle button, pan by
    # one unit of world x, switch to slide 2 and back (the button up never
    # arrives), then post bare mouse moves. The view after the return must be
    # the one saved right after the pan: the control must drop the pan in
    # progress when its window goes away (docs/audit.md, finding 27).
    $cw = [GeoTest]::Client($hwnd)
    Write-Output "client for the pan: $($cw[0])x$($cw[1])"
    $scale = [Math]::Min($cw[0] / 11.6, $cw[1] / 8.6) * 0.92
    $panpx = [int][Math]::Round($scale)
    [GeoTest]::Pan($hwnd, 300, 250, 300 + $panpx, 250)
    $e = Join-Path $root 'board-pan.pptx'
    $pres.SaveAs($e)
    Write-Output "saved $e (after a middle-button pan of $panpx px, button still down)"
    $show.View.GotoSlide(2)
    Start-Sleep -Milliseconds 700
    $show.View.GotoSlide(1)
    Start-Sleep -Milliseconds 1200
    $hwnd = [IntPtr]::Zero
    for ($i = 0; $i -lt 40 -and $hwnd -eq [IntPtr]::Zero; $i++) {
        Start-Sleep -Milliseconds 250
        $hwnd = [GeoTest]::FindControl()
    }
    if ($hwnd -eq [IntPtr]::Zero) { throw 'control window not recreated on returning to the slide' }
    [GeoTest]::Move($hwnd, 420, 300)
    [GeoTest]::Move($hwnd, 480, 300)
    $f = Join-Path $root 'board-return.pptx'
    $pres.SaveAs($f)
    Write-Output "saved $f (after returning to the slide and two bare mouse moves)"

    # Ctrl+Right pans the view without a selection: a tenth of the visible
    # width, 1.16 world units at the default zoom 1. The view was at -1 after
    # the middle-button pan, so it must land at 0.16.
    [GeoTest]::CtrlArrow($hwnd, [GeoTest+WKeys]::Right)
    $fk = Join-Path $root 'board-pan-key.pptx'
    $pres.SaveAs($fk)
    Write-Output "saved $fk (after Ctrl+Right)"

    # Ctrl+Z: three '+' presses zoom 1 -> 1.728, and a real Ctrl+Z takes the
    # last one back to 1.44 (1.44 and 1.728 are not any other stored value).
    [GeoTest]::Press($hwnd, [GeoTest+WKeys]::Plus, 3)
    $g = Join-Path $root 'board-undo-before.pptx'
    $pres.SaveAs($g)
    Write-Output "saved $g (after three Plus presses)"
    [GeoTest]::CtrlZ($hwnd)
    $h2 = Join-Path $root 'board-undo-after.pptx'
    $pres.SaveAs($h2)
    Write-Output "saved $h2 (after Ctrl+Z)"
    [GeoTest]::CtrlZ($hwnd)
    $i2 = Join-Path $root 'board-undo-twice.pptx'
    $pres.SaveAs($i2)
    Write-Output "saved $i2 (after a second Ctrl+Z)"

    # F frames the construction again. R first puts the default construction
    # back (and hands the keyboard back to the slide), so the click gives the
    # control the focus and F fits the default board: centre (-1.51177, -0.9),
    # zoom 0.98891 (the view the selftest derives by hand).
    [GeoTest]::Press($hwnd, [GeoTest+WKeys]::R, 1)
    Start-Sleep -Milliseconds 300
    [GeoTest]::Click($hwnd, -1.6, -0.9)
    [GeoTest]::Press($hwnd, [GeoTest+WKeys]::F, 1)
    Start-Sleep -Milliseconds 300
    $fr = Join-Path $root 'board-fit.pptx'
    $pres.SaveAs($fr)
    Write-Output "saved $fr (after F)"

    $show.View.Exit()
    Start-Sleep -Milliseconds 800

    # Each saved deck's ActiveX storage is checked for the value it should hold.
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    function Find-Double($path, $want, $tol = 1e-9) {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
        try {
            $entry = $zip.Entries | Where-Object { $_.FullName -eq 'ppt/activeX/activeX1.bin' }
            $ms = New-Object System.IO.MemoryStream
            $s = $entry.Open(); $s.CopyTo($ms); $s.Close()
            $bytes = $ms.ToArray()
            for ($i = 0; $i -le $bytes.Length - 8; $i++) {
                if ([Math]::Abs([BitConverter]::ToDouble($bytes, $i) - $want) -lt $tol) { return $true }
            }
            return $false
        } finally { $zip.Dispose() }
    }
    # A nudge accumulates rounding, so a value close to -1.3 counts.
    Write-Output "saved A_X = -1.3 after three Right presses: $(Find-Double $a -1.3)"
    Write-Output "saved Zoom = 1.44 after two Plus presses: $(Find-Double $b 1.44)"
    Write-Output "saved A_X = -1.6 after R: $(Find-Double $c -1.6)"
    Write-Output "saved A_X = 2.5 with the grid on (drag to 2.33): $(Find-Double $d 2.5)"
    Write-Output "saved A_Y = 0.5 with the grid on (drag to 0.42): $(Find-Double $d 0.5)"
    Write-Output "A is still 2.5 after a drag that snaps back to the same spot: $(Find-Double $ds 2.5)"
    Write-Output "Ctrl+Z after that no-op drag takes back the real drag (A = -1.6): $(Find-Double $du -1.6)"
    Write-Output "and leaves no 2.5 behind: $(-not (Find-Double $du 2.5))"
    Write-Output "saved ViewCenterX = -1 after the pan: $(Find-Double $e -1.0 0.02)"
    Write-Output "saved ViewCenterX is still -1 after the slide round trip: $(Find-Double $f -1.0 0.02)"
    Write-Output "Ctrl+Right pans ViewCenterX from -1 to 0.16: $(Find-Double $fk 0.16 0.02)"
    Write-Output "zoom = 1.728 after three Plus presses: $(Find-Double $g 1.728)"
    Write-Output "zoom = 1.44 after Ctrl+Z: $(Find-Double $h2 1.44)"
    Write-Output "zoom is no longer 1.728 after Ctrl+Z: $(-not (Find-Double $h2 1.728))"
    Write-Output "zoom is no longer 1.44 after a second Ctrl+Z: $(-not (Find-Double $i2 1.44))"
    Write-Output "F fits Zoom = 0.98891: $(Find-Double $fr 0.988905623350746 1e-6)"
    Write-Output "F fits ViewCenterX = -1.51177: $(Find-Double $fr -1.5117670932 1e-6)"
    Write-Output "F fits ViewCenterY = -0.9: $(Find-Double $fr -0.9 1e-6)"
} finally {
    $app.Quit()
}
