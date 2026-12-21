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
    // world -> client pixel, the same mapping the control uses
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
}
'@

$app = New-Object -ComObject PowerPoint.Application
$app.Visible = -1
try {
    $pres = $app.Presentations.Add($false)
    $slide = $pres.Slides.Add(1, 12)
    $shape = $slide.Shapes.AddOLEObject(60, 60, 400, 300, 'GeoBoard.Control')
    if (-not $shape) { throw 'AddOLEObject failed: is GeoBoard.Control registered?' }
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

    $pres.Save()
    Write-Output "saved while the show is running"

    $show.View.Exit()
    Start-Sleep -Milliseconds 800

    $png = Join-Path $root 'board.png'
    try { $slide.Export($png, 'PNG', 1280, 720) } catch { Write-Output "slide export skipped: $($_.Exception.Message)" }
    Write-Output ("saved {0} ({1} bytes)" -f $pptx, (Get-Item $pptx).Length)
} finally {
    $app.Quit()
}
