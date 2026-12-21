$ErrorActionPreference = 'Stop'
$root = if ($PSScriptRoot) { Split-Path $PSScriptRoot -Parent } else { $PWD.Path }
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies System.Drawing, System.Windows.Forms -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

public static class GeoShot {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int left, top, right, bottom; }
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
    [DllImport("user32.dll", CharSet=CharSet.Ansi)] public static extern int GetClassNameA(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll")] public static extern bool GetClientRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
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
    public static void Snap(IntPtr hwnd, string path) {
        RECT rc; GetClientRect(hwnd, out rc);
        int w = rc.right - rc.left, h = rc.bottom - rc.top;
        using (var bmp = new System.Drawing.Bitmap(w, h)) {
            using (var g = System.Drawing.Graphics.FromImage(bmp)) {
                IntPtr hdc = g.GetHdc();
                PrintWindow(hwnd, hdc, 0);
                g.ReleaseHdc(hdc);
            }
            bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        }
        Console.WriteLine("captured {0}x{1} -> {2}", w, h, path);
    }
}
'@

$app = New-Object -ComObject PowerPoint.Application
$app.Visible = -1
try {
    $pres = $app.Presentations.Add($false)
    $slide = $pres.Slides.Add(1, 12)
    $shape = $slide.Shapes.AddOLEObject(60, 60, 400, 300, 'GeoBoard.Control')
    if (-not $shape) { throw 'AddOLEObject failed' }
    $show = $pres.SlideShowSettings.Run()
    $hwnd = [IntPtr]::Zero
    for ($i = 0; $i -lt 60 -and $hwnd -eq [IntPtr]::Zero; $i++) {
        Start-Sleep -Milliseconds 250
        $hwnd = [GeoShot]::FindControl()
    }
    if ($hwnd -eq [IntPtr]::Zero) { throw 'control window not created' }
    Start-Sleep -Milliseconds 500
    [GeoShot]::Snap($hwnd, (Join-Path $root 'docs\screenshot.png'))
    $show.View.Exit()
    Start-Sleep -Milliseconds 500
} finally {
    $app.Quit()
}
