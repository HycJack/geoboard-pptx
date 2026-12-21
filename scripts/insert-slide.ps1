<#
.SYNOPSIS
  Creates a one-slide presentation with the GeoBoard control on it.
.DESCRIPTION
  Needs GeoBoard registered (run register.cmd first) and PowerPoint installed.
  The slide is 16:9; the control sits at the top left at 400x300 points.
  Open the saved deck and press F5: the control only takes mouse input in a
  slide show.
.PARAMETER Path
  Where to save the .pptx (default: board.pptx next to the repository root).
.PARAMETER Width, Height, Left, Top
  Size and position in points.
#>
param(
    [string]$Path = (Join-Path (Split-Path $PSScriptRoot -Parent) 'board.pptx'),
    [double]$Left = 60,
    [double]$Top = 60,
    [double]$Width = 400,
    [double]$Height = 300
)

$ErrorActionPreference = 'Stop'

$app = New-Object -ComObject PowerPoint.Application
try {
    $pres = $app.Presentations.Add($false)
    $slide = $pres.Slides.Add(1, 12)          # ppLayoutBlank
    $shape = $slide.Shapes.AddOLEObject($Left, $Top, $Width, $Height, 'GeoBoard.Control')
    if (-not $shape) { throw 'AddOLEObject returned nothing; is GeoBoard.Control registered?' }
    $full = [System.IO.Path]::GetFullPath($Path)
    $pres.SaveAs($full)
    Write-Output ("inserted {0} into {1}" -f $shape.Name, $full)
} finally {
    $app.Quit()
    [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
}
