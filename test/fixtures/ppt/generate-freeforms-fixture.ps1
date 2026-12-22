param([string]$OutputDirectory = $PSScriptRoot)
# Repository-owned synthetic content only; requires desktop PowerPoint and STA:
# pwsh -STA -NoProfile -File test/fixtures/ppt/generate-freeforms-fixture.ps1
$ErrorActionPreference = 'Stop'
$out = [IO.Path]::GetFullPath($OutputDirectory)
[void][IO.Directory]::CreateDirectory($out)
if (@(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count) { throw 'PowerPoint already running' }
$app = $null
$deck = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    $app.AutomationSecurity = 3
    $app.DisplayAlerts = 1
    $deck = $app.Presentations.Add(0)
    $slide = $deck.Slides.Add(1, 12)
    $path = $slide.Shapes.BuildFreeform(0, 60, 60)
    $path.AddNodes(0, 0, 160, 60)
    $path.AddNodes(1, 1, 200, 80, 220, 140, 160, 160)
    $path.AddNodes(0, 0, 60, 160)
    $path.AddNodes(0, 0, 60, 60)
    $path.ConvertToShape().Name = 'Closed'
    $path = $slide.Shapes.BuildFreeform(1, 300, 60)
    $path.AddNodes(0, 0, 360, 120)
    $path.AddNodes(1, 0, 460, 60)
    $path.AddNodes(0, 0, 500, 160)
    $path.ConvertToShape().Name = 'Open'
    $path = $slide.Shapes.BuildFreeform(1, 300, 260)
    $path.AddNodes(1, 1, 360, 320, 400, 200, 460, 260)
    $path.ConvertToShape().Name = 'Curve'
    $deck.RemovePersonalInformation = -1
    $deck.SaveCopyAs((Join-Path $out 'freeforms.ppt'), 1, 0)
}
finally {
    if ($deck) { $deck.Close() }
    if ($app) { $app.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
}
