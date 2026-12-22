param([string]$OutputDirectory = $PSScriptRoot)
# Repository-owned synthetic content only; requires desktop PowerPoint and STA:
# pwsh -STA -NoProfile -File test/fixtures/ppt/generate-controls-fixture.ps1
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
    $slide.Shapes.AddOLEObject(40, 40, 100, 30, 'Forms.CommandButton.1').Name = 'Button'
    $slide.Shapes.AddOLEObject(40, 140, 100, 30, 'Forms.TextBox.1').Name = 'Box'
    $deck.SaveCopyAs((Join-Path $out 'controls.ppt'), 1, 0)
}
finally {
    if ($deck) { $deck.Close() }
    if ($app) { $app.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
}
