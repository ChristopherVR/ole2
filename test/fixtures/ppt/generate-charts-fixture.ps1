param([string]$OutputDirectory = $PSScriptRoot)
# Repository-owned synthetic content only; requires desktop PowerPoint with Microsoft Graph and Excel, and STA:
# pwsh -STA -NoProfile -File test/fixtures/ppt/generate-charts-fixture.ps1
# A Microsoft Graph chart with series in rows, one with series in columns, and an Excel chart.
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
    $deck.PageSetup.SlideWidth = 720
    $deck.PageSetup.SlideHeight = 540
    foreach ($columns in $false, $true) {
        $slide = $deck.Slides.Add($deck.Slides.Count + 1, 12)
        $shape = $slide.Shapes.AddOLEObject(40, 40, 400, 300, 'MSGraph.Chart.8')
        $shape.Name = if ($columns) { 'GraphColumns' } else { 'GraphRows' }
        $chart = $shape.OLEFormat.Object
        $graph = $chart.Application
        if ($columns) { $graph.PlotBy = 2 }
        else {
            $chart.HasTitle = $true
            $chart.ChartTitle.Text = 'Regions'
            $graph.DataSheet.Range('A1').Value = 12.5
        }
        $graph.Update()
        $graph.Quit()
    }
    $slide = $deck.Slides.Add(3, 12)
    $shape = $slide.Shapes.AddOLEObject(40, 40, 400, 300, 'Excel.Chart.8')
    $shape.Name = 'Excel'
    $deck.RemoveDocumentInformation(99)
    $deck.SaveCopyAs((Join-Path $out 'charts.ppt'), 1, 0)
    Write-Output (Join-Path $out 'charts.ppt')
}
finally {
    try { if ($null -ne $deck) { $deck.Saved = -1; $deck.Close() } }
    finally {
        if ($null -ne $app) { $app.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}
