param([string]$OutDir = $PSScriptRoot)
# Makes objects-graph-parts.doc with desktop Word and Microsoft Graph:
# pwsh -STA -NoProfile -File test/fixtures/doc/generate-graph-fixture.ps1
# The first chart has a trend line and error bars, the second one a series on a second axis with a trend line.
$ErrorActionPreference = 'Stop'
$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $missing = [Type]::Missing
    $doc = $word.Documents.Add()
    if ($env:OFFICE_PIDS) {
        Add-Type -Namespace N -Name W -MemberDefinition '[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(System.IntPtr h, out int p);'
        $id = 0; [void][N.W]::GetWindowThreadProcessId([IntPtr]$doc.ActiveWindow.Hwnd, [ref]$id); Add-Content $env:OFFICE_PIDS $id
    }
    $doc.Content.Text = "First: `rSecond: "
    foreach ($number in 2, 1) {
        $range = $doc.Paragraphs.Item($number).Range
        [void]$range.MoveEnd(1, -1)
        $range.Collapse(0)
        $shape = $doc.InlineShapes.AddOLEObject('MSGraph.Chart.8', $missing, $false, $false, $missing, $missing, $missing, $range)
        $chart = $shape.OLEFormat.Object
        $graph = $chart.Application
        if ($number -eq 1) {
            $chart.ChartType = 51
            [void]$chart.SeriesCollection(1).Trendlines().Add(-4132)
            [void]$chart.SeriesCollection(2).ErrorBar(1, 1, 2, 10)
        } else {
            $chart.ChartType = 51
            $chart.SeriesCollection(3).ChartType = 65
            $chart.SeriesCollection(3).AxisGroup = 2
            [void]$chart.SeriesCollection(3).Trendlines().Add(-4132)
        }
        $graph.Update()
        $graph.Quit()
    }
    $doc.RemovePersonalInformation = $true
    $doc.SaveAs([ref](Join-Path $OutDir 'objects-graph-parts.doc'), [ref]0)
    $doc.Close($false)
}
finally {
    if ($word) { $word.Quit($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) }
}
