# Prints where Excel puts the plot area of the first chart on every sheet, one JSON line per chart:
# left, top, width and height without labels, in points from a corner 4 points inside the chart.
# The values of workbook-chart-earlier.json and workbook-chart-earlier-long.json come from workbooks that test/chart-earlier-layout.test.ts makes of their cases.
param([Parameter(Mandatory)][string]$Workbook)
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
try {
	$excel.Visible = $false
	$excel.DisplayAlerts = $false
	$excel.AutomationSecurity = 3
	$book = $excel.Workbooks.Open((Resolve-Path $Workbook).Path, 0, $true)
	foreach ($sheet in $book.Worksheets) {
		if (-not $sheet.ChartObjects().Count) { continue }
		$object = $sheet.ChartObjects(1)
		$plot = $object.Chart.PlotArea
		[ordered]@{
			sheet = $sheet.Name
			size  = @($object.Width, $object.Height)
			plot  = @($plot.InsideLeft, $plot.InsideTop, $plot.InsideWidth, $plot.InsideHeight)
		} | ConvertTo-Json -Compress
	}
	$book.Close($false)
} finally {
	$excel.Quit()
}
