<#
.SYNOPSIS
Writes down in flow.expected.json how Publisher lays out the text of build-flow-source.mjs.

.DESCRIPTION
Publisher opens the publication, writes a metafile of every page, and read-emf-lines.mjs takes
the lines of text from these. A divided cell grows only when its text changes, so both texts of
such a cell get their font again until the height stays. It needs Node, the built library (dist)
and Arial. Publisher must not be running, unless the caller passes its own instance.
#>
param(
	[string]$Library = (Join-Path $PSScriptRoot '../../../dist/index.js'),
	[string]$Output = (Join-Path $PSScriptRoot 'flow.expected.json'),
	[string]$WorkDirectory = (Join-Path $env:PUBLIC 'ole2-pub-fixtures/flow'),
	$Application
)
$ErrorActionPreference = 'Stop'
if (-not $Application -and (Get-Process MSPUB -ErrorAction SilentlyContinue)) { throw 'Close Publisher first.' }
New-Item -ItemType Directory -Force $WorkDirectory | Out-Null
$source = Join-Path $WorkDirectory 'flow-source.pub'
node (Join-Path $PSScriptRoot 'build-flow-source.mjs') $Library $source
if ($LASTEXITCODE) { throw 'The publication could not be built.' }
$app = $Application ? $Application : (New-Object -ComObject Publisher.Application)
$heights = @{ rows = @{}; vertical = @() }
try {
	$document = $app.Open($source, $true, $false)
	$number = 0
	foreach ($page in $document.Pages) {
		$number++
		foreach ($shape in $page.Shapes) {
			if ($shape.HasTable) {
				do {
					$before = $shape.Height
					foreach ($cell in 1, 2) { $range = $shape.Table.Rows(1).Cells($cell).TextRange; $range.Font.Name = 'Times New Roman'; $shape.Height = $before; $range.Font.Name = 'Arial' }
				} while ($shape.Height -gt $before + 0.01)
				$heights.rows["$($shape.Name)"] = [math]::Round($shape.Height, 3)
			}
			elseif ($shape.HasTextFrame -and $shape.TextFrame.Orientation -eq 2) { $heights.vertical += $number }
		}
		$page.SaveAsPicture((Join-Path $WorkDirectory "$number.emf"))
	}
	$document.Close()
}
finally { if (-not $Application) { $app.Quit() } }
$json = Join-Path $WorkDirectory 'heights.json'
[System.IO.File]::WriteAllText($json, ($heights | ConvertTo-Json -Depth 4))
node (Join-Path $PSScriptRoot 'read-emf-lines.mjs') $WorkDirectory $json $Output
