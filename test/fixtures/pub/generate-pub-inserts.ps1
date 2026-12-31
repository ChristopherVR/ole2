<#
.SYNOPSIS
Writes down in inserts.expected.json how Publisher lays out the texts of build-inserts-source.mjs.

.DESCRIPTION
Publisher moves text around other shapes only when it draws the page, so it first writes a
metafile of each page and is asked for the lines afterwards. It needs Node, the built library
(dist) and Arial. Publisher must not be running, unless the caller passes its own instance.
#>
param(
	[string]$Library = (Join-Path $PSScriptRoot '../../../dist/index.js'),
	[string]$Output = (Join-Path $PSScriptRoot 'inserts.expected.json'),
	[string]$WorkDirectory = (Join-Path $env:PUBLIC 'ole2-pub-fixtures/inserts'),
	$Application
)
$ErrorActionPreference = 'Stop'
if (-not $Application -and (Get-Process MSPUB -ErrorAction SilentlyContinue)) { throw 'Close Publisher first.' }
New-Item -ItemType Directory -Force $WorkDirectory | Out-Null
node (Join-Path $PSScriptRoot 'build-inserts-source.mjs') $Library $WorkDirectory
if ($LASTEXITCODE) { throw 'The publications could not be built.' }
$app = $Application ? $Application : (New-Object -ComObject Publisher.Application)
$said = [ordered]@{}
try {
	foreach ($kind in 'lines', 'fitted', 'rows', 'turned', 'columns') {
		$document = $app.Open((Join-Path $WorkDirectory "$kind.pub"), $true, $false)
		$document.Pages(1).SaveAsPicture((Join-Path $WorkDirectory "$kind.emf"))
		foreach ($shape in $document.Pages(1).Shapes) {
			if ($shape.HasTable) { $said[$shape.Name] = [ordered]@{ height = [math]::Round([double]$shape.Table.Rows(1).Height, 2) }; continue }
			if (-not $shape.HasTextFrame -or $shape.Name -notmatch '^(lines|fitted|turned|columns) \d+$') { continue }
			$range = $shape.TextFrame.TextRange
			$lines = @(for ($i = 1; $i -le $range.LinesCount; $i++) { try { $range.Lines($i, 1).Length } catch { break } })
			$size = $null
			try { $size = [math]::Round([double]$range.Characters($range.Length, 1).Font.Size, 2) } catch { }
			$said[$shape.Name] = [ordered]@{ size = $size; lines = $lines; overflows = [bool]$shape.TextFrame.Overflowing }
		}
		$document.Close()
	}
}
finally { if (-not $Application) { $app.Quit() } }
[IO.File]::WriteAllText($Output, (($said | ConvertTo-Json -Depth 4 -Compress).Replace('},"', "},`n`"")) + "`n", [Text.UTF8Encoding]::new($false))
