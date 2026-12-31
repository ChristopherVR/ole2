<#
.SYNOPSIS
Writes down in sizes.expected.json which size Publisher gives the texts of build-sizes-source.mjs.

.DESCRIPTION
Publisher fits text when it opens a file, so the publications are only opened and read. It needs
Node, the built library (dist) and Arial. Publisher must not be running, unless the caller passes
its own instance.
#>
param(
	[string]$Library = (Join-Path $PSScriptRoot '../../../dist/index.js'),
	[string]$Output = (Join-Path $PSScriptRoot 'sizes.expected.json'),
	[string]$WorkDirectory = (Join-Path $env:PUBLIC 'ole2-pub-fixtures/sizes'),
	$Application
)
$ErrorActionPreference = 'Stop'
if (-not $Application -and (Get-Process MSPUB -ErrorAction SilentlyContinue)) { throw 'Close Publisher first.' }
New-Item -ItemType Directory -Force $WorkDirectory | Out-Null
node (Join-Path $PSScriptRoot 'build-sizes-source.mjs') $Library $WorkDirectory
if ($LASTEXITCODE) { throw 'The publications could not be built.' }
$app = $Application ? $Application : (New-Object -ComObject Publisher.Application)
$said = [ordered]@{}
try {
	foreach ($kind in 'breaks', 'wrapped', 'columns') {
		$document = $app.Open((Join-Path $WorkDirectory "$kind.pub"), $true, $false)
		foreach ($shape in $document.Pages(1).Shapes) { $said[$shape.Name] = [math]::Round([double]$shape.TextFrame.TextRange.Font.Size, 2) }
		$document.Close()
	}
}
finally { if (-not $Application) { $app.Quit() } }
[IO.File]::WriteAllText($Output, (($said | ConvertTo-Json) -replace "`r`n", "`n") + "`n", [Text.UTF8Encoding]::new($false))
