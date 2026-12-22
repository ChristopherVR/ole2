<#
.SYNOPSIS
Creates the fixtures with WordArt, border art, form controls, effects and an embedded file.

.DESCRIPTION
Publisher opens the publication of build-kinds-source.mjs, embeds a text file and
saves it in the current format and as Publisher 98 and 2000. kinds.expected.json
holds what Publisher reports. Build the library first. The rules of
generate-pub-fixtures.ps1 hold here too: Publisher must not be running, and files
are saved in a neutral directory because Publisher stores their paths.

Publisher shows a security notice when it opens the results, because of the embedded file.
#>
param(
	[string]$OutputDirectory = $PSScriptRoot,
	[string]$Library = (Join-Path $PSScriptRoot '../../../dist/index.js'),
	[string]$WorkDirectory = (Join-Path $env:PUBLIC 'ole2-pub-fixtures')
)
$ErrorActionPreference = 'Stop'
if (Get-Process MSPUB -ErrorAction SilentlyContinue) { throw 'Close Publisher first.' }
New-Item -ItemType Directory -Force $WorkDirectory | Out-Null
$source = Join-Path $WorkDirectory 'kinds-source.pub'
node (Join-Path $PSScriptRoot 'build-kinds-source.mjs') (Resolve-Path $Library).Path $source
if ($LASTEXITCODE) { throw 'The source publication was not built.' }
$note = Join-Path $WorkDirectory 'prices.txt'
[System.IO.File]::WriteAllText($note, "Apples 3`r`nPears 4`r`n")

$app = New-Object -ComObject Publisher.Application
$document = $app.Open($source, $false, $false)
try {
	$shapes = $document.Pages(1).Shapes
	$null = $shapes.AddOLEObject(20, 370, 80, 50, '', $note, 0)
	$expected = @(foreach ($shape in $shapes) {
		$value = [ordered]@{ id = $shape.ID; type = [int]$shape.Type; x = $shape.Left; y = $shape.Top; width = $shape.Width; height = $shape.Height }
		if ($shape.Type -eq 15) { $value.text = $shape.TextEffect.Text; $value.fontName = $shape.TextEffect.FontName; $value.form = [int]$shape.TextEffect.PresetShape }
		if ($shape.Type -eq 1 -and $shape.AutoShapeType -eq 1 -and $shape.BorderArt.Exists) { $value.borderArt = $shape.BorderArt.Name; $value.borderArtWidth = $shape.BorderArt.Weight }
		if ($shape.Type -eq 7) { $value.progId = $shape.OLEFormat.ProgId }
		$value
	})
	$utf8 = [System.Text.UTF8Encoding]::new($false)
	[System.IO.File]::WriteAllText((Join-Path $WorkDirectory 'kinds.expected.json'), (($expected | ConvertTo-Json -Depth 5) -replace "`r`n", "`n") + "`n", $utf8)
	$document.SaveAs((Join-Path $WorkDirectory 'kinds.pub'), 1)
	$document.SaveAs((Join-Path $WorkDirectory 'kinds-2000.pub'), 3)
	$document.SaveAs((Join-Path $WorkDirectory 'kinds-98.pub'), 2)
} finally {
	try { $document.Close() } catch { Write-Verbose 'Publisher already closed the publication.' }
	$null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
	$null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
	[GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
# Windows notes its temporary copy of an embedded file, a path below the user's folder. Blank it without moving a byte.
$folder = (New-Object -ComObject Scripting.FileSystemObject).GetFolder($env:USERPROFILE)
$private = @($folder.ShortName, $folder.Name, $env:USERNAME, $env:COMPUTERNAME, 'AppData') | Select-Object -Unique
$latin = [System.Text.Encoding]::GetEncoding('iso-8859-1')
foreach ($name in 'kinds.pub', 'kinds-2000.pub', 'kinds-98.pub') {
	$path = Join-Path $WorkDirectory $name
	$text = $latin.GetString([System.IO.File]::ReadAllBytes($path))
	foreach ($word in $private) {
		foreach ($encoding in $latin, [System.Text.Encoding]::Unicode) {
			$blank = $latin.GetString($encoding.GetBytes('x' * $word.Length))
			$text = $text.Replace($latin.GetString($encoding.GetBytes($word)), $blank, [System.StringComparison]::OrdinalIgnoreCase)
		}
	}
	[System.IO.File]::WriteAllBytes($path, $latin.GetBytes($text))
}
foreach ($name in 'kinds.pub', 'kinds-2000.pub', 'kinds-98.pub', 'kinds.expected.json') {
	Copy-Item (Join-Path $WorkDirectory $name) $OutputDirectory
	Get-FileHash (Join-Path $OutputDirectory $name) | Select-Object Hash, Path
}
