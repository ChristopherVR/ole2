<#
.SYNOPSIS
Makes old-looks-98.pub and old-looks-2000.pub, and old-looks.pub: the first of them as Publisher opens it.

.DESCRIPTION
Publisher saves the two files, build-old-looks.ts (run with bun) gives them values that Publisher
reads but no longer writes, and Publisher opens the result. The second page has what Publisher
stores as a drawing, the third lists and links, and shapes stand beside the pages.
Publisher must not be running, unless the caller passes its own instance.
#>
param(
	[string]$OutputDirectory = $PSScriptRoot,
	[string]$WorkDirectory = (Join-Path $env:PUBLIC "ole2-pub-fixtures/looks-$([guid]::NewGuid().ToString('N'))"),
	$Application
)
$ErrorActionPreference = 'Stop'
if (-not $Application -and (Get-Process MSPUB -ErrorAction SilentlyContinue)) { throw 'Close Publisher first.' }
New-Item -ItemType Directory -Force $WorkDirectory | Out-Null
Add-Type -AssemblyName System.Drawing
$picture = Join-Path $WorkDirectory 'blocks.png'
$bitmap = [System.Drawing.Bitmap]::new(12, 8)
foreach ($x in 0..11) { foreach ($y in 0..7) { $bitmap.SetPixel($x, $y, [System.Drawing.Color]::FromArgb($x * 20, $y * 30, 120)) } }
$bitmap.Save($picture, [System.Drawing.Imaging.ImageFormat]::Png)
$bitmap.Dispose()
$app = $Application ? $Application : (New-Object -ComObject Publisher.Application)
try {
	$document = $app.NewDocument()
	$null = $document.Pages.Add(2, 1)
	$shapes = $document.Pages(1).Shapes
	$k = 0
	function Next-Place { $script:k++; $i = $script:k - 1; , @((20 + ($i % 12) * 48), (20 + [int][math]::Floor($i / 12) * 48)) }
	foreach ($i in 1..48) { $p = Next-Place; $null = $shapes.AddShape(1, $p[0], $p[1], 20 + $i % 3 * 6, 24) }
	foreach ($i in 1..72) { $p = Next-Place; $null = $shapes.AddShape(8, $p[0], $p[1], 22 + $i % 3 * 6, 26) }
	foreach ($i in 1..12) { $p = Next-Place; $null = $shapes.AddLine($p[0], $p[1], $p[0] + 24, $p[1] + 20) }
	$null = $shapes.AddTable(6, 12, 20, 590, 500, 120)

	$shapes = $document.Pages(2).Shapes
	$k = 0
	# Kinds that the old formats have as a drawing only.
	$forms = 21, 16, 17, 92, 61, 106
	foreach ($i in 0..11) {
		$p = Next-Place
		$shape = $shapes.AddShape($forms[$i % 6], $p[0], $p[1], 16, 10 + ($i % 3) * 3)
		switch ([math]::Floor($i / 3)) {
			0 { $shape.Fill.Patterned(1 + $i * 14); $shape.Fill.ForeColor.RGB = 255; $shape.Fill.BackColor.RGB = 0xffff00 }
			1 { if ($i % 2) { $shape.Fill.UserPicture($picture) } else { $shape.Fill.UserTextured($picture) } }
			2 { $shape.Line.Weight = 1 + ($i - 6) * 2; $shape.Rotation = ($i - 5) * 37 }
			3 { $shape.Flip($i % 2); $shape.Line.ForeColor.RGB = 255; $shape.Line.DashStyle = $i - 6 }
		}
	}
	$table = $shapes.AddTable(2, 2, 50, 200, 200, 80)
	$other = $shapes.AddShape(1, 300, 200, 60, 60)
	$null = $shapes.Range(@($table.Name, $other.Name)).Group()
	function Add-Text($text) { $script:k++; $i = $script:k - 1; $box = $shapes.AddTextbox(1, 20 + ($i % 5) * 110, 300 + [int][math]::Floor($i / 5) * 50, 100, 45); $box.TextFrame.TextRange.Text = $text; $box.TextFrame.TextRange }
	$k = 0
	foreach ($separator in 0..12) { $range = Add-Text "item $separator`rnext"; $range.ParagraphFormat.SetListType(@(0, 3, 4)[$separator % 3]); try { $range.ParagraphFormat.ListNumberSeparator = $separator * 65536 } catch { Write-Verbose 'Not for this list.' }; $range.ParagraphFormat.ListNumberStart = 3 }
	foreach ($kind in 1..6) {
		$range = Add-Text "Go$kind here"
		$part = $range.Characters(1, 3)
		if ($kind -eq 1) { $null = $part.Hyperlinks.Add($part, 'http://example.com/a?b=1') }
		elseif ($kind -eq 2) { $null = $part.Hyperlinks.Add($part, 'mailto:a@example.com?subject=Hi') }
		else { $null = $part.Hyperlinks.Add($part, '', $kind) }
	}
	$range = Add-Text 'kerned'
	$range.Font.AutomaticPairKerningThreshold = 20
	$scratch = $document.ScratchArea.Shapes
	foreach ($p in @(-300, 10), @(700, 300), @(-90, 900), @(900, -200)) { $null = $scratch.AddShape(1, $p[0], $p[1], 80, 60) }

	$document.SaveAs((Join-Path $WorkDirectory 'old-looks-2000.pub'), 3)
	$document.SaveAs((Join-Path $WorkDirectory 'old-looks-98.pub'), 2)
	$document.Close()
	foreach ($version in '98', '2000') {
		& bun (Join-Path $PSScriptRoot 'build-old-looks.ts') (Join-Path $WorkDirectory "old-looks-$version.pub") $version
		if ($LASTEXITCODE) { throw 'build-old-looks.ts failed.' }
	}
	$document = $app.Open((Join-Path $WorkDirectory 'old-looks-98.pub'), $false, $false)
	$document.SaveAs((Join-Path $WorkDirectory 'old-looks.pub'), 1)
	$document.Close()
	foreach ($name in 'old-looks-98.pub', 'old-looks-2000.pub', 'old-looks.pub') { Copy-Item (Join-Path $WorkDirectory $name) $OutputDirectory }
}
finally {
	if (-not $Application) { $app.Quit() }
	Remove-Item -Recurse -Force $WorkDirectory -Confirm:$false
}
