<#
.SYNOPSIS
Creates the fixtures for effects, and for what Publisher 98 and 2000 files keep about forms.

.DESCRIPTION
effects.pub has every effect once, with effects.expected.json as Publisher reports them.
old-forms-98.pub and old-forms-2000.pub are one publication in the old formats, and
old-forms.pub is the first of them after Publisher opened it and saved it again: what
upgradePublisher98 has to match. The rules of generate-pub-fixtures.ps1 hold here too:
Publisher must not be running, and files are saved in a neutral directory because
Publisher stores their paths.
#>
param(
	[string[]]$Only = @('effects', 'old-forms'),
	[string]$OutputDirectory = $PSScriptRoot,
	[string]$WorkDirectory = (Join-Path $env:PUBLIC 'ole2-pub-fixtures')
)
$ErrorActionPreference = 'Stop'
if (Get-Process MSPUB -ErrorAction SilentlyContinue) { throw 'Close Publisher first.' }
New-Item -ItemType Directory -Force $WorkDirectory | Out-Null
Add-Type -AssemblyName System.Drawing
$picture = Join-Path $WorkDirectory 'blocks.png'
$bitmap = [System.Drawing.Bitmap]::new(24, 16)
foreach ($x in 0..23) { foreach ($y in 0..15) { $bitmap.SetPixel($x, $y, [System.Drawing.Color]::FromArgb($x * 10, $y * 15, 120)) } }
$bitmap.SetResolution(96, 96)
$bitmap.Save($picture, [System.Drawing.Imaging.ImageFormat]::Png)
$bitmap.Dispose()
$utf8 = [System.Text.UTF8Encoding]::new($false)
function Join-Work([string]$name) { Join-Path $WorkDirectory $name }

function New-Effects($app) {
	$document = $app.NewDocument()
	$shapes = $document.Pages(1).Shapes
	$script:count = 0
	$next = {
		param($type = 1)
		$at = $script:count++
		$shape = $shapes.AddShape($type, 40 + ($at % 6) * 85, 40 + [int][math]::Floor($at / 6) * 75, 50, 40)
		$shape.Name = "effect$at"
		$shape
	}
	foreach ($type in 1, 4, 7, 12, 17, 20, 21, 25, 29, 36, 40, 43) { $shape = & $next; $shape.Shadow.Type = $type }
	$shape = & $next
	$shape.Shadow.Visible = -1; $shape.Shadow.ForeColor.RGB = 0x3070B0; $shape.Shadow.OffsetX = 6; $shape.Shadow.OffsetY = -3; $shape.Shadow.Blur = 5; $shape.Shadow.Transparency = 0.25; $shape.Shadow.Size = 110
	$shape = & $next; $shape.Glow.Visible = -1; $shape.Glow.Radius = 8; $shape.Glow.Transparency = 0.4
	$shape = & $next; $shape.SoftEdge.Visible = -1; $shape.SoftEdge.Radius = 5
	foreach ($type in 1, 5, 9) { $shape = & $next; $shape.Reflection.Type = $type }
	$shape = & $next; $shape.ThreeD.Visible = -1; $shape.ThreeD.Depth = 40; $shape.ThreeD.SetExtrusionDirection(3); $shape.ThreeD.PresetLightingDirection = 7; $shape.ThreeD.PresetMaterial = 3; $shape.ThreeD.ExtrusionColor.RGB = 0x2090F0
	$shape = & $next; $shape.ThreeD.Visible = -1; $shape.ThreeD.BevelTopType = 3; $shape.ThreeD.BevelTopDepth = 7; $shape.ThreeD.BevelTopInset = 9; $shape.ThreeD.BevelBottomType = 6; $shape.ThreeD.ContourWidth = 2; $shape.ThreeD.RotationX = 20; $shape.ThreeD.RotationY = -30
	foreach ($keep in 0, -1) {
		$at = $script:count++
		$shape = $shapes.AddPicture($picture, 0, -1, 40 + ($at % 6) * 85, 40 + [int][math]::Floor($at / 6) * 75, 50, 40)
		$shape.Name = "effect$at"
		$shape.PictureFormat.Recolor($shape.Fill.ForeColor, $keep)
	}
	$expected = @(foreach ($shape in $shapes) {
		$value = [ordered]@{
			name = $shape.Name
			shadow = [ordered]@{ visible = $shape.Shadow.Visible -ne 0; type = [int]$shape.Shadow.Type; x = $shape.Shadow.OffsetX; y = $shape.Shadow.OffsetY; blur = $shape.Shadow.Blur; transparency = $shape.Shadow.Transparency; color = $shape.Shadow.ForeColor.RGB }
			glow = [ordered]@{ visible = $shape.Glow.Visible -ne 0; radius = $shape.Glow.Radius; transparency = $shape.Glow.Transparency }
			softEdge = $(if ($shape.SoftEdge.Visible) { $shape.SoftEdge.Radius } else { 0 })
			reflection = [ordered]@{ visible = $shape.Reflection.Visible -ne 0; type = [int]$shape.Reflection.Type; blur = $shape.Reflection.Blur; offset = $shape.Reflection.Offset; size = $shape.Reflection.Size; transparency = $shape.Reflection.Transparency }
		}
		if ($shape.ThreeD.Visible) {
			$three = $shape.ThreeD
			$value.threeD = [ordered]@{ depth = $three.Depth; material = [int]$three.PresetMaterial; light = [int]$three.PresetLightingDirection; rotationX = $three.RotationX; rotationY = $three.RotationY; contour = $three.ContourWidth; top = @([int]$three.BevelTopType, $three.BevelTopDepth, $three.BevelTopInset); bottom = @([int]$three.BevelBottomType, $three.BevelBottomDepth, $three.BevelBottomInset) }
		}
		if ($shape.Type -eq 13) { $value.recolored = $shape.PictureFormat.IsRecolored -ne 0; $value.keepsBlack = $shape.PictureFormat.LeaveBlackAsBlack -ne 0 }
		$value
	})
	[System.IO.File]::WriteAllText((Join-Work 'effects.expected.json'), (($expected | ConvertTo-Json -Depth 5) -replace "`r`n", "`n") + "`n", $utf8)
	$document.SaveAs((Join-Work 'effects.pub'), 1)
	$document.Close()
	'effects.pub', 'effects.expected.json'
}

function New-OldForms($app) {
	$document = $app.NewDocument()
	$document.PageSetup.PageWidth = 1000
	$document.PageSetup.PageHeight = 900
	$guides = $document.MasterPages(1).LayoutGuides
	$guides.MarginLeft = 31; $guides.MarginTop = 42; $guides.MarginRight = 53; $guides.MarginBottom = 64
	$guides.Columns = 3; $guides.ColumnGutterWidth = 11; $guides.Rows = 2; $guides.RowGutterWidth = 13
	$shapes = $document.Pages(1).Shapes
	$script:count = 0
	$place = { $at = $script:count++; , @((20 + ($at % 20) * 48), (20 + [int][math]::Floor($at / 20) * 60)) }
	$add = { param($type, $width = 36, $height = 28) $at = & $place; $shapes.AddShape($type, $at[0], $at[1], $width, $height) }
	# Patterns, tints and shades.
	foreach ($pattern in 1..48) { $shape = & $add 1; $shape.Fill.Patterned($pattern); $shape.Fill.ForeColor.RGB = 0x2040C0; $shape.Fill.BackColor.RGB = 0xF0F0A0 }
	foreach ($tint in 0.2, 0.55, 0.9, -0.2, -0.5, -0.9) {
		$shape = & $add 1; $shape.Fill.ForeColor.SchemeColor = 2; $shape.Fill.ForeColor.TintAndShade = [single]$tint
		$shape = & $add 1; $shape.Fill.ForeColor.RGB = 0x3070B0; $shape.Fill.ForeColor.TintAndShade = [single]$tint; $shape.Line.ForeColor.SchemeColor = 3; $shape.Line.ForeColor.TintAndShade = [single]$tint
	}
	# Forms with moved handles, mirrored and turned.
	foreach ($type in 2, 3, 5, 6, 7, 10, 14, 20, 33, 34, 35, 36, 37, 38, 41, 51, 52, 95, 105) {
		foreach ($mode in 0, 1, 2, 6) {
			$shape = & $add $type 24 40
			foreach ($i in 1..2) { try { $value = $shape.Adjustments.Item($i); $shape.Adjustments.Item($i) = $(if ([math]::Abs($value) -gt 3) { $value + 25 } else { $value * 0.6 }) } catch { Write-Verbose 'No such handle.' } }
			if ($mode -band 1) { $shape.Flip(0) }
			if ($mode -band 2) { $shape.Flip(1) }
			if ($mode -band 4) { $shape.Rotation = 40 }
		}
	}
	# Forms that the old formats keep as pictures.
	foreach ($type in 24, 43, 45, 54, 60, 106, 111) { $null = & $add $type }
	$shape = & $add 24; $shape.Rotation = 80
	# Pictures that are cut.
	foreach ($cut in @(0, 0, 0, 0), @(6, 0, 0, 0), @(0, 5, 0, 0), @(0, 0, 7, 0), @(6, 5, 7, 4)) {
		$at = & $place
		$shape = $shapes.AddPicture($picture, 0, -1, $at[0], $at[1], 36, 24)
		$shape.PictureFormat.CropLeft = $cut[0]; $shape.PictureFormat.CropTop = $cut[1]; $shape.PictureFormat.CropRight = $cut[2]; $shape.PictureFormat.CropBottom = $cut[3]
	}
	$shape = & $add 1; $shape.Fill.Visible = 0
	# Lines in every direction with every pair of ends.
	foreach ($ends in @(1, 1), @(1, 2), @(2, 1), @(3, 3), @(5, 2), @(2, 5), @(1, 4)) {
		foreach ($way in @(0, 0, 30, 30), @(30, 0, 0, 30), @(0, 30, 30, 0), @(30, 30, 0, 0), @(0, 0, 30, 0)) {
			$at = & $place
			$line = $shapes.AddLine($at[0] + $way[0], $at[1] + $way[1], $at[0] + $way[2], $at[1] + $way[3])
			$line.Line.BeginArrowheadStyle = $ends[0]; $line.Line.EndArrowheadStyle = $ends[1]
		}
	}
	# Turned groups with a turned member and a line.
	$k = 0
	foreach ($angle in 0, 30, 90, 135, 200, 300) {
		$x = 40 + $k * 130
		$a = $shapes.AddShape(1, $x, 760, 30, 20); $a.Name = "a$k"; $a.Rotation = 25
		$b = $shapes.AddShape(33, $x + 40, 770, 30, 20); $b.Name = "b$k"
		$c = $shapes.AddLine($x + 75, 760, $x + 95, 800); $c.Name = "c$k"; $c.Line.EndArrowheadStyle = 2
		$group = $shapes.Range(@("a$k", "b$k", "c$k")).Group()
		$group.Rotation = $angle
		$k++
	}
	$box = $shapes.AddTextbox(1, 830, 740, 140, 60)
	$box.TextFrame.TextRange.Text = 'plain tinted shaded'
	$word = $box.TextFrame.TextRange.Words(2); $word.Font.Color.RGB = 0x3070B0; $word.Font.Color.TintAndShade = [single]0.4
	$word = $box.TextFrame.TextRange.Words(3); $word.Font.Color.SchemeColor = 3; $word.Font.Color.TintAndShade = [single]-0.4
	$document.SaveAs((Join-Work 'old-forms-2000.pub'), 3)
	$document.SaveAs((Join-Work 'old-forms-98.pub'), 2)
	$document.Close()
	$document = $app.Open((Join-Work 'old-forms-98.pub'), $false, $false)
	$document.SaveAs((Join-Work 'old-forms.pub'), 1)
	$document.Close()
	'old-forms-98.pub', 'old-forms-2000.pub', 'old-forms.pub'
}

$app = New-Object -ComObject Publisher.Application
$app.AutomationSecurity = 3
$names = @()
try {
	if ($Only -contains 'effects') { $names += New-Effects $app }
	if ($Only -contains 'old-forms') { $names += New-OldForms $app }
} finally {
	try { $app.ActiveDocument.Close() } catch { Write-Verbose 'Publisher already closed the publication.' }
	try { $app.Quit() } catch { Write-Verbose 'Publisher already ended.' }
	$null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
	[GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
foreach ($name in $names) {
	Copy-Item (Join-Work $name) $OutputDirectory
	Get-FileHash (Join-Path $OutputDirectory $name) | Select-Object Hash, Path
}
