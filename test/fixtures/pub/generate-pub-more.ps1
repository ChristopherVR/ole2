<#
.SYNOPSIS
Creates the fixtures for effects, and for what Publisher 98 and 2000 files keep about forms.

.DESCRIPTION
effects.pub has every effect once, with effects.expected.json as Publisher reports them.
old-forms-98.pub and old-forms-2000.pub are one publication in the old formats, and
old-forms.pub is the first of them after Publisher opened it and saved it again: what
upgradePublisher98 has to match. mail.pub and catalog.pub are set up for a merge with a small
database, and mail-merged.pub and catalog-merged.pub are what Publisher made of them; that
part needs the Access database engine that comes with Office. tables.pub has tables, groups
and links before Publisher merged, split, turned, flipped, grouped and linked them, and
tables-changed.pub is the result. web.pub is the publication of build-web-source.mjs after
Publisher opened and saved it, which needs the built library (dist). design.pub has a
calendar from the Design Gallery, for the month in which the script runs. fitted.pub is the
publication of build-fit-source.mjs after Publisher opened and saved it, with
fitted.expected.json as the sizes it shows; Arial must be installed. The rules of generate-pub-fixtures.ps1 hold here too:
Publisher must not be running, and files are saved in a neutral directory because
Publisher stores their paths.
#>
param(
	[string[]]$Only = @('effects', 'old-forms', 'merge', 'tables', 'web', 'design', 'fit'),
	[string]$Library = (Join-Path $PSScriptRoot '../../../dist/index.js'),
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

function New-Goods([string]$path) {
	Remove-Item $path -ErrorAction SilentlyContinue
	$catalog = New-Object -ComObject ADOX.Catalog
	$null = $catalog.Create("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$path;Jet OLEDB:Engine Type=5")
	$connection = $catalog.ActiveConnection
	$null = $connection.Execute('CREATE TABLE Goods ([Item] TEXT(40), [Price] TEXT(20), [Note] TEXT(80), [First] TEXT(40), [Photo] TEXT(250))')
	foreach ($i in 1..5) { $null = $connection.Execute("INSERT INTO Goods VALUES ('Item $i', '$($i * 2)', $(if ($i % 2) { "'note $i'" } else { 'NULL' }), 'Name $i', '$picture')") }
	$connection.Close()
}
function Save-Merged($document, [string]$name) {
	$merged = $document.MailMerge.Execute($false, 2)
	$own = $merged.Application
	$merged.SaveAs((Join-Work $name), 1)
	$merged.Close()
	# Publisher opens the result in another process.
	$own.Quit()
}
function New-Merge($app) {
	$list = Join-Work 'goods.mdb'
	New-Goods $list
	$document = $app.NewDocument()
	$document.MailMerge.OpenDataSource($list, '', 'Goods', 0, 1)
	$source = $document.MailMerge.DataSource
	$source.DataFields.Item(5).FieldType = 1
	$box = $document.Pages(1).Shapes.AddTextbox(1, 50, 50, 300, 120)
	$box.TextFrame.TextRange.Text = 'Dear '
	$null = $box.TextFrame.TextRange.InsertAfter('').InsertMailMergeField(4)
	$null = $box.TextFrame.TextRange.InsertAfter("`r").InsertMailMergeField(3)
	$null = $box.TextFrame.TextRange.InsertAfter("`rprice ").InsertMailMergeField(2)
	$null = $box.TextFrame.TextRange.InsertAfter(' for ').InsertMailMergeField(1)
	$null = $box.TextFrame.TextRange.InsertAfter("`rend")
	$frame = $document.Pages(1).Shapes.AddTextbox(1, 50, 450, 200, 40)
	$frame.TextFrame.TextRange.Text = 'p'
	$null = $source.DataFields.Item(5).Insert($frame.TextFrame.TextRange.InsertAfter(''))
	$frame.TextFrame.TextRange.InlineShapes.Item(1).MoveOutOfTextFlow()
	$shape = $document.Pages(1).Shapes(3)
	$shape.LockAspectRatio = 0
	$shape.Left = 100; $shape.Top = 250; $shape.Width = 60; $shape.Height = 60
	$source.SetSortOrder('Price', $false, 'Item', $true, '', $true)
	$source.Filters.Add('Item', 1, 0, 'Item 9', $false)
	$source.Filters.Add('Price', 3, 1, '1', $false)
	$document.SaveAs((Join-Work 'mail.pub'), 1)
	$source.SetSortOrder('Item', $true, '', $true, '', $true)
	Save-Merged $document 'mail-merged.pub'
	$document.Close()

	$document = $app.NewDocument()
	$cover = $document.Pages(1).Shapes.AddTextbox(1, 50, 50, 200, 30)
	$cover.TextFrame.TextRange.Text = 'Cover'
	$document.MailMerge.Type = 3
	$document.MailMerge.OpenDataSource($list, '', 'Goods', 0, 1)
	$page = $document.Pages(2)
	$area = $page.Shapes(1)
	$area.Width = 200; $area.Height = 300; $area.Left = 80; $area.Top = 100
	$box = $page.Shapes.AddTextbox(1, 90, 110, 100, 40)
	$box.TextFrame.TextRange.Text = 'Item '
	$box.AddToCatalogMergeArea()
	$null = $area.CatalogMergeItems.Item(1).TextFrame.TextRange.InsertAfter('').InsertMailMergeField(1)
	$shape = $page.Shapes.AddShape(1, 220, 160, 30, 30)
	$shape.AddToCatalogMergeArea()
	$every = $page.Shapes.AddTextbox(1, 90, 40, 100, 40)
	$every.TextFrame.TextRange.Text = 'Every page'
	$document.SaveAs((Join-Work 'catalog.pub'), 1)
	Save-Merged $document 'catalog-merged.pub'
	$document.Close()
	'mail.pub', 'mail-merged.pub', 'catalog.pub', 'catalog-merged.pub'
}

function Get-Half($table, [int]$row, [int]$column) { @($table.Cells() | Where-Object { $_.Row -eq $row -and $_.Column -eq $column })[1] }
function New-Tables($app) {
	$document = $app.NewDocument()
	$shapes = $document.Pages(1).Shapes
	$number = 0
	foreach ($name in 'joined', 'divided', 'turned', 'flipped', 'member', 'stretched') {
		$shape = $shapes.AddTable(3, 3, 30 + 280 * ($number % 2), 30 + 130 * [int][math]::Floor($number / 2), 210, 90)
		$shape.Name = $name
		foreach ($row in 1..3) { foreach ($column in 1..3) { $shape.Table.Rows($row).Cells($column).TextRange.Text = "r${row}c$column" } }
		$shape.Table.Rows(1).Cells(1).Fill.ForeColor.RGB = 0x80E0FF
		$shape.Table.Rows(1).Cells(2).BorderBottom.Weight = 2
		$shape.Table.Rows(1).Cells(2).BorderBottom.Color.RGB = 0xFF0000
		$number++
	}
	$joined = $shapes.Item('joined').Table
	foreach ($place in @(1, 1, 1), @(1, 2, 2)) {
		$joined.Rows($place[0]).Cells($place[1]).Diagonal = $place[2]
		(Get-Half $joined $place[0] $place[1]).TextRange.Text = "half$($place[1])"
	}
	$divided = $shapes.Item('divided').Table
	$divided.Cells(1, 1, 2, 2).Merge()
	$whole = $divided.Cells() | Where-Object { $_.Width -eq 2 }
	$whole.Diagonal = 1
	(Get-Half $divided 1 1).TextRange.Text = 'half'
	foreach ($name in 'member', 'stretched') {
		$shape = $shapes.AddShape(1, $shapes.Item($name).Left + 220, $shapes.Item($name).Top + 20, 40, 40)
		$shape.Name = "$name-box"
	}
	$box = $shapes.AddTextbox(1, 30, 450, 300, 30)
	$box.Name = 'links'
	$box.TextFrame.TextRange.Text = 'abcdefghijklmnopqrstuvwxyz'
	foreach ($link in @(3, 3, 'a'), @(9, 2, 'b'), @(14, 5, 'c')) { $null = $box.TextFrame.TextRange.Hyperlinks.Add($box.TextFrame.TextRange.Characters($link[0], $link[1]), "http://$($link[2]).example/") }
	$document.SaveAs((Join-Work 'tables.pub'), 1)

	$joined.Cells(1, 1, 1, 2).Merge()
	$null = ($divided.Cells() | Where-Object { $_.Width -eq 2 } | Select-Object -First 1).Split()
	$shapes.Item('turned').Rotation = 30
	$null = $shapes.Item('turned').Table.Rows.Add()
	$shapes.Item('flipped').Flip(0)
	$shapes.Range(@('member', 'member-box')).Group().Rotation = 90
	$group = $shapes.Range(@('stretched', 'stretched-box')).Group()
	$group.Width = 208; $group.Height = 180
	$null = $group.Ungroup()
	$null = $box.TextFrame.TextRange.Hyperlinks.Add($box.TextFrame.TextRange.Characters(8, 5), 'http://d.example/')
	$document.SaveAs((Join-Work 'tables-changed.pub'), 1)
	$document.Close()
	'tables.pub', 'tables-changed.pub'
}
function New-Design($app) {
	$document = $app.NewDocument()
	$group = $document.Pages(1).Shapes.AddGroupWizard(35, 50, 50)
	$group.Name = 'calendar'
	$document.SaveAs((Join-Work 'design.pub'), 1)
	$document.Close()
	'design.pub'
}
function New-Web($app) {
	$source = Join-Work 'web-source.pub'
	node (Join-Path $PSScriptRoot 'build-web-source.mjs') (Resolve-Path $Library).Path $source
	$document = $app.Open($source, $false, $false)
	$document.SaveAs((Join-Work 'web.pub'), 1)
	$document.Close()
	'web.pub'
}
function New-Fit($app) {
	$source = Join-Work 'fit-source.pub'
	node (Join-Path $PSScriptRoot 'build-fit-source.mjs') (Resolve-Path $Library).Path $source
	$document = $app.Open($source, $false, $false)
	$said = [ordered]@{}
	foreach ($shape in $document.Pages(1).Shapes) {
		if ($shape.HasTable) {
			$said[$shape.Name] = [ordered]@{ rows = @($shape.Table.Rows | ForEach-Object { [math]::Round($_.Height, 2) }) }
		} else {
			$range = $shape.TextFrame.TextRange
			$sizes = foreach ($at in 1..$range.Length) { [math]::Round($range.Characters($at, 1).Font.Size, 1) }
			$said[$shape.Name] = [ordered]@{ fit = $shape.TextFrame.AutoFitText; sizes = @($sizes | Select-Object -Unique); lines = $range.LinesCount; overflows = [bool]$shape.TextFrame.Overflowing }
		}
	}
	[IO.File]::WriteAllText((Join-Work 'fitted.expected.json'), (($said | ConvertTo-Json -Depth 4) -replace "`r`n", "`n") + "`n", $utf8)
	$document.SaveAs((Join-Work 'fitted.pub'), 1)
	$document.Close()
	'fitted.pub', 'fitted.expected.json'
}

$app = New-Object -ComObject Publisher.Application
$app.AutomationSecurity = 3
$names = @()
try {
	if ($Only -contains 'effects') { $names += New-Effects $app }
	if ($Only -contains 'old-forms') { $names += New-OldForms $app }
	if ($Only -contains 'merge') { $names += New-Merge $app }
	if ($Only -contains 'tables') { $names += New-Tables $app }
	if ($Only -contains 'web') { $names += New-Web $app }
	if ($Only -contains 'design') { $names += New-Design $app }
	if ($Only -contains 'fit') { $names += New-Fit $app }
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
