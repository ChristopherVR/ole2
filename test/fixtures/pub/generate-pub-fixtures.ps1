<#
.SYNOPSIS
Creates the Publisher fixtures with Publisher itself, through COM.

.DESCRIPTION
One publication is built and saved in the current format and as Publisher 98 and
2000. publication.expected.json holds what Publisher reports for it, so tests
compare the reader with Publisher and not with itself.

The script refuses to run while Publisher is open: a COM client could then end up
in the open instance. It never quits Publisher; the instance it started ends when
the script releases it. Publisher stores the path a file was saved under, so files
are first saved in a neutral directory.
#>
param(
	[string]$OutputDirectory = $PSScriptRoot,
	[string]$WorkDirectory = (Join-Path $env:PUBLIC 'ole2-pub-fixtures')
)
$ErrorActionPreference = 'Stop'
if (Get-Process MSPUB -ErrorAction SilentlyContinue) { throw 'Close Publisher first.' }
New-Item -ItemType Directory -Force $WorkDirectory | Out-Null

function Get-Color([int]$Red, [int]$Green, [int]$Blue) { $Red -bor ($Green -shl 8) -bor ($Blue -shl 16) }
function New-Png([string]$Path, [string]$Color) {
	Add-Type -AssemblyName System.Drawing
	$bitmap = [System.Drawing.Bitmap]::new(24, 16)
	$graphics = [System.Drawing.Graphics]::FromImage($bitmap)
	$graphics.Clear([System.Drawing.Color]::FromName($Color))
	$graphics.Dispose()
	$bitmap.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
	$bitmap.Dispose()
}
function Get-Shape($Shape) {
	$value = [ordered]@{
		id = $Shape.ID; type = [int]$Shape.Type; x = $Shape.Left; y = $Shape.Top; width = $Shape.Width; height = $Shape.Height; rotation = $Shape.Rotation
	}
	if ($Shape.Type -eq 6) {
		$value.children = @(foreach ($child in $Shape.GroupItems) { Get-Shape $child })
	} elseif ($Shape.Type -eq 18) {
		$table = $Shape.Table
		$value.columnWidths = @(foreach ($column in $table.Columns) { $column.Width })
		$value.rowHeights = @(foreach ($row in $table.Rows) { $row.Height })
		$value.cells = @(foreach ($row in $table.Rows) { foreach ($cell in $row.Cells) {
			[ordered]@{ row = $cell.Row - 1; column = $cell.Column - 1; text = $cell.TextRange.Text; fill = $cell.Fill.ForeColor.RGB; borderBottom = $cell.BorderBottom.Weight }
		} })
	} else {
		if ($Shape.Type -ne 9) { $value.fillVisible = [bool]$Shape.Fill.Visible; $value.fillColor = $Shape.Fill.ForeColor.RGB }
		$value.lineVisible = [bool]$Shape.Line.Visible
		if ($Shape.Line.Visible) { $value.lineWeight = $Shape.Line.Weight; $value.lineColor = $Shape.Line.ForeColor.RGB }
		if ($Shape.HasTextFrame -and $Shape.Type -eq 17) { $value.text = $Shape.TextFrame.Story.TextRange.Text }
	}
	$value
}
function Get-Words($Range) {
	$end = $Range.Start + $Range.Length
	for ($index = 1; ; $index++) {
		$word = $Range.Words($index, 1); $font = $word.Font
		[ordered]@{
			start = $word.Start; length = $word.Length; font = $font.Name; size = $font.Size; bold = [bool]$font.Bold; italic = [bool]$font.Italic
			underline = [int]$font.Underline; color = $font.Color.RGB
		}
		if ($word.Start + $word.Length -ge $end) { break }
	}
}
function Get-Paragraphs($Range) {
	foreach ($index in 1..($Range.Text.TrimEnd("`r").Split("`r").Count)) {
		$format = $Range.Paragraphs($index, 1).ParagraphFormat
		[ordered]@{
			alignment = [int]$format.Alignment; firstLine = $format.FirstLineIndent; left = $format.LeftIndent; right = $format.RightIndent
			before = $format.SpaceBefore; after = $format.SpaceAfter; lineSpacing = $format.LineSpacing; rule = [int]$format.LineSpacingRule
			style = $format.TextStyle; list = [int]$format.ListType; tabs = $format.Tabs.Count
		}
	}
}

$red = Join-Path $WorkDirectory 'red.png'
New-Png $red 'Red'
$app = New-Object -ComObject Publisher.Application
$document = $app.NewDocument()
try {
	$document.PageSetup.PageWidth = 500
	$document.PageSetup.PageHeight = 700
	$null = $document.Pages.Add(2, 1)
	$null = $document.MasterPages.Add($false, 'B', 'Second master')
	$document.Pages(2).Name = 'Details'
	$document.Pages(3).Master = $document.MasterPages(2)
	$document.Pages(2).IgnoreMaster = $true
	$mark = $document.MasterPages(1).Shapes.AddTextbox(1, 200, 660, 100, 20)
	$mark.TextFrame.TextRange.Text = 'Every page'

	$shapes = $document.Pages(1).Shapes
	$body = $shapes.AddTextbox(1, 40, 40, 300, 200)
	$range = $body.TextFrame.TextRange
	$range.Text = "Quarterly report`rPlain bold italic coloured text`rA centred line`rFirst item`rNumbered item`rName`tValue`rVisit our site"
	$range.Paragraphs(1, 1).ParagraphFormat.TextStyle = 'Heading 1'
	$line = $range.Paragraphs(2, 1)
	$line.Words(2, 1).Font.Bold = -1
	$line.Words(3, 1).Font.Italic = -1
	$line.Words(4, 1).Font.Color.RGB = Get-Color 192 32 16
	$line.Words(4, 1).Font.Size = 16
	$line.Words(4, 1).Font.Name = 'Arial'
	$line.Words(4, 1).Font.Underline = 1
	$format = $range.Paragraphs(3, 1).ParagraphFormat
	$format.Alignment = 1
	$format.SpaceBefore = 6
	$format.SpaceAfter = 9
	$format.LineSpacingRule = 4
	$format.LineSpacing = 20
	$format.RightIndent = 12
	$range.Paragraphs(4, 1).ParagraphFormat.SetListType(23, [string][char]0x2022)
	$range.Paragraphs(5, 1).ParagraphFormat.SetListType(0)
	$null = $range.Paragraphs(6, 1).ParagraphFormat.Tabs.Add(120, 0, 1)
	$last = $range.Paragraphs(7, 1)
	$null = $document.Pages(1).Shapes(1).TextFrame.TextRange.Hyperlinks.Add($last.Words(3, 1), 'https://example.com/')

	$ellipse = $shapes.AddShape(9, 360, 40, 100, 60)
	$ellipse.Fill.ForeColor.RGB = Get-Color 16 128 64
	$ellipse.Line.Weight = 3
	$ellipse.Name = 'Badge'
	$ellipse.AlternativeText = 'Green badge'
	$turned = $shapes.AddShape(1, 360, 140, 80, 40)
	$turned.Rotation = 30
	$turned.Line.DashStyle = 4
	$arrow = $shapes.AddLine(360, 230, 460, 260)
	$arrow.Line.EndArrowheadStyle = 2
	$picture = $shapes.AddPicture($red, 0, -1, 360, 280, 96, 64)
	$picture.AlternativeText = 'Red block'
	$grid = $shapes.AddTable(3, 3, 40, 260, 270, 90)
	foreach ($row in 1..3) { foreach ($column in 1..3) { $grid.Table.Rows($row).Cells($column).TextRange.Text = "r${row}c${column}" } }
	$grid.Table.Rows(1).Cells(1).Fill.ForeColor.RGB = Get-Color 255 224 128
	$grid.Table.Rows(2).Cells(2).BorderBottom.Weight = 2
	$grid.Table.Rows(2).Cells(2).BorderBottom.Color.RGB = Get-Color 0 0 255
	$first = $shapes.AddShape(1, 60, 420, 60, 40)
	$second = $shapes.AddShape(9, 150, 440, 50, 50)
	$second.Rotation = 90
	$first.Name = 'Group part 1'
	$second.Name = 'Group part 2'
	$null = $shapes.Range(@('Group part 1', 'Group part 2')).Group()

	$details = $document.Pages(2).Shapes
	$from = $details.AddTextbox(1, 40, 40, 160, 50)
	$to = $details.AddTextbox(1, 240, 40, 160, 200)
	$from.TextFrame.NextLinkedTextFrame = $to.TextFrame
	$from.TextFrame.TextRange.Text = 'This story starts in the first frame and is long enough to continue in the second frame. ' * 3

	$expected = [ordered]@{
		pageSize = @($document.PageSetup.PageWidth, $document.PageSetup.PageHeight)
		pages = @(foreach ($page in $document.Pages) {
			[ordered]@{ id = $page.PageID - 0x2000000; master = $page.Master.PageID - 0x2000000; ignoreMaster = [bool]$page.IgnoreMaster; shapes = @(foreach ($shape in $page.Shapes) { Get-Shape $shape }) }
		})
		masters = @(foreach ($page in $document.MasterPages) { [ordered]@{ id = $page.PageID - 0x2000000; shapes = @(foreach ($shape in $page.Shapes) { Get-Shape $shape }) } })
		words = @(Get-Words $body.TextFrame.Story.TextRange)
		paragraphs = @(Get-Paragraphs $body.TextFrame.Story.TextRange)
	}
	$utf8 = [System.Text.UTF8Encoding]::new($false)
	[System.IO.File]::WriteAllText((Join-Path $WorkDirectory 'publication.expected.json'), (($expected | ConvertTo-Json -Depth 12) -replace "`r`n", "`n") + "`n", $utf8)
	$document.SaveAs((Join-Path $WorkDirectory 'publication.pub'), 1)
	$document.SaveAs((Join-Path $WorkDirectory 'publication-2000.pub'), 3)
	$document.SaveAs((Join-Path $WorkDirectory 'publication-98.pub'), 2)
} finally {
	try { $document.Close() } catch { Write-Verbose 'Publisher already closed the publication.' }
	$null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
	$null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
	[GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
foreach ($name in 'publication.pub', 'publication-2000.pub', 'publication-98.pub', 'publication.expected.json') {
	Copy-Item (Join-Path $WorkDirectory $name) $OutputDirectory
	Get-FileHash (Join-Path $OutputDirectory $name) | Select-Object Hash, Path
}
