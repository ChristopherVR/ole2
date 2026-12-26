<#
.SYNOPSIS
Makes text-kinds.pub: shapes in texts, phonetic guides, horizontal text in vertical text and links to pages.

.DESCRIPTION
Publisher must not be running, unless the caller passes its own instance.
#>
param(
	[string]$OutputDirectory = $PSScriptRoot,
	[string]$WorkDirectory = (Join-Path $env:PUBLIC "ole2-pub-fixtures/kinds-$([guid]::NewGuid().ToString('N'))"),
	$Application
)
$ErrorActionPreference = 'Stop'
if (-not $Application -and (Get-Process MSPUB -ErrorAction SilentlyContinue)) { throw 'Close Publisher first.' }
New-Item -ItemType Directory -Force $WorkDirectory | Out-Null
$app = $Application ? $Application : (New-Object -ComObject Publisher.Application)
try {
	$document = $app.NewDocument()
	$null = $document.Pages.Add(2, 1)
	$page = $document.Pages(1)
	$top = 40
	function Add-Text($name, $text) {
		$box = $page.Shapes.AddTextbox(1, 50, $script:top, 300, 60)
		$script:top += 70
		$box.Name = $name
		$box.TextFrame.TextRange.Text = $text
		return $box.TextFrame.TextRange
	}
	function Move-Into($range, $at, $name, $text) {
		$shape = $text ? $page.Shapes.AddTextbox(1, 400, 50, 60, 20) : $page.Shapes.AddShape(1, 400, 50, 30, 20)
		if ($text) { $shape.TextFrame.TextRange.Text = $text }
		$shape.Name = $name
		$shape.MoveIntoTextFlow($range.Characters($at, 1))
	}
	$range = Add-Text 'one' 'aa bbb cc'
	Move-Into $range 4 'single' ''
	$range = Add-Text 'two' 'aa bbb cc'
	Move-Into $range 4 'right' ''
	Move-Into $range 8 'left' 'inner'
	$range.InlineShapes.Item(1).InlineAlignment = 2
	$range.InlineShapes.Item(2).InlineAlignment = 1
	$range = Add-Text 'guides' 'aa bbb cc ddd'
	$null = $range.Fields.AddPhoneticGuide($range.Characters(11, 3), 'uvw', 4, 20.5, 'Arial', 8.5)
	$null = $range.Fields.AddPhoneticGuide($range.Characters(4, 3), 'xyz', 0, 10, 'Arial', 5)
	$range = Add-Text 'digits' 'aa bbb cc'
	$null = $range.Fields.AddHorizontalInVertical($range.Characters(4, 3), '12')
	foreach ($link in @('first', 3), @('last', 4), @('next', 5), @('previous', 6)) {
		$range = Add-Text $link[0] 'aa link bb'
		$part = $range.Characters(4, 4)
		$null = $part.Hyperlinks.Add($part, '', $link[1])
	}
	$range = Add-Text 'mail' 'aa link bb'
	$part = $range.Characters(4, 4)
	$null = $part.Hyperlinks.Add($part, 'mailto:a@example.com', 1)
	$table = $page.Shapes.AddTable(2, 2, 50, 680, 300, 60)
	$table.Name = 'table'
	$range = $table.Table.Rows(1).Cells(2).TextRange
	$range.Text = 'aa bbb'
	Move-Into $range 4 'cell' ''
	$document.SaveAs((Join-Path $WorkDirectory 'text-kinds.pub'), 1)
	$document.Close()
	Copy-Item (Join-Path $WorkDirectory 'text-kinds.pub') $OutputDirectory
}
finally {
	if (-not $Application) { $app.Quit() }
	Remove-Item -Recurse -Force $WorkDirectory -Confirm:$false
}
