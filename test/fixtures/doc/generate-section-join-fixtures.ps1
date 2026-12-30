# Makes section-join-source.doc with Word 16, six sections with headers and footers of all kinds, and section-join-result.doc,
# from which Word's user has deleted the breaks after sections 1, 3 and 5. No Word setting is changed.
# usage: powershell -File generate-section-join-fixtures.ps1 -Dir <folder>
param([string]$Dir = $PSScriptRoot)
$word = New-Object -ComObject Word.Application
try {
	$word.DisplayAlerts = 0
	$d = $word.Documents.Add(); $d.SetCompatibilityMode(11); $d.Styles.Item(-1).Font.Name = 'Arial'; $d.Styles.Item(-1).Font.Kerning = 0
	$d.Content.Text = (1..6 | ForEach-Object { "text $_" }) -join "`r"
	6..2 | ForEach-Object { $at = $d.Paragraphs.Item($_).Range.Start; $d.Range($at, $at).InsertBreak(2) }
	$d.PageSetup.OddAndEvenPagesHeaderFooter = -1
	1, 2, 5 | ForEach-Object { $d.Sections.Item($_).PageSetup.DifferentFirstPageHeaderFooter = -1 }
	# From the last section on, so that no text is copied to the next one. 1: main, 2: first page, 3: even pages.
	function Slot([int]$section, [string]$kind, [int]$which, [string]$text) {
		$s = $d.Sections.Item($section); $h = if ($kind -eq 'header') { $s.Headers.Item($which) } else { $s.Footers.Item($which) }
		if ($section -gt 1) { $h.LinkToPrevious = $false }
		$h.Range.Text = $text; $script:slot = $h
	}
	Slot 6 footer 3 ''
	Slot 5 header 1 'five'; Slot 5 footer 2 'five first'
	Slot 3 header 3 'three even'; [void]$slot.Shapes.AddShape(1, 20, 20, 10, 10, $slot.Range); Slot 3 footer 1 'three'
	Slot 2 header 1 'two'
	Slot 1 header 1 'one'; [void]$d.Bookmarks.Add('in_header', $slot.Range)
	Slot 1 footer 1 'one '; $r = $slot.Range; $r.Collapse(1); [void]$d.Fields.Add($r, 33)
	Slot 1 header 2 'one first'; $box = $slot.Shapes.AddTextbox(1, 20, 20, 60, 30, $slot.Range); $box.TextFrame.TextRange.Text = 'box'
	$d.RemovePersonalInformation = $true; $d.EmbedTrueTypeFonts = $false
	$d.SaveAs2([ref]"$Dir\section-join-source.doc", [ref]0)
	5, 3, 1 | ForEach-Object { $end = $d.Sections.Item($_).Range.End; [void]$d.Range($end - 1, $end).Delete() }
	$d.SaveAs2([ref]"$Dir\section-join-result.doc", [ref]0); $d.Close([ref]0)
} finally { $word.Quit([ref]0) }
