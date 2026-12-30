# Makes toc-kerning.doc with Word 16: a table of contents whose three levels kern by the feature of their font (Times New
# Roman), by the older table of pairs (Garamond) and not at all, for the text is too small (Calibri). No Word setting is changed.
# usage: powershell -File generate-toc-kerning-fixture.ps1 -Dir <folder>
param([string]$Dir = $PSScriptRoot)
$word = New-Object -ComObject Word.Application
try {
	$word.DisplayAlerts = 0
	$d = $word.Documents.Add(); $d.SetCompatibilityMode(11); $d.Styles.Item(-1).Font.Name = 'Arial'; $d.Styles.Item(-1).Font.Kerning = 0
	$numbers = @('11.', 'AV-1', 'T.1', 'Part A'), @('V-A', 'AV.', 'Teil 1', 'T.1'), @('AV.', 'T.1', '11.', 'Yo')
	$d.Content.Text = ((1..12 | ForEach-Object { "Head $_" }) -join "`r") + "`rend"
	$i = 0
	foreach ($level in 1..3) {
		$toc = $d.Styles.Item(-19 - $level); $toc.ParagraphFormat.LeftIndent = 0; $toc.ParagraphFormat.FirstLineIndent = 0
		$toc.Font.Name = [string]('Times New Roman', 'Garamond', 'Calibri')[$level - 1]; $toc.Font.Size = 20; $toc.Font.Kerning = [single](1, 20, 20.5)[$level - 1]
		foreach ($number in $numbers[$level - 1]) {
			$r = $d.Paragraphs.Item(++$i).Range; $r.Style = -1 - $level
			$list = $d.ListTemplates.Add($false); $l = $list.ListLevels.Item(1); $l.NumberStyle = 255; $l.NumberFormat = [string]$number; $l.TrailingCharacter = 0
			$r.ListFormat.ApplyListTemplate($list, $false)
		}
	}
	4..9 | ForEach-Object { $d.Styles.Item(-19 - $_).ParagraphFormat.LeftIndent = 0 }
	$d.Content.InsertParagraphAfter(); [void]$d.Fields.Add($d.Range($d.Content.End - 1, $d.Content.End - 1), -1, 'TOC \o "1-3"', $false)
	$d.RemovePersonalInformation = $true; $d.EmbedTrueTypeFonts = $false
	$d.SaveAs2([ref]"$Dir\toc-kerning.doc", [ref]0); $d.Close([ref]0)
} finally { $word.Quit([ref]0) }
