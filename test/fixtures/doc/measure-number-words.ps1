# Writes the words Word 16 gives numbers in a language to a text file, one per line. No Word setting is changed:
# the language is that of the text in a temporary RTF file.
# usage: powershell -File measure-number-words.ps1 -Language 1031 -Format CardText -Out words.txt
param([int]$Language, [ValidateSet('CardText', 'OrdText', 'DollarText')][string]$Format, [string]$Out, [double[]]$Numbers = 0..999)
$rtf = [IO.Path]::GetTempFileName() + '.rtf'
$fields = $Numbers | ForEach-Object { "{\field{\*\fldinst{\lang$Language = $($_.ToString([Globalization.CultureInfo]::InvariantCulture)) \\* $Format}}{\fldrslt x}}\par" }
[IO.File]::WriteAllText($rtf, "{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\pard\plain\lang$Language $($fields -join "`n")}")
$word = New-Object -ComObject Word.Application
try {
	$word.DisplayAlerts = 0
	$document = $word.Documents.Open($rtf, $false, $true, $false)
	[void]$document.Fields.Update()
	[IO.File]::WriteAllText($Out, $document.Content.Text.TrimEnd("`r").Replace("`r", "`n"))
	$document.Close([ref]0)
} finally {
	$word.Quit([ref]0)
	Remove-Item -LiteralPath $rtf
}
