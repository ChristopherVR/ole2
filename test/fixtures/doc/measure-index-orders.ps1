# Measures how Word 16 sorts and heads the entries of index-orders.json in each of its languages (INDEX \h "A" \z <language>),
# and writes the order and the headings back. The language is an option of the field: no Word setting is changed.
# usage: powershell -File measure-index-orders.ps1 [-Dir <folder of index-orders.json>]
param([string]$Dir = $PSScriptRoot)
$path = "$Dir\index-orders.json"
$text = [IO.File]::ReadAllText($path)
$entries = [Collections.Generic.List[string]]((ConvertFrom-Json $text).entries)
$languages = [regex]::Matches($text, '"(\d+)": \{') | ForEach-Object { $_.Groups[1].Value }
$digits = '0123456789abcdefghijklmnopqrstuvwxyz'
$rtf = [IO.Path]::GetTempFileName() + '.rtf'
$fields = $entries | ForEach-Object { '{\field\flddirty{\*\fldinst{XE "' + (-join ($_.ToCharArray() | ForEach-Object { '\u' + [int][int16]("0x{0:x4}" -f [int]$_) + '?' })) + '"}}{\fldrslt}}' }
[IO.File]::WriteAllText($rtf, "{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\pard\plain $($fields -join "`n")\par}")
$word = New-Object -ComObject Word.Application
try {
	$word.DisplayAlerts = 0
	$document = $word.Documents.Open($rtf, $false, $true, $false)
	$results = foreach ($language in $languages) {
		$end = $document.Content.End - 1
		$field = $document.Fields.Add($document.Range($end, $end), -1, "INDEX \h `"A`" \z `"$language`"", $false)
		$order = ''; $headings = @()
		foreach ($line in $field.Result.Text.Split("`r")) {
			if ($line -cmatch '^(.+), \d+$') { $at = $entries.IndexOf($Matches[1]); $order += $digits[[Math]::Floor($at / 36)] + '' + $digits[$at % 36] } elseif ($line) { $headings += $line }
		}
		[void]$field.Delete()
		if ($order.Length -ne 2 * $entries.Count) { throw "language ${language}: $($order.Length / 2) entries" }
		"`t`t`"$language`": {`n`t`t`t`"order`": `"$order`",`n`t`t`t`"headings`": `"$(($headings -join '|').Replace('\', '\\').Replace('"', '\"'))`"`n`t`t}"
	}
	[IO.File]::WriteAllText($path, ($text.Substring(0, $text.IndexOf('"languages": {')) + "`"languages`": {`n$($results -join ",`n")`n`t}`n}`n"))
	$document.Close([ref]0)
} finally {
	$word.Quit([ref]0)
	Remove-Item -LiteralPath $rtf
}
