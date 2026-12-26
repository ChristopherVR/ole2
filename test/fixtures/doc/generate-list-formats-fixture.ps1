# Makes list-formats.doc and list-formats.json with an installed Word: every number format a list level can have, with the
# numbers Word shows.
param([Parameter(Mandatory)][string]$OutDir)
$values = 0, 1, 2, 5, 14, 15, 16, 21, 29, 38, 47, 48, 55, 99, 100, 101, 110, 305, 999, 1011, 2345, 9999, 10000, 11111, 20020
$formats = @(0..22) + @(24..59)
$languages = 1026, 1027, 1029, 1030, 1031, 1032, 1035, 1036, 1038, 1040, 1041, 1043, 1044, 1045, 1046, 1048, 1049, 1050, 1051, 1053, 1055, 1058, 1060, 1061, 1062, 1063, 1069, 2057, 3082
$level = { param($nfc, $text, $numbers, $more) "{\listlevel\levelnfc$nfc\levelnfcn$nfc\leveljc0\levelfollow2\levelstartat1$more{\leveltext$text;}{\levelnumbers$numbers;}}" }
$lists = ''; $overrides = ''; $body = ''; $ls = 0; $id = 1000
foreach ($nfc in $formats) {
	$id++
	$lists += "{\list\listtemplateid$id" + (& $level $nfc "\'01\'00" "\'01" '') + (& $level 0 "\'03\'00.\'01" "\'01\'03" '\levellegal1') + "\listid$id}"
	foreach ($n in $values) {
		$ls++
		$overrides += "{\listoverride\listid$id\listoverridecount1{\lfolevel\listoverridestartat\levelstartat$n}\ls$ls}"
		$body += "\pard\ls$ls\ilvl0 $nfc $n\par`n"
	}
	$body += "\pard\ls$ls\ilvl1 $nfc legal\par`n"
}
foreach ($language in $languages) {
	foreach ($nfc in 5, 6, 7) {
		$id++; $ls++
		$lists += "{\list\listtemplateid$id" + (& $level $nfc "\'01\'00" "\'01" '') + "\listid$id}"
		$overrides += "{\listoverride\listid$id\listoverridecount0\ls$ls}"
		foreach ($n in 1..14) { $body += "\pard\plain\ls$ls\ilvl0{\lang1033 $nfc $n $language}{\lang$language\par}`n" }
	}
}
$source = [IO.Path]::Combine([IO.Path]::GetTempPath(), "list-formats-$PID.rtf")
[IO.File]::WriteAllText($source, "{\rtf1\ansi\deff0\deflang1033{\fonttbl{\f0 Arial;}}{\stylesheet{\s0 Normal;}}{\*\listtable$lists}{\*\listoverridetable$overrides}$body}")
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
try {
	$d = $word.Documents.Open($source, $false, $true, $false)
	$d.BuiltInDocumentProperties | Out-Null
	$d.SaveAs2([ref]"$OutDir\list-formats.doc", [ref]0)
	$d.Close($false)
	$d = $word.Documents.Open("$OutDir\list-formats.doc", $false, $true, $false)
	$rows = foreach ($p in $d.Paragraphs) { $r = $p.Range; if ($r.Text.Trim()) { , @($r.Text.Trim(), $r.ListFormat.ListString) } }
	$d.Close($false)
	[IO.File]::WriteAllText("$OutDir\list-formats.json", "{`n" + (($rows | ForEach-Object { "$(ConvertTo-Json $_[0]): $(ConvertTo-Json $_[1])" }) -join ",`n") + "`n}`n")
} finally {
	$word.Quit($false)
	Remove-Item $source -ErrorAction SilentlyContinue
}
