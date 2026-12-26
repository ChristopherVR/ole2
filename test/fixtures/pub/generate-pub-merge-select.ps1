<#
.SYNOPSIS
Asks Publisher again for the results in merge-select.expected.json.

.DESCRIPTION
The file holds three lists with the columns Name, Num and D and combinations of filters. Every
list goes into a new database, Publisher filters and sorts it, and the numbers of the records it
shows are written back. It needs the database engine of Office. Publisher must not be running,
unless the caller passes its own instance.
#>
param(
	[string]$Results = (Join-Path $PSScriptRoot 'merge-select.expected.json'),
	[string]$WorkDirectory = (Join-Path $env:PUBLIC "ole2-pub-fixtures/merge-$([guid]::NewGuid().ToString('N'))"),
	$Application
)
$ErrorActionPreference = 'Stop'
if (-not $Application -and (Get-Process MSPUB -ErrorAction SilentlyContinue)) { throw 'Close Publisher first.' }
New-Item -ItemType Directory -Force $WorkDirectory | Out-Null
$comparisons = 'equal', 'notEqual', 'lessThan', 'greaterThan', 'lessThanOrEqual', 'greaterThanOrEqual', 'isBlank', 'isNotBlank', 'contains', 'notContains'
$lists = Get-Content -Raw -Encoding utf8 $Results | ConvertFrom-Json -DateKind String -NoEnumerate
$app = $Application ? $Application : (New-Object -ComObject Publisher.Application)
function Get-Shown($source) {
	$found = @()
	$source.ActiveRecord = -4
	while ($true) {
		$found += $source.DataFields.Item(1).Value
		$before = $source.ActiveRecord
		$source.ActiveRecord = -2
		if ($source.ActiveRecord -eq $before) { return $found -join ',' }
	}
}
function Format-Value($value, $quote) { $value -eq '' ? 'NULL' : "$quote$($value -replace "'", "''")$quote" }
try {
	$number = 0
	foreach ($list in $lists) {
		$file = Join-Path $WorkDirectory "list$((++$number)).mdb"
		$catalog = New-Object -ComObject ADOX.Catalog
		$null = $catalog.Create("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$file;Jet OLEDB:Engine Type=5")
		$connection = $catalog.ActiveConnection
		$null = $connection.Execute('CREATE TABLE T ([Id] INTEGER, [Name] TEXT(40), [Num] DOUBLE, [D] DATETIME)')
		$id = 0
		foreach ($record in $list.records) { $null = $connection.Execute("INSERT INTO T VALUES ($((++$id)), $(Format-Value $record[0] "'"), $(Format-Value $record[1] ''), $(Format-Value $record[2] '#'))") }
		$connection.Close()
		$document = $app.NewDocument()
		$document.MailMerge.OpenDataSource($file, '', 'T', 0, 1)
		$source = $document.MailMerge.DataSource
		foreach ($column in 'Name', 'Num', 'D') { $source.SetSortOrder($column, $true, 'Id', $true, '', $true); $list.sorted.$column = Get-Shown $source }
		$source.SetSortOrder('Num', $false, 'Name', $true, 'Id', $false); $list.sorted.multi = Get-Shown $source
		$source.SetSortOrder('Id', $true, '', $true, '', $true)
		foreach ($case in $list.filtered) {
			while ($source.Filters.Count) { $source.Filters.Delete(1, $true) }
			$count = 0
			foreach ($filter in $case[0]) { $source.Filters.Add($filter[0], $comparisons.IndexOf($filter[1]), $filter[2] -eq 'or' ? 1 : 0, $filter[3], (++$count) -lt $case[0].Count) }
			$case[1] = Get-Shown $source
		}
		$document.Close()
	}
}
finally { if (-not $Application) { $app.Quit() } }
$json = ($lists | ForEach-Object { "{`"records`":$($_.records | ConvertTo-Json -Compress -Depth 5 -EscapeHandling Default),`n`"sorted`":$($_.sorted | ConvertTo-Json -Compress),`n`"filtered`":[`n$(($_.filtered | ForEach-Object { ConvertTo-Json -Compress -Depth 5 -InputObject $_ }) -join ",`n")]}" }) -join ",`n"
[System.IO.File]::WriteAllText($Results, "[`n$json`n]`n")
