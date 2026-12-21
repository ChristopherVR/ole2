# Regenerates the password-protected fixtures with desktop Office 16 (COM automation):
#   pwsh -File test/fixtures/protected/generate-protected-fixtures.ps1 -App Excel   (or Word, PowerPoint)
# The password is a throwaway test value: Test-Pass-1. Office 16 can only create RC4 CryptoAPI;
# the script also reports what happens when the older schemes are requested.
# Excel records the temporary folder of the account in the unencrypted VBA cache; the script
# overwrites the account name there with a neutral one of the same length.
param([Parameter(Mandatory)][ValidateSet('Excel','Word','PowerPoint')][string]$App,[string]$OutputFolder=$PSScriptRoot)
$ErrorActionPreference='Stop'
$password='Test-Pass-1'
$fixtures=Split-Path $PSScriptRoot
$office=New-Object -ComObject "$App.Application"
$document=$null
$target=$null
function New-Target($name){$path=Join-Path $OutputFolder $name;if(Test-Path $path){Remove-Item $path};$script:target=$path;$path}
function Test-Schemes($document){
	foreach($scheme in 'OfficeXor','OfficeStandard'){
		try{$document.SetPasswordEncryptionOptions($scheme,$scheme,40,$false);"$scheme requested; provider is now '$($document.PasswordEncryptionProvider)'"}
		catch{"$scheme refused: $($_.Exception.Message)"}
	}
}
try{
	if($App -eq 'PowerPoint'){$office.DisplayAlerts=1}else{$office.Visible=$false;$office.DisplayAlerts=$(if($App -eq 'Word'){0}else{$false})}
	$office.AutomationSecurity=3
	switch($App){
		'Excel'{
			# Pivot cache, embedded workbook and ActiveX control: the parts stored outside the workbook stream.
			$document=$office.Workbooks.Add(-4167)
			$document.RemovePersonalInformation=$true
			$sheet=$document.Worksheets.Item(1);$sheet.Name='Data'
			$row=1
			foreach($line in 'Region|Amount','North|10','South|20','East|30'){$cells=$line -split '\|';$sheet.Range("A$row").Value2=$cells[0];if($row -eq 1){$sheet.Range("B$row").Value2=$cells[1]}else{$sheet.Range("B$row").Value2=[double]$cells[1]};$row++}
			$sheet.Range('A6').Formula='=SUM(B2:B4)'
			[void]$sheet.Range('A1').AddComment('Protected comment')
			$pivot=$document.PivotCaches().Create(1,$sheet.Range('A1:B4')).CreatePivotTable($sheet.Range('E1'),'Totals')
			$pivot.PivotFields('Region').Orientation=1;[void]$pivot.AddDataField($pivot.PivotFields('Amount'))
			[void]$sheet.OLEObjects().Add([Type]::Missing,(Join-Path $fixtures 'xls/workbook-cell-types.xls'),$false,$false)
			[void]$sheet.OLEObjects().Add('Forms.CheckBox.1')
			$second=$document.Worksheets.Add([Type]::Missing,$sheet);$second.Name='Long'
			for($i=1;$i -le 120;$i++){$second.Range("A$i").Value2="Row $i of a sheet that spans several cipher blocks"}
			$document.Password=$password
			Test-Schemes $document
			$document.SaveAs((New-Target 'protected.xls'),56,$password)
		}
		'Word'{
			$document=$office.Documents.Open((Join-Path $fixtures 'doc/objects.doc'),$false,$true,$false)
			$document.RemovePersonalInformation=$true
			$document.Password=$password
			Test-Schemes $document
			$document.SaveAs2([string](New-Target 'protected.doc'),0)
		}
		'PowerPoint'{
			$document=$office.Presentations.Open((Join-Path $fixtures 'ppt/editing.ppt'),-1,0,0)
			$document.RemovePersonalInformation=-1
			$document.Password=$password
			Test-Schemes $document
			$document.SaveAs((New-Target 'protected.ppt'),1)
		}
	}
	"saved; provider '$($document.PasswordEncryptionProvider)', algorithm '$($document.PasswordEncryptionAlgorithm)', key $($document.PasswordEncryptionKeyLength)"
}finally{
	if($document){if($App -eq 'Excel'){$document.Close($false)}elseif($App -eq 'Word'){$document.Close(0)}else{$document.Close()}}
	# PowerPoint is single-instance: leave it running when someone else has a file open.
	if($App -eq 'Word'){$office.Quit(0)}elseif($App -ne 'PowerPoint' -or $office.Presentations.Count -eq 0){$office.Quit()}
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($office)
}
$bytes=[IO.File]::ReadAllBytes($target)
$text=[Text.Encoding]::Latin1.GetString($bytes)
# The compressed dir stream can hold the first letter elsewhere, so also match without it.
$names=@($env:USERNAME;($env:TEMP -split '\\')[2])|ForEach-Object{$_;$_.Substring(1)}|Select-Object -Unique
foreach($name in $names){
	foreach($encoding in [Text.Encoding]::Unicode,[Text.Encoding]::Latin1){
		$pattern=[Text.Encoding]::Latin1.GetString($encoding.GetBytes($name))
		$neutral=[Text.Encoding]::Latin1.GetString($encoding.GetBytes('X'*$name.Length))
		$text=$text.Replace($pattern,$neutral,[StringComparison]::OrdinalIgnoreCase)
	}
}
[IO.File]::WriteAllBytes($target,[Text.Encoding]::Latin1.GetBytes($text))
