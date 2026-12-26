# Regenerates the encrypted Office Open XML fixtures with desktop Office 16 (COM automation):
#   pwsh -STA -File test/fixtures/protected/generate-protected-ooxml-fixtures.ps1 -App Excel   (or Word, PowerPoint)
# The password is a throwaway test value: Test-Pass-1. With -WritePassword the file is saved to
# -OutputFolder with a password to modify only, to see which files Office encrypts on its own.
# Office 16 writes standard encryption only when it saves a workbook that already has it. For that
# fixture, encrypt protected.xlsx with this package ({ scheme: 'standard' }, same password) and run
# the script with -App Excel -StandardSource <that file>.
param([Parameter(Mandatory)][ValidateSet('Excel','Word','PowerPoint')][string]$App,[string]$OutputFolder=$PSScriptRoot,[switch]$WritePassword,[string]$StandardSource)
$ErrorActionPreference='Stop'
$password='Test-Pass-1'
if($App -eq 'PowerPoint' -and (Get-Process POWERPNT -ErrorAction SilentlyContinue)){throw 'PowerPoint is in use'}
$office=New-Object -ComObject "$App.Application"
$document=$null
function New-Target($name){$path=Join-Path $OutputFolder $name;if(Test-Path $path){Remove-Item $path};$path}
$prefix=if($WritePassword){'write'}else{'protected'}
try{
	if($App -eq 'PowerPoint'){$office.DisplayAlerts=1}else{$office.Visible=$false;$office.DisplayAlerts=$(if($App -eq 'Word'){0}else{$false})}
	$office.AutomationSecurity=3
	switch($App){
		'Excel'{
			if($StandardSource){
				$document=$office.Workbooks.Open((Resolve-Path $StandardSource).Path,0,$false,[Type]::Missing,$password)
				$document.Worksheets.Item(1).Range('A2').Value2='Saved again'
				$document.SaveAs((New-Target 'protected-standard.xlsx'),51,$password)
				break
			}
			$document=$office.Workbooks.Add(-4167)
			$document.RemovePersonalInformation=$true
			$sheet=$document.Worksheets.Item(1);$sheet.Range('A1').Value2='Protected cell'
			if($WritePassword){$document.SaveAs((New-Target "$prefix.xlsx"),51,[Type]::Missing,$password)}
			else{$document.SaveAs((New-Target "$prefix.xlsx"),51,$password)}
		}
		'Word'{
			$document=$office.Documents.Add()
			$document.RemovePersonalInformation=$true
			$document.Range().Text='Protected paragraph'
			if($WritePassword){$document.WritePassword=$password}else{$document.Password=$password}
			$document.SaveAs2([string](New-Target "$prefix.docx"),12)
		}
		'PowerPoint'{
			$document=$office.Presentations.Add(0)
			$document.RemovePersonalInformation=-1
			$slide=$document.Slides.Add(1,11);$slide.Shapes.Item(1).TextFrame.TextRange.Text='Protected slide'
			if($WritePassword){$document.WritePassword=$password}else{$document.Password=$password}
			$document.SaveAs((New-Target "$prefix.pptx"),24)
		}
	}
	"saved $prefix with $($office.Name) $($office.Version)"
}finally{
	if($document){if($App -eq 'Excel'){$document.Close($false)}elseif($App -eq 'Word'){$document.Close(0)}else{$document.Close()}}
	if($App -eq 'Word'){$office.Quit(0)}elseif($App -ne 'PowerPoint' -or $office.Presentations.Count -eq 0){$office.Quit()}
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($office)
}
