param([Parameter(Mandatory)][string]$Source,[string]$OutputDirectory=$PSScriptRoot)
# Second step of generate-biff5-parts-fixture.mjs, which makes the source.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$app=$null;$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Open([IO.Path]::GetFullPath($Source),0);$book.CheckCompatibility=$false
    $m=[Type]::Missing
    [void]$book.Worksheets.Item('Total').Range('A1').Consolidate([object[]]('One!R1C1:R3C2','Area'),-4157,$true,$true,$false)
    $s=$book.Worksheets.Item('One')
    [void]$s.Range('A2:B3').Sort($s.Range('B2'),2,$s.Range('A2'),$m,1,$m,1,2,1,$false,1)
    $book.RemovePersonalInformation=$true
    $book.SaveAs((Join-Path $out 'workbook-biff5-parts.xls'),39)
    Write-Output (Join-Path $out 'workbook-biff5-parts.xls')
} finally {
    try{if($null -ne $book){$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}}finally{
        if($null -ne $app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
    }
}
