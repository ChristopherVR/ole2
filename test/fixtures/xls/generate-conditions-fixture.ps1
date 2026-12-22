param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-conditions-fixture.ps1
# Conditional formats of Excel 2007 and later, one kind for each column.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
[void][IO.Directory]::CreateDirectory($out)
$app=$null;$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add();$book.CheckCompatibility=$false
    $s=$book.Worksheets.Item(1);$s.Name='Rules'
    foreach($r in 1..10){foreach($c in 1..13){$s.Cells.Item($r,$c).Value2=(($r*7+$c*3)%11)+0.5}}
    function Rules([int]$column){return ,$s.Range($s.Cells.Item(1,$column),$s.Cells.Item(10,$column)).FormatConditions}
    $x=(Rules 1).AddColorScale(2)
    $x=(Rules 2).AddColorScale(3)
    $p=$x.ColorScaleCriteria.Item(1);$p.Type=0;$p.Value=2;$p.FormatColor.Color=0x0000FF
    $p=$x.ColorScaleCriteria.Item(2);$p.Type=5;$p.Value=40;$p.FormatColor.ThemeColor=5;$p.FormatColor.TintAndShade=0.4
    $p=$x.ColorScaleCriteria.Item(3);$p.Type=4;$p.Value='=$A$1*2'
    $x=(Rules 3).AddDatabar();$x.BarColor.Color=0x336699
    $x=(Rules 4).AddDatabar();$x.ShowValue=$false;$x.MinPoint.Modify(0,3);$x.MaxPoint.Modify(3,90);$x.PercentMin=5;$x.PercentMax=80
    $x=(Rules 5).AddIconSetCondition()
    $x=(Rules 6).AddIconSetCondition();$x.IconSet=$book.IconSets.Item(17);$x.ReverseOrder=$true;$x.ShowIconOnly=$true
    $p=$x.IconCriteria.Item(2);$p.Type=0;$p.Value=3;$p.Operator=5
    $x=(Rules 7).AddTop10();$x.Rank=3;$x.Interior.Color=0x00FFFF
    $x=(Rules 8).AddTop10();$x.Rank=20;$x.Percent=$true;$x.TopBottom=0;$x.Font.Bold=$true
    $x=(Rules 9).AddAboveAverage();$x.AboveBelow=0;$x.Interior.Color=0xFF00FF
    $x=(Rules 10).AddUniqueValues();$x.DupeUnique=1;$x.Font.Color=0x123456
    $x=(Rules 11).Add(1,5,'=3');$x.NumberFormat='"x" 0.000';$x.Font.Bold=$true
    $x=(Rules 12).Add(1,5,'=3');$x.NumberFormat='0.00%'
    $x=(Rules 13).AddColorScale(2);$x=(Rules 13).Add(1,5,'=3');$x.Interior.Color=255
    $book.RemovePersonalInformation=$true
    $book.SaveAs((Join-Path $out 'workbook-conditions.xls'),56)
    Write-Output (Join-Path $out 'workbook-conditions.xls')
} finally {
    try{if($null -ne $book){$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}}finally{
        if($null -ne $app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
    }
}
