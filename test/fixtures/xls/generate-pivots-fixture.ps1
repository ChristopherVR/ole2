param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-pivots-fixture.ps1
# Pivot tables on a range and on a defined name.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
[void][IO.Directory]::CreateDirectory($out)
$app=$null;$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add();$book.CheckCompatibility=$false
    while($book.Worksheets.Count -lt 3){[void]$book.Worksheets.Add([Type]::Missing,$book.Worksheets.Item($book.Worksheets.Count))}
    $data=$book.Worksheets.Item(1);$data.Name='Data'
    $row=1
    foreach($line in 'Region,Item,Units,Price','North,Tea,1,1.5','South,Milk,2,3','East,Tea,3,4.5','North,Milk,4,6','West,Tea,100,5','North,Rice,200,7'){
        $col=1;foreach($text in $line.Split(',')){$data.Cells.Item($row,$col).Formula=$text;$col++};$row++
    }
    [void]$book.Names.Add('Src','=Data!$A$1:$D$5')
    # The last two rows are not part of either source.
    $t=$book.PivotCaches().Create(1,'Data!R1C1:R5C4',1).CreatePivotTable("'$($book.Worksheets.Item(2).Name)'!R3C1",'Sales',$true,1)
    $t.PivotFields('Region').Orientation=1;$t.PivotFields('Item').Orientation=2;$t.PivotFields('Region').Caption='Area'
    [void]$t.AddDataField($t.PivotFields('Units'),'Sum of Units',-4157);[void]$t.AddDataField($t.PivotFields('Price'),'Avg',-4106)
    $t=$book.PivotCaches().Create(1,'Src',1).CreatePivotTable("'$($book.Worksheets.Item(3).Name)'!R5C1",'ByName',$true,1)
    $t.PivotFields('Item').Orientation=1;$t.PivotFields('Region').Orientation=3
    [void]$t.AddDataField($t.PivotFields('Units'),'N',-4112)
    $book.Worksheets.Item(2).Name='Pivot';$book.Worksheets.Item(3).Name='Named'
    $book.RemovePersonalInformation=$true
    $book.SaveAs((Join-Path $out 'workbook-pivots.xls'),56)
    Write-Output (Join-Path $out 'workbook-pivots.xls')
} finally {
    try{if($null -ne $book){$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}}finally{
        if($null -ne $app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
    }
}
