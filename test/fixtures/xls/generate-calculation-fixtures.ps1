param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-calculation-fixtures.ps1
# Data tables, and a workbook with "precision as displayed", with the results of Excel.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
[void][IO.Directory]::CreateDirectory($out)
$app=$null;$book=$null;$none=[Type]::Missing
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add();$book.CheckCompatibility=$false
    while($book.Worksheets.Count -lt 2){[void]$book.Worksheets.Add($none,$book.Worksheets.Item(1))}
    $s=$book.Worksheets.Item(1);$s.Name='T';$t=$book.Worksheets.Item(2);$t.Name='Calc'
    function Put([string]$cell,[string]$value){$s.Range($cell).Formula=$value}
    Put 'A1' 3;Put 'A2' 4;Put 'B1' '=A1*A2+Calc!A1'
    $t.Range('A1').Formula='=T!A1^2';$t.Range('A2').Formula='=INDIRECT("T!A1")&"x"'
    # One input from the left column. Its last values are blank and text.
    Put 'D2' 1;Put 'D3' 2.5;Put 'D5' 't';Put 'E1' '=B1';Put 'F1' '=A1+1';Put 'G1' '=Calc!A2'
    [void]$s.Range('D1:G5').Table($none,$s.Range('A1'))
    # One input from the top row.
    Put 'K1' 1;Put 'L1' 2;Put 'M1' 'TRUE';Put 'J2' '=B1';Put 'J3' '=A2*2';Put 'J4' 9
    [void]$s.Range('J1:M5').Table($s.Range('A2'),$none)
    # Both.
    Put 'D10' '=A1*10+A2+Calc!A1*0';Put 'E10' 1;Put 'F10' 2;Put 'D11' 7;Put 'D12' 8
    [void]$s.Range('D10:F12').Table($s.Range('A1'),$s.Range('A2'))
    # On the results of another table, with inputs calculated from the input cell.
    Put 'J10' '=SUM(E11:F12)+A1';Put 'I11' '=A1';Put 'I12' '=A1+1'
    [void]$s.Range('I10:J12').Table($none,$s.Range('A1'))
    $app.CalculateFull()
    $book.RemovePersonalInformation=$true
    $book.SaveAs((Join-Path $out 'workbook-data-tables.xls'),56);$book.Close($false);$book=$null

    $book=$app.Workbooks.Add();$book.CheckCompatibility=$false;$book.PrecisionAsDisplayed=$true
    $s=$book.Worksheets.Item(1);$s.Name='Rounded'
    $column=1
    foreach($format in 'General','0','0.00','0.0%','0.00E+00','##0.0E+0','# ?/?','# ??/??','# ?/8','0/3','0,','0.0,,','yyyy-mm-dd','0.00;[Red]-0.0','0.0;;0','[>100]0;[<1]0.000;0.0','_($* #,##0.00_)','"a";"b"','0.00%%','.00'){
        $s.Columns.Item($column).NumberFormat=$format
        $row=1
        foreach($value in '1234.56789','-1234.56789','0.123456789','-0.056789','0.5','2.5','1.005','99.995','123456789.987654','0.0000001','-0.004'){$s.Cells.Item($row,$column).Formula="=$value+0*`$AA`$1";$row++}
        $column++
    }
    # Later formulas use the rounded results.
    $s.Range('A30:A32').NumberFormat='0.0';$s.Range('A31').Formula='10';$s.Range('A30').Formula='=A31/3';$s.Range('A32').Formula='=A30*3'
    $s.Range('C30:C31').NumberFormat='0.0';$s.Range('C30:C31').FormulaArray='={1.26;2.34}'
    $app.CalculateFull()
    $book.RemovePersonalInformation=$true
    $book.SaveAs((Join-Path $out 'workbook-precision.xls'),56)
} finally {
    try{if($null -ne $book){$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}}finally{
        if($null -ne $app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
    }
}
