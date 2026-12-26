param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-row-heights-screen-fixture.ps1
# workbook-row-heights-screen.xls: rows whose heights Excel worked out, on a screen at 100 % (96 dpi).
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$app=$null;$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    while(-not $app.Ready){Start-Sleep -Milliseconds 200}
    $book=$app.Workbooks.Add()
    $book.Author='Fixture Author';$book.Title='Owned row height fixture'
    $book.Styles.Item('Normal').Font.Name='Arial';$book.Styles.Item('Normal').Font.Size=[double]10
    $words='the quick brown fox jumps over a lazy dog while seventeen well-known people play I 12345 co-operate (yes) and end.'.Split(' ')
    $names='Arial','Aptos Narrow','Calibri','Times New Roman','Verdana','Georgia','Tahoma','Courier New','Segoe UI','Cambria','Trebuchet MS','Arial Narrow'
    function Add-Sheet([string]$name){
        $sheet=if($name -eq 'Fonts'){$book.Worksheets.Item(1)}else{$book.Worksheets.Add([Type]::Missing,$book.Worksheets.Item($book.Worksheets.Count))}
        $sheet.Name=$name;$n=1;foreach($width in 6,12,20,30){$sheet.Columns.Item($n).ColumnWidth=$width;$n++}
        $sheet
    }
    function Get-Text([int]$row,[int]$most){(0..($row%$most)|ForEach-Object{$words[($row*7+$_*$_*3+$_)%$words.Count]}) -join ' '}
    function Set-Font($cell,[int]$row){
        $cell.Font.Name=$names[$row%$names.Count];$cell.Font.Size=[double](8,9,10,11,12,14,6,7,18)[[Math]::Floor($row/5)%9]
        $cell.Font.Bold=($row%7) -eq 3;$cell.Font.Italic=($row%5) -eq 2
    }
    $fonts=Add-Sheet 'Fonts';$row=1
    foreach($name in 'Arial Black','Book Antiqua','Bookman Old Style','Century Gothic','Comic Sans MS','Garamond','Haettenschweiler','Impact','Lucida Sans Unicode','MS Gothic','MS Sans Serif','MS Serif','Palatino Linotype','SimSun','Symbol','Wingdings'){
        foreach($size in 8,10,13,18,24.5,40){
            $cell=$fonts.Cells.Item($row,1);$cell.Value2='Text';$cell.Font.Name=$name;$cell.Font.Size=[double]$size
            $cell.Font.Bold=($row%4) -in 1,3;$cell.Font.Italic=($row%4) -in 2,3;$row++
        }
    }
    foreach($size in 1,2,3,4,5,6,7,7.5){$cell=$fonts.Cells.Item($row,2);$cell.Value2="a`nb`nc";$cell.WrapText=$true;$cell.Font.Name='Verdana';$cell.Font.Size=[double]$size;$row++}
    $wrapped=Add-Sheet 'Wrapped'
    for($r=0;$r -lt 90;$r++){$c=$wrapped.Cells.Item($r+1,$r%4+1);$c.Value2=Get-Text $r 11;$c.WrapText=$true;Set-Font $c $r;if($r%9 -eq 4){$c.HorizontalAlignment=-4131;$c.IndentLevel=1+$r%3}}
    $turned=Add-Sheet 'Turned'
    for($r=0;$r -lt 90;$r++){$c=$turned.Cells.Item($r+1,$r%4+1);$c.Value2=Get-Text $r 4;Set-Font $c $r;$c.Orientation=(90,-90,45,-30,-4166,15,60)[$r%7]}
    $both=Add-Sheet 'Both'
    for($r=0;$r -lt 90;$r++){
        $c=$both.Cells.Item($r+1,$r%4+1);$c.Value2=(Get-Text $r 5)+$(if($r%6 -eq 1){"`nnext"});Set-Font $c $r;$c.Font.Italic=$false;$c.WrapText=$true;$c.Orientation=(90,-90,-4166,45,90)[$r%5]
    }
    # Excel starts from the present height where turned text wraps; when it opens a file that is the usual one.
    $both.UsedRange.EntireRow.RowHeight=[double]12.75
    foreach($sheet in $fonts,$wrapped,$turned,$both){$sheet.UsedRange.EntireRow.AutoFit()|Out-Null}
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-row-heights-screen.xls'),56)
} finally {
    if($book){$book.Close($false)}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
}
