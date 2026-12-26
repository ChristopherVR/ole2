param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-row-heights-fixture.ps1
# workbook-row-heights.xls: rows whose heights Excel worked out, on a screen at 150 % (144 dpi).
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
    $fonts=$book.Worksheets.Item(1);$fonts.Name='Fonts'
    $row=1
    foreach($name in 'Arial','Calibri','Cambria','Consolas','Courier New','Georgia','Segoe UI','Tahoma','Times New Roman','Verdana'){
        foreach($size in 6,8,9,11,12,14,16.5,18,24,36,48){
            $cell=$fonts.Cells.Item($row,1);$cell.Value2='Text';$cell.Font.Name=$name;$cell.Font.Size=[double]$size
            $cell.Font.Bold=($row%4) -in 1,3;$cell.Font.Italic=($row%4) -in 2,3;$row++
        }
    }
    $mixed=$book.Worksheets.Add([Type]::Missing,$fonts);$mixed.Name='Mixed'
    # Every other row stays free, so that borders do not touch the next case.
    $i=0
    function Next-Cell([string]$text,[int]$column=1){$c=$mixed.Cells.Item($script:i*2+1,$column);if($text){$c.Value2=$text};$c}
    foreach($edge in 8,9){foreach($weight in 1,2,-4138,4){$c=Next-Cell 'Border';$c.Borders.Item($edge).Weight=$weight;$i++}}
    foreach($edge in 8,9){$c=Next-Cell 'Double';$c.Borders.Item($edge).LineStyle=-4119;$i++}
    # Different fonts share a base line, unless a cell is not aligned to the bottom.
    foreach($align in -4107,-4108,-4160){
        $c=Next-Cell 'Small';$c.Font.Name='Courier New';$c.Font.Size=[double]20
        $c=Next-Cell 'Big' 2;$c.Font.Name='Times New Roman';$c.Font.Size=[double]21;$c.VerticalAlignment=$align;$i++
    }
    $c=Next-Cell 'Mixed text';$c.Characters(1,3).Font.Size=[double]22;$c.Characters(4,2).Font.Name='Verdana';$i++
    $c=Next-Cell "42";$c.Font.Size=[double]17;$i++
    $c=Next-Cell $null;$c.Font.Size=[double]19;$i++
    $c=Next-Cell "one`ntwo";$c.WrapText=$false;$i++
    $c=Next-Cell "one`ntwo`n`nfour";$c.WrapText=$true;$i++
    $c=Next-Cell "one`ntwo";$c.WrapText=$true;$c.Characters(5,3).Font.Size=[double]16;$i++
    $c=Next-Cell '="a"&CHAR(10)&"b"';$c.WrapText=$true;$i++
    $c=Next-Cell "one`ntwo`nthree";$c.WrapText=$true;$mixed.Range($c,$c.Offset(0,1)).Merge();$i++
    $c=Next-Cell "a`nb";$c.WrapText=$true;$c.VerticalAlignment=-4160
    $c=Next-Cell 'Big' 2;$c.Font.Size=[double]26;$i++
    $wrapped=$book.Worksheets.Add([Type]::Missing,$mixed);$wrapped.Name='Wrapped'
    $words='the quick brown fox jumps over a lazy dog while seventeen well-known people play I 12345 co-operate (yes) and end.'.Split(' ')
    6,12,20,30|ForEach-Object -Begin{$n=1} -Process{$wrapped.Columns.Item($n).ColumnWidth=$_;$n++}
    for($r=0;$r -lt 60;$r++){
        $text=(0..($r%11)|ForEach-Object{$words[($r*7+$_*$_*3+$_)%$words.Count]}) -join ' '
        $c=$wrapped.Cells.Item($r+1,$r%4+1);$c.Value2=$text;$c.WrapText=$true
    }
    $fonts.UsedRange.EntireRow.AutoFit()|Out-Null
    $mixed.UsedRange.EntireRow.AutoFit()|Out-Null
    $wrapped.UsedRange.EntireRow.AutoFit()|Out-Null
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-row-heights.xls'),56)
} finally {
    if($book){$book.Close($false)}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
}
