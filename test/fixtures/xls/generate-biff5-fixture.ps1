param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-biff5-fixture.ps1
# Excel 5.0/95 workbook (FileFormat 39) covering the records whose layout differs from BIFF8.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
[void][IO.Directory]::CreateDirectory($out)
$app=$null;$book=$null;$other=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    $other=$app.Workbooks.Add();$other.Worksheets.Item(1).Name='Remote sheet';$other.Worksheets.Item(1).Range('B2').Formula='7'
    $other.CheckCompatibility=$false
    # Beside the fixture, so that the link stores no folder names.
    $target=Join-Path $out 'ole2-remote.xls'
    $other.SaveAs($target,56)
    $book=$app.Workbooks.Add()
    while($book.Worksheets.Count -lt 4){[void]$book.Worksheets.Add([Type]::Missing,$book.Worksheets.Item($book.Worksheets.Count))}
    $s=$book.Worksheets.Item(1);$t=$book.Worksheets.Item(2);$u=$book.Worksheets.Item(3);$h=$book.Worksheets.Item(4)
    $s.Name='Main';$t.Name="It's two";$u.Name='Three';$h.Name='Hidden'
    foreach($r in 1..10){$s.Range("A$r").Formula="$r";$t.Range("A$r").Formula="$($r*10)";$u.Range("A$r").Formula="$($r*100)"}
    $s.Range('B1').Formula='Grüße €';$s.Range('B2').Formula='plain text';$s.Range('B3').Formula='1.2345678901';$s.Range('B4').Formula='TRUE';$s.Range('B5').Formula='#N/A'
    $s.Range('B6').Formula='Rich bold text';$s.Range('B6').Characters(6,4).Font.Bold=$true
    $s.Range('C1:C10').Formula='=A1*2+$A$1'
    $s.Range('D1').Formula="='It''s two'!A1+Three!`$A`$2"
    $s.Range('D2').Formula="=SUM('It''s two:Three'!A1:A3)"
    $s.Range('D3').Formula2='=Rate*2+Local'
    $s.Range('D4').Formula='=EOMONTH(40000,A1)'
    $s.Range('D5').Formula='=SUM({1,2;3,4})&"ü"&INDEX({"a","b"},1,2)'
    $s.Range('D6').Formula="='[ole2-remote.xls]Remote sheet'!B2*2"
    $s.Range('D7').Formula='=IF(A1>5,"big",IF(A1=1,"one",CHOOSE(A1,1,2)))'
    $s.Range('D8').Formula='=A1/0'
    $s.Range('D9').Formula='=A1="x"'
    $s.Range('D10').Formula='=VLOOKUP(3,A1:C10,3,FALSE)'
    $s.Range('E1:E3').FormulaArray='=A1:A3*2'
    $s.Range('F2').Formula='=SUM((A1:A2,A4))';$s.Range('F3').Formula='=A:A A3'
    $s.Range('G1:H3').NumberFormat='0.00"x"'
    [void]$book.Names.Add('Rate','=Three!$A$3');[void]$s.Names.Add('Local','=Main!$A$4')
    [void]$s.Range('B2').AddComment("Note é`nline two")
    $s.Range('B8').NumberFormat='0.000" kg"';$s.Range('B8').Formula='2.5'
    $s.Range('A12').Font.Italic=$true;$s.Range('A12').Font.Size=16;$s.Range('A12').Font.Color=255;$s.Range('A12').Interior.Color=65535
    $s.Range('A12').Formula='Styled';$s.Range('A12').HorizontalAlignment=-4108;$s.Range('A12').WrapText=$true;$s.Range('A12').Orientation=90
    $s.Range('A12').Borders(9).LineStyle=-4119;$s.Range('A12').Borders(7).LineStyle=1;$s.Range('A12').Borders(7).Color=16711680
    $s.Rows.Item(12).RowHeight=40;$s.Columns.Item(2).ColumnWidth=20;$s.Columns.Item(9).Hidden=$true
    $s.Activate();$app.ActiveWindow.SplitRow=1;$app.ActiveWindow.SplitColumn=1;$app.ActiveWindow.FreezePanes=$true
    $h.Visible=0
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title','Owned BIFF5 fixture'),@('Company','Fixture Organization'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out 'workbook-biff5.xls'),39)
    $other.Close($false);$other=$null
    Write-Output (Join-Path $out 'workbook-biff5.xls')
} finally {
    try{if($null -ne $other){$other.Close($false)};if($null -ne $book){$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}}finally{
        if($null -ne $app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
        Remove-Item -LiteralPath (Join-Path $out 'ole2-remote.xls') -ErrorAction Ignore
    }
}
