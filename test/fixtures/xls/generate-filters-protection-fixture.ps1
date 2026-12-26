param([string]$OutputDirectory=$PSScriptRoot)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-filters-protection-fixture.ps1
# workbook-filters.xls: filters by dates and by icons. Excel 16 crashes when it saves date groups set through
# COM, so they are written into the XML of a temporary .xlsx file, which Excel then saves as .xls.
# workbook-protection.xls: sheets with a password, permissions and editable ranges, and protected tabs.
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$m=[Type]::Missing
$app=$null;$book=$null;$data=$null
function Set-Filter($range,[object[]]$list){[void][System.__ComObject].InvokeMember('AutoFilter','InvokeMethod',$null,$range,$list)}
function Save-Fixture($book,[string]$name,[string]$title){
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title',$title),@('Company','Fixture Organization'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true;$book.CheckCompatibility=$false
    $book.SaveAs((Join-Path $out $name),56);$book.Close($false)
}
try {
    $data=Join-Path ([IO.Path]::GetTempPath()) "filters-$PID"
    [void](New-Item -ItemType Directory $data)
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false
    $app.AutomationSecurity=3;$app.EnableEvents=$false
    while(-not $app.Ready){Start-Sleep -Milliseconds 200}

    $book=$app.Workbooks.Add(-4167)
    $s=$book.Worksheets.Item(1);$s.Name='Dates'
    $s.Range('A1').Formula='When';$row=2
    foreach($v in '43831','43832','43890.5','43891','44197','44230.25','text','','43831.75','44562','44300','44301'){$s.Cells.Item($row,1).Formula=$v;$row++}
    $s.Range('A2:A11').NumberFormat='m/d/yyyy h:mm';$s.Range('A12').NumberFormat='General';$s.Range('A13').NumberFormat='h:mm'
    Set-Filter $s.Range('A1:A13') @(1,'text')
    # Set, reversed order, chosen icon (counted from 1; 0 for cells without one)
    foreach($c in @(1,$false,2),@(3,$true,1),@(14,$false,2),@(17,$false,0)){
        $s=$book.Worksheets.Add($m,$book.Worksheets.Item($book.Worksheets.Count));$s.Name="Icons $($c[0])"
        $s.Range('A1').Formula='Value'
        for($k=0;$k -lt 12;$k++){$s.Cells.Item($k+2,1).Formula="$(($k*7)%12)"};$s.Range('A14').Formula='text';$s.Range('A16').Formula='3'
        $rule=$s.Range('A2:A14').FormatConditions.AddIconSetCondition();$rule.IconSet=$book.IconSets.Item($c[0]);$rule.ReverseOrder=$c[1]
        if($c[2]){Set-Filter $s.Range('A1:A16') @(1,$book.IconSets.Item($c[0]).Item($c[2]),10)}else{Set-Filter $s.Range('A1:A16') @(1,$m,14)}
    }
    $temp=Join-Path $data 'filters.xlsx'
    $book.SaveAs($temp,51);$book.Close($false);$book=$null
    $zip=[IO.Compression.ZipFile]::Open($temp,'Update')
    try {
        $entry=$zip.GetEntry('xl/worksheets/sheet1.xml')
        $reader=[IO.StreamReader]::new($entry.Open());$xml=$reader.ReadToEnd();$reader.Dispose()
        $dates='<filterColumn colId="0"><filters><filter val="text"/><dateGroupItem year="2021" dateTimeGrouping="year"/><dateGroupItem year="2020" month="2" dateTimeGrouping="month"/><dateGroupItem year="2020" month="1" day="1" hour="18" dateTimeGrouping="hour"/></filters></filterColumn>'
        $xml=[regex]::Replace($xml,'<filterColumn.*</filterColumn>',$dates)
        $entry.Delete();$writer=[IO.StreamWriter]::new($zip.CreateEntry('xl/worksheets/sheet1.xml').Open());$writer.Write($xml);$writer.Dispose()
    } finally {$zip.Dispose()}
    $book=$app.Workbooks.Open($temp,0)
    $book.Worksheets.Item(1).AutoFilter.ApplyFilter()
    Save-Fixture $book 'workbook-filters.xls' 'Owned filters fixture';$book=$null

    $book=$app.Workbooks.Add(-4167)
    $s=$book.Worksheets.Item(1);$s.Name='Rights';$s.Range('A1').Formula='locked';$s.Range('A2').Formula='free';$s.Range('A2').Locked=$false
    [void]$s.Protect('abc',$true,$true,$true,$false,$true,$false,$true,$false,$false,$true,$false,$false,$true,$true,$false)
    $s=$book.Worksheets.Add($m,$book.Worksheets.Item(1));$s.Name='Ranges';$s.Range('A1').Formula='locked'
    [void]$s.Protection.AllowEditRanges.Add('Open',$s.Range('A2:B2'));[void]$s.Protection.AllowEditRanges.Add('With password',$s.Range('A3'),'pw')
    $s.EnableSelection=1;[void]$s.Protect()
    $s=$book.Worksheets.Add($m,$book.Worksheets.Item(2));$s.Name='Objects'
    [void]$s.Protect($m,$false,$true,$false)
    # A password here would encrypt the file.
    [void]$book.Protect($m,$true)
    Save-Fixture $book 'workbook-protection.xls' 'Owned protection fixture';$book=$null
} finally {
    if($book){$book.Close($false)}
    if($app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
    if($data){Remove-Item -Recurse -Force -LiteralPath $data -Confirm:$false}
}
