param([string]$OutputDirectory=$PSScriptRoot,[string]$Comparison)
# Original neutral content; no source workbooks or personal documents.
# pwsh -STA -NoProfile -File test/fixtures/xls/generate-biff5-source-fixture.ps1
# Excel 97-2003 workbook with what Excel 5.0/95 cannot hold, and drawing objects of every kind it knows.
# -Comparison names a file for Excel's own copy in the older format (FileFormat 39).
$ErrorActionPreference='Stop'
$out=[IO.Path]::GetFullPath($OutputDirectory)
$app=$null;$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false;$app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add();$book.CheckCompatibility=$false
    while($book.Worksheets.Count -lt 2){[void]$book.Worksheets.Add([Type]::Missing,$book.Worksheets.Item($book.Worksheets.Count))}
    $s=$book.Worksheets.Item(1);$d=$book.Worksheets.Item(2)
    $s.Name="Limits $([char]0x3A9)";$d.Name='Drawings'
    $s.Range('A1').Value2='x'*300;$s.Range('A2').Value2="Greek $([char]0x3B1)$([char]0x3B2), euro $([char]0x20AC)"
    $s.Range('A3').Value2=4;$s.Range('A20000').Value2=7
    $s.Range('B1').Formula='=A20000+A3';$s.Range('B2').Formula='=IFERROR(A3/0,"none")';$s.Range('B3').Formula='=A3*2';$s.Range('B4').Formula='=SUM(A3:A20000)'
    $s.Range('B5:C5').Merge();$s.Range('B5').Value2='Merged'
    [void]$book.Names.Add('Far',"='$($s.Name)'!`$A`$20000");[void]$book.Names.Add('Near',"='$($s.Name)'!`$A`$3")
    [void]$s.Range('A3').AddComment('A note')
    [void]$s.Hyperlinks.Add($s.Range('A4'),'https://example.com/','','','Example')
    for($i=1;$i -le 6;$i++){$d.Cells.Item($i,12).Value2=$i}
    $sh=$d.Shapes
    $x=$sh.AddLine(10,10,110,60);$x.Name='Plain';$x.Line.ForeColor.RGB=255
    $x=$sh.AddLine(330,60,230,10);$x.Name='Arrows';$x.Line.BeginArrowheadStyle=3;$x.Line.EndArrowheadStyle=3;$x.Line.DashStyle=4
    $x=$sh.AddConnector(2,350,10,420,60);$x.Name='Elbow'
    $x=$sh.AddShape(1,10,80,60,40);$x.Name='Rectangle';$x.Fill.ForeColor.RGB=65535;$x.Line.Visible=0
    $x=$sh.AddShape(5,80,80,60,40);$x.Name='Round';$x.Fill.Visible=0;$x.Line.Weight=2
    $x=$sh.AddShape(9,150,80,60,40);$x.Name='Oval';$x.Fill.ForeColor.RGB=16711680
    $x=$sh.AddShape(4,290,80,60,40);$x.Name='Diamond'
    $x=$sh.AddShape(21,360,80,60,40);$x.Name='Heart'
    $x=$sh.AddTextbox(1,10,140,120,40);$x.Name='Text';$x.TextFrame.Characters().Text="Bold`nsecond line";$x.TextFrame.Characters(1,4).Font.Bold=$true;$x.TextFrame.HorizontalAlignment=-4108
    $x=$sh.AddTextbox(1,140,140,60,60);$x.Name='Long';$x.TextFrame2.TextRange.Text='0123456789'*240
    $f=$sh.BuildFreeform(0,220,150);$f.AddNodes(0,0,280,150);$f.AddNodes(0,0,250,190);$f.AddNodes(0,0,220,150);$x=$f.ConvertToShape();$x.Name='Triangle'
    $f=$sh.BuildFreeform(1,300,150);$f.AddNodes(1,1,320,120,340,200,360,150);$x=$f.ConvertToShape();$x.Name='Curve';$x.Fill.Visible=0
    $x=$sh.AddShape(1,10,220,40,30);$x.Name='One';$x=$sh.AddShape(9,60,220,40,30);$x.Name='Two';$x=$sh.Range(@('One','Two')).Group();$x.Name='Group'
    $x=$sh.AddShape(1,170,220,40,30);$x.Name='After';$x.Placement=3
    $x=$sh.AddFormControl(6,10,280,80,60);$x.Name='List';$x.ControlFormat.ListFillRange='L1:L6';$x.ControlFormat.LinkedCell='M1';$x.ControlFormat.Value=2
    $x=$sh.AddFormControl(2,100,280,80,15);$x.Name='Drop';$x.ControlFormat.ListFillRange='L1:L6';$x.ControlFormat.LinkedCell='M2';$x.ControlFormat.Value=3;$x.ControlFormat.DropDownLines=5
    $x=$sh.AddFormControl(1,280,280,80,15);$x.Name='Tick';$x.ControlFormat.LinkedCell='M3';$x.ControlFormat.Value=1
    $x=$sh.AddFormControl(8,370,280,80,15);$x.Name='Bar';$x.ControlFormat.LinkedCell='M4';$x.ControlFormat.Max=50;$x.ControlFormat.Value=20
    $props=$book.BuiltinDocumentProperties
    foreach($entry in @(@('Author','Fixture Author'),@('Title','Owned BIFF5 source fixture'))){
        $property=[System.__ComObject].InvokeMember('Item','GetProperty',$null,$props,@($entry[0]))
        [void][System.__ComObject].InvokeMember('Value','SetProperty',$null,$property,@($entry[1]))
    }
    $book.RemovePersonalInformation=$true
    $book.SaveAs((Join-Path $out 'workbook-biff5-source.xls'),56)
    if($Comparison){$book.SaveAs([IO.Path]::GetFullPath($Comparison),39)}
    Write-Output (Join-Path $out 'workbook-biff5-source.xls')
} finally {
    try{if($null -ne $book){$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}}finally{
        if($null -ne $app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
    }
}
