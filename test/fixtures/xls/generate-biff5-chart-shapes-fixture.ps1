param([string]$OutputDirectory=$PSScriptRoot)
# Shapes in a chart on a sheet and in a chart sheet, saved as Excel 5.0/95.
$ErrorActionPreference='Stop'
$out=Join-Path ([IO.Path]::GetFullPath($OutputDirectory)) 'workbook-biff5-chart-shapes.xls'
$picture=Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString()+'.bmp')
$app=$null;$book=$null
try {
    # Two by two dots of 24 bits.
    [IO.File]::WriteAllBytes($picture,[byte[]](0x42,0x4d,70,0,0,0,0,0,0,0,54,0,0,0,40,0,0,0,2,0,0,0,2,0,0,0,1,0,24,0,0,0,0,0,16,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,255,0,255,0,0,0,255,0,0,255,255,255,0,0))
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false;$app.DisplayAlerts=$false;$app.AutomationSecurity=3;$app.EnableEvents=$false
    $book=$app.Workbooks.Add();$book.CheckCompatibility=$false
    $sheet=$book.Worksheets.Item(1)
    1..4|ForEach-Object{$sheet.Cells.Item($_,1).Value2="p$_";$sheet.Cells.Item($_,2).Value2=$_*$_}
    foreach($own in $false,$true){
        if($own){$chart=$book.Charts.Add()}else{$chart=$sheet.ChartObjects().Add(100,20,400,300).Chart}
        $chart.ChartType=51;$chart.SetSourceData($sheet.Range('A1:B4'))
        $box=$chart.Shapes.AddShape(1,40,30,80,50);$box.Name='Box';$box.Fill.ForeColor.SchemeColor=10
        $oval=$chart.Shapes.AddShape(9,200,30,60,60);$oval.Name='Oval'
        $line=$chart.Shapes.AddLine(100,250,300,150);$line.Name='Arrow';$line.Line.EndArrowheadStyle=2
        $text=$chart.Shapes.AddTextbox(1,250,200,100,40);$text.Name='Note';$text.TextFrame.Characters().Text='Text in a chart'
        $shot=$chart.Shapes.AddPicture($picture,0,-1,300,100,9,9);$shot.Name='Dots'
        $form=$chart.Shapes.BuildFreeform(0,150,60);$form.AddNodes(0,0,180,60);$form.AddNodes(0,0,180,90);$form.AddNodes(0,0,150,60)
        $form=$form.ConvertToShape();$form.Name='Corner'
        $group=$chart.Shapes.Range(@('Box','Oval')).Group();$group.Name='Pair'
    }
    $book.RemovePersonalInformation=$true
    $book.SaveAs($out,39)
    Write-Output $out
} finally {
    if(Test-Path $picture){Remove-Item $picture}
    try{if($null -ne $book){$book.Close($false);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}}finally{
        if($null -ne $app){$app.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
    }
}
