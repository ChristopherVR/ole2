param(
    [string]$OutputDirectory = $PSScriptRoot,
    [ValidateSet('excel', 'word', 'powerpoint', 'visio')][string[]]$Hosts = @('excel', 'word', 'powerpoint', 'visio')
)
# Generates the binary documents that test/vba-*-model.test.ts, test/vba-forms.test.ts and
# test/vba-passwords.test.ts read. Afterwards run
#   bun test/fixtures/vba/scrub-vba-model-fixtures.ts
# which takes the name of the user's home folder out of them. Like generate-vba-fixtures.ps1 this
# never changes a setting: it stops when "Trust access to the VBA project object model" is off,
# and it does not touch the user name of Office. Macros are never run.
$ErrorActionPreference = 'Stop'
$names = @{ excel = 'Excel'; word = 'Word'; powerpoint = 'PowerPoint'; visio = 'Visio' }
$processes = @{ excel = 'EXCEL'; word = 'WINWORD'; powerpoint = 'POWERPNT'; visio = 'VISIO' }
foreach ($hostName in $Hosts) {
    $access = Get-ItemProperty -Path "HKCU:\Software\Microsoft\Office\16.0\$($names[$hostName])\Security" -Name AccessVBOM -ErrorAction SilentlyContinue
    if ($access.AccessVBOM -ne 1) { throw "VBA project access is not trusted for $($names[$hostName]); this script never changes that setting." }
}

function Invoke-Office([string]$hostName, [scriptblock]$work) {
    $before = @(Get-Process -Name $processes[$hostName] -ErrorAction SilentlyContinue | ForEach-Object Id)
    if ($hostName -eq 'powerpoint' -and $before.Count) { throw 'PowerPoint is already running, and automation would share it.' }
    $app = New-Object -ComObject $(if ($hostName -eq 'visio') { 'Visio.InvisibleApp' } else { "$($names[$hostName]).Application" })
    $owned = @(Get-Process -Name $processes[$hostName] -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)
    try { & $work $app $owned }
    finally {
        if ($owned.Count) { try { $app.Quit() } catch { Write-Warning "Quit failed: $_" } }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        foreach ($id in $owned) {
            $process = Get-Process -Id $id -ErrorAction SilentlyContinue
            if ($process -and -not $process.WaitForExit(8000)) { Stop-Process -Id $id -Force }
        }
    }
}
function Add-Code($project, [string]$name) {
    $module = $project.VBComponents.Add(1); $module.Name = $name
    $module.CodeModule.AddFromString("Sub First()`r`nEnd Sub")
}
# Late binding keeps the type of the first value it sees for a setter, so go around it.
function Set-Value($target, [string]$name, $value) {
    [void][System.__ComObject].InvokeMember($name, [Reflection.BindingFlags]::SetProperty, $null, $target, @(, $value))
}
function Add-Control($parent, [string]$kind, [string]$name, [hashtable]$values = @{}) {
    $control = $parent.Controls.Add("Forms.$kind.1", $name, $true)
    foreach ($key in $values.Keys) { Set-Value $control $key $values[$key] }
    $control
}
function Add-Forms($project) {
    $form = $project.VBComponents.Add(3); $form.Name = 'MainForm'; $designer = $form.Designer
    $settings = [ordered]@{ Caption = 'Main "form"'; Width = 420; Height = 320; BackColor = 0x112233; Tag = 'form tag'; Cycle = 2; ShowModal = $false; StartUpPosition = 2; ScrollBars = 3; ScrollHeight = 500; HelpContextID = 77 }
    foreach ($key in $settings.Keys) { Set-Value $form.Properties.Item($key) 'Value' $settings[$key] }
    [void](Add-Control $designer 'Label' 'title' @{ Caption = 'A label'; Left = 6; Top = 6; Width = 90; Height = 18; ForeColor = 255; FontName = 'Arial'; FontSize = 12; FontBold = $true; Tag = 'tg'; ControlTipText = 'tip' })
    [void](Add-Control $designer 'TextBox' 'entry' @{ Left = 106; Top = 6; MultiLine = $true; ScrollBars = 2; MaxLength = 9; Text = 'Typed' })
    [void](Add-Control $designer 'ComboBox' 'combo' @{ Left = 206; Top = 6; Style = 2; ListRows = 4; ColumnCount = 3; ColumnWidths = '20;;40'; BoundColumn = 2 })
    [void](Add-Control $designer 'ListBox' 'list' @{ Left = 306; Top = 6; Height = 60; MultiSelect = 2; ListStyle = 1; RowSource = 'Sheet1!A1:B3' })
    [void](Add-Control $designer 'CheckBox' 'check' @{ Left = 6; Top = 76; Caption = 'Check'; TripleState = $true; Value = $true; Accelerator = 'k' })
    [void](Add-Control $designer 'OptionButton' 'choice' @{ Left = 106; Top = 76; Caption = 'Choice'; GroupName = 'g1' })
    [void](Add-Control $designer 'ToggleButton' 'toggle' @{ Left = 206; Top = 76; Caption = 'Toggle' })
    [void](Add-Control $designer 'CommandButton' 'okButton' @{ Left = 306; Top = 76; Caption = 'OK'; Default = $true; Accelerator = 'o' })
    $tabs = Add-Control $designer 'TabStrip' 'tabs' @{ Left = 6; Top = 116; Width = 90; Height = 60 }
    $tabs.Tabs.Item(0).Caption = 'First tab'; $tabs.Tabs.Item(1).ControlTipText = 'tab tip'; [void]$tabs.Tabs.Add('Named', 'Third', 2)
    [void](Add-Control $designer 'ScrollBar' 'scroll' @{ Left = 106; Top = 116; Min = 5; Max = 50; Value = 20; SmallChange = 2; LargeChange = 7 })
    [void](Add-Control $designer 'SpinButton' 'spin' @{ Left = 206; Top = 116; Max = 10; Value = 3 })
    [void](Add-Control $designer 'Image' 'picture' @{ Left = 306; Top = 116; PictureSizeMode = 3 })
    $frame = Add-Control $designer 'Frame' 'outer' @{ Left = 6; Top = 186; Width = 150; Height = 90; Caption = 'Frame' }
    [void](Add-Control $frame 'CommandButton' 'inFrame' @{ Left = 5; Top = 5; Caption = 'In frame' })
    $inner = Add-Control $frame 'Frame' 'inner' @{ Left = 20; Top = 32; Width = 90; Height = 40; Caption = '' }
    [void](Add-Control $inner 'OptionButton' 'deep' @{ Left = 2; Top = 2; Caption = 'Deep' })
    $multi = Add-Control $designer 'MultiPage' 'multi' @{ Left = 166; Top = 186; Width = 200; Height = 100 }
    [void]$multi.Pages.Add('ThirdPage', 'Third', 2)
    [void](Add-Control $multi.Pages.Item(0) 'TextBox' 'onPage1' @{ Text = 'Page text' })
    [void](Add-Control $multi.Pages.Item(2) 'CheckBox' 'onPage3' @{ Caption = 'On page 3' })
    $form.CodeModule.AddFromString("Private Sub okButton_Click()`r`n    Me.Hide`r`nEnd Sub")
    $empty = $project.VBComponents.Add(3); $empty.Name = 'EmptyForm'
}

if ($Hosts -contains 'excel') {
    Invoke-Office 'excel' {
        param($app, $owned)
        $app.Visible = $false; $app.DisplayAlerts = $false; $app.AutomationSecurity = 3
        # Code names, forms, and a description with quotes and a line break.
        $book = $app.Workbooks.Add()
        while ($book.Sheets.Count -lt 2) { [void]$book.Sheets.Add() }
        [void]$book.Charts.Add()
        $project = $book.VBProject
        $project.Description = "A ""quoted"" text`r`nsecond line"; $project.HelpFile = 'C:\help "x".chm'
        Add-Code $project 'Module1'
        $project.VBComponents.Item($book.Worksheets.Item(1).CodeName).Name = 'shInput'
        Add-Forms $project
        $book.SaveAs((Join-Path $OutputDirectory 'model-forms.xls'), 56); $book.Close($false)
        # Passwords. VBA has no other way to set one than its own dialog.
        foreach ($case in @('locked', 'Secret1', 1), @('password', 'A longer pass w0rd!', 0)) {
            $book = $app.Workbooks.Add(); $app.VBE.ActiveVBProject = $book.VBProject
            Add-Code $book.VBProject 'Module1'
            $filler = Start-Process pwsh -WindowStyle Hidden -PassThru -ArgumentList '-NoProfile', '-File', "`"$PSScriptRoot\set-vba-password.ps1`"", '-TargetPid', $owned[0], '-Password', "`"$($case[1])`"", '-Lock', $case[2]
            Start-Sleep -Milliseconds 1200
            $app.VBE.CommandBars.FindControl([Type]::Missing, 2578).Execute() # Tools > VBAProject Properties
            [void]$filler.WaitForExit(30000)
            $book.SaveAs((Join-Path $OutputDirectory "model-$($case[0]).xls"), 56); $book.Close($false)
        }
    }
}
if ($Hosts -contains 'word') {
    Invoke-Office 'word' {
        param($app)
        $app.Visible = $false; $app.DisplayAlerts = 0; $app.AutomationSecurity = 3
        $document = $app.Documents.Add(); $document.Content.Text = 'Text of the document'
        Add-Code $document.VBProject 'Module1'
        $form = $document.VBProject.VBComponents.Add(3); $form.Name = 'WordForm'; [void](Add-Control $form.Designer 'TextBox' 'entry')
        $document.SaveAs2((Join-Path $OutputDirectory 'model-word.doc'), 0); $document.Close(0)
    }
}
if ($Hosts -contains 'powerpoint') {
    Invoke-Office 'powerpoint' {
        param($app)
        $app.AutomationSecurity = 3
        $deck = $app.Presentations.Add(0); $slide = $deck.Slides.Add(1, 12); [void]$deck.Slides.Add(2, 12)
        Add-Code $deck.VBProject 'Module1'
        [void]$slide.Shapes.AddOLEObject(10, 10, 100, 30, 'Forms.CommandButton.1')
        [void]$deck.VBProject.VBComponents.Count
        $deck.SaveAs((Join-Path $OutputDirectory 'model-slides.ppt'), 1); $deck.Close()
    }
}
if ($Hosts -contains 'visio') {
    Invoke-Office 'visio' {
        param($app)
        $app.AlertResponse = 7
        $drawing = $app.Documents.Add(''); Add-Code $drawing.VBProject 'Module1'
        $drawing.VBProject.VBComponents.Item('ThisDocument').CodeModule.AddFromString("Public Function Answer()`r`n    Answer = 42`r`nEnd Function")
        $drawing.SaveAs((Join-Path $OutputDirectory 'model-drawing.vsd')); $drawing.Saved = $true; $drawing.Close()
    }
}
Get-ChildItem -LiteralPath $OutputDirectory -Filter 'model-*' | Select-Object Name, Length | Format-Table -AutoSize
