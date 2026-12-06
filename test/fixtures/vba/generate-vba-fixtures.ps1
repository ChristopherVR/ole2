param(
    [string]$OutputDirectory = $PSScriptRoot,
    [ValidateSet('excel', 'word', 'powerpoint', 'visio')][string[]]$Hosts = @('excel', 'word', 'powerpoint', 'visio')
)
# Generates small macro-enabled Office files through the documented COM object
# model (VBProject.VBComponents) and extracts their vbaProject.bin. It never
# changes Trust Center or registry settings: when "Trust access to the VBA
# project object model" is off it stops with a message. Macros are never run.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$names = @{ excel = 'Excel'; word = 'Word'; powerpoint = 'PowerPoint'; visio = 'Visio' }
$processes = @{ excel = 'EXCEL'; word = 'WINWORD'; powerpoint = 'POWERPNT'; visio = 'VISIO' }

function Test-VbaTrust([string]$app) {
    foreach ($root in 'HKCU:\Software\Policies\Microsoft\Office\16.0', 'HKCU:\Software\Microsoft\Office\16.0') {
        $item = Get-ItemProperty -Path "$root\$app\Security" -Name AccessVBOM -ErrorAction SilentlyContinue
        if ($null -ne $item) { return $item.AccessVBOM -eq 1 }
    }
    return $false
}
foreach ($hostName in $Hosts) {
    if (-not (Test-VbaTrust $names[$hostName])) {
        Write-Error ("VBA project access is not trusted for $($names[$hostName]). Enable File > Options > Trust Center > " +
            "Trust Center Settings > Macro Settings > 'Trust access to the VBA project object model' yourself, then rerun. " +
            'This script never changes that setting.')
        exit 2
    }
}
New-Item -ItemType Directory -Force -Path $OutputDirectory | Out-Null
$OutputDirectory = (Resolve-Path -LiteralPath $OutputDirectory).Path

$standard = @"
Option Explicit
' Literal code page text: caf$([char]0x00E9) $([char]0x20AC)5

Public Function AddNumbers(ByVal a As Long, ByVal b As Long) As Long
    AddNumbers = a + b
End Function

Public Function Greeting() As String
    Greeting = "Caf" & ChrW(233) & " " & "cafe" & Chr(233)
End Function
"@
$class = @"
Option Explicit

Private mCount As Long

Public Property Get Count() As Long
    Count = mCount
End Property

Public Sub Increment()
    mCount = mCount + 1
End Sub
"@
$document = @"
Option Explicit

Public Function DocumentAnswer() As Long
    DocumentAnswer = 42
End Function
"@

function Add-Modules($project, [string]$documentModule) {
    $module = $project.VBComponents.Add(1) # vbext_ct_StdModule
    $module.Name = 'Module1'
    $module.CodeModule.AddFromString($standard)
    $counter = $project.VBComponents.Add(2) # vbext_ct_ClassModule
    $counter.Name = 'Counter'
    $counter.CodeModule.AddFromString($class)
    if ($documentModule) { $project.VBComponents.Item($documentModule).CodeModule.AddFromString($document) }
}

function Save-VbaProjectBin([string]$package, [string]$folder, [string]$target) {
    $zip = [IO.Compression.ZipFile]::OpenRead($package)
    try {
        $entry = $zip.GetEntry("$folder/vbaProject.bin")
        if (-not $entry) { throw "$package has no $folder/vbaProject.bin" }
        [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $target, $true)
    } finally { $zip.Dispose() }
}

function Invoke-Office([string]$hostName, [scriptblock]$work) {
    $before = @(Get-Process -Name $processes[$hostName] -ErrorAction SilentlyContinue | ForEach-Object Id)
    # Visio.InvisibleApp is Visio's windowless automation server.
    $progId = if ($hostName -eq 'visio') { 'Visio.InvisibleApp' } else { "$($names[$hostName]).Application" }
    $app = New-Object -ComObject $progId
    $owned = @(Get-Process -Name $processes[$hostName] -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id }).Count -eq 1
    try { & $work $app }
    finally {
        # Quit only an instance this script started; an attached instance keeps running.
        if ($owned) { try { $app.Quit() } catch { Write-Warning "Quit failed: $_" } }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

if ($Hosts -contains 'excel') {
    Invoke-Office 'excel' {
        param($app)
        $app.Visible = $false; $app.DisplayAlerts = $false
        $app.AutomationSecurity = 3 # msoAutomationSecurityForceDisable: nothing runs while generating
        $book = $app.Workbooks.Add()
        try {
            while ($book.Worksheets.Count -gt 1) { $book.Worksheets.Item($book.Worksheets.Count).Delete() }
            Add-Modules $book.VBProject $book.CodeName
            $form = $book.VBProject.VBComponents.Add(3) # vbext_ct_MSForm
            $form.Name = 'UserForm1'
            $form.CodeModule.AddFromString("Private Sub UserForm_Click()`r`n    Me.Caption = ""Clicked""`r`nEnd Sub")
            $xlsm = Join-Path $OutputDirectory 'excel-modules.xlsm'
            $book.SaveAs($xlsm, 52) # xlOpenXMLWorkbookMacroEnabled
            # Saving the legacy copy releases the .xlsm file for extraction.
            $book.SaveAs((Join-Path $OutputDirectory 'excel-modules.xls'), 56) # xlExcel8 (_VBA_PROJECT_CUR)
            Save-VbaProjectBin $xlsm 'xl' (Join-Path $OutputDirectory 'excel-vbaProject.bin')
        } finally { $book.Close($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) }
    }
}
if ($Hosts -contains 'word') {
    Invoke-Office 'word' {
        param($app)
        $app.Visible = $false; $app.DisplayAlerts = 0
        $app.AutomationSecurity = 3
        $doc = $app.Documents.Add()
        $docm = Join-Path $OutputDirectory 'word-modules.docm'
        try {
            Add-Modules $doc.VBProject 'ThisDocument'
            $doc.SaveAs2($docm, 13) # wdFormatXMLDocumentMacroEnabled
            $doc.SaveAs2((Join-Path $OutputDirectory 'word-modules.doc'), 0) # wdFormatDocument (Macros storage)
        } finally { $doc.Close(0); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc) }
        Save-VbaProjectBin $docm 'word' (Join-Path $OutputDirectory 'word-vbaProject.bin')
    }
}
if ($Hosts -contains 'powerpoint') {
    Invoke-Office 'powerpoint' {
        param($app)
        $app.AutomationSecurity = 3
        $deck = $app.Presentations.Add(0) # msoFalse: no window
        $pptm = Join-Path $OutputDirectory 'powerpoint-modules.pptm'
        try {
            Add-Modules $deck.VBProject ''
            $deck.SaveAs($pptm, 25) # ppSaveAsOpenXMLPresentationMacroEnabled
        } finally { $deck.Close(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($deck) }
        Save-VbaProjectBin $pptm 'ppt' (Join-Path $OutputDirectory 'powerpoint-vbaProject.bin')
    }
}
if ($Hosts -contains 'visio') {
    Invoke-Office 'visio' {
        param($app)
        # Visio has no AutomationSecurity; nothing here runs a macro, and a new
        # drawing has no code until Add-Modules gives it some.
        $app.AlertResponse = 7 # IDNO to any alert: never block on a dialog
        $doc = $app.Documents.Add('')
        $vsdm = Join-Path $OutputDirectory 'visio-modules.vsdm'
        try {
            Add-Modules $doc.VBProject 'ThisDocument'
            $doc.SaveAs($vsdm)
        } finally { $doc.Saved = $true; $doc.Close(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc) }
        Save-VbaProjectBin $vsdm 'visio' (Join-Path $OutputDirectory 'visio-vbaProject.bin')
    }
}
Get-ChildItem -LiteralPath $OutputDirectory | Select-Object Name, Length | Format-Table -AutoSize
