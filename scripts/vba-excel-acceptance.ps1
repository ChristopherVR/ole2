param(
    [string]$Template = (Join-Path $PSScriptRoot '..\test\fixtures\vba\excel-modules.xlsm'),
    [string]$WorkDirectory = (Join-Path ([IO.Path]::GetTempPath()) "ole2-vba-acceptance-$PID")
)
# Puts writeVbaProject output into copies of an Office-saved .xlsm, opens each
# in Excel through COM, reads the modules back (CodeModule.Lines) and runs
# macros with Application.Run. Never changes Trust Center or registry settings:
# when VBA project access is not trusted it stops with a message.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
foreach ($root in 'HKCU:\Software\Policies\Microsoft\Office\16.0', 'HKCU:\Software\Microsoft\Office\16.0') {
    $item = Get-ItemProperty -Path "$root\Excel\Security" -Name AccessVBOM -ErrorAction SilentlyContinue
    if ($null -ne $item) { $trusted = $item.AccessVBOM -eq 1; break }
}
if (-not $trusted) {
    Write-Error ("VBA project access is not trusted for Excel. Enable 'Trust access to the VBA project object model' " +
        'in the Trust Center yourself, then rerun. This script never changes that setting.')
    exit 2
}
New-Item -ItemType Directory -Force -Path $WorkDirectory | Out-Null
& bun (Join-Path $PSScriptRoot 'vba-acceptance-build.mjs') $WorkDirectory | Out-Null
if ($LASTEXITCODE -ne 0) { throw 'Building the acceptance projects failed' }

function New-Workbook([string]$name, [string]$bin) {
    $target = Join-Path $WorkDirectory "$name.xlsm"
    Copy-Item -LiteralPath $Template -Destination $target -Force
    $zip = [IO.Compression.ZipFile]::Open($target, 'Update')
    try {
        $zip.GetEntry('xl/vbaProject.bin').Delete()
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $bin, 'xl/vbaProject.bin')
    } finally { $zip.Dispose() }
    return $target
}
$cases = @(
    @{ name = 'edited'; expectCheck = "caf$([char]0xE9) 105"; expectAdd = 105; modules = @('ThisWorkbook', 'Sheet1', 'Module1', 'Counter', 'MainForm', 'Accept') },
    @{ name = 'fresh'; expectCheck = "caf$([char]0xE9) 6"; expectAdd = 6; modules = @('ThisWorkbook', 'Sheet1', 'Module1', 'Accept', 'Counter') }
)
$before = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$app = New-Object -ComObject Excel.Application
$owned = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id }).Count -eq 1
$results = @()
try {
    $app.Visible = $false; $app.DisplayAlerts = $false
    # Per-instance property for this automation session only (not a Trust Center setting):
    # lets Application.Run execute the macros of the workbooks this script opens.
    $app.AutomationSecurity = 1 # msoAutomationSecurityLow
    foreach ($case in $cases) {
        $path = New-Workbook $case.name (Join-Path $WorkDirectory "$($case.name)-vbaProject.bin")
        $book = $app.Workbooks.Open($path)
        try {
            $components = @($book.VBProject.VBComponents | ForEach-Object { $_.Name })
            $lines = @{}
            foreach ($component in $book.VBProject.VBComponents) {
                $code = $component.CodeModule
                $lines[$component.Name] = if ($code.CountOfLines -gt 0) { $code.Lines(1, $code.CountOfLines) } else { '' }
            }
            $check = $app.Run("'$($book.Name)'!Accept.Check")
            $add = $app.Run("'$($book.Name)'!Module1.AddNumbers", 2, 3)
            # Public members of a document module extend its host object (late bound through IDispatch).
            $answer = [System.__ComObject].InvokeMember('DocumentAnswer', [Reflection.BindingFlags]::InvokeMethod, $null, $book, $null)
            $ok = ($check -eq $case.expectCheck) -and ($add -eq $case.expectAdd) -and ($answer -eq 42) -and
                (@(Compare-Object ($case.modules | Sort-Object) ($components | Sort-Object)).Count -eq 0) -and
                ($lines['Accept'] -like '*Public Function Check() As String*') -and
                ($case.name -ne 'edited' -or $book.VBProject.VBComponents.Item('MainForm').Type -eq 3) # vbext_ct_MSForm
            $results += [ordered]@{ case = $case.name; ok = $ok; components = $components; check = $check; add = $add; documentAnswer = $answer; acceptLines = $lines['Accept'] }
        } finally { $book.Close($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) }
    }
} finally {
    if ($owned) { $app.Quit() }
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
$results | ConvertTo-Json -Depth 4
if (@($results | Where-Object { -not $_.ok }).Count -gt 0) { exit 1 }
