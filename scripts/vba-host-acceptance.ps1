param(
    [ValidateSet('word', 'powerpoint', 'visio')][string[]]$Hosts = @('word', 'powerpoint', 'visio'),
    [string]$WorkDirectory = (Join-Path ([IO.Path]::GetTempPath()) "ole2-vba-acceptance-$PID"),
    # Visio shows its macro security notice for a file opened through automation
    # and has no per-session override. Without this switch the Visio leg opens the
    # file with macros disabled and checks only that the project loads; with it,
    # Visio opens visibly so you can choose Enable Macros, and the macro runs.
    [switch]$VisioRunMacro
)
# Puts a createVbaProject output into copies of Office-saved .docm/.pptm/.vsdm
# files, opens them through COM, reads the modules back and runs a macro. Never
# changes Trust Center or registry settings; stops when access is not trusted.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$visioProgId = if ($VisioRunMacro) { 'Visio.Application' } else { 'Visio.InvisibleApp' }
$apps = @{ word = @{ name = 'Word'; process = 'WINWORD'; progId = 'Word.Application'; template = 'word-modules.docm'; folder = 'word' }
           powerpoint = @{ name = 'PowerPoint'; process = 'POWERPNT'; progId = 'PowerPoint.Application'; template = 'powerpoint-modules.pptm'; folder = 'ppt' }
           visio = @{ name = 'Visio'; process = 'VISIO'; progId = $visioProgId; template = 'visio-modules.vsdm'; folder = 'visio' } }
foreach ($hostName in $Hosts) {
    $trusted = $false
    foreach ($root in 'HKCU:\Software\Policies\Microsoft\Office\16.0', 'HKCU:\Software\Microsoft\Office\16.0') {
        $item = Get-ItemProperty -Path "$root\$($apps[$hostName].name)\Security" -Name AccessVBOM -ErrorAction SilentlyContinue
        if ($null -ne $item) { $trusted = $item.AccessVBOM -eq 1; break }
    }
    if (-not $trusted) {
        Write-Error "VBA project access is not trusted for $($apps[$hostName].name). Enable it in the Trust Center yourself; this script never changes it."
        exit 2
    }
}
New-Item -ItemType Directory -Force -Path $WorkDirectory | Out-Null
& bun (Join-Path $PSScriptRoot 'vba-acceptance-build.mjs') $WorkDirectory | Out-Null
if ($LASTEXITCODE -ne 0) { throw 'Building the acceptance projects failed' }
$expected = "caf$([char]0xE9) 6"
$results = @()
foreach ($hostName in $Hosts) {
    $spec = $apps[$hostName]
    $target = Join-Path $WorkDirectory ("fresh-" + $spec.template)
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot "..\test\fixtures\vba\$($spec.template)") -Destination $target -Force
    $zip = [IO.Compression.ZipFile]::Open($target, 'Update')
    try {
        $zip.GetEntry("$($spec.folder)/vbaProject.bin").Delete()
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, (Join-Path $WorkDirectory "$hostName-fresh-vbaProject.bin"), "$($spec.folder)/vbaProject.bin")
    } finally { $zip.Dispose() }
    $before = @(Get-Process -Name $spec.process -ErrorAction SilentlyContinue | ForEach-Object Id)
    $app = New-Object -ComObject $spec.progId
    $owned = @(Get-Process -Name $spec.process -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id }).Count -eq 1
    try {
        if ($hostName -eq 'word') {
            $app.AutomationSecurity = 1 # this automation session only; lets Application.Run execute
            $app.Visible = $false; $app.DisplayAlerts = 0
            $file = $app.Documents.Open($target, $false, $true)
        } elseif ($hostName -eq 'powerpoint') {
            $app.AutomationSecurity = 1
            $file = $app.Presentations.Open($target, -1, 0, 0) # read-only, untitled no, no window
        } else {
            # Visio has no AutomationSecurity or Application.Run (see -VisioRunMacro).
            if ($VisioRunMacro) { $app.Visible = $true }
            $file = $app.Documents.OpenEx($target, 2 + 8 + $(if ($VisioRunMacro) { 0 } else { 0x80 })) # visOpenRO + visOpenDontList (+ visOpenMacrosDisabled)
        }
        try {
            $project = $file.VBProject
            $components = @($project.VBComponents | ForEach-Object { $_.Name })
            $references = @($project.References | ForEach-Object { "$($_.Name):$($_.IsBroken)" })
            $acceptLines = $project.VBComponents.Item('Accept').CodeModule.Lines(1, 3)
            if ($hostName -eq 'visio' -and -not $VisioRunMacro) {
                $check = 'not run: macros disabled (use -VisioRunMacro)'
                $ok = $true
            } elseif ($hostName -eq 'visio') {
                $file.ExecuteLine('ThisDocument.Title = Accept.Check() & " " & CStr(ThisDocument.DocumentAnswer())')
                $check = $file.Title
                $ok = $check -eq "$expected 42"
            } else {
                $check = if ($hostName -eq 'word') { $app.Run('Accept.Check') } else { $app.Run("$($file.Name)!Accept.Check") }
                $ok = $check -eq $expected
            }
            $ok = $ok -and $acceptLines -like '*Public Function Check() As String*' -and
                @($references | Where-Object { $_ -like '*:True' }).Count -eq 0
            $results += [ordered]@{ host = $hostName; ok = $ok; project = $project.Name; components = $components; references = $references; check = $check }
        } finally {
            if ($hostName -eq 'word') { $file.Close(0) }
            elseif ($hostName -eq 'visio') { $file.Saved = $true; $file.Close() }
            else { $file.Close() }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($file)
        }
    } finally {
        if ($owned) { $app.Quit() }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}
$results | ConvertTo-Json -Depth 4
if (@($results | Where-Object { -not $_.ok }).Count -gt 0) { exit 1 }
