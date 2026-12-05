param(
    [ValidateSet('word', 'powerpoint')][string[]]$Hosts = @('word', 'powerpoint'),
    [string]$WorkDirectory = (Join-Path ([IO.Path]::GetTempPath()) "ole2-vba-acceptance-$PID")
)
# Puts a createVbaProject output into copies of Office-saved .docm/.pptm files,
# opens them through COM, reads the modules back and runs a macro. Never
# changes Trust Center or registry settings; stops when access is not trusted.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$apps = @{ word = @{ name = 'Word'; process = 'WINWORD'; template = 'word-modules.docm'; folder = 'word' }
           powerpoint = @{ name = 'PowerPoint'; process = 'POWERPNT'; template = 'powerpoint-modules.pptm'; folder = 'ppt' } }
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
    $app = New-Object -ComObject "$($spec.name).Application"
    $owned = @(Get-Process -Name $spec.process -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id }).Count -eq 1
    try {
        $app.AutomationSecurity = 1 # this automation session only; lets Application.Run execute
        if ($hostName -eq 'word') {
            $app.Visible = $false; $app.DisplayAlerts = 0
            $file = $app.Documents.Open($target, $false, $true)
        } else {
            $file = $app.Presentations.Open($target, -1, 0, 0) # read-only, untitled no, no window
        }
        try {
            $components = @($file.VBProject.VBComponents | ForEach-Object { $_.Name })
            $references = @($file.VBProject.References | ForEach-Object { "$($_.Name):$($_.IsBroken)" })
            $check = if ($hostName -eq 'word') { $app.Run('Accept.Check') } else { $app.Run("$($file.Name)!Accept.Check") }
            $results += [ordered]@{ host = $hostName; ok = ($check -eq $expected); components = $components; references = $references; check = $check }
        } finally {
            if ($hostName -eq 'word') { $file.Close(0) } else { $file.Close() }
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
