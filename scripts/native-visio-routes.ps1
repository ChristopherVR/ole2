# Runs native-visio-routes-worker.ps1 on a list of cases with a time limit. Only the started processes are stopped.
param([Parameter(Mandatory)][string]$ListPath,[Parameter(Mandatory)][string]$OutPath,[int]$Seconds=110,[string]$SavePath)
$proof="$OutPath.proof";if(Test-Path $proof){Remove-Item $proof}
$a=@('-STA','-NoProfile','-File',"$PSScriptRoot\native-visio-routes-worker.ps1",'-ListPath',$ListPath,'-OutPath',$OutPath,'-ProofPath',$proof)
if($SavePath){$a+=@('-SavePath',$SavePath)}
$t=Start-Process pwsh -ArgumentList $a -NoNewWindow -PassThru -RedirectStandardError "$OutPath.err"
$ok=$t.WaitForExit($Seconds*1000);if(-not $ok){Stop-Process -Id $t.Id;'TIMEOUT'}
if(Test-Path $proof){$p=Get-Content -Raw $proof|ConvertFrom-Json;$o=Get-Process -Id $p.processId -ErrorAction SilentlyContinue;if($o -and $o.StartTime.ToUniversalTime().Ticks -eq $p.startTicks -and $o.Path -eq $p.executable){if(-not $o.WaitForExit(5000)){Stop-Process -Id $o.Id;'killed owned Visio'}};Remove-Item $proof}
Get-Content "$OutPath.err"
