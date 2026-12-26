# Opens every .vsd in -Dir in one new invisible Visio and writes a JSON snapshot next to each.
# -Reopen also saves a copy, opens that and compares the snapshots. Only the started process is stopped.
param([Parameter(Mandatory)][string]$Dir,[string]$Filter='*.vsd',[switch]$Reopen,[switch]$Brief,[switch]$Workspace,[int]$Seconds=90,[string]$Script='native-visio-batch-worker.ps1')
$dir=(Resolve-Path $Dir).Path;$list="$dir\_list.txt";Get-ChildItem $dir -Filter $Filter|Where-Object Name -notlike '*-resaved.vsd'|ForEach-Object FullName|Set-Content $list
$proof="$dir\_proof.json";if(Test-Path $proof){Remove-Item $proof}
$a=@('-STA','-NoProfile','-File',"$PSScriptRoot\$Script",'-ListPath',$list,'-OutDir',$dir,'-ProofPath',$proof);if($Reopen){$a+='-Reopen'};if($Brief){$a+='-Brief'};if($Workspace){$a+='-Workspace'}
$t=Start-Process pwsh -ArgumentList $a -NoNewWindow -PassThru -RedirectStandardOutput "$dir\_out.txt" -RedirectStandardError "$dir\_err.txt"
$ok=$t.WaitForExit($Seconds*1000);if(-not $ok){Stop-Process -Id $t.Id}
if(Test-Path $proof){$p=Get-Content -Raw $proof|ConvertFrom-Json;$o=Get-Process -Id $p.processId -ErrorAction SilentlyContinue;if($o -and $o.StartTime.ToUniversalTime().Ticks -eq $p.startTicks -and $o.Path -eq $p.executable){if(-not $o.WaitForExit(5000)){Stop-Process -Id $o.Id;'killed owned Visio'}}}
Get-Content "$dir\_out.txt","$dir\_err.txt";if(-not $ok){'TIMEOUT'}
