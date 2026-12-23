$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
1..12 | ForEach-Object { New-Item -ItemType Directory "data/many/p$_" -Force | Out-Null; Copy-Item data/sst/*.xlsx "data/many/p$_" }
"PowerShell $($PSVersionTable.PSVersion)"
$w2 = -join [char[]](0x5728,0x5EAB,0x5F15,0x5F53)
foreach ($k in 1..3) {
    $global:T = @{}; $global:L0 = 0; $global:L1 = 0
    $sw = [Diagnostics.Stopwatch]::StartNew(); $r = @(& ./p/Search-Excel.ps1 $w2 data/many -NoExcel 6>$null); $all = $sw.Elapsed.TotalMilliseconds
    'total {0:N0} : {1}' -f $all, (($T.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { '{0} {1:N0}' -f $_.Key, $_.Value }) -join ' / ')
}
