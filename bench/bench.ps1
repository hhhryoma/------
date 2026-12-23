$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
1..12 | ForEach-Object { New-Item -ItemType Directory "data/many/p$_" -Force | Out-Null; Copy-Item data/sst/*.xlsx "data/many/p$_" }
"PowerShell $($PSVersionTable.PSVersion)"
$w1 = -join [char[]](0x9867,0x5BA2,0x30B3,0x30FC,0x30C9)   # kokyaku-code
$w2 = -join [char[]](0x5728,0x5EAB,0x5F15,0x5F53)          # none
$cases = @(@('none', $w2, 'data/many'), @('word', $w1, 'data/many'), @('all', '.', 'data/many'), @('none', $w2, 'data/listS.xlsx'), @('word1', ($w1 + '1'), 'data/listS.xlsx'), @('123', '123', 'data/listS.xlsx'), @('all', '.', 'data/listS.xlsx'), @('none', $w2, 'data/gridS.xlsx'), @('word1', ($w1 + '1'), 'data/gridS.xlsx'))
foreach ($c in $cases) {
    $line = '{0,-6} {1,-16}' -f $c[0], $c[2]
    foreach ($v in 'old', 'new') {
        $best = 1e9
        foreach ($i in 1..3) { $sw = [Diagnostics.Stopwatch]::StartNew(); $r = @(& "./$v/Search-Excel.ps1" $c[1] $c[2] -NoExcel 6>$null); $best = [math]::Min($best, $sw.Elapsed.TotalSeconds) }
        $line += '  {0} {1,6:N2}s ({2})' -f $v, $best, $r.Count
    }
    $line
}
