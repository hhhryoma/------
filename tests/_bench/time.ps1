param([string]$Base, [string]$New, [string]$D)
$exe = (Get-Process -Id $PID).Path
"計測 $($PSVersionTable.PSVersion) コア $([Environment]::ProcessorCount)"
foreach ($w in 'Check', 'CmpDiff', 'CmpSame', 'Cmp1', 'Search', 'ReplaceW', 'Consist', 'Markdown', 'Merge', 'Join') {
    $r = @{ 0 = @(); 1 = @() }
    $reps = 3; if (@('ReplaceW', 'Consist', 'Markdown', 'Merge', 'Join') -contains $w) { $reps = 1 }
    for ($k = 0; $k -lt $reps; $k++) { foreach ($v in 0, 1) { $r[$v] += [string](& $exe -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot/one.ps1" @($Base, $New)[$v] $w $D | Select-Object -Last 1) } }
    "計測 $w 前: $($r[0] -join ' / ')  今: $($r[1] -join ' / ')"
}
