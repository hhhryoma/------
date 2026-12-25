param([string]$Base, [string]$New, [string]$D)
$exe = (Get-Process -Id $PID).Path
"計測 $($PSVersionTable.PSVersion) コア $([Environment]::ProcessorCount)"
foreach ($w in 'Merge', 'Merge8', 'Join') {
    $r = @{ 0 = @(); 1 = @() }
    for ($k = 0; $k -lt 3; $k++) { foreach ($v in 0, 1) { $r[$v] += [string](& $exe -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot/one.ps1" @($Base, $New)[$v] $w $D | Select-Object -Last 1) } }
    "計測 $w 前: $($r[0] -join ' / ')  今: $($r[1] -join ' / ')"
}
