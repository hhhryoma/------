param($Dir, $In, $Out, [int] $Top = 26)
$global:PS_ = New-Object System.Collections.Stack; $global:PC_ = 0.0; $global:PT_ = @{}; $global:PI_ = @{}; $global:PN_ = @{}
$sw = [Diagnostics.Stopwatch]::StartNew(); & "$Dir/Merge-Excel.ps1" $In $Out 6>$null 3>$null | Out-Null
'計測 全体 {0} ms' -f $sw.ElapsedMilliseconds
$global:PT_.Keys | Sort-Object { -$global:PT_[$_] } | Select-Object -First $Top | ForEach-Object { '計測   {0,-30} 自分 {1,6:N0}  合計 {2,7:N0}  {3,7} 回' -f $_, $global:PT_[$_], $global:PI_[$_], $global:PN_[$_] }
