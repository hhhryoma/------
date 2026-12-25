param([string] $Tools, [string] $In, [int] $Top = 26)
# 新しいプロセスの 1 回目だけを測る（包んだツール）
$global:PS_=[Collections.Generic.Stack[double]]::new(); $global:PC_=0.0; $global:PT_=@{}; $global:PI_=@{}; $global:PN_=@{}
$sw=[Diagnostics.Stopwatch]::StartNew(); $null = & "$Tools/Join-ExcelTable.ps1" $In "$PSScriptRoot/jc.xlsx" 6>$null 3>$null; $all=$sw.Elapsed.TotalMilliseconds
"1 回目 全体 $([int]$all) ms（包んだ関数の外 $([int]($all-$global:PC_)) ms）"
$PT_.GetEnumerator()|Sort-Object Value -Descending|Select-Object -First $Top|%{ '  {0,-34} 自分 {1,6:n0}  合計 {2,7:n0}  {3,7} 回' -f $_.Key,$_.Value,$PI_[$_.Key],$PN_[$_.Key] }
