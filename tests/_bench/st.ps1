param([string] $Tools, [string] $In)
$global:ST_=@(); $global:SW_=[Diagnostics.Stopwatch]::StartNew(); $null = & "$Tools/Join-ExcelTable.ps1" $In "$PSScriptRoot/js.xlsx" 6>$null 3>$null
$prev=0; $o=foreach($m in $ST_){ '{0} {1}' -f $m[0],($m[1]-$prev); $prev=$m[1] }; "全体 $($SW_.ElapsedMilliseconds) ms: " + ($o -join ' / ')
