param($Base)
$ErrorActionPreference='Stop'; [Console]::OutputEncoding=[Text.Encoding]::UTF8
$b=$PSScriptRoot; $r=$PWD.Path; $new="$r/tools/Search-Excel.ps1"; $old="$Base/tools/Search-Excel.ps1"
"計測 $($PSVersionTable.PSVersion) CPU $([Environment]::ProcessorCount)"
foreach($a in @('b480','受注番号'),@('b480','\d{4}'),@('b96','受注番号'),@('b96','見つからない語'),@('uniq','受注'),@('uniq','見つからない語')) { & $b/q.ps1 "$r/$($a[0])" $a[1] $new $old }
"計測 比べる"
& $b/cmp3.ps1 0 1 "$r/mixed" "$r/ahead" 150 "$Base/tools"
& $b/cmp3.ps1 0 1 "$r/sst1" "$r/tools" 60 "$Base/tools"
# 止まらないか: 同時に読む検索を何度も続ける（途中でやめるものも）
$sw=[Diagnostics.Stopwatch]::StartNew(); $k=0; $bad=0; $want=@(& $old '受注' "$r/mixed" -NoExcel 6>$null 3>$null).Count
while($sw.Elapsed.TotalSeconds -lt 60){ $k++; $n=@(& "$r/ahead/Search-Excel.ps1" '受注' "$r/mixed" -NoExcel 6>$null 3>$null).Count; if($n -ne $want){$bad++}; $null=& "$r/ahead/Search-Excel.ps1" '受注' "$r/mixed" -NoExcel 6>$null 3>$null | Select-Object -First 3 }
"計測 続けて $k 回 / 件数の違い $bad / $want 件"
