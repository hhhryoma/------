$OutputEncoding=[Console]::OutputEncoding=[Text.Encoding]::UTF8
$new="$PSScriptRoot/../../tools/Search-Excel.ps1"; $old="$PSScriptRoot/../../base/tools/Search-Excel.ps1"; $d="$PSScriptRoot/salesS.xlsx"
$pats='受注番号','完了','サンプル1\d\d$','受注(番号|日)','(受注|発注)(番号|日付)','ORDER_[A-Z]+','見つからない.*語$','\d{4}'
foreach($s in $new,$old){ foreach($i in 1,2){ $null=& $s '受注.' $d 6>$null } }
foreach($k in $pats){ $r=@(); foreach($s in $new,$old){ $t=@(); foreach($i in 1..5){ $sw=[Diagnostics.Stopwatch]::StartNew(); $h=@(& $s $k $d 6>$null); $t+=$sw.Elapsed.TotalSeconds}; $r+=('{0:n2} 秒 {1} 件' -f ($t|Sort-Object)[2],$h.Count) }; "計測 $k | 今 $($r[0]) | 前 $($r[1])" }
$bad=0;$n=0
foreach($dir in "$PSScriptRoot/../../docs","$PSScriptRoot/../fixtures","$PSScriptRoot/../../edge"){ foreach($p in $pats+'^受注','(受注|)番号','I[DX]','\bID\b','SUM\(','=SUM\(','E\d+','N/A$','受注(?!番号)','[^受]注','TR[UV]E','が$','受注','ID','受注|ID','12','時間','受注!A\d','<受注>.*','改行\s+受注','x000D.*'){ foreach($o in @{},@{IgnoreWidth=$true}){
 $a=foreach($s in $old,$new){ ,(@(& $s $p $dir @o 6>$null 3>$null | ForEach-Object { ($_.Path,$_.Sheet,$_.Cell,$_.Kind,$_.Text,$_.Name) -join "`t" }) -join "`n") }
 $n++; if($a[0] -cne $a[1]){ $bad++; "違い: $p $dir" } } } }
"突き合わせ: 条件 $n / 違い $bad"
