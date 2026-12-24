param($Dir,$Pat,$New,$Old)
function K($r){ ($r|%{ ($_.File,$_.Location,$_.Sheet,$_.Cell,$_.Kind,$_.Text,$_.Name,$_.Path,$_.Number) -join "`t" }) -join "`n" }
$f=@(Get-ChildItem $Dir -Recurse -File)[0].FullName
foreach($s in $Old,$New){ $null=& $s $Pat $f 6>$null }
$o=foreach($s in $Old,$New){ $e=99.0; foreach($k in 1..3){ $sw=[Diagnostics.Stopwatch]::StartNew(); $r=@(& $s $Pat $Dir 6>$null); $e=[math]::Min($e,$sw.Elapsed.TotalSeconds) }; [pscustomobject]@{E=$e;N=$r.Count;K=(K $r)} }
"計測 $(Split-Path $Dir -Leaf) $Pat | 前 $('{0:n2}' -f $o[0].E) 秒 | 今 $('{0:n2}' -f $o[1].E) 秒 | $($o[1].N) 件 | 同じ: $($o[0].K -ceq $o[1].K)"
