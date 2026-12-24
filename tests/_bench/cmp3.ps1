param([int]$Part,[int]$Of,[string]$Dir,[string]$New='/home/user/------/tools',[int]$Limit=150,[string]$Old)
$cases=New-Object System.Collections.Generic.List[object]
foreach($o in @{},@{CaseSensitive=$true},@{SimpleMatch=$true},@{IgnoreWidth=$true},@{Target='Value';FillMerged=$true;IncludeWord=$true}) {
 foreach($p in '受注','id','si','t','r','preserve','12','a&b','受注|ID','受注(番号|在庫)','^受注','改行\n受注','注$','在庫番号','[a-z]+ID','x0041','見つからない','ID番号','&','<','>','\d','.','A','K','ss','時間','SUM') { $cases.Add(@($p,$o)) } }
$bad=0;$n=0;$tot=0;$warn=0; $sw=[Diagnostics.Stopwatch]::StartNew()
for($i=$Part;$i -lt $cases.Count;$i+=$Of){ if($sw.Elapsed.TotalSeconds -gt $Limit){ "時間切れ: $i から先"; break }
 $c=$cases[$i]; $o=$c[1]; $res=foreach($v in $Old,$New){ $err=''; $r=@(); try { $r=@(& "$v/Search-Excel.ps1" $c[0] $Dir @o 6>$null 3>&1) } catch { $err=$_.Exception.Message }
    ,(@($r|%{ if($_ -is [System.Management.Automation.WarningRecord]){$warn++;"W:$_"}else{ $tot++; ($_.GetType().Name,$_.File,$_.Location,$_.Sheet,$_.Cell,$_.Kind,$_.Text,$_.Name,$_.Path,$_.Number) -join "`t" } })+"E:$err") }
  $n++; $a=$res[0] -join "`n"; $b=$res[1] -join "`n"; if($a -cne $b){ $bad++; if($bad -le 3){ "違い: [$($c[0])] $(($o.Keys|%{"$_=$($o[$_])"}) -join ',')"; Compare-Object $res[0] $res[1] -CaseSensitive|Select-Object -First 5|%{ "   $($_.SideIndicator) $($_.InputObject)" } } } }
"同時に読んだ回数 $AheadStarted  $(Split-Path $Dir -Leaf) $Part`: 条件 $n / 違い $bad / 結果 $tot 件 / 警告 $warn"
