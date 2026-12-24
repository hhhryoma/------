param([int]$Seed)
Import-Module "$PSScriptRoot/../../tools/ExcelTools.psm1" -DisableNameChecking
if($Seed -eq 1){ foreach($p in '受注番号','受注番号|受注日','受注(番号|日)','(受注|発注)','(受注|発注)(番号|日付)','ORDER_[A-Z]+','^受注','見つからない.*語$','\d{4}','[A-Z]{3}','受注?番号','受注+番','(受注)?番号','(受注){0,2}番','(受注){2}','受注|','(受注|)番号','(?i)受注','(?<n>受注)番','(?=受注)番号','(?!受注)番号','受注(?!番号)','\(仮\)','a\.b','1\.2|3','12(3|4)','\u53D7注','\p{IsHiragana}+番号','受注\s*番号','[受注]番','[^]a]受注','[]a]受注','[a-z-[aeiou]]受注','(a)\1受注','{名前}','x{2}y','x{0}y','=受注','受注\n番号','T_[A-Z]+_ID','\bID\b','') { '{0} → {1}' -f $p,((@(Get-RegexRequiredWord $p) -join ' / ') -replace '^$','（なし）') } }
$r=[Random]::new($Seed*7919); $abc='a','b','1','受','注','_','-','.','(','{','}','}',' ','K','#',']','$','^'
function Pick($a){ $a[$r.Next($a.Count)] }
function Gen($d){
  $n=$r.Next(1,5); $rx='';$ex=''
  for($i=0;$i -lt $n;$i++){
    $k=$r.Next(12); $a='';$e=''
    if($k -lt 6 -or $d -le 0){ $c=Pick $abc; $e=$c; $a=[regex]::Escape($c); if($c -eq '}' -or $c -eq ']'){ $a=Pick $c,('\'+$c) } }
    elseif($k -eq 6){ $a=Pick '[ab]','[^a]','[]a]','[^]b]','[a\]b]','[\d_]','[1-9]'; $e=Pick 'a','b','1',']','注' }
    elseif($k -eq 7){ $a=Pick '\d','\w','.','\S','\s?','\u53D7','\x61','\p{Lu}'; $e=Pick '1','a','受','K' }
    elseif($k -eq 8){ $a=Pick '^','$','\b','(?!b)','(?=.)','(?<=a)','(?<!注)','(?!受注)'; $e='' }
    else { $m=$r.Next(1,4); $ps=@();$es=@(); for($j=0;$j -lt $m;$j++){ $g=Gen ($d-1); $ps+=$g[0];$es+=$g[1] }; $a=(Pick '(','(?:')+($ps -join '|')+')'; $e=Pick $es }
    if($r.Next(4) -eq 0 -and $a -notmatch '^(\^|\$|\\b|\\s\?)$'){ $q=Pick @(@('*',0),@('*',2),@('+',1),@('+',2),@('?',0),@('?',1),@('{2}',2),@('{0,2}',0),@('{0}',0),@('{1,}',1),@('{1,3}?',2),@('*?',0),@('+?',1)); $a+=$q[0]; $e=$e*$q[1] }
    $rx+=$a;$ex+=$e }
  ,@($rx,$ex) }
$opt=[Text.RegularExpressions.RegexOptions]'CultureInvariant, IgnoreCase'; $sw=[Diagnostics.Stopwatch]::StartNew(); $n=0;$hit=0;$got=0;$bad=0
while($sw.Elapsed.TotalSeconds -lt 45){ $g=Gen 3; try{ $x=[regex]::new($g[0],$opt,[TimeSpan]::FromSeconds(1)) }catch{ continue }
  $n++; $w=@(Get-RegexRequiredWord $g[0]); if($w.Count -eq 0){continue}; $got++
  $lx=[regex]::new((@($w|%{[regex]::Escape($_)}) -join '|'),$opt)
  foreach($t in $g[1],($g[1].ToUpper()),('a'+$g[1]+'1'),($g[1].Replace('a','').Replace('受','')),-join(1..12|%{Pick $abc}),-join(1..30|%{Pick $abc})){ try{$ok=$x.IsMatch($t)}catch{continue}; if($ok){ $hit++; if(-not $lx.IsMatch($t)){ $bad++; if($bad -le 5){ "漏れ: [$($g[0])] 語 [$($w -join '/')] 文字 [$t]" } } } } }
"乱数 $Seed`: 正規表現 $n 個（語あり $got）、一致 $hit 回、漏れ $bad"
