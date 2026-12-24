param([string]$Tool,[string]$Dir,[string]$Pat='受注番号',[int]$Loop=3)
$ErrorActionPreference='Stop'
$files=@(Get-ChildItem -LiteralPath $Dir -Recurse -File -Filter *.xlsx | ForEach-Object { $_.FullName })
function Med($b){ $t=foreach($i in 1..$Loop){ $sw=[Diagnostics.Stopwatch]::StartNew(); $script:n=& $b; $sw.Elapsed.TotalSeconds }; ($t|Sort-Object)[[int][math]::Floor($Loop/2)] }
$null=& $Tool $Pat $files[0] 6>$null
$s=Med { @(& $Tool $Pat $Dir 6>$null).Count }; "計測 $($files.Count) ファイル 1 つずつ: $('{0:n2}' -f $s) 秒 $script:n 件"
foreach($w in 2,3,4){
 $s=Med {
  $q=New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'; for($i=0;$i -lt $files.Count;$i+=8){ $q.Enqueue([string[]]$files[$i..([math]::Min($i+7,$files.Count-1))]) }
  $jobs=foreach($k in 1..$w){ $ps=[powershell]::Create(); [void]$ps.AddScript({ param($t,$p,$q) $x=$null; while($q.TryDequeue([ref]$x)){ & $t $p $x 6>$null } }).AddArgument($Tool).AddArgument($Pat).AddArgument($q); [pscustomobject]@{P=$ps;H=$ps.BeginInvoke()} }
  $c=0; foreach($j in $jobs){ $c+=$j.P.EndInvoke($j.H).Count; $j.P.Dispose() }; $c }
 "計測 $($files.Count) ファイル 同時 ${w}: $('{0:n2}' -f $s) 秒 $script:n 件" }
