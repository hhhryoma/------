param([int] $Shard, [int] $Of, [int] $Count, [string] $Old, [string] $New, [string[]] $Dirs)
# 前の版と、つなげた結果（オブジェクトの列名・値・型、表示と警告、保存した xlsx の全パーツ）を比べる
$pools = @($Dirs | ForEach-Object { , @(Get-ChildItem -LiteralPath $_ -File -Recurse | Sort-Object FullName | ForEach-Object FullName) })
$opts = @(@{}, @{}, @{}, @{ SkipHiddenSheets = $true }, @{ SheetNamePattern = '課題|一覧|定義' }, @{ SheetNameExclude = '表紙|1' }, @{ NoExcel = $true }, @{ Header = @('件名') }, @{ Header = @('No', '状態') }, @{ Header = @('項目名', '項目ID') }, @{ Header = @('予定 開始') }, @{ Header = @('版数', '改訂日') })
$tmp = Join-Path ([IO.Path]::GetTempPath()) "cmpJ_$Shard"; New-Item -ItemType Directory -Force $tmp | Out-Null
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Get-Parts([string] $F) { $r = [ordered]@{}; if (-not (Test-Path -LiteralPath $F)) { return $r }; $z = [IO.Compression.ZipFile]::OpenRead($F); $m = [Security.Cryptography.MD5]::Create(); foreach ($e in $z.Entries) { $s = $e.Open(); $r[$e.FullName] = [BitConverter]::ToString($m.ComputeHash($s)); $s.Dispose() }; $z.Dispose(); $r }
$bad = 0; $ok = 0; $made = 0; $lines = 0; $errors = 0
for ($i = $Shard; $i -lt $Count; $i += $Of) {
    $rnd = New-Object Random (5000 + $i)
    $files = $pools[$rnd.Next($pools.Count)]
    $n = $rnd.Next(1, 9); $pick = @(); while ($pick.Count -lt $n) { $pick += $files[$rnd.Next($files.Count)] }
    $o = $opts[$rnd.Next($opts.Count)]
    if ($i % 30 -eq 0) { $pick = @($Dirs[$i / 30 % $Dirs.Count]) }
    $res = foreach ($t in $Old, $New) {
        $out = Join-Path $tmp 'out.xlsx'; Remove-Item -LiteralPath $out -ErrorAction SilentlyContinue
        $sb = New-Object Text.StringBuilder; $rowsN = 0
        try {
            foreach ($x in @(& "$t/Join-ExcelTable.ps1" $pick $out @o 3>&1 6>&1)) {
                if ($x -is [System.Management.Automation.WarningRecord] -or $x -is [System.Management.Automation.InformationRecord]) { [void]$sb.AppendLine("$x") }
                else { $rowsN++; foreach ($p in $x.PSObject.Properties) { [void]$sb.Append($p.Name).Append('=').Append($(if ($null -eq $p.Value) { 'null' } else { $p.Value.GetType().Name })).Append(':').Append([string]$p.Value).Append('|') }; [void]$sb.AppendLine() }
            }
        } catch { [void]$sb.AppendLine('ERR ' + $_.Exception.Message); if ($t -eq $Old) { $errors++ } }
        , @($sb.ToString(), (Get-Parts $out), $rowsN)
    }
    $a, $b = $res
    $diff = @(); if ($a[0] -cne $b[0]) { $diff += 'log' }
    if ((@($a[1].Keys) -join '|') -cne (@($b[1].Keys) -join '|')) { $diff += 'names' }
    foreach ($k in $a[1].Keys) { if ($a[1][$k] -ne $b[1][$k]) { $diff += $k } }
    if ($a[1].Count) { $made++ }; $lines += $a[2]
    if ($diff.Count) { $bad++; if ($bad -le 2) { "違い #$i $($diff[0..5] -join ', ') :: $($pick -join ' ; ') $($o.Keys)"; if ($diff[0] -eq 'log') { $x = $a[0] -split "`n"; $y = $b[0] -split "`n"; for ($k = 0; $k -lt [Math]::Max($x.Count, $y.Count); $k++) { if ($x[$k] -cne $y[$k]) { "前: $($x[$k])"; "今: $($y[$k])"; break } } } } } else { $ok++ }
}
"shard $Shard : 同じ $ok / 違う $bad（保存 $made・行 $lines・エラー $errors）"
