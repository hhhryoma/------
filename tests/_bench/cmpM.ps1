param([int] $Shard, [int] $Of, [int] $Count, [string] $Old, [string] $New, [string] $Mix)
$files = @(Get-ChildItem $Mix -File | Sort-Object Name | ForEach-Object FullName)
$opts = @(@{}, @{}, @{ SkipHiddenSheets = $true }, @{ SheetNamePattern = '一覧|定義|Sheet' }, @{ SheetNameExclude = '表紙|1' }, @{ NoExcel = $true })
$tmp = Join-Path ([IO.Path]::GetTempPath()) "cmpM_$Shard"; New-Item -ItemType Directory -Force $tmp | Out-Null
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Get-Parts([string] $F) { $r = [ordered]@{}; if (-not (Test-Path -LiteralPath $F)) { return $r }; $z = [IO.Compression.ZipFile]::OpenRead($F); $m = [Security.Cryptography.MD5]::Create(); foreach ($e in $z.Entries) { $s = $e.Open(); $r[$e.FullName] = [BitConverter]::ToString($m.ComputeHash($s)); $s.Dispose() }; $z.Dispose(); $r }
$bad = 0; $ok = 0; $made = 0; $sheets = 0
for ($i = $Shard; $i -lt $Count; $i += $Of) {
    $rnd = New-Object Random (1000 + $i)
    $n = $rnd.Next(1, 9); $pick = @(); while ($pick.Count -lt $n) { $pick += $files[$rnd.Next($files.Count)] }
    $o = $opts[$rnd.Next($opts.Count)]
    if ($i % 40 -eq 0) { $pick = @($Mix) }
    $res = foreach ($t in $Old, $New) {
        $out = Join-Path $tmp 'out.xlsx'; Remove-Item -LiteralPath $out -ErrorAction SilentlyContinue
        $log = ''
        try { $rows = @(& "$t/Merge-Excel.ps1" $pick $out @o 3>&1 6>&1); $log = ($rows | ForEach-Object { if ($_ -isnot [System.Management.Automation.InformationalRecord] -and $_ -isnot [System.Management.Automation.InformationRecord]) { $_ | ConvertTo-Json -Compress } else { "$_" } }) -join "`n" } catch { $log = 'ERR ' + $_.Exception.Message }
        ,@($log, (Get-Parts $out))
    }
    $a, $b = $res
    $diff = @(); if ($a[0] -cne $b[0]) { $diff += 'log' }
    if ((@($a[1].Keys) -join '|') -cne (@($b[1].Keys) -join '|')) { $diff += 'names' }
    foreach ($k in $a[1].Keys) { if ($a[1][$k] -ne $b[1][$k]) { $diff += $k } }
    if ($a[1].Count) { $made++; $sheets += @($a[1].Keys | Where-Object { $_ -like 'xl/worksheets/sheet*' }).Count }
    if ($diff.Count) { $bad++; if ($bad -le 3) { "計測 違い #$i $($diff[0..5] -join ', ') :: $($pick -join ' ; ')"; if ($diff[0] -eq 'log') { $a[0].Substring(0, [Math]::Min(600, $a[0].Length)); '---'; $b[0].Substring(0, [Math]::Min(600, $b[0].Length)) } } } else { $ok++ }
}
"計測 shard $Shard : 同じ $ok / 違う $bad（保存できた組 $made、シート $sheets）"
