param([string]$Tools, [string]$What, [string]$D)
$out = Join-Path ([IO.Path]::GetTempPath()) ('b' + [guid]::NewGuid().ToString('N')); [void](New-Item -ItemType Directory $out)
$t = [Diagnostics.Stopwatch]::StartNew(); $n = 0
switch ($What) {
    'Merge'  { $n = @(& "$Tools/Merge-Excel.ps1" "$D/d48" "$out/m.xlsx" 6>$null 3>$null).Count }
    'Merge8' { $n = @(& "$Tools/Merge-Excel.ps1" @(Get-ChildItem "$D/d48" -Recurse -File | Select-Object -First 8 | ForEach-Object FullName) "$out/m.xlsx" 6>$null 3>$null).Count }
    'Join'   { $n = @(& "$Tools/Join-ExcelTable.ps1" "$D/d48" "$out/j.xlsx" 6>$null 3>$null).Count }
}
'{0} {1}' -f $t.ElapsedMilliseconds, $n
