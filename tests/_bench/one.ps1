param([string]$Tools, [string]$What, [string]$D)
$out = Join-Path ([IO.Path]::GetTempPath()) ('b' + [guid]::NewGuid().ToString('N')); [void](New-Item -ItemType Directory $out)
$t = [Diagnostics.Stopwatch]::StartNew(); $n = 0
switch ($What) {
    'Check'     { $n = @(& "$Tools/Test-ExcelDeliverable.ps1" "$D/d48" -OutXlsx "$out/o.xlsx" 6>$null 3>$null).Count }
    'CmpDiff'   { $n = @(& "$Tools/Compare-Excel.ps1" "$D/d48" "$D/r48" -OutXlsx "$out/o.xlsx" -OutHtml "$out/o.html" 6>$null 3>$null).Count }
    'CmpSame'   { $n = @(& "$Tools/Compare-Excel.ps1" "$D/d48" "$D/s48" -OutXlsx "$out/o.xlsx" -OutHtml "$out/o.html" 6>$null 3>$null).Count }
    'Cmp1'      { $f = @(Get-ChildItem "$D/d48" -Recurse -File -Filter 'DD02*')[0].FullName; $n = @(& "$Tools/Compare-Excel.ps1" $f ($f -replace 'd48', 'r48') -OutHtml "$out/o.html" 6>$null 3>$null).Count }
    'Search'    { $n = @(& "$Tools/Search-Excel.ps1" '\d{4}' "$D/d48" 6>$null 3>$null).Count }
    'ReplaceW'  { $n = @(& "$Tools/Replace-Excel.ps1" '受注' '販売' "$D/d48" -WhatIf 6>$null 3>$null).Count }
    'Consist'   { $n = @(& "$Tools/Test-DesignConsistency.ps1" "$D/d48" 6>$null 3>$null).Count }
    'Markdown'  { $n = @(& "$Tools/Export-ExcelToMarkdown.ps1" "$D/d48" 6>$null 3>$null).Count }
    'Merge'     { $n = @(& "$Tools/Merge-Excel.ps1" "$D/d48" "$out/m.xlsx" 6>$null 3>$null).Count }
    'Join'      { $n = @(& "$Tools/Join-ExcelTable.ps1" "$D/d48" "$out/j.xlsx" 6>$null 3>$null).Count }
}
'{0} {1}' -f $t.ElapsedMilliseconds, $n
