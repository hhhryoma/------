$ErrorActionPreference = 'Stop'
. { } 
$root = 'C:\lp'; New-Item -ItemType Directory -Force $root | Out-Null
$src = Join-Path $PSScriptRoot 'fixtures\replace\shared.xlsx'
Copy-Item $src "$root\short.xlsx"
$deep = $root; while ($deep.Length -lt 280) { $deep += '\' + ('d' * 40) }
[void][IO.Directory]::CreateDirectory('\\?\' + $deep)
[IO.File]::Copy($src, '\\?\' + $deep + '\deep.xlsx')
$mid = 'C:\lp2'; while ($mid.Length -lt 236) { $mid += '\' + ('e' * 20) }
[void][IO.Directory]::CreateDirectory('\\?\' + $mid)
[IO.File]::Copy($src, '\\?\' + $mid + '\' + ('f' * 30) + '.xlsx')
"PS $($PSVersionTable.PSVersion) deep=$($deep.Length) mid=$($mid.Length)"
foreach ($d in $root, 'C:\lp2') {
  $o = @(& (Join-Path $PSScriptRoot '..\tools\Search-Excel.ps1') '.' $d -Target Value -NoExcel 6>&1 3>&1)
  "== $d"
  $o | Where-Object { $_ -is [Management.Automation.WarningRecord] } | ForEach-Object { 'WARN ' + $_ }
  $o | Where-Object { $_ -is [Management.Automation.InformationRecord] } | ForEach-Object { 'HOST ' + $_ }
  ($o | Where-Object { $_.PSObject.Properties['Location'] } | Group-Object File | ForEach-Object { 'HIT ' + $_.Count + ' len=' + $_.Name.Length }) 
}

"== replace"
$o = @(& (Join-Path $PSScriptRoot '..\tools\Replace-Excel.ps1') '.' 'x' 'C:\lp2' -Target Value -WhatIf 6>&1 3>&1)
$o | Where-Object { $_ -is [Management.Automation.WarningRecord] } | ForEach-Object { 'WARN ' + $_ }
$o | Where-Object { $_.PSObject.Properties['Result'] } | Group-Object Result | ForEach-Object { 'HIT ' + $_.Count + ' ' + $_.Name + ' ' + $_.Group[0].Detail }
