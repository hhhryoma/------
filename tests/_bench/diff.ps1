param([string]$Base, [string]$New, [string]$D, [int]$Part, [int]$Of)
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$cases=@( @{}, @{OutXlsx='x.xlsx'}, @{OutHtml='h.html'}, @{CompareFormat=$true;OutHtml='h.html'}, @{CheckHistory=$true;OutHistory='c.csv';Ignore=@('表記')}, @{Ignore=@('表記','版情報');OutXlsx='x.xlsx'}, @{KeyColumn=@('No','項目ID','項目名');OutHtml='h.html'}, @{NoRowAlign=$true;OutXlsx='x.xlsx'}, @{NoColumnAlign=$true;CompareFormat=$true;CheckHistory=$true}, @{OutMarkedDir='marked'}, @{CheckHistory=$true;HistorySheet='改訂';OutHistory='c.csv';OutHtml='h.html'} )
$check = @( @{}, @{ Words = '受注|確定|\d{4}' }, @{ RequirePageNumber = $true; HeaderFooterText = '社外秘'; Zoom = 85 }, @{ FileNamePattern = '^DD\d\d_'; AllowedNames = 'a|b'; OutXlsx = 'x.xlsx' } )
$jobs = @(foreach ($c in $cases) { , @('Compare-Excel.ps1', $c) }) + @(foreach ($c in $check) { , @('Test-ExcelDeliverable.ps1', $c) })
function Read-All($p) { $z = [IO.Compression.ZipFile]::OpenRead($p); try { foreach ($e in $z.Entries) { $r = New-Object IO.StreamReader($e.Open()); $e.FullName + "`n" + $r.ReadToEnd(); $r.Dispose() } } finally { $z.Dispose() } }
$bad = 0; $global:TestAhead = 0; $n = 0; $lines = 0
for ($i = $Part; $i -lt $jobs.Count; $i += $Of) {
    $n++
    $res = @(foreach ($t in $Base, $New) {
        $w = Join-Path $D "out$Part"; if (Test-Path $w) { Remove-Item -Recurse -Force $w }; [void](New-Item -ItemType Directory $w)
        $o = @{}; foreach ($k in $jobs[$i][1].Keys) { $o[$k] = $jobs[$i][1][$k]; if (@('OutXlsx', 'OutHtml', 'OutHistory', 'OutMarkedDir') -contains $k) { $o[$k] = Join-Path $w $o[$k] } }
        $a = @("$D/cv/new"); if ($jobs[$i][0] -eq 'Compare-Excel.ps1') { $a = @("$D/cv/old", "$D/cv/new") }
        $err = ''; $r = @(); try { $r = @(& "$t/$($jobs[$i][0])" @a @o *>&1) } catch { $err = $_.Exception.Message }
        $out = New-Object Collections.Generic.List[string]; $out.Add("E:$err")
        foreach ($x in $r) { if ($x -is [Management.Automation.WarningRecord] -or $x -is [Management.Automation.InformationRecord] -or $x -is [Management.Automation.ErrorRecord]) { $out.Add("$($x.GetType().Name):$x") }
            else { $out.Add((($x.PSObject.Properties | ForEach-Object { "$($_.Name)=" + $(if ($_.Value -is [string] -or $null -eq $_.Value) { $_.Value } else { ConvertTo-Json $_.Value -Compress -Depth 4 }) }) -join "`t")) } }
        foreach ($f in Get-ChildItem $w -Recurse -File | Sort-Object FullName) { $out.Add('F:' + $f.FullName); if (@('.xlsx', '.xlsm') -contains $f.Extension) { foreach ($q in Read-All $f.FullName) { $out.Add($q) } } else { $out.Add([regex]::Replace([IO.File]::ReadAllText($f.FullName), '"created":"[^"]*"', '')) } }
        , $out.ToArray() })
    $a = $res[0]; $b = $res[1]; $lines += $a.Count
    if (($a -join "`n") -cne ($b -join "`n")) { $bad++; "計測 違い: $($jobs[$i][0]) $(ConvertTo-Json $jobs[$i][1] -Compress)"; $m = 0
        for ($q = 0; $q -lt [Math]::Max($a.Count, $b.Count) -and $m -lt 3; $q++) { $x = [string]$a[$q]; $y = [string]$b[$q]; if ($x -cne $y) { $m++; $p = 0; while ($p -lt $x.Length -and $p -lt $y.Length -and $x[$p] -ceq $y[$p]) { $p++ }; $p = [Math]::Max(0, $p - 60); foreach ($s in $x, $y) { $l = [Math]::Max(0, [Math]::Min(200, $s.Length - $p)); '計測   ' + $(if ($l) { $s.Substring($p, $l) }) } } } }
}
"計測 比較 $Part : 条件 $n / 違い $bad / 出力 $lines 行 / 同時 $global:TestAhead"
