param([string] $Old, [string] $New, [string[]] $Dirs)
# ConvertTo-DesignBooks の結果を、前の版と比べる（並び順・Labels・数の印まで）
function ConvertTo-Dump($Books) {
    $sb = New-Object Text.StringBuilder
    foreach ($p in $Books.Keys) { $b = $Books[$p]; [void]$sb.AppendLine("B $p|$($b.File)|$($b.Path)")
        foreach ($s in $b.Sheets.Keys) { $g = $b.Sheets[$s]; [void]$sb.AppendLine("S $s " + ($g.Rows -join ',') + " $($g.Rows.GetType().Name)")
            foreach ($r in $g.Rows) { [void]$sb.AppendLine("R $r " + ($g.Cols[$r] -join ',') + " $($g.Cols[$r].GetType().Name) C " + ((@($g.Cells[$r].Keys) | ForEach-Object { "$_=" + $g.Cells[$r][$_] }) -join '¦') + ' L ' + ((@($g.Labels[$r].Keys) | ForEach-Object { "$_=" + $g.Labels[$r][$_] }) -join '¦') + ' V ' + (@($g.Labels[$r].Values) -join '¦') + ' N ' + (@($(if ($g.Numbers[$r]) { $g.Numbers[$r].Keys | Sort-Object })) -join ',')) } } }
    $sb.ToString()
}
$dump = @{}; $total = 0
foreach ($t in $Old, $New) {
    $m = Import-Module "$t/ExcelTools.psm1" -Force -DisableNameChecking -PassThru
    $all = foreach ($d in $Dirs) { foreach ($opt in @{}, @{ FillMerged = $true }) { $hits = @(& "$Old/Search-Excel.ps1" -Pattern '\S' -Path $d -Target Value @opt -NoExcel 6>$null 3>$null)
        Import-Module "$t/ExcelTools.psm1" -Force -DisableNameChecking
        ConvertTo-Dump (ConvertTo-DesignBooks $hits)
        ConvertTo-Dump (ConvertTo-DesignBooks @($hits | Get-Random -Count $hits.Count -SetSeed 5)); $total += $hits.Count } }
    $dump[$t] = $all -join "`n"
}
"DesignBooks: 同じ=$($dump[$Old] -ceq $dump[$New]) 長さ $($dump[$Old].Length) のべ $total 件"
