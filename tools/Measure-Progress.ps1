[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string[]] $Path = @('.'),

    [datetime] $AsOf = (Get-Date).Date,

    [string] $Holidays,

    [string] $SheetNamePattern,

    [string] $Headers,

    [string] $FillTemplate,

    [string] $OutFile,

    [string] $OutXlsx,

    [string] $OutGantt,

    [ValidateSet('Auto', 'Day', 'Week')]
    [string] $GanttUnit = 'Auto',

    [string[]] $Exclude,

    [switch] $NoExcel
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
$searchScript = Join-Path $PSScriptRoot 'Search-Excel.ps1'

if (-not $Headers) { $Headers = Join-Path $PSScriptRoot 'progress/WBSの見出し.csv' }
foreach ($name in @('Headers', 'Holidays', 'FillTemplate', 'OutFile', 'OutXlsx', 'OutGantt')) {
    $v = Get-Variable -Name $name -ValueOnly
    if ($v) { Set-Variable -Name $name -Value $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($v) }
}
if ($OutXlsx -and [System.IO.Path]::GetExtension($OutXlsx) -ne '.xlsx') { throw "-OutXlsx の拡張子は .xlsx にしてください: $OutXlsx" }
if ($OutGantt) {
    if ([System.IO.Path]::GetExtension($OutGantt) -ne '.xlsx') { throw "-OutGantt の拡張子は .xlsx にしてください: $OutGantt" }
    # 進捗管理票には実績を記入していくので、上書きしない
    if (Test-Path -LiteralPath $OutGantt) { throw "-OutGantt のファイルがすでにあります（記入した実績を消さないよう、上書きしません）: $OutGantt" }
}
# 読まないファイル（週次報告の前の週の報告など。フォルダならその中のすべて）
$excludeSet = Get-FilePathSet $Exclude
if ($FillTemplate) {
    if (-not (Test-Path -LiteralPath $FillTemplate)) { throw "テンプレートが見つかりません: $FillTemplate" }
    if (-not $OutFile) { throw '-FillTemplate には、書き込んだテンプレートの保存先（-OutFile）も指定してください' }
    if ([System.IO.Path]::GetExtension($OutFile) -ne '.xlsx') { throw "-OutFile の拡張子は .xlsx にしてください: $OutFile" }
    if (Test-Path -LiteralPath $OutFile) { throw "-OutFile のファイルがすでにあります: $OutFile" }
}

Update-TypeData -TypeName 'Progress.Task' -DefaultDisplayPropertySet WbsNo, Task, Owner, Progress, PlannedProgress, Delay, Status -Force -WhatIf:$false

$nfkc = [System.Text.NormalizationForm]::FormKC
# 日付は、Windows の地域の設定（和暦など）によらず西暦で書く
$invariant = [System.Globalization.CultureInfo]::InvariantCulture
$AsOf = $AsOf.Date

# ---------------------------------------------------------------- 設定・休日・営業日


$candidates = @{}
foreach ($r in (Read-CsvFile $Headers @('項目', '見出し') 'WBS の見出し')) {
    $field = ([string]$r.'項目').Trim()
    if ($field) { $candidates[$field] = @(([string]$r.'見出し') -split '\|' | ForEach-Object { ConvertTo-Label $_ } | Where-Object { $_ }) }
}
$fields = @('WBS番号', 'タスク', '担当', '予定開始', '予定終了', '予定工数', '実績開始', '実績終了', '見込終了', '進捗率', '実績工数', '先行')
foreach ($f in $fields) { if (-not $candidates.ContainsKey($f)) { $candidates[$f] = @() } }
foreach ($f in @('タスク', '予定開始', '予定終了')) { if ($candidates[$f].Count -eq 0) { throw "WBS の見出しに「$f」の行がありません: $Headers" } }

function ConvertTo-Date {
    #     日付の文字（2026/10/1・2026-10-01・2026年10月1日・10/1(水)）を日付にする（無ければ $null）。年の無い日付は -AsOf の前後半年の年にする
    #     読めない文字は ExcelTools.psm1 の ConvertTo-DateValue でも読む（和暦の令和8年10月1日・R8.10.1 など）
    param([string] $Text)
    $t = ([string]$Text).Normalize($nfkc).Trim()
    if (-not $t) { return $null }
    # 日付の書式の無いセルの日付（値だけ貼り付けた日付など）は、Excel のシリアル値（46331 など。1970〜2099 年）として読む
    $serial = 0.0
    if ($t -match '^\d{5}(\.\d+)?$' -and [double]::TryParse($t, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$serial) -and $serial -ge 25569 -and $serial -lt 73051) {
        return ([datetime]'1899-12-30').AddDays([math]::Floor($serial))
    }
    try {
        $m = [regex]::Match($t, '(\d{4})\s*[/\-.年]\s*(\d{1,2})\s*[/\-.月]\s*(\d{1,2})')
        if ($m.Success) { return New-Object DateTime ([int]$m.Groups[1].Value), ([int]$m.Groups[2].Value), ([int]$m.Groups[3].Value) }
        $m = [regex]::Match($t, '^(\d{1,2})\s*[/月]\s*(\d{1,2})')
        if ($m.Success) {
            $d = New-Object DateTime $AsOf.Year, ([int]$m.Groups[1].Value), ([int]$m.Groups[2].Value)
            if (($d - $AsOf).TotalDays -gt 183) { $d = $d.AddYears(-1) } elseif (($AsOf - $d).TotalDays -gt 183) { $d = $d.AddYears(1) }
            return $d
        }
    }
    catch { }
    return ConvertTo-DateValue $Text $AsOf
}

function ConvertTo-Number {
    param([string] $Text)
    $t = ([string]$Text).Normalize($nfkc).Trim() -replace '[,\s]', ''
    $n = 0.0
    if ([double]::TryParse($t, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return $n }
    return $null
}

function ConvertTo-Rate {
    #     進捗率（45%・0.45・45・完了・完了済み・済み）を 0～1 にする
    param([string] $Text)
    $t = ([string]$Text).Normalize($nfkc).Trim()
    if (-not $t) { return $null }
    if ($t -match '^(完了(済み?)?|済み?)$') { return 1.0 }
    $percent = $t.EndsWith('%')
    $n = ConvertTo-Number ($t.TrimEnd('%'))
    if ($null -eq $n) { return $null }
    if ($percent -or $n -gt 1) { $n = $n / 100 }
    return [math]::Max(0.0, [math]::Min(1.0, $n))
}

function Test-TotalRow {
    #     合計・小計の行か（WBS 番号かタスクが「合計」「小計」「計」「Total」など。「設計」のように計を含むだけのものは違う）
    param($Values)
    foreach ($text in @($Values['WBS番号'], $Values['タスク'])) {
        if ((([string]$text).Normalize($nfkc) -replace '\s', '') -match '^(総?合計|小計|総計|計|(sub|grand)?total)$') { return $true }
    }
    return $false
}

$holidaySet = New-Object 'System.Collections.Generic.HashSet[datetime]'
if ($Holidays) {
    # 内閣府の「国民の祝日」の CSV（Shift_JIS）など、1 列目が日付の CSV
    foreach ($line in ((Read-TextFile $Holidays) -split "\r?\n")) {
        $d = ConvertTo-Date (($line -split ',')[0].Trim('"'))
        if ($d) { [void]$holidaySet.Add($d.Date) }
    }
}

function Test-BusinessDay {
    param([datetime] $Day)
    return $Day.DayOfWeek -ne [DayOfWeek]::Saturday -and $Day.DayOfWeek -ne [DayOfWeek]::Sunday -and -not $holidaySet.Contains($Day.Date)
}

function Get-BusinessDays {
    #     From から To までの営業日の数（両端を含む）
    param([datetime] $From, [datetime] $To)
    $n = 0
    for ($d = $From.Date; $d -le $To.Date; $d = $d.AddDays(1)) { if (Test-BusinessDay $d) { $n++ } }
    return $n
}

function Get-BusinessDayDiff {
    #     A から B まで何営業日後か（B が前なら負）
    param([datetime] $A, [datetime] $B)
    if ($B -gt $A) { return Get-BusinessDays $A.AddDays(1) $B }
    if ($B -lt $A) { return -(Get-BusinessDays $B.AddDays(1) $A) }
    return 0
}

function Add-BusinessDays {
    param([datetime] $Day, [int] $Count)
    $d = $Day.Date
    while ($Count -gt 0) { $d = $d.AddDays(1); if (Test-BusinessDay $d) { $Count-- } }
    return $d
}

function Get-BusinessDayOnOrAfter {
    #     その日か、その後の最初の営業日
    param([datetime] $Day)
    $d = $Day.Date
    for ($i = 0; $i -lt 366 -and -not (Test-BusinessDay $d); $i++) { $d = $d.AddDays(1) }
    return $d
}

# ---------------------------------------------------------------- WBS を読む


$rows = New-Object System.Collections.Generic.List[object]

function Resolve-HeaderMap {
    #     見出しの行（1 行、または「予定」「実績」などの見出しの下に「開始」「終了」がある 2 行）から、項目 → 列番号
    param($Grid, [int] $Row, [int] $Upper)
    $maps = New-Object System.Collections.Generic.List[hashtable]
    if ($Upper) {
        # 上の行の見出しは、結合されていることが多いので右へ続くものとして下の行の見出しとつなげる
        $joined = @{}
        $upperCols = @($Grid.Cols[$Upper])
        foreach ($c in $Grid.Cols[$Row]) {
            $u = @($upperCols | Where-Object { $_ -le $c })
            if ($u.Count -gt 0) { $joined[$Grid.Labels[$Upper][$u[-1]] + $Grid.Labels[$Row][$c]] = $c }
        }
        $maps.Add($joined)
    }
    $plain = @{}
    foreach ($c in $Grid.Cols[$Row]) { $l = $Grid.Labels[$Row][$c]; if (-not $plain.ContainsKey($l)) { $plain[$l] = $c } }
    $maps.Add($plain)
    if ($Upper) {
        $above = @{}
        foreach ($c in $Grid.Cols[$Upper]) { $l = $Grid.Labels[$Upper][$c]; if (-not $above.ContainsKey($l)) { $above[$l] = $c } }
        $maps.Add($above)
    }
    $map = @{}; $used = @{}
    foreach ($f in $fields) {
        foreach ($cand in $candidates[$f]) {
            $col = $null
            foreach ($m in $maps) { if ($m.ContainsKey($cand) -and -not $used.ContainsKey($m[$cand])) { $col = $m[$cand]; break } }
            if ($col) { $map[$f] = $col; $used[$col] = $true; break }
        }
    }
    return $map
}

# ガントチャート（予定開始・予定終了の列が無く、タスクの右に日付の見出しが並ぶ表）は、タスクの行のセルの塗りつぶし（バー）から日付を読む
$ganttLog = New-Object System.Collections.Generic.List[string]
$ganttNoBars = New-Object System.Collections.Generic.List[string]
$planWord = '^(予定|計画|予|計|(?i:plan(ned)?))$'
$actualWord = '^(実績|実|(?i:actuals?))$'

function ConvertTo-GanttDay {
    #     ガントチャートの日付の見出しのセルを読む（読めなければ $null）。戻り値: @{ Year（無ければ 0）; Month（無ければ 0）; Day }
    #       2026/10/01（日付のセル）・10/1・10/1(水)・10月1日・10/5～（週の見出し）、月の行の下の 1・1日・1(水)
    param([string] $Text)
    # 週の見出しの「～」から後ろと「週」、後ろの曜日（(水)・(Wed)）は読み飛ばす
    $t = (([string]$Text).Normalize($nfkc) -replace '\s', '') -replace '[~〜].*$', '' -replace '週$', '' -replace '\([^)]*\)$', ''
    $m = [regex]::Match($t, '^(\d{4})[/\-.年](\d{1,2})[/\-.月](\d{1,2})日?$')
    if ($m.Success) { return @{ Year = [int]$m.Groups[1].Value; Month = [int]$m.Groups[2].Value; Day = [int]$m.Groups[3].Value } }
    $m = [regex]::Match($t, '^(\d{1,2})[/月](\d{1,2})日?$')
    if ($m.Success) { return @{ Year = 0; Month = [int]$m.Groups[1].Value; Day = [int]$m.Groups[2].Value } }
    $m = [regex]::Match($t, '^(\d{1,2})日?$')
    if ($m.Success -and [int]$m.Groups[1].Value -ge 1) { return @{ Year = 0; Month = 0; Day = [int]$m.Groups[1].Value } }
    return $null
}

function ConvertTo-GanttMonth {
    #     ガントチャートの月の行のセル（2026年10月・2026/10・10月・日付のセル・10/5 の週の見出し）の年と月（読めなければ $null。年が無ければ 0）
    param([string] $Text)
    $t = (([string]$Text).Normalize($nfkc) -replace '\s', '') -replace '[~〜].*$', '' -replace '週$', '' -replace '\([^)]*\)$', ''
    $m = [regex]::Match($t, '^(\d{4})[/\-.年](\d{1,2})(月(\d{1,2}日)?|[/\-.]\d{1,2})?$')
    if ($m.Success) { $y = [int]$m.Groups[1].Value; $mo = [int]$m.Groups[2].Value }
    else {
        $m = [regex]::Match($t, '^(\d{1,2})(月|/\d{1,2})$')
        if (-not $m.Success) { return $null }
        $y = 0; $mo = [int]$m.Groups[1].Value
    }
    if ($mo -lt 1 -or $mo -gt 12) { return $null }
    return @{ Year = $y; Month = $mo }
}

function Resolve-GanttDates {
    #     続いた列の日付の見出し（ConvertTo-GanttDay に列番号 Col を足したもの）を、左から日付にする。日だけの見出しの月は月の行（Months）の
    #     左にある見出し（結合したセル）から決め、同じ月の見出しの中で日が戻れば次の月にする。年の無い見出しは前の列の年（先頭は BaseYear）にし、
    #     前の列の日付より前なら次の年にする。日付にできない・増えない・31 日より空くところで止める。戻り値: 日付の一覧
    param($Days, $Months, [int] $BaseYear)
    $dates = New-Object System.Collections.Generic.List[datetime]
    $prev = $null; $prevLabel = 0
    foreach ($l in $Days) {
        $y = $l.Year; $mo = $l.Month; $label = $prevLabel
        if (-not $mo) {
            $mm = $null
            foreach ($x in $Months) { if ($x.Col -le $l.Col) { $mm = $x } }
            if ($mm -and $mm.Col -ne $prevLabel) { $y = $mm.Year; $mo = $mm.Month; $label = $mm.Col }
            elseif ($prev) {
                $y = $prev.Year; $mo = $prev.Month
                if ($l.Day -le $prev.Day) { $mo++; if ($mo -gt 12) { $mo = 1; $y++ } }
            }
            else { break }
        }
        $explicit = $y -gt 0
        if (-not $explicit) { if ($prev) { $y = $prev.Year } else { $y = $BaseYear } }
        try {
            $d = New-Object DateTime $y, $mo, $l.Day
            if ($prev -and $d -le $prev -and -not $explicit) { $d = New-Object DateTime ($y + 1), $mo, $l.Day }
        }
        catch { break }
        if ($prev -and ($d -le $prev -or ($d - $prev).TotalDays -gt 31)) { break }
        $dates.Add($d); $prev = $d; $prevLabel = $label
    }
    return , $dates
}

function Get-GanttColumns {
    #     Row の行の、FromCol より右に続いて並ぶ日付の見出し（日付が増えていく 3 列以上のうち、いちばん長いもの）。
    #     日だけの見出しの月は、上の 3 行までのうち月の見出しのある、いちばん近い行で決める。年の無い見出しは、ガントチャートの期間が
    #     基準日にいちばん近くなる年（基準日の年と前後 1 年）にする。戻り値: @{ Row; Cols = 列番号; Dates = 日付 }（無ければ $null）
    param($Grid, [int] $Row, [int] $FromCol)
    $segments = New-Object System.Collections.Generic.List[object]
    $seg = $null; $last = 0
    foreach ($c in $Grid.Cols[$Row]) {
        if ($c -le $FromCol) { continue }
        $day = ConvertTo-GanttDay $Grid.Cells[$Row][$c]
        if (-not $day) { $seg = $null; continue }
        $day['Col'] = $c
        if (-not $seg -or $c -ne $last + 1) { $seg = New-Object System.Collections.Generic.List[object]; $segments.Add($seg) }
        $seg.Add($day); $last = $c
    }
    if ($segments.Count -eq 0) { return $null }
    $months = @()
    for ($r = $Row - 1; $r -ge $Row - 3; $r--) {
        if (-not $Grid.Cols.ContainsKey($r)) { continue }
        $found = @(foreach ($c in $Grid.Cols[$r]) { if ($c -gt $FromCol) { $mm = ConvertTo-GanttMonth $Grid.Cells[$r][$c]; if ($mm) { $mm['Col'] = $c; $mm } } })
        if ($found.Count -gt 0) { $months = $found; break }
    }
    $best = $null
    foreach ($seg in $segments) {
        $i = 0
        while ($i -lt $seg.Count) {
            $rest = $seg.GetRange($i, $seg.Count - $i)
            $dates = $null; $gap = 0
            foreach ($y in @($AsOf.Year, ($AsOf.Year - 1), ($AsOf.Year + 1))) {
                $d = Resolve-GanttDates $rest $months $y
                if ($d.Count -eq 0) { continue }
                $g = 0
                if ($AsOf -lt $d[0]) { $g = ($d[0] - $AsOf).TotalDays } elseif ($AsOf -gt $d[$d.Count - 1]) { $g = ($AsOf - $d[$d.Count - 1]).TotalDays }
                if ($null -eq $dates -or $g -lt $gap) { $dates = $d; $gap = $g }
            }
            if ($null -eq $dates) { $i++; continue }
            if ($dates.Count -ge 3 -and (-not $best -or $dates.Count -gt $best.Dates.Count)) {
                $best = @{ Row = $Row; Cols = @(for ($k = 0; $k -lt $dates.Count; $k++) { $rest[$k].Col }); Dates = $dates.ToArray() }
            }
            $i += $dates.Count
        }
    }
    return $best
}

function Find-GanttTable {
    #     タスクの見出しのある行（Headers: @{ Row; Map }）のうち、上下 3 行までに日付の見出しが並ぶもの（下はタスクの行より前だけ）。
    #     戻り値: @{ Row（見出しの最後の行）; Map; Cols; Dates }（無ければ $null）
    param($Grid, $Headers)
    foreach ($h in $Headers) {
        $taskCol = $h.Map['タスク']
        $best = $null
        foreach ($r in $Grid.Rows) {
            if ($r -lt $h.Row - 3) { continue }
            if ($r -gt $h.Row + 3) { break }
            if ($r -gt $h.Row -and $Grid.Cells[$r].ContainsKey($taskCol) -and $Grid.Cells[$r][$taskCol].Trim()) { break }
            $g = Get-GanttColumns $Grid $r $taskCol
            if ($g -and (-not $best -or $g.Dates.Count -gt $best.Dates.Count)) { $best = $g }
        }
        if ($best) { return @{ Row = [math]::Max($h.Row, $best.Row); Map = $h.Map; Cols = $best.Cols; Dates = $best.Dates } }
    }
    return $null
}

function Read-GanttBars {
    #     ガントチャートのタスクの行の、塗りつぶしたセル（バー）の最初と最後の列の日付を読む（.xlsx / .xlsm）。各列は、次の列の日付の前日まで
    #     （1 列の日数（いちばん多い日付の間隔）まで）の期間で、バーの最初の列の期間の最初の営業日から、最後の列の期間の最後の営業日までにする。
    #     バーにしない色: 白、タスク名のセルと同じ色（行全体の色）、土日・休日の列か、ほとんど（8 割以上）のタスクの行を塗った列にしか無い色
    #     （土日・祝日・今日の線など）と、土日・休日の列でほとんどの行を塗った色（土日の色がバーと同じとき）。
    #     「予定」「実績」の列があり、予定の行のすぐ下に実績の行が続く表は、実績の行のバーを実績にする（実績の行はタスクとして数えない）。
    #     戻り値: @{ Dates = 行番号 → @{ Plan; Actual }（最初と最後の日。バーが無ければ $null）; Skip = 実績の行; Actual = 実績の行があるか; Step = 1 列の日数 }。
    #     予定のバーが 1 つも無ければ $null
    param([string] $FilePath, [string] $SheetName, $Grid, $Gantt)
    $taskCol = $Gantt.Map['タスク']
    $cols = $Gantt.Cols; $dates = $Gantt.Dates; $n = $cols.Count
    $below = @($Grid.Rows | Where-Object { $_ -gt $Gantt.Row })

    # 予定・実績の列（区分）: 予定の行のすぐ下に実績の行が続く、ガントチャートの左の列
    $kindOf = $null; $bestPairs = 0
    $kindCols = @{}
    foreach ($r in $below) { foreach ($c in $Grid.Cols[$r]) { if ($c -lt $cols[0] -and $c -ne $taskCol) { $kindCols[$c] = $true } } }
    foreach ($c in $kindCols.Keys) {
        $kinds = @{}
        foreach ($r in $below) {
            $l = $Grid.Labels[$r][$c]
            if ($l -match $planWord) { $kinds[$r] = 'plan' } elseif ($l -match $actualWord) { $kinds[$r] = 'actual' }
        }
        $actuals = @($kinds.Keys | Where-Object { $kinds[$_] -eq 'actual' })
        $pairs = @($actuals | Where-Object { $kinds[$_ - 1] -eq 'plan' }).Count
        if ($pairs -gt $bestPairs -and $pairs * 2 -ge $actuals.Count) { $bestPairs = $pairs; $kindOf = $kinds }
    }
    $records = New-Object System.Collections.Generic.List[int]
    $actualOf = @{}; $skip = @{}
    foreach ($r in $below) {
        if (-not ([string]$Grid.Cells[$r][$taskCol]).Trim()) { continue }
        if ($kindOf -and $kindOf[$r] -eq 'actual' -and $kindOf[$r - 1] -eq 'plan') { $skip[$r] = $true; continue }
        $records.Add($r)
        if ($kindOf -and $kindOf[$r] -eq 'plan' -and $kindOf[$r + 1] -eq 'actual') { $actualOf[$r] = $r + 1 }
    }
    if ($records.Count -eq 0) { return $null }
    $rows = New-Object System.Collections.Generic.List[int]
    foreach ($r in $records) { $rows.Add($r); if ($actualOf.ContainsKey($r)) { $rows.Add($actualOf[$r]) } }

    try {
        $pkg = Open-ZipPackage $FilePath
        try {
            $parts = Get-WorkbookSheetParts $pkg
            if (-not $parts.Sheets.Contains($SheetName)) { return $null }
            $styles = Read-StyleFills -Package $pkg -PartName $parts.StylesPart
            $fills = Read-SheetFills -Package $pkg -PartName $parts.Sheets[$SheetName] -Fills $styles -Rows $rows.ToArray() -FromCol ([math]::Min($taskCol, $cols[0])) -ToCol $cols[$n - 1]
        }
        finally { $pkg.Zip.Dispose() }
    }
    catch { Write-Warning ('{0}「{1}」: ガントチャートの塗りつぶしを読めません: {2}' -f [System.IO.Path]::GetFileName($FilePath), $SheetName, $_.Exception.Message); return $null }
    # 白の塗りつぶしは塗りつぶし無しと同じに見えるので、バーにしない（バーを白で塗って消したセルなど）
    foreach ($line in $fills.Values) { foreach ($c in @($line.Keys)) { if ($line[$c] -eq '白' -or $line[$c] -eq '背景1') { $line.Remove($c) } } }

    # 1 列の日数と、各列の期間の最後の日。土日・休日だけの列
    $stepCount = @{}
    for ($i = 1; $i -lt $n; $i++) { $s = [int]($dates[$i] - $dates[$i - 1]).TotalDays; $stepCount[$s] = 1 + [int]$stepCount[$s] }
    $step = @($stepCount.Keys | Sort-Object @{ e = { $stepCount[$_] }; Descending = $true }, @{ e = { $_ } })[0]
    $ends = New-Object datetime[] $n
    $business = New-Object bool[] $n
    for ($i = 0; $i -lt $n; $i++) {
        $len = $step
        if ($i -lt $n - 1) { $len = [math]::Min($len, [int]($dates[$i + 1] - $dates[$i]).TotalDays) }
        $ends[$i] = $dates[$i].AddDays($len - 1)
        for ($d = $dates[$i]; $d -le $ends[$i]; $d = $d.AddDays(1)) { if (Test-BusinessDay $d) { $business[$i] = $true; break } }
    }

    # 列ごとに、塗った行の数と、いちばん多い色。営業日の、塗った行が 8 割に満たない列にある色をバーの色とする
    $rowColor = @{}
    foreach ($r in $rows) { $rowColor[$r] = [string]$fills[$r][$taskCol] }
    $full = New-Object bool[] $n
    $top = New-Object string[] $n
    $barColor = @{}
    for ($i = 0; $i -lt $n; $i++) {
        $count = @{}; $filled = 0
        foreach ($r in $rows) {
            $k = $fills[$r][$cols[$i]]
            if (-not $k -or $k -eq $rowColor[$r]) { continue }
            $filled++; $count[$k] = 1 + [int]$count[$k]
        }
        $full[$i] = $rows.Count -ge 3 -and $filled -ge 0.8 * $rows.Count
        if ($count.Count -gt 0) { $top[$i] = @($count.Keys | Sort-Object @{ e = { $count[$_] }; Descending = $true })[0] }
        if ($business[$i] -and -not $full[$i]) { foreach ($k in $count.Keys) { $barColor[$k] = $true } }
    }

    $result = @{}; $any = $false
    foreach ($r in $records) {
        $spans = @{ Plan = $r }
        if ($actualOf.ContainsKey($r)) { $spans['Actual'] = $actualOf[$r] }
        $one = @{ Plan = $null; Actual = $null }
        foreach ($kind in @($spans.Keys)) {
            $line = $fills[$spans[$kind]]
            $own = $rowColor[$spans[$kind]]
            $a = -1; $b = -1
            for ($i = 0; $i -lt $n; $i++) {
                $k = $line[$cols[$i]]
                if (-not $k -or $k -eq $own -or -not $barColor.ContainsKey($k)) { continue }
                if (-not $business[$i] -and $full[$i] -and $k -eq $top[$i]) { continue }
                if ($a -lt 0) { $a = $i }
                $b = $i
            }
            if ($a -lt 0) { continue }
            $from = $dates[$a]
            for ($d = $dates[$a]; $d -le $ends[$a]; $d = $d.AddDays(1)) { if (Test-BusinessDay $d) { $from = $d; break } }
            $to = $ends[$b]
            for ($d = $ends[$b]; $d -ge $dates[$b]; $d = $d.AddDays(-1)) { if (Test-BusinessDay $d) { $to = $d; break } }
            $one[$kind] = @($from, $to)
            if ($kind -eq 'Plan') { $any = $true }
        }
        $result[$r] = $one
    }
    if (-not $any) { return $null }
    return @{ Dates = $result; Skip = $skip; Actual = ($actualOf.Count -gt 0); Step = $step }
}

function Test-OutputBook {
    #     WBS ではないブックか: このツール（-OutXlsx）・週次報告の結果（「WBS の場所」の列がある「タスク」のシート）と、
    #     スケジュール遅延リカバリ計画のテンプレート（「02_遅延状況」「08_週次モニタリング」のシート。-FillTemplate で書き込んだものも）。
    #     WBS と同じフォルダに置いても、タスク（記入例の行も）として読まない
    param($Book)
    if ($Book.Sheets.Contains('02_遅延状況') -and $Book.Sheets.Contains('08_週次モニタリング')) { return $true }
    if ($Book.Sheets.Contains('タスク')) {
        $grid = $Book.Sheets['タスク']
        if ($grid.Rows.Count -gt 0 -and @($grid.Labels[$grid.Rows[0]].Values) -contains 'WBSの場所') { return $true }
    }
    return $false
}

$files = New-Object System.Collections.Generic.List[string]
$csvFiles = New-Object System.Collections.Generic.List[object]
$outputBooks = New-Object System.Collections.Generic.List[string]
foreach ($p in $Path) {
    $items = @(Get-PathItem $p)
    if ($items.Count -eq 0) { Write-Warning "見つかりません: $p"; continue }
    foreach ($item in $items) {
        if ($item.PSIsContainer) { $files.Add($item.FullName) }
        elseif ($item.Extension -eq '.csv') { $csvFiles.Add($item) }
        else { $files.Add([System.Management.Automation.WildcardPattern]::Escape($item.FullName)) }
    }
}
if ($files.Count -gt 0) {
    $searchArgs = @{ Pattern = '\S'; Path = $files.ToArray(); Target = 'Value'; NoRecurse = $true }
    if ($SheetNamePattern) { $searchArgs['SheetNamePattern'] = $SheetNamePattern }
    if ($NoExcel) { $searchArgs['NoExcel'] = $true }
    $hits = @(& $searchScript @searchArgs 6>$null | Where-Object { -not ($excludeSet.Contains([string]$_.Path) -or ($OutGantt -and [string]::Equals($_.Path, $OutGantt, [System.StringComparison]::OrdinalIgnoreCase)) -or ($OutXlsx -and [string]::Equals($_.Path, $OutXlsx, [System.StringComparison]::OrdinalIgnoreCase)) -or ($OutFile -and [string]::Equals($_.Path, $OutFile, [System.StringComparison]::OrdinalIgnoreCase)) -or ($FillTemplate -and [string]::Equals($_.Path, $FillTemplate, [System.StringComparison]::OrdinalIgnoreCase))) })
    $books = ConvertTo-DesignBooks $hits
    foreach ($book in $books.Values) {
        if (Test-OutputBook $book) { $outputBooks.Add($book.File); continue }
        foreach ($sheetName in $book.Sheets.Keys) {
            $grid = $book.Sheets[$sheetName]
            $header = $null; $map = $null; $prev = 0
            # タスクの見出しだけがある行（ガントチャートの見出しの候補。最初の 20 行まで）
            $taskHeaders = New-Object System.Collections.Generic.List[object]
            foreach ($row in $grid.Rows) {
                $m = Resolve-HeaderMap $grid $row 0
                if (-not ($m['タスク'] -and $m['予定開始'] -and $m['予定終了']) -and $prev -eq $row - 1) { $m = Resolve-HeaderMap $grid $row $prev }
                if ($m['タスク'] -and $m['予定開始'] -and $m['予定終了']) { $header = $row; $map = $m; break }
                if ($m['タスク'] -and $taskHeaders.Count -lt 20) { $taskHeaders.Add(@{ Row = $row; Map = $m }) }
                $prev = $row
            }
            $bars = $null
            if (-not $header) {
                # 予定開始・予定終了の列が無い表は、タスクの右に日付の見出しが並ぶガントチャートなら、セルの塗りつぶし（バー）から読む。
                # .xls / .xlsb（Excel で読む）は塗りつぶしを読めないので、今までどおり読まない
                if ($taskHeaders.Count -eq 0 -or @('.xlsx', '.xlsm') -notcontains [System.IO.Path]::GetExtension($book.Path).ToLowerInvariant()) { continue }
                $gantt = Find-GanttTable $grid $taskHeaders
                if (-not $gantt) { continue }
                $bars = Read-GanttBars $book.Path $sheetName $grid $gantt
                if (-not $bars) { $ganttNoBars.Add(('{0}「{1}」' -f $book.File, $sheetName)); continue }
                $header = $gantt.Row; $map = $gantt.Map
                $unit = '{0} 日' -f $bars.Step
                if ($bars.Step -eq 1) { $unit = '1 日' } elseif ($bars.Step -eq 7) { $unit = '1 週' }
                $note = ''
                $actualFields = @(@('実績開始', '実績終了') | Where-Object { -not $map[$_] })
                if ($bars.Actual -and $actualFields.Count -gt 0) { $note = '（「実績」の行から{0}も）' -f ($actualFields -join '・') }
                $ganttLog.Add(('読み取り（ガントチャート）: {0}「{1}」の {2}〜{3} 列（1 列 {4}）の塗りつぶしから、{5}を読みました{6}' -f $book.File, $sheetName,
                        (ConvertTo-ColumnName $gantt.Cols[0]), (ConvertTo-ColumnName $gantt.Cols[-1]), $unit, ((@(@('予定開始', '予定終了') | Where-Object { -not $map[$_] })) -join '・'), $note))
            }
            foreach ($row in @($grid.Rows | Where-Object { $_ -gt $header })) {
                $cells = $grid.Cells[$row]
                $v = @{}
                foreach ($f in $map.Keys) { $v[$f] = [string]$cells[$map[$f]] }
                if (-not $v['タスク'].Trim()) { continue }
                if ($bars) {
                    # 列の日付があれば列の日付を使い、列が無い（空の）項目だけバーの日付にする。実績の行のバーは作業した日までで、
                    # 途中のタスクと見分けられないので、実績終了日にするのは進捗率が 100%（完了）のタスクだけ
                    if ($bars.Skip.ContainsKey($row)) { continue }
                    $d = $bars.Dates[$row]
                    if (-not $d) { $d = @{} }
                    $fromBars = @{ '予定開始' = $d.Plan; '予定終了' = $d.Plan; '実績開始' = $d.Actual; '実績終了' = $d.Actual }
                    if ((ConvertTo-Rate $v['進捗率']) -ne 1.0) { $fromBars.Remove('実績終了') }
                    foreach ($f in @($fromBars.Keys)) {
                        if (-not $fromBars[$f] -or ($map[$f] -and (ConvertTo-Date $v[$f]))) { continue }
                        $day = $fromBars[$f][0]
                        if ($f -like '*終了') { $day = $fromBars[$f][1] }
                        $v[$f] = $day.ToString('yyyy/MM/dd', $invariant)
                    }
                }
                $rows.Add([pscustomobject]@{ Values = $v; Place = [pscustomobject]@{ File = $book.File; Path = $book.Path; Sheet = $sheetName; Cell = ('{0}{1}' -f (ConvertTo-ColumnName $map['タスク']), $row) } })
            }
        }
    }
}
foreach ($c in $csvFiles) {
    if ($excludeSet.Contains($c.FullName)) { continue }
    $data = Read-InputCsv $c.FullName 'WBS'
    if ($data.Count -eq 0) { continue }
    $names = @($data[0].PSObject.Properties | ForEach-Object { $_.Name })
    $map = @{}
    foreach ($f in $fields) { foreach ($cand in $candidates[$f]) { $n = @($names | Where-Object { (ConvertTo-Label $_) -eq $cand -and @($map.Values) -notcontains $_ })[0]; if ($n) { $map[$f] = $n; break } } }
    if (-not ($map['タスク'] -and $map['予定開始'] -and $map['予定終了'])) { Write-Warning ("{0}: タスク・予定開始・予定終了の列が見つかりません" -f $c.Name); continue }
    $line = 1
    foreach ($r in $data) {
        $line++
        $v = @{}
        foreach ($f in $map.Keys) { $v[$f] = [string]$r.($map[$f]) }
        if (-not $v['タスク'].Trim()) { continue }
        $rows.Add([pscustomobject]@{ Values = $v; Place = [pscustomobject]@{ File = $c.Name; Path = $c.FullName; Sheet = ''; Cell = ('{0} 行目' -f $line) } })
    }
}
if ($rows.Count -eq 0) {
    $hint = ''
    if ($ganttNoBars.Count -gt 0) { $hint = '。日付の見出しの下に、セルを塗りつぶしたバーがありません（条件付き書式で描いたバーは読めません）: {0}' -f ($ganttNoBars -join '・') }
    if ($outputBooks.Count -gt 0) { $hint += '。進捗・週次報告の結果とリカバリ計画のテンプレートは読みません: {0}' -f ($outputBooks -join '・') }
    Write-Warning ('WBS（タスク・予定開始・予定終了の見出しのある表）が見つかりませんでした' + $hint)
    return
}

# ---------------------------------------------------------------- タスクごとの計算


# 親のタスク（下に 1.1 などの子のタスクがある 1）は数えない。工程ごとのシートで番号を振り直した WBS もあるので、ファイル・シートごとに見る
$parents = @{}
foreach ($r in $rows) {
    $n = (([string]$r.Values['WBS番号']).Normalize($nfkc).Trim() -replace '[\-_]', '.').TrimEnd('.')
    $r | Add-Member -NotePropertyName Wbs -NotePropertyValue $n
    $i = $n.LastIndexOf('.')
    while ($i -gt 0) { $parents['{0}|{1}|{2}' -f $r.Place.Path, $r.Place.Sheet, $n.Substring(0, $i)] = $true; $i = $n.LastIndexOf('.', $i - 1) }
}

# 同じタスク（WBS 番号とタスク名）が 2 つ以上のファイルにある: 元の WBS と、そこから作った進捗管理票（-OutGantt）を同じフォルダに置いたときなど
$taskFiles = @{}
foreach ($r in $rows) {
    $k = '{0}|{1}' -f $r.Wbs, (ConvertTo-Label $r.Values['タスク'])
    if (-not $taskFiles.ContainsKey($k)) { $taskFiles[$k] = New-Object System.Collections.Generic.List[string] }
    if (-not $taskFiles[$k].Contains($r.Place.File)) { $taskFiles[$k].Add($r.Place.File) }
}
$duplicated = @($taskFiles.Values | Where-Object { $_.Count -gt 1 })
if ($duplicated.Count -gt 0) {
    Write-Warning ('同じタスク（WBS 番号とタスク名）が、いくつものファイルにあります（{0} 件。{1}）。元の WBS と進捗管理票を同じフォルダに置いていませんか（両方を数えます）' -f $duplicated.Count, (@($duplicated[0]) -join '・'))
}

$tasks = New-Object System.Collections.Generic.List[object]
$plans = New-Object System.Collections.Generic.List[object]   # 見込みの計算（タスクと同じ順）
$skippedTasks = New-Object System.Collections.Generic.List[string]    # 予定の日付が読めず、数えないタスク
$reversedTasks = New-Object System.Collections.Generic.List[string]   # 予定の開始と終了が逆のタスク
function Join-TaskName {
    #     タスクの並びを、知らせる文の中に書く形にする（WBS の順。多いときは 5 件と残りの件数）
    param($Names)
    $list = @($Names | Select-Object -First 5) -join '・'
    if ($Names.Count -gt 5) { $list += ' ほか {0} 件' -f ($Names.Count - 5) }
    return $list
}
foreach ($r in $rows) {
    if ($r.Wbs -and $parents.ContainsKey(('{0}|{1}|{2}' -f $r.Place.Path, $r.Place.Sheet, $r.Wbs))) { continue }
    $v = $r.Values
    if (Test-TotalRow $v) { continue }
    $start = ConvertTo-Date $v['予定開始']
    $end = ConvertTo-Date $v['予定終了']
    $taskName = ('{0} {1}' -f $r.Wbs, $v['タスク']).Trim()
    if (-not $start -or -not $end) { $skippedTasks.Add($taskName); continue }
    if ($end -lt $start) { $t = $start; $start = $end; $end = $t; $reversedTasks.Add($taskName) }
    $actualStart = ConvertTo-Date $v['実績開始']
    $actualEnd = ConvertTo-Date $v['実績終了']
    $forecastEnd = ConvertTo-Date $v['見込終了']
    $rate = ConvertTo-Rate $v['進捗率']
    $done = [bool]$actualEnd -or ($rate -eq 1.0)
    if ($actualEnd -and $actualEnd -gt $AsOf) {
        # 基準日より後に終わったタスクは、基準日には未完了とし、実績終了日を見込終了日にする。記入された進捗率は後の状態のため、
        # 実績開始日（無ければ予定開始日）から実績終了日までの営業日のうち、基準日までの割合を進捗率にする
        $from = $actualStart
        if (-not $from) { $from = $start }
        $rate = 0.0
        if ($AsOf -ge $from) { $rate = (Get-BusinessDays $from $AsOf) / [math]::Max(1, (Get-BusinessDays $from $actualEnd)) }
        $done = $false; $forecastEnd = $actualEnd; $actualEnd = $null
    }
    elseif ($actualStart -and $actualStart -gt $AsOf -and -not $actualEnd) {
        # 基準日より後に始めたタスクは、基準日には始めていないので進捗率を 0 にする（記入された進捗率・完了は後の状態のため）
        $rate = 0.0; $done = $false
    }
    if ($done) { $rate = 1.0 }
    if ($null -eq $rate) { $rate = 0.0 }
    # 基準日より前の見込終了日は古い（予定終了日を入れたままのものなど）ので、未完了のタスクには使わない
    if (-not $done -and $forecastEnd -and $forecastEnd -lt $AsOf) { $forecastEnd = $null }
    $planDays = [math]::Max(1, (Get-BusinessDays $start $end))
    $planned = 0.0
    if ($AsOf -ge $end) { $planned = 1.0 } elseif ($AsOf -ge $start) { $planned = (Get-BusinessDays $start $AsOf) / $planDays }
    # PV・EV の重みは予定工数（0 のマイルストーンなどは 0）。予定工数が空なら予定の営業日数
    $effort = ConvertTo-Number $v['予定工数']
    $weight = $effort
    if ($null -eq $weight -or $weight -lt 0) { $weight = [double]$planDays }

    # 遅れ（営業日）: 完了は予定終了日との差、見込終了日（基準日以降のもの）があればその差、予定終了日を過ぎていれば
    # 過ぎた日数に残りの作業の日数（（1 − 進捗率）× 予定の営業日）を足したもの（進まなければ毎日増える）、
    # それ以外は予定の進捗との差を日数にしたもの
    $delay = 0
    if ($done -and $actualEnd) { $delay = Get-BusinessDayDiff $end $actualEnd }
    elseif (-not $done) {
        if ($forecastEnd) { $delay = Get-BusinessDayDiff $end $forecastEnd }
        elseif ($AsOf -gt $end) { $delay = (Get-BusinessDayDiff $end $AsOf) + [int][math]::Round((1 - $rate) * $planDays) }
        elseif ($planned -gt $rate) { $delay = [int][math]::Round(($planned - $rate) * $planDays) }
    }
    if ($done) { $status = '完了' }
    elseif ($delay -gt 0) { $status = '遅延' }
    elseif ($AsOf -lt $start) { $status = '未着手' }
    else { $status = '予定どおり' }
    # 実績／見込の終了日（遅延タスクの一覧・テンプレート用）
    $expectedEnd = $actualEnd
    if (-not $expectedEnd) { $expectedEnd = $forecastEnd }
    if (-not $expectedEnd -and $delay -gt 0) { $expectedEnd = Add-BusinessDays $end $delay }
    $actualStartShown = $actualStart
    if (-not $actualStartShown) { $actualStartShown = $start }

    $task = [pscustomobject]@{
        WbsNo = $r.Wbs; Task = $v['タスク'].Trim(); Owner = ([string]$v['担当']).Trim(); PlanStart = $start; PlanEnd = $end
        ActualStart = $actualStartShown; ExpectedEnd = $expectedEnd; Progress = [math]::Round($rate, 3); PlannedProgress = [math]::Round($planned, 3)
        Delay = $delay; Status = $status; PV = ($weight * $planned); EV = ($weight * $rate); AC = (ConvertTo-Number $v['実績工数']); BAC = $weight; Effort = $effort
        Done = $done; DoneOn = $actualEnd; Place = $r.Place
        Predecessors = ([string]$v['先行']).Trim(); ForecastStart = $null; ForecastEnd = $null; ForecastDelay = $null
    }
    $task.PSObject.TypeNames.Insert(0, 'Progress.Task')
    $tasks.Add($task)
    $plans.Add([pscustomobject]@{
        Task = $task; Index = $plans.Count; Days = $planDays; Rate = $rate; Entered = $forecastEnd; Owner = (Get-OwnerKey $task.Owner)
        Started = ((-not $done) -and ($rate -gt 0 -or ($actualStart -and $actualStart -le $AsOf))); Before = (New-Object System.Collections.Generic.List[object]); Groups = (New-Object System.Collections.Generic.List[string])
        Start = $null; End = $null; Driver = $null; Fixed = $false
    })
}
if ($skippedTasks.Count -gt 0) { Write-Warning ('予定開始日・予定終了日が読めないタスク {0} 件は数えていません（{1}）' -f $skippedTasks.Count, (Join-TaskName $skippedTasks)) }
if ($reversedTasks.Count -gt 0) { Write-Warning ('予定終了日が予定開始日より前のタスク {0} 件は、開始と終了を入れ替えて数えました（{1}）。日付を確かめてください' -f $reversedTasks.Count, (Join-TaskName $reversedTasks)) }
if ($tasks.Count -eq 0) { foreach ($l in $ganttLog) { Write-Host $l }; Write-Warning 'WBS に、予定開始日・予定終了日の読めるタスクがありませんでした'; return }

# ---------------------------------------------------------------- 見込み（遅れを後のタスクに送る）


# まだ終わっていないタスクの見込開始・見込終了を、先行タスクと担当者の順から決め、完了見込みを出す（営業日で数える）
#   作業中（進捗率 > 0 か、基準日までに実績開始）: 見込終了（基準日以降の記入）か、基準日 + 残りの日数（（1 − 進捗率）× 予定の営業日。遅れの計算と同じ）
#   未着手: 予定開始日・基準日の次の営業日・先行タスクの見込終了のいちばん遅い日から、予定の営業日の日数。先行タスクの終わった日に始めるのは、
#           予定でも先行タスクの終了日に始めるタスクだけ（予定で後の日に始めるタスクは、翌営業日から）。見込終了の記入があればその日
#   完了: 実績終了日（無ければ予定終了日。基準日より後なら基準日）
#   先行タスク: 先行の列の WBS 番号（同じシート。親の番号はその下のすべてのタスク。3FS+2 のような書き方の FS+2 は読まない）と、
#               同じ担当者のタスクのうち、予定でそのタスクの開始日までに終わるもの（予定で重なっているタスクは並行して進める）
$byWbs = @{}
foreach ($x in $plans) { if ($x.Task.WbsNo) { $byWbs['{0}|{1}|{2}' -f $x.Task.Place.Path, $x.Task.Place.Sheet, $x.Task.WbsNo] = $x } }
$unknownPredecessors = New-Object System.Collections.Generic.List[string]
$childrenOf = @{}   # 親のタスク（ファイル|シート|WBS 番号）→ その下のタスク（先行の列に親の番号を書いたとき。親ごとに 1 回だけ探す）
foreach ($x in $plans) {
    $text = $x.Task.Predecessors.Normalize($nfkc)
    if (-not $text) { continue }
    $sheetKey = '{0}|{1}|' -f $x.Task.Place.Path, $x.Task.Place.Sheet
    foreach ($m in [regex]::Matches($text, '(?<![0-9.])([0-9]+(?:[.\-_][0-9]+)*)(?:\s*(?:FS|SS|FF|SF)\s*(?:[+\-]\s*[0-9.]+\s*(?:営業日|日|days?|d)?)?)?', 'IgnoreCase')) {
        $no = ($m.Groups[1].Value -replace '[\-_]', '.').TrimEnd('.')
        if ($byWbs.ContainsKey($sheetKey + $no)) { $p = $byWbs[$sheetKey + $no]; if ($p -ne $x -and -not $x.Before.Contains($p)) { $x.Before.Add($p) } }
        elseif ($parents.ContainsKey($sheetKey + $no)) {
            # 親の番号は、その下のタスクのまとまりとして持つ（見込終了のいちばん遅いものを、くり返しの 1 回ごとに 1 度だけ探す）
            $key = $sheetKey + $no
            if (-not $childrenOf.ContainsKey($key)) { $childrenOf[$key] = @($plans | Where-Object { $_.Task.Place.Path -eq $x.Task.Place.Path -and $_.Task.Place.Sheet -eq $x.Task.Place.Sheet -and $_.Task.WbsNo.StartsWith($no + '.') }) }
            if (-not $x.Groups.Contains($key)) { $x.Groups.Add($key) }
        }
        else { $unknownPredecessors.Add(('{0} の {1}' -f $x.Task.WbsNo, $no)) }
    }
}
if ($unknownPredecessors.Count -gt 0) { Write-Warning ('先行の列の WBS 番号が見つかりません（見込みでは使いません）: {0}' -f (@($unknownPredecessors | Select-Object -First 10) -join '・')) }

# 予定の順（予定開始日・予定終了日・行の順）。同じ担当者のタスクは、この順で前に並び、予定でそのタスクの開始日までに終わるものを先行タスクにする
$order = @($plans | Sort-Object { $_.Task.PlanStart }, { $_.Task.PlanEnd }, Index)

$nextDay = Add-BusinessDays $AsOf 1
foreach ($x in $plans) {
    $t = $x.Task
    if ($t.Done) {
        $x.Start = $t.ActualStart
        if ($t.DoneOn) { $x.End = $t.DoneOn } elseif ($t.PlanEnd -le $AsOf) { $x.End = $t.PlanEnd } else { $x.End = $AsOf }
        $x.Fixed = $true
    }
    elseif ($x.Started) {
        $x.Start = $t.ActualStart
        if ($x.Entered) { $x.End = $x.Entered } else { $x.End = Add-BusinessDays $AsOf ([int][math]::Round((1 - $x.Rate) * $x.Days)) }
        $x.Fixed = $true
    }
}
function Select-LaterEnd {
    #     見込終了の遅いほう（$null は無いもの）
    param($A, $B)
    if ($null -eq $A) { return $B }
    if ($null -eq $B -or $A.End -ge $B.End) { return $A }
    return $B
}
# 未着手のタスクは、先行タスクの見込みが決まってから決める。先の行のタスクを先行にしたもののため、変わらなくなるまでくり返す
$cycle = $true
for ($pass = 0; $pass -lt 50 -and $cycle; $pass++) {
    $cycle = $false
    # 担当者ごとに、予定の順に見てきたタスクを、予定終了日で分けておく
    #   Earlier: 予定終了日が今のタスクの予定開始日より前のもののうち、見込終了のいちばん遅いもの（今のタスクは翌営業日から）
    #   Same: 予定終了日が今のタスクの予定開始日と同じもの（同じ日から始めてよい）。Later: まだ予定終了日の来ないもの
    $sweep = @{}
    $groupLast = @{}   # 親の番号 → その下のタスクのうち見込終了のいちばん遅いもの（同じなら予定終了日の早いもの）
    foreach ($x in $order) {
        $t = $x.Task
        $s = $null
        if ($x.Owner) {
            if (-not $sweep.ContainsKey($x.Owner)) { $sweep[$x.Owner] = @{ Day = $null; Earlier = $null; Same = (New-Object System.Collections.Generic.List[object]); Later = (New-Object System.Collections.Generic.List[object]) } }
            $s = $sweep[$x.Owner]
            if ($s.Day -ne $t.PlanStart) {
                foreach ($p in $s.Same) { $s.Earlier = Select-LaterEnd $s.Earlier $p }
                $s.Same.Clear()
                $s.Day = $t.PlanStart
                for ($i = $s.Later.Count - 1; $i -ge 0; $i--) {
                    $p = $s.Later[$i]
                    if ($p.Task.PlanEnd -lt $t.PlanStart) { $s.Earlier = Select-LaterEnd $s.Earlier $p; $s.Later.RemoveAt($i) }
                    elseif ($p.Task.PlanEnd -eq $t.PlanStart) { $s.Same.Add($p); $s.Later.RemoveAt($i) }
                }
            }
        }
        if (-not $x.Fixed) {
            $start = Get-BusinessDayOnOrAfter $t.PlanStart
            if ($nextDay -gt $start) { $start = $nextDay }
            $driver = $null
            # 先行タスクの見込終了のいちばん遅いもの（同じ日に始めてよいものと、翌営業日からのもの）
            $sameDay = $null; $nextOf = $null
            if ($s) {
                $nextOf = $s.Earlier
                foreach ($p in $s.Same) { $sameDay = Select-LaterEnd $sameDay $p }
            }
            $before = $x.Before.ToArray()
            foreach ($key in $x.Groups) {
                if (-not $groupLast.ContainsKey($key)) {
                    $latest = $null
                    foreach ($p in $childrenOf[$key]) {
                        if ($null -eq $p.End) { continue }
                        if ($null -eq $latest -or $p.End -gt $latest.End -or ($p.End -eq $latest.End -and $p.Task.PlanEnd -lt $latest.Task.PlanEnd)) { $latest = $p }
                    }
                    $groupLast[$key] = $latest
                }
                if ($groupLast[$key]) { $before += $groupLast[$key] }
            }
            foreach ($p in $before) {
                if ($null -eq $p.End) { continue }
                if ($t.PlanStart -gt $p.Task.PlanEnd) { $nextOf = Select-LaterEnd $nextOf $p } else { $sameDay = Select-LaterEnd $sameDay $p }
            }
            if ($sameDay) { $bound = Get-BusinessDayOnOrAfter $sameDay.End; if ($bound -gt $start) { $start = $bound; $driver = $sameDay } }
            if ($nextOf) { $bound = Add-BusinessDays $nextOf.End 1; if ($bound -gt $start) { $start = $bound; $driver = $nextOf } }
            $end = Add-BusinessDays $start ([math]::Max(1, $x.Days) - 1)
            if ($x.Entered -and $x.Entered -ge $start) { $end = $x.Entered }
            if ($x.Start -ne $start -or $x.End -ne $end) { $x.Start = $start; $x.End = $end; $x.Driver = $driver; $cycle = $true }
        }
        if ($s) { if ($t.PlanEnd -le $t.PlanStart) { $s.Same.Add($x) } else { $s.Later.Add($x) } }
    }
}
if ($cycle) { Write-Warning '先行タスクが輪になっています（先行の列を確かめてください）。見込みは途中までの計算です' }
# 見込の遅れ（営業日）は、日ごとの営業日の累計の差で数える（タスクごとに日を数えると、タスクが多いと遅いため）
$dayFrom = @($plans | ForEach-Object { $_.Task.PlanEnd; $_.End } | Sort-Object)[0].AddDays(-1)
$dayTo = @($plans | ForEach-Object { $_.Task.PlanEnd; $_.End } | Sort-Object)[-1]
$businessCount = @{}
$n = 0
for ($d = $dayFrom; $d -le $dayTo; $d = $d.AddDays(1)) { if (Test-BusinessDay $d) { $n++ }; $businessCount[$d] = $n }
foreach ($x in $plans) {
    $x.Task.ForecastStart = $x.Start
    $x.Task.ForecastEnd = $x.End
    $x.Task.ForecastDelay = $businessCount[$x.End.Date] - $businessCount[$x.Task.PlanEnd.Date]
}
$plannedFinish = @($plans | Sort-Object { $_.Task.PlanEnd } -Descending)[0].Task.PlanEnd
$finishTask = @($plans | Sort-Object @{ e = { $_.End }; Descending = $true }, Index)[0]
$forecastFinish = $finishTask.End
$finishDelay = $businessCount[$forecastFinish.Date] - $businessCount[$plannedFinish.Date]
# 完了見込みを決めている流れ（最後に終わるタスクから、見込開始を決めた先行タスクをたどる）
$chain = New-Object System.Collections.Generic.List[object]
for ($x = $finishTask; $x -and $chain.Count -lt 50 -and -not $chain.Contains($x); $x = $x.Driver) { $chain.Insert(0, $x) }

$tasks

# ---------------------------------------------------------------- 集計


function Get-Ratio { param($A, $B) if ($B -and $B -gt 0) { return [math]::Round($A / $B, 2) } return $null }

$sumPV = ($tasks | Measure-Object PV -Sum).Sum
$sumEV = ($tasks | Measure-Object EV -Sum).Sum
$sumBAC = ($tasks | Measure-Object BAC -Sum).Sum
$withAC = @($tasks | Where-Object { $null -ne $_.AC })
$sumAC = $null; $sumEVwithAC = 0
if ($withAC.Count -gt 0) { $sumAC = ($withAC | Measure-Object AC -Sum).Sum; $sumEVwithAC = ($withAC | Measure-Object EV -Sum).Sum }
$spi = Get-Ratio $sumEV $sumPV
$cpi = $null
if ($null -ne $sumAC) { $cpi = Get-Ratio $sumEVwithAC $sumAC }
$delayed = @($tasks | Where-Object { $_.Status -eq '遅延' } | Sort-Object @{ e = { $_.Delay }; Descending = $true }, PlanEnd)

$owners = New-Object System.Collections.Generic.List[object]
# 担当者は、全角・半角、英字の大文字・小文字と空白の違いをそろえてまとめる（Get-OwnerKey。表示は最初に出てきた書き方。名前の順）
foreach ($g in @($tasks | Group-InOrder { Get-OwnerKey $_.Owner } | Sort-Object @{ e = { $_.Group[0].Owner } }, Index)) {
    $pv = ($g.Group | Measure-Object PV -Sum).Sum; $ev = ($g.Group | Measure-Object EV -Sum).Sum
    $owners.Add([pscustomobject]@{ Owner = $g.Group[0].Owner; Tasks = $g.Count; PV = $pv; EV = $ev; SPI = (Get-Ratio $ev $pv); Delayed = @($g.Group | Where-Object Status -eq '遅延').Count })
}

# 週ごとの計画完了・実績完了（月曜始まり）
$weeks = New-Object System.Collections.Generic.List[object]
$first = @($tasks | Sort-Object PlanStart)[0].PlanStart
$monday = { param($d) $d.Date.AddDays(-(([int]$d.DayOfWeek + 6) % 7)) }
$w = & $monday $first
$last = & $monday $AsOf
$cumPlan = 0; $cumDone = 0; $no = 0
while ($w -le $last) {
    $no++
    $wEnd = $w.AddDays(6)
    $plan = @($tasks | Where-Object { $_.PlanEnd -ge $w -and $_.PlanEnd -le $wEnd }).Count
    $done = @($tasks | Where-Object { $_.DoneOn -and $_.DoneOn -ge $w -and $_.DoneOn -le $wEnd }).Count
    $cumPlan += $plan; $cumDone += $done
    $weeks.Add([pscustomobject]@{ No = ('W{0}' -f $no); Monday = $w; Planned = $plan; Done = $done; TotalPlanned = $cumPlan; TotalDone = $cumDone })
    $w = $w.AddDays(7)
}

# ---------------------------------------------------------------- スケジュール遅延リカバリ計画のテンプレートに書く


function Find-HeaderColumns {
    #     テンプレートの表の見出しの行と、見出し → 列番号
    param($Grid, [string[]] $Labels)
    foreach ($row in $Grid.Rows) {
        $colOf = @{}
        foreach ($c in $Grid.Cols[$row]) { $colOf[$Grid.Labels[$row][$c]] = $c }
        if (@($Labels | Where-Object { -not $colOf.ContainsKey((ConvertTo-Label $_)) }).Count -eq 0) {
            $map = @{}
            foreach ($l in $Labels) { $map[$l] = $colOf[(ConvertTo-Label $l)] }
            return [pscustomobject]@{ Row = $row; Cols = $map }
        }
    }
    return $null
}

if ($FillTemplate) {
    $tplBooks = ConvertTo-DesignBooks @(& $searchScript -Pattern '\S' -Path ([System.Management.Automation.WildcardPattern]::Escape($FillTemplate)) -Target Value -NoExcel 6>$null)
    $tplBook = @($tplBooks.Values)[0]
    $pkg = Open-ZipPackage $FillTemplate
    $changes = @{}
    try {
        $parts = Get-WorkbookSheetParts $pkg
        $written = @{}
        $plans = @(
            # テンプレートの遅延日数（実績／見込終了日 − 当初終了日）は土日・休日も数える暦日のため、このツール・週次報告と同じ営業日の遅れを備考に書く
            @{ Sheet = '02_遅延状況'; Labels = @('No', 'WBS No', '工程・タスク名', '担当', '当初開始日', '当初終了日', '実績／見込開始日', '実績／見込終了日', '進捗率'); Optional = @('備考'); Items = $delayed
                Values = { param($t, $i) @{ 'No' = [double]$i; 'WBS No' = $t.WbsNo; '工程・タスク名' = $t.Task; '担当' = $t.Owner; '当初開始日' = (ConvertTo-ExcelDate $t.PlanStart); '当初終了日' = (ConvertTo-ExcelDate $t.PlanEnd)
                        '実績／見込開始日' = (ConvertTo-ExcelDate $t.ActualStart); '実績／見込終了日' = $(if ($t.ExpectedEnd) { ConvertTo-ExcelDate $t.ExpectedEnd } else { $null }); '進捗率' = [double]$t.Progress
                        '備考' = ('遅れ {0} 営業日（土日・休日を除く）' -f $t.Delay) } } },
            @{ Sheet = '08_週次モニタリング'; Labels = @('週No', '対象週（月曜）', '計画完了タスク数', '実績完了タスク数'); Items = $weeks
                Values = { param($wk, $i) @{ '週No' = $wk.No; '対象週（月曜）' = (ConvertTo-ExcelDate $wk.Monday); '計画完了タスク数' = [double]$wk.Planned; '実績完了タスク数' = [double]$wk.Done } } }
        )
        foreach ($plan in $plans) {
            if (-not $parts.Sheets.Contains($plan.Sheet) -or -not $tplBook.Sheets.Contains($plan.Sheet)) { Write-Warning ("テンプレートにシート「{0}」がありません" -f $plan.Sheet); continue }
            $grid = $tplBook.Sheets[$plan.Sheet]
            $h = Find-HeaderColumns $grid $plan.Labels
            if (-not $h) { Write-Warning ("テンプレートの「{0}」に見出し（{1}）が見つかりません" -f $plan.Sheet, ($plan.Labels -join '・')); continue }
            # 無くてもよい見出し（備考）は、あれば書く
            $labels = @($plan.Labels)
            foreach ($l in @($plan.Optional | Where-Object { $_ })) {
                foreach ($c in $grid.Cols[$h.Row]) { if ($grid.Labels[$h.Row][$c] -eq (ConvertTo-Label $l) -and @($h.Cols.Values) -notcontains $c) { $h.Cols[$l] = $c; $labels += $l; break } }
            }
            $doc = Read-PartXmlForEdit $pkg $parts.Sheets[$plan.Sheet]
            # 書く行: 見出しの下で、2 列目（WBS No・対象週）が空の行から（記入例の行は残す）
            $keyCol = $h.Cols[$plan.Labels[1]]
            $row = $h.Row + 1
            while ($grid.Cells.ContainsKey($row) -and $grid.Cells[$row].ContainsKey($keyCol)) { $row++ }
            $lastFormatted = $row
            foreach ($el in (Get-XmlChildElements (@(Get-XmlChildElements $doc.DocumentElement 'sheetData')[0]) 'row')) { $lastFormatted = [math]::Max($lastFormatted, [int]$el.GetAttribute('r')) }
            $i = 0
            foreach ($item in $plan.Items) {
                if ($row -gt $lastFormatted) { Write-Warning ("「{0}」の書式のある行が足りないため、{1} 件目からは書いていません" -f $plan.Sheet, ($i + 1)); break }
                $i++
                $vals = & $plan.Values $item $i
                $rowEl = Get-SheetRowElement $doc $row -Create
                foreach ($l in $labels) {
                    $cell = Get-SheetCellElement $doc $rowEl $row $h.Cols[$l] -Create
                    Set-SheetCellValue $doc $cell $vals[$l]
                }
                $row++
            }
            $written[$plan.Sheet] = $i
            $changes[$parts.Sheets[$plan.Sheet].ToLowerInvariant()] = ConvertTo-XmlString $doc
        }
        # 遅延日数・累計などの数式を、開いたときに計算させる
        $entry = Get-PackageEntry -Package $pkg -PartName $parts.WorkbookPart
        $sr = New-Object System.IO.StreamReader($entry.Open())
        try { $wbXml = $sr.ReadToEnd() } finally { $sr.Dispose() }
        $changes[$parts.WorkbookPart.ToLowerInvariant()] = Set-FullCalcOnLoad $wbXml
    }
    finally { $pkg.Zip.Dispose() }
    Save-ZipPackage -FilePath $FillTemplate -Changes $changes -OutPath $OutFile
}

function Get-GanttTasks {
    #     ガントチャートの行: 読んだ WBS の行（親のタスクも。合計の行は除く）を、記入されたままの値で（基準日による読み替えはしない）。
    #     WithForecast: 終わっていないタスクの見込終了を、完了見込み（遅れを後のタスクに送ったもの）にする（結果の報告）
    param([bool] $WithForecast)
    $forecastOf = @{}
    if ($WithForecast) { foreach ($t in $tasks) { if (-not $t.Done -and $t.ForecastEnd) { $forecastOf['{0}|{1}|{2}' -f $t.Place.Path, $t.Place.Sheet, $t.Place.Cell] = $t.ForecastEnd } } }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in $rows) {
        $v = $r.Values
        if (Test-TotalRow $v) { continue }
        $isParent = [bool]($r.Wbs -and $parents.ContainsKey(('{0}|{1}|{2}' -f $r.Place.Path, $r.Place.Sheet, $r.Wbs)))
        $forecast = ConvertTo-Date $v['見込終了']
        $placeKey = '{0}|{1}|{2}' -f $r.Place.Path, $r.Place.Sheet, $r.Place.Cell
        if ($forecastOf.ContainsKey($placeKey)) { $forecast = $forecastOf[$placeKey] }
        $list.Add([pscustomobject]@{
            Wbs = ([string]$v['WBS番号']).Trim(); Task = ([string]$v['タスク']).Trim(); Owner = ([string]$v['担当']).Trim(); Predecessors = ([string]$v['先行']).Trim()
            PlanStart = (ConvertTo-Date $v['予定開始']); PlanEnd = (ConvertTo-Date $v['予定終了']); Effort = (ConvertTo-Number $v['予定工数'])
            ActualStart = (ConvertTo-Date $v['実績開始']); ActualEnd = (ConvertTo-Date $v['実績終了']); Forecast = $forecast
            Progress = (ConvertTo-Rate $v['進捗率']); ActualEffort = (ConvertTo-Number $v['実績工数']); Summary = $isParent
        })
    }
    return , $list
}

if ($OutGantt) {
    # ガントチャート形式の進捗管理票: 見込終了の列は、値が無くても置く（見込みを記入すると、予定終了の後ろに見込みの延びが描かれる）
    try {
        $gantt = New-GanttSheets (Get-GanttTasks $false) $AsOf @($holidaySet) $GanttUnit 'ガントチャート' '進捗管理票' @('Forecast')
        # 説明のシート（使い方・列の意味・バーの色の凡例）も足す
        $guide = New-WbsGuideSheet @($gantt.Sheets[0].Columns | ForEach-Object { $_.Header }) $true
        Export-Workbook -FilePath $OutGantt -Sheets (@($gantt.Sheets) + @($guide))
    }
    catch {
        Write-Warning ("進捗管理票を保存できませんでした: {0} : {1}" -f $OutGantt, $_.Exception.Message)
        $OutGantt = $null
    }
}

if ($OutXlsx) {
    # 日付は日付のセルにする（Excel で並べ替え・計算ができる）
    $taskRows = New-Object System.Collections.Generic.List[object]
    foreach ($t in $tasks) {
        $exp = ''
        if ($t.ExpectedEnd) { $exp = $t.ExpectedEnd.Date }
        $row = @{ Values = @($t.WbsNo, $t.Task, $t.Owner, $t.PlanStart.Date, $t.PlanEnd.Date, $exp, [double]$t.Progress, [double]$t.PlannedProgress, [double]$t.Delay, $t.Status, $t.ForecastStart.Date, $t.ForecastEnd.Date, [double]$t.ForecastDelay, [double][math]::Round($t.PV, 2), [double][math]::Round($t.EV, 2), ('{0} {1}' -f $t.Place.File, $t.Place.Cell)) }
        if ($t.Place.Sheet) { $row.Link = @{ Column = 15; Path = $t.Place.Path; Location = ("'{0}'!{1}" -f $t.Place.Sheet.Replace("'", "''"), $t.Place.Cell) } }
        $taskRows.Add($row)
    }
    $ownerRows = New-Object System.Collections.Generic.List[object]
    foreach ($o in $owners) {
        $spiV = ''
        if ($null -ne $o.SPI) { $spiV = [double]$o.SPI }
        $ownerRows.Add(@{ Values = @($o.Owner, [double]$o.Tasks, [double][math]::Round($o.PV, 2), [double][math]::Round($o.EV, 2), $spiV, [double]$o.Delayed) })
    }
    $weekRows = New-Object System.Collections.Generic.List[object]
    foreach ($wk in $weeks) { $weekRows.Add(@{ Values = @($wk.No, $wk.Monday.Date, [double]$wk.Planned, [double]$wk.Done, [double]$wk.TotalPlanned, [double]$wk.TotalDone) }) }
    # 予定・実績と完了見込みを並べたガントチャート（基準日は -AsOf のまま。見込終了は、先行タスクの遅れも入れた完了見込み）
    $report = $null
    try { $report = New-GanttSheets (Get-GanttTasks $true) $AsOf @($holidaySet) $GanttUnit 'ガントチャート' ('進捗（{0} 時点の見込み）' -f $AsOf.ToString('yyyy/MM/dd', $invariant)) @('Forecast') $true }
    catch { Write-Warning ('結果のガントチャートを作れませんでした: {0}' -f $_.Exception.Message) }
    try {
        Export-Workbook -FilePath $OutXlsx -Sheets (@(
            @{ Name = 'タスク'; Columns = @(@{ Header = 'WBS'; Width = 8 }, @{ Header = 'タスク'; Width = 30 }, @{ Header = '担当'; Width = 10 }, @{ Header = '予定開始'; Width = 11 }, @{ Header = '予定終了'; Width = 11 }, @{ Header = '実績／見込終了'; Width = 13 }, @{ Header = '進捗率'; Width = 7 }, @{ Header = '予定の進捗率'; Width = 10 }, @{ Header = '遅れ（営業日）'; Width = 12 }, @{ Header = '状態'; Width = 10 }, @{ Header = '見込開始'; Width = 11 }, @{ Header = '見込終了'; Width = 11 }, @{ Header = '見込の遅れ（営業日）'; Width = 12 }, @{ Header = 'PV'; Width = 8 }, @{ Header = 'EV'; Width = 8 }, @{ Header = 'WBS の場所'; Width = 30 }); Rows = $taskRows },
            @{ Name = '担当者別'; Columns = @(@{ Header = '担当'; Width = 12 }, @{ Header = 'タスク'; Width = 7 }, @{ Header = 'PV'; Width = 9 }, @{ Header = 'EV'; Width = 9 }, @{ Header = 'SPI'; Width = 7 }, @{ Header = '遅延タスク'; Width = 9 }); Rows = $ownerRows },
            @{ Name = '週次'; Columns = @(@{ Header = '週'; Width = 6 }, @{ Header = '対象週（月曜）'; Width = 13 }, @{ Header = '計画完了'; Width = 9 }, @{ Header = '実績完了'; Width = 9 }, @{ Header = '計画完了の累計'; Width = 13 }, @{ Header = '実績完了の累計'; Width = 13 }); Rows = $weekRows }) + @(if ($report) { $report.Sheets }))
    }
    catch {
        Write-Warning ("結果を保存できませんでした（同名のファイルを Excel で開いていませんか）: {0} : {1}" -f $OutXlsx, $_.Exception.Message)
        $OutXlsx = $null
    }
}

Write-Host ''
Write-Host ('タスク {0} 件（{1} 時点。親のタスクは除く）: 完了 {2}・遅延 {3}・予定どおり {4}・未着手 {5}' -f $tasks.Count, $AsOf.ToString('yyyy/MM/dd', $invariant),
    @($tasks | Where-Object Status -eq '完了').Count, $delayed.Count, @($tasks | Where-Object Status -eq '予定どおり').Count, @($tasks | Where-Object Status -eq '未着手').Count)
$line = 'PV {0:0.##} / EV {1:0.##} / BAC {2:0.##}' -f $sumPV, $sumEV, $sumBAC
if ($null -ne $spi) { $line += ' / SPI {0:0.00}' -f $spi }
if ($null -ne $sumAC) { $line += ' / AC {0:0.##} / CPI {1:0.00}' -f $sumAC, $cpi }
Write-Host $line
if ($delayed.Count -gt 0) { Write-Host ('遅延 {0} 件（最大 {1} 営業日: {2}）' -f $delayed.Count, $delayed[0].Delay, $delayed[0].Task) }
$finishText = '予定どおり'
if ($finishDelay -gt 0) { $finishText = '予定の {0} より {1} 営業日遅れ' -f $plannedFinish.ToString('yyyy/MM/dd', $invariant), $finishDelay }
elseif ($finishDelay -lt 0) { $finishText = '予定の {0} より {1} 営業日早い' -f $plannedFinish.ToString('yyyy/MM/dd', $invariant), (-$finishDelay) }
if (@($tasks | Where-Object { -not $_.Done }).Count -eq 0) { Write-Host ('すべて完了: {0}（{1}）' -f $forecastFinish.ToString('yyyy/MM/dd', $invariant), $finishText) }
else {
    Write-Host ('完了見込み: {0}（{1}）' -f $forecastFinish.ToString('yyyy/MM/dd', $invariant), $finishText)
    $late = @($tasks | Where-Object { -not $_.Done -and $_.ForecastDelay -gt 0 })
    if ($late.Count -gt 0) {
        $pushed = @($late | Where-Object { $_.Status -ne '遅延' }).Count
        $line = '  予定終了より遅れる見込みのタスク {0} 件' -f $late.Count
        if ($pushed -gt 0) { $line += '（うち {0} 件は、まだ遅れていないが、先行タスク・同じ担当者の前のタスクの遅れで後ろにずれるもの）' -f $pushed }
        Write-Host $line
    }
    if ($finishDelay -gt 0) {
        $names = @($chain | ForEach-Object {
            $who = ''
            if ($_.Task.Owner) { $who = '（{0}）' -f $_.Task.Owner }
            '{0} {1}{2}' -f $_.Task.WbsNo, $_.Task.Task, $who
        })
        # 長ければ、もとの遅れ（最初のタスク）と最後の 4 つ
        if ($names.Count -gt 5) { $names = @($names[0], '…') + @($names | Select-Object -Last 4) }
        Write-Host ('  完了見込みを決めている流れ: {0}' -f ($names -join ' → '))
    }
}
foreach ($l in $ganttLog) { Write-Host $l }
if ($outputBooks.Count -gt 0) { Write-Host ('読まなかったブック（進捗・週次報告の結果とリカバリ計画のテンプレート）: {0}' -f ($outputBooks -join '・')) }
if ($FillTemplate) { Write-Host ('テンプレートに書き込みました: {0}（02_遅延状況 {1} 件・08_週次モニタリング {2} 週）' -f $OutFile, $written['02_遅延状況'], $written['08_週次モニタリング']) }
if ($OutXlsx) { Write-Host "結果を保存しました: $OutXlsx" }
if ($OutGantt) {
    $unitText = '1 日 1 列'
    if ($gantt.Unit -eq 'Week') { $unitText = '1 週 1 列' }
    Write-Host ('ガントチャートの進捗管理票を保存しました: {0}（{1}・{2}〜{3}）' -f $OutGantt, $unitText, $gantt.Dates[0].ToString('yyyy/MM/dd', $invariant), $gantt.Dates[-1].ToString('yyyy/MM/dd', $invariant))
    Write-Host '  これからは進捗管理票に実績開始・実績終了・進捗率を記入してください。元の WBS は、同じフォルダに置いたままにしないでください（進捗・週次報告が両方を読みます）'
}

# .SYNOPSIS
#     WBS（Excel・CSV）から進捗を集計し、遅延タスク・PV／EV／SPI・週ごとの完了数を出します（Excel 不要）。
#
# .DESCRIPTION
#     WBS の表を見出しの文字で読み（「予定」「実績」の下に「開始」「終了」がある 2 行の見出しも読めます）、
#     子のタスクの無いタスクごとに、-AsOf の時点の予定の進捗率・遅れ（営業日）・状態を出します。
#
#     予定開始・予定終了の列が無く、タスクの右に日付の見出し（1 列 1 日か 1 列 1 週）が並ぶガントチャートの WBS（.xlsx / .xlsm）は、
#     タスクの行の塗りつぶしたセル（バー）の最初と最後の日付を、予定開始日・予定終了日にします。土日・休日の列や今日の線など列全体を
#     塗った色と、タスク名のセルと同じ色（行全体の色）はバーにしません。「予定」「実績」の 2 行のタスクは、実績の行のバーを実績開始日
#     （完了したタスクは実績終了日も）にします。条件付き書式で描いたバーは読めません。
#
#       遅れ        完了したタスクは予定終了日との差、見込終了日（基準日以降のもの）があればその差、予定終了日を過ぎていれば
#                   その日数に残りの作業の日数（（1 − 進捗率）× 予定の営業日）を足したもの、それ以外は予定の進捗率との差を
#                   日数にしたもの（土日と -Holidays の休日を除く営業日）。基準日より後に終わったタスクは、基準日には未完了とし、
#                   基準日より後に始めたタスクは、基準日には進捗率 0 とします。基準日のあとも続いているタスクの進捗率は、記入された値のままです
#       PV / EV     予定工数（無ければ予定の営業日数）× 予定の進捗率 / 進捗率。SPI = EV / PV
#       AC / CPI    実績工数の列があれば、CPI = EV / AC
#       完了見込み  遅れを後のタスクに送った見込開始・見込終了と、全体の完了見込み・それを決めているタスクの流れ。
#                   作業中のタスクは基準日 + 残りの日数（見込終了の記入があればその日）、未着手のタスクは予定開始日・基準日の次の営業日・
#                   先行タスクの見込終了のいちばん遅い日から予定の営業日の日数。先行タスクは、先行の列の WBS 番号（親の番号はその下のすべて）と、
#                   同じ担当者のタスクのうち予定でそのタスクの開始日までに終わるもの
#
#     -FillTemplate にスケジュール遅延リカバリ計画のテンプレートを渡すと、遅延タスクを「02_遅延状況」に、
#     週ごとの計画完了・実績完了の数を「08_週次モニタリング」に書き込んで、-OutFile に保存します。テンプレートの遅延日数は
#     暦日（土日・休日も数える）のため、遅延タスクの備考に、このツールの遅れ（営業日）を書きます。
#
#     このツール・New-WeeklyReport.ps1 の結果のブックと、スケジュール遅延リカバリ計画のテンプレート（書き込んだものも）は、
#     WBS のフォルダに置いても読みません。
#
# .PARAMETER Path
#     WBS のファイルまたはフォルダ（Excel・CSV。複数可・ワイルドカード可）。
#
# .PARAMETER AsOf
#     進捗を見る日（基準日）。既定は今日。
#
# .PARAMETER Holidays
#     休日の CSV（1 列目が日付）。内閣府の「国民の祝日」の CSV（syukujitsu.csv）をそのまま使えます。
#
# .PARAMETER SheetNamePattern
#     WBS のシート名の正規表現（WBS の表のあるシートが複数あるときに絞る）。
#
# .PARAMETER Headers
#     WBS の見出しの CSV（項目と、見出しの候補）。既定は tools\progress\WBSの見出し.csv。
#
# .PARAMETER FillTemplate
#     スケジュール遅延リカバリ計画のテンプレート（docs\schedule-recovery のもの）。テンプレート自体は変更しません。
#
# .PARAMETER OutFile
#     -FillTemplate で書き込んだテンプレートの保存先（.xlsx）。
#
# .PARAMETER OutXlsx
#     結果を xlsx に保存します（タスク（見込開始・見込終了・見込の遅れも）・担当者別・週次。タスクから WBS の該当行へのリンク付き）。
#     予定・実績と完了見込みを並べたガントチャートのシートも入れます（進捗管理票と同じ形。基準日は -AsOf、見込終了は完了見込み）。
#
# .PARAMETER OutGantt
#     ガントチャート形式の進捗管理票（xlsx）を作ります。左に WBS の列（WBS番号・タスク名・担当者・予定開始・予定終了・予定工数・
#     実績開始・実績終了・見込終了・進捗率・状態。先行・実績工数は WBS にあるときだけ）、右に日付の列を並べ、予定・実績・遅延のバー、
#     見込みの延び（予定終了の後ろから見込終了まで。赤）、基準日（今日）の線、土日・休日の色を条件付き書式で描きます。
#     Excel で実績開始・実績終了・進捗率・見込終了を記入すると、バーと状態が変わります。
#     このツール・週次報告は、進捗管理票をそのまま WBS として読みます。記入した実績を消さないよう、すでにあるファイルには書きません。
#
# .PARAMETER GanttUnit
#     進捗管理票の日付の列の単位: Auto（既定。期間が 92 日までは 1 日 1 列、それより長ければ 1 週 1 列）・Day・Week。
#
# .PARAMETER Exclude
#     読まないファイルまたはフォルダ（複数可。WBS のフォルダに置いたほかの表など）。
#
# .PARAMETER NoExcel
#     Excel を起動しません（.xls / .xlsb は読まなくなります）。
#
# .EXAMPLE
#     .\Measure-Progress.ps1 D:\PJ\WBS.xlsx -Holidays .\syukujitsu.csv
#
# .EXAMPLE
#     # 今の WBS から、ガントチャート形式の進捗管理票を作る（これからは進捗管理票に実績を記入する）
#     .\Measure-Progress.ps1 D:\PJ\WBS.xlsx -Holidays .\syukujitsu.csv -OutGantt D:\PJ\進捗管理票.xlsx
#
# .EXAMPLE
#     # 遅延タスクと週ごとの完了数を、スケジュール遅延リカバリ計画のテンプレートに書き込む
#     .\Measure-Progress.ps1 D:\PJ\WBS.xlsx -AsOf 2026-10-20 -FillTemplate ..\docs\schedule-recovery\スケジュール遅延リカバリ計画_テンプレート.xlsx -OutFile D:\PJ\リカバリ計画.xlsx
#
# .NOTES
#     要件: PowerShell 5.1 以降。.xlsx / .xlsm は Excel 不要。同じフォルダに ExcelTools.psm1 と Search-Excel.ps1 が必要です。
#     親のタスクは、ファイル・シートごとに WBS 番号（1・1.1・1.1.1 など）で見分けます。WBS 番号の列が無いときは、すべての行をタスクとして数えます。
#     合計・小計の行（WBS 番号かタスクが「合計」「小計」「Total」など）は数えません。
