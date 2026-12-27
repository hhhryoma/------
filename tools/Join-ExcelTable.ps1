[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $Path,

    [Parameter(Position = 1)]
    [string] $OutXlsx,

    [string[]] $Header,

    [string] $SheetNamePattern,

    [string] $SheetNameExclude,

    [switch] $SkipHiddenSheets,

    [switch] $NoRecurse,

    [switch] $NoExcel
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking

$NoHeaderName = '（見出しなし）'
$FileColumn = '元ファイル'
$SheetColumn = '元シート'
$RowColumn = '元の行'
$DatePattern = [regex]'^\d{4}/\d{1,2}/\d{1,2}(?: |$)'
$HeaderKeys = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)   # 見出しの文字 → 比べる形（ConvertTo-HeaderKey）
$invariant = [System.Globalization.CultureInfo]::InvariantCulture

# ---------------------------------------------------------------- 見出し


function ConvertTo-HeaderKey {
    #     見出しを比べる形にする（全角半角・空白・改行・大文字小文字と、後ろの「.」の違いをなくす。「No.」と「Ｎｏ」、「件 名」と「件名」は同じ）
    #       行の数だけ呼ばれるので、一度変換した文字は使い回す
    param([string] $Text)
    $key = $HeaderKeys[$Text]
    if ($null -eq $key) {
        $key = (ConvertTo-Label $Text.Replace('↵', '')).TrimEnd('.').ToLowerInvariant()
        $HeaderKeys[$Text] = $key
    }
    return $key
}

function Get-RowCells {
    #     行のセル（列の順の @{ Col; Text }）
    param($Grid, [int] $Row)
    $cells = $Grid.Cells[$Row]
    return , @(foreach ($c in $Grid.Cols[$Row]) { [pscustomobject]@{ Col = $c; Text = $cells[$c] } })
}

function Get-ValueKind {
    #     セルの値の種類: 'N'（数）・'D'（日付）・''（文字）
    param($Grid, [int] $Row, [int] $Col)
    $n = $Grid.Numbers[$Row]
    if ($n -and $n[$Col]) { return 'N' }
    if ($DatePattern.IsMatch([string]$Grid.Cells[$Row][$Col])) { return 'D' }
    return ''
}

function Read-HeaderAt {
    #     Rows の Index 番目の行を見出しとして読む。見出しでなければ $null
    #       MinColumns: 見出しの数の下限。AnyValue: 数・日付のある行も見出しにする（-Header で見出しを指定したとき）
    #     戻り値: @{ Row; Columns = 列番号の昇順の @{ Col; Name; Key }; HeaderRows（見出しの行数。1 か 2）; Keys（見出しの集合） }
    param($Grid, [int] $Index, [int] $MinColumns, [switch] $AnyValue)
    $row = $Grid.Rows[$Index]
    $cols = $Grid.Cols[$row]
    if ($cols.Count -lt $MinColumns) { return $null }
    if (-not $AnyValue -and $Grid.Numbers[$row]) { return $null }
    $cells = $Grid.Cells[$row]
    foreach ($c in $cols) {
        $text = $cells[$c]
        if (-not $AnyValue -and $DatePattern.IsMatch($text)) { return $null }
        if ($text.TrimStart().StartsWith('■')) { return $null }
    }
    $upper = Get-RowCells $Grid $row
    $names = @{}
    foreach ($c in $upper) { $names[$c.Col] = $c.Text }
    $headerRows = 1
    if ($Index + 1 -lt $Grid.Rows.Count -and $Grid.Rows[$Index + 1] -eq $row + 1) {
        # 縦に結合した見出しは下の行にも同じ文字が入っている（-FillMerged）ので、除いてから 2 行の見出しかを見る
        $all = Get-RowCells $Grid ($row + 1)
        $lower = @(foreach ($c in $all) { if ($names[$c.Col] -cne $c.Text) { $c } })
        if ($lower.Count -eq 0) { $headerRows = 2 }
        else {
            # 縦に結合した見出しがあれば、2 行の見出し。無ければ、その下の行（「■」の行は飛ばす）が見出しの列を使っているかで決める
            $next = $lower
            if ($lower.Count -eq $all.Count) {
                $next = @()
                for ($n = $Index + 2; $n -lt $Grid.Rows.Count -and $Grid.Rows[$n] -eq $row + $n - $Index; $n++) {
                    $next = Get-RowCells $Grid $Grid.Rows[$n]
                    if (-not $next[0].Text.TrimStart().StartsWith('■')) { break }
                }
            }
            $joined = Join-MarkdownHeaderRows $upper $lower $next
            if ($joined) { $headerRows = 2; $names = @{}; foreach ($c in $joined.Keys) { $names[$c] = $joined[$c] } }
        }
    }
    $columns = [System.Collections.Generic.List[object]]::new()
    $keys = @{}
    $order = [int[]]::new($names.Count)
    $names.Keys.CopyTo($order, 0)
    [Array]::Sort($order)
    foreach ($c in $order) {
        $text = $names[$c]
        $key = $HeaderKeys[$text]
        if ($null -eq $key) { $key = ConvertTo-HeaderKey $text }
        $keys[$key] = $true
        $columns.Add([pscustomobject]@{ Col = $c; Name = $text.Replace('↵', '').Trim(); Key = $key })
    }
    return [pscustomobject]@{ Row = $row; Columns = $columns; HeaderRows = $headerRows; Keys = $keys }
}

function Get-HeaderSimilarity {
    #     2 つの見出しの集合で、同じ見出しの割合（多いほうの数に対する割合）
    param([hashtable] $A, [hashtable] $B)
    $same = 0
    foreach ($k in $A.Keys) { if ($B.ContainsKey($k)) { $same++ } }
    return $same / [math]::Max($A.Count, $B.Count)
}

# ---------------------------------------------------------------- 表の行


function Read-TableAt {
    #     見出し（Read-HeaderAt）の下の行を読む。戻り値: @{ Header; Rows（行番号）; Next（表の次の行の番号の、Rows の中の位置）; Extra（見出しの無い列。列番号 → $true）;
    #     Blank（番号だけの行の数）; Totals（合計の行の数）; Notes（注記の行の数）; Unread（続きか分からず読まなかった最初の行。無ければ 0） }
    #       空の行・「■」の行のあとは、番号が同じ形の行（A-05 の次の A-06）か、表の数・日付の列に数・日付のある行だけを続きとみなす（下にある別の表や注記を入れない）
    param($Grid, [int] $Index, $Head)
    $rows = [System.Collections.Generic.List[int]]::new()
    $extra = @{}
    $isColumn = @{}
    foreach ($c in $Head.Columns) { $isColumn[$c.Col] = $true }
    $gridRows = $Grid.Rows
    $oneRow = $Head.HeaderRows -eq 1
    $firstCol = $Head.Columns[0].Col
    $lastCol = $Head.Columns[$Head.Columns.Count - 1].Col
    $hasNo = $Head.Columns[0].Key -match '^(no|#|番号|項番|連番|通番|項目no|項目番号|id)$'
    $filled = @{}; $kinds = @{}   # 列 → 値のある行の数・そのうち数か日付の行の数
    $result = [pscustomobject]@{ Header = $Head; Rows = $rows; Next = 0; Extra = $extra; Blank = 0; Totals = 0; Notes = 0; Unread = 0 }
    $lastNo = ''                  # 前の行の番号の形（A-05 → A-0）
    $prev = $Head.Row + $Head.HeaderRows - 1
    $broken = $false
    for ($k = $Index + $Head.HeaderRows; $k -lt $gridRows.Count; $k++) {
        $row = $gridRows[$k]
        $cols = $Grid.Cols[$row]
        $cells = $Grid.Cells[$row]
        if ($row -gt $prev + 1) { $broken = $true }
        # 見出しと同じ行（印刷のページごとにくり返した見出し）
        if ($oneRow) {
            $repeated = $true
            foreach ($c in $Head.Columns) {
                $text = [string]$cells[$c.Col]
                $key = $HeaderKeys[$text]
                if ($null -eq $key) { $key = ConvertTo-HeaderKey $text }
                if ($key -cne $c.Key) { $repeated = $false; break }
            }
            if ($repeated) { $prev = $row; continue }
        }

        $in = 0; $out = 0; $evidence = $false
        foreach ($c in $cols) {
            if (-not $isColumn[$c]) { $out++; continue }
            $in++
            # まだ行を読んでいなければ（見出しのすぐ下が空の行・「■」の行）、どの列の数・日付でもよい
            if ($broken -and -not $evidence -and ($rows.Count -eq 0 -or ($kinds[$c] -and $kinds[$c] * 2 -ge $filled[$c])) -and (Get-ValueKind $Grid $row $c)) { $evidence = $true }
        }
        $no = ''
        if ($hasNo -and [string]$cells[$firstCol] -match '\d') { $no = [regex]::Replace([string]$cells[$firstCol], '\d+', '0') }
        if ($no -and ($no -ceq $lastNo -or $rows.Count -eq 0)) { $evidence = $true }
        if ($cells[$cols[0]].TrimStart().StartsWith('■') -and $cols.Count -le 2) { $broken = $true; $prev = $row; continue }
        # 空の行・「■」のあとと、見出しの列に値の少ない行は、続きの証拠がなければ表の終わり
        if ($broken -and -not $evidence) {
            # 番号の列に番号でない文字があれば、別の表の見出しなど（読まなかったことを知らせない）
            if ($in -ge 2 -and $out -eq 0 -and -not ($hasNo -and $cells.ContainsKey($firstCol) -and -not $no)) { $result.Unread = $row }
            break
        }
        if ($out -gt 0 -and $in -le $out) { if ($in -ge 2) { $result.Unread = $row }; break }
        $broken = $false
        $prev = $row
        if ($no) { $lastNo = $no }

        $first = ([string]$cells[$cols[0]]).Normalize([System.Text.NormalizationForm]::FormKC) -replace '\s|↵', ''
        if ($first -match '^(合計|小計|総計|総合計|計)$') { $result.Totals++; continue }
        if ($cols.Count -eq 1) {
            if ($first -match '^[※*注]') { $result.Notes++; continue }
            if ($hasNo -and $cols[0] -eq $firstCol) {
                if ((Get-ValueKind $Grid $row $firstCol) -or $first -match '^[0-9A-Za-z\-_.]+$') { $result.Blank++ } else { $result.Notes++ }
                continue
            }
        }
        $numbers = $Grid.Numbers[$row]
        foreach ($c in $cols) {
            if (-not $isColumn[$c]) { $extra[$c] = $true; continue }
            $filled[$c] = 1 + [int]$filled[$c]
            if (($numbers -and $numbers[$c]) -or $DatePattern.IsMatch($cells[$c])) { $kinds[$c] = 1 + [int]$kinds[$c] }
        }
        $rows.Add($row)
    }
    $result.Next = $k
    return $result
}

function Find-SheetTables {
    #     シートの表。Select（見出し → 読むか）を渡すと、その見出しの行からの表だけを返す。無ければ、上から順に表らしいところを全部返す
    #       Cache: 見出しの行番号 → 読んだ表、Heads: 行番号 → 読んだ見出し（同じシートをもう一度読むときに使う。Heads には、見出しの数だけで外れた行は入れない）
    param($Grid, [int] $MinColumns, [scriptblock] $Select, [switch] $AnyValue, [hashtable] $Cache, [hashtable] $Heads)
    $tables = New-Object System.Collections.Generic.List[object]
    $gridRows = $Grid.Rows
    for ($i = 0; $i -lt $gridRows.Count; $i++) {
        $row = $gridRows[$i]
        if ($Grid.Cols[$row].Count -lt $MinColumns) { continue }
        if ($Heads.ContainsKey($row)) { $head = $Heads[$row] }
        else { $head = Read-HeaderAt $Grid $i $MinColumns -AnyValue:$AnyValue; $Heads[$row] = $head }
        if (-not $head -or ($Select -and -not (& $Select $head))) { continue }
        $t = $Cache[$head.Row]
        if (-not $t) { $t = Read-TableAt $Grid $i $head; $Cache[$head.Row] = $t }
        if ($t.Rows.Count -eq 0 -and -not $Select) { continue }
        $tables.Add($t)
        $i = $t.Next - 1
    }
    return , $tables
}

function Select-TableForm {
    #     つなげる表の形を決める。同じ形（見出しの半分以上が同じ）の表の、枚数の 2 乗 × 行数がいちばん多いもの
    #     （どのシートにもある形を優先し、枚数が同じなら行の多いもの。表紙の枠のような小さな表を選ばないようにする）
    #     戻り値: 形の一覧（選んだものが先頭）。@{ Head; Members = 見出しの文字 → $true; Tables; Rows }
    param($Tables)
    $forms = [ordered]@{}
    foreach ($t in $Tables) {
        $sig = @($t.Header.Keys.Keys | Sort-Object) -join "`n"
        if (-not $forms.Contains($sig)) { $forms[$sig] = [pscustomobject]@{ Signature = $sig; Head = $t.Header; Tables = 0; Rows = 0 } }
        $forms[$sig].Tables++
        $forms[$sig].Rows += $t.Rows.Count
    }
    $rest = New-Object System.Collections.Generic.List[object]
    foreach ($f in $forms.Values) { $rest.Add($f) }
    $result = New-Object System.Collections.Generic.List[object]
    while ($rest.Count -gt 0 -and $result.Count -lt 4) {
        $best = $null; $bestScore = -1
        foreach ($f in $rest) {
            $tableCount = 0; $rowCount = 0
            $members = @{}
            foreach ($g in $rest) { if ((Get-HeaderSimilarity $f.Head.Keys $g.Head.Keys) -ge 0.5) { $tableCount += $g.Tables; $rowCount += $g.Rows; $members[$g.Signature] = $true } }
            $score = [double]$tableCount * $tableCount * $rowCount
            if ($score -gt $bestScore) { $bestScore = $score; $best = [pscustomobject]@{ Head = $f.Head; Members = $members; Tables = $tableCount; Rows = $rowCount } }
        }
        $result.Add($best)
        $next = New-Object System.Collections.Generic.List[object]
        foreach ($g in $rest) { if (-not $best.Members[$g.Signature]) { $next.Add($g) } }
        $rest = $next
    }
    return , $result
}

# ---------------------------------------------------------------- 列をそろえる


function Get-TableColumns {
    #     表の列（見出しのある列と、見出しの無い列）。同じ見出しが 2 つあれば「備考_2」にする。戻り値: @{ Col; Id; Name } の一覧
    param($Table)
    $count = @{}
    $list = @($Table.Header.Columns | ForEach-Object { [pscustomobject]@{ Col = $_.Col; Key = $_.Key; Name = $_.Name } })
    $list += @($Table.Extra.Keys | ForEach-Object { [pscustomobject]@{ Col = $_; Key = ''; Name = $NoHeaderName } })
    return , @(foreach ($c in @($list | Sort-Object Col)) {
            $count[$c.Key] = 1 + [int]$count[$c.Key]
            $id = $c.Key; $name = $c.Name
            if ($count[$c.Key] -gt 1) { $id = "$id`n$($count[$c.Key])"; $name = '{0}_{1}' -f $name, $count[$c.Key] }
            [pscustomobject]@{ Col = $c.Col; Id = $id; Name = $name }
        })
}

function Join-Columns {
    #     全部の表の列を、1 つの並びにする。あとの表にだけある列は、その表で左にある列の右に入れる。戻り値: @{ Id; Name（重ならない名前） } の一覧
    param($Tables)
    $order = New-Object System.Collections.Generic.List[object]
    foreach ($t in $Tables) {
        $at = -1
        foreach ($c in $t.Columns) {
            $found = -1
            for ($i = 0; $i -lt $order.Count; $i++) { if ($order[$i].Id -ceq $c.Id) { $found = $i; break } }
            if ($found -lt 0) { $found = $at + 1; $order.Insert($found, [pscustomobject]@{ Id = $c.Id; Name = $c.Name }) }
            $at = $found
        }
    }
    $used = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($n in @($FileColumn, $SheetColumn, $RowColumn)) { [void]$used.Add($n) }
    foreach ($c in $order) {
        $name = $c.Name; $n = 1
        while (-not $used.Add($name)) { $n++; $name = '{0}_{1}' -f $c.Name, $n }
        $c.Name = $name
    }
    return , $order
}

function Get-TextWidth {
    #     文字の幅（半角 1・全角 2。いちばん長い行）
    param([string] $Text)
    $max = 0
    foreach ($line in ($Text -split "`n")) {
        $w = 0
        foreach ($ch in $line.ToCharArray()) { if ([int]$ch -lt 0x100 -or ([int]$ch -ge 0xFF61 -and [int]$ch -le 0xFF9F)) { $w++ } else { $w += 2 } }
        if ($w -gt $max) { $max = $w }
    }
    return $max
}

function ConvertFrom-DateText {
    #     年月日の文字（2026/12/05）を日付にする（Excel で並べ替えができるように）。時刻があるもの・日付でないものは文字のまま
    param([string] $Text)
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact($Text, [string[]]@('yyyy/MM/dd', 'yyyy/M/d'), $invariant, [System.Globalization.DateTimeStyles]::None, [ref]$d) -and $d.Year -gt 1900) { return $d }
    return $Text
}

# ---------------------------------------------------------------- 実行


$outPath = ''
if ($OutXlsx) {
    $outPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutXlsx)
    if ([System.IO.Path]::GetExtension($outPath) -ne '.xlsx') { throw "保存先は .xlsx のファイルにしてください: $OutXlsx" }
}
$wanted = @($Header | ForEach-Object { ConvertTo-HeaderKey ([string]$_) } | Where-Object { $_ })

$files = Get-MergeSourceFiles -Paths $Path -OutPath $outPath -SkipTools @([System.IO.Path]::GetFileName($PSCommandPath), 'Merge-Excel.ps1') -NoRecurse:$NoRecurse
if ($files.Count -eq 0) { throw 'まとめる Excel のファイルがありません' }

# 値の入ったセルを読む（縦に結合したセルは、結合した各行の値として読む）
$searchArgs = @{ Pattern = '\S'; Path = @($files | ForEach-Object { [System.Management.Automation.WildcardPattern]::Escape($_.Path) }); Target = 'Value'; FillMerged = $true }
if ($SheetNamePattern) { $searchArgs['SheetNamePattern'] = $SheetNamePattern }
if ($SheetNameExclude) { $searchArgs['SheetNameExclude'] = $SheetNameExclude }
if ($SkipHiddenSheets) { $searchArgs['SkipHiddenSheets'] = $true }
if ($NoExcel) { $searchArgs['NoExcel'] = $true }
$books = ConvertTo-DesignBooks @(& (Join-Path $PSScriptRoot 'Search-Excel.ps1') @searchArgs 6>$null) -NoLabels

$sheets = New-Object System.Collections.Generic.List[object]
foreach ($f in $files) {
    if (-not $books.Contains($f.Path)) { continue }
    foreach ($name in $books[$f.Path].Sheets.Keys) { $sheets.Add([pscustomobject]@{ File = $f; Name = $name; Grid = $books[$f.Path].Sheets[$name]; Cache = @{}; Heads = @{} }) }
}

# つなげる表の形を決める
$others = @()
if ($wanted.Count -gt 0) {
    $select = { param($h) foreach ($w in $wanted) { if (-not $h.Keys.ContainsKey($w)) { return $false } }; return $true }
    $minColumns = 1
}
else {
    $all = New-Object System.Collections.Generic.List[object]
    foreach ($s in $sheets) { foreach ($t in (Find-SheetTables $s.Grid 3 -Cache $s.Cache -Heads $s.Heads)) { $all.Add($t) } }
    if ($all.Count -eq 0) { throw '表が見つかりませんでした（見出しが 3 つ以上並ぶ行の下に、値の行があるところを表とみなします）。見出しの数が少ない表は、-Header で見出しを指定してください' }
    $forms = Select-TableForm $all
    $formKeys = $forms[0].Head.Keys
    $others = @($forms | Select-Object -Skip 1 | Where-Object { $_.Tables -gt 1 })
    $select = { param($h) return (Get-HeaderSimilarity $formKeys $h.Keys) -ge 0.5 }
    $minColumns = [math]::Max(2, [int][math]::Floor($formKeys.Count / 2))
}

$tables = New-Object System.Collections.Generic.List[object]
foreach ($s in $sheets) {
    foreach ($t in (Find-SheetTables $s.Grid $minColumns $select -AnyValue:($wanted.Count -gt 0) -Cache $s.Cache -Heads $s.Heads)) {
        $tables.Add([pscustomobject]@{ File = $s.File; Sheet = $s.Name; Grid = $s.Grid; Header = $t.Header; Rows = $t.Rows; Extra = $t.Extra; Blank = $t.Blank; Totals = $t.Totals; Notes = $t.Notes; Unread = $t.Unread; Columns = $null })
    }
}
if ($tables.Count -eq 0) { throw ('見出し「{0}」がそろった行のある表が見つかりませんでした' -f (@($Header) -join '」「')) }
foreach ($t in $tables) { $t.Columns = Get-TableColumns $t }
$columns = Join-Columns $tables

# 行をつなげる
$objects = New-Object System.Collections.Generic.List[object]
$sheetRows = New-Object System.Collections.Generic.List[object]
$widths = @{}
$shared = @{}
foreach ($t in $tables) { foreach ($c in $t.Columns) { $shared[$c.Id] = 1 + [int]$shared[$c.Id] } }
foreach ($t in $tables) {
    $colOf = @{}
    foreach ($c in $t.Columns) { $colOf[$c.Id] = $c.Col }
    $targets = @(foreach ($c in $columns) { [pscustomobject]@{ Id = $c.Id; Name = $c.Name; Col = $colOf[$c.Id] } })
    $fileName = $t.File.Name
    $filePath = $t.File.Path
    $place = "'{0}'!{1}" -f $t.Sheet.Replace("'", "''"), (ConvertTo-ColumnName $t.Header.Columns[0].Col)
    foreach ($r in $t.Rows) {
        $cells = $t.Grid.Cells[$r]
        $numbers = $t.Grid.Numbers[$r]
        $record = [ordered]@{ $FileColumn = $fileName; $SheetColumn = $t.Sheet; $RowColumn = $r }
        $values = New-Object System.Collections.Generic.List[object]
        $values.Add($fileName); $values.Add($t.Sheet); $values.Add([double]$r)
        foreach ($c in $targets) {
            # 数は数、年月日は日付、それ以外は文字（オブジェクトの日付は文字のまま）
            $v = ''
            $col = $c.Col
            if ($col -and $cells.ContainsKey($col)) { $v = $cells[$col] }
            if ($v -and $numbers -and $numbers[$col]) {
                $v = [double]::Parse($v, $invariant)
                $values.Add($v)
                if ([math]::Floor($v) -eq $v -and [math]::Abs($v) -lt 1e15) { $v = [long]$v }
            }
            elseif ($DatePattern.IsMatch($v)) { $values.Add((ConvertFrom-DateText $v)) }
            else { $v = $v.Replace('↵', "`n"); $values.Add($v) }
            $record[$c.Name] = $v
            if ($sheetRows.Count -lt 500) {
                # 全部が全角でも今の幅を超えない文字は、測らない
                $text = [string]$v
                if ($text.Length * 2 -gt [int]$widths[$c.Id]) { $w = Get-TextWidth $text; if ($w -gt [int]$widths[$c.Id]) { $widths[$c.Id] = $w } }
            }
        }
        $objects.Add([pscustomobject]$record)
        $sheetRows.Add(@{ Values = $values.ToArray(); Link = @{ Column = 0; Path = $filePath; Location = $place + $r; Tooltip = '元のファイルのこの行を開く' } })
    }
}

# 読み取り結果（ファイル・シートごとに、どの表を何行読んだか）
$logRows = New-Object System.Collections.Generic.List[object]
$unread = 0
$noTable = New-Object System.Collections.Generic.List[string]
$hiddenTables = New-Object System.Collections.Generic.List[string]   # 非表示のシートの表
$struckTables = New-Object System.Collections.Generic.List[string]   # 取り消し線の付いた行のある表
$struckRows = 0
foreach ($f in $files) {
    $own = @($tables | Where-Object { $_.File -eq $f })
    if ($own.Count -eq 0) {
        $note = 'つなげる形の表がありません'
        if (-not $books.Contains($f.Path)) { $note = '値を読めませんでした（空のブックか、読めないファイル）' }
        $noTable.Add($f.Name)
        $logRows.Add(@{ Values = @($f.Name, '', '', [double]0, '', '', $note, $f.Modified.ToString('yyyy/MM/dd HH:mm', $invariant), $f.Path) })
        continue
    }
    # つなげた表では見分けが付かなくなるもの（非表示のシート・取り消し線）
    $hidden = Get-HiddenSheets $f.Path
    $strikes = Get-StrikeCells $f.Path
    foreach ($t in $own) {
        $has = @{}
        foreach ($c in $t.Columns) { $has[$c.Id] = $true }
        $missing = @($columns | Where-Object { -not $has[$_.Id] } | ForEach-Object { $_.Name })
        $only = @()
        if ($tables.Count -gt 1) { $only = @($columns | Where-Object { $has[$_.Id] -and $shared[$_.Id] -eq 1 } | ForEach-Object { $_.Name }) }
        $notes = @()
        if ($t.Blank -gt 0) { $notes += '番号だけの行を {0} 行除いた' -f $t.Blank }
        if ($t.Totals -gt 0) { $notes += '合計の行を {0} 行除いた' -f $t.Totals }
        if ($t.Notes -gt 0) { $notes += '注記の行を {0} 行除いた' -f $t.Notes }
        if ($hidden[$t.Sheet]) { $notes += '非表示のシート'; if ($t.Rows.Count -gt 0) { $hiddenTables.Add(('{0} の「{1}」' -f $f.Name, $t.Sheet)) } }
        if ($strikes[$t.Sheet]) {
            $cells = $strikes[$t.Sheet]
            $letters = @($t.Columns | ForEach-Object { ConvertTo-ColumnName $_.Col })
            $struck = @(foreach ($r in $t.Rows) { foreach ($l in $letters) { if ($cells.ContainsKey("$l$r")) { $r; break } } })
            if ($struck.Count -gt 0) {
                $struckRows += $struck.Count
                $struckTables.Add(('{0} の「{1}」' -f $f.Name, $t.Sheet))
                $notes += '取り消し線のある行が {0} 行ある（{1}{2} 行目）' -f $struck.Count, (@($struck | Select-Object -First 10) -join '・'), $(if ($struck.Count -gt 10) { ' など' })
            }
        }
        if ($t.Unread -gt 0) { $unread++; $notes += '{0} 行目から下は、表の続きか分からないので読んでいない' -f $t.Unread }
        $logRows.Add(@{ Values = @($f.Name, $t.Sheet, [double]$t.Header.Row, [double]$t.Rows.Count, ($missing -join '、'), ($only -join '、'), ($notes -join '、'), $f.Modified.ToString('yyyy/MM/dd HH:mm', $invariant), $f.Path) })
    }
}

$usedFiles = @($tables | ForEach-Object { $_.File.Path } | Select-Object -Unique).Count
Write-Host ('{0} ファイル・{1} 個の表の {2} 行を、1 つの表につなげました（見出し: {3}）' -f $usedFiles, $tables.Count, $objects.Count, (@($columns | ForEach-Object { $_.Name }) -join '・'))
if ($noTable.Count -gt 0) { Write-Warning ('表をつなげなかったファイルが {0} 件あります: {1}' -f $noTable.Count, ($noTable -join '・')) }
if ($unread -gt 0) { Write-Warning ('表の続きか分からず、読まなかった行のある表が {0} 個あります。「読み取り結果」のシートの備考で、元のファイルを確かめてください' -f $unread) }
if ($hiddenTables.Count -gt 0) { Write-Warning ('非表示のシートの表もつなげました（{0} 個）: {1}。古い版などで要らなければ、-SkipHiddenSheets（画面では「詳細な設定」の「非表示のシートを除く」）を付けてください' -f $hiddenTables.Count, (Join-FileName $hiddenTables)) }
if ($struckTables.Count -gt 0) { Write-Warning ('取り消し線の付いた行も、普通の行としてつなげました（{0} 行）: {1}{2}' -f $struckRows, (Join-FileName $struckTables), $(if ($outPath) { '。行の番号は「読み取り結果」のシートの備考にあります' })) }
foreach ($o in $others) {
    $names = @($o.Head.Columns | Select-Object -First 4 | ForEach-Object { $_.Name })
    Write-Host ("ほかの形の表: {0} 個・{1} 行（見出し: {2} …）。つなげるなら -Header {3}" -f $o.Tables, $o.Rows, ($names -join '・'), (@($names | Select-Object -First 3 | ForEach-Object { "'{0}'" -f $_.Replace("'", "''") }) -join ', '))
}

if ($outPath) {
    $width = { param([string] $Text, [int] $Content) [math]::Min(50, [math]::Max(6, [math]::Max((Get-TextWidth $Text) + 3, $Content + 1))) }
    $defs = @(@{ Header = $FileColumn; Width = 30 }, @{ Header = $SheetColumn; Width = 16 }, @{ Header = $RowColumn; Width = 8 })
    foreach ($c in $columns) { $defs += @{ Header = $c.Name; Width = (& $width $c.Name ([int]$widths[$c.Id])) } }
    $directory = [System.IO.Path]::GetDirectoryName($outPath)
    if ($directory) { New-Item -ItemType Directory -Force -Path $directory | Out-Null }
    try {
        Export-Workbook -FilePath $outPath -Sheets @(
            @{ Name = 'まとめた表'; Columns = $defs; Rows = $sheetRows },
            @{ Name = '読み取り結果'; Columns = @(@{ Header = 'ファイル'; Width = 34 }, @{ Header = 'シート'; Width = 16 }, @{ Header = '見出しの行'; Width = 11 }, @{ Header = '読んだ行数'; Width = 11 }, @{ Header = 'この表に無い見出し'; Width = 34 }, @{ Header = 'この表にだけある見出し'; Width = 34 }, @{ Header = '備考'; Width = 44 }, @{ Header = '元のファイルの更新日時'; Width = 22 }, @{ Header = '元のファイルの場所'; Width = 60 }); Rows = $logRows }
        )
    }
    catch { throw "保存できませんでした。同名のファイルを Excel で開いていませんか: $outPath（$($_.Exception.Message)）" }
    Write-Host "結果を保存しました: $outPath"
}

$objects

# .SYNOPSIS
#     複数の Excel にある同じ形の一覧（課題一覧・指摘一覧など）の行を、元のファイル・シート・行の分かる 1 つの表につなげます（Excel 不要）。
#
# .DESCRIPTION
#     担当者ごと・機能ごと・月ごとに分かれた一覧を、フィルターや集計のできる 1 つの表にします。元のファイルは変えません。
#
#       ・つなげる表は、見出しから自動で決めます（多くのシートにある、同じ形で行の多い表）。違う表が選ばれたときや、
#         見出しが 2 つ以下の表は、-Header で見出しを指定します
#       ・列は見出しでそろえるので、列の順番が違っていても、足した列があってもつながります。見出しの全角半角・空白・改行・後ろの「.」の違いは区別しません
#       ・左に「元ファイル」「元シート」「元の行」の列を付けます。元ファイルの名前をクリックすると、元のファイルのその行を開きます
#       ・番号だけの行（あらかじめ番号を振ってある空の行）・合計の行・注記の行は除きます。除いた数は「読み取り結果」のシートに書きます
#       ・縦に結合したセルは、結合した各行の値にします。数式は、計算した値にします
#       ・非表示のシートの表と、取り消し線の付いた行もつなげて、警告で知らせます
#
#     シートを書式・図形ごと 1 枚ずつ残して 1 つのブックにまとめるときは、Merge-Excel.ps1 を使います。
#
# .PARAMETER Path
#     まとめるファイル・フォルダ（複数・ワイルドカード可）。指定した順につなげます。フォルダの中はパスの順です。
#
# .PARAMETER OutXlsx
#     つなげた表の保存先（.xlsx）。「まとめた表」と「読み取り結果」のシートを作ります。省略すると、行のオブジェクトを返すだけです。
#
# .PARAMETER Header
#     つなげる表の見出し（例: 'No', '指摘内容'）。指定した見出しが全部ある行を、表の見出しとみなします。2 行の見出しは「予定 開始」のように上下をつなげて書きます。
#
# .PARAMETER SheetNamePattern
#     読むシートの名前（正規表現）。
#
# .PARAMETER SheetNameExclude
#     読まないシートの名前（正規表現。例: '^(表紙|改訂履歴)$'）。
#
# .PARAMETER SkipHiddenSheets
#     非表示のシートを読みません。
#
# .PARAMETER NoRecurse
#     サブフォルダの中のファイルを読みません。
#
# .PARAMETER NoExcel
#     Excel を起動しません（.xls・.xlsb は読みません）。
#
# .EXAMPLE
#     # フォルダの中の課題一覧を 1 つの表にする
#     .\Join-ExcelTable.ps1 D:\課題一覧 D:\課題一覧_まとめ.xlsx
#
# .EXAMPLE
#     # 設計書のフォルダから、画面項目定義の表だけをつなげる
#     .\Join-ExcelTable.ps1 D:\設計書 D:\画面項目_全画面.xlsx -Header 項目名, 項目ID
#
# .EXAMPLE
#     # 終わっていない課題だけを CSV にする
#     .\Join-ExcelTable.ps1 D:\課題一覧 | Where-Object { $_.状態 -ne '完了' } | Export-Csv D:\残り.csv -NoTypeInformation -Encoding UTF8
#
# .OUTPUTS
#     つなげた行ごとに 1 件（元ファイル・元シート・元の行と、表の見出しの列）。
#
