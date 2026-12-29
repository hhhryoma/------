[CmdletBinding(SupportsShouldProcess = $true, DefaultParameterSetName = 'Find')]
param(
    [Parameter(Mandatory = $true, Position = 0, ParameterSetName = 'Find')]
    [string[]] $Path,

    [Parameter(Position = 1, ParameterSetName = 'Find')]
    [string[]] $DesignPath,

    [Parameter(ParameterSetName = 'Find')]
    [string] $Header,

    [Parameter(ParameterSetName = 'Find')]
    [switch] $NoRecurse,

    [Parameter(Mandatory = $true, ParameterSetName = 'Apply')]
    [string] $Plan,

    [Parameter(ParameterSetName = 'Apply')]
    [switch] $UseHint,

    [Parameter(ParameterSetName = 'Apply')]
    [string] $BackupDir,

    [Parameter(ParameterSetName = 'Apply')]
    [switch] $Force,

    [string] $OutXlsx
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
$searchScript = Join-Path $PSScriptRoot 'Search-Excel.ps1'

foreach ($name in @('OutXlsx', 'Plan')) {
    $v = Get-Variable -Name $name -ValueOnly
    if ($v) { Set-Variable -Name $name -Value $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($v) -WhatIf:$false }
}
if ($OutXlsx -and [System.IO.Path]::GetExtension($OutXlsx) -ne '.xlsx') { throw "-OutXlsx の拡張子は .xlsx にしてください: $OutXlsx" }

Update-TypeData -TypeName 'DuplicateId.Item' -DefaultDisplayPropertySet Usage, Id, NewId, Text, File, Location, Note -Force -WhatIf:$false -Confirm:$false

$nfkc = [System.Text.NormalizationForm]::FormKC
$NewSheet = '新しい番号'
$UseSheet = '使っている所'
$UsedSheet = '使用中の番号'
$NotListed = '（一覧に無い ID）'   # 使っている所のシートの、選ぶ欄に入れておく文字

function ConvertTo-IdKey {
    #     ID を比べるための形（全角・半角と、大文字・小文字をそろえる）
    param([string] $Text)
    return ([string]$Text).Normalize($nfkc).Trim().ToUpperInvariant()
}

function Get-IdBody {
    #     ID の文字の正規表現（全角で書いたものにも一致する）
    param([string] $Text)
    return @(foreach ($c in $Text.ToCharArray()) {
            if ([int]$c -gt 0x20 -and [int]$c -lt 0x7F) { '[{0}{1}]' -f [regex]::Escape([string]$c).Replace('-', '\-'), [char]([int]$c + 0xFEE0) } else { [regex]::Escape([string]$c) }
        }) -join ''
}

function Get-IdPattern {
    #     文の中の ID に一致する正規表現（E001 が E0010 や SE001 に一致しないようにする）。Body は ID の部分の正規表現
    #       Whole: 「_」も ID の続きとみなす（T_ORDER が T_ORDER_DETAIL に一致しないように）。番号で終わる ID は、SCR001_受注一覧 のように後ろに名前を付けて書くので、みなさない
    param([string] $Body, [bool] $Whole)
    $letter = '0-9A-Za-z０-９Ａ-Ｚａ-ｚ'
    if ($Whole) { $letter += '_＿' }
    return '(?<![{0}]){1}(?![{0}])' -f $letter, $Body
}

function Get-IdMatches {
    #     文の中の、その ID の所（出てくる順）。数式は、" " で囲んだ文字の中だけ（C01 のようなセルの番地と間違えないため）
    param([string] $Text, [string] $Id, [string] $Kind)
    $rx = [regex]::new((Get-IdPattern (Get-IdBody $Id) (Test-WholeId $Id)), [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant')
    $quoted = @()
    if ($Kind -eq '数式') { $quoted = @([regex]::Matches($Text, '"(?:[^"]|"")*"')) }
    foreach ($m in $rx.Matches($Text)) {
        if ($Kind -ne '数式' -or @($quoted | Where-Object { $_.Index -lt $m.Index -and $_.Index + $_.Length -ge $m.Index + $m.Length }).Count -gt 0) { $m }
    }
}

function Test-WholeId {
    param([string] $Id)
    return $Id.Contains('_') -or $Id -notmatch '\d'
}

# ================================================================ 1 回目: 重複を見つける


function ConvertTo-HeaderText {
    #     見出しの文字（改行・空白と、後ろの「（必須）」などを除き、全角・半角をそろえる）
    param([string] $Text)
    return $Text.Replace('↵', '').Normalize($nfkc) -replace '\s', '' -replace '\([^()]*\)$', ''
}

function Get-HeaderRank {
    #     見出し（ConvertTo-HeaderText 済み）が ID の列らしいか。0: 違う、1: 〜ID、2: 〜番号・〜コード
    #     ほかの表の ID を書く列（遷移先画面ID など）と、テーブル定義書の列の物理名（ORDER_ID・orderId など）は除く
    param([string] $Text)
    if ($Text -match '^(?:遷移|参照|関連|対応|呼出|呼び出し|起動|親|上位|前|次)') { return 0 }
    if ($Text -match '^[\x00-\x7F]+$') { if ($Text -cmatch '^(?:[A-Z]{0,12}|[A-Z][a-z]+)ID$') { return 1 }; return 0 }
    if ($Text -match '(?:ID|識別子)$') { return 1 }
    if ($Text -match '(?:番号|コード|CD)$' -and $Text -notmatch '^(?:行|明細|版|電話|郵便)?番号$|^項番号?$') { return 2 }
    return 0
}

function Test-HeaderRow {
    #     見出しの行か（数のセルや、画面の見本の丸数字が無く、2 つ以上のセルがある）
    param($Grid, [int] $Row)
    if ($Grid.Cols[$Row].Count -lt 2 -or ($Grid.Numbers[$Row] -and $Grid.Numbers[$Row].Count -gt 0)) { return $false }
    foreach ($c in $Grid.Cols[$Row]) { if ([string]$Grid.Cells[$Row][$c] -match '^\s*(?:\d+$|[\u2460-\u2473\u3251-\u325F\u32B1-\u32BF])') { return $false } }
    return $true
}

function Test-SheetScope {
    #     画面やテーブルごとに付ける ID か（項目ID・イベントID など。違うシートの同じ ID は、重複ではない）
    param([string] $Text)
    return $Text -match '^(?:画面)?(?:項目|イベント|アクション|処理|ボタン|カラム|列|手順|ステップ)'
}

function Get-IdText {
    #     ID の列のセルが ID なら、その文字（全角は半角にそろえる）。ID でない文字（「欠番」「-」「TBD」など）は空
    param([string] $Text)
    $t = $Text.Normalize($nfkc).Trim()
    if ($t.Length -gt 60 -or $t -notmatch '^[\p{L}\p{Nd}][\p{L}\p{Nd}_.\-]*$' -or $t -match '^(?:TBD|TBC|N\.?[AO]\.?|NONE|X+)$') { return '' }
    if ($t -notmatch '\d' -and $t -notmatch '^[A-Za-z_.\-]+$') { return '' }
    return $t
}

function Get-HeaderStem {
    #     ID の見出しから、何の ID かを取り出す（メッセージID → メッセージ）
    param([string] $Text)
    return $Text -replace '(?:ID|識別子|番号|コード|CD)$', ''
}

function Find-MainColumn {
    #     表の行の内容を表す列（画面ID の表の「画面名」、メッセージID の表の「メッセージ」など）。無ければ 0
    param($Grid, [int] $HeaderRow, [int] $IdCol, [int[]] $Rows)
    $labels = @{}
    foreach ($c in $Grid.Cols[$HeaderRow]) { $labels[$c] = ConvertTo-HeaderText ([string]$Grid.Cells[$HeaderRow][$c]) }
    $stem = Get-HeaderStem $labels[$IdCol]
    $best = 0; $bestScore = 0
    foreach ($c in $Grid.Cols[$HeaderRow]) {
        if ($c -eq $IdCol) { continue }
        $label = $labels[$c]
        if ((Get-HeaderRank $label) -gt 0 -or $label -match '^(?:No\.?|#|項番|連番|通番|番号)$') { continue }
        $length = 0; $filled = 0
        foreach ($r in $Rows) {
            $text = [string]$Grid.Cells[$r][$c]
            if (-not $text.Trim() -or ($Grid.Numbers[$r] -and $Grid.Numbers[$r][$c])) { continue }
            $filled++; $length += [math]::Min($text.Length, 40)
        }
        if ($filled -eq 0) { continue }
        $score = $length / $filled
        if ($label -match '(?:名|名称|タイトル|件名|内容|文言|メッセージ|説明|概要|要件|本文|テキスト)$') { $score += 100 }
        if ($stem -and $label.StartsWith($stem)) { $score += 200 }
        if ($label -match '区分|種別|担当|作成|更新|分類|状態|備考') { $score -= 150 }
        $score *= [math]::Min(1, 2 * $filled / $Rows.Count)
        if ($best -eq 0 -or $score -gt $bestScore) { $best = $c; $bestScore = $score }
    }
    return $best
}

function Find-IdTables {
    #     シートの中の、ID の列のある表。Want（比べる形の見出し）があれば、その見出しの列だけを見る。
    #     戻り値: @{ File; Path; Sheet; HeaderRow; Header; Columns = @(@{ Col; Name; Label; Rank; Rows; Ids; Distinct }) } の一覧（ID の列は左から）
    param($Book, [string] $Sheet, [string] $Want)
    $grid = $Book.Sheets[$Sheet]
    $tables = New-Object System.Collections.Generic.List[object]
    $done = @{}   # 読んだ見出し（表の途中でくり返した見出し）
    for ($i = 0; $i -lt $grid.Rows.Count; $i++) {
        $row = $grid.Rows[$i]
        if (-not $Want -and -not (Test-HeaderRow $grid $row)) { continue }
        $columns = New-Object System.Collections.Generic.List[object]
        foreach ($c in $grid.Cols[$row]) {
            if ($done["$row,$c"]) { continue }
            $label = ConvertTo-HeaderText ([string]$grid.Cells[$row][$c])
            if ($Want) { if ($label -ne $Want) { continue }; $rank = 1 } else { $rank = Get-HeaderRank $label; if ($rank -eq 0) { continue } }
            # 「テーブルID | T_ORDER」のように、右のセルが値の欄は、一覧の見出しではない
            $right = [string]$grid.Cells[$row][$c + 1]
            if ($right -and (Get-IdText $right) -match '[\d_]') { continue }
            $rows = New-Object System.Collections.Generic.List[int]
            $ids = New-Object System.Collections.Generic.List[string]
            $other = New-Object System.Collections.Generic.List[string]
            for ($j = $i + 1; $j -lt $grid.Rows.Count; $j++) {
                $r = $grid.Rows[$j]
                if (-not $grid.Cells[$r].ContainsKey($c)) { continue }
                $text = [string]$grid.Cells[$r][$c]
                if (-not $text.Trim()) { continue }
                if ((ConvertTo-HeaderText $text) -eq $label) { $done["$r,$c"] = $true; continue }
                $id = Get-IdText $text
                if (-not $id) {
                    # 下にある別の表の見出しなら、表の終わり。「欠番」などの行は飛ばす
                    $names = @($grid.Cols[$r] | Where-Object { $grid.Labels[$r][$_] -notmatch '\d' -and $grid.Labels[$r][$_].Length -le 15 })
                    if ($names.Count -ge 3 -and $names.Count -eq $grid.Cols[$r].Count) { break }
                    if ($grid.Cols[$r].Count -gt 1 -and (ConvertTo-HeaderText $text) -notmatch '^(?:欠番|廃番|廃止|削除|未使用|予備|予約|未定|なし|同上|[〃\-ー―‐]+)$') { $other.Add(('{0}!{1}{2}「{3}」' -f $Sheet, (ConvertTo-ColumnName $c), $r, $text)) }
                    continue
                }
                $rows.Add($r); $ids.Add($id)
            }
            # 見出しと値を横に並べた表（「IF ID: IF001」の下に「IF名」など）は、一覧ではない
            if ($rows.Count -eq 0 -or $other.Count -gt $rows.Count) { continue }
            $distinct = @($ids | ForEach-Object { ConvertTo-IdKey $_ } | Select-Object -Unique).Count
            $columns.Add([pscustomobject]@{ Col = $c; Name = $label; Label = $label; Stem = (Get-HeaderStem $label); Rank = $rank; Rows = $rows; Ids = $ids; Distinct = $distinct; Other = $other })
        }
        if ($columns.Count -gt 0) { $tables.Add([pscustomobject]@{ File = $Book.File; Path = $Book.Path; Sheet = $Sheet; HeaderRow = $row; Columns = $columns; Grid = $grid; Main = 0 }) }
    }
    return , $tables
}

function Select-IdColumn {
    #     表の ID の列を 1 つ選ぶ。「〜ID」の列を優先し、いくつもあれば左のもの。ただし、行をまとめる列（画面項目の表の画面ID など）は飛ばす。
    #     どの列も同じ ID のくり返し（ほかの一覧の ID を書いた表）なら、決められない（$null）
    param($Table)
    $rank = ($Table.Columns | Measure-Object -Property Rank -Minimum).Minimum
    $list = @($Table.Columns | Where-Object { $_.Rank -eq $rank })
    if ($list.Count -eq 1) { return $list[0] }
    for ($i = 0; $i -lt $list.Count; $i++) {
        if (Test-SheetScope $list[$i].Name) { return $list[$i] }
        if ($list[$i].Distinct * 2 -le $list[$i].Rows.Count) { continue }
        if ($i + 1 -lt $list.Count -and (Test-SheetScope $list[$i + 1].Name)) { continue }
        return $list[$i]
    }
    return $null
}

function New-Definition {
    param($Table, $Column, [int] $Index)
    $r = $Column.Rows[$Index]
    # 画面ごとに付ける ID（項目ID など）は、同じシートの、同じ画面（左にある画面ID の列）の中だけで重複を見る
    $scope = ''
    if (Test-SheetScope $Column.Name) {
        $scope = $Table.Path + '|' + $Table.Sheet
        foreach ($c in $Table.Grid.Cols[$Table.HeaderRow]) {
            if ($c -ge $Column.Col -or (Get-HeaderRank (ConvertTo-HeaderText ([string]$Table.Grid.Cells[$Table.HeaderRow][$c]))) -ne 1) { continue }
            # 最初の行にだけ画面ID を書いた表（結合したセルなど）もある
            for ($n = $r; $n -gt $Table.HeaderRow; $n--) {
                $text = ''
                if ($Table.Grid.Cells.ContainsKey($n)) { $text = ([string]$Table.Grid.Cells[$n][$c]).Trim() }
                if ($text) { $scope += '|' + (ConvertTo-IdKey $text); break }
            }
        }
    }
    $cell = (ConvertTo-ColumnName $Column.Col) + $r
    $main = ''
    if ($Table.Main) { $main = ([string]$Table.Grid.Cells[$r][$Table.Main]).Trim() }
    # No などの番号と ID を除いた、行の文（同じ内容の行かを見る）
    $rest = @(foreach ($c in $Table.Grid.Cols[$r]) {
            if ($c -eq $Column.Col -or ($Table.Grid.Numbers[$r] -and $Table.Grid.Numbers[$r][$c])) { continue }
            '{0}={1}' -f $c, $Table.Grid.Labels[$r][$c]
        }) -join "`n"
    $id = $Column.Ids[$Index]
    return [pscustomobject]@{ Id = $id; Key = (ConvertTo-IdKey $id); Raw = [string]$Table.Grid.Cells[$r][$Column.Col]; NewId = ''; Main = $main; Rest = $rest; Header = $Column.Name; Scope = $scope
        File = $Table.File; Path = $Table.Path; Sheet = $Table.Sheet; Row = $r; Col = $Column.Col; Cell = $cell; Place = ('{0}|{1}|{2}' -f $Table.Path, $Table.Sheet, $cell); Location = ('{0}!{1}' -f $Table.Sheet, $cell); Notes = @(); Label = '' }
}

function Split-IdNumber {
    #     ID を、番号の前・番号・後ろに分ける（最後の数の並びを番号とみなす）。番号が無ければ $null
    param([string] $Id)
    $m = [regex]::Match($Id, '^(.*?)(\d+)(\D*)$')
    if (-not $m.Success) { return $null }
    $digits = $m.Groups[2].Value
    return [pscustomobject]@{ Head = $m.Groups[1].Value; Digits = $digits; Tail = $m.Groups[3].Value; Width = $digits.Length
        Key = ('{0}|{1}|{2}' -f $m.Groups[1].Value, $m.Groups[3].Value, $digits.Length).ToUpperInvariant() }
}

function Set-NewId {
    #     重複した行の 2 つ目からに、使っていない番号を付ける（いちばん大きい番号の次から。桁があふれるなら、空いている番号）
    param($Definition, [hashtable] $Used, [hashtable] $Last)
    $part = Split-IdNumber $Definition.Id
    if (-not $part) { $Definition.Notes += '番号の無い ID なので、新しい ID を書いてください'; return }
    $make = { param([long] $n) $part.Head + ([string]$n).PadLeft($part.Width, '0') + $part.Tail }
    $n = [long]$Last[$part.Key] + 1
    while ($Used.ContainsKey((ConvertTo-IdKey (& $make $n)))) { $n++ }
    if (([string]$n).Length -gt $part.Width -and $part.Head + $part.Tail) {
        $free = [long]$part.Digits + 1
        while ($Used.ContainsKey((ConvertTo-IdKey (& $make $free)))) { $free++ }
        if (([string]$free).Length -le $part.Width) { $n = $free } else { $Definition.Notes += '空いている番号が無いので、桁を増やしました' }
    }
    elseif ($n -gt [long]$Last[$part.Key]) { $Last[$part.Key] = $n }
    $Definition.NewId = & $make $n
    $Used[(ConvertTo-IdKey $Definition.NewId)] = $true
}

$plainOf = @{}   # 内容 → 比べる形
$nameOf = @{}    # 内容 → 英字の名前（クラス名など）の大文字。そうでなければ空

function Get-NameKey {
    #     内容が、英字の 1 つの名前（OrderSearchDto など）なら、その大文字
    param([string] $Text)
    if (-not $nameOf.ContainsKey($Text)) {
        $t = (ConvertTo-Label $Text).Replace('↵', '')
        $nameOf[$Text] = ''
        if ($t.Length -ge 4 -and $t -match '^[A-Za-z][A-Za-z0-9_]*$' -and $Text.Trim() -notmatch '[A-Za-z0-9_][ 　]+[A-Za-z0-9_]') { $nameOf[$Text] = $t.ToUpperInvariant() }
    }
    return $nameOf[$Text]
}

function Get-NameWords {
    #     文の中の、英字の名前（大文字にしたもの）
    param([string[]] $Texts)
    foreach ($t in $Texts) { foreach ($m in [regex]::Matches(([string]$t).Normalize($nfkc).ToUpperInvariant(), '[A-Z][A-Z0-9_]{3,}')) { $m.Value } }
}

function Select-SameStart {
    #     文の中の名前と、始めの部分が同じ名前の行（一覧の名前が途中で切れているときなど）。戻り値: 行の並び
    param($Definitions, [string[]] $Texts)
    $words = @(Get-NameWords $Texts | Where-Object { $_.Length -ge 8 } | Select-Object -Unique)
    if ($words.Count -eq 0) { return }
    foreach ($d in $Definitions) {
        $name = $nameOf[$d.Main]
        if ($null -eq $name) { $name = Get-NameKey $d.Main }
        if ($name.Length -lt 8) { continue }
        foreach ($w in $words) { if ($w.StartsWith($name, [System.StringComparison]::Ordinal) -or $name.StartsWith($w, [System.StringComparison]::Ordinal)) { $d; break } }
    }
}

function Select-Definition {
    #     使っている所が、重複した行のどれのことかを、同じ行（セル以外は、その文）に書いてある内容から決める。決められなければ $null
    param($Definitions, [string[]] $Texts)
    $plain = { param([string] $t) (ConvertTo-Label $t).Replace('↵', '').ToUpperInvariant() }
    $all = @($Texts | ForEach-Object { & $plain $_ })
    $words = $null
    $found = @(foreach ($d in $Definitions) {
            $m = $plainOf[[string]$d.Main]
            if ($null -eq $m) { $m = & $plain $d.Main; $plainOf[[string]$d.Main] = $m }
            if (-not $m) { continue }
            # 短い内容（「受注」など）は、ほかの文の一部として出てくるので、セル全体が同じときだけ
            $hit = $all -ccontains $m
            # OrderSearch は、OrderSearchDto の中にあっても、別の名前
            # （行の数だけくり返すので、調べたものは関数を呼ばずに使う）
            $name = $nameOf[$d.Main]
            if ($null -eq $name) { $name = Get-NameKey $d.Main }
            if (-not $hit -and $name) { if ($null -eq $words) { $words = @(Get-NameWords $Texts) }; $hit = $words -ccontains $name }
            elseif (-not $hit -and $m.Length -ge 4) { foreach ($t in $all) { if ($t.Contains($m)) { $hit = $true; break } } }
            if ($hit) { [pscustomobject]@{ Definition = $d; Text = $m } }
        })
    # 「受注一覧」と「受注一覧印刷」のように、一方がもう一方を含むなら、長いほう
    $found = @($found | Where-Object { $x = $_; @($found | Where-Object { $_.Text.Length -gt $x.Text.Length -and $_.Text.Contains($x.Text) }).Count -eq 0 })
    if ($found.Count -ne 1) { return $null }
    return $found[0].Definition
}

function Get-WordPairs {
    #     漢字・カタカナの続きの 2 文字ずつと、英字の 1 語ずつ（OrderSearchDto は Order・Search・Dto）。言葉が似ているかを見る
    #     文に出てくる順に並べる（同じくらい似ている言葉があるとき、どの PC でも、先に出てくる言葉を理由に書く）
    param([string] $Text)
    $result = [ordered]@{}
    foreach ($m in [regex]::Matches((ConvertTo-Label $Text), '[\p{IsCJKUnifiedIdeographs}々]{2,}|[\p{IsKatakana}]{2,}|[A-Z]?[a-z]{2,}|[A-Z]{3,}(?![a-z])')) {
        if ($m.Value -match '^[A-Za-z]') { if ($m.Length -ge 3) { $result[$m.Value.ToUpperInvariant()] = $m.Value }; continue }
        for ($i = 0; $i -lt $m.Length - 1; $i++) { $result[$m.Value.Substring($i, 2)] = $m.Value }
    }
    return $result
}

function Get-Segment {
    #     文の中の、ID のある所のまわり（読点・改行などで区切った 1 つ分。ID は除く）。Others を渡すと、ほかの ID の所でも区切る
    param([string] $Text, $Match, $Others = @())
    $marks = [char[]]'、。,，;；/／↵'
    $from = 0
    if ($Match.Index -gt 0) { $from = $Text.LastIndexOfAny($marks, $Match.Index - 1) + 1 }
    $to = $Text.IndexOfAny($marks, $Match.Index + $Match.Length)
    if ($to -lt 0) { $to = $Text.Length }
    foreach ($o in $Others) {
        $end = $o.Index + $o.Length
        if ($end -le $Match.Index) { $from = [math]::Max($from, $end) }
        if ($o.Index -ge $Match.Index + $Match.Length) { $to = [math]::Min($to, $o.Index) }
    }
    return ($Text.Substring($from, $Match.Index - $from) + ' ' + $Text.Substring($Match.Index + $Match.Length, $to - $Match.Index - $Match.Length)).Trim()
}

function Get-Around {
    #     選ぶときに見る文（ID のある所に【 】を付け、長い文は前後だけにする）
    param([string] $Text, $Match)
    $from = [math]::Max(0, $Match.Index - 24)
    $end = $Match.Index + $Match.Length
    $to = [math]::Min($Text.Length, $end + 24)
    $s = $Text.Substring($from, $Match.Index - $from) + '【' + $Match.Value + '】' + $Text.Substring($end, $to - $end)
    if ($from -gt 0) { $s = '…' + $s }
    if ($to -lt $Text.Length) { $s += '…' }
    return $s.Replace('↵', ' ')
}

function Get-Hint {
    #     決められない所の手がかり。ID のまわりの言葉が、いちばん多く入っている内容の行。同じくらいのものがあれば $null
    param($Definitions, [string] $Segment)
    $words = Get-WordPairs $Segment
    $best = $null; $bestScore = 0; $second = 0; $word = ''
    # 理由には、ほかの行に無い言葉を書く
    $times = @{}; $order = @{}
    foreach ($k in $words.Keys) { $order[$k] = $order.Count }
    $all = @(foreach ($d in $Definitions) { $pairs = Get-WordPairs $d.Main; foreach ($p in $pairs.Keys) { $times[$p] = 1 + $times[$p] }; [pscustomobject]@{ Definition = $d; Pairs = $pairs } })
    foreach ($x in $all) {
        $d = $x.Definition
        $same = @($words.Keys | Where-Object { $x.Pairs.Contains($_) } | Sort-Object @{ e = { $times[$_] } }, @{ e = { -$words[$_].Length } }, @{ e = { $order[$_] } })
        if ($same.Count -gt $bestScore) { $second = $bestScore; $bestScore = $same.Count; $best = $d; $word = $words[$same[0]] }
        elseif ($same.Count -gt $second) { $second = $same.Count }
    }
    if (-not $best -or $bestScore -eq $second) { return $null }
    return [pscustomobject]@{ Definition = $best; Word = $word }
}

function New-StrayTarget {
    #     一覧に無い ID の手がかりを探すための、一覧の行。言葉から行を引けるようにしておく
    param($Rows)
    $list = New-Object System.Collections.Generic.List[object]
    $index = @{}; $seen = @{}
    foreach ($r in $Rows) {
        $id = $r.Id
        if ($r.NewId) { $id = $r.NewId }
        $newKey = ConvertTo-IdKey $id
        if ($seen[$newKey]) { continue }
        $seen[$newKey] = $true
        $head = $null
        $part = Split-IdNumber $r.Key
        if ($part) { $head = $part.Head }
        $t = [pscustomobject]@{ No = $list.Count; Key = $r.Key; NewKey = $newKey; Id = $id; Head = $head; Main = $r.Main; Label = $r.Label }
        $list.Add($t)
        foreach ($pair in (Get-WordPairs $r.Main).Keys) { if (-not $index.ContainsKey($pair)) { $index[$pair] = New-Object System.Collections.Generic.List[object] }; $index[$pair].Add($t) }
    }
    return [pscustomobject]@{ Items = $list.ToArray(); Index = $index }
}

function Get-SimilarTarget {
    #     文の言葉が多く入っている一覧の行（多い順）。どの文にも出てくる言葉は見ない
    param($Targets, [string] $Text, [scriptblock] $Filter)
    $words = Get-WordPairs ($Text -replace 'メッセージ|エラー|警告|表示|出力|場合|参照|画面|処理', ' ')
    $score = @{}; $word = @{}
    foreach ($pair in $words.Keys) {
        foreach ($t in $Targets.Index[$pair]) {
            $score[$t.No] = 1 + $score[$t.No]
            if (([string]$word[$t.No]).Length -lt $words[$pair].Length) { $word[$t.No] = $words[$pair] }
        }
    }
    return @($score.Keys | ForEach-Object { [pscustomobject]@{ Target = $Targets.Items[$_]; Score = $score[$_]; Word = $word[$_] } } | Where-Object { & $Filter $_.Target } | Sort-Object @{ e = { -$_.Score } }, @{ e = { $_.Target.No } })
}

function Set-StrayHint {
    #     一覧に無い ID が、一覧のどの行のことかの手がかり（新しく付ける番号も含む）。自動では選ばず、「かもしれない」とだけ伝える
    #       内容がそのまま書いてある行 → 後ろの x を除いた ID の行 → 近くの言葉が似ている行 の順に見る
    param($Stray, $Targets, [string[]] $RowTexts, $RowIds)
    $show = { param($Items) (@($Items | ForEach-Object { $_.Id }) -join '・') }
    # 同じ行に書いてある ID は、その ID のことなので、候補にしない
    $free = $Targets.Items
    if (@($RowIds.Keys | Where-Object { $_ -ne $Stray.Key }).Count -gt 0) { $free = @(foreach ($t in $Targets.Items) { if (-not $RowIds.ContainsKey($t.Key) -and -not $RowIds.ContainsKey($t.NewKey)) { $t } }) }
    $text = $Stray.Near
    if ($Stray.Alone) { $text = $Stray.Hit.Text }
    $hit = Select-Definition $Targets.Items @($text)
    $where = '文の中'
    if (-not $hit -and $RowTexts) { $hit = Select-Definition $free $RowTexts; $where = '同じ行' }
    if ($hit) { $Stray.Hint = $hit; $Stray.Candidates = @($hit); $Stray.Why = '{0}に「{1}」があるので、{2} と思われます' -f $where, (Get-ShortText $hit.Main 30), $hit.Id; return }

    $base = $Stray.Key -replace 'X+$', ''
    $bases = @()
    if ($base -ne $Stray.Key) { $bases = @($Targets.Items | Where-Object { $_.Key -eq $base }) }
    if ($bases.Count -eq 1) { $Stray.Hint = $bases[0]; $Stray.Candidates = $bases; $Stray.Why = '後ろの x を除いた {0} は、一覧にあります' -f $base; return }
    # 同じ種類の ID（番号の前が同じ。DTO-xx-xx の x は、どの番号でもよい）の行だけから
    $filter = {
        param($t)
        if (-not $t.Head -or $Stray.Key.Length -lt $t.Head.Length) { return $false }
        for ($i = 0; $i -lt $t.Head.Length; $i++) { if ($Stray.Key[$i] -cne $t.Head[$i] -and -not ($Stray.Key[$i] -ceq [char]'X' -and [char]::IsDigit($t.Head[$i]))) { return $false } }
        return $true
    }
    if ($bases.Count -gt 1) { $filter = { param($t) $t.Key -eq $base } }
    $starts = @(Select-SameStart $free @(@($text) + @($RowTexts | Where-Object { $_ })) | Where-Object { & $filter $_ })
    if ($starts.Count -ge 1 -and $starts.Count -le 3) {
        $Stray.Candidates = $starts
        if ($starts.Count -eq 1) { $Stray.Hint = $starts[0]; $Stray.Why = '名前の始めが「{0}」と同じなので、{1} かもしれません' -f (Get-ShortText $starts[0].Main 40), $starts[0].Id }
        else { $Stray.Why = '名前の始めが同じなので、{0} のどれかかもしれません。▼ から選べます' -f (& $show $starts) }
        return
    }
    $near = '近くに'
    $similar = @(Get-SimilarTarget $Targets $Stray.Near $filter)
    # 同じ行の離れた所の言葉は、一覧の全部から探すと外れやすいので、後ろの x を除いた ID の行から選ぶときだけ
    if ($similar.Count -eq 0 -and $RowTexts -and $bases.Count -gt 0) { $near = '同じ行に'; $similar = @(Get-SimilarTarget $Targets $rxShape.Replace(($RowTexts -join ' '), ' ') $filter) }
    if ($similar.Count -gt 0) {
        $top = @($similar | Where-Object { $_.Score -eq $similar[0].Score })
        if ($top.Count -eq 1) {
            $Stray.Hint = $top[0].Target
            $first = @($similar | Select-Object -First 3 | ForEach-Object { $_.Target })
            $Stray.Candidates = @($first + @($bases | Where-Object { $first -notcontains $_ }))
            $Stray.Why = '{0}「{1}」とあるので、{2} かもしれません' -f $near, $top[0].Word, $top[0].Target.Id
            return
        }
        # 同じくらい似ているものが多いときは、手がかりにならない
        if ($top.Count -le 3 -and $bases.Count -eq 0) {
            $Stray.Candidates = @($top | ForEach-Object { $_.Target })
            $Stray.Why = '{0}「{1}」とあるので、{2} のどれかかもしれません。▼ から選べます' -f $near, $top[0].Word, (& $show $Stray.Candidates)
            return
        }
    }
    if ($bases.Count -gt 1) { $Stray.Candidates = $bases; $Stray.Why = '後ろの x を除いた {0} は、一覧に {1} つあります（{2}）。▼ から選べます' -f $base, $bases.Count, (& $show $bases) }
}

function Get-ShortText {
    param([string] $Text, [int] $Length)
    $t = $Text.Replace('↵', ' ').Trim()
    if ($t.Length -le $Length) { return $t }
    return $t.Substring(0, $Length) + '…'
}

if ($PSCmdlet.ParameterSetName -eq 'Find') {
    # ---- 読むファイル（古い版・ツールの出力・書き換える前のファイルは除いて、知らせる）
    $all = @(@($Path) + @($DesignPath) | Where-Object { $_ })
    $files = Select-DesignFiles -Path $all -NoRecurse:$NoRecurse -IncludeWord -Exclude @($OutXlsx) -Extensions @('.xlsx', '.xlsm', '.xltx', '.xltm')
    Write-DesignSkipWarning $files
    $oldFormat = @{}; $unread = @{}
    foreach ($p in $all) {
        foreach ($item in @(Get-PathItem $p)) {
            $list = @($item)
            if ($item.PSIsContainer) { $list = @(Get-FolderFile $item.FullName -NoRecurse:$NoRecurse 3>$null) }
            foreach ($f in $list) {
                if ($f.Name.StartsWith('~$')) { continue }
                if (@('.xls', '.xlsb') -contains $f.Extension) { $oldFormat[$f.FullName] = $f.Name; continue }
                $kind = Get-OtherFileKind $f
                if ($kind) { $unread[$f.FullName] = @{ Kind = $kind; Name = $f.Name } }
            }
        }
    }
    Write-OldFormatNotice $oldFormat '調べていない'
    if ($unread.Count -gt 0) { Write-SkippedNotice $unread 'Excel・Word ではないため、調べていない' }

    $listSet = Get-FilePathSet $Path -NoRecurse:$NoRecurse
    $listPaths = @($files.Paths | Where-Object { $listSet.Contains($_) -and -not (Test-WordPath $_) })
    if ($listPaths.Count -eq 0) { throw 'ID の一覧に、読める Excel（.xlsx・.xlsm）がありません。' }

    # ---- 一覧の表と、ID の列
    $hits = @(& $searchScript -Pattern '\S' -Path $listPaths -Target Value 6>$null)
    foreach ($h in $hits) { if ($files.RelativeOf.ContainsKey($h.Path)) { $h.File = $files.RelativeOf[$h.Path] } }
    $books = ConvertTo-DesignBooks $hits
    $want = ''
    if ($Header) { $want = ConvertTo-HeaderText $Header }
    $tables = New-Object System.Collections.Generic.List[object]
    $unknown = New-Object System.Collections.Generic.List[object]
    foreach ($book in $books.Values) {
        foreach ($sheet in $book.Sheets.Keys) {
            # 改訂履歴に書いた ID は、一覧の行ではない
            if (-not $want -and $sheet -match '履歴|目次') { continue }
            foreach ($t in (Find-IdTables $book $sheet $want)) {
                $column = Select-IdColumn $t
                if (-not $column) { $unknown.Add($t); continue }
                $t.Main = Find-MainColumn $t.Grid $t.HeaderRow $column.Col $column.Rows
                $tables.Add([pscustomobject]@{ Table = $t; Column = $column; Rows = @(for ($i = 0; $i -lt $column.Rows.Count; $i++) { New-Definition $t $column $i }) })
            }
        }
    }
    $names = @($unknown | ForEach-Object { $_.Columns } | ForEach-Object { $_.Name } | Select-Object -Unique)
    if ($tables.Count -eq 0) {
        if ($want) { throw "見出しが「$Header」で、ID の並ぶ列が見つかりません。一覧の見出しのとおりに入れてください: $(Join-FileName @($listPaths | ForEach-Object { [System.IO.Path]::GetFileName($_) }))" }
        if ($unknown.Count -gt 0) { throw "どの列の ID を調べるか決められません（$($names -join '・')）。-Header（画面では「ID の列の見出し」）に、調べる列の見出しを入れてください。" }
        throw "ID の列が見つかりません（見出しが「〜ID」「〜番号」「〜コード」の列を探します）。-Header（画面では「ID の列の見出し」）に、ID の列の見出しを入れてください。"
    }

    # ---- 同じ見出しの表が 2 つ以上あるとき、同じ ID を同じ内容で書いた表（メッセージを使う画面の表など）は、一覧ではなく、使っている所とみなす
    $references = New-Object System.Collections.Generic.List[string]
    $main = New-Object System.Collections.Generic.List[object]
    foreach ($g in @($tables | Group-InOrder { $_.Column.Label })) {
        if (Test-SheetScope $g.Name) { foreach ($t in $g.Group) { $main.Add($t) }; continue }
        $known = @{}
        # 「メッセージID」の表なら、「メッセージ」の列のある表を先に見る
        $named = { param($t) $t.Table.Main -gt 0 -and $t.Column.Stem -and (ConvertTo-HeaderText ([string]$t.Table.Grid.Cells[$t.Table.HeaderRow][$t.Table.Main])).StartsWith($t.Column.Stem) }
        $hasNamed = $false
        foreach ($t in @($g.Group | Sort-Object @{ e = { -[int](& $named $_) } }, @{ e = { -$_.Rows.Count } })) {
            $same = @($t.Rows | Where-Object { $known.ContainsKey($_.Key) })
            $isNamed = & $named $t
            if ($isNamed) { $hasNamed = $true } elseif ($hasNamed -and $same.Count * 2 -ge $t.Rows.Count) { $references.Add(('{0} の「{1}」' -f $t.Table.File, $t.Table.Sheet)); continue }
            $equal = @($same | Where-Object { -not $_.Main -or @($known[$_.Key]) -ccontains (ConvertTo-Label $_.Main) })
            if ($same.Count -gt 0 -and $same.Count * 2 -ge $t.Rows.Count -and $equal.Count * 2 -ge $same.Count) { $references.Add(('{0} の「{1}」' -f $t.Table.File, $t.Table.Sheet)); continue }
            foreach ($r in $t.Rows) { if (-not $known.ContainsKey($r.Key)) { $known[$r.Key] = @() }; $known[$r.Key] += ConvertTo-Label $r.Main }
            $main.Add($t)
        }
    }
    $tables = @($tables | Where-Object { $main.Contains($_) })
    $rows = @($tables | ForEach-Object { $_.Rows })
    foreach ($g in @($tables | Group-InOrder { $_.Column.Name })) {
        Write-Host ('調べた ID: {0}（{1} の {2} 行）' -f $g.Name, (Join-FileName @($g.Group | ForEach-Object { '{0}「{1}」' -f $_.Table.File, $_.Table.Sheet } | Select-Object -Unique)), ($g.Group | ForEach-Object { $_.Rows.Count } | Measure-Object -Sum).Sum)
    }
    if ($references.Count -gt 0) { Write-Host ('同じ ID を同じ内容で書いた表は、ID を使っている所とみなしました: {0}' -f (Join-FileName @($references | Select-Object -Unique))) }
    if ($unknown.Count -gt 0) {
        Write-Warning ('ID の列を決められず、調べていない表が {0} 個あります: {1}。調べるときは、-Header（画面では「ID の列の見出し」）に {2} のどれかを入れてください' -f $unknown.Count, (Join-FileName @($unknown | ForEach-Object { '{0}「{1}」' -f $_.File, $_.Sheet })), ($names -join '・'))
    }
    $other = @($tables | ForEach-Object { $_.Column.Other })
    if ($other.Count -gt 0) { Write-Warning ('ID の列にある、ID ではない文字は調べていません（{0} か所）: {1}' -f $other.Count, (Join-FileName $other)) }

    # ---- 重複（同じ見出しの列の中で、同じ ID の行が 2 つ以上）
    #     画面ごとに付ける ID（項目ID など）は、同じシートの中だけで見る。1 つの ID を続きの行に分けて書いたもの（コード定義など。内容の列は同じで、
    #     ほかの列が違う）は、重複とみなさない
    $groups = @($rows | Group-InOrder { $_.Header + '|' + $_.Key + '|' + $_.Scope } | Where-Object {
            $parts = 1
            for ($i = 1; $i -lt $_.Count; $i++) {
                $a = $_.Group[$i - 1]; $b = $_.Group[$i]
                if ($a.Path -ne $b.Path -or $a.Sheet -ne $b.Sheet -or $b.Row -ne $a.Row + 1 -or -not $b.Main -or $a.Main -cne $b.Main -or $a.Rest -ceq $b.Rest) { $parts++ }
            }
            $parts -gt 1
        })
    $scoped = @($tables | ForEach-Object { $_.Column.Name } | Where-Object { Test-SheetScope $_ } | Select-Object -Unique)
    if ($scoped.Count -gt 0) { Write-Host ('{0} は、画面（シート）ごとに重複を調べました。ほかの画面の同じ ID は、重複とみなしません' -f ($scoped -join '・')) }
    # 一覧に無い ID を調べる列。重複が無ければ、画面ごとに付ける ID を除く全部の列（番号の無い ID と、数だけの ID は、形で見分けられない）
    $headers = @($groups | Select-Object -First 1 | ForEach-Object { $_.Group[0].Header })
    if ($groups.Count -eq 0) { $headers = @($rows | Where-Object { -not $_.Scope } | ForEach-Object { $_.Header } | Select-Object -Unique) }
    # いくつもの種類の ID を一度に振り直すと、選ぶ量が多く、間違えやすい
    $kinds = @($groups | Group-InOrder { $_.Group[0].Header })
    if ($kinds.Count -gt 1) { throw ('重複のある ID の列がいくつもあります（{0}）。-Header（画面では「ID の列の見出し」）に、振り直す列の見出しを 1 つ入れてください。' -f (@($kinds | ForEach-Object { '{0}: {1} 種類' -f $_.Name, $_.Count }) -join '、')) }
    $duplicates = @($groups | ForEach-Object { $_.Group })
    $isDuplicate = @{}
    foreach ($d in $duplicates) { $isDuplicate[$d.Place] = $true }
    $known = @{}
    foreach ($r in $rows) { $known[$r.Key] = $true }
    # 画面ごとに付ける ID の番号は、その画面で使っているものの次から付ける（ほかの画面の番号は、同じでもよい）
    $isScoped = $duplicates.Count -gt 0 -and [bool]$duplicates[0].Scope
    if ($isScoped) {
        $scopes = @{}
        foreach ($d in $duplicates) { $scopes[$d.Scope] = $true }
        $rows = @($rows | Where-Object { $scopes.ContainsKey($_.Scope) })
    }
    # 1 つの ID を何行にも分けて書く表（コード定義など）は、重複ではない
    $next = @(foreach ($g in $groups) { for ($i = 1; $i -lt $g.Count; $i++) { $a = $g.Group[$i - 1]; $b = $g.Group[$i]; if ($a.Path -eq $b.Path -and $a.Sheet -eq $b.Sheet -and $b.Row -eq $a.Row + 1) { $b } } })
    if ($next.Count -ge 3 -and $next.Count -eq $duplicates.Count - $groups.Count) { Write-Warning '重複した ID が、どれも続きの行に並んでいます。1 つの ID を何行にも分けて書く表なら、重複ではないので、振り直さないでください' }

    # ---- 設計書の中の ID（使っている所と、もう使っている番号）
    $keys = @{}
    foreach ($g in $groups) { if (-not $keys.ContainsKey($g.Group[0].Key)) { $keys[$g.Group[0].Key] = New-Object System.Collections.Generic.List[object] }; foreach ($d in $g.Group) { $keys[$g.Group[0].Key].Add($d) } }
    $used = @{}; $last = @{}
    $addUsed = {
        param([string] $Id)
        $used[(ConvertTo-IdKey $Id)] = $true
        $part = Split-IdNumber $Id
        if ($part -and $part.Width -le 15 -and [long]$part.Digits -gt [long]$last[$part.Key]) { $last[$part.Key] = [long]$part.Digits }
    }
    foreach ($r in $rows) { & $addUsed $r.Id }
    $bodies = [ordered]@{}
    $numeric = New-Object System.Collections.Generic.List[string]
    foreach ($k in @($groups | ForEach-Object { $_.Group[0] })) {
        $part = Split-IdNumber $k.Id
        if ($part -and -not ($part.Head + $part.Tail)) { if (-not $numeric.Contains($k.Id)) { $numeric.Add($k.Id) }; continue }
        $body = Get-IdBody $k.Id
        if ($part) { $body = '{0}\d{{{1}}}{2}' -f (Get-IdBody $part.Head), $part.Width, (Get-IdBody $part.Tail) }
        $bodies[(Get-IdPattern $body (Test-WholeId $k.Id))] = $true
    }
    # 一覧に無い ID を見つけるための、同じ列の ID の形。番号の代わりに x を書いたもの（E0xx）と、後ろに xx を付けたもの（E001xx）も見つける
    $shapes = [ordered]@{}
    $shapeOf = [ordered]@{}   # ID の列の見出し → 形
    foreach ($r in $rows) {
        if ($headers -notcontains $r.Header) { continue }
        $part = Split-IdNumber $r.Id
        if (-not $part -or -not ($part.Head + $part.Tail)) { continue }
        $digit = '[\dxｘ]'
        if ($part.Width -eq 1) { $digit = '\d' }
        # 番号がいくつもある ID（DTO-01-01 など）は、前の番号も x にしたもの（DTO-xx-xx）を見る
        $head = @([regex]::Matches($part.Head, '\d{2,}|\d|\D+') | ForEach-Object { if ($_.Value -match '^\d{2,}$') { '(?:{0}|[xｘ]{{{1}}})' -f (Get-IdBody $_.Value), $_.Length } else { Get-IdBody $_.Value } }) -join ''
        $shape = Get-IdPattern ('{0}{1}{{{2}}}{3}[xｘ]*' -f $head, $digit, $part.Width, (Get-IdBody $part.Tail)) (Test-WholeId $r.Id)
        $shapes[$shape] = $true
        if (-not $shapeOf.Contains($r.Header)) { $shapeOf[$r.Header] = [ordered]@{} }
        $shapeOf[$r.Header][$shape] = $true
    }
    if ($groups.Count -eq 0 -and $shapes.Count -eq 0) { Write-Host '重複した ID はありません'; return }
    $usages = New-Object System.Collections.Generic.List[object]
    $strays = New-Object System.Collections.Generic.List[object]
    $listed = @{}
    foreach ($r in $rows) { $listed[$r.Key] = $true }
    $onlyDocs = New-Object System.Collections.Generic.List[object]
    if ($bodies.Count + $shapes.Count -gt 0) {
        $body = '(?!)'
        if ($bodies.Count -gt 0) { $body = $bodies.Keys -join '|' }
        $rx = [regex]::new($body, [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant')
        # 画面ごとに付ける ID は、ほかの設計書の同じ文字が別の画面のもののことが多いので、同じファイルの中だけを探す
        $paths = $files.Paths
        if ($isScoped) {
            $paths = @($duplicates | ForEach-Object { $_.Path } | Select-Object -Unique)
            Write-Host ('{0} を使っている所は、重複のあるファイルの中だけを探しました: {1}' -f $duplicates[0].Header, (Join-FileName @($paths | ForEach-Object { $files.RelativeOf[$_] })))
        }
        $rxShape = [regex]::new((@($shapes.Keys) + @($bodies.Keys) -join '|'), $rx.Options)
        $found = @(& $searchScript -Pattern $rxShape.ToString() -Path $paths -IncludeWord 6>$null)
        $no = 0
        foreach ($h in $found) {
            $no++
            if ($files.RelativeOf.ContainsKey($h.Path)) { $h.File = $files.RelativeOf[$h.Path] }
            $text = [string]$h.Text
            $here = [ordered]@{}
            foreach ($m in $rx.Matches($text)) {
                $key = ConvertTo-IdKey $m.Value
                if ($h.Kind -eq '数式' -and -not @(Get-IdMatches $text $key $h.Kind | Where-Object { $_.Index -eq $m.Index })) { continue }
                & $addUsed $key
                if (-not $listed.ContainsKey($key)) { $listed[$key] = $true; $onlyDocs.Add([pscustomobject]@{ Id = $key; Main = '（一覧に無い）'; File = $h.File; Location = $h.Location }) }
                if ($keys.ContainsKey($key)) { $here[$key] = $true }
            }
            # 一覧に無い ID（消した ID を書いてあることの多い、改訂履歴は除く）
            $odd = [ordered]@{}
            $ids = @($rxShape.Matches($text))
            foreach ($m in $ids) {
                $key = ConvertTo-IdKey $m.Value
                if ($known.ContainsKey($key) -or $odd.Contains($key) -or $h.Sheet -match '履歴|目次') { continue }
                $odd[$key] = $m.Value
            }
            foreach ($key in $odd.Keys) {
                $all = @(Get-IdMatches $text $key $h.Kind)
                for ($i = 0; $i -lt $all.Count; $i++) {
                    $strays.Add([pscustomobject]@{ No = $no; Key = $key; Id = $odd[$key]; Hit = $h; Nth = $i + 1; Count = $all.Count; Around = (Get-Around $text $all[$i]); Near = (Get-Segment $text $all[$i] $ids); Alone = $ids.Count -eq 1; Hint = $null; Candidates = @(); Why = '' })
                }
                if ($all.Count -eq 0) { continue }
                & $addUsed $key
                if (-not $listed.ContainsKey($key)) { $listed[$key] = $true; $onlyDocs.Add([pscustomobject]@{ Id = $key; Main = '（一覧に無い）'; File = $h.File; Location = $h.Location }) }
            }
            if ($here.Count -eq 0 -or $isDuplicate[('{0}|{1}|{2}' -f $h.Path, $h.Sheet, $h.Cell)]) { continue }
            foreach ($key in $here.Keys) {
                $all = @(Get-IdMatches $text $key $h.Kind)
                for ($i = 0; $i -lt $all.Count; $i++) { $usages.Add([pscustomobject]@{ No = $no; Key = $key; Hit = $h; Nth = $i + 1; Count = $all.Count; Index = $all[$i].Index; Around = (Get-Around $text $all[$i]); Segment = (Get-Segment $text $all[$i]); Choice = $null; Hint = $null; Why = '' }) }
            }
        }
    }
    if ($numeric.Count -gt 0) { Write-Warning ('数だけの ID（{0}）は、ほかの数と見分けられないので、使っている所を探していません。使っている所は Excel や Word で直してください' -f (@($numeric | Select-Object -First 5) -join '・')) }
    $onlyList = -not $DesignPath -and -not $isScoped -and @($Path | Where-Object { Test-Path -LiteralPath $_ -PathType Container }).Count -eq 0
    if ($onlyList -and $groups.Count -gt 0) { Write-Warning '設計書を指定していないので、ID を使っている所は、一覧のファイルの中だけを探しました。設計書も直すときは、-DesignPath（画面では「この ID を使っている設計書」）に入れてください' }
    $nameHits = @($files.Files | Where-Object { $n = [System.IO.Path]::GetFileNameWithoutExtension($_.Name); $bodies.Count -gt 0 -and @($rx.Matches($n) | Where-Object { $keys.ContainsKey((ConvertTo-IdKey $_.Value)) }).Count -gt 0 } | ForEach-Object { $_.Relative })
    if ($nameHits.Count -gt 0) { Write-Warning ('ファイルの名前にも、重複した ID があります（{0} 件）: {1}。名前は変えないので、要るなら手で変えてください' -f $nameHits.Count, (Join-FileName $nameHits)) }

    # ---- 使っている所と一覧の行の、同じ行の文と、数式で表示しているセル
    $cellPaths = @(@($usages.ToArray() + $strays.ToArray() | Where-Object { -not (Test-WordPath $_.Hit.Path) } | ForEach-Object { $_.Hit.Path }) + @($duplicates | ForEach-Object { $_.Path }) | Select-Object -Unique)
    $rowTexts = @{}; $formulas = @{}
    $rowOf = { param($h) '{0}|{1}|{2}' -f $h.Path, $h.Sheet, ($h.Cell -replace '^[A-Z]+|:.*$', '') }
    $need = @{}
    foreach ($u in $usages.ToArray() + $strays.ToArray()) { if ($u.Hit.Cell) { $need[(& $rowOf $u.Hit)] = $true } }
    $cells = @()
    if ($cellPaths.Count -gt 0) { $cells = @(& $searchScript -Pattern '\S' -Path $cellPaths -Target Value, Formula 3>$null 6>$null) }
    foreach ($h in $cells) {
        if ($h.Kind -eq '数式') { $formulas[('{0}|{1}|{2}' -f $h.Path, $h.Sheet, $h.Cell)] = $true; continue }
        $k = & $rowOf $h
        if (-not $need.ContainsKey($k)) { continue }
        if (-not $rowTexts.ContainsKey($k)) { $rowTexts[$k] = New-Object System.Collections.Generic.List[string] }
        $rowTexts[$k].Add($h.Text)
    }
    # 数式の結果を表示しているセルは、元のセルを直せば変わる
    $isShown = { param($h) $h.Kind -eq '値' -and $formulas[('{0}|{1}|{2}' -f $h.Path, $h.Sheet, $h.Cell)] }
    $usages = @($usages | Where-Object { -not (& $isShown $_.Hit) })
    $strays = @($strays | Where-Object { -not (& $isShown $_.Hit) } | Sort-Object Key, No, Nth)
    if ($groups.Count -eq 0) {
        $text = '重複した ID はありません'
        if ($strays.Count -eq 0) { $text += '。一覧と同じ形の、一覧に無い ID を使っている所もありません' }
        if ($onlyList) { $text += '。設計書を指定していないので、一覧に無い ID は、一覧のファイルの中だけを探しました。設計書も調べるときは、-DesignPath（画面では「この ID を使っている設計書」）に入れてください' }
        Write-Host $text
        if ($strays.Count -eq 0) { return }
    }

    # ---- 新しい番号の案（最初の行はそのまま。2 つ目からに付ける）
    $strikes = @{}; $hidden = @{}
    foreach ($p in @($duplicates | ForEach-Object { $_.Path } | Select-Object -Unique)) { $strikes[$p] = Get-StrikeCells $p; $hidden[$p] = Get-HiddenSheets $p }
    if ($strays.Count -gt 0) { foreach ($p in @($rows | Where-Object { $headers -contains $_.Header } | ForEach-Object { $_.Path } | Select-Object -Unique)) { if (-not $strikes.ContainsKey($p)) { $strikes[$p] = Get-StrikeCells $p } } }
    $isFirst = @{}; $firstOf = @{}
    foreach ($g in $groups) { $isFirst[$g.Group[0].Place] = $true; foreach ($d in $g.Group) { $firstOf[$d.Place] = $g.Group } }
    $before = $null
    foreach ($d in $duplicates) {
        if ($strikes[$d.Path][$d.Sheet] -and $strikes[$d.Path][$d.Sheet].ContainsKey($d.Cell)) { $d.Notes += '取り消し線が付いています' }
        if ($hidden[$d.Path][$d.Sheet]) { $d.Notes += '非表示のシートです' }
        if ($formulas[$d.Place]) { $d.Notes += '数式で入れた ID なので、Excel で直してください'; continue }
        if ($isFirst[$d.Place]) { continue }
        $twin = @($firstOf[$d.Place] | Where-Object { $_.Rest -ceq $d.Rest })[0]
        if ($twin.Place -ne $d.Place) { $d.Notes += ('{0} と内容も同じです。要らなければ行を消し、別のものなら新しい ID を書いてください' -f $twin.Location); continue }
        # 前の行と 1 つの ID を分けて書いた行（内容の列が同じ）なら、同じ番号
        if ($twin.Place -eq $d.Place -and $before -and $before.NewId -and $before.Key -eq $d.Key -and $before.Path -eq $d.Path -and $before.Sheet -eq $d.Sheet -and $d.Row -eq $before.Row + 1 -and $d.Main -and $before.Main -ceq $d.Main) { $d.NewId = $before.NewId; $before = $d; continue }
        Set-NewId $d $used $last
        $before = $d
    }
    $seen = @{}
    foreach ($g in $groups) {
        foreach ($d in $g.Group) {
            $id = $d.Id
            if ($d.NewId) { $id = $d.NewId }
            $text = Get-ShortText $d.Main 60
            if (-not $text) { $text = '{0}（{1}）' -f $d.Location, $d.File }
            $label = '{0}: {1}' -f $id, $text
            if ($seen[$label]) { $label = '{0}（{1} {2}）' -f $label, $d.File, $d.Location }
            $seen[$label] = $true
            $d.Label = $label
        }
    }
    $targets = @{}   # ID の列の見出し → 手がかりに出す行
    if ($strays.Count -gt 0) {
        foreach ($r in $rows) { if (-not $isDuplicate[$r.Place]) { $r.Label = '{0}: {1}' -f $r.Id, (Get-ShortText $(if ($r.Main) { $r.Main } else { '{0}（{1}）' -f $r.Location, $r.File }) 60) } }
        foreach ($x in $headers) {
            $targets[$x] = New-StrayTarget @($rows | Where-Object { $_.Header -eq $x -and -not ($strikes[$_.Path] -and $strikes[$_.Path][$_.Sheet] -and $strikes[$_.Path][$_.Sheet].ContainsKey($_.Cell)) })
        }
        # いくつもの種類の ID を調べたときは、同じ形の ID の列の行だけを手がかりにする
        $kindOf = @{}
        foreach ($u in $strays) {
            if ($kindOf.ContainsKey($u.Key)) { continue }
            $kindOf[$u.Key] = $headers[0]
            if ($headers.Count -eq 1) { continue }
            foreach ($x in $shapeOf.Keys) { if ([regex]::IsMatch($u.Key, ($shapeOf[$x].Keys -join '|'), $rxShape.Options)) { $kindOf[$u.Key] = $x; break } }
        }
    }

    # ---- 使っている所が、どの行のことか（一覧の、重複した行に書いてあるものは、その行の内容では決めない）
    $listRow = @{}
    foreach ($d in $duplicates) { $listRow[('{0}|{1}|{2}' -f $d.Path, $d.Sheet, $d.Row)] = $true }
    $showRow = {
        #     ID だけのセルは、同じ行のほかのセルを見せる
        param($u)
        if ((ConvertTo-IdKey $u.Hit.Text) -ne $u.Key) { return }
        $u.Around = '【{0}】 同じ行: {1}' -f $u.Hit.Text.Trim(), (Get-ShortText (@($rowTexts[(& $rowOf $u.Hit)] | Where-Object { $_ -cne $u.Hit.Text }) -join ' | ') 80)
    }
    $ownRow = @{}
    foreach ($r in $rows) { $ownRow[('{0}|{1}|{2}' -f $r.Path, $r.Sheet, $r.Row)] = $true }
    foreach ($u in $strays) {
        $k = & $rowOf $u.Hit
        $around = @(); $rowIds = @{}
        if (@('値', '数式') -contains $u.Hit.Kind -and $u.Hit.Cell -and $rowTexts.ContainsKey($k)) {
            & $showRow $u
            # 一覧の行に書いてある内容は、その行の ID のこと
            if ($u.Alone -and -not $ownRow.ContainsKey($k)) {
                $around = $rowTexts[$k].ToArray()
                foreach ($t in $around) { foreach ($m in $rxShape.Matches($t)) { $rowIds[(ConvertTo-IdKey $m.Value)] = $true } }
            }
        }
        $u.Why = '書き間違いなら、黄色の欄に正しい ID を書くと直せます。登録漏れなら、一覧に行を足してください'
        Set-StrayHint $u $targets[$kindOf[$u.Key]] $around $rowIds
    }
    foreach ($u in $usages) {
        $list = $keys[$u.Key]
        # 画面ごとに付ける ID なら、ほかのファイルの行のことではない
        if ($list[0].Scope) { $list = @($list | Where-Object { $_.Path -eq $u.Hit.Path }) }
        $k = & $rowOf $u.Hit
        $inRow = @('値', '数式') -contains $u.Hit.Kind -and $u.Hit.Cell -and $rowTexts.ContainsKey($k)
        # 1 つの文に同じ ID が何回も出てくるときは、所ごとに違うことがあるので、すぐ近くの文だけで決める
        $texts = @($u.Hit.Text)
        if ($u.Count -gt 1) { $texts = @($u.Segment) }
        $u.Choice = Select-Definition $list $texts
        $where = '文の中'
        if (-not $u.Choice -and $u.Count -eq 1 -and $inRow -and -not $listRow.ContainsKey($k)) { $u.Choice = Select-Definition $list $rowTexts[$k]; $where = '同じ行' }
        if ($inRow) { & $showRow $u }
        if ($u.Choice) { $u.Why = '{0}に「{1}」がある' -f $where, (Get-ShortText $u.Choice.Main 30); continue }
        if ($u.Count -eq 1 -and $inRow -and -not $listRow.ContainsKey($k)) { $texts += $rowTexts[$k].ToArray() }
        $starts = @(Select-SameStart $list $texts)
        if ($starts.Count -eq 1) {
            $u.Hint = $starts[0]
            $u.Why = '名前の始めが「{0}」と同じなので、{1} かもしれません' -f (Get-ShortText $starts[0].Main 40), $(if ($starts[0].NewId) { $starts[0].NewId } else { $starts[0].Id })
            continue
        }
        if ($starts.Count -gt 1) { $u.Why = '名前の始めが同じ行がいくつもあるので、決められません。一覧の名前が途中で切れていないかも確かめてください'; continue }
        $hint = Get-Hint $list $u.Segment
        $near = ''
        if (-not $hint -and $u.Count -eq 1 -and $inRow -and -not $listRow.ContainsKey($k)) { $hint = Get-Hint $list $rxShape.Replace(($rowTexts[$k] -join ' '), ' '); $near = '同じ行に' }
        if ($hint) { $u.Hint = $hint.Definition; $u.Why = '{0}「{1}」とあるので、{2} かもしれません' -f $near, $hint.Word, $(if ($hint.Definition.NewId) { $hint.Definition.NewId } else { $hint.Definition.Id }) }
    }
    # 選んでほしい所のある文を上に出す（1 つの文の中の所は、続けて並べる）
    $left = @($usages | Where-Object { -not $_.Choice }).Count
    $hints = @($usages | Where-Object { $_.Hint }).Count
    $open = @{}
    foreach ($u in $usages) { if (-not $u.Choice) { $open[$u.No] = $true } }
    $usages = @($usages | Sort-Object @{ e = { -not $open.ContainsKey($_.No) } }, No, Index)

    if ($groups.Count -gt 0) {
        Write-Host ('重複した ID: {0} 種類・{1} 行（新しい番号を付ける行 {2}）' -f $groups.Count, $duplicates.Count, @($duplicates | Where-Object { $_.NewId }).Count)
        Write-Host ('使っている所: {0} か所（どの ID のことか、自動で選んだ所 {1}・選んでほしい所 {2}{3}）' -f $usages.Count, ($usages.Count - $left), $left, $(if ($hints -gt 0) { '。そのうち {0} か所には手がかりがあります' -f $hints }))
    }
    if ($strays.Count -gt 0) {
        $where = ''
        if ($OutXlsx) { $where = '。「{0}」のシート{1}に、全部の場所を出しています' -f $UseSheet, $(if ($groups.Count -gt 0) { 'の下のほう' }) }
        $guessed = @($strays | Where-Object { $_.Candidates.Count -gt 0 }).Count
        if ($guessed -gt 0) { $where += '。そのうち {0} か所には、どの ID のことかの手がかりがあります' -f $guessed }
        Write-Warning ('一覧に無い ID を使っている所があります（{0} 種類・{1} か所）: {2}。書き間違いか、一覧への登録漏れかを確かめてください{3}' -f @($strays | Group-InOrder { $_.Key }).Count, $strays.Count,
            (Join-FileName @($strays | Group-InOrder { $_.Key } | ForEach-Object { '{0}（{1} {2}）' -f $_.Group[0].Id, $_.Group[0].Hit.File, $_.Group[0].Hit.Location })), $where)
    }

    $emit = {
        param([string] $Usage, [string] $Id, [string] $NewId, [string] $Text, [string] $File, [string] $Location, [string] $Note, [string] $FullPath)
        $o = [pscustomobject]@{ Usage = $Usage; Id = $Id; NewId = $NewId; Text = $Text; File = $File; Location = $Location; Note = $Note; Path = $FullPath }
        $o.PSObject.TypeNames.Insert(0, 'DuplicateId.Item')
        $o
    }
    foreach ($d in $duplicates) { & $emit '一覧' $d.Id $d.NewId $d.Main $d.File $d.Location ($d.Notes -join '。') $d.Path }
    foreach ($u in $usages) {
        $new = ''
        if ($u.Choice) { $new = $u.Choice.Id; if ($u.Choice.NewId) { $new = $u.Choice.NewId } }
        & $emit '使っている所' $keys[$u.Key][0].Id $new $u.Around $u.Hit.File $u.Hit.Location $u.Why $u.Hit.Path
    }
    foreach ($u in $strays) { & $emit '一覧に無い ID' $u.Id '' $u.Around $u.Hit.File $u.Hit.Location $u.Why $u.Hit.Path }

    if (-not $OutXlsx) { return }
    $link = {
        param([int] $Column, [string] $File, [string] $Sheet, [string] $Cell)
        $loc = ''
        if ($Sheet -and $Cell -and -not (Test-WordPath $File)) { $loc = "'{0}'!{1}" -f $Sheet.Replace("'", "''"), $Cell }
        @{ Column = $Column; Path = $File; Location = $loc; Tooltip = 'このファイルを開く' }
    }
    $newRows = New-Object System.Collections.Generic.List[object]
    $ranges = @{}
    foreach ($key in $keys.Keys) { $ranges[$key] = $null }
    $r = 1
    foreach ($key in @($duplicates | ForEach-Object { $_.Key } | Select-Object -Unique)) {
        $from = $r + 1
        foreach ($d in $keys[$key]) {
            $r++
            $newRows.Add(@{ Values = @($d.Raw, $d.NewId, $d.Main, $d.File, $d.Location, ($d.Notes -join '。'), $d.Header, $d.Label, $d.Path); Link = (& $link 4 $d.Path $d.Sheet $d.Cell) })
        }
        $ranges[$key] = "'{0}'!`$H`${1}:`$H`${2}" -f $NewSheet, $from, $r
    }
    $useRows = New-Object System.Collections.Generic.List[object]
    foreach ($u in $usages) {
        $label = ''; $hint = ''
        if ($u.Choice) { $label = $u.Choice.Label }
        if ($u.Hint) { $hint = $u.Hint.Label }
        $useRows.Add(@{ Values = @($keys[$u.Key][0].Id, $label, $u.Around, $hint, $u.Why, $u.Hit.File, $u.Hit.Location, $u.Hit.Text, $u.Hit.Kind, $u.Hit.Name, [double]$u.No, [double]$u.Nth, $u.Hit.Path)
                Link = (& $link 6 $u.Hit.Path $u.Hit.Sheet $u.Hit.Cell); Choices = @{ 1 = $ranges[$u.Key] } })
    }
    # 一覧に無い ID は、選ぶ所の邪魔にならないように、下にまとめる
    $most = 0
    foreach ($u in $strays) {
        $hint = ''
        if ($u.Hint) { $hint = $u.Hint.Label }
        $row = @{ Values = @($u.Id, $NotListed, $u.Around, $hint, $u.Why, $u.Hit.File, $u.Hit.Location, $u.Hit.Text, $u.Hit.Kind, $u.Hit.Name, [double]$u.No, [double]$u.Nth, $u.Hit.Path); Link = (& $link 6 $u.Hit.Path $u.Hit.Sheet $u.Hit.Cell) }
        if ($u.Candidates.Count -gt 0) {
            # 候補は右端の列に書き、▼ から選べるようにする（候補に無い ID も書ける）
            $options = @(@($u.Candidates | ForEach-Object { $_.Label }) + $NotListed)
            $n = $useRows.Count + 2
            $row.Values += $options
            $row['Suggestions'] = @{ 1 = ("'{0}'!`$N`${1}:`${2}`${1}" -f $UseSheet, $n, [char]([int][char]'M' + $options.Count)) }
            $most = [math]::Max($most, $options.Count)
        }
        $useRows.Add($row)
    }
    $more = @(for ($i = 1; $i -le $most; $i++) { @{ Header = "候補 $i"; Width = 20 } })
    $usedRows = New-Object System.Collections.Generic.List[object]
    foreach ($x in @($rows + $onlyDocs.ToArray() | Sort-Object @{ e = { [regex]::Replace((ConvertTo-IdKey $_.Id), '\d+', { param($m) $m.Value.PadLeft(12, '0') }) } })) { $usedRows.Add(@{ Values = @($x.Id, $x.Main, $x.File, $x.Location) }) }
    $directory = [System.IO.Path]::GetDirectoryName($OutXlsx)
    if ($directory) { New-Item -ItemType Directory -Force -Path $directory -WhatIf:$false -Confirm:$false | Out-Null }
    try {
        $sheets = @(
            @{ Name = $NewSheet; Rows = $newRows; Columns = @(@{ Header = 'いまの ID'; Width = 14 }, @{ Header = '新しい ID（空欄なら変えない）'; Width = 18; Input = $true }, @{ Header = '内容'; Width = 45 }, @{ Header = 'ファイル'; Width = 30 },
                    @{ Header = '場所'; Width = 22 }, @{ Header = '備考'; Width = 45 }, @{ Header = 'ID の列'; Width = 14 }, @{ Header = '選ぶときの名前'; Width = 45 }, @{ Header = 'フルパス'; Width = 50 }) },
            @{ Name = $UseSheet; Rows = $useRows; Columns = @(@{ Header = 'いまの ID'; Width = 14 }, @{ Header = 'どの ID のことか（▼ から選ぶ。空欄なら変えない）'; Width = 42; Input = $true }, @{ Header = 'この ID の前後'; Width = 50 }, @{ Header = '手がかり（かもしれないもの）'; Width = 30 }, @{ Header = '理由'; Width = 34 }, @{ Header = 'ファイル'; Width = 30 },
                    @{ Header = '場所'; Width = 22 }, @{ Header = '文'; Width = 50 }, @{ Header = '種類'; Width = 10 }, @{ Header = '名前'; Width = 14 }, @{ Header = '整理番号'; Width = 9 }, @{ Header = '何番目'; Width = 8 }, @{ Header = 'フルパス'; Width = 50 }) + $more },
            @{ Name = $UsedSheet; Rows = $usedRows; Columns = @(@{ Header = 'ID'; Width = 14 }, @{ Header = '内容'; Width = 60 }, @{ Header = 'ファイル'; Width = 34 }, @{ Header = '場所'; Width = 22 }) })
        if ($groups.Count -eq 0) { $sheets = @($sheets | Where-Object { $_.Name -ne $NewSheet }) }
        Export-Workbook -FilePath $OutXlsx -Sheets $sheets
    }
    catch { throw "保存できませんでした。同名のファイルを Excel で開いていませんか: $OutXlsx（$($_.Exception.Message)）" }
    Write-Host "結果を保存しました: $OutXlsx"
    $todo = '「{0}」のシートの新しい ID を確かめて保存し' -f $NewSheet
    if ($left -gt 0) { $todo = '「{0}」のシートの空欄を ▼ から選んで保存し' -f $UseSheet }
    if ($groups.Count -eq 0) { $todo = '「{0}」のシートの黄色の欄で、直したい所だけ、▼ から選ぶか正しい ID を書いて保存し' -f $UseSheet }
    Write-Host ('次にすること: この Excel の{0}、閉じてから「選んだとおりに ID を振り直す」（PowerShell では -Plan）を実行してください' -f $todo)
    return
}

# ================================================================ 2 回目: 選んだとおりに書き換える


if (-not (Test-Path -LiteralPath $Plan -PathType Leaf)) { throw "重複した ID の一覧（-Plan）が見つかりません: $Plan" }
if ($OutXlsx -and [string]::Equals($OutXlsx, $Plan, [System.StringComparison]::OrdinalIgnoreCase)) { throw '-OutXlsx には、-Plan と違うファイルを指定してください。' }
# 開いたままだと、保存していない内容を読めない
if (-not (New-Object System.IO.FileInfo($Plan)).IsReadOnly -and (Test-FileLocked $Plan)) { throw "重複した ID の一覧を開いているようです。保存して閉じてから、もう一度実行してください: $Plan" }

$sheets = @{}   # シート → 行番号 → 列の文字 → 文字
foreach ($h in @(& $searchScript -Pattern '(?s).' -Path $Plan -Target Value 6>$null 3>$null)) {
    if ($h.Cell -notmatch '^([A-Z]+)(\d+)$') { continue }
    $c = $Matches[1]; $n = [int]$Matches[2]
    if (-not $sheets.ContainsKey($h.Sheet)) { $sheets[$h.Sheet] = New-Object 'System.Collections.Generic.SortedDictionary[int,hashtable]' }
    if (-not $sheets[$h.Sheet].ContainsKey($n)) { $sheets[$h.Sheet][$n] = @{} }
    $sheets[$h.Sheet][$n][$c] = [string]$h.Text
}
$readSheet = {
    #     シートの行を、見出し（後ろの説明を除く） → 文字 にする
    param([string] $Name, [string[]] $Headers)
    if (-not $sheets.ContainsKey($Name) -or -not $sheets[$Name].ContainsKey(1)) { throw "重複した ID の一覧ではないようです（「$Name」のシートがありません）。Update-DuplicateId.ps1 -OutXlsx（画面では「重複した ID を見つける」）で作った Excel を指定してください: $Plan" }
    $column = @{}
    foreach ($c in $sheets[$Name][1].Keys) { $column[($sheets[$Name][1][$c] -replace '（.*$', '').Trim()] = $c }
    foreach ($x in $Headers) { if (-not $column.ContainsKey($x)) { throw "「$Name」のシートに「$x」の列がありません: $Plan" } }
    foreach ($n in $sheets[$Name].Keys) {
        if ($n -eq 1) { continue }
        $o = @{ Row = $n }
        foreach ($x in $Headers) { $o[$x] = [string]$sheets[$Name][$n][$column[$x]] }
        if ($o[$Headers[0]].Trim()) { $o }
    }
}
# 重複が無く、一覧に無い ID だけを出したときは、「新しい番号」のシートが無い
$definitions = @()
if ($sheets.ContainsKey($NewSheet) -or -not $sheets.ContainsKey($UseSheet) -or -not $sheets.ContainsKey($UsedSheet)) { $definitions = @(& $readSheet $NewSheet @('いまの ID', '新しい ID', '内容', 'ファイル', '場所', '選ぶときの名前', 'フルパス')) }
$places = @()
if ($sheets.ContainsKey($UseSheet) -and $sheets[$UseSheet].Count -gt 1) { $places = @(& $readSheet $UseSheet @('いまの ID', 'どの ID のことか', '手がかり', '文', 'ファイル', '場所', '種類', '名前', '整理番号', '何番目', 'フルパス')) }
$taken = @{}; $onList = @{}
foreach ($u in @(& $readSheet $UsedSheet @('ID', '内容', 'ファイル', '場所'))) { $k = ConvertTo-IdKey $u['ID']; if ($u['内容'] -ne '（一覧に無い）') { $onList[$k] = $true }; if (-not $taken.ContainsKey($k)) { $taken[$k] = '{0} {1}' -f $u['ファイル'], $u['場所'] } }

# ---- 新しい ID を確かめる（まだ何も書き換えない）
$errors = New-Object System.Collections.Generic.List[string]
$labels = @{}   # いまの ID → 選ぶときの名前 → 行
$byLabel = @{}
$new = @{}
foreach ($d in $definitions) {
    $key = ConvertTo-IdKey $d['いまの ID']
    $id = $d['新しい ID'].Trim()
    if ((ConvertTo-IdKey $id) -eq $key) { $id = '' }
    $d['New'] = $id
    if (-not $labels.ContainsKey($key)) { $labels[$key] = @{} }
    $labels[$key][$d['選ぶときの名前'].Trim()] = $d
    $byLabel[$d['選ぶときの名前'].Trim()] = $d
    if (-not $id) { continue }
    $k = ConvertTo-IdKey $id
    if ($id -match '\s|↵') { $errors.Add(('{0} 行目: 新しい ID「{1}」に空白か改行があります' -f $d.Row, $id)) }
    elseif ($new.ContainsKey($k)) {
        # 1 つの ID を何行にも分けて書く表は、同じ内容の行に同じ ID を書ける
        if ((ConvertTo-IdKey $new[$k]['いまの ID']) -ne $key -or -not $d['内容'] -or $new[$k]['内容'] -cne $d['内容']) { $errors.Add(('{0} 行目: 新しい ID「{1}」は、{2} 行目にも書いてあります' -f $d.Row, $id, $new[$k].Row)) }
    }
    elseif ($taken.ContainsKey($k)) { $errors.Add(('{0} 行目: 新しい ID「{1}」は、もう使われています（{2}）' -f $d.Row, $id, $taken[$k])) }
    else { $new[$k] = $d }
}
if ($errors.Count -gt 0) { throw ("「{0}」のシートを直して保存してから、もう一度実行してください（まだ何も書き換えていません）。`n  {1}" -f $NewSheet, ($errors -join "`n  ")) }
foreach ($u in $places) {
    $u['Choice'] = $null
    $label = $u['どの ID のことか'].Trim()
    if (-not $label -and $UseHint) { $label = $u['手がかり'].Trim() }
    if (-not $label) { continue }
    $key = ConvertTo-IdKey $u['いまの ID']
    if (-not $labels.ContainsKey($key)) {
        # 一覧に無い ID の所。候補を選ぶか、正しい ID を書いてあれば、それに変える
        if ($label -eq $NotListed) { continue }
        $chosen = $byLabel[$label]
        if ($chosen) { $label = $chosen['New']; if (-not $label) { $label = $chosen['いまの ID'].Trim() } }
        elseif ($label -match '^(\S+): ') { $label = $Matches[1] }
        $k = ConvertTo-IdKey $label
        if ($k -eq $key) { continue }
        if ($onList.ContainsKey($k) -or $new.ContainsKey($k)) { $u['Choice'] = @{ New = $label } } else { $errors.Add(('{0} 行目: 「{1}」は、ID の一覧にありません。{2} の正しい ID を書くか、「{3}」に戻してください' -f $u.Row, $label, $u['いまの ID'], $NotListed)) }
        continue
    }
    $u['Choice'] = $labels[$key][$label]
    if (-not $u['Choice']) { $errors.Add(('{0} 行目: 「{1}」は、{2} の選ぶ名前にありません' -f $u.Row, $label, $u['いまの ID'])) }
}
if ($errors.Count -gt 0) { throw ("「{0}」のシートで、▼ から選び直して保存してから、もう一度実行してください（まだ何も書き換えていません）。`n  {1}" -f $UseSheet, ((@($errors | Select-Object -First 20)) -join "`n  ")) }
if ($new.Count -eq 0 -and @($places | Where-Object { $_['Choice'] -and $_['Choice']['New'] }).Count -eq 0) {
    if ($definitions.Count -gt 0) { throw "「$NewSheet」のシートの「新しい ID」が、どの行も空欄か、いまの ID のままです。変えたい行に新しい ID を書いて保存してください: $Plan" }
    throw "「$UseSheet」のシートの黄色の欄が、どの行も空欄か、「$NotListed」のままです。直したい所に、▼ から選ぶか正しい ID を書いて保存してください: $Plan"
}

# ---- 検索の結果の形（「置換後」に、変えた後の文を書いたもの）にして、Replace-Excel.ps1 で書き換える
$listRows = New-Object System.Collections.Generic.List[object]
foreach ($d in $definitions) { $listRows.Add(@{ Values = @($d['ファイル'], $d['場所'], '値', $d['いまの ID'], $d['New'], '', $d['フルパス']) }) }
$undecided = New-Object System.Collections.Generic.List[string]
foreach ($g in @($places | Sort-Object { [int]$_['整理番号'] } | Group-InOrder { $_['整理番号'] })) {
    $first = $g.Group[0]
    $text = $first['文']
    # 1 つの文に ID がいくつもあり、選んでいないものが残っていれば、その文は変えない（一部だけ変えると、選び足して実行したときに、元の文と合わなくなる）
    $open = @($g.Group | Where-Object { -not $_['Choice'] -and $labels.ContainsKey((ConvertTo-IdKey $_['いまの ID'])) -and @($labels[(ConvertTo-IdKey $_['いまの ID'])].Values | Where-Object { $_['New'] }).Count -gt 0 })
    foreach ($u in $open) { $undecided.Add(('{0} {1}「{2}」' -f $u['ファイル'], $u['場所'], $u['いまの ID'])) }
    $changes = @(foreach ($u in $g.Group) {
            if ($open.Count -gt 0 -or -not $u['Choice'] -or -not $u['Choice']['New']) { continue }
            $m = @(Get-IdMatches $first['文'] (ConvertTo-IdKey $u['いまの ID']) $first['種類'])[[int]$u['何番目'] - 1]
            if ($m) { [pscustomobject]@{ Index = $m.Index; Length = $m.Length; New = $u['Choice']['New'] } }
        })
    foreach ($x in @($changes | Sort-Object Index -Descending)) { $text = $text.Remove($x.Index, $x.Length).Insert($x.Index, $x.New) }
    $written = ''
    if ($text -cne $first['文']) { $written = $text }
    $listRows.Add(@{ Values = @($first['ファイル'], $first['場所'], $first['種類'], $first['文'], $written, $first['名前'], $first['フルパス']) })
}
$hinted = @($places | Where-Object { -not $_['Choice'] -and $_['手がかり'].Trim() -and $labels.ContainsKey((ConvertTo-IdKey $_['いまの ID'])) }).Count
$guessed = @($places | Where-Object { -not $_['Choice'] -and $_['手がかり'].Trim() -and -not $labels.ContainsKey((ConvertTo-IdKey $_['いまの ID'])) }).Count
if ($guessed -gt 0) { Write-Host ('一覧に無い ID のうち {0} か所には、手がかりがあります。いまの ID のままにするので、合っているものは ▼ から選んでください' -f $guessed) }
if ($hinted -gt 0 -and -not $UseHint) { Write-Host ('選んでいない所のうち {0} か所には、手がかりがあります。手がかりのとおりでよければ、-UseHint（画面では「空欄の所は、手がかりのとおりにする」）を付けてください' -f $hinted) }
if ($undecided.Count -gt 0) { Write-Warning ('どの ID のことか選んでいない所があります（{0} か所）。いまの ID のままにします: {1}。直すときは、一覧で選んで保存し、もう一度実行してください（済んだ所は、そのままです）' -f $undecided.Count, (Join-FileName @($undecided | Select-Object -Unique))) }
foreach ($key in $labels.Keys) {
    $same = @($labels[$key].Values | Where-Object { -not $_['New'] })
    if ($same.Count -gt 1) { Write-Warning ('{0} は、新しい ID を書いていない行が {1} つあるので、重複したままになります: {2}' -f $same[0]['いまの ID'], $same.Count, (Join-FileName @($same | ForEach-Object { $_['場所'] }))) }
}

$temp = Join-Path ([System.IO.Path]::GetTempPath()) ('重複した ID_{0}.xlsx' -f [guid]::NewGuid().ToString('N'))
try {
    Export-Workbook -FilePath $temp -Sheets @(@{ Name = '検索結果'; Rows = $listRows; Columns = @(@('ファイル', '場所', '種類', '内容', '置換後', '名前', 'フルパス') | ForEach-Object { @{ Header = $_; Width = 20 } }) })
    $replaceArgs = @{ SearchResult = $temp; WhatIf = [bool]$WhatIfPreference; Force = [bool]$Force }
    if ($BackupDir) { $replaceArgs['BackupDir'] = $BackupDir }
    if ($OutXlsx) { $replaceArgs['OutXlsx'] = $OutXlsx }
    $results = New-Object System.Collections.Generic.List[object]
    & (Join-Path $PSScriptRoot 'Replace-Excel.ps1') @replaceArgs 3>&1 6>&1 | ForEach-Object {
        # 知らせの文は、検索の結果ではなく、重複した ID の一覧の話として読めるように直す
        if ($_ -is [System.Management.Automation.WarningRecord]) {
            $text = [regex]::Replace($_.Message, '(?<=: |、)\d+ 行目 ', '')
            Write-Warning ($text -replace '検索した後に', '重複を見つけた後に' -replace 'もう一度検索してください', 'Excel や Word で直してください')
        }
        elseif ($_ -is [System.Management.Automation.InformationRecord]) {
            $m = $_.MessageData
            if ([string]$m -like '検索の結果: *') { return }
            # 画面から実行したときは、色が無い（$null）。Linux では -1 のことがある
            $color = @{}
            if ($m -is [System.Management.Automation.HostInformationMessage] -and $null -ne $m.ForegroundColor -and [int]$m.ForegroundColor -ge 0) { $color['ForegroundColor'] = $m.ForegroundColor }
            Write-Host ([regex]::Replace([string]$m, '(?<=: |、)\d+ 行目 ', '')) @color
        }
        else { $results.Add($_); $_ }
    }
}
finally { if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force -WhatIf:$false -Confirm:$false } }

$isList = @{}
foreach ($d in $definitions) { $isList[('{0}|{1}' -f $d['フルパス'], $d['場所'])] = $true }
$done = @($results | Where-Object { @('置換', '置換予定') -contains $_.Result -and $_.Kind -ne 'リンク' -and $_.Kind -ne 'プロパティ' })
if ($done.Count -gt 0) {
    $inList = @($done | Where-Object { $isList[('{0}|{1}' -f $_.Path, $_.Location)] }).Count
    $verb = '振り直しました'
    if ($done[0].Result -eq '置換予定') { $verb = '振り直す予定です（まだ書き換えていません）' }
    if ($definitions.Count -eq 0) { $verb = $verb.Replace('振り直', '直') }
    Write-Host ('ID を{0}: {1}使っている所 {2} か所' -f $verb, $(if ($definitions.Count -gt 0) { '一覧 {0} 行・' -f $inList }), ($done.Count - $inList))
}

# .SYNOPSIS
#     重複した ID を見つけて新しい番号を付け、その ID を使っている設計書も一緒に書き換えます（Excel 不要）。
#
# .DESCRIPTION
#     2 回に分けて実行します。
#
#       1 回目（-Path）: ID の一覧（メッセージ一覧・画面一覧など）から重複を見つけ、新しい番号の案と、その ID を使っている所を Excel に書き出します。
#                       ファイルは変えません。
#       2 回目（-Plan）: その Excel で確かめて選んだとおりに、ID の一覧と、使っている所を書き換えます。
#
#     最初に出てくる行の ID は変えず、2 つ目からの行に、使っていない番号（いちばん大きい番号の次）を付けます。
#     使っている所が、重複したどの行のことかは、同じ行や文に、その行の内容（メッセージの文など）が書いてあれば自動で選びます。
#     無ければ空欄にするので、Excel の ▼ から選んでください。近くの言葉から見当の付く所は、「手がかり」の列に出します。
#
#     一覧に無い ID（番号の代わりに x を書いた E0xx など）を使っている所も、どの ID のことかの手がかりと一緒に出します。重複が無いときも調べます。
#
#     項目ID・イベントID など、画面ごとに付ける ID は、画面（シート）ごとに重複を調べます。
#
# .PARAMETER Path
#     ID の一覧のファイル（複数可・ワイルドカード可・フォルダ可）。見出しが「〜ID」「〜番号」「〜コード」の列を調べます。
#
# .PARAMETER DesignPath
#     その ID を使っている設計書のファイルやフォルダ（複数可）。Excel と Word を探します。省略すると、-Path のファイルの中だけを探します。
#
# .PARAMETER Header
#     調べる ID の列の見出し（「メッセージID」など）。省略すると自動で探します。ID の列がいくつもあって決められないときに指定します。
#
# .PARAMETER NoRecurse
#     サブフォルダを探しません。
#
# .PARAMETER Plan
#     1 回目に -OutXlsx で作った Excel。「どの ID のことか」を選んで、保存して閉じてから指定します。
#
# .PARAMETER UseHint
#     「どの ID のことか」が空欄の所は、「手がかり」の列のとおりに選んだことにします。先に「手がかり」の列を確かめてください。
#
# .PARAMETER BackupDir
#     書き換える前のファイルを残すフォルダ。Restore-ExcelBackup.ps1 で元に戻せます。
#
# .PARAMETER Force
#     確認せずに書き換えます。
#
# .PARAMETER OutXlsx
#     結果を保存する Excel（.xlsx）。1 回目は、2 回目に使う一覧です。2 回目は、書き換えた箇所の一覧です。
#
# .EXAMPLE
#     .\Update-DuplicateId.ps1 D:\設計書\メッセージ一覧.xlsx D:\設計書 -OutXlsx D:\重複ID.xlsx
#     メッセージ一覧から重複した ID を見つけ、D:\設計書 の中で使っている所と一緒に、D:\重複ID.xlsx に書き出します。
#
# .EXAMPLE
#     .\Update-DuplicateId.ps1 -Plan D:\重複ID.xlsx -WhatIf
#     書き換えずに、どこがどう変わるかを確かめます。
#
# .EXAMPLE
#     .\Update-DuplicateId.ps1 -Plan D:\重複ID.xlsx -UseHint -BackupDir D:\振り直す前
#     選んだとおり（空欄の所は手がかりのとおり）に書き換え、書き換える前のファイルを D:\振り直す前 に残します。
#
# .OUTPUTS
#     1 回目は、重複した行と使っている所ごとに 1 件（Usage・Id・NewId・Text・File・Location・Note・Path）。2 回目は、書き換えた箇所ごとに 1 件（Replace-Excel.ps1 と同じ）
#
# .NOTES
#     要件: PowerShell 5.1 以降。同じフォルダに ExcelTools.psm1・Search-Excel.ps1・Replace-Excel.ps1 が必要です。
