[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string[]] $Old,

    [Parameter(Mandatory = $true)]
    [string[]] $New,

    [Parameter(Mandatory = $true)]
    [string[]] $DesignPath,

    [string[]] $TestPath,

    [string] $Headers,

    [switch] $NoRecurse,

    [switch] $NoExcel,

    [string] $OutXlsx
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
$searchScript = Join-Path $PSScriptRoot 'Search-Excel.ps1'

if (-not $Headers) { $Headers = Join-Path $PSScriptRoot 'test-quality/見出し.csv' }
foreach ($name in @('Headers', 'OutXlsx')) {
    $v = Get-Variable -Name $name -ValueOnly
    if ($v) { Set-Variable -Name $name -Value $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($v) }
}
if ($OutXlsx -and [System.IO.Path]::GetExtension($OutXlsx) -ne '.xlsx') { throw "-OutXlsx の拡張子は .xlsx にしてください: $OutXlsx" }

Update-TypeData -TypeName 'RequirementImpact.Item' -DefaultDisplayPropertySet Kind, Priority, RequirementId, File, Location, Reason -Force -WhatIf:$false

$nfkc = [System.Text.NormalizationForm]::FormKC
# 要件の中身ではない列（行の番号・日付・担当など）。変わっていても、要件の変更とはみなさない
$ignoredLabels = '^(No\.?|#|項番|番号|通番|行番号|更新日|最終更新日|更新者|改訂日|改訂者|変更日|変更者|登録日|登録者|作成日|作成者|起票日|起票者|承認日|承認者|確認日|確認者|担当|担当者|版|版数)$'
# 状態の列などがこの値の要件は、一覧に行が残っていても、無くなった要件とみなす
$droppedValue = '^(削除|削除済み?|廃止|取消|取り消し|取下げ|取り下げ|欠番|対象外|見送り)$'
# 設計書の 1 件を表す ID の見出し。要件と同じ行にこの ID があれば、その ID の設計書も見直す
$identityLabels = @('画面ID', '帳票ID', 'バッチID', 'ジョブID', 'IFID', 'IF-ID', 'インターフェースID', 'インタフェースID', 'プログラムID', 'テーブルID', '機能ID')
# 要件 × 画面などの表（マトリクス）で、当てはまることを表す印
$markValue = '^[○◯〇●◎✓✔レ]$'
$idValue = '^[A-Za-z][A-Za-z0-9_\-]*$'

function ConvertTo-Key {
    param([string] $Text)
    return (ConvertTo-Label $Text).ToUpperInvariant()
}

function New-IdRegex {
    #     ID のどれか。ほかの英数字に続くもの（SCR0011 の中の SCR001）には当てない。長い ID を先に探す（REQ-001-2 を REQ-001 とみなさない）
    param([string[]] $Ids)
    $sorted = @($Ids | Sort-Object @{ e = { $_.Length }; Descending = $true }, @{ e = { $_ } } | ForEach-Object { [regex]::Escape($_) })
    return New-Object System.Text.RegularExpressions.Regex(('(?<![A-Za-z0-9])(?:{0})(?![A-Za-z0-9])' -f ($sorted -join '|')), 'IgnoreCase, CultureInvariant')
}

function Format-Shown {
    param([string] $Text, [int] $Max = 40)
    $t = ($Text -replace '\s+', ' ').Trim()
    if ($t.Length -gt $Max) { $t = $t.Substring(0, $Max) + '…' }
    return $t
}

function Test-IdValue {
    #     SCR001・T_ORDER のような ID か（見出しの右の「ID」「CSV」などの言葉は ID ではない。数字も _ も無い名前は、USERS のようなテーブル ID だけ）
    param([string] $Text, [string] $Label)
    $t = $Text.Normalize($nfkc).Trim()
    return $t -match $idValue -and ($t -match '\d|_' -or ($Label -eq 'テーブルID' -and $t.Length -ge 4))
}

# ---------------------------------------------------------------- 要件一覧の旧版と新版


function Read-Requirements {
    #     要件一覧（Excel・CSV のファイルかフォルダ）を読む。1 つの要件を何行かに分けて書いた一覧も読めるよう、縦に結合した ID は各行の値として読む
    param([string[]] $Paths, [string] $What)
    $inputs = Get-InputFiles $Paths $What -NoRecurse:$NoRecurse
    $books = $null
    if ($inputs.Excel.Count -gt 0) {
        $searchArgs = @{ Pattern = '\S'; Path = $inputs.Excel.ToArray(); Target = 'Value'; FillMerged = $true }
        if ($NoRecurse) { $searchArgs['NoRecurse'] = $true }
        if ($NoExcel) { $searchArgs['NoExcel'] = $true }
        $books = ConvertTo-DesignBooks @(& $searchScript @searchArgs 6>$null)
    }
    $list = Read-RequirementList $books @($inputs.Csv | ForEach-Object { $_.FullName })
    if ($list.Count -eq 0) { throw ("{0}から要件を読めませんでした。「要件ID」「要件名」の見出しがあり、ID が REQ-001 のように英字を含む表のある Excel か CSV を指定してください: {1}" -f $What, ($Paths -join '、')) }
    return $list
}

function Test-Dropped {
    #     状態の列などで、無くなったことにしている要件か
    param($Requirement)
    if (-not $Requirement) { return $false }
    return @($Requirement.Values.Keys | Where-Object { $_ -ne $Requirement.NameLabel -and (ConvertTo-Label $Requirement.Values[$_]) -match $droppedValue }).Count -gt 0
}

Write-Host '要件一覧の旧版と新版を比べています…'
$oldList = Read-Requirements $Old '旧版の要件一覧'
$newList = Read-Requirements $New '新版の要件一覧'

# 片方の版にしか無い見出しは、比べられないので知らせる（要件ごとに「変わった」とは数えない）
$labelsOf = { param($List) @($List.Values | ForEach-Object { $r = $_; $r.Values.Keys | Where-Object { $_ -ne $r.NameLabel } } | Select-Object -Unique | Where-Object { $_ -notmatch $ignoredLabels }) }
$oldLabels = & $labelsOf $oldList
$newLabels = & $labelsOf $newList
$oneSide = @(@($oldLabels | Where-Object { $newLabels -notcontains $_ } | ForEach-Object { "$_（旧版だけ）" }) + @($newLabels | Where-Object { $oldLabels -notcontains $_ } | ForEach-Object { "$_（新版だけ）" }))
if ($oneSide.Count -gt 0) { Write-Warning ('片方の版にしか値の無い列は、比べていません: {0}' -f ($oneSide -join '・')) }
$commonLabels = @($newLabels | Where-Object { $oldLabels -contains $_ })

$changes = [ordered]@{}   # 要件 ID のキー → 変更
foreach ($k in @(@($newList.Keys) + @($oldList.Keys | Where-Object { -not $newList.Contains($_) }))) {
    $o = $oldList[$k]; $n = $newList[$k]
    $hadIt = $o -and -not (Test-Dropped $o)
    $hasIt = $n -and -not (Test-Dropped $n)
    if (-not $hadIt -and -not $hasIt) { continue }
    $items = New-Object System.Collections.Generic.List[object]
    if ($hadIt -and $hasIt) {
        if ((ConvertTo-Label $o.Name) -ne (ConvertTo-Label $n.Name)) { $items.Add([pscustomobject]@{ Label = $n.NameLabel; Old = $o.Name; New = $n.Name }) }
        foreach ($l in $commonLabels) {
            if ($l -eq $n.NameLabel -or $l -eq $o.NameLabel -or (ConvertTo-Label $o.Values[$l]) -eq (ConvertTo-Label $n.Values[$l])) { continue }
            $items.Add([pscustomobject]@{ Label = $l; Old = [string]$o.Values[$l]; New = [string]$n.Values[$l] })
        }
        if ($items.Count -eq 0) { continue }
        $change = '変更'
    }
    elseif ($hasIt) { $change = '追加' }
    else { $change = '削除' }
    $r = $(if ($n) { $n } else { $o })
    $changes[$k] = [pscustomobject]@{
        Key = $k; Change = $change; Id = $r.Id; Name = $r.Name; Place = $r.Place; Items = $items; Notes = New-Object System.Collections.Generic.List[string]
        Places = [ordered]@{}       # 設計書のパス → この要件 ID を書いた場所
        Linked = [ordered]@{}       # つながる ID のキー → @{ Id; Label; Via = つながりを見つけた場所 }
        LinkedBooks = [ordered]@{}  # 設計書のパス → @{ File; Path; Sheet; Cell; Reasons }
        Tests = 0
    }
}
# 名前が同じ要件が、削除と追加の両方にあるときは、ID を付け替えただけのことがある
foreach ($d in @($changes.Values | Where-Object { $_.Change -eq '削除' -and $_.Name })) {
    foreach ($a in @($changes.Values | Where-Object { $_.Change -eq '追加' -and (ConvertTo-Label $_.Name) -eq (ConvertTo-Label $d.Name) })) {
        $d.Notes.Add("名前が同じ $($a.Id) が追加されています（ID を付け替えただけかもしれません）")
        $a.Notes.Add("名前が同じ $($d.Id) が削除されています（ID を付け替えただけかもしれません）")
    }
}

# 設計書・テストに書いた要件 ID を探すときは、変わっていない要件の ID も使う（REQ-001-2 を REQ-001 とみなさず、「REQ-001〜REQ-005」の間の ID が分かるように）
$allIds = [ordered]@{}
foreach ($list in @($oldList, $newList)) { foreach ($k in $list.Keys) { if (-not $allIds.Contains($k)) { $allIds[$k] = $list[$k].Id.Normalize($nfkc).Trim() } } }
$requirementRx = New-IdRegex @($allIds.Values)
$rangeParts = @{}   # キー → @{ Prefix; Number }（数字で終わる ID）
foreach ($k in $allIds.Keys) { $m = [regex]::Match($k, '^(.*?)(\d+)$'); if ($m.Success) { $rangeParts[$k] = [pscustomobject]@{ Prefix = $m.Groups[1].Value; Number = [decimal]$m.Groups[2].Value } } }

function Get-ChangedKeys {
    #     文字の中の、変わった要件 ID のキー（「REQ-001〜REQ-005」なら、間の要件 ID も）
    param([string] $Text)
    $keys = New-Object System.Collections.Generic.List[string]
    $t = $Text.Normalize($nfkc)
    $found = $requirementRx.Matches($t)
    for ($i = 0; $i -lt $found.Count; $i++) {
        $k = ConvertTo-Key $found[$i].Value
        if (-not $keys.Contains($k)) { $keys.Add($k) }
        if ($i -eq 0) { continue }
        $from = $rangeParts[(ConvertTo-Key $found[$i - 1].Value)]; $to = $rangeParts[$k]
        $end = $found[$i - 1].Index + $found[$i - 1].Length
        if (-not $from -or -not $to -or $from.Prefix -ne $to.Prefix -or $t.Substring($end, $found[$i].Index - $end) -notmatch '^\s*(~|〜|から)\s*$') { continue }
        foreach ($other in $rangeParts.Keys) { if ($rangeParts[$other].Prefix -eq $to.Prefix -and $rangeParts[$other].Number -gt $from.Number -and $rangeParts[$other].Number -lt $to.Number -and -not $keys.Contains($other)) { $keys.Add($other) } }
    }
    return , @($keys | Where-Object { $changes.Contains($_) })
}

# ---------------------------------------------------------------- テスト仕様書


$requirementFiles = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($r in @(@($oldList.Values) + @($newList.Values))) { [void]$requirementFiles.Add($r.Place.Path) }
$readLog = New-Object System.Collections.Generic.List[object]
$cases = @()
if ($TestPath -and $changes.Count -gt 0) {
    Write-Host 'テスト仕様書を読んでいます…'
    $fields = @('機能', 'テストID', 'テスト内容', '期待結果', '手順', '前提条件', '入力値', '区分', '結果', 'バグ番号', '予定日', '実施日', '工程')
    $candidates = Read-HeaderCandidates $Headers $fields
    $records = Read-HeaderRecords -Inputs (Get-InputFiles $TestPath 'テスト仕様書' -NoRecurse:$NoRecurse) -Candidates $candidates -Fields $fields `
        -Need @(@('期待結果', 'テスト内容'), @('テストID', '手順', '結果')) -Key @('テストID', '期待結果', 'テスト内容', '手順') -What 'テスト仕様書' `
        -Skip $requirementFiles -Exclude $OutXlsx -NoRecurse:$NoRecurse -NoExcel:$NoExcel -ReadLog $readLog
    $cases = @(Remove-EvidenceCases (ConvertTo-TestCases $records) $readLog | ForEach-Object { $_ } | Where-Object { $_.Kind -ne '対象外' })
    if ($cases.Count -eq 0) { Write-Warning 'テストケースが見つかりません（期待結果か確認内容と、テストID・手順・結果のどれかの見出しがある表を探します）' }
}

# ---------------------------------------------------------------- 設計書


$designBooks = [ordered]@{}
$looseHits = @()
$designCount = 0
if ($changes.Count -gt 0) {
    Write-Host '設計書を読んでいます…'
    $exclude = New-Object System.Collections.Generic.List[string]
    foreach ($p in $requirementFiles) { $exclude.Add($p) }
    foreach ($p in @($cases | ForEach-Object { $_.Place.Path } | Select-Object -Unique)) { $exclude.Add($p) }   # 設計書と同じフォルダにあるテスト仕様書
    if ($OutXlsx) { $exclude.Add($OutXlsx) }
    $files = Select-DesignFiles -Path $DesignPath -NoRecurse:$NoRecurse -Exclude $exclude -IncludeWord
    $designCount = $files.Files.Count
    $hits = @()
    if ($files.Paths.Count -gt 0) {
        $searchArgs = @{ Pattern = '\S'; Path = @($files.Paths | ForEach-Object { [System.Management.Automation.WildcardPattern]::Escape($_) }); Target = @('Value', 'Comment', 'Shape', 'HeaderFooter', 'SheetName'); FillMerged = $true; IncludeWord = $true }
        if ($NoExcel) { $searchArgs['NoExcel'] = $true }
        $hits = @(& $searchScript @searchArgs 6>$null)
    }
    $hits = Select-DesignHits $hits $files
    if ($hits.Count -eq 0) { Write-Warning '設計書が見つかりません' }
    $designBooks = ConvertTo-DesignBooks @($hits | Where-Object { $_.Kind -eq '値' -and $_.Cell })
    # 表の行ではないところ（図形・コメント・シート名・Word の文章など）
    $looseHits = @($hits | Where-Object { $_.Kind -ne '値' -or -not $_.Cell })
}

# 設計書が表している ID（画面設計書の「画面ID」の右の SCR001 など）→ その設計書。1 シート 1 件の設計書（テーブル定義書など）は、シートごとの ID
$identities = [ordered]@{}   # ID のキー → @{ Id; Label; Places = @{ Path; File; Sheet; Cell } の一覧 }
$sheetIdentity = @{}         # パス|シート → ID のキーの一覧
$identityKeys = @($identityLabels | ForEach-Object { ConvertTo-Label $_ })
foreach ($book in $designBooks.Values) {
    foreach ($sheetName in $book.Sheets.Keys) {
        $own = New-Object System.Collections.Generic.List[string]
        foreach ($label in $identityKeys) {
            $c = Find-LabelCell $book.Sheets[$sheetName] $label
            if (-not $c -or -not (Test-IdValue $c.Value $label)) { continue }
            $k = ConvertTo-Key $c.Value
            if (-not $identities.Contains($k)) { $identities[$k] = [pscustomobject]@{ Id = $c.Value; Label = $label; Places = New-Object System.Collections.Generic.List[object] } }
            $identities[$k].Places.Add([pscustomobject]@{ Path = $book.Path; File = $book.File; Sheet = $sheetName; Cell = ('{0}{1}' -f (ConvertTo-ColumnName $c.Col), $c.Row) })
            $own.Add($k)
        }
        $sheetIdentity[$book.Path + '|' + $sheetName] = $own
    }
}
$identityRx = $null
if ($identities.Count -gt 0) { $identityRx = New-IdRegex @($identities.Values | ForEach-Object { $_.Id.Normalize($nfkc).Trim() }) }

function Get-OwnIds {
    #     シートが表している ID。シートに無ければ、ブックに 1 つだけの ID（表紙・イベント定義のシートなど）
    param([string] $BookPath, [string] $Sheet)
    $own = @($sheetIdentity[$BookPath + '|' + $Sheet] | Where-Object { $_ })
    if ($own.Count -gt 0) { return , $own }
    $all = @(if ($designBooks.Contains($BookPath)) { foreach ($s in $designBooks[$BookPath].Sheets.Keys) { $sheetIdentity[$BookPath + '|' + $s] } }) | Where-Object { $_ } | Select-Object -Unique
    if (@($all).Count -eq 1) { return , @($all) }
    return , @()
}

function Get-IdentityColumns {
    #     行の列 → ID の見出し（画面ID など）。その列のいちばん近い上の見出し
    param($Grid, [int] $Row)
    if (-not $Grid.PSObject.Properties['IdHeaders']) {
        # シートの ID の見出し: 列 → @{ Row; Label }（上から順）。行ごとに上へ探すと遅いので、1 回だけ集める
        $headers = @{}
        foreach ($r in $Grid.Rows) {
            foreach ($c in $Grid.Cols[$r]) {
                if ($identityKeys -notcontains $Grid.Labels[$r][$c]) { continue }
                if (-not $headers.ContainsKey($c)) { $headers[$c] = New-Object System.Collections.Generic.List[object] }
                $headers[$c].Add([pscustomobject]@{ Row = $r; Label = $Grid.Labels[$r][$c] })
            }
        }
        $Grid | Add-Member -NotePropertyName 'IdHeaders' -NotePropertyValue $headers
    }
    $map = @{}
    foreach ($c in $Grid.Cols[$Row]) {
        if (-not $Grid.IdHeaders.ContainsKey($c)) { continue }
        foreach ($h in $Grid.IdHeaders[$c]) { if ($h.Row -lt $Row) { $map[$c] = $h.Label } }
    }
    return $map
}

function Get-RowIds {
    #     行に書いてある、設計書の ID → 見出し（分からなければ空）
    param($Grid, [int] $Row)
    $ids = [ordered]@{}
    $columns = Get-IdentityColumns $Grid $Row
    foreach ($c in $Grid.Cols[$Row]) {
        $text = $Grid.Cells[$Row][$c].Normalize($nfkc)
        if ($identityRx) { foreach ($m in $identityRx.Matches($text)) { $k = ConvertTo-Key $m.Value; if (-not $ids.Contains($k)) { $ids[$k] = [pscustomobject]@{ Id = $identities[$k].Id; Label = $identities[$k].Label } } } }
        # 設計書がまだ無い ID も、ID の列なら使う（テストを選ぶため）
        if (-not $columns.ContainsKey($c)) { continue }
        foreach ($part in ($text -split '[\s,、・;/]+')) {
            if (-not (Test-IdValue $part $columns[$c])) { continue }
            $k = ConvertTo-Key $part
            if (-not $ids.Contains($k) -and -not $allIds.Contains($k)) { $ids[$k] = [pscustomobject]@{ Id = $part; Label = $columns[$c] } }
        }
    }
    return $ids
}

function Get-NearIds {
    #     要件 ID を書いたセルとつながる ID: 同じ行の ID と、マトリクスで ○ を付けた行・列の ID
    param($Grid, [int] $Row, [int] $Col)
    $ids = Get-RowIds $Grid $Row
    $merge = { param($More) foreach ($k in $More.Keys) { if (-not $ids.Contains($k)) { $ids[$k] = $More[$k] } } }
    # 要件が行、画面などが列の見出し: 行の ○ の列の、上の見出しの ID
    foreach ($c in $Grid.Cols[$Row]) {
        if ($Grid.Labels[$Row][$c] -notmatch $markValue) { continue }
        for ($i = [Array]::IndexOf($Grid.Rows, $Row) - 1; $i -ge 0; $i--) {
            $text = $Grid.Cells[$Grid.Rows[$i]][$c]
            if (-not $text -or -not (Test-IdValue $text '')) { continue }
            $k = ConvertTo-Key $text
            if (-not $allIds.Contains($k) -and -not $ids.Contains($k)) { $ids[$k] = [pscustomobject]@{ Id = $text.Trim(); Label = $(if ($identities.Contains($k)) { $identities[$k].Label } else { '' }) } }
            break
        }
    }
    # 要件が列の見出し: 下の ○ の行の ID
    for ($i = [Array]::IndexOf($Grid.Rows, $Row) + 1; $i -lt $Grid.Rows.Count; $i++) {
        $r = $Grid.Rows[$i]
        if (-not $Grid.Cells[$r].ContainsKey($Col)) { continue }
        if ($Grid.Labels[$r][$Col] -match $markValue) { & $merge (Get-RowIds $Grid $r) }
        elseif ($requirementRx.IsMatch($Grid.Cells[$r][$Col].Normalize($nfkc))) { break }   # 要件が縦に並ぶ列
    }
    return $ids
}

function Add-Direct {
    #     設計書のこの場所に、変わった要件の ID が書いてある
    param($Change, [string] $File, [string] $Path, [string] $Sheet, [string] $Cell, [string] $Location)
    if (-not $Change.Places.Contains($Path)) { $Change.Places[$Path] = New-Object System.Collections.Generic.List[object] }
    if (@($Change.Places[$Path] | Where-Object { $_.Location -eq $Location }).Count -eq 0) { $Change.Places[$Path].Add([pscustomobject]@{ File = $File; Path = $Path; Sheet = $Sheet; Cell = $Cell; Location = $Location }) }
}

function Add-Linked {
    param($Change, $Ids, [string] $Via)
    foreach ($k in $Ids.Keys) { if (-not $Change.Linked.Contains($k)) { $Change.Linked[$k] = [pscustomobject]@{ Id = $Ids[$k].Id; Label = $Ids[$k].Label; Via = $Via } } }
}

function ConvertTo-IdMap {
    param([string[]] $Keys)
    $map = [ordered]@{}
    foreach ($k in $Keys) { $map[$k] = [pscustomobject]@{ Id = $identities[$k].Id; Label = $identities[$k].Label } }
    return $map
}

foreach ($book in $designBooks.Values) {
    foreach ($sheetName in $book.Sheets.Keys) {
        $grid = $book.Sheets[$sheetName]
        foreach ($row in $grid.Rows) {
            foreach ($col in $grid.Cols[$row]) {
                if (-not $requirementRx.IsMatch($grid.Cells[$row][$col].Normalize($nfkc))) { continue }
                $keys = Get-ChangedKeys $grid.Cells[$row][$col]
                if ($keys.Count -eq 0) { continue }
                $cell = '{0}{1}' -f (ConvertTo-ColumnName $col), $row
                $near = Get-NearIds $grid $row $col
                $own = ConvertTo-IdMap (Get-OwnIds $book.Path $sheetName)
                foreach ($k in $keys) {
                    Add-Direct $changes[$k] $book.File $book.Path $sheetName $cell "$sheetName!$cell"
                    Add-Linked $changes[$k] $near ('{0} {1}!{2}' -f $book.File, $sheetName, $cell)
                    Add-Linked $changes[$k] $own ('{0} {1}!{2}' -f $book.File, $sheetName, $cell)
                }
            }
        }
    }
}
foreach ($h in $looseHits) {
    $keys = Get-ChangedKeys $h.Text
    if ($keys.Count -eq 0) { continue }
    $own = ConvertTo-IdMap (Get-OwnIds $h.Path $h.Sheet)
    # 同じ段落・表の行（Word）や図形に書いてある、設計書の ID
    if ($identityRx) { foreach ($m in $identityRx.Matches($h.Text.Normalize($nfkc))) { $i = ConvertTo-Key $m.Value; if (-not $own.Contains($i)) { $own[$i] = [pscustomobject]@{ Id = $identities[$i].Id; Label = $identities[$i].Label } } } }
    foreach ($k in $keys) {
        Add-Direct $changes[$k] $h.File $h.Path $h.Sheet $h.Cell $h.Location
        Add-Linked $changes[$k] $own ('{0} {1}' -f $h.File, $h.Location)
    }
}

# 機能 ID でつながるとき（機能一覧に要件、画面一覧に機能 ID を書いた設計書）は、その機能 ID を書いた行の ID まで、もう 1 段たどる
$functions = [ordered]@{}   # 機能 ID のキー → ID
foreach ($ch in $changes.Values) { foreach ($k in $ch.Linked.Keys) { if ($ch.Linked[$k].Label -eq '機能ID' -and -not $functions.Contains($k)) { $functions[$k] = $ch.Linked[$k].Id } } }
if ($functions.Count -gt 0) {
    $functionRx = New-IdRegex @($functions.Values | ForEach-Object { $_.Normalize($nfkc).Trim() })
    foreach ($book in $designBooks.Values) {
        foreach ($sheetName in $book.Sheets.Keys) {
            $grid = $book.Sheets[$sheetName]
            foreach ($row in $grid.Rows) {
                foreach ($col in $grid.Cols[$row]) {
                    foreach ($m in $functionRx.Matches($grid.Cells[$row][$col].Normalize($nfkc))) {
                        $f = ConvertTo-Key $m.Value
                        $near = Get-RowIds $grid $row
                        $own = ConvertTo-IdMap (Get-OwnIds $book.Path $sheetName)
                        foreach ($ch in @($changes.Values | Where-Object { $_.Linked.Contains($f) -and $_.Linked[$f].Label -eq '機能ID' })) {
                            $via = '{0} → {1} {2}!{3}{4}' -f $ch.Linked[$f].Id, $book.File, $sheetName, (ConvertTo-ColumnName $col), $row
                            Add-Linked $ch $near $via
                            Add-Linked $ch $own $via
                        }
                    }
                }
            }
        }
    }
}

# つながる ID の設計書（要件 ID を直接書いていないもの）
foreach ($ch in $changes.Values) {
    foreach ($k in $ch.Linked.Keys) {
        if (-not $identities.Contains($k)) { continue }
        foreach ($p in $identities[$k].Places) {
            if ($ch.Places.Contains($p.Path)) { continue }
            if (-not $ch.LinkedBooks.Contains($p.Path)) { $ch.LinkedBooks[$p.Path] = [pscustomobject]@{ File = $p.File; Path = $p.Path; Sheet = $p.Sheet; Cell = $p.Cell; Reasons = New-Object System.Collections.Generic.List[string] } }
            $reason = '{0} の設計書（{1} でつながる）' -f $ch.Linked[$k].Id, $ch.Linked[$k].Via
            if (-not $ch.LinkedBooks[$p.Path].Reasons.Contains($reason)) { $ch.LinkedBooks[$p.Path].Reasons.Add($reason) }
        }
    }
}

# ---------------------------------------------------------------- テストケースを選ぶ


# ケースの行と、表の上（「画面ID: SCR001」など）・表紙に書いた ID を、テスト仕様書から探す
$caseKey = { param($Path, $Sheet, $Row) '{0}|{1}|{2}' -f $Path, $Sheet, $Row }
$linkedIds = [ordered]@{}   # つながる ID のキー → ID
$changesOf = @{}            # つながる ID のキー → 要件 ID のキーの一覧
foreach ($ch in $changes.Values) {
    foreach ($k in $ch.Linked.Keys) {
        if (-not $linkedIds.Contains($k)) { $linkedIds[$k] = $ch.Linked[$k].Id.Normalize($nfkc).Trim(); $changesOf[$k] = New-Object System.Collections.Generic.List[string] }
        $changesOf[$k].Add($ch.Key)
    }
}
$linkedRx = $null
if ($linkedIds.Count -gt 0) { $linkedRx = New-IdRegex @($linkedIds.Values) }
$textsAt = @{}      # ケースの行 → その行の文字
$textsAbove = @{}   # パス|シート → 表の上の文字
$textsCover = @{}   # パス → 表紙の文字
$excelCases = @($cases | Where-Object { $_.Place.Sheet })
if ($excelCases.Count -gt 0) {
    $firstRow = @{}
    foreach ($c in $excelCases) { $k = $c.Place.Path + '|' + $c.Place.Sheet; if (-not $firstRow.ContainsKey($k) -or $c.Place.Row -lt $firstRow[$k]) { $firstRow[$k] = $c.Place.Row } }
    $searchArgs = @{ Pattern = (New-IdRegex @(@($allIds.Values) + @($linkedIds.Values))).ToString(); Path = @($excelCases | ForEach-Object { $_.Place.Path } | Select-Object -Unique | ForEach-Object { [System.Management.Automation.WildcardPattern]::Escape($_) }); Target = 'Value'; FillMerged = $true; IgnoreWidth = $true }
    if ($NoExcel) { $searchArgs['NoExcel'] = $true }
    foreach ($h in @(& $searchScript @searchArgs 6>$null)) {
        $m = [regex]::Match([string]$h.Cell, '(\d+)$')
        if (-not $m.Success) { continue }
        $sheetKey = $h.Path + '|' + $h.Sheet
        if ($firstRow.ContainsKey($sheetKey)) {
            if ([int]$m.Value -lt $firstRow[$sheetKey]) { $textsAbove[$sheetKey] = [string]$textsAbove[$sheetKey] + "`n" + $h.Text }
            else { $k = & $caseKey $h.Path $h.Sheet $m.Value; $textsAt[$k] = [string]$textsAt[$k] + "`n" + $h.Text }
        }
        elseif ($h.Sheet -match '^\s*表紙\s*$') { $textsCover[$h.Path] = [string]$textsCover[$h.Path] + "`n" + $h.Text }
    }
}
$selected = New-Object System.Collections.Generic.List[object]
foreach ($c in $cases) {
    $k = & $caseKey $c.Place.Path $c.Place.Sheet $c.Place.Row
    $sheetKey = $c.Place.Path + '|' + $c.Place.Sheet
    $own = (@($textsAt[$k], $c.Function) + @($c.Values.Values) | Where-Object { $_ }) -join "`n"
    $around = (@($textsAbove[$sheetKey], $textsCover[$c.Place.Path], $c.Place.File, $c.Place.Sheet) | Where-Object { $_ }) -join "`n"
    $reasons = [ordered]@{}   # 要件 ID のキー → @{ Priority; Text }
    foreach ($r in (Get-ChangedKeys $own)) { $reasons[$r] = [pscustomobject]@{ Priority = '高'; Text = 'ケースに要件 ID がある' } }
    foreach ($r in (Get-ChangedKeys $around)) { if (-not $reasons.Contains($r)) { $reasons[$r] = [pscustomobject]@{ Priority = '高'; Text = 'テスト仕様書の見出しに要件 ID がある' } } }
    if ($linkedRx) {
        $via = [ordered]@{}   # 要件 ID のキー → ケースに出てくる、つながる ID
        foreach ($m in $linkedRx.Matches(($own + "`n" + $around).Normalize($nfkc))) {
            foreach ($r in $changesOf[(ConvertTo-Key $m.Value)]) {
                if ($reasons.Contains($r)) { continue }
                if (-not $via.Contains($r)) { $via[$r] = New-Object System.Collections.Generic.List[string] }
                $id = $changes[$r].Linked[(ConvertTo-Key $m.Value)].Id
                if (-not $via[$r].Contains($id)) { $via[$r].Add($id) }
            }
        }
        foreach ($r in $via.Keys) { $reasons[$r] = [pscustomobject]@{ Priority = '中'; Text = '{0} のテスト' -f ($via[$r] -join '・') } }
    }
    if ($reasons.Count -eq 0) { continue }
    $ordered = @($reasons.Keys | Sort-Object @{ e = { if ($reasons[$_].Priority -eq '高') { 0 } else { 1 } } }, @{ e = { $_ } })
    foreach ($r in $ordered) { $changes[$r].Tests++ }
    $selected.Add([pscustomobject]@{ Case = $c; Keys = $ordered; Priority = $reasons[$ordered[0]].Priority; Reasons = $reasons })
}

# ---------------------------------------------------------------- 結果


$phaseOf = @{}
foreach ($ch in $changes.Values) { foreach ($p in @(@($ch.Places.Keys) + @($ch.LinkedBooks.Keys))) { if (-not $phaseOf.ContainsKey($p)) { $phaseOf[$p] = Get-DesignPhase $p @() } } }

function New-Item {
    param([hashtable] $Values)
    $o = [pscustomobject]@{
        Kind = $Values.Kind; Priority = $Values.Priority; RequirementId = $Values.RequirementId; Change = $Values.Change; File = $Values.File; Location = $Values.Location
        Reason = $Values.Reason; Function = [string]$Values.Function; Id = [string]$Values.Id; Expected = [string]$Values.Expected; Phase = [string]$Values.Phase
        Path = $Values.Path; Sheet = $Values.Sheet; Cell = $Values.Cell
    }
    $o.PSObject.TypeNames.Insert(0, 'RequirementImpact.Item')
    return $o
}

$result = New-Object System.Collections.Generic.List[object]
foreach ($ch in $changes.Values) {
    foreach ($p in $ch.Places.Keys) {
        $places = $ch.Places[$p]
        $shown = @($places | Select-Object -First 3 | ForEach-Object { $_.Location }) -join '・'
        if ($places.Count -gt 3) { $shown += ' ほか {0} か所' -f ($places.Count - 3) }
        $result.Add((New-Item @{ Kind = '設計書'; Priority = '高'; RequirementId = $ch.Id; Change = $ch.Change; File = $places[0].File; Location = $shown; Reason = '要件 ID を書いている'; Phase = $phaseOf[$p]; Path = $p; Sheet = $places[0].Sheet; Cell = $places[0].Cell }))
    }
    foreach ($p in $ch.LinkedBooks.Keys) {
        $b = $ch.LinkedBooks[$p]
        $result.Add((New-Item @{ Kind = '設計書'; Priority = '中'; RequirementId = $ch.Id; Change = $ch.Change; File = $b.File; Location = "$($b.Sheet)!$($b.Cell)"; Reason = ($b.Reasons -join ' ／ '); Phase = $phaseOf[$p]; Path = $p; Sheet = $b.Sheet; Cell = $b.Cell }))
    }
}
$rank = @{ '高' = 0; '中' = 1 }
# 基本設計書 → 詳細設計書の順に直すので、基本設計書を先に並べる
$designItems = @($result | Sort-Object @{ e = { $rank[$_.Priority] } }, @{ e = { if ($_.Phase) { 0 } else { 1 } } }, File, RequirementId)
$testItems = @($selected | Sort-Object @{ e = { $rank[$_.Priority] } }, @{ e = { $_.Case.Place.File } }, @{ e = { $_.Case.Place.Sheet } }, @{ e = { $_.Case.Place.Row } } | ForEach-Object {
        $s = $_; $p = $s.Case.Place
        $cell = $(if ($p.Sheet) { '{0}{1}' -f (ConvertTo-ColumnName $p.Column), $p.Row } else { '' })
        New-Item @{
            Kind = 'テスト'; Priority = $s.Priority; RequirementId = (@($s.Keys | ForEach-Object { $changes[$_].Id }) -join '・'); Change = (@($s.Keys | ForEach-Object { $changes[$_].Change } | Select-Object -Unique) -join '・')
            File = $p.File; Location = $(if ($p.Sheet) { "$($p.Sheet)!$cell" } else { "$($p.Row) 行目" }); Reason = (@($s.Keys | ForEach-Object { '{0}: {1}' -f $changes[$_].Id, $s.Reasons[$_].Text }) -join ' ／ ')
            Function = $s.Case.Function; Id = $s.Case.Id; Expected = ([string]$s.Case.Values['期待結果']).Trim(); Path = $p.Path; Sheet = $p.Sheet; Cell = $cell
        }
    })
$designItems
$testItems

# 見つからないものは、機械では選べない。人が確かめられるように知らせる
foreach ($ch in $changes.Values) {
    if ($ch.Places.Count -eq 0) {
        if ($ch.Change -eq '追加') { $ch.Notes.Add('設計書にまだ出てきません（これから書くものです）') }
        else { $ch.Notes.Add('設計書に要件 ID が出てきません。関係する設計書を人が確かめてください') }
    }
    elseif ($ch.Change -eq '削除') { $ch.Notes.Add('設計書に残っています。消すところを確かめてください') }
    if ($TestPath -and $ch.Tests -eq 0) { $ch.Notes.Add($(if ($ch.Change -eq '追加') { 'テストがまだありません' } else { '関係するテストが見つかりません' })) }
    $noBook = @($ch.Linked.Keys | Where-Object { -not $identities.Contains($_) -and $ch.Linked[$_].Label -ne '機能ID' } | ForEach-Object { $ch.Linked[$_].Id })
    if ($noBook.Count -gt 0) { $ch.Notes.Add(('つながる ID の設計書が見つかりません: {0}' -f ($noBook -join '・'))) }
}

if ($OutXlsx) {
    $link = { param($Column, $Path, $Sheet, $Cell) @{ Column = $Column; Path = $Path; Location = ("'{0}'!{1}" -f $Sheet.Replace("'", "''"), $(if ($Cell) { $Cell } else { 'A1' })) } }
    $isExcel = { param($Path) [System.IO.Path]::GetExtension($Path) -match '^\.xl' }
    $changeRows = New-Object System.Collections.Generic.List[object]
    foreach ($ch in $changes.Values) {
        $place = $ch.Place.File + $(if ($ch.Place.Sheet) { " $($ch.Place.Sheet)!$($ch.Place.Cell)" } else { " $($ch.Place.Row) 行目" })
        # 1 つの要件で変わった項目ごとに 1 行。追加・削除は 1 行
        $items = $ch.Items.ToArray()
        if ($items.Count -eq 0) { $items = @([pscustomobject]@{ Label = ''; Old = ''; New = '' }) }
        foreach ($i in $items) {
            $row = @{ Values = @($ch.Change, $ch.Id, $ch.Name, $i.Label, $i.Old, $i.New, [double]($ch.Places.Count + $ch.LinkedBooks.Count), [double]$ch.Tests, ($ch.Notes -join '。'), $place) }
            if (-not $TestPath) { $row.Values[7] = '' }
            if ($ch.Place.Sheet) { $row.Link = & $link 9 $ch.Place.Path $ch.Place.Sheet $ch.Place.Cell }
            $changeRows.Add($row)
        }
    }
    $designRows = New-Object System.Collections.Generic.List[object]
    foreach ($r in $designItems) {
        $row = @{ Values = @($r.Priority, $r.Phase, $r.File, $r.RequirementId, $r.Change, $r.Reason, $r.Location, '') }
        if ($r.Sheet -and (& $isExcel $r.Path)) { $row.Link = & $link 6 $r.Path $r.Sheet $r.Cell }
        $designRows.Add($row)
    }
    $testRows = New-Object System.Collections.Generic.List[object]
    foreach ($r in $testItems) {
        $row = @{ Values = @($r.Priority, $r.Function, $r.Id, $r.Expected, $r.RequirementId, $r.Change, $r.Reason, $r.File, $r.Location, '') }
        if ($r.Sheet) { $row.Link = & $link 8 $r.Path $r.Sheet $r.Cell }
        $testRows.Add($row)
    }
    $sheets = @(
        @{ Name = '要件の変更'; Columns = @(@{ Header = '変更'; Width = 6 }, @{ Header = '要件ID'; Width = 12 }, @{ Header = '要件名'; Width = 28 }, @{ Header = '変わった項目'; Width = 14 }, @{ Header = '旧'; Width = 36 }, @{ Header = '新'; Width = 36 }, @{ Header = '見直す設計書'; Width = 9 }, @{ Header = '見直すテスト'; Width = 9 }, @{ Header = '気をつけること'; Width = 50 }, @{ Header = '要件一覧の場所'; Width = 30 }); Rows = $changeRows },
        @{ Name = '見直す設計書'; Columns = @(@{ Header = '優先'; Width = 6 }, @{ Header = '工程'; Width = 10 }, @{ Header = '設計書'; Width = 40 }, @{ Header = '要件ID'; Width = 12 }, @{ Header = '要件の変更'; Width = 10 }, @{ Header = '選んだ理由'; Width = 56 }, @{ Header = '場所'; Width = 30 }, @{ Header = '確認'; Width = 8 }); Rows = $designRows }
    )
    if ($TestPath) {
        $sheets += @{ Name = '見直すテスト'; Columns = @(@{ Header = '優先'; Width = 6 }, @{ Header = '機能'; Width = 14 }, @{ Header = 'テストID'; Width = 10 }, @{ Header = '期待結果'; Width = 40 }, @{ Header = '要件ID'; Width = 14 }, @{ Header = '要件の変更'; Width = 10 }, @{ Header = '選んだ理由'; Width = 44 }, @{ Header = 'テスト仕様書'; Width = 28 }, @{ Header = '場所'; Width = 16 }, @{ Header = '確認'; Width = 8 }); Rows = $testRows }
        $sheets += New-ReadLogSheet $readLog
    }
    try { Export-Workbook -FilePath $OutXlsx -Sheets $sheets }
    catch {
        Write-Warning ("結果を保存できませんでした（同名のファイルを Excel で開いていませんか）: {0} : {1}" -f $OutXlsx, $_.Exception.Message)
        $OutXlsx = $null
    }
}

Write-Host ''
$count = { param($Name) @($changes.Values | Where-Object { $_.Change -eq $Name }).Count }
if ($changes.Count -eq 0) { Write-Host ('要件に変更はありません（旧版 {0} 件・新版 {1} 件。日付・担当などの列は比べていません）' -f $oldList.Count, $newList.Count) }
else {
    $fileCount = { param($Priority) @($designItems | Where-Object { $_.Priority -eq $Priority } | ForEach-Object { $_.Path } | Select-Object -Unique).Count }
    $high = & $fileCount '高'
    $all = @($designItems | ForEach-Object { $_.Path } | Select-Object -Unique).Count
    Write-Host ('要件の変更 {0} 件（変更 {1}・追加 {2}・削除 {3}）' -f $changes.Count, (& $count '変更'), (& $count '追加'), (& $count '削除'))
    Write-Host ('見直す設計書 {0} ファイル（高 {1}・中 {2}）/ 読んだ設計書 {3} ファイル' -f $all, $high, ($all - $high), $designCount)
    if ($TestPath) { Write-Host ('見直すテスト {0} 件（高 {1}・中 {2}）/ テストケース {3} 件' -f $testItems.Count, @($testItems | Where-Object { $_.Priority -eq '高' }).Count, @($testItems | Where-Object { $_.Priority -eq '中' }).Count, $cases.Count) }
    foreach ($ch in $changes.Values) {
        $what = @($ch.Items | ForEach-Object { '{0}「{1}」→「{2}」' -f $_.Label, (Format-Shown $_.Old), (Format-Shown $_.New) }) -join '、'
        $line = '  [{0}] {1} {2}' -f $ch.Change, $ch.Id, (Format-Shown $ch.Name)
        if ($what) { $line += ": $what" }
        if ($ch.Notes.Count -gt 0) { $line += '（' + ($ch.Notes -join '。') + '）' }
        Write-Host $line
    }
}
if ($TestPath) { Write-ReadLogSummary $readLog }
if ($OutXlsx) { Write-Host "結果を保存しました: $OutXlsx" }

# .SYNOPSIS
#     要件一覧の旧版と新版を比べ、変わった要件から、見直す設計書とテストケースを選びます（Excel 不要）。
#
# .DESCRIPTION
#     仕様変更の最初に、「どの設計書を直し、どのテストを見直すか」を決めるときに使います。
#
#     1. 要件一覧の旧版と新版を要件 ID で突き合わせ、変更・追加・削除の要件を見つけます。
#        行の番号・日付・担当などの列の違いと、空白・全角と半角だけの違いは、変更とみなしません。
#        状態の列などを「削除」「廃止」「欠番」「対象外」などにした要件は、削除とみなします。
#     2. 設計書（Excel と Word）から、その要件に関係するものを選びます。
#          高  要件 ID を書いている設計書（セル・図形・コメント・シート名・ヘッダー・Word の文章。「REQ-001〜REQ-005」の間の ID も）
#          中  要件 ID と同じ行に ID を書いた設計書（要件対応表や画面一覧の行の SCR002 → SCR002 の画面設計書）。
#              要件と画面のマトリクスの ○ と、機能 ID を通したつながり（機能一覧の要件 → 画面一覧の機能 ID → 画面）もたどります
#     3. テスト仕様書から、見直すケースを選びます。
#          高  ケースの行か、テスト仕様書の見出しに要件 ID がある
#          中  2 でつながった画面などの ID のテスト（機能・ファイル名・シート名・表の上の「画面ID」など）
#
#     設計書やテストに出てこない要件は、機械では選べないので「気をつけること」で知らせます。
#
# .PARAMETER Old
#     旧版の要件一覧（Excel・CSV。「要件ID」「要件名」の見出しがある表）。複数のファイルに分かれていれば、並べて指定します。
#
# .PARAMETER New
#     新版の要件一覧。
#
# .PARAMETER DesignPath
#     設計書のファイル・フォルダ（複数可）。基本設計書と詳細設計書をまとめて指定できます。中に要件一覧やテスト仕様書があっても、設計書としては読みません。
#
# .PARAMETER TestPath
#     テスト仕様書のファイル・フォルダ（Excel・CSV。複数可）。指定しなければ、設計書だけを選びます。
#
# .PARAMETER Headers
#     テスト仕様書の見出しの候補の CSV。既定は tools\test-quality\見出し.csv。
#
# .PARAMETER NoRecurse
#     フォルダを指定したとき、サブフォルダを見ません。
#
# .PARAMETER NoExcel
#     Excel を起動しません（.xls / .xlsb は読まなくなります）。
#
# .PARAMETER OutXlsx
#     結果を xlsx に保存します（要件の変更・見直す設計書・見直すテスト・読み取り結果。場所の列は該当セルへのリンク）。
#
# .EXAMPLE
#     .\Select-RequirementImpact.ps1 -Old D:\要件一覧_v1.0.xlsx -New D:\要件一覧_v1.1.xlsx -DesignPath D:\設計書 -TestPath D:\テスト仕様書 -OutXlsx D:\要件の変更の影響.xlsx
#
# .NOTES
#     要件: PowerShell 5.1 以降。.xlsx / .xlsm は Excel 不要。同じフォルダに ExcelTools.psm1・Search-Excel.ps1 が必要です。
#     選び方は機械的な目安です。設計書に要件 ID を書いていないと選べません。共通部品・テーブルを通した影響は、最終的には人が確かめてください。
