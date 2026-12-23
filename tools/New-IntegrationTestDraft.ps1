[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $DesignPath,

    [Parameter(Mandatory = $true)]
    [string] $OutXlsx,

    [string[]] $Target,

    [switch] $Force,

    [switch] $NoRecurse,

    [switch] $NoExcel
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
$searchScript = Join-Path $PSScriptRoot 'Search-Excel.ps1'

$OutXlsx = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutXlsx)
if ([System.IO.Path]::GetExtension($OutXlsx) -ne '.xlsx') { throw "-OutXlsx の拡張子は .xlsx にしてください: $OutXlsx" }
if ((Test-Path -LiteralPath $OutXlsx) -and -not $Force) { throw "同じ名前のファイルがあります（書き足したテスト仕様書を上書きしないよう、-Force を付けたときだけ上書きします）: $OutXlsx" }

Update-TypeData -TypeName 'IntegrationTestDraft.Case' -DefaultDisplayPropertySet Id, Viewpoint, Kind, Content, Expected -Force -WhatIf:$false

$nfkc = [System.Text.NormalizationForm]::FormKC

# ---------------------------------------------------------------- 設計書を読む


# 同じ文書の古い版・ツールの出力・書き換える前のファイルと、非表示のシート・雛形のシート（差し込み欄のまま）は読まない（知らせる）
$designFiles = Select-DesignFiles -Path $DesignPath -NoRecurse:$NoRecurse -Exclude @($OutXlsx)
$searchArgs = @{ Pattern = '\S'; Path = $designFiles.Paths; Target = 'Value'; SkipHiddenSheets = $true }
if ($NoExcel) { $searchArgs['NoExcel'] = $true }
$books = ConvertTo-DesignBooks (Select-DesignHits @(& $searchScript @searchArgs 6>$null) $designFiles)
$design = Read-ScreenDesign $books
$screens = Read-ScreenList $books $design

function Format-Sentence {
    #     文に入れた「受注一覧（SCR001）」「登録」のあとの、助詞の前の空白を除く（ID だけのときは「SCR001 を開く」のまま）。
    #     設計書から写した文のセル内の改行は、Search-Excel では ↵ なので、改行に戻す
    param([string] $Text)
    return [regex]::Replace($Text, '(?<=[）」]) (?=[ぁ-ん])', '').Replace('↵', "`n")
}

# 確かめること（設計書に書かれていない・つながらないところ）
$findings = New-Object System.Collections.Generic.List[object]
function Add-Finding {
    param([string] $Kind, [string] $Subject, [string] $Text, [string] $Place)
    $Text = Format-Sentence $Text
    foreach ($f in $findings) { if ($f.Kind -eq $Kind -and $f.Subject -eq $Subject -and $f.Text -eq $Text) { return } }
    $findings.Add([pscustomobject]@{ Kind = $Kind; Subject = $Subject; Text = $Text; Place = $Place })
}
function Format-Place { param($Place) if (-not $Place) { return '' }; return '{0} {1} {2} 行目' -f $Place.File, $Place.Sheet, $Place.Row }

# テーブル: ID（大文字）→ @{ Id; Name }。論理名（受注）で書いた使用テーブルも、同じテーブルとみなす
$tables = @{}
$tableByName = @{}
foreach ($t in (Read-TableDesign -Books $books -Candidates (Read-TableHeaderCandidates (Join-Path $PSScriptRoot 'ddl/テーブル定義書の見出し.csv')))) {
    $tables[$t.Id.ToUpperInvariant()] = [pscustomobject]@{ Id = $t.Id; Name = $t.Name }
    $n = ConvertTo-Label $t.Name
    if ($n -and -not $tableByName.ContainsKey($n)) { $tableByName[$n] = $t.Id.ToUpperInvariant() }
}
function Get-TableKey {
    param([string] $Text)
    $key = (ConvertTo-Label $Text)
    if ($tableByName.ContainsKey($key)) { return $tableByName[$key] }
    $key = $key.ToUpperInvariant()
    if (-not $tables.ContainsKey($key)) { $tables[$key] = [pscustomobject]@{ Id = $Text.Trim(); Name = '' } }
    return $key
}
function Format-Table { param([string] $Key) $t = $tables[$Key]; if ($t.Name -and $t.Name -ne $t.Id) { return '{0}（{1}）' -f $t.Name, $t.Id }; return $t.Id }
function Format-Tables { param($Keys) return (@($Keys | ForEach-Object { Format-Table $_ }) -join '・') }

# 使用テーブルの書き方: T_ORDER(R,U)・受注（C）。文字の無いもの（T_ORDER）は Default の操作とみなす
$useRx = New-Object System.Text.RegularExpressions.Regex('(?<id>[^\s,、・;/()↵「」]+)\s*\(\s*(?<crud>[CRUDcrud](?:[\s,、・/]*[CRUDcrud])*)\s*\)')
$bareRx = New-Object System.Text.RegularExpressions.Regex('(?<![A-Za-z0-9_.])[A-Z][A-Z0-9_]{2,}(?![A-Za-z0-9_])')
$columnRx = New-Object System.Text.RegularExpressions.Regex('(?<![A-Za-z0-9_.])(?<id>[A-Za-z][A-Za-z0-9_$#]*)\s*\.\s*[A-Za-z_][A-Za-z0-9_$#]*')
function Add-Uses {
    #     使用テーブルの欄（か、項目の「テーブル.カラム」）を、テーブルのキー → 操作の文字（CRUD）に足す。操作の文字が無いテーブルがあれば、その ID を返す
    param($Uses, [string] $Text, [string] $Default, [switch] $Column)
    $value = ([string]$Text).Normalize($nfkc)
    $put = { param($Key, $Letters) $old = [string]$Uses[$Key]; foreach ($c in $Letters.ToUpperInvariant().ToCharArray()) { if ('CRUD'.IndexOf($c) -ge 0 -and $old.IndexOf($c) -lt 0) { $old += $c } }; $Uses[$Key] = $old }
    if ($Column) { foreach ($m in $columnRx.Matches($value)) { & $put (Get-TableKey $m.Groups['id'].Value) $Default }; return }
    foreach ($m in $useRx.Matches($value)) { & $put (Get-TableKey $m.Groups['id'].Value) $m.Groups['crud'].Value }
    foreach ($m in $bareRx.Matches($useRx.Replace($value, ' '))) { & $put (Get-TableKey $m.Value) $Default; $m.Value }
}

# 画面・帳票・バッチ・IF。ID（大文字）→ @{ Id; Name; Kind; Sheets; Requirements; Direction }
$nodes = [ordered]@{}
# 操作（画面のイベント、帳票の出力・バッチの実行・IF の送受信）
$ops = New-Object System.Collections.Generic.List[object]
function Add-Node {
    param([string] $Id, [string] $Name, [string] $Kind)
    $key = $Id.Normalize($nfkc).Trim().ToUpperInvariant()
    if (-not $nodes.Contains($key)) { $nodes[$key] = [pscustomobject]@{ Key = $key; Id = $Id.Normalize($nfkc).Trim(); Name = $Name; Kind = $Kind; Sheets = (New-Object System.Collections.Generic.List[object]); Requirements = (New-Object System.Collections.Generic.List[string]); Direction = '' } }
    elseif (-not $nodes[$key].Name) { $nodes[$key].Name = $Name }
    return $nodes[$key]
}
function Format-Node { param($Node) if ($Node.Name) { return '{0}（{1}）' -f $Node.Name, $Node.Id }; return $Node.Id }

foreach ($s in $screens.Values) { [void](Add-Node $s.Id $s.Name '画面') }
$documentKinds = @(
    @{ Kind = '画面'; Ids = @('画面ID'); Names = @('画面名') },
    @{ Kind = '帳票'; Ids = @('帳票ID'); Names = @('帳票名') },
    @{ Kind = 'バッチ'; Ids = @('バッチID', 'ジョブID'); Names = @('バッチ名', 'ジョブ名') },
    @{ Kind = 'IF'; Ids = @('IFID', 'IF-ID', 'インターフェースID', 'インタフェースID', 'インターフェイスID'); Names = @('IF名', 'インターフェース名', 'インタフェース名', 'インターフェイス名') })
foreach ($book in $books.Values) {
    $found = [ordered]@{}   # シート名 → ノード
    foreach ($sheetName in $book.Sheets.Keys) {
        $grid = $book.Sheets[$sheetName]
        foreach ($k in $documentKinds) {
            $id = $null
            foreach ($l in $k.Ids) { if (-not $id) { $id = Find-LabelValue $grid $l } }
            # 一覧の表の見出し（「バッチID | バッチ名」）は、右のセルが ID ではない
            if (-not $id -or $id.Normalize($nfkc).Trim() -notmatch '^[A-Za-z][A-Za-z0-9_\-]*\d[A-Za-z0-9_\-]*$') { continue }
            $name = $null
            foreach ($l in $k.Names) { if (-not $name) { $name = Find-LabelValue $grid $l } }
            $found[$sheetName] = Add-Node $id ([string]$name).Trim() $k.Kind
            break
        }
    }
    $only = @($found.Values | ForEach-Object { $_.Key } | Select-Object -Unique)
    foreach ($sheetName in $book.Sheets.Keys) {
        # ID の欄の無いシート（表紙など）は、ブックの ID が 1 つならその設計書のシート
        $node = $found[$sheetName]
        if (-not $node -and $only.Count -eq 1) { $node = $nodes[$only[0]] }
        if (-not $node) { continue }
        $node.Sheets.Add([pscustomobject]@{ File = $book.File; Path = $book.Path; Sheet = $sheetName; Grid = $book.Sheets[$sheetName] })
        foreach ($r in (Get-RequirementIds $book.Sheets[$sheetName])) { if (-not $node.Requirements.Contains($r)) { $node.Requirements.Add($r) } }
    }
}

# 画面のイベント
foreach ($ev in $design.Events) {
    if (-not $ev.Screen) { continue }
    $node = $nodes[$ev.Screen.Normalize($nfkc).Trim().ToUpperInvariant()]
    if (-not $node) { continue }
    $uses = [ordered]@{}
    $col = $ev.Columns['使用テーブル']
    if ($col) {
        $bare = @(Add-Uses $uses ([string]$books[$ev.Path].Sheets[$ev.Sheet].Cells[$ev.Row][$col]) 'R')
        if ($bare.Count -gt 0) { Add-Finding '使用テーブル' (Format-Node $node) ('「{0}」の使用テーブル {1} に、登録・更新などの操作（C・R・U・D）が書かれていないので、参照（R）とみなしました' -f $ev.Name, ($bare -join '・')) (Format-Place $ev) }
    }
    $ops.Add([pscustomobject]@{ Node = $node; Name = $ev.Name; EventId = $ev.Id; Trigger = $ev.Trigger; Messages = $ev.Messages; Next = $ev.Next; Uses = $uses; Place = $ev })
}
# 帳票・バッチの使用テーブルと、IF の項目の設定元（送信）・登録先（受信）
foreach ($node in @($nodes.Values | Where-Object { $_.Kind -ne '画面' })) {
    $uses = [ordered]@{}
    $place = $null
    if ($node.Kind -eq 'IF') {
        # 1 つのブックに IF がいくつもあるときのために、その IF のシートだけで向きを決める
        $own = [ordered]@{}
        foreach ($s in $node.Sheets) { $own[$s.Path + '|' + $s.Sheet] = $s.Grid }
        $node.Direction = Get-IfDirection ([pscustomobject]@{ Sheets = $own })
    }
    foreach ($s in $node.Sheets) {
        if (-not $place) { $place = [pscustomobject]@{ File = $s.File; Path = $s.Path; Sheet = $s.Sheet; Row = $s.Grid.Rows[0] } }
        $default = $(if ($node.Direction -eq '受信') { 'C' } else { 'R' })
        # 「使用テーブル | T_ORDER(R)」のように右に値を書いたものと、使用テーブルの列のある表
        $beside = Find-LabelCell $s.Grid '使用テーブル'
        $value = $(if ($beside) { $beside.Value.Normalize($nfkc) } else { '' })
        if ($useRx.IsMatch($value) -or $bareRx.IsMatch($value)) { [void]@(Add-Uses $uses $value $default) }
        else {
            foreach ($t in (Find-DesignTables $s.Grid @('使用テーブル'))) { foreach ($dr in $t.Rows) { [void]@(Add-Uses $uses ([string]$dr.Cells[$t.ColumnOf['使用テーブル']]) $default) } }
        }
        if ($node.Kind -eq 'IF') {
            foreach ($t in (Find-DesignTables $s.Grid @('項目名', '桁数') '項目名')) {
                $from = @(@('設定元', '取得元', '登録先', '設定先', '格納先', '反映先', '対応項目') | Where-Object { $t.ColumnOf.ContainsKey($_) })[0]
                if ($from) { foreach ($dr in $t.Rows) { Add-Uses $uses ([string]$dr.Cells[$t.ColumnOf[$from]]) $default -Column } }
            }
        }
    }
    $ops.Add([pscustomobject]@{ Node = $node; Name = ''; EventId = ''; Trigger = ''; Messages = ''; Next = ''; Uses = $uses; Place = $place })
}
if ($ops.Count -eq 0) { throw '画面設計書（イベント定義）・帳票設計書・バッチ設計書・IF 定義書が見つかりません' }

# ---------------------------------------------------------------- 画面遷移


# @{ From; To; Name（イベント名）; Trigger; Carry（引き渡し項目）; Note（備考）; Place }
$edges = New-Object System.Collections.Generic.List[object]
$noneRx = '^(?i)(-|－|ー|―|‐|−|×|なし|無し|N/A)?$'
function Add-Transition {
    #     遷移を足す。同じ画面どうしで同じイベントの遷移があれば、引き渡し項目・備考だけを補う
    param($From, $To, [string] $Name, [string] $Trigger, [string] $Carry, [string] $Note, $Place)
    if ($Carry -match $noneRx) { $Carry = '' }
    if ($Note -match $noneRx) { $Note = '' }
    $label = ConvertTo-Label $Name
    foreach ($e in $edges) {
        if ($e.From -ne $From -or $e.To -ne $To) { continue }
        $other = ConvertTo-Label $e.Name
        if ($label -and $other -and -not ($label.Contains($other) -or $other.Contains($label))) { continue }
        if (-not $e.Carry) { $e.Carry = $Carry }
        if (-not $e.Note) { $e.Note = $Note }
        return
    }
    $edges.Add([pscustomobject]@{ From = $From; To = $To; Name = $Name; Trigger = $Trigger; Carry = $Carry; Note = $Note; Place = $Place })
}
function Add-Targets {
    param($From, [string] $Next, [string] $Name, [string] $Trigger, [string] $Carry, [string] $Note, $Place)
    $r = Find-ScreenTargets $Next $screens
    foreach ($m in $r.Missing) { Add-Finding '画面遷移' (Format-Node $From) ('「{0}」の遷移先 {1} が、画面一覧にも画面設計書にもありません' -f $Name, $m) (Format-Place $Place) }
    if ($r.Unknown) { Add-Finding '画面遷移' (Format-Node $From) ('「{0}」の遷移先「{1}」が、どの画面か分かりません' -f $Name, $r.Unknown) (Format-Place $Place) }
    foreach ($s in $r.Screens) { Add-Transition $From (Add-Node $s.Id $s.Name '画面') $Name $Trigger $Carry $Note $Place }
}
foreach ($op in $ops) { if ($op.Next) { Add-Targets $op.Node $op.Next $op.Name $op.Trigger '' '' $op.Place } }
foreach ($book in $books.Values) {
    foreach ($sheetName in $book.Sheets.Keys) {
        $grid = $book.Sheets[$sheetName]
        foreach ($spec in @(@{ Headers = @('遷移元画面ID', '遷移先画面ID'); From = '遷移元画面ID' }, @{ Headers = @('イベント', '遷移先画面ID'); From = '' })) {
            $own = $null
            if (-not $spec.From) {
                $id = Find-LabelValue $grid '画面ID'
                if ($id) { $own = $nodes[$id.Normalize($nfkc).Trim().ToUpperInvariant()] }
                if (-not $own) { continue }
            }
            foreach ($t in (Find-DesignTables $grid $spec.Headers $spec.Headers[0])) {
                if (-not $spec.From -and $t.ColumnOf.ContainsKey('遷移元画面ID')) { continue }
                foreach ($dr in $t.Rows) {
                    $cell = { param($n) if ($t.ColumnOf.ContainsKey($n)) { ([string]$dr.Cells[$t.ColumnOf[$n]]).Trim() } else { '' } }
                    $from = $own
                    if ($spec.From) {
                        $f = Find-ScreenTargets (& $cell $spec.From) $screens
                        if ($f.Screens.Count -eq 0) { continue }
                        $from = Add-Node $f.Screens[0].Id $f.Screens[0].Name '画面'
                    }
                    Add-Targets $from (& $cell '遷移先画面ID') (& $cell 'イベント') '' (& $cell '引き渡し項目') (& $cell '備考') ([pscustomobject]@{ File = $book.File; Path = $book.Path; Sheet = $sheetName; Row = $dr.Row })
                }
            }
        }
    }
}

# 対象を絞る（-Target）。どの ID にも合わなければ、設計書の ID を挙げて止める。合わない ID（書き間違いなど）があれば知らせる
$selected = $null
if ($Target) {
    $selected = @{}
    foreach ($p in $Target) {
        $match = @($nodes.Values | Where-Object { $_.Id -like $p })
        if ($match.Count -eq 0) { Write-Warning ('-Target の {0} に合う画面・帳票・バッチ・IF がありません' -f $p) }
        foreach ($n in $match) { $selected[$n.Key] = $true }
    }
    if ($selected.Count -eq 0) {
        $known = @($nodes.Values | Select-Object -First 5 | ForEach-Object { $_.Id }) -join '・'
        if ($nodes.Count -gt 5) { $known += ' ほか {0} 件' -f ($nodes.Count - 5) }
        throw ('-Target に合う画面・帳票・バッチ・IF がありません: {0}（設計書の ID: {1}）' -f ($Target -join ', '), $known)
    }
}

# ---------------------------------------------------------------- ケースを作る


$cases = New-Object System.Collections.Generic.List[object]
function Add-Case {
    #     Nodes: このケースで使う画面・帳票・バッチ・IF（最初のものを「機能」に書く）
    param([string] $Viewpoint, [string] $Kind, $Nodes, [string] $Content, [string[]] $Steps, [string] $InputValue, [string[]] $Expected, $Place)
    if ($selected -and @($Nodes | Where-Object { $selected.ContainsKey($_.Key) }).Count -eq 0) { return }
    $no = 0
    $stepText = @($Steps | Where-Object { $_ } | ForEach-Object { $no++; '{0}. {1}' -f $no, $_ }) -join "`n"
    $req = New-Object System.Collections.Generic.List[string]
    foreach ($n in $Nodes) { foreach ($r in $n.Requirements) { if (-not $req.Contains($r)) { $req.Add($r) } } }
    $c = [pscustomobject]@{
        Id = 'IT-{0:000}' -f ($cases.Count + 1); Function = ('{0} {1}' -f $Nodes[0].Id, $Nodes[0].Name).Trim(); Viewpoint = $Viewpoint; Kind = $Kind; Content = (Format-Sentence $Content).Replace("`n", ' ')
        Steps = (Format-Sentence $stepText); InputValue = (Format-Sentence $InputValue); Expected = (Format-Sentence (@($Expected | Where-Object { $_ }) -join "`n"))
        Source = (Format-Place $Place); Requirement = ($req -join '、')
    }
    $c.PSObject.TypeNames.Insert(0, 'IntegrationTestDraft.Case')
    $cases.Add($c)
}
function Format-Action { param([string] $Name, [string] $Trigger) if (-not $Name) { return $Trigger }; $t = ($Trigger -replace '↵', ' ').Trim(); if ($t -and $t -ne $Name) { return '「{0}」（{1}）' -f $Name, $t }; return '「{0}」' -f $Name }
$backRx = '戻る|閉じる|前の画面'
$errorRx = 'ない場合|無い場合|失敗|エラー|不正|できない'
function Test-StartEvent { param($Edge) return ($Edge.Name -match '初期表示' -or $Edge.Trigger -match '表示時') }

# ---- 画面遷移: 1 つの遷移に 1 件
foreach ($e in $edges) {
    $expected = @('{0} が開く' -f (Format-Node $e.To))
    if ($e.Carry) { $expected += '元の画面で選んだ・入力した「{0}」が、開いた画面に引き継がれる' -f $e.Carry }
    if ($e.Name -match $backRx) { $expected += '元の画面の検索条件や一覧を残すかどうか（設計書で確かめて書き足す）' }
    $condition = $(if ($e.Note) { '次の条件になるようにする: {0}' -f $e.Note } else { '' })
    if (Test-StartEvent $e) { $steps = @($condition, ('{0} を開く' -f (Format-Node $e.From))) }
    else { $steps = @($condition, ('{0} を開く' -f (Format-Node $e.From)), ('{0}を行う' -f (Format-Action $e.Name $e.Trigger))) }
    $kind = $(if ($e.Note -match $errorRx) { '異常' } else { '正常' })
    Add-Case '画面遷移' $kind @($e.From, $e.To) ('{0} → {1}: {2}{3}' -f (Format-Node $e.From), (Format-Node $e.To), $(if ($e.Name) { $e.Name } else { '（イベントが設計書に無い）' }), $(if ($e.Note) { '（{0}）' -f $e.Note } else { '' })) $steps '' $expected $e.Place
}

# ---- 業務の流れ: 入口の画面から、登録・更新・削除するイベントまで通す
# 入口は、ほかの画面から（戻る・エラーのときの遷移を除いて）開かれない画面。どの画面からも届かない画面があれば、そこを新しい入口にする
$forward = @($edges | Where-Object { $_.From -ne $_.To -and $_.Name -notmatch $backRx -and $_.Note -notmatch $errorRx -and -not (Test-StartEvent $_) })
$screenNodes = @($nodes.Values | Where-Object { $_.Kind -eq '画面' })
$pathTo = @{}
function Expand-Paths {
    param($Starts)
    $queue = New-Object System.Collections.Generic.Queue[object]
    foreach ($s in $Starts) { if (-not $pathTo.ContainsKey($s.Key)) { $pathTo[$s.Key] = @(); $queue.Enqueue($s) } }
    while ($queue.Count -gt 0) {
        $n = $queue.Dequeue()
        foreach ($e in $forward) {
            if ($e.From -ne $n -or $pathTo.ContainsKey($e.To.Key)) { continue }
            $pathTo[$e.To.Key] = @($pathTo[$n.Key]) + @($e)
            $queue.Enqueue($e.To)
        }
    }
}
$opened = @{}
foreach ($e in $forward) { $opened[$e.To.Key] = $true }
Expand-Paths @($screenNodes | Where-Object { -not $opened.ContainsKey($_.Key) })
foreach ($n in $screenNodes) { if (-not $pathTo.ContainsKey($n.Key)) { Expand-Paths @($n) } }

$verbs = [ordered]@{ C = '登録される'; U = '更新される'; D = '削除される' }
foreach ($op in $ops) {
    if ($op.Node.Kind -ne '画面') { continue }
    $written = @($op.Uses.Keys | Where-Object { $op.Uses[$_] -match '[CUD]' })
    if ($written.Count -eq 0) { continue }
    $path = @($pathTo[$op.Node.Key])
    $start = $(if ($path.Count -gt 0) { $path[0].From } else { $op.Node })
    $names = @(Format-Node $start)
    $steps = @('{0} を開く' -f (Format-Node $start))
    $used = @($op.Node, $start)
    foreach ($e in $path) { $steps += '{0}で、{1} を開く' -f (Format-Action $e.Name $e.Trigger), (Format-Node $e.To); $names += Format-Node $e.To; $used += $e.To }
    $steps += '{0}を行う' -f (Format-Action $op.Name $op.Trigger)
    $expected = @()
    foreach ($v in $verbs.Keys) {
        $keys = @($written | Where-Object { $op.Uses[$_].Contains($v) })
        if ($keys.Count -gt 0) { $expected += '{0} が{1}' -f (Format-Tables $keys), $verbs[$v] }
    }
    $next = @($edges | Where-Object { $_.From -eq $op.Node -and (ConvertTo-Label $_.Name) -eq (ConvertTo-Label $op.Name) } | ForEach-Object { $used += $_.To; Format-Node $_.To })
    if ($next.Count -gt 0) { $expected += '{0} が開く' -f ($next -join '・') }
    Add-Case '業務の流れ' '正常' @($used | Select-Object -Unique) ('{0} → 「{1}」{2}' -f ($names -join ' → '), $op.Name, $(if ($next.Count -gt 0) { ' → ' + ($next -join '・') } else { '' })) $steps '' $expected $op.Place
}

function Find-NodeValue {
    #     帳票・バッチ・IF の設計書の、見出しが Pattern に合う欄の値と場所（値が空・「なし」なら $null）
    param($Node, [string] $Pattern)
    foreach ($s in $Node.Sheets) {
        foreach ($row in $s.Grid.Rows) {
            $cols = $s.Grid.Cols[$row]
            for ($i = 0; $i -lt $cols.Count - 1; $i++) {
                if ($s.Grid.Labels[$row][$cols[$i]] -notmatch $Pattern) { continue }
                $value = $s.Grid.Cells[$row][$cols[$i + 1]].Trim()
                if ($value -and $value -notmatch $noneRx) { return [pscustomobject]@{ Value = $value; File = $s.File; Path = $s.Path; Sheet = $s.Sheet; Row = $row } }
            }
        }
    }
    return $null
}
$conditionRx = '^(抽出条件|対象データ|対象条件|送信条件)$'

# ---- データのつながり: 登録・更新・削除したものが、ほかの画面・帳票・バッチ・IF に出る
$runWords = @{ '帳票' = 'を出力する'; 'バッチ' = 'を実行する'; 'IF' = 'を送信する' }
function Format-Run {
    #     操作の手順の文（画面はイベント、帳票・バッチ・IF は実行）
    param($Node, $Operations)
    if ($Node.Kind -ne '画面') { return '{0} {1}' -f (Format-Node $Node), $(if ($Node.Direction -eq '受信') { 'を受信して取り込む' } else { $runWords[$Node.Kind] }) }
    $n = @($Operations | ForEach-Object { '「{0}」' -f $_.Name } | Select-Object -Unique)
    $more = $(if ($n.Count -gt 3) { ' など' } else { '' })
    return '{0} の{1}{2}を行う' -f (Format-Node $Node), (@($n | Select-Object -First 3) -join ''), $more
}
$readersOf = @{}   # テーブルのキー → 読む操作
$writersOf = @{}
foreach ($op in $ops) {
    foreach ($k in $op.Uses.Keys) {
        if ($op.Uses[$k].Contains('R')) { if (-not $readersOf.ContainsKey($k)) { $readersOf[$k] = New-Object System.Collections.Generic.List[object] }; $readersOf[$k].Add($op) }
        if ($op.Uses[$k] -match '[CUD]') { if (-not $writersOf.ContainsKey($k)) { $writersOf[$k] = New-Object System.Collections.Generic.List[object] }; $writersOf[$k].Add($op) }
    }
}
$past = [ordered]@{ C = '登録した'; U = '更新した'; D = '削除した' }
foreach ($w in $ops) {
    $written = @($w.Uses.Keys | Where-Object { $w.Uses[$_] -match '[CUD]' })
    $shared = [ordered]@{}   # 読む側のノードのキー → @{ Node; Ops; Tables }
    foreach ($k in $written) {
        foreach ($r in $readersOf[$k]) {
            if ($r.Node -eq $w.Node) { continue }
            if (-not $shared.Contains($r.Node.Key)) { $shared[$r.Node.Key] = [pscustomobject]@{ Node = $r.Node; Ops = (New-Object System.Collections.Generic.List[object]); Tables = (New-Object System.Collections.Generic.List[string]) } }
            if (-not $shared[$r.Node.Key].Ops.Contains($r)) { $shared[$r.Node.Key].Ops.Add($r) }
            if (-not $shared[$r.Node.Key].Tables.Contains($k)) { $shared[$r.Node.Key].Tables.Add($k) }
        }
    }
    foreach ($s in $shared.Values) {
        # 確かめるのに使うのは、参照するだけのイベント（検索・初期表示など）。無ければ、読んで更新するイベント
        $readOnly = @($s.Ops | Where-Object { $o = $_; @($s.Tables | Where-Object { [string]$o.Uses[$_] -match '[CUD]' }).Count -eq 0 })
        if ($readOnly.Count -eq 0) { $readOnly = $s.Ops.ToArray() }
        $expected = @()
        foreach ($v in $past.Keys) {
            $keys = @($s.Tables | Where-Object { $w.Uses[$_].Contains($v) })
            if ($keys.Count -eq 0) { continue }
            $done = $(if ($w.Node.Direction -eq '受信') { '取り込んだ' } else { $past[$v] })
            $expected += $(if ($v -eq 'D') { '{0} {1} のデータが、{2} に出ない' } else { '{0} {1} の内容が、{2} に出る' }) -f $done, (Format-Tables $keys), (Format-Node $s.Node)
        }
        # 更新・削除で、抽出条件に合わなくなることがある（受注のキャンセルなど）
        $condition = $(if ($s.Node.Kind -ne '画面' -and @($s.Tables | Where-Object { $w.Uses[$_] -match '[UD]' }).Count -gt 0) { Find-NodeValue $s.Node $conditionRx } else { $null })
        if ($condition) { $expected += '抽出条件（{0}）に合わなくなったデータは出ない' -f $condition.Value }
        $title = $(if ($w.Name) { '{0}「{1}」' -f (Format-Node $w.Node), $w.Name } else { Format-Node $w.Node })
        Add-Case 'データのつながり' '正常' @($w.Node, $s.Node) ('{0} → {1}: {2}' -f $title, (Format-Node $s.Node), (Format-Tables $s.Tables)) @((Format-Run $w.Node @($w)), (Format-Run $s.Node $readOnly)) '' $expected $w.Place
    }
}
foreach ($k in $writersOf.Keys | Sort-Object) {
    $w = $writersOf[$k][0]
    $others = @($readersOf[$k] | Where-Object { $_ -and @($writersOf[$k] | ForEach-Object { $_.Node }) -notcontains $_.Node })
    if ($others.Count -eq 0 -and @($writersOf[$k] | ForEach-Object { $_.Node.Key } | Select-Object -Unique).Count -eq 1) {
        Add-Finding 'テーブル' (Format-Table $k) ('{0} だけが使っています。ほかに使う画面・帳票・IF の設計書が、入れたフォルダにあるか確かめてください' -f (Format-Node $w.Node)) (Format-Place $w.Place)
    }
}
foreach ($k in $readersOf.Keys | Sort-Object) {
    if ($writersOf.ContainsKey($k)) { continue }
    Add-Finding 'テーブル' (Format-Table $k) '登録・更新する画面や IF がありません。テストの前に、データの用意のしかたを決めてください' (Format-Place $readersOf[$k][0].Place)
}

# ---- 同時の操作: 排他のメッセージを出すイベント
$messageRx = New-Object System.Text.RegularExpressions.Regex(('(?i:{0})' -f $design.MessageIdPattern))
$lockRx = '(他|別|ほか)の(ユーザ|利用者|担当|人|端末)|排他|(既|すで)に(更新|変更|削除)され'
foreach ($op in $ops) {
    if (@($op.Uses.Values | Where-Object { $_ -match '[UD]' }).Count -eq 0) { continue }
    foreach ($id in @($messageRx.Matches(([string]$op.Messages).Normalize($nfkc)) | ForEach-Object { $_.Value.ToUpperInvariant() } | Select-Object -Unique)) {
        $m = $design.Messages[$id]
        if (-not $m -or $m.Text -notmatch $lockRx) { continue }
        Add-Case '同時の操作' '異常' @(, $op.Node) ('{0}「{1}」: ほかの人が先に更新したとき' -f (Format-Node $op.Node), $op.Name) @(
            ('2 人で、同じデータの {0} を開く' -f (Format-Node $op.Node)), ('1 人目が{0}を行う' -f (Format-Action $op.Name $op.Trigger)), ('2 人目が、画面を開き直さずに{0}を行う' -f (Format-Action $op.Name $op.Trigger))) '' @(
            ('2 人目に {0}「{1}」 が表示される' -f $id, $m.Text), '1 人目が行った内容が残る') $op.Place
        break
    }
}

# ---- IF: 送信・受信の正常・0 件・エラー・項目
function Format-ItemList {
    #     項目名の一覧（多いときは最初の 5 つ）
    param([string[]] $Names)
    $text = @($Names | Select-Object -First 5) -join '、'
    if ($Names.Count -gt 5) { $text += ' ほか {0} 項目' -f ($Names.Count - 5) }
    return $text
}
foreach ($node in @($nodes.Values | Where-Object { $_.Kind -eq 'IF' })) {
    $nodeOp = @($ops | Where-Object { $_.Node -eq $node })[0]
    $name = Format-Node $node
    $receive = $node.Direction -eq '受信'
    $f = @{}
    foreach ($p in @(@('Condition', $conditionRx), @('Zero', '^(0|零)件|^対象(データ)?(なし|無し)'), @('Error', '^(エラー|異常)(時|処理|発生)|^リカバリ'), @('After', '^(後処理|送信後|受信後|取込後)'),
            @('File', '^ファイル名'), @('Format', '^(ファイル|データ|電文)形式'), @('Encoding', '^文字コード'), @('Order', '^(並び順|ソート順|出力順)'), @('Timing', '^(連携|送信|受信|起動)(タイミング|時刻|契機)|^起動条件'), @('To', '^(送信先|連携先)$'), @('From', '^(送信元|連携元)$'), @('Way', '^(連携|送信|受信|通信)(方式|方法|手段)'))) { $f[$p[0]] = Find-NodeValue $node $p[1] }
    $partner = $(if ($receive) { $f.From } else { $f.To })
    $partnerName = $(if ($partner) { $partner.Value } else { $(if ($receive) { '送信元' } else { '送信先' }) })
    $timing = $(if ($f.Timing) { '（{0}）' -f $f.Timing.Value } else { '' })
    $run = $(if ($receive) { '受信の処理{0}を実行する' -f $timing } else { '送信の処理{0}を実行する' -f $timing })
    $errorText = $(if ($f.Error) { $f.Error.Value } else { 'エラーのときの動き（設計書に無いので、確かめて書き足す）' })
    $zeroText = $(if ($f.Zero) { $f.Zero.Value } else { '0 件のときの動き（設計書に無いので、確かめて書き足す）' })
    if (-not $f.Zero) { Add-Finding 'IF' $name '0 件のときの動きが、設計書に見つかりません' (Format-Place $nodeOp.Place) }
    if (-not $f.Error) { Add-Finding 'IF' $name 'エラーのときの動きが、設計書に見つかりません' (Format-Place $nodeOp.Place) }
    $layout = @(@(@('File', 'ファイル名'), @('Format', '形式'), @('Encoding', '文字コードなど'), @('Order', '並び順')) | Where-Object { $f[$_[0]] } | ForEach-Object { '{0}: {1}' -f $_[1], $f[$_[0]].Value })

    # 項目（レコード定義）
    $items = New-Object System.Collections.Generic.List[object]
    foreach ($s in $node.Sheets) {
        foreach ($t in (Find-DesignTables $s.Grid @('項目名', '桁数') '項目名')) {
            $col = { param([string[]] $Names) foreach ($n in $Names) { if ($t.ColumnOf.ContainsKey($n)) { return ([string]$dr.Cells[$t.ColumnOf[$n]]).Trim() } }; return '' }
            foreach ($dr in $t.Rows) {
                $items.Add([pscustomobject]@{
                        Name = (& $col @('項目名')); Digits = (& $col @('桁数')).Normalize($nfkc); Type = (& $col @('属性', '型', 'データ型')); Required = (Test-MarkedValue (& $col @('必須')))
                        Edit = (& $col @('編集形式', '書式', '形式', '編集')); Note = (& $col @('備考')); HasRequired = $t.ColumnOf.ContainsKey('必須')
                        Place = [pscustomobject]@{ File = $s.File; Path = $s.Path; Sheet = $s.Sheet; Row = $t.HeaderRow }
                    })
            }
        }
    }
    $itemPlace = $(if ($items.Count -gt 0) { $items[0].Place } else { $null })
    $sized = @($items | Where-Object { $_.Digits -match '\d' })
    $required = @($items | Where-Object { $_.Required })
    $optional = @($items | Where-Object { $_.HasRequired -and -not $_.Required })
    $edited = @($items | Where-Object { $_.Edit -and $_.Edit -notmatch $noneRx })
    $nodesOf = @(, $node)

    if ($receive) {
        Add-Case 'IF' '正常' $nodesOf ('{0}: 受信したデータを取り込む' -f $name) @(('{0} から届くデータを用意する' -f $partnerName), $run) ($layout -join "`n") @($(if ($nodeOp.Uses.Count -gt 0) { '{0} に、受信したデータのとおり取り込まれる' -f (Format-Tables $nodeOp.Uses.Keys) } else { '受信したデータのとおり取り込まれる' }), $(if ($f.After) { '後処理: {0}' -f $f.After.Value })) $nodeOp.Place
    }
    else {
        Add-Case 'IF' '正常' $nodesOf ('{0}: 対象のデータを送信する' -f $name) @($(if ($f.Condition) { '抽出条件に合うデータを用意する（{0}）' -f $f.Condition.Value } else { '送信の対象になるデータを用意する' }), $run) '' (@('{0} に届き、中身が元のデータと一致する' -f $partnerName) + $layout) $(if ($f.Condition) { $f.Condition } else { $nodeOp.Place })
        if ($f.Condition) { Add-Case 'IF' '正常' $nodesOf ('{0}: 抽出条件に合わないデータを送信しない' -f $name) @(('抽出条件に合うデータと、合わないデータを用意する（{0}）' -f $f.Condition.Value), $run) '' @('合うデータだけが出力され、合わないデータは出力されない') $f.Condition }
        if ($f.After) { Add-Case 'IF' '正常' $nodesOf ('{0}: 送信のあとの処理' -f $name) @('対象のデータを用意する', $run) '' @($f.After.Value) $f.After }
    }
    Add-Case 'IF' '境界' $nodesOf ('{0}: 対象のデータが 0 件' -f $name) @($(if ($receive) { '0 件のデータを用意する' } else { '抽出条件に合うデータが無い状態にする' }), $run) '0 件' @(, $zeroText) $(if ($f.Zero) { $f.Zero } else { $nodeOp.Place })
    if ($sized.Count -gt 0) {
        Add-Case 'IF' '境界' $nodesOf ('{0}: すべての項目が最大の桁数' -f $name) @('すべての項目を、最大の桁数にしたデータを用意する', $run) (Format-ItemList @($sized | ForEach-Object { '{0}: {1} 桁' -f $_.Name, $_.Digits })) @($(if ($receive) { 'どの項目も、途中で切れずに取り込まれる' } else { 'どの項目も、途中で切れずに出力される' })) $itemPlace
    }
    if ($optional.Count -gt 0) {
        $notes = @($optional | Where-Object { $_.Note -match '空|未指定|未設定|NULL|無い|ない' } | ForEach-Object { '{0}: {1}' -f $_.Name, $_.Note })
        Add-Case 'IF' '境界' $nodesOf ('{0}: 任意の項目がすべて空' -f $name) @('必須でない項目を、すべて空にしたデータを用意する', $run) (Format-ItemList @($optional | ForEach-Object { $_.Name })) (@($(if ($receive) { 'エラーにならず、空のまま取り込まれる' } else { 'エラーにならず、空の項目として出力される' })) + $notes) $itemPlace
    }
    if ($edited.Count -gt 0) {
        Add-Case 'IF' '正常' $nodesOf ('{0}: 編集形式のある項目' -f $name) @('対象のデータを用意する', $run) '' @($edited | ForEach-Object { '{0}: {1}' -f $_.Name, $_.Edit }) $itemPlace
    }
    if ($receive) {
        if ($required.Count -gt 0) { Add-Case 'IF' '異常' $nodesOf ('{0}: 必須の項目が空' -f $name) @('必須の項目を 1 つずつ空にしたデータを用意する', $run) (Format-ItemList @($required | ForEach-Object { $_.Name })) @(, $errorText) $itemPlace }
        if ($sized.Count -gt 0) { Add-Case 'IF' '異常' $nodesOf ('{0}: 桁数を超えた項目' -f $name) @('最大の桁数より 1 桁多いデータを用意する', $run) (Format-ItemList @($sized | ForEach-Object { '{0}: {1} 桁より多い値' -f $_.Name, $_.Digits })) @(, $errorText) $itemPlace }
        $typed = @($items | Where-Object { $_.Type -match '数|日付|時刻|NUM|INT|DEC|DATE|TIME' })
        if ($typed.Count -gt 0) { Add-Case 'IF' '異常' $nodesOf ('{0}: 数字・日付でない値' -f $name) @('数字や日付の項目に、違う形の値（abc・2026/02/30 など）を入れたデータを用意する', $run) (Format-ItemList @($typed | ForEach-Object { $_.Name })) @(, $errorText) $itemPlace }
        Add-Case 'IF' '異常' $nodesOf ('{0}: 同じデータを 2 回受信する' -f $name) @($run, '同じデータを、もう一度受信して取り込む') '' @('2 回目の動き（二重に登録しないか、設計書で確かめて書き足す）') $nodeOp.Place
        Add-Case 'IF' '異常' $nodesOf ('{0}: データが届かない・途中で切れている' -f $name) @('データが無い状態と、途中で切れたデータの 2 とおりを用意する', $run) '' @(, $errorText) $(if ($f.Error) { $f.Error } else { $nodeOp.Place })
    }
    else {
        Add-Case 'IF' '異常' $nodesOf ('{0}: 送信に失敗する' -f $name) @(('{0} につながらない状態にする' -f $partnerName), $run) '' @(, $errorText) $(if ($f.Error) { $f.Error } else { $nodeOp.Place })
        if ($f.Error -and $f.Error.Value -match '再(出力|送|実行|処理)|リトライ|リラン') {
            Add-Case 'IF' '異常' $nodesOf ('{0}: 失敗したあとの、もう一度の送信' -f $name) @(('{0} につながらない状態で、{1}' -f $partnerName, $run), 'つながる状態に戻して、もう一度送信する') '' @('失敗したときのデータが、抜けも重なりもなく届く', ('設計書: {0}' -f $f.Error.Value)) $f.Error
        }
    }
}
if ($cases.Count -eq 0) { throw '結合テストのケースを作れる内容（画面の遷移先・使用テーブル・IF 定義書）が見つかりません' }

# 画面一覧にあるのに、設計書（画面項目定義・イベント定義）が無い画面
$described = @{}
foreach ($x in @($design.Items.ToArray()) + @($design.Events.ToArray())) { if ($x.Screen) { $described[$x.Screen.Normalize($nfkc).Trim().ToUpperInvariant()] = $true } }
foreach ($n in $nodes.Values) {
    if ($n.Kind -ne '画面' -or $described.ContainsKey($n.Key) -or $screens[$n.Key].Missing) { continue }
    Add-Finding '画面' (Format-Node $n) '画面設計書が見つからないので、この画面の遷移とデータのケースは作っていません' ''
}

# ---------------------------------------------------------------- 保存


$columns = @(
    @{ Header = 'テストID'; Width = 9 }, @{ Header = '機能'; Width = 18 }, @{ Header = '観点'; Width = 14 }, @{ Header = '区分'; Width = 7 },
    @{ Header = '確認内容'; Width = 42 }, @{ Header = '手順'; Width = 46 }, @{ Header = '入力値'; Width = 24 }, @{ Header = '期待結果'; Width = 46 },
    @{ Header = '予定日'; Width = 11 }, @{ Header = '実施日'; Width = 11 }, @{ Header = '結果'; Width = 7 }, @{ Header = '障害番号'; Width = 10 }, @{ Header = '設計書'; Width = 40 })
$withRequirements = @($cases | Where-Object { $_.Requirement }).Count -gt 0
if ($withRequirements) { $columns += @{ Header = '要件ID'; Width = 14 } }
$guide = [ordered]@{
    '画面遷移' = '1 つの画面遷移に 1 件。引き渡した項目が次の画面で使われるか'; '業務の流れ' = '入口の画面から、登録・更新・削除まで通して動くか'
    'データのつながり' = '登録・更新・削除したものが、同じテーブルを使うほかの画面・帳票・バッチ・IF に出るか'; '同時の操作' = '2 人が同じデータを同時に更新したとき'; 'IF' = '送信・受信の正常、0 件、桁数、エラー'
}
$bookSheets = New-Object System.Collections.Generic.List[object]
$summary = New-Object System.Collections.Generic.List[object]
foreach ($view in $guide.Keys) {
    $list = @($cases | Where-Object { $_.Viewpoint -eq $view })
    if ($list.Count -eq 0) { continue }
    $rows = @($list | ForEach-Object {
            $values = @($_.Id, $_.Function, $_.Viewpoint, $_.Kind, $_.Content, $_.Steps, $_.InputValue, $_.Expected, '', '', '', '', $_.Source)
            if ($withRequirements) { $values += $_.Requirement }
            @{ Values = $values }
        })
    $bookSheets.Add(@{ Name = $view; Columns = $columns; Rows = $rows })
    $count = { param($k) @($list | Where-Object { $_.Kind -eq $k }).Count }
    $summary.Add(@{ Values = @($view, $guide[$view], [double]$list.Count, [double](& $count '正常'), [double](& $count '異常'), [double](& $count '境界')) })
}
$summarySheet = @{ Name = '一覧'; Columns = @(@{ Header = 'シート'; Width = 18 }, @{ Header = '確かめること'; Width = 70 }, @{ Header = 'ケース'; Width = 8 }, @{ Header = '正常'; Width = 8 }, @{ Header = '異常'; Width = 8 }, @{ Header = '境界'; Width = 8 }); Rows = $summary.ToArray() }
if ($findings.Count -gt 0) {
    $bookSheets.Add(@{ Name = '設計書で確かめること'; Columns = @(@{ Header = '種類'; Width = 14 }, @{ Header = '対象'; Width = 30 }, @{ Header = '内容'; Width = 80 }, @{ Header = '設計書'; Width = 44 }); Rows = @($findings | ForEach-Object { @{ Values = @($_.Kind, $_.Subject, $_.Text, $_.Place) } }) })
}
Export-Workbook -FilePath $OutXlsx -Sheets (@($summarySheet) + $bookSheets.ToArray())

$cases
Write-Host ('結合テスト仕様書の下書きを作りました: {0} ケース（{1}）→ {2}' -f $cases.Count, (@($summary | ForEach-Object { '{0} {1}' -f $_.Values[0], $_.Values[2] }) -join '・'), $OutXlsx)
if ($findings.Count -gt 0) { Write-Host ('設計書で確かめること: {0} 件（「設計書で確かめること」のシート）' -f $findings.Count) }
if (@($cases | Where-Object { $_.Viewpoint -eq 'データのつながり' }).Count -gt 300) { Write-Host 'データのつながりのケースが多いので、大事なものを選ぶか、-Target で画面や IF を絞って作ってください。' }
Write-Host '下書きです。「書き足す」と書いてあるところと、業務に固有のケースを足してから使ってください。'

# .SYNOPSIS
#     画面設計書・IF 定義書・帳票設計書・バッチ設計書から、結合テスト仕様書の下書きを作ります（Excel 不要）。
#
# .DESCRIPTION
#     画面の遷移先・使用テーブル・IF の項目から、画面や IF のつながりを確かめるケースを Excel に書き出します。1 つの画面の入力項目を確かめるケースは、New-TestSpecDraft.ps1 で作ります。
#
#       ・画面遷移: イベント定義の遷移先と、画面概要・画面一覧の遷移の表（引き渡し項目・備考の条件）から、1 つの遷移に 1 件
#       ・業務の流れ: 入口の画面から、テーブルを登録・更新・削除するイベントまで通すケース
#       ・データのつながり: 使用テーブルの C・U・D（登録・更新・削除）と R（参照）をつなげ、「受注登録で登録した受注が、受注一覧と出荷指示データに出る」を確かめるケース
#       ・同時の操作: 「他のユーザーにより更新されています」のようなメッセージを出すイベントに、2 人が同時に更新するケース
#       ・IF: 正常・抽出条件に合わないデータ・0 件・最大の桁数・任意の項目が空・編集形式・後処理・エラー（受信の IF は、必須の空・桁数超え・違う形の値・2 回の受信も）
#
#     列は New-TestSpecDraft.ps1 と同じ（テストID・機能・観点・区分・確認内容・手順・入力値・期待結果・予定日・実施日・結果・障害番号・設計書・要件ID）です。
#     設計書に書かれていない動き（IF の 0 件のときなど）は、「書き足す」と書きます。
#     「設計書で確かめること」のシートに、遷移先の無い画面・登録する画面の無いテーブル・0 件やエラーのときの動きの無い IF などを書きます。
#
# .PARAMETER DesignPath
#     画面設計書・画面一覧・テーブル定義書・メッセージ一覧・IF 定義書・帳票設計書・バッチ設計書のファイルかフォルダ。
#     同じ文書の古い版・ツールが書き出したファイル・書き換える前のファイル（-BackupDir）と、非表示のシート・雛形のシートは読みません（読まなかったものは警告で知らせます）。
#
# .PARAMETER OutXlsx
#     書き出す結合テスト仕様書の下書き（.xlsx）。同じ名前のファイルがあるときは -Force を付けたときだけ上書きします。
#
# .PARAMETER Target
#     この画面・帳票・バッチ・IF に関係するケースだけを作ります（ID。ワイルドカード可・複数可。例: SCR002, IF*）。既定はすべて。合う ID が無ければ警告します（どれも合わなければエラー）。
#
# .PARAMETER Force
#     -OutXlsx のファイルがあっても上書きします。
#
# .PARAMETER NoRecurse
#     フォルダを指定したとき、サブフォルダを見ません。
#
# .PARAMETER NoExcel
#     Excel を起動しません（.xls / .xlsb は読めません）。
#
# .EXAMPLE
#     .\New-IntegrationTestDraft.ps1 D:\設計書 -OutXlsx D:\テスト\IT_テスト仕様書_下書き.xlsx
#
# .EXAMPLE
#     # 受注登録の画面と、すべての IF に関係するケースだけ
#     .\New-IntegrationTestDraft.ps1 D:\設計書 -Target SCR002, IF* -OutXlsx D:\テスト\IT_受注登録.xlsx
#
# .NOTES
#     要件: PowerShell 5.1 以降。Excel は不要です。同じフォルダに Search-Excel.ps1 と ExcelTools.psm1、ddl フォルダに テーブル定義書の見出し.csv が必要です。
