[CmdletBinding(SupportsShouldProcess = $true, DefaultParameterSetName = 'Find')]
param(
    [Parameter(Position = 0, ParameterSetName = 'Find')]
    [string[]] $Path = @('.'),

    [Parameter(ParameterSetName = 'Find')]
    [string] $Glossary,

    [Parameter(ParameterSetName = 'Find')]
    [switch] $NoAuto,

    [Parameter(ParameterSetName = 'Find')]
    [ValidateSet('Value', 'Comment', 'Shape', 'SheetName')]
    [string[]] $Target = @('Value', 'Comment', 'Shape'),

    [Parameter(ParameterSetName = 'Find')]
    [switch] $NoRecurse,

    [Parameter(ParameterSetName = 'Find')]
    [switch] $IncludeWord,

    [Parameter(ParameterSetName = 'Find')]
    [switch] $NoExcel,

    [Parameter(ParameterSetName = 'Find')]
    [string] $OutCsv,

    [Parameter(Mandatory = $true, ParameterSetName = 'Apply')]
    [string] $Plan,

    [Parameter(ParameterSetName = 'Apply')]
    [string] $BackupDir,

    [Parameter(ParameterSetName = 'Apply')]
    [switch] $Force,

    [string] $OutXlsx
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
$searchScript = Join-Path $PSScriptRoot 'Search-Excel.ps1'

foreach ($name in @('OutCsv', 'OutXlsx', 'Plan')) {
    $v = Get-Variable -Name $name -ValueOnly
    if ($v) { Set-Variable -Name $name -Value $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($v) -WhatIf:$false }
}
if ($OutXlsx -and [System.IO.Path]::GetExtension($OutXlsx) -ne '.xlsx') { throw "-OutXlsx の拡張子は .xlsx にしてください: $OutXlsx" }
if ($NoAuto -and -not $Glossary) { throw '-NoAuto を付ける場合は、用語集（-Glossary）を指定してください。' }

Update-TypeData -TypeName 'ExcelTerms.Variant' -DefaultDisplayPropertySet Preferred, Variant, Count, PreferredCount, Kind -Force -WhatIf:$false -Confirm:$false

$nfkc = [System.Text.NormalizationForm]::FormKC
# 自動で見つける語: カタカナ（半角カタカナを含む）の語と、英字を含む英数字の語。
# 置換リスト（-OutCsv）では、前後にこの文字（カタカナは全角・半角とも）が続かない箇所だけを置換する
$kanaChars = '[ァ-ヴーｦ-ﾟ]'
$alnumChars = '[A-Za-z0-9Ａ-Ｚａ-ｚ０-９]'
$kanaRx = New-Object System.Text.RegularExpressions.Regex('[ァ-ヴー]+|[ｦ-ﾟ]+')
$alnumRx = New-Object System.Text.RegularExpressions.Regex($alnumChars + '+')
# 「データ・ベース」のように「・」でつながった語（前後にさらに続くものは、全部で 1 つとみる）
$dottedRx = New-Object System.Text.RegularExpressions.Regex('(?<![ァ-ヴー・])[ァ-ヴー]+(?:・[ァ-ヴー]+)+(?![ァ-ヴー・])|(?<![ｦ-ﾟ･])[ｦ-ﾟ]+(?:･[ｦ-ﾟ]+)+(?![ｦ-ﾟ･])')
# 大文字・小文字の違いは、日本語の文の中の語だけを比べる。表の物理名（REMARKS）・ファイルの名前・URL・式・日付の書式など、
# 大文字・小文字に意味のあるものを数えないように、日本語の無いセルの語と、記号とつながった語は見ない
$caseHead = '(?<![A-Za-z0-9Ａ-Ｚａ-ｚ０-９_.\-/\\:@#$%&~^|=+<>{}\[\]"''`])'
$caseTail = '(?![A-Za-z0-9Ａ-Ｚａ-ｚ０-９_\-/\\:@#$%&~^|=+<>{}\[\]"''`]|\.[A-Za-z0-9]|\([A-Za-z0-9)"''])'
$inJapanese = '(?:(?<=[ぁ-ゖァ-ヴ一-龥々][\s\S]*)|(?=[\s\S]*[ぁ-ゖァ-ヴ一-龥々]))'
$caseRx = New-Object System.Text.RegularExpressions.Regex($caseHead + '(?:[A-Za-z]{2,}|[Ａ-Ｚａ-ｚ]{2,})' + $caseTail)
$japaneseRx = New-Object System.Text.RegularExpressions.Regex('[ぁ-ゖァ-ヴ一-龥々]')
# 日付の書式（yyyyMMdd・HHmm）と、同じ字の並び（xx・AA）
$notWordRx = New-Object System.Text.RegularExpressions.Regex('^(?:(.)\1+|y{2,4}(?:m{1,2})?(?:d{1,2})?(?:h{1,2})?(?:m{1,2})?(?:s{1,3})?|mmdd|hhmm(?:ss)?)$', 'IgnoreCase')

# ---- 自動で調べる言葉の一覧（送り仮名・漢字とかな）

$tailChars = '[一-龥々ァ-ヴーA-Za-z]'   # 送り仮名の語の後ろに続いて、1 つの語になる文字（申込＋番号、申し込み＋フォーム）
# 送り仮名の語のすぐ後ろが、助詞・「する」など（名詞として使っている）。「申し込みます」「取り消した」のような動詞は、語の形が違うので数えない
$nounNext = '(?:(?![ぁ-ゖ一-龥々ァ-ヴーA-Za-z])|(?=[をはのでとへ]|が(?![なれ])|に(?!く)|も(?!う)|や(?!す)|から|まで|また|より|など|なし|ごと|だけ|くださ{0}))'
$listForms = New-Object System.Collections.Hashtable([System.StringComparer]::Ordinal)   # 書き方 → @{ Row; Kind; Pattern（後ろに語が続かないときの正規表現） }
$listKinds = @('送り仮名', '漢字とかな')
$listFile = Join-Path $PSScriptRoot 'term-lists/自動で調べる言葉.csv'
if ((-not $NoAuto) -and (Test-Path -LiteralPath $listFile)) {
    $rowNo = 0
    foreach ($row in @(Read-TextFile $listFile | ConvertFrom-Csv)) {
        $rowNo++
        $kind = ([string]$row.'種類').Trim()
        if ($listKinds -notcontains $kind) { continue }
        $before = @(([string]$row.'前に付くと別の語') -split '/' | Where-Object { $_ } | ForEach-Object { [regex]::Escape($_) })
        $after = @(([string]$row.'続くと別の語') -split '/' | Where-Object { $_ } | ForEach-Object { [regex]::Escape($_) })
        $forms = @(([string]$row.'書き方') -split '/' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        foreach ($x in $forms) {
            $p = [regex]::Escape($x)
            if ($kind -eq '送り仮名') {
                if ($x -match '[ぁ-ゖ]$') { $p += '(?![、，,])' + ($nounNext -f '|さ[れせ]|す[るれ]|し(?=[たてまなよ])') }   # 「データを取り込み、」は動詞
                elseif (@($forms | Where-Object { $_ -match 'し$' }).Count -gt 0) { $p += $nounNext -f '' }                    # 「取消した」は「取り消した」と読むので数えない
                else { $p += $nounNext -f '|さ[れせ]|す[るれ]|し(?=[たてまなよ])' }
            }
            else {
                if ($before.Count -gt 0) { $p = '(?<!' + ($before -join '|') + ')' + $p }
                if ($after.Count -gt 0) { $p += '(?!' + ($after -join '|') + ')' }
            }
            $listForms[$x] = @{ Row = $rowNo; Kind = $kind; Pattern = $p }
        }
    }
}
$listRx = @{}
foreach ($kind in $listKinds) {
    # 長い書き方から並べる。先に最初の文字だけを見て、ほとんどの場所を速く飛ばす
    $forms = @($listForms.Keys | Where-Object { $listForms[$_].Kind -eq $kind } | Sort-Object @{ e = { $_.Length }; Descending = $true }, @{ e = { $_ } } -CaseSensitive)
    if ($forms.Count -eq 0) { continue }
    $heads = @($forms | ForEach-Object { $_.Substring(0, 1) } | Select-Object -Unique) -join ''
    $alternatives = @($forms | ForEach-Object {
            if ($kind -eq '送り仮名') { '(?:{0}(?={1})|{2})' -f [regex]::Escape($_), $tailChars, $listForms[$_].Pattern } else { $listForms[$_].Pattern }
        })
    $listRx[$kind] = New-Object System.Text.RegularExpressions.Regex(('(?=[{0}])(?:{1})' -f $heads, ($alternatives -join '|')))
}
$tailRx = New-Object System.Text.RegularExpressions.Regex('\G' + $tailChars + '+')

function Get-WordPattern {
    #     表記（Form）を探す正規表現。自動で見つけた揺れは、見つけたときと同じ語の単位（「モニタリング」の「モニタ」は探さない）
    param([string] $Form, [string] $Kind)
    $word = [regex]::Escape($Form)
    if ($Kind -eq '用語集') { return $word }
    if ($listKinds -contains $Kind) {
        if ($listForms.ContainsKey($Form)) { return $listForms[$Form].Pattern }
        return '{0}(?!{1})' -f $word, $tailChars
    }
    if ($Kind -eq '大文字・小文字') { return $caseHead + $word + $caseTail + $inJapanese }
    $chars = $kanaChars
    if ($alnumRx.IsMatch($Form)) { $chars = $alnumChars }
    elseif ($Form -match '[・･]') { $chars = '[ァ-ヴーｦ-ﾟ・･]' }
    return '(?<!{0}){1}(?!{0})' -f $chars, $word
}

function Get-KanaKey {
    #     カタカナの語を、書き方の違い（長音・小さい字・ヴ・エイとエー・イヤとイア・「・」）を無くした形にする。2 文字より短ければ空
    param([string] $Word)
    $text = $Word.Normalize($nfkc).Replace('・', '')
    $plain = $text.Replace('ー', '')
    if ($plain.Length -lt 2) { return '' }
    # 短い語は、語の途中の長音で別の語になる（パス／パース、プル／プール）ので、終わりの長音だけを無くす
    if ($plain.Length -eq 2) { return $text.TrimEnd('ー') }
    $text = $text.Replace('ヴァ', 'バ').Replace('ヴィ', 'ビ').Replace('ヴェ', 'ベ').Replace('ヴォ', 'ボ').Replace('ヴ', 'ブ')
    # 「フェース／フェイス」は同じ。ただし「テイスト（テースト）」と「テスト」は別の語なので、エ段の長音は印を残す
    $text = [regex]::Replace($text, '([エケセテネヘメレゲゼデベペェ])[イー]', '$1:')
    foreach ($pair in 'ァア', 'ィイ', 'ゥウ', 'ェエ', 'ォオ', 'ッツ', 'ャヤ', 'ュユ', 'ョヨ', 'ヮワ') { $text = $text.Replace($pair[0], $pair[1]) }
    return [regex]::Replace($text, '([イキシチニヒミリギジヂビピ])ヤ', '$1ア').Replace('ー', '')
}

# 表記は大文字・小文字を区別する
function New-OrdinalTable { return , (New-Object System.Collections.Hashtable([System.StringComparer]::Ordinal)) }

# ================================================================ 2 回目: 選んだとおりに書き換える


if ($PSCmdlet.ParameterSetName -eq 'Apply') {
    if (-not (Test-Path -LiteralPath $Plan -PathType Leaf)) { throw "表記ゆれの一覧（-Plan）が見つかりません: $Plan" }
    if ($OutXlsx -and [string]::Equals($OutXlsx, $Plan, [System.StringComparison]::OrdinalIgnoreCase)) { throw '-OutXlsx には、-Plan と違うファイルを指定してください。' }
    $sheets = Read-FilledBook $Plan '表記ゆれの一覧'
    $readSheet = {
        param([string] $Name, [string[]] $Headers)
        if (-not $sheets.ContainsKey($Name) -or -not $sheets[$Name].ContainsKey(1)) { throw "表記ゆれの一覧ではないようです（「$Name」のシートがありません）。Test-ExcelTerms.ps1 -OutXlsx（画面では「表記ゆれを見つける」）で作った Excel を指定してください: $Plan" }
        $column = @{}
        foreach ($c in $sheets[$Name][1].Keys) { $column[($sheets[$Name][1][$c] -replace '（.*$', '').Trim()] = $c }
        foreach ($x in $Headers) { if (-not $column.ContainsKey($x)) { throw "「$Name」のシートに「$x」の列がありません。もう一度「表記ゆれを見つける」を実行して、作り直してください: $Plan" } }
        foreach ($n in $sheets[$Name].Keys) {
            if ($n -eq 1) { continue }
            $o = @{ Row = $n }
            foreach ($x in $Headers) { $o[$x] = [string]$sheets[$Name][$n][$column[$x]] }
            if ($o['揺れ'] -or $o['フルパス']) { $o }
        }
    }
    $terms = @(& $readSheet '表記ゆれ' @('揺れ', '直す', 'そろえる表記', '種類', '推奨', '推奨の件数'))
    $places = @(& $readSheet '出現箇所' @('揺れ', '直す', '推奨', 'ファイル', '場所', '種類', 'フルパス'))
    $books = @(& $readSheet '調べたファイル' @('ファイル', 'フルパス'))
    if ($terms.Count -eq 0) { Write-Host '表記ゆれがないので、直す所はありません'; return }

    # ---- 選んだ内容を確かめる（まだ何も書き換えない）
    $errors = New-Object System.Collections.Generic.List[string]
    $isYes = {
        param([string] $Text, [string] $Sheet, [int] $Row)
        $t = $Text.Trim()
        if ($t -match '^[○〇◯oOｏＯ]$') { return $true }
        if (-not $t -or $t -match '^[×✕✖xXｘＸ\-ー－]$') { return $false }
        $errors.Add(('「{0}」の {1} 行目: 「直す」は、○ か × にしてください（いまは「{2}」）' -f $Sheet, $Row, $t))
        return $false
    }
    $groups = New-OrdinalTable   # 推奨 → @{ Forms = 揺れ → そろえる表記（$null: 変えない）; Kinds = 揺れ → 種類; To }
    $order = New-Object System.Collections.Generic.List[string]
    foreach ($r in $terms) {
        $pf = $r['推奨']
        if (-not $groups.ContainsKey($pf)) { $groups[$pf] = @{ Preferred = $pf; Forms = (New-OrdinalTable); Kinds = (New-OrdinalTable); To = $null; Count = $r['推奨の件数']; Swap = $false }; $order.Add($pf) }
        $g = $groups[$pf]
        $g.Kinds[$r['揺れ']] = $r['種類'].Trim()
        $g.Forms[$r['揺れ']] = $null
        if (-not (& $isYes $r['直す'] '表記ゆれ' $r.Row)) { continue }
        $to = $r['そろえる表記'].Trim()
        if (-not $to) { $errors.Add(('「表記ゆれ」の {0} 行目: 「{1}」の「そろえる表記」が空欄です。変えないときは、「直す」を × にしてください' -f $r.Row, $r['揺れ'])); continue }
        if ($to.Contains('↵') -or $to.Contains("`n")) { $errors.Add(('「表記ゆれ」の {0} 行目: 「そろえる表記」に改行があります' -f $r.Row)); continue }
        if ($null -ne $g.To -and $g.To -cne $to) { $errors.Add(('「表記ゆれ」の {0} 行目: 「{1}」にそろえる行と「{2}」にそろえる行があります。推奨が「{3}」の行は、同じ表記にしてください' -f $r.Row, $g.To, $to, $pf)); continue }
        $g.To = $to
        $g.Forms[$r['揺れ']] = $to
    }
    if ($errors.Count -gt 0) { throw ("一覧に直すところがあります。まだ何も書き換えていません: {0}`n{1}" -f $Plan, ($errors -join "`n")) }

    # 場所ごとの「直す」（同じ場所に同じ揺れが 2 つ以上あれば、出てきた順に合わせる）
    $chosen = New-OrdinalTable
    $kept = 0
    foreach ($p in $places) {
        $yes = & $isYes $p['直す'] '出現箇所' $p.Row
        $key = $p['フルパス'] + "`n" + $p['場所'] + "`n" + $p['種類'] + "`n" + $p['揺れ'] + "`n" + $p['推奨']
        if (-not $chosen.ContainsKey($key)) { $chosen[$key] = New-Object System.Collections.Generic.List[bool] }
        $chosen[$key].Add($yes)
        $g = $groups[$p['推奨']]
        if (-not $yes -and $g -and $g.Forms[$p['揺れ']] -and $g.Forms[$p['揺れ']] -cne $p['揺れ']) { $kept++ }
    }
    if ($errors.Count -gt 0) { throw ("一覧に直すところがあります。まだ何も書き換えていません: {0}`n{1}" -f $Plan, ($errors -join "`n")) }

    # ---- 変える表記を探す正規表現。長い表記から並べ、長い表記の一部（「ユーザー」の中の「ユーザ」）は別の表記とみなす
    $active = New-Object System.Collections.Generic.List[object]
    foreach ($pf in $order) {
        $g = $groups[$pf]
        if ($null -eq $g.To) { continue }
        # 「そろえる表記」を推奨から変えたときは、推奨の表記も変える
        $g.Swap = $g.To -cne $pf
        # 推奨の表記の探し方。用語集の語はどこでも、大文字・小文字と一覧の言葉は、見つけたときと同じ所だけ
        $g.Kinds[$pf] = @(@('用語集', '大文字・小文字', '送り仮名', '漢字とかな') | Where-Object { @($g.Kinds.Values) -contains $_ })[0]
        $forms = @(@($g.Forms.Keys) + $pf | Sort-Object @{ e = { $_.Length }; Descending = $true }, @{ e = { $_ } } -CaseSensitive)
        $changing = @($forms | Where-Object { ($_ -ceq $pf -and $g.Swap) -or ($g.Forms[$_] -and $g.Forms[$_] -cne $_) })
        if ($changing.Count -eq 0) { continue }
        # 一覧に無い表記にそろえるときは、もうその表記になっている所（「申込」→「申込み」のときの、いまの「申込み」）の中を変えない
        $patterns = @($forms | ForEach-Object { @{ Text = $_; Pattern = (Get-WordPattern $_ $g.Kinds[$_]) } })
        if ($forms -cnotcontains $g.To) { $patterns = @(@($patterns) + @{ Text = $g.To; Pattern = [regex]::Escape($g.To) } | Sort-Object @{ e = { $_.Text.Length }; Descending = $true }) }
        $g.Rx = New-Object System.Text.RegularExpressions.Regex((@($patterns | ForEach-Object { $_.Pattern }) -join '|'))
        $g.Any = @($changing | ForEach-Object { Get-WordPattern $_ $g.Kinds[$_] }) -join '|'
        if ($g.Swap) { Write-Host ('「{0}」にそろえるので、いま「{1}」と書いてある所（{2} か所）も変えます' -f $g.To, $pf, $g.Count) }
        $active.Add($g)
    }
    if ($active.Count -eq 0) { Write-Host '「直す」が ○ の行が無いので、何も変えていません'; return }

    # ---- 直すファイルを読む
    $names = @{}   # フルパス → 表示する名前
    $want = @{}
    $swap = @($active | Where-Object { $_.Swap }).Count -gt 0
    foreach ($b in $books) { $names[$b['フルパス']] = $b['ファイル']; if ($swap) { $want[$b['フルパス']] = $true } }
    foreach ($p in $places) { $names[$p['フルパス']] = $p['ファイル']; $want[$p['フルパス']] = $true }
    $missing = @($want.Keys | Where-Object { -not (Test-Path -LiteralPath $_ -PathType Leaf) } | Sort-Object)
    if ($missing.Count -gt 0) { Write-Warning ('ファイルが見つからないので、直していません（{0} 件）: {1}。調べた後に、名前や場所が変わっていないか確かめてください' -f $missing.Count, (Join-FileName @($missing | ForEach-Object { $names[$_] }))) }
    $files = @($want.Keys | Where-Object { $missing -notcontains $_ } | Sort-Object)
    if ($files.Count -eq 0) { return }
    $searchArgs = @{ Pattern = '\S'; Path = @($files | ForEach-Object { [System.Management.Automation.WildcardPattern]::Escape($_) }); Target = @('Value', 'Comment', 'Shape') }
    if (@($places | Where-Object { $_['種類'].Trim() -eq 'シート名' }).Count -gt 0) { $searchArgs.Target += 'SheetName' }
    if (@($files | Where-Object { Test-WordPath $_ }).Count -gt 0) { $searchArgs['IncludeWord'] = $true }
    $anyRx = New-Object System.Text.RegularExpressions.Regex((@($active | ForEach-Object { $_.Any }) -join '|'))
    # いまの設計書の、変えるかもしれない所。Key: 出現箇所の一覧の行と突き合わせる名前（推奨の表記は一覧に無いので $null）、Nth: その何番目か
    $nth = New-OrdinalTable
    $found = @(foreach ($h in @(& $searchScript @searchArgs 6>$null)) {
            if (-not $anyRx.IsMatch($h.Text)) { continue }
            $words = @(foreach ($g in $active) {
                    foreach ($m in $g.Rx.Matches($h.Text)) {
                        if (-not $g.Forms.ContainsKey($m.Value) -and $m.Value -cne $g.Preferred) { continue }
                        if ($m.Value -ceq $g.Preferred) {
                            if ($g.Swap) { [pscustomobject]@{ Index = $m.Index; Length = $m.Length; New = $g.To; Key = $null; Nth = 0 } }
                            continue
                        }
                        $key = $h.Path + "`n" + $h.Location + "`n" + $h.Kind + "`n" + $m.Value + "`n" + $g.Preferred
                        $n = [int]$nth[$key]; $nth[$key] = $n + 1
                        if ($g.Forms[$m.Value] -and $g.Forms[$m.Value] -cne $m.Value) { [pscustomobject]@{ Index = $m.Index; Length = $m.Length; New = $g.Forms[$m.Value]; Key = $key; Nth = $n } }
                    }
                })
            if ($words.Count -gt 0) { @{ Hit = $h; Words = $words } }
        })
    $rows = New-Object System.Collections.Generic.List[object]
    $added = 0; $unclear = New-Object System.Collections.Generic.List[string]
    foreach ($f in $found) {
        $h = $f.Hit
        $spans = @(foreach ($w in $f.Words) {
                if ($null -eq $w.Key) { $w; continue }
                # 一覧に無い所（調べた後に増えた所や、行を消した所）は、変えない
                $list = $chosen[$w.Key]
                if ($null -eq $list) { $added++; continue }
                # 同じ場所の同じ語の数が変わり、○ と × が混ざっていると、どれが × の所なのか分からない
                if ($list.Count -ne $nth[$w.Key] -and $list.Contains($true) -and $list.Contains($false)) { $unclear.Add($names[$h.Path] + ' ' + $h.Location); continue }
                if ($w.Nth -ge $list.Count) { $added++; continue }
                if ($list[$w.Nth]) { $w }
            })
        if ($spans.Count -eq 0) { continue }
        $sb = New-Object System.Text.StringBuilder
        $pos = 0
        # 変わる文字だけに狭める（「申込受付」と、その中の「受付」のように重なる語を、一緒に直せるように）
        foreach ($x in $spans) {
            $old = $h.Text.Substring($x.Index, $x.Length)
            $head = 0; $tail = 0; $max = [math]::Min($old.Length, $x.New.Length)
            while ($head -lt $max -and $old[$head] -ceq $x.New[$head]) { $head++ }
            while ($tail -lt $max - $head -and $old[$old.Length - 1 - $tail] -ceq $x.New[$x.New.Length - 1 - $tail]) { $tail++ }
            $x.Index += $head; $x.Length -= $head + $tail; $x.New = $x.New.Substring($head, $x.New.Length - $head - $tail)
        }
        foreach ($x in @($spans | Sort-Object Index, @{ e = { $_.Length }; Descending = $true })) {
            if ($x.Index -lt $pos) { continue }
            [void]$sb.Append($h.Text, $pos, $x.Index - $pos).Append($x.New)
            $pos = $x.Index + $x.Length
        }
        [void]$sb.Append($h.Text, $pos, $h.Text.Length - $pos)
        $rows.Add(@($names[$h.Path], $h.Location, $h.Kind, $h.Text, $sb.ToString(), $h.Name, $h.Path))
    }
    if ($kept -gt 0) { Write-Host ('「出現箇所」で × にした {0} か所は、そのままにします' -f $kept) }
    if ($added -gt 0) { Write-Warning ('一覧に無い所が {0} か所あります（調べた後に増えた所や、行を消した所）。そのままにします。直すときは、もう一度「表記ゆれを見つける」を実行してください' -f $added) }
    if ($unclear.Count -gt 0) {
        $where = @($unclear | Select-Object -Unique)
        Write-Warning ('同じ場所にある語の数が、調べた後に変わっています。どれを × にしたのか分からないので、直していません（{0} か所）: {1}。もう一度「表記ゆれを見つける」を実行してください' -f $where.Count, (Join-FileName $where))
    }
    if ($rows.Count -eq 0) { Write-Host '直す所がありませんでした（もう直してあるようです）'; return }

    $options = @{ WhatIf = [bool]$WhatIfPreference; Force = [bool]$Force }
    if ($BackupDir) { $options['BackupDir'] = $BackupDir }
    if ($OutXlsx) { $options['OutXlsx'] = $OutXlsx }
    $results = New-Object System.Collections.Generic.List[object]
    Invoke-WrittenReplace $rows $options $Plan ([ordered]@{ '検索した後に' = '調べた後に'; 'もう一度検索してください' = 'もう一度「表記ゆれを見つける」を実行してください' }) { param($a) & (Join-Path $PSScriptRoot 'Replace-Excel.ps1') @a } | ForEach-Object { $results.Add($_); $_ }
    $done = @($results | Where-Object { @('置換', '置換予定') -contains $_.Result -and $_.Kind -ne 'リンク' -and $_.Kind -ne 'プロパティ' })
    if ($done.Count -gt 0) {
        $verb = '表記をそろえました'
        if ($done[0].Result -eq '置換予定') { $verb = '表記をそろえる予定です（まだ書き換えていません）' }
        Write-Host ('{0}: {1} か所' -f $verb, $done.Count)
    }
    return
}

# ================================================================ 1 回目: 表記ゆれを見つける


# ---------------------------------------------------------------- 用語集


$entries = New-Object System.Collections.Generic.List[object]
if ($Glossary) {
    $Glossary = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Glossary)
    if (-not (Test-Path -LiteralPath $Glossary)) { throw "用語集が見つかりません: $Glossary" }
    foreach ($row in @(Read-TextFile $Glossary | ConvertFrom-Csv)) {
        $names = @($row.PSObject.Properties | ForEach-Object { $_.Name })
        if ($names -notcontains '正しい表記' -or $names -notcontains '揺れ') { throw "用語集には「正しい表記」「揺れ」の列が必要です: $Glossary" }
        $preferred = ([string]$row.'正しい表記').Trim()
        if (-not $preferred) { continue }
        $variants = @(([string]$row.'揺れ') -split '[/／、,|]' | ForEach-Object { $_.Trim() } | Where-Object { $_ -and $_ -cne $preferred })
        if ($variants.Count -eq 0) { continue }
        $entries.Add([pscustomobject]@{
            Preferred = $preferred
            Variants  = $variants
            # 揺れの一致のうち、正しい表記の一部になっている箇所は数えない（「ユーザ」が「ユーザー」の中にある場合など）
            Protect   = New-Object System.Text.RegularExpressions.Regex([regex]::Escape($preferred))
            Rx        = New-Object System.Text.RegularExpressions.Regex((@($variants | Sort-Object Length -Descending | ForEach-Object { [regex]::Escape($_) }) -join '|'))
        })
    }
}

# ---------------------------------------------------------------- 文字を集める


$targetPlace = Get-ConditionPlace $Path   # 調べる場所（「条件」のシートに書く）
$searchArgs = @{ Pattern = '\S'; Path = $Path; Target = $Target }
if ($NoRecurse) { $searchArgs['NoRecurse'] = $true }
if ($NoExcel) { $searchArgs['NoExcel'] = $true }
if ($IncludeWord) { $searchArgs['IncludeWord'] = $true }
$hits = @(& $searchScript @searchArgs 6>$null | Where-Object { -not ($OutXlsx -and [string]::Equals($_.Path, $OutXlsx, [System.StringComparison]::OrdinalIgnoreCase)) })
$fileCount = @($hits | ForEach-Object { $_.Path } | Sort-Object -Unique).Count
# フォルダの中の、調べない文書（Search-Excel.ps1 の知らせは表示していないので、ここで知らせる）
$skippedFiles = @{}
foreach ($p in $Path) {
    foreach ($item in @(Get-PathItem $p | Where-Object { $_.PSIsContainer })) {
        foreach ($f in (Get-FolderFile $item.FullName -NoRecurse:$NoRecurse 3>$null)) {
            if ($IncludeWord -and @('.docx', '.docm', '.doc') -contains $f.Extension) { continue }
            Add-SkippedFile $skippedFiles $f $f.FullName.Substring($item.FullName.TrimEnd('\', '/').Length).TrimStart('\', '/')
        }
    }
}

# 表記 → 出現箇所の一覧（用語集と自動の検出で別々に数える）
$glossaryOcc = New-OrdinalTable
$autoOcc = New-OrdinalTable
$addOccurrence = {
    param($Table, [string] $Form, $Hit)
    if (-not $Table.ContainsKey($Form)) { $Table[$Form] = New-Object System.Collections.Generic.List[object] }
    $Table[$Form].Add($Hit)
}
$caseOcc = New-OrdinalTable     # 日本語の文の中の英字の語（大文字・小文字の違いを比べる）
$caseScore = New-OrdinalTable   # その件数（全角で書いた所も、半角にした形で数える）
$listOcc = New-OrdinalTable     # 自動で調べる言葉（送り仮名・漢字とかな）
$listScore = New-OrdinalTable   # その件数。「申込番号」「申込日」は、まとめて「申込|」（後ろに語が続く「申込」）で数える
$caseGroups = @{}               # 小文字にした語 → 見つかった表記（半角にした形）
$listGroups = New-OrdinalTable  # 言葉の行の番号（送り仮名は、後ろに続く語も）→ 見つかった表記
# 用語集にある言葉は、用語集のとおりにする
$glossaryWords = New-OrdinalTable
foreach ($e in $entries) { foreach ($x in @($e.Preferred) + @($e.Variants)) { $glossaryWords[$x] = $true } }
$glossaryRows = @{}
foreach ($x in $listForms.Keys) { if ($glossaryWords.ContainsKey($x)) { $glossaryRows[$listForms[$x].Row] = $true } }
$glossaryHits = @{}            # 用語集の行の番号 → 見つかった揺れの表記
$autoGroups = New-OrdinalTable  # 正規化した語 → 見つかった表記
foreach ($h in $hits) {
    $text = $h.Text
    $preferredAt = $null  # 正しい表記 → この文字の中の一致（Found）と、数えた揺れの一致（Variants）。正しい表記があるときだけ作る
    for ($ei = 0; $ei -lt $entries.Count; $ei++) {
        $e = $entries[$ei]
        $protected = @($e.Protect.Matches($text))
        if ($protected.Count -gt 0) {
            if ($null -eq $preferredAt) { $preferredAt = New-OrdinalTable }
            if (-not $preferredAt.ContainsKey($e.Preferred)) { $preferredAt[$e.Preferred] = @{ Found = $protected; Variants = New-Object System.Collections.Generic.List[object] } }
        }
        foreach ($m in $e.Rx.Matches($text)) {
            $inside = $false
            foreach ($p in $protected) { if ($m.Index -ge $p.Index -and $m.Index + $m.Length -le $p.Index + $p.Length) { $inside = $true; break } }
            if ($inside) { continue }
            & $addOccurrence $glossaryOcc $m.Value $h
            if ($protected.Count -gt 0) { $preferredAt[$e.Preferred].Variants.Add($m) }
            if (-not $glossaryHits.ContainsKey($ei)) { $glossaryHits[$ei] = New-OrdinalTable }
            $glossaryHits[$ei][$m.Value] = $true
        }
    }
    # 正しい表記は、同じ正しい表記の行が複数あっても 1 回だけ数える。数えた揺れの一部になっている箇所
    # （正しい表記「サーバ」・揺れ「サーバー」のときの、「サーバー」の中の「サーバ」）は数えない
    if ($null -ne $preferredAt) {
        foreach ($pf in $preferredAt.Keys) {
            foreach ($p in $preferredAt[$pf].Found) {
                $inside = $false
                foreach ($m in $preferredAt[$pf].Variants) { if ($p.Index -ge $m.Index -and $p.Index + $p.Length -le $m.Index + $m.Length) { $inside = $true; break } }
                if (-not $inside) { & $addOccurrence $glossaryOcc $pf $h }
            }
        }
    }
    if ($NoAuto) { continue }
    # カタカナの語は、書き方の違いを無くした形でまとめる
    foreach ($m in @($kanaRx.Matches($text)) + @($dottedRx.Matches($text))) {
        $key = Get-KanaKey $m.Value
        if (-not $key) { continue }
        $key = 'カナ:' + $key
        & $addOccurrence $autoOcc $m.Value $h
        if (-not $autoGroups.ContainsKey($key)) { $autoGroups[$key] = New-OrdinalTable }
        $autoGroups[$key][$m.Value] = $true
    }
    # 英字を含む英数字の語は、全角・半角の違いを無視した形でまとめる（大文字・小文字は区別する）
    foreach ($m in $alnumRx.Matches($text)) {
        $n = $m.Value.Normalize($nfkc)
        if ($n.Length -lt 2 -or $n -notmatch '[A-Za-z]') { continue }
        $key = '英数:' + $n
        & $addOccurrence $autoOcc $m.Value $h
        if (-not $autoGroups.ContainsKey($key)) { $autoGroups[$key] = New-OrdinalTable }
        $autoGroups[$key][$m.Value] = $true
    }
    if (-not $japaneseRx.IsMatch($text)) { continue }
    foreach ($m in $caseRx.Matches($text)) {
        $n = $m.Value.Normalize($nfkc)
        if ($notWordRx.IsMatch($n)) { continue }
        $caseScore[$n] = [int]$caseScore[$n] + 1
        if ($n -ceq $m.Value) { & $addOccurrence $caseOcc $n $h }   # 全角の語は、全角・半角の違いとして出す
        $key = $n.ToLowerInvariant()
        if (-not $caseGroups.ContainsKey($key)) { $caseGroups[$key] = New-OrdinalTable }
        $caseGroups[$key][$n] = $true
    }
    foreach ($kind in $listRx.Keys) {
        foreach ($m in $listRx[$kind].Matches($text)) {
            $row = $listForms[$m.Value].Row
            if ($glossaryRows.ContainsKey($row)) { continue }
            $form = $m.Value; $key = [string]$row; $tail = ''
            if ($kind -eq '送り仮名') { $tail = $tailRx.Match($text, $m.Index + $m.Length).Value; $form += $tail; $key += '|' + $tail }
            $base = $m.Value + $(if ($tail) { '|' })
            $listScore[$base] = [int]$listScore[$base] + 1
            & $addOccurrence $listOcc $form $h
            if (-not $listGroups.ContainsKey($key)) { $listGroups[$key] = @{ Kind = $kind; Forms = (New-OrdinalTable) } }
            $listGroups[$key].Forms[$form] = $base
        }
    }
}

# ---------------------------------------------------------------- 結果


$results = New-Object System.Collections.Generic.List[object]
$count = { param($Table, $f) if ($Table.ContainsKey($f)) { $Table[$f].Count } else { 0 } }
$newResult = {
    param($Table, [string] $Preferred, [string] $Variant, [string] $Kind, [string] $Note)
    $list = $Table[$Variant]
    $examples = @($list | Select-Object -First 3 | ForEach-Object { '{0} {1}' -f $_.File, $_.Location }) -join '、'
    $r = [pscustomobject]@{
        Preferred = $Preferred; Variant = $Variant; Count = $list.Count; PreferredCount = (& $count $Table $Preferred)
        Kind = $Kind; Note = $Note; Files = @($list | ForEach-Object { $_.Path } | Sort-Object -Unique).Count; Examples = $examples; Occurrences = $list.ToArray()
    }
    $r.PSObject.TypeNames.Insert(0, 'ExcelTerms.Variant')
    $results.Add($r)
}

$reported = New-OrdinalTable
$glossaryPreferred = New-OrdinalTable
foreach ($e in $entries) { $glossaryPreferred[$e.Preferred] = $true }
$verbEnd = '[うくぐすつぬぶむる]$'
$negativeRx = New-Object System.Text.RegularExpressions.Regex('(?:[な無](?:い|かった|く|し)|ません|ず)$')
for ($ei = 0; $ei -lt $entries.Count; $ei++) {
    if (-not $glossaryHits.ContainsKey($ei)) { continue }
    $pf = $entries[$ei].Preferred
    foreach ($v in $glossaryHits[$ei].Keys) {
        # 用語集の「できる ← 出来ない」「いただく ← 頂き」のような行。そのまま直すと、意味が逆になったり、文が壊れたりする
        $note = ''
        if ($negativeRx.IsMatch($v) -ne $negativeRx.IsMatch($pf)) { $note = '打ち消し（ない・ません）の有無が違うので、直すと意味が逆になることがあります' }
        elseif ($v -match '[ぁ-ゖ]$' -and $pf -match '[ぁ-ゖ]$' -and $v[$v.Length - 1] -cne $pf[$pf.Length - 1] -and ($v -match $verbEnd -or $pf -match $verbEnd)) { $note = '語の終わりが違うので、直すと文がつながらなくなることがあります' }
        & $newResult $glossaryOcc $pf $v '用語集' $note
        $reported[$v] = $true
    }
}
# 大文字・小文字の違い: 語（小文字）→ そろえる表記
$casePreferred = @{}
foreach ($key in $caseGroups.Keys) {
    $forms = @($caseGroups[$key].Keys)
    if ($forms.Count -lt 2) { continue }
    # 「orderDto」と「OrderDto」のように先頭だけが違う名前は、プログラムの別のもの（変数とクラスなど）を指す
    $camel = @($forms | Where-Object { $_ -cmatch '[a-z][A-Z]' } | ForEach-Object { $_.Substring(1) })
    if (@($camel | Select-Object -Unique).Count -lt $camel.Count) { continue }
    $preferred = @($forms | Where-Object { $glossaryPreferred.ContainsKey($_) })[0]
    # 多く使われている表記。同じ数なら、小文字だけではない表記、短い語は大文字だけ（ID）、長い語は大文字と小文字の混ざった表記（Web）
    if (-not $preferred) {
        $preferred = @($forms | Sort-Object @{ e = { $caseScore[$_] }; Descending = $true }, @{ e = { $_ -cnotmatch '[A-Z]' } }, @{ e = { ($_ -cmatch '[a-z]') -ne ($_.Length -gt 2) } }, @{ e = { $_ } } -CaseSensitive)[0]
    }
    $casePreferred[$key] = $preferred
    foreach ($f in $forms) {
        if ($f -ceq $preferred -or $reported.ContainsKey($f) -or -not $caseOcc.ContainsKey($f)) { continue }
        & $newResult $caseOcc $preferred $f '大文字・小文字' '「DATE 型」や項目の名前のように、大文字・小文字に決まりのある語かもしれません'
    }
}
# 送り仮名、漢字とかな
foreach ($key in $listGroups.Keys) {
    $bases = $listGroups[$key].Forms
    $forms = @($bases.Keys)
    if ($forms.Count -lt 2) { continue }
    # 「申込番号」と「申込日」で勧める向きが割れないように、後ろに続く語によらず、多く使われている書き方にそろえる
    $preferred = @($forms | Sort-Object @{ e = { $listScore[$bases[$_]] }; Descending = $true }, @{ e = { $listOcc[$_].Count }; Descending = $true }, @{ e = { $_.Length }; Descending = $true }, @{ e = { $_ } } -CaseSensitive)[0]
    foreach ($f in $forms) { if ($f -cne $preferred) { & $newResult $listOcc $preferred $f $listGroups[$key].Kind } }
}
foreach ($key in $autoGroups.Keys) {
    $forms = @($autoGroups[$key].Keys)
    if ($forms.Count -lt 2) { continue }
    # 推奨: 用語集の正しい表記があればそれ。無ければ、全角の英数字と半角カタカナを除いた表記のうち多く使われている表記で、
    #       同じ数なら、「・」と「ヴ」が無く、小さい字（ィ・ッ）と長音のある方。全角の英数字・半角カタカナしか無ければ、半角・全角にした表記ごとに件数を合わせて比べる
    $preferred = @($forms | Where-Object { $glossaryPreferred.ContainsKey($_) })[0]
    if (-not $preferred) {
        $scores = New-OrdinalTable
        foreach ($f in $forms) { if ($f -ceq $f.Normalize($nfkc)) { $scores[$f] = & $count $autoOcc $f } }
        if ($scores.Count -eq 0) {
            foreach ($f in $forms) { $n = $f.Normalize($nfkc); $scores[$n] = [int]$scores[$n] + (& $count $autoOcc $f) }
        }
        $preferred = @($scores.Keys | Sort-Object @{ e = { $scores[$_] }; Descending = $true }, @{ e = { $_ -match '[・ヴ]' } }, @{ e = { $_ -replace '[^ァィゥェォッャュョヮ]', '' | ForEach-Object Length }; Descending = $true }, @{ e = { $_.Length }; Descending = $true }, @{ e = { $_ } })[0]
    }
    # 全角の英字（ＷＥＢ）は、大文字・小文字もそろえた表記（Web）にする
    $isLatin = $key.StartsWith('英数:', [System.StringComparison]::Ordinal)
    if ($isLatin -and $casePreferred.ContainsKey($preferred.ToLowerInvariant())) { $preferred = $casePreferred[$preferred.ToLowerInvariant()] }
    $plain = $preferred.Normalize($nfkc)
    foreach ($f in $forms) {
        if ($f -ceq $preferred -or $reported.ContainsKey($f)) { continue }
        $half = $f.Normalize($nfkc)
        if ($isLatin -and $f -ceq $half) { continue }   # 半角の語の大文字・小文字は、上で調べた
        $kind = 'カタカナの書き方'; $note = ''
        if ($half -ceq $plain -or $isLatin) { $kind = '全角・半角' }
        elseif ($half.Replace('ー', '') -ceq $plain.Replace('ー', '')) { $kind = '長音（ー）' }
        elseif ($half.Contains('・') -ne $plain.Contains('・')) { $kind = '「・」の有無'; $note = '「ユーザー・グループ」のように、並べて書いただけの所かもしれません' }
        & $newResult $autoOcc $preferred $f $kind $note
    }
}
$sorted = @($results | Sort-Object @{ e = { [bool]$_.Note } }, @{ e = { $_.Kind -ne '用語集' } }, @{ e = { $_.Count }; Descending = $true }, Preferred, Variant -CaseSensitive)
$sorted

if ($OutCsv) {
    # Replace-Excel.ps1 -ListPath にそのまま渡せる置換リスト（UTF-8・BOM 付き。Excel で開いて直してから使える）。
    # 置換は上の行から順に行うので、長い表記から並べる（短い表記で、長い表記の一部を先に書き換えない）。
    # 自動の検出の揺れは、見つけたときと同じ語の単位で置換する正規表現の行にする（「モニタ」→「モニター」で
    # 「モニタリング」を「モニターリング」にしない）。用語集の揺れは、そのままの文字の行。
    # 確かめてから直すほうがよいもの（Note のあるもの）は入れない
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('置換前,置換後,正規表現,種類,件数,例')
    $q = { param($t) '"' + ([string]$t).Replace('"', '""') + '"' }
    foreach ($r in @($sorted | Where-Object { -not $_.Note } | Sort-Object @{ e = { $_.Variant.Length }; Descending = $true }, @{ e = { $_.Kind -ne '用語集' } }, @{ e = { $_.Count }; Descending = $true }, Preferred, Variant -CaseSensitive)) {
        $find = $r.Variant
        $isRegex = ''
        if ($r.Kind -ne '用語集') {
            $find = Get-WordPattern $r.Variant $r.Kind
            # 英数字の語は大文字・小文字の違う語（ＩＤ と ｉｄ）を別の語として見つけるので、置換でも大文字・小文字を区別する
            if ($alnumRx.IsMatch($r.Variant)) { $find = '(?-i)' + $find }
            $isRegex = '○'
        }
        $lines.Add((@((& $q $find), (& $q $r.Preferred), $isRegex, (& $q $r.Kind), $r.Count, (& $q $r.Examples)) -join ','))
    }
    [System.IO.File]::WriteAllText($OutCsv, ($lines -join "`r`n") + "`r`n", (New-Object System.Text.UTF8Encoding($true)))
}

$total = 0
foreach ($r in $sorted) { $total += $r.Count }
if ($OutXlsx) {
    $summaryRows = New-Object System.Collections.Generic.List[object]
    $detailRows = New-Object System.Collections.Generic.List[object]
    $mark = "$([char]0xFDD2)`$0$([char]0xFDD3)"   # 強調の印（Add-HitMark）
    foreach ($r in $sorted) {
        # 「文字」の列で、揺れている語を赤い太字にする
        $word = Get-WordPattern $r.Variant $r.Kind
        $summaryRows.Add(@{ Values = @($(if ($r.Note) { '×' } else { '○' }), $r.Variant, $r.Preferred, $r.Kind, $r.Count, $r.Preferred, $r.PreferredCount, $r.Files, $r.Examples, $r.Note) })
        foreach ($o in $r.Occurrences) {
            $loc = ''
            # Word の文書は開くだけ（セルの場所が無い）
            if ($o.Sheet -and $o.Cell -and -not (Test-WordPath $o.Path)) { $loc = "'{0}'!{1}" -f $o.Sheet.Replace("'", "''"), $o.Cell }
            $detailRows.Add(@{ Values = @('○', $r.Variant, $r.Preferred, $o.File, $o.Location, $o.Kind, @{ Marked = [regex]::Replace($o.Text, $word, $mark) }, $o.Path); Link = @{ Column = 4; Path = $o.Path; Location = $loc } })
        }
    }
    # 選んだとおりに直すとき（-Plan）に、「そろえる表記」を推奨から変えた語は、調べた全部のファイルを見る
    $fileRows = New-Object System.Collections.Generic.List[object]
    foreach ($g in @($hits | Group-InOrder { $_.Path })) { $fileRows.Add(@{ Values = @($g.Group[0].File, $g.Group[0].Path); Link = @{ Column = 1; Path = $g.Group[0].Path; Location = '' } }) }
    $autoKinds = 'ー の有無、全角・半角、カタカナの書き方、大文字・小文字、送り仮名、漢字とかな'
    $kinds = [ordered]@{ Value = 'セルの値'; Comment = 'コメント'; Shape = '図形やグラフの文字'; SheetName = 'シート名' }
    $conditions = [ordered]@{
        '結果' = '表記ゆれ {0} 種類（{1} か所）' -f $sorted.Count, $total
        '調べたファイル' = '{0} 件' -f $fileCount
        '調べた場所' = $targetPlace.Places
        '中のフォルダ' = $(if ($targetPlace.HasFolder) { if ($NoRecurse) { '調べていない' } else { '調べた' } })
        '用語集' = $(if ($Glossary) { $Glossary } else { '使っていない' })
        '自動で見つける揺れ' = $(if ($NoAuto) { '調べていない' } else { $autoKinds })
        '調べたところ' = @($kinds.Keys | Where-Object { $Target -contains $_ } | ForEach-Object { $kinds[$_] }) -join '、'
        'Word の文書' = $(if ($IncludeWord) { '調べた' } else { '調べていない' })
    }
    try {
        Export-Workbook -FilePath $OutXlsx -Sheets @(
            @{
                Name = '表記ゆれ'
                Columns = @(@{ Header = '直す（× なら変えない）'; Width = 12; Input = $true; Choices = @('○', '×') }, @{ Header = '揺れ'; Width = 24 }, @{ Header = 'そろえる表記（書き換えられます）'; Width = 24; Input = $true },
                    @{ Header = '種類'; Width = 12 }, @{ Header = '件数'; Width = 8 }, @{ Header = '推奨'; Width = 24 }, @{ Header = '推奨の件数'; Width = 10 }, @{ Header = 'ファイル数'; Width = 10 }, @{ Header = '例'; Width = 60 }, @{ Header = '最初から × の理由'; Width = 50 })
                Rows = $summaryRows
            },
            @{
                Name = '出現箇所'
                Columns = @(@{ Header = '直す（× なら変えない）'; Width = 12; Input = $true; Choices = @('○', '×') }, @{ Header = '揺れ'; Width = 24 }, @{ Header = '推奨'; Width = 24 }, @{ Header = 'ファイル'; Width = 36 }, @{ Header = '場所'; Width = 20 },
                    @{ Header = '種類'; Width = 8 }, @{ Header = '文字'; Width = 60 }, @{ Header = 'フルパス'; Width = 50 })
                Rows = $detailRows
            },
            @{ Name = '調べたファイル'; Columns = @(@{ Header = 'ファイル'; Width = 40 }, @{ Header = 'フルパス'; Width = 80 }); Rows = $fileRows }, (New-ConditionSheet $conditions))
    }
    catch {
        Write-Warning ("結果を保存できませんでした（同名のファイルを Excel で開いていませんか）: {0} : {1}" -f $OutXlsx, $_.Exception.Message)
        $OutXlsx = $null
    }
}

Write-Host ''
Write-Host ("{0} ファイルを調べました: 表記ゆれ {1} 種類（{2} か所）" -f $fileCount, $sorted.Count, $total)
if (-not $Glossary) { Write-Host '「ログイン／サインイン」「DB／データベース」のような言い換えは、用語集（CSV。例: term-lists の「用語集_サンプル.csv」）を入れたときだけ調べます' }
$doubtful = @($sorted | Where-Object { $_.Note })
if ($doubtful.Count -gt 0) {
    Write-Host ('そろえてよいか迷う揺れが {0} 種類あります: {1}。{2}' -f $doubtful.Count, (Join-FileName @($doubtful | ForEach-Object { '{0} → {1}' -f $_.Variant, $_.Preferred })),
        $(if ($OutXlsx) { '「直す」を最初から × にしています。直すときは ○ に変えてください' } elseif ($OutCsv) { '置換リストには入れていません' } else { '確かめてから直してください' }))
}
$broken = @($doubtful | Where-Object { $_.Kind -eq '用語集' })
if ($broken.Count -gt 0) { Write-Warning ('用語集に、直すと意味が変わりそうな行があります（{0}）。「できます,出来ます」「できない,出来ない」のように、語の形ごとに行を分けてください' -f (@($broken | ForEach-Object { '{0} → {1}' -f $_.Variant, $_.Preferred }) -join '、')) }
if ($OutCsv) { Write-Host "置換リストを保存しました: $OutCsv （確認・修正してから Replace-Excel.ps1 -ListPath で使えます）" }
$wordFiles = @($sorted | ForEach-Object { $_.Occurrences } | Where-Object { Test-WordPath $_.Path } | ForEach-Object { $_.File } | Sort-Object -Unique)
if ($wordFiles.Count -gt 0 -and $OutCsv) { Write-Host ("置換リストで直すとき、Word の文書の揺れ（{0}）は、Replace-Excel.ps1 に -IncludeWord を付けると一緒に直せます" -f ($wordFiles -join '、')) }
Write-SkippedNotice $skippedFiles '調べていない' $(if (@($skippedFiles.Values | Where-Object { $_.Kind -eq 'Word' }).Count -gt 0) { 'Word も調べるときは、-IncludeWord（画面では「Word の文書も調べる」）を付けてください' })
if ($OutXlsx) {
    Write-Host "結果を保存しました: $OutXlsx"
    if ($sorted.Count -gt 0) { Write-Host '次にすること: この Excel の「表記ゆれ」のシートで、変えない語の「直す」を × にして保存し、閉じてから「選んだとおりに表記をそろえる」（PowerShell では -Plan）を実行してください' }
}

# .SYNOPSIS
#     複数の Excel ファイルの表記ゆれ（ユーザ／ユーザー、申込／申し込み、Web／WEB など）を見つけます（Excel 不要）。
#
# .DESCRIPTION
#     セルの値・コメント・図形の文字を読み、次の 2 つの方法で表記ゆれを見つけます。-IncludeWord で Word の文書も調べます。
#
#       用語集（-Glossary）  CSV の「正しい表記」と「揺れ」（/ や 、 で区切って複数可）に沿って、揺れの表記を数えます。
#                            揺れの一致のうち、正しい表記の一部になっている箇所（「ユーザー」の中の「ユーザ」）は数えません。
#       自動                 次の違いを見つけます（-NoAuto で無効）。
#                              長音（ー）        サーバ／サーバー、インタフェース／インターフェース
#                              カタカナの書き方  ウィンドウ／ウインドウ、インターフェース／インターフェイス、ダイアログ／ダイヤログ
#                              「・」の有無      データベース／データ・ベース
#                              全角・半角        ＩＤ／ID、ﾕｰｻﾞｰ／ユーザー
#                              大文字・小文字    Web／WEB（日本語の文の中の語だけ）
#                              送り仮名          申込／申し込み（term-lists の「自動で調べる言葉.csv」にある言葉）
#                              漢字とかな        出来る／できる（同上）
#                            「・」の有無と大文字・小文字は、意味があって書き分けていることも多いので、結果の Excel の
#                            「直す」を最初から × にし、置換リスト（-OutCsv）には入れません。
#
#     結果は揺れの表記ごとに 1 行で、推奨の表記（用語集の正しい表記、または多く使われている表記）と件数を出力します。
#
#     直すときは、-OutXlsx の Excel で、変えない語（または場所）の「直す」を × にし、必要なら「そろえる表記」を書き換えて保存し、
#     -Plan に渡して実行します。-WhatIf を付けると、変わる箇所を確かめるだけで、ファイルは変えません。
#     -OutCsv で保存した置換リストを、Replace-Excel.ps1 -ListPath で一括置換に使うこともできます。
#
# .PARAMETER Path
#     対象のファイルまたはフォルダ（複数可・ワイルドカード可）。既定はカレントフォルダ。
#
# .PARAMETER Glossary
#     用語集の CSV。「正しい表記」「揺れ」の列が必要です（UTF-8 / Shift_JIS）。用語集にある言葉は、用語集のとおりにそろえます。
#     「できます,出来ます」「できない,出来ない」のように、語の形ごとに行を分けてください。「できる,出来ない」のように
#     直すと意味が変わりそうな行は、結果の「直す」を × にして知らせます。
#
# .PARAMETER NoAuto
#     自動の検出をしません。用語集だけで確かめます。
#
# .PARAMETER Target
#     調べる対象。Value（セルの値）/ Comment（コメント）/ Shape（図形）/ SheetName（シート名）。既定は Value, Comment, Shape。
#
# .PARAMETER NoRecurse
#     フォルダを指定したとき、サブフォルダを見ません。
#
# .PARAMETER IncludeWord
#     Word の文書（.docx / .docm）の本文・表・脚注・コメント・テキストボックスも調べます（「送る」の表記ゆれはこれを付けて実行します）。
#     Word の揺れは、Replace-Excel.ps1 に -IncludeWord を付けると一緒に直せます。
#
# .PARAMETER NoExcel
#     Excel を起動しません（.xls / .xlsb は調べられなくなります）。
#
# .PARAMETER OutCsv
#     置換リスト（置換前・置換後・正規表現・種類・件数・例）を CSV に保存します。Replace-Excel.ps1 -ListPath で使えます。
#     確かめてから直すほうがよいもの（結果の「直す」が最初から × のもの）は入れません。
#     長い表記の行から並べ、自動で見つけた揺れは、見つけた語だけを置換する正規表現の行にします（「モニタリング」の「モニタ」は置換しない）。
#
# .PARAMETER Plan
#     選び終えた表記ゆれの一覧（-OutXlsx で作った Excel）。「直す」が ○ の語を、「そろえる表記」に書き換えます。
#     「出現箇所」の「直す」を × にした所は変えません。「そろえる表記」を推奨から書き換えると、いま推奨の表記になっている所も変えます。
#
# .PARAMETER BackupDir
#     -Plan のとき、書き換える前のファイルを残すフォルダ（Replace-Excel.ps1 と同じ）。
#
# .PARAMETER Force
#     -Plan のとき、書き換えるファイルごとの確認を表示しません。
#
# .PARAMETER OutXlsx
#     結果を xlsx に保存します（表記ゆれの一覧と、出現箇所へのリンク付きの一覧。揺れている語は赤い太字）。
#     「条件」のシートに、日時・調べた場所・用語集などを残します。
#     -Plan のときは、書き換えた箇所の一覧を保存します。
#
# .EXAMPLE
#     .\Test-ExcelTerms.ps1 D:\設計書
#
# .EXAMPLE
#     # 一覧で選んで、そのまま直す（変わる箇所を確かめてから、-WhatIf を外して実行する）
#     .\Test-ExcelTerms.ps1 D:\設計書 -IncludeWord -OutXlsx D:\表記ゆれ.xlsx
#     .\Test-ExcelTerms.ps1 -Plan D:\表記ゆれ.xlsx -WhatIf
#
# .EXAMPLE
#     # 用語集で確かめ、置換リストを作って一括で直す
#     .\Test-ExcelTerms.ps1 D:\設計書 -Glossary .\用語集.csv -OutCsv D:\置換リスト.csv
#     .\Replace-Excel.ps1 -ListPath D:\置換リスト.csv -Path D:\設計書 -WhatIf
#
# .NOTES
#     要件: PowerShell 5.1 以降。.xlsx / .xlsm は Excel 不要。同じフォルダに ExcelTools.psm1・Search-Excel.ps1・Replace-Excel.ps1 が必要です。
#     自動の検出は「どちらかに統一したほうがよい表記」の候補です。意味の違う語が混ざることもあるので、確認してから直してください。
