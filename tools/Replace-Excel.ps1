[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Position = 0)]
    [string] $Pattern,

    [Parameter(Position = 1)]
    [AllowEmptyString()]
    [string] $Replacement,

    [string] $ListPath,

    [Parameter(Position = 2)]
    [string[]] $Path = @('.'),

    [switch] $SimpleMatch,
    [switch] $CaseSensitive,

    [ValidateSet('Value', 'Formula', 'Comment', 'Shape', 'HeaderFooter', 'Validation')]
    [string[]] $Target = @('Value', 'Comment', 'Shape', 'HeaderFooter', 'Validation'),

    [switch] $IncludeWord,
    [switch] $NoRecurse,
    [switch] $SkipHiddenSheets,

    [string] $SheetNamePattern,
    [string] $SheetNameExclude,

    [string] $BackupDir,

    [switch] $Force,

    [string] $OutXlsx
)

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.Xml
Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking

$wantValue   = $Target -contains 'Value'
$wantFormula = $Target -contains 'Formula'
$wantComment = $Target -contains 'Comment'
$wantShape   = $Target -contains 'Shape'
$wantHeaderFooter = $Target -contains 'HeaderFooter'
$wantValidation   = $Target -contains 'Validation'

$regexOptions = [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
if (-not $CaseSensitive) { $regexOptions = $regexOptions -bor [System.Text.RegularExpressions.RegexOptions]::IgnoreCase }

function New-ReplaceRule {
    #     置換の規則。Protect は置換後の文字（$1 などを使わない場合）で、その一部として一致した箇所は置換しない
    #     （「ユーザ」→「ユーザー」を「ユーザー」に当てて「ユーザーー」にしない。何度実行しても同じ結果になる）
    param([string] $Find, [string] $To, [bool] $Literal)
    $text = $Find
    if ($Literal) { $text = [regex]::Escape($Find) }
    try { $rx = New-Object System.Text.RegularExpressions.Regex($text, $regexOptions) }
    catch { throw "検索パターンが正規表現として不正です: $Find （文字列として探すなら -SimpleMatch を付けてください） 詳細: $($_.Exception.InnerException.Message)" }
    $protect = $null
    if ($To -and ($Literal -or $To.IndexOf('$') -lt 0)) {
        $protect = New-Object System.Text.RegularExpressions.Regex([regex]::Escape($To), $regexOptions)
    }
    # \L$1（小文字にする）・\U$1（大文字にする）。すぐ後ろの $ だけに効く。\L・\U の後ろが $ でなければただの文字（D:\Users など）
    $parts = $null
    if (-not $Literal -and $To -cmatch '\\[LU]\$(?:\d+|\{\w+\}|&)') {
        $parts = New-Object System.Collections.Generic.List[object]
        $pos = 0
        foreach ($m in [regex]::Matches($To, '\\([LU])(\$(?:\d+|\{\w+\}|&))')) {
            if ($m.Index -gt $pos) { $parts.Add(@('', $To.Substring($pos, $m.Index - $pos))) }
            $parts.Add(@($m.Groups[1].Value, $m.Groups[2].Value))
            $pos = $m.Index + $m.Length
        }
        if ($pos -lt $To.Length) { $parts.Add(@('', $To.Substring($pos))) }
    }
    return [pscustomobject]@{ Find = $Find; Rx = $rx; To = $To; Literal = $Literal; Protect = $protect; Parts = $parts }
}

function Get-RuleReplacement {
    #     一致した箇所を置き換える文字（$1 などと、\L$1・\U$1 を展開したもの）
    param($Rule, $Match)
    if ($Rule.Literal) { return $Rule.To }
    if (-not $Rule.Parts) { return $Match.Result($Rule.To) }
    $sb = New-Object System.Text.StringBuilder
    foreach ($p in $Rule.Parts) {
        $text = $Match.Result($p[1])
        if ($p[0] -eq 'L') { $text = $text.ToLowerInvariant() } elseif ($p[0] -eq 'U') { $text = $text.ToUpperInvariant() }
        [void]$sb.Append($text)
    }
    return $sb.ToString()
}

# 置換の規則: -Pattern / -Replacement の 1 つ、または -ListPath の CSV（置換前・置換後・正規表現）の行
$script:Rules = New-Object System.Collections.Generic.List[object]
if ($ListPath) {
    if ($PSBoundParameters.ContainsKey('Pattern')) { throw '-Pattern と -ListPath は同時に指定できません。' }
    $ListPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ListPath)
    if (-not (Test-Path -LiteralPath $ListPath)) { throw "置換リストが見つかりません: $ListPath" }
    $line = 1
    foreach ($row in @(Read-TextFile $ListPath | ConvertFrom-Csv)) {
        $line++
        $names = @($row.PSObject.Properties | ForEach-Object { $_.Name })
        if ($names -notcontains '置換前' -or $names -notcontains '置換後') { throw "置換リストには「置換前」「置換後」の列が必要です: $ListPath" }
        if (-not $row.'置換前') { continue }
        $isRegex = $names -contains '正規表現' -and @('○', '〇', '1', 'true', 'yes', 'はい') -contains ([string]$row.'正規表現').Trim().ToLowerInvariant()
        try { $script:Rules.Add((New-ReplaceRule $row.'置換前' ([string]$row.'置換後') (-not $isRegex))) }
        catch { throw ("置換リストの {0} 行目: {1}" -f $line, $_.Exception.Message) }
    }
    if ($script:Rules.Count -eq 0) { throw "置換リストに置換の規則がありません: $ListPath" }
}
else {
    if (-not $Pattern) { throw '置換する文字（-Pattern）と置換後の文字（-Replacement）、または置換リスト（-ListPath）を指定してください。' }
    if (-not $PSBoundParameters.ContainsKey('Replacement')) { throw '置換後の文字（-Replacement）を指定してください（削除するなら空文字 '''' を指定）。' }
    $script:Rules.Add((New-ReplaceRule $Pattern $Replacement ([bool]$SimpleMatch)))
}
# どれかの規則に一致するかを確かめる正規表現。文字そのものを探す規則は 1 つにまとめる（置換リストが長いときのため）
$script:RuleChecks = @($script:Rules | Where-Object { -not $_.Literal } | ForEach-Object { $_.Rx })
$literals = @($script:Rules | Where-Object { $_.Literal } | ForEach-Object { [regex]::Escape($_.Find) })
if ($literals.Count -gt 0) { $script:RuleChecks += New-Object System.Text.RegularExpressions.Regex(($literals -join '|'), $regexOptions) }

foreach ($p in @($SheetNamePattern, $SheetNameExclude)) {
    if ($p) {
        try { [void][regex]::new($p) }
        catch { throw "シート名の正規表現が不正です: $p 詳細: $($_.Exception.InnerException.Message)" }
    }
}

if ($BackupDir) { $BackupDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($BackupDir) }
if ($OutXlsx) {
    $OutXlsx = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutXlsx)
    if ([System.IO.Path]::GetExtension($OutXlsx) -ne '.xlsx') { throw "-OutXlsx の拡張子は .xlsx にしてください: $OutXlsx" }
}

Update-TypeData -TypeName 'ReplaceExcel.Item' -DefaultDisplayPropertySet File, Location, Kind, Result, Change -Force -WhatIf:$false

$xmlNs = 'http://www.w3.org/XML/1998/namespace'

# ---------------------------------------------------------------- 文字の置換


function ConvertFrom-OoxmlEscape {
    #     OOXML の文字列に含まれる _xHHHH_ 形式のエスケープ（CR の _x000D_ など）を戻す（Search-Excel.ps1 と同じ）
    param([string] $Text)
    if ($Text.IndexOf('_x') -lt 0) { return $Text }
    return [regex]::Replace($Text, '_x([0-9A-Fa-f]{4})_', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) })
}

function ConvertTo-OoxmlEscape {
    #     ConvertFrom-OoxmlEscape の逆（Excel と同じ書き方）。CR・制御文字・対になっていないサロゲートなど XML にそのまま書けない文字は _xHHHH_ にする。
    #     もとからある「_x0041_」の形の文字は、戻したときにエスケープと読まれないよう先頭の _ を _x005F_ にする
    #     （_xHHHH の後ろの文字が _xHHHH_ になるときも同じ）
    param([string] $Text)
    $Text = [regex]::Replace($Text, '_(?=x[0-9A-Fa-f]{4}(?:_|[\x00-\x08\x0B-\x1F\uD800-\uDFFF\uFFFE\uFFFF]))', '_x005F_')
    return [regex]::Replace($Text, '[\x00-\x08\x0B-\x1F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]', { param($m) '_x{0:X4}_' -f [int][char]$m.Value })
}

function Get-NodeText {
    #     文字の部分（<t> 要素）の並びをつなげた文字。Escaped なら、部分ごとにエスケープ（_x000D_ など）を戻す
    param($Nodes, [switch] $Escaped)
    $sb = New-Object System.Text.StringBuilder
    foreach ($n in $Nodes) {
        $t = [string]$n.InnerText
        if ($Escaped -and $t.IndexOf('_x') -ge 0) { $t = ConvertFrom-OoxmlEscape $t }
        [void]$sb.Append($t)
    }
    return $sb.ToString()
}

function Invoke-TextReplace {
    #     文字の部分（<t> 要素）の並びに、置換の規則を順に当てる。
    #     Escaped: セルの文字列・コメントのように _x000D_ などのエスケープを使う部分。Search-Excel と同じく戻した文字で一致させ、書くときにエスケープし直す
    #     返り値: 置換したら @(置換前, 置換後)（エスケープしたままの文字）、一致しなければ $null
    param($TextNodes, [switch] $PreserveSpace, [switch] $Escaped)

    $nodes = @($TextNodes)
    if ($nodes.Count -eq 0) { return $null }
    $before = Get-NodeText $nodes
    $text = $before
    if ($Escaped) { $text = Get-NodeText $nodes -Escaped }
    # どの規則にも一致しなければ、順に当てても何も変わらない
    if (-not (Test-AnyRuleMatch $text)) { return $null }
    $changed = $false
    foreach ($rule in $script:Rules) {
        if (-not $rule.Rx.IsMatch($text)) { continue }
        if (Invoke-RuleReplace $nodes $rule -PreserveSpace:$PreserveSpace -Escaped:$Escaped) { $changed = $true; $text = Get-NodeText $nodes -Escaped:$Escaped }
    }
    if (-not $changed) { return $null }
    $after = Get-NodeText $nodes
    if ($after -ceq $before) { return $null }
    return @($before, $after)
}

function Invoke-StringReplace {
    #     文字列に置換の規則を当てる。返り値: 置換したら @(置換前, 置換後)、一致しなければ $null
    param([string] $Text)
    return Invoke-TextReplace @([pscustomobject]@{ InnerText = $Text })
}

function Test-AnyRuleMatch {
    #     文字がどれかの規則に一致するか
    param([string] $Text)
    foreach ($rx in $script:RuleChecks) { if ($rx.IsMatch($Text)) { return $true } }
    return $false
}

function Test-ProtectedMatch {
    #     一致した箇所が、置換後の文字（Protected: その一致の並び）の一部か（置換しない）。
    #     置換後の文字と大文字・小文字だけが違う語は、その全体に一致した箇所なら置換する（「Javascript」→「JavaScript」）
    param($Rule, $Protected, [int] $Index, [int] $Length)
    foreach ($p in $Protected) {
        if ($Index -ge $p.Index -and $Index + $Length -le $p.Index + $p.Length -and ($Length -lt $p.Length -or $p.Value -ceq $Rule.To)) { return $true }
    }
    return $false
}

function Invoke-RuleReplace {
    #     文字の部分（<t> 要素）の並びをつなげた文字列で 1 つの規則の置換をし、置換後の文字を元の部分に配り直す。
    #     置換した文字は一致した箇所の先頭がある部分に入れるので、ほかの文字の書式（部分ごとの太字・色など）は変わらない。
    #     空文字に一致した箇所と、置換後の文字の一部として一致した箇所は置換しない。
    #     Escaped なら、エスケープ（_x000D_ など）を戻した文字で一致させ（エスケープの途中では一致しない）、書き換えた部分だけエスケープし直す。返り値: 置換したか
    param($TextNodes, $Rule, [switch] $PreserveSpace, [switch] $Escaped)

    $nodes = @($TextNodes)
    $texts = @($nodes | ForEach-Object { $_.InnerText })
    if ($Escaped) { $texts = @($texts | ForEach-Object { ConvertFrom-OoxmlEscape $_ }) }
    $full = -join $texts
    $protected = @()
    if ($Rule.Protect) { $protected = @($Rule.Protect.Matches($full)) }
    $matches_ = @($Rule.Rx.Matches($full) | Where-Object { $_.Length -gt 0 -and -not (Test-ProtectedMatch $Rule $protected $_.Index $_.Length) })
    if ($matches_.Count -eq 0) { return $false }

    $starts = New-Object 'int[]' ($nodes.Count + 1)
    for ($k = 0; $k -lt $nodes.Count; $k++) { $starts[$k + 1] = $starts[$k] + $texts[$k].Length }
    $out = @($nodes | ForEach-Object { New-Object System.Text.StringBuilder })
    $copy = {
        param([int] $From, [int] $To)
        for ($k = 0; $k -lt $nodes.Count; $k++) {
            $a = [math]::Max($From, $starts[$k]); $b = [math]::Min($To, $starts[$k + 1])
            if ($b -gt $a) { [void]$out[$k].Append($full.Substring($a, $b - $a)) }
        }
    }
    $pos = 0
    foreach ($m in $matches_) {
        & $copy $pos $m.Index
        $rep = Get-RuleReplacement $Rule $m
        $owner = $nodes.Count - 1
        for ($k = 0; $k -lt $nodes.Count; $k++) { if ($m.Index -ge $starts[$k] -and $m.Index -lt $starts[$k + 1]) { $owner = $k; break } }
        [void]$out[$owner].Append($rep)
        $pos = $m.Index + $m.Length
    }
    & $copy $pos $full.Length

    $after = -join @($out | ForEach-Object { $_.ToString() })
    if ($after -ceq $full) { return $false }
    for ($k = 0; $k -lt $nodes.Count; $k++) {
        $t = $out[$k].ToString()
        if ($t -ceq $texts[$k]) { continue }
        if ($Escaped) { $t = ConvertTo-OoxmlEscape $t }
        $nodes[$k].InnerText = $t
        # 先頭・末尾の空白や改行を保つ
        if ($PreserveSpace -and $t -ne $t.Trim()) { [void]$nodes[$k].SetAttribute('space', $xmlNs, 'preserve') }
    }
    return $true
}

function Test-RichTextMatch {
    #     <si> / <is> の文字が、どれかの規則に一致するか（一致しない文字列を手早く除く）。
    #     書式の分かれていない文字列（<t> が 1 つと、ふりがなだけ）を見る。ほかの形とエスケープ（_x000D_ など）のあるものは、調べずに $true
    param($Element)
    $t = $Element.FirstChild
    if ($null -eq $t -or $t.LocalName -ne 't') { return $true }
    for ($n = $t.NextSibling; $null -ne $n; $n = $n.NextSibling) { if ($n.LocalName -ne 'rPh' -and $n.LocalName -ne 'phoneticPr') { return $true } }
    $text = $t.InnerText
    if ($text.IndexOf('_x') -ge 0) { return $true }
    foreach ($rx in $script:RuleChecks) { if ($rx.IsMatch($text)) { return $true } }
    return $false
}

function Invoke-RichTextReplace {
    #     <si> / <is> / コメントの <text> の中の文字を置換する（_x000D_ などのエスケープは戻した文字で）。文字が変わったらふりがな（<rPh>）は位置が合わなくなるので消す
    param([System.Xml.XmlElement] $Element)

    $nodes = @($Element.SelectNodes(".//*[local-name()='t'][not(ancestor::*[local-name()='rPh'])]"))
    $res = Invoke-TextReplace $nodes -PreserveSpace -Escaped
    if ($null -eq $res) { return $null }
    foreach ($ph in @($Element.SelectNodes("*[local-name()='rPh']"))) { [void]$Element.RemoveChild($ph) }
    return $res
}

function Get-SheetCells {
    #     シートのセルを、番地・行・列と合わせて順に返す（r 属性を省略するツールで作られたファイル向けに位置を数える）
    param([System.Xml.XmlDocument] $Doc)
    $list = New-Object System.Collections.Generic.List[object]
    $rowNo = 0
    foreach ($row in $Doc.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) {
        $r = $row.GetAttribute('r')
        if ($r) { $rowNo = [int]$r } else { $rowNo++ }
        $colNo = 0
        foreach ($c in $row.SelectNodes("*[local-name()='c']")) {
            $ref = $c.GetAttribute('r')
            if ($ref) { $colNo = Get-ColumnIndex $ref }
            else { $colNo++; $ref = (ConvertTo-ColumnName $colNo) + $rowNo }
            $list.Add([pscustomobject]@{ Ref = $ref; Row = $rowNo; Col = $colNo; Cell = $c })
        }
    }
    return , $list
}

function Update-SharedFormulas {
    #     共有数式（Excel が数式をコピーしたときの保存形式。先頭のセルにだけ数式があり、写しのセルはそれを位置に合わせてずらして使う）を置換する。
    #     写しのセルも、それぞれの位置の数式で置換する。置換した後も「先頭の数式をずらしたもの」になっていれば先頭の数式だけを書き換え、
    #     一部のセルだけが変わるときなどは、各セルに数式を書いて共有をやめる。
    #     返り値: 共有数式のセル番地 → 置換したら @(置換前, 置換後)、変わらなければ $null
    param($Cells)

    $groups = [ordered]@{}
    foreach ($x in $Cells) {
        $f = $x.Cell.SelectSingleNode("*[local-name()='f']")
        if (-not $f -or $f.GetAttribute('t') -ne 'shared' -or -not $f.GetAttribute('si')) { continue }
        $si = $f.GetAttribute('si')
        if (-not $groups.Contains($si)) { $groups[$si] = New-Object System.Collections.Generic.List[object] }
        $groups[$si].Add([pscustomobject]@{ Ref = $x.Ref; Row = $x.Row; Col = $x.Col; F = $f; Text = $f.InnerText; New = $null })
    }

    $result = @{}
    foreach ($members in $groups.Values) {
        foreach ($m in $members) { $result[$m.Ref] = $null }
        $master = @($members | Where-Object { $_.Text })[0]
        # 先頭の数式が無い（壊れた）ものは変えない
        if (-not $master) { continue }
        $changed = $false
        foreach ($m in $members) {
            if ($m -ne $master) { $m.Text = Move-FormulaReference $master.Text ($m.Row - $master.Row) ($m.Col - $master.Col) }
            $m.New = $m.Text
            $res = Invoke-StringReplace $m.Text
            if ($res) { $m.New = $res[1]; $result[$m.Ref] = $res; $changed = $true }
        }
        if (-not $changed) { continue }
        $keep = $true
        foreach ($m in $members) {
            if ((Move-FormulaReference $master.New ($m.Row - $master.Row) ($m.Col - $master.Col)) -cne $m.New) { $keep = $false; break }
        }
        if ($keep) { $master.F.InnerText = $master.New; continue }
        foreach ($m in $members) {
            $m.F.InnerText = $m.New
            foreach ($a in @('t', 'si', 'ref')) { $m.F.RemoveAttribute($a) }
        }
    }
    return $result
}

function Update-HeaderFooter {
    #     ヘッダー・フッターの文字を置換する（書式（&"フォント" など）と、ページ番号などの項目はそのまま。項目をまたぐ一致は置換しない）。
    #     返り値: 置換した位置ごとの @{ Name; Before; After }
    param([System.Xml.XmlDocument] $Doc, [string] $FileName, [string] $SheetName)

    $result = New-Object System.Collections.Generic.List[object]
    foreach ($hf in @($Doc.SelectNodes("//*[local-name()='headerFooter']/*"))) {
        $label = Get-HeaderFooterName $hf.LocalName
        if (-not $label -or -not $hf.InnerText) { continue }
        $tokens = Split-HeaderFooterText $hf.InnerText
        $before = Get-HeaderFooterSections $tokens
        # 位置の指定・項目で区切った、文字の並びごとに置換する
        $runs = New-Object System.Collections.Generic.List[object]
        $run = New-Object System.Collections.Generic.List[object]
        foreach ($t in $tokens) {
            if ($t.Kind -eq 'Text') { $run.Add($t) }
            elseif ($t.Kind -eq 'Section' -or $t.Kind -eq 'Field') {
                if ($run.Count -gt 0) { $runs.Add($run); $run = New-Object System.Collections.Generic.List[object] }
            }
        }
        if ($run.Count -gt 0) { $runs.Add($run) }
        $changed = $false
        foreach ($r in $runs) { if (Invoke-TextReplace $r.ToArray()) { $changed = $true } }
        if (-not $changed) { continue }
        $text = Join-HeaderFooterText $tokens
        if ($text.Length -gt 255) {
            # ヘッダー・フッターは 255 文字まで（超えると Excel が開くときに修復する）
            Write-Warning ("{0}: シート「{1}」の{2}は、置換すると 255 文字を超えるため置換しません。" -f $FileName, $SheetName, $label)
            continue
        }
        $after = Get-HeaderFooterSections $tokens
        foreach ($key in @('L', 'C', 'R')) {
            $b = [string](@($before | Where-Object { $_.Key -eq $key }) | ForEach-Object { $_.Text })
            $a = [string](@($after | Where-Object { $_.Key -eq $key }) | ForEach-Object { $_.Text })
            if ($a -cne $b) {
                $section = @{ L = '左'; C = '中央'; R = '右' }[$key]
                $result.Add([pscustomobject]@{ Name = ('{0}（{1}）' -f $label, $section); Before = $b; After = $a })
            }
        }
        $hf.InnerText = $text
    }
    return , $result
}

function Update-DataValidations {
    #     入力規則のリスト（"未着手,完了" のように直接書いたもの）と、入力時・エラーのメッセージを置換する。
    #     ほかのシートの範囲を参照するリストや条件の数式は、-Target Formula のときだけ置換する。
    #     返り値: 置換した箇所ごとの @{ Cell; Name; Before; After }
    param([System.Xml.XmlDocument] $Doc, [string] $FileName, [string] $SheetName)

    $result = New-Object System.Collections.Generic.List[object]
    foreach ($dv in @($Doc.SelectNodes("//*[local-name()='dataValidation']"))) {
        $range = Get-ValidationRange $dv
        $first = ($range -split '[\s:]')[0]
        foreach ($v in (Get-ValidationTexts $dv)) {
            $isFormula = -not $v.IsList -and -not $v.Attribute
            if (($isFormula -and -not $wantFormula) -or (-not $isFormula -and -not $wantValidation)) { continue }
            $text = $v.Text
            if ($isFormula) { $text = $text.Substring(1) }
            $res = Invoke-StringReplace $text
            if (-not $res) { continue }
            $new = $res[1]
            if ($v.IsList) {
                # 直接書いたリストは 255 文字まで（超えると Excel が開くときに修復する）
                if ($new.Length -gt 255) {
                    Write-Warning ("{0}: 入力規則のリスト（{1}!{2}）は、置換すると 255 文字を超えるため置換しません。" -f $FileName, $SheetName, $range)
                    continue
                }
                $v.Node.InnerText = '"' + $new.Replace('"', '""') + '"'
            }
            elseif ($v.Attribute) { $v.Node.SetAttribute($v.Attribute, $new) }
            else { $v.Node.InnerText = $new }
            $before = $res[0]; $after = $new
            if ($isFormula) { $before = '=' + $before; $after = '=' + $after }
            $result.Add([pscustomobject]@{ Cell = $first; Name = ('{0}（{1}）' -f $v.Name, $range); Before = $before; After = $after })
        }
    }
    return , $result
}

function Get-TableHeaderCells {
    #     シートのテーブル（リスト）の見出しのセルを返す。見出しの文字はテーブルの列名と一致している必要があるため置換しない
    param($Package, $Rels)
    $cells = @{}
    foreach ($rel in $Rels) {
        if ($rel.Kind -ne 'table') { continue }
        $doc = Read-PartXml -Package $Package -PartName $rel.Target
        if ($null -eq $doc) { continue }
        $table = $doc.DocumentElement
        if ($table.GetAttribute('headerRowCount') -eq '0') { continue }
        $m = [regex]::Match($table.GetAttribute('ref'), '^([A-Z]+)(\d+):([A-Z]+)\d+$')
        if (-not $m.Success) { continue }
        for ($c = (Get-ColumnIndex $m.Groups[1].Value); $c -le (Get-ColumnIndex $m.Groups[3].Value); $c++) { $cells[(ConvertTo-ColumnName $c) + $m.Groups[2].Value] = $true }
    }
    return $cells
}

function Get-SheetText {
    #     シートの XML を文字列で返す（1 回だけ読む）。パーツが無ければ $null
    param($Package, $Sheet)
    if ($null -eq $Sheet.Text) {
        $entry = Get-PackageEntry -Package $Package -PartName $Sheet.Part
        if ($null -eq $entry) { return $null }
        $sr = New-Object System.IO.StreamReader($entry.Open())
        try { $Sheet.Text = $sr.ReadToEnd() } finally { $sr.Dispose() }
    }
    return $Sheet.Text
}

function Get-SharedStringCells {
    #     共有文字列の番号（Indexes のキー）を使っているセルを、シートの順に返す（Ref・Index）
    param($Package, $Sheet, [hashtable] $Indexes)

    # XML の文字列から、その番号のセルだけを正規表現で取り出す。番号らしいところ（書き方がふつうと違うものも含む）の数と、
    # ふつうの書き方のセルとして取り出せた数が違うときと、番号が多いときは、下で 1 つずつ読む
    $text = Get-SheetText $Package $Sheet
    if ($null -eq $text) { return }
    if ($Indexes.Count -le 200 -and -not $text.Contains('<!') -and $text.IndexOf([char]0) -lt 0) {
        $numbers = @($Indexes.Keys) -join '|'
        $places = [regex]::Matches($text, '<(?:[^<>/\s:]+:)?v(?:\s[^<>]*)?>(?:\s*[+-]?0*(?:' + $numbers + ')\s*<|[^<]*&#)').Count
        if ($places -eq 0) { return }
        $cells = New-Object System.Collections.Generic.List[object]
        $n = 0
        foreach ($m in [regex]::Matches($text, '<c((?: [\w:]+="[^"<>]*")+)>(?:<f[^<>]*/>|<f(?: [^<>]*)?>[^<]*</f>)?<v>(' + $numbers + ')</v>')) {
            $ref = [regex]::Match($m.Groups[1].Value, ' r="([A-Z]+[0-9]+)"')
            if (-not $ref.Success) { break }
            $n++
            if ($m.Groups[1].Value.Contains(' t="s"')) { $cells.Add([pscustomobject]@{ Ref = $ref.Groups[1].Value; Index = [int]$m.Groups[2].Value }) }
        }
        if ($n -eq $places) { return $cells.ToArray() }
    }

    $reader = New-PartXmlReader -Package $Package -PartName $Sheet.Part
    if ($null -eq $reader) { return }
    try {
        $ref = $null; $type = $null; $idx = 0; $rowNo = 0; $colNo = 0
        while ($reader.Read()) {
            if ($reader.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
            if ($reader.LocalName -eq 'row') {
                $r = $reader.GetAttribute('r')
                if ($r) { $rowNo = [int]$r } else { $rowNo++ }
                $colNo = 0
            }
            elseif ($reader.LocalName -eq 'c') {
                $ref = $reader.GetAttribute('r'); $type = $reader.GetAttribute('t')
                if ($ref) { $colNo = Get-ColumnIndex $ref } else { $colNo++; $ref = (ConvertTo-ColumnName $colNo) + $rowNo }
            }
            elseif ($reader.LocalName -eq 'v' -and $type -eq 's') {
                if ([int]::TryParse($reader.ReadElementContentAsString(), [ref]$idx) -and $Indexes.ContainsKey($idx)) { [pscustomobject]@{ Ref = $ref; Index = $idx } }
            }
        }
    }
    finally { $reader.Dispose() }
}

function Get-ShapeTextLines {
    #     図形の段落（<a:p>）の並びを、段落と、段落の中の改行（<a:br>。Shift+Enter の改行）で区切った行にする。
    #     返り値: 行ごとの @{ Paragraph; Br（行の前の <a:br>。段落の先頭の行は $null）; Nodes（<a:r> と <a:fld> の <a:t>） }
    param($Paragraphs)
    $lines = New-Object System.Collections.Generic.List[object]
    foreach ($p in $Paragraphs) {
        $line = [pscustomobject]@{ Paragraph = $p; Br = $null; Nodes = (New-Object System.Collections.Generic.List[object]) }
        foreach ($n in $p.ChildNodes) {
            if ($n.LocalName -eq 'br') {
                $lines.Add($line)
                $line = [pscustomobject]@{ Paragraph = $p; Br = $n; Nodes = (New-Object System.Collections.Generic.List[object]) }
            }
            elseif ($n.LocalName -eq 'r' -or $n.LocalName -eq 'fld') { foreach ($t in $n.SelectNodes("*[local-name()='t']")) { $line.Nodes.Add($t) } }
        }
        $lines.Add($line)
    }
    return , $lines
}

function Split-TextByLine {
    #     改行をまたいで一致した文字（Old）を New に置き換えるとき、New を元の行に分ける。
    #     前後の変わらない文字は元の行に残し、変わる文字は同じ位置の文字の行に入れる（「受注↵管理システム」→「販売↵管理システム」。改行の位置が変わらない）。
    #     LineOf: Old の文字ごとの行の番号。返り値: 行の番号 → 文字
    param([string] $Old, [string] $New, [int[]] $LineOf)
    $max = [math]::Min($Old.Length, $New.Length)
    $head = 0
    while ($head -lt $max -and $Old[$head] -ceq $New[$head]) { $head++ }
    $tail = 0
    while ($tail -lt $max - $head -and $Old[$Old.Length - 1 - $tail] -ceq $New[$New.Length - 1 - $tail]) { $tail++ }
    $middle = $Old.Length - $head - $tail
    $result = @{}
    $at = $LineOf[0]
    for ($i = 0; $i -lt $New.Length; $i++) {
        if ($i -lt $head) { $pos = $i }
        elseif ($i -ge $New.Length - $tail) { $pos = $Old.Length - ($New.Length - $i) }
        elseif ($middle -gt 0) { $pos = $head + [math]::Min($i - $head, $middle - 1) }
        else { $pos = [math]::Max($head - 1, 0) }
        # サロゲートペアの 2 文字目は、1 文字目と同じ行にする
        if ($i -eq 0 -or -not [char]::IsLowSurrogate($New[$i])) { $at = $LineOf[$pos] }
        $result[$at] = [string]$result[$at] + $New[$i]
    }
    return $result
}

function Invoke-LinesRuleReplace {
    #     図形の文字の行の並びに、1 つの規則の置換をする。行ごとの一致に加えて、改行を除いてつないだ文字で改行をまたぐ一致も置換する
    #     （枠に収めるための改行で語が分かれていることが多いため。Search-Excel と同じ）。行の中の一致と重なるものは、行の中の一致だけを置換する。
    #     返り値: @{ Changed; Emptied（改行をまたぐ置換で、文字が無くなった行の番号） }
    param($Lines, $Rule)

    $result = [pscustomobject]@{ Changed = $false; Emptied = @() }
    $nodes = New-Object System.Collections.Generic.List[object]    # @{ Node; Line; Start; Text; Out }
    $lineStart = New-Object 'int[]' ($Lines.Count + 1)
    $sb = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        $lineStart[$i] = $sb.Length
        foreach ($n in $Lines[$i].Nodes) {
            $text = [string]$n.InnerText
            $nodes.Add([pscustomobject]@{ Node = $n; Line = $i; Start = $sb.Length; Text = $text; Out = (New-Object System.Text.StringBuilder) })
            [void]$sb.Append($text)
        }
    }
    $lineStart[$Lines.Count] = $sb.Length
    $full = $sb.ToString()
    if (-not $full) { return $result }
    $lineAt = New-Object 'int[]' $full.Length
    for ($i = 0; $i -lt $Lines.Count; $i++) { for ($c = $lineStart[$i]; $c -lt $lineStart[$i + 1]; $c++) { $lineAt[$c] = $i } }

    $protected = New-Object System.Collections.Generic.List[object]
    if ($Rule.Protect) { foreach ($p in $Rule.Protect.Matches($full)) { $protected.Add($p) } }
    $inLine = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        $text = $full.Substring($lineStart[$i], $lineStart[$i + 1] - $lineStart[$i])
        if (-not $text) { continue }
        if ($Rule.Protect) { foreach ($p in $Rule.Protect.Matches($text)) { $protected.Add([pscustomobject]@{ Index = $p.Index + $lineStart[$i]; Length = $p.Length; Value = $p.Value }) } }
        foreach ($m in $Rule.Rx.Matches($text)) { if ($m.Length -gt 0) { $inLine.Add([pscustomobject]@{ Index = $m.Index + $lineStart[$i]; Length = $m.Length; Match = $m; Cross = $false }) } }
    }
    $hits = New-Object System.Collections.Generic.List[object]
    foreach ($h in $inLine) { if (-not (Test-ProtectedMatch $Rule $protected $h.Index $h.Length)) { $hits.Add($h) } }
    if ($Lines.Count -gt 1) {
        foreach ($m in $Rule.Rx.Matches($full)) {
            if ($m.Length -eq 0 -or $lineAt[$m.Index] -eq $lineAt[$m.Index + $m.Length - 1]) { continue }
            if (Test-ProtectedMatch $Rule $protected $m.Index $m.Length) { continue }
            $overlap = $false
            foreach ($h in $inLine) { if ($h.Index -lt $m.Index + $m.Length -and $m.Index -lt $h.Index + $h.Length) { $overlap = $true; break } }
            if (-not $overlap) { $hits.Add([pscustomobject]@{ Index = $m.Index; Length = $m.Length; Match = $m; Cross = $true }) }
        }
    }
    if ($hits.Count -eq 0) { return $result }

    # 置換した文字は、その行で一致した先頭の文字がある部分に入れる（ほかの文字の書式は変わらない）
    $copy = {
        param([int] $From, [int] $To)
        foreach ($n in $nodes) {
            $a = [math]::Max($From, $n.Start); $b = [math]::Min($To, $n.Start + $n.Text.Length)
            if ($b -gt $a) { [void]$n.Out.Append($full.Substring($a, $b - $a)) }
        }
    }
    $touched = @{}
    $pos = 0
    foreach ($h in @($hits | Sort-Object Index)) {
        & $copy $pos $h.Index
        $new = [string](Get-RuleReplacement $Rule $h.Match)
        $end = $h.Index + $h.Length
        $first = $lineAt[$h.Index]; $last = $lineAt[$end - 1]
        $pieces = @{ $first = $new }
        if ($h.Cross) { $pieces = Split-TextByLine $full.Substring($h.Index, $h.Length) $new $lineAt[$h.Index..($end - 1)] }
        for ($i = $first; $i -le $last; $i++) {
            if ($h.Cross) { $touched[$i] = $true }
            if (-not $pieces[$i]) { continue }
            $from = [math]::Max($h.Index, $lineStart[$i])
            foreach ($n in $nodes) { if ($from -ge $n.Start -and $from -lt $n.Start + $n.Text.Length) { [void]$n.Out.Append($pieces[$i]); break } }
        }
        $pos = $end
    }
    & $copy $pos $full.Length

    $left = New-Object 'int[]' $Lines.Count
    foreach ($n in $nodes) {
        $t = $n.Out.ToString()
        $left[$n.Line] += $t.Length
        if ($t -ceq $n.Text) { continue }
        $n.Node.InnerText = $t
        $result.Changed = $true
    }
    $result.Emptied = @($touched.Keys | Where-Object { $lineStart[$_ + 1] -gt $lineStart[$_] -and $left[$_] -eq 0 } | Sort-Object)
    return $result
}

function Remove-ShapeLine {
    #     文字が無くなった行を、改行（<a:br>）か段落ごと消す
    param($Lines, [int] $Index)
    $line = $Lines[$Index]
    $next = $null
    if ($Index + 1 -lt $Lines.Count -and $Lines[$Index + 1].Paragraph -eq $line.Paragraph) { $next = $Lines[$Index + 1] }
    if (-not $line.Br -and -not $next) { [void]$line.Paragraph.ParentNode.RemoveChild($line.Paragraph) }
    else {
        foreach ($n in $line.Nodes) { [void]$n.ParentNode.ParentNode.RemoveChild($n.ParentNode) }
        if ($line.Br) { [void]$line.Paragraph.RemoveChild($line.Br) }
        else { [void]$line.Paragraph.RemoveChild($next.Br); $next.Br = $null }
    }
    $Lines.RemoveAt($Index)
}

function Invoke-ShapeTextReplace {
    #     図形・グラフ・SmartArt の文字（段落 <a:p> の並び）に、置換の規則を順に当てる。返り値: 置換したら @(置換前, 置換後)、変わらなければ $null
    param($Paragraphs)
    return Invoke-LinesReplace (Get-ShapeTextLines $Paragraphs) 'Remove-ShapeLine'
}

function Invoke-LinesReplace {
    #     文字の行の並び（Get-ShapeTextLines・Get-WordTextLines）に、置換の規則を順に当てる。Remove: 文字が無くなった行を消す関数の名前。
    #     返り値: 置換したら @(置換前, 置換後)、変わらなければ $null
    param($Lines, [string] $Remove)
    $before = Get-ShapeText $lines
    if (-not $before) { return $null }
    $changed = $false
    $texts = $null
    foreach ($rule in $script:Rules) {
        # 一致する行も、改行をまたぐ一致も無い規則は飛ばす（置換リストが長いときのため）
        if ($null -eq $texts) { $texts = @($lines | ForEach-Object { -join @($_.Nodes | ForEach-Object { $_.InnerText }) }); $texts += (-join $texts) }
        $any = $false
        foreach ($t in $texts) { if ($rule.Rx.IsMatch($t)) { $any = $true; break } }
        if (-not $any) { continue }
        $r = Invoke-LinesRuleReplace $lines $rule
        if (-not $r.Changed) { continue }
        $changed = $true
        $texts = $null
        # 後ろの行から消す。全部の行が空になったときは、1 行は残す（文字の入れ物には段落が 1 つ要る）
        foreach ($i in @($r.Emptied | Sort-Object -Descending)) { if ($lines.Count -gt 1) { & $Remove $lines $i } }
    }
    if (-not $changed) { return $null }
    $after = Get-ShapeText $lines
    if ($after -ceq $before) { return $null }
    return @($before, $after)
}

function Get-ShapeText {
    #     図形の文字（Get-ShapeTextLines の行）を、改行でつなぐ（Search-Excel と同じ）
    param($Lines)
    $texts = foreach ($line in $Lines) { -join @($line.Nodes | ForEach-Object { $_.InnerText }) }
    return (@($texts) -join "`n").TrimEnd("`n")
}

function ConvertTo-OneLine {
    #     表示用に、OOXML のエスケープ（_x000D_ など）を戻し、改行を ↵ にした 1 行の文字列にする
    param([string] $Text)
    if ($null -eq $Text) { return '' }
    if ($Text.IndexOf('_x') -ge 0) {
        $Text = ConvertFrom-OoxmlEscape $Text
        $Text = [regex]::Replace($Text, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
    }
    return $Text.Replace("`r`n", '↵').Replace("`n", '↵').Replace("`r", '↵')
}

function New-ReplaceItem {
    #     置換した（する）箇所の記録
    param([string] $Sheet, [string] $Cell, [string] $Kind, [string] $Before, [string] $After, [string] $Name)
    $location = $Sheet
    if ($Cell) { $location = '{0}!{1}' -f $Sheet, $Cell }
    return [pscustomobject]@{ Sheet = $Sheet; Cell = $Cell; Location = $location; Kind = $Kind; Before = (ConvertTo-OneLine $Before); After = (ConvertTo-OneLine $After); Name = $Name }
}

# ---------------------------------------------------------------- 図形・グラフ・SmartArt


function Get-BodyParagraphs {
    param($Body)
    return , @($Body.SelectNodes("*[local-name()='p']"))
}

function Update-ChartText {
    #     グラフの部品（chartN.xml・chartExN.xml）に書き込んだ文字（タイトル・軸ラベル・データラベル・セルを参照しない系列名）と、
    #     グラフの中に置いた図形（userShapes）の文字を置換する。セルを参照する文字はセルの置換で変わるので、ここでは変えない。
    #     Shown: 表を参照して表示している系列名・項目名も置換し、置換したときはグラフの部品の名前を足す（Word のグラフ。元の表は文書の中に隠れている）。
    #     返り値: 置換した箇所ごとの @(置換前, 置換後)
    param($Package, [string] $PartName, [hashtable] $Changes, [hashtable] $Shown)

    $result = New-Object System.Collections.Generic.List[object]
    $doc = Read-PartXmlForEdit -Package $Package -PartName $PartName
    if ($null -eq $doc) { return , $result }
    $edited = $false
    if ($null -ne $Shown) {
        $said = @{}    # 項目名は系列ごとに同じものがあるので、記録は 1 回だけ
        foreach ($n in @($doc.SelectNodes("//*[local-name()='strCache' or local-name()='multiLvlStrCache']//*[local-name()='v'] | //*[local-name()='txData'][*[local-name()='f']]/*[local-name()='v'] | //*[local-name()='strDim']//*[local-name()='pt']"))) {
            $res = Invoke-TextReplace @($n)
            if (-not $res) { continue }
            $edited = $true
            $Shown[$PartName] = $true
            if (-not $said.ContainsKey($res[0])) { $said[$res[0]] = $true; $result.Add($res) }
        }
    }
    # どの文字かの決め方は Search-Excel と同じ
    foreach ($n in @($doc.SelectNodes("//*[local-name()='rich'] | //*[local-name()='ser']/*[local-name()='tx']/*[local-name()='v'] | //*[local-name()='txData'][not(*[local-name()='f'])]/*[local-name()='v']"))) {
        if ($n.LocalName -eq 'rich') { $res = Invoke-ShapeTextReplace (Get-BodyParagraphs $n) } else { $res = Invoke-TextReplace @($n) }
        if ($res) { $result.Add($res); $edited = $true }
    }
    if ($edited) {
        # 新しい種類のグラフ（chartEx）のタイトルは、書式（cx:txPr）の中にも同じ文字の写しがある
        foreach ($n in @($doc.SelectNodes("//*[local-name()='txPr'][.//*[local-name()='t']]"))) { [void](Invoke-ShapeTextReplace (Get-BodyParagraphs $n)) }
        $Changes[$PartName.ToLowerInvariant()] = ConvertTo-XmlString $doc
    }
    foreach ($u in @((Get-PartRelationships -Package $Package -PartName $PartName) | Where-Object { $_.Kind -eq 'chartUserShapes' })) {
        $userDoc = Read-PartXmlForEdit -Package $Package -PartName $u.Target
        if ($null -eq $userDoc) { continue }
        $edited = $false
        foreach ($body in @($userDoc.SelectNodes("//*[local-name()='sp']/*[local-name()='txBody']"))) {
            $res = Invoke-ShapeTextReplace (Get-BodyParagraphs $body)
            if ($res) { $result.Add($res); $edited = $true }
        }
        if ($edited) { $Changes[$u.Target.ToLowerInvariant()] = ConvertTo-XmlString $userDoc }
    }
    return , $result
}

function Update-SmartArtText {
    #     SmartArt の文字（ノードごと）を置換する。Excel が表示に使う絵の写し（diagrams/drawingN.xml）の同じ文字も、同じように置換する。
    #     返り値: 置換したノードごとの @(置換前, 置換後)
    param($Package, [string] $PartName, $DrawingRels, [hashtable] $Changes)

    $result = New-Object System.Collections.Generic.List[object]
    $doc = Read-PartXmlForEdit -Package $Package -PartName $PartName
    if ($null -eq $doc) { return , $result }
    $nodes = @{}    # 置換前の文字 → 段落の数（同じ文字のノードは、同じように置換される）
    foreach ($t in @($doc.SelectNodes("//*[local-name()='pt']/*[local-name()='t']"))) {
        $paras = Get-BodyParagraphs $t
        $res = Invoke-ShapeTextReplace $paras
        if ($res) { $result.Add($res); $nodes[('{0}|{1}' -f $paras.Count, $res[0])] = $paras.Count }
    }
    if ($result.Count -eq 0) { return , $result }
    $Changes[$PartName.ToLowerInvariant()] = ConvertTo-XmlString $doc

    $ext = $doc.SelectSingleNode("//*[local-name()='dataModelExt']")
    if ($null -eq $ext) { return , $result }
    $rel = @($DrawingRels | Where-Object { $_.Id -eq $ext.GetAttribute('relId') })[0]
    if ($null -eq $rel) { return , $result }
    $picture = Read-PartXmlForEdit -Package $Package -PartName $rel.Target
    if ($null -eq $picture) { return , $result }
    $counts = @($nodes.Values | Sort-Object -Unique -Descending)
    $edited = $false
    foreach ($body in @($picture.SelectNodes("//*[local-name()='sp']/*[local-name()='txBody']"))) {
        # 1 つの図形に、いくつかのノードの文字が段落で並ぶことがあるので、ノードの分の段落ごとに置換する
        $paras = Get-BodyParagraphs $body
        $i = 0
        while ($i -lt $paras.Count) {
            $step = 1
            foreach ($n in $counts) {
                if ($i + $n -gt $paras.Count) { continue }
                $group = @($paras[$i..($i + $n - 1)])
                if (-not $nodes.ContainsKey(('{0}|{1}' -f $n, (Get-ShapeText (Get-ShapeTextLines $group))))) { continue }
                if (Invoke-ShapeTextReplace $group) { $edited = $true }
                $step = $n
                break
            }
            $i += $step
        }
    }
    if ($edited) { $Changes[$rel.Target.ToLowerInvariant()] = ConvertTo-XmlString $picture }
    return , $result
}

function Update-GraphicText {
    #     グラフ・SmartArt（a:graphic か、それを持つ要素）の文字を置換する。返り値: 置換した箇所ごとの @(置換前, 置換後)
    param($Package, $Node, $Rels, [hashtable] $Changes, [hashtable] $Shown)
    $none = New-Object System.Collections.Generic.List[object]
    $data = $Node.SelectSingleNode(".//*[local-name()='graphicData']")
    if ($null -eq $data) { return , $none }
    $chart = $data.SelectSingleNode("*[local-name()='chart']")
    $smartArt = $data.SelectSingleNode("*[local-name()='relIds']")
    $id = $null
    if ($chart) { $id = Get-RelationshipIdAttribute $chart }
    elseif ($smartArt) { foreach ($a in $smartArt.Attributes) { if ($a.LocalName -eq 'dm') { $id = $a.Value } } }
    if (-not $id) { return , $none }
    $target = @($Rels | Where-Object { $_.Id -eq $id })[0]
    if ($null -eq $target) { return , $none }
    if ($chart) { return , (Update-ChartText $Package $target.Target $Changes $Shown) }
    return , (Update-SmartArtText $Package $target.Target $Rels $Changes)
}

function Update-SheetShapes {
    #     シートの描画（drawingN.xml）の図形・テキストボックスと、グラフ・SmartArt の文字を置換する。返り値: 置換した箇所の記録（グラフ・SmartArt は、タイトルやノードごと）
    param($Package, $Rels, [string] $SheetName, [hashtable] $Changes)

    $items = New-Object System.Collections.Generic.List[object]
    foreach ($rel in @($Rels | Where-Object { $_.Kind -eq 'drawing' })) {
        $doc = Read-PartXmlForEdit -Package $Package -PartName $rel.Target
        if ($null -eq $doc) { continue }
        $edited = $false
        $drawingRels = $null
        foreach ($node in @($doc.SelectNodes("//*[local-name()='sp' or local-name()='graphicFrame']"))) {
            $found = @()
            if ($node.LocalName -eq 'sp') {
                $body = $node.SelectSingleNode("*[local-name()='txBody']")
                if ($null -eq $body) { continue }
                $res = Invoke-ShapeTextReplace (Get-BodyParagraphs $body)
                if (-not $res) { continue }
                $edited = $true
                $found = @(, $res)
            }
            else {
                if ($null -eq $drawingRels) { $drawingRels = Get-PartRelationships -Package $Package -PartName $rel.Target }
                $found = Update-GraphicText $Package $node $drawingRels $Changes
                if ($found.Count -eq 0) { continue }
            }
            # 互換用の代替表示（mc:Fallback）は同じ図形の写しなので、置換はするが記録はしない
            if ($node.SelectSingleNode("ancestor::*[local-name()='Fallback']")) { continue }
            $shapeName = $null
            $nv = $node.SelectSingleNode("*[local-name()='nvSpPr' or local-name()='nvGraphicFramePr']/*[local-name()='cNvPr']")
            if ($nv) { $shapeName = $nv.GetAttribute('name') }
            $cell = $null
            $from = $node.SelectSingleNode("ancestor::*[local-name()='twoCellAnchor' or local-name()='oneCellAnchor'][1]/*[local-name()='from']")
            if ($from) {
                $col = $from.SelectSingleNode("*[local-name()='col']"); $row = $from.SelectSingleNode("*[local-name()='row']")
                if ($col -and $row) { $cell = (ConvertTo-ColumnName ([int]$col.InnerText + 1)) + ([int]$row.InnerText + 1) }
            }
            foreach ($res in $found) { $items.Add((New-ReplaceItem $SheetName $cell '図形' $res[0] $res[1] $shapeName)) }
        }
        if ($edited) { $Changes[$rel.Target.ToLowerInvariant()] = ConvertTo-XmlString $doc }
    }
    return , $items
}

# ---------------------------------------------------------------- 1 ファイルの置換の計画


function Get-ReplacePlan {
    #     ファイルを読み、置換する箇所と、書き換えたパーツの内容を求める（ファイルはまだ書き換えない）
    param([string] $FilePath)

    $items = New-Object System.Collections.Generic.List[object]
    $changes = @{}
    $pkg = Open-ZipPackage -FilePath $FilePath
    try {
        $wbPart = 'xl/workbook.xml'
        foreach ($rel in (Get-PartRelationships -Package $pkg -PartName '')) { if ($rel.Kind -eq 'officeDocument') { $wbPart = $rel.Target; break } }
        $wbDoc = Read-PartXml -Package $pkg -PartName $wbPart
        if ($null -eq $wbDoc) { throw 'Excel ブックではありません（workbook.xml が見つかりません）' }
        $relById = @{}
        $sstPart = $null
        foreach ($rel in (Get-PartRelationships -Package $pkg -PartName $wbPart)) {
            $relById[$rel.Id] = $rel
            if ($rel.Kind -eq 'sharedStrings') { $sstPart = $rel.Target }
        }

        # 対象のシート（-SheetNamePattern などで外したシートの文字は変えない）
        $sheets = New-Object System.Collections.Generic.List[object]
        foreach ($s in $wbDoc.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
            $rel = $relById[(Get-RelationshipIdAttribute $s)]
            if ($null -eq $rel -or ($rel.Kind -ne 'worksheet' -and $rel.Kind -ne 'chartsheet' -and $rel.Kind -notmatch 'macrosheet')) { continue }
            $name = $s.GetAttribute('name')
            $state = $s.GetAttribute('state')
            $included = $true
            if ($SkipHiddenSheets -and ($state -eq 'hidden' -or $state -eq 'veryHidden')) { $included = $false }
            if ($SheetNamePattern -and $name -notmatch $SheetNamePattern) { $included = $false }
            if ($SheetNameExclude -and $name -match $SheetNameExclude) { $included = $false }
            $headers = @{}
            $sheetRels = $null
            if ($included) { $sheetRels = Get-PartRelationships -Package $pkg -PartName $rel.Target }
            if ($included -and $rel.Kind -ne 'chartsheet') { $headers = Get-TableHeaderCells $pkg $sheetRels }
            $sheets.Add([pscustomobject]@{ Name = $name; Part = $rel.Target; Included = $included; Headers = $headers; IsChart = ($rel.Kind -eq 'chartsheet'); Rels = $sheetRels; Text = $null })
        }
        $skippedHeaders = New-Object System.Collections.Generic.List[string]

        # ---- 値（共有文字列）: 置換した文字列を使っているセルを探す
        $repoint = @{}    # シートのパーツ → (セル番地 → 新しい共有文字列の番号)
        $sstDoc = $null
        $sstChanged = @{}
        if ($wantValue -and $sstPart) {
            $sstDoc = Read-PartXmlForEdit -Package $pkg -PartName $sstPart
            $siList = @($sstDoc.DocumentElement.SelectNodes("*[local-name()='si']"))
            for ($i = 0; $i -lt $siList.Count; $i++) {
                if (-not (Test-RichTextMatch $siList[$i])) { continue }
                $orig = $siList[$i].CloneNode($true)
                $res = Invoke-RichTextReplace $siList[$i]
                if ($res) { $sstChanged[$i] = [pscustomobject]@{ Before = $res[0]; After = $res[1]; Orig = $orig; New = $siList[$i]; In = New-Object System.Collections.Generic.List[object]; Out = 0 } }
            }
            if ($sstChanged.Count -gt 0) {
                foreach ($sh in $sheets) {
                    if ($sh.IsChart) { continue }
                    foreach ($x in (Get-SharedStringCells $pkg $sh $sstChanged)) {
                        if ($sh.Included -and $x.Ref -and -not $sh.Headers.ContainsKey($x.Ref)) { $sstChanged[$x.Index].In.Add(@($sh, $x.Ref)) }
                        else {
                            $sstChanged[$x.Index].Out++
                            if ($sh.Included -and $x.Ref) { $skippedHeaders.Add(('{0}!{1}' -f $sh.Name, $x.Ref)) }
                        }
                    }
                }
                $root = $sstDoc.DocumentElement
                $appended = 0
                foreach ($i in @($sstChanged.Keys | Sort-Object)) {
                    $c = $sstChanged[$i]
                    if ($c.In.Count -eq 0) { [void]$root.ReplaceChild($c.Orig, $c.New); continue }
                    if ($c.Out -gt 0) {
                        # 対象外のシートでも使っている文字列は元のまま残し、置換後の文字列を末尾に足して対象のセルだけ付け替える
                        [void]$root.ReplaceChild($c.Orig, $c.New)
                        [void]$root.AppendChild($c.New)
                        $newIndex = $siList.Count + $appended
                        $appended++
                        foreach ($x in $c.In) {
                            if (-not $repoint.ContainsKey($x[0].Part)) { $repoint[$x[0].Part] = @{} }
                            $repoint[$x[0].Part][$x[1]] = $newIndex
                        }
                    }
                    foreach ($x in $c.In) { $items.Add((New-ReplaceItem $x[0].Name $x[1] '値' $c.Before $c.After)) }
                }
                if (@($sstChanged.Values | Where-Object { $_.In.Count -gt 0 }).Count -gt 0) {
                    if ($appended -gt 0 -and $root.HasAttribute('uniqueCount')) { $root.SetAttribute('uniqueCount', [string]([int]$root.GetAttribute('uniqueCount') + $appended)) }
                    $changes[$sstPart.ToLowerInvariant()] = ConvertTo-XmlString $sstDoc
                }
            }
        }

        # ---- シートごと: セル内の文字列・共有文字列の付け替え・数式、コメント、図形
        $formulaChanged = $false
        $valueChanged = $items.Count -gt 0
        foreach ($sh in $sheets) {
            if (-not $sh.Included) { continue }
            if ($sh.IsChart) {
                # グラフシートは、グラフとグラフに置いた図形の文字だけ（Search-Excel と同じ）
                if ($wantShape) { foreach ($it in (Update-SheetShapes $pkg $sh.Rels $sh.Name $changes)) { $items.Add($it) } }
                continue
            }
            $raw = Get-SheetText $pkg $sh
            if ($null -eq $raw) { continue }
            $sh.Text = $null   # もう使わない
            $needCells = $repoint.ContainsKey($sh.Part) -or ($wantValue -and $raw.Contains('inlineStr')) -or ($wantFormula -and $raw -match '<(\w+:)?f[ >]')
            $needSheet = $needCells -or
                ($wantHeaderFooter -and $raw -match '<(\w+:)?(odd|even|first)(Header|Footer)>') -or (($wantValidation -or $wantFormula) -and $raw -match '<(\w+:)?dataValidation[ >]')
            if ($needSheet) {
                $doc = Read-PartXmlForEdit -Package $pkg -PartName $sh.Part
                $map = $repoint[$sh.Part]
                $edited = $false
                $cells = @()
                if ($needCells) { $cells = Get-SheetCells $doc }
                $shared = @{}
                if ($wantFormula) { $shared = Update-SharedFormulas $cells }
                foreach ($x in $cells) {
                    $c = $x.Cell; $ref = $x.Ref
                    if ($map -and $map.ContainsKey($ref)) {
                        $v = $c.SelectSingleNode("*[local-name()='v']")
                        $v.InnerText = [string]$map[$ref]
                        $edited = $true
                    }
                    if ($wantValue -and $c.GetAttribute('t') -eq 'inlineStr') {
                        $is = $c.SelectSingleNode("*[local-name()='is']")
                        if ($is -and $sh.Headers.ContainsKey($ref)) {
                            if (Test-AnyRuleMatch (ConvertFrom-OoxmlEscape $is.InnerText)) { $skippedHeaders.Add(('{0}!{1}' -f $sh.Name, $ref)) }
                        }
                        elseif ($is -and (Test-RichTextMatch $is)) {
                            $res = Invoke-RichTextReplace $is
                            if ($res) { $items.Add((New-ReplaceItem $sh.Name $ref '値' $res[0] $res[1])); $edited = $true; $valueChanged = $true }
                        }
                    }
                    if ($wantFormula) {
                        $res = $null
                        if ($shared.ContainsKey($ref)) { $res = $shared[$ref] }
                        else {
                            $f = $c.SelectSingleNode("*[local-name()='f']")
                            if ($f -and $f.InnerText) { $res = Invoke-TextReplace @($f) }
                        }
                        if ($res) { $items.Add((New-ReplaceItem $sh.Name $ref '数式' ('=' + $res[0]) ('=' + $res[1]))); $edited = $true; $formulaChanged = $true }
                    }
                }
                if ($wantHeaderFooter) {
                    foreach ($h in (Update-HeaderFooter $doc ([System.IO.Path]::GetFileName($FilePath)) $sh.Name)) { $items.Add((New-ReplaceItem $sh.Name $null 'ヘッダー・フッター' $h.Before $h.After $h.Name)); $edited = $true }
                }
                if ($wantValidation -or $wantFormula) {
                    foreach ($v in (Update-DataValidations $doc ([System.IO.Path]::GetFileName($FilePath)) $sh.Name)) { $items.Add((New-ReplaceItem $sh.Name $v.Cell '入力規則' $v.Before $v.After $v.Name)); $edited = $true }
                }
                if ($edited) { $changes[$sh.Part.ToLowerInvariant()] = ConvertTo-XmlString $doc }
            }

            if (-not $wantComment -and -not $wantShape) { continue }
            $rels = $sh.Rels
            if ($wantComment) {
                # スレッド形式のコメントは本文を置換する。互換用のメモにも同じ文字があるので、メモも置換して記録は 1 回だけにする
                $threaded = @{}
                foreach ($rel in @($rels | Where-Object { $_.Kind -eq 'threadedComment' })) {
                    $doc = Read-PartXmlForEdit -Package $pkg -PartName $rel.Target
                    if ($null -eq $doc) { continue }
                    $edited = $false
                    foreach ($tc in $doc.SelectNodes("//*[local-name()='threadedComment']")) {
                        $text = $tc.SelectSingleNode("*[local-name()='text']")
                        if ($null -eq $text) { continue }
                        $res = Invoke-TextReplace @($text) -Escaped
                        if ($res) { $items.Add((New-ReplaceItem $sh.Name $tc.GetAttribute('ref') 'コメント' $res[0] $res[1])); $edited = $true }
                        $threaded[$tc.GetAttribute('ref')] = $true
                    }
                    if ($edited) { $changes[$rel.Target.ToLowerInvariant()] = ConvertTo-XmlString $doc }
                }
                foreach ($rel in @($rels | Where-Object { $_.Kind -eq 'comments' })) {
                    $doc = Read-PartXmlForEdit -Package $pkg -PartName $rel.Target
                    if ($null -eq $doc) { continue }
                    $edited = $false
                    foreach ($cm in $doc.SelectNodes("//*[local-name()='commentList']/*[local-name()='comment']")) {
                        $text = $cm.SelectSingleNode("*[local-name()='text']")
                        if ($null -eq $text) { continue }
                        $res = Invoke-RichTextReplace $text
                        if (-not $res) { continue }
                        $edited = $true
                        if (-not $threaded.ContainsKey($cm.GetAttribute('ref'))) { $items.Add((New-ReplaceItem $sh.Name $cm.GetAttribute('ref') 'コメント' $res[0] $res[1])) }
                    }
                    if ($edited) { $changes[$rel.Target.ToLowerInvariant()] = ConvertTo-XmlString $doc }
                }
            }
            if ($wantShape) { foreach ($it in (Update-SheetShapes $pkg $rels $sh.Name $changes)) { $items.Add($it) } }
        }

        # ---- 数式を変えたとき・数式のあるブックでセルの文字を変えたときは、開いたときに再計算させる。
        #      保存されている計算結果は古く、指定しないと、置換したセルを参照する数式（=表紙!C3 など）が古い文字のまま表示されるため
        $recalculate = $formulaChanged
        if (-not $recalculate -and $valueChanged) {
            foreach ($sh in $sheets) { if (-not $sh.IsChart -and (Get-SheetText $pkg $sh) -match '<(\w+:)?f[ />]') { $recalculate = $true; break } }
        }
        if ($recalculate) {
            $entry = Get-PackageEntry -Package $pkg -PartName $wbPart
            $sr = New-Object System.IO.StreamReader($entry.Open())
            try { $wbXml = $sr.ReadToEnd() } finally { $sr.Dispose() }
            $changes[$wbPart.ToLowerInvariant()] = Set-FullCalcOnLoad $wbXml
        }
    }
    finally { $pkg.Zip.Dispose() }

    if ($skippedHeaders.Count -gt 0) {
        Write-Warning ("{0}: テーブルの見出しのセルは、テーブルの列名と一致している必要があるため置換しません: {1}" -f [System.IO.Path]::GetFileName($FilePath), (($skippedHeaders | Select-Object -Unique) -join ', '))
    }
    return [pscustomobject]@{ Items = $items; Changes = $changes }
}

# ---------------------------------------------------------------- Word（.docx / .docm）


$wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function Get-WordPieces {
    #     段落の文字の部分を、置換できる形（InnerText を書き換えられる部分の並び）にする。タブと改行も、文字の 1 つとして入れる（Search-Excel が一致させる文字と同じ）。
    #     書き換えた内容は Write-WordPieces で文書に戻す
    param($Paragraph, $Nsm)
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($n in (Get-WordTextNodes $Paragraph $Nsm)) {
        $text = "`n"
        if ($n.LocalName -eq 't') { $text = [string]$n.InnerText } elseif ($n.LocalName -eq 'tab') { $text = "`t" }
        $list.Add([pscustomobject]@{ InnerText = $text; Before = $text; Node = $n })
    }
    return , $list.ToArray()
}

function Write-WordPieces {
    #     置換した部分を、文書の要素（w:t・w:tab・w:br）に戻す。返り値: 文字を書き換えた、置換後も文書にある w:t（フィールドなどとのつながりを調べるため）
    param($Pieces, $Nsm)
    foreach ($p in $Pieces) {
        if ($p.InnerText -ceq $p.Before) { continue }
        $node = $p.Node
        # 改ページ・段組みの区切りは消さない
        if ($node.LocalName -eq 'br' -and @('page', 'column') -contains $node.GetAttribute('type', $wordNs)) { continue }
        $text = $p.InnerText.Replace("`r`n", "`n").Replace("`r", "`n")
        $kept = $node
        if ($node.LocalName -eq 't' -and $text.IndexOf([char]10) -lt 0 -and $text.IndexOf([char]9) -lt 0) { $node.InnerText = $text }
        else {
            $kept = $null
            foreach ($m in [regex]::Matches($text, '\t|\n|[^\t\n]+')) {
                $name = 't'
                if ($m.Value -eq "`t") { $name = 'tab' } elseif ($m.Value -eq "`n") { $name = 'br' }
                $new = $node.OwnerDocument.CreateElement($node.Prefix, $name, $wordNs)
                if ($name -eq 't') {
                    $new.InnerText = $m.Value
                    if ($null -eq $kept) { $kept = $new }
                }
                [void]$node.ParentNode.InsertBefore($new, $node)
            }
        }
        foreach ($t in @($node.ParentNode.SelectNodes('w:t', $Nsm))) {
            if ($t.InnerText -ne $t.InnerText.Trim()) { [void]$t.SetAttribute('space', $xmlNs, 'preserve') }
        }
        if ($kept -ne $node) { [void]$node.ParentNode.RemoveChild($node) }
        if ($null -eq $kept) { continue }

        # ルビを振った文字を変えたら、ふりがなが合わなくなるので、ルビを外して文字だけにする
        $ruby = $kept.SelectSingleNode('ancestor::w:ruby[1]', $Nsm)
        if ($ruby) {
            $run = $ruby.ParentNode
            foreach ($r in @($ruby.SelectNodes('w:rubyBase/*', $Nsm))) { [void]$run.ParentNode.InsertBefore($r, $run) }
            [void]$run.RemoveChild($ruby)
            if ($run.SelectNodes('*[not(self::w:rPr)]', $Nsm).Count -eq 0) { [void]$run.ParentNode.RemoveChild($run) }
        }
        $kept
    }
}

function Get-WordTextLines {
    #     テキストボックスの段落を、段落と、段落の中の改行で区切った行にする（Get-ShapeTextLines と同じ形）
    param($Paragraphs, $Nsm)
    $lines = New-Object System.Collections.Generic.List[object]
    foreach ($p in $Paragraphs) {
        $line = [pscustomobject]@{ Paragraph = $p; Br = $null; Nodes = (New-Object System.Collections.Generic.List[object]) }
        foreach ($piece in (Get-WordPieces $p $Nsm)) {
            if ($piece.InnerText -eq "`n" -and $piece.Node.LocalName -ne 't') {
                $lines.Add($line)
                $line = [pscustomobject]@{ Paragraph = $p; Br = $piece.Node; Nodes = (New-Object System.Collections.Generic.List[object]) }
            }
            else { $line.Nodes.Add($piece) }
        }
        $lines.Add($line)
    }
    return , $lines
}

function Remove-WordLine {
    #     文字が無くなった行を、改行（w:br）か段落ごと消す。
    #     絵やブックマークなどの入っている段落と、セルの最後の段落（消すと文書が壊れる）は、空のまま残す
    param($Lines, [int] $Index)
    $line = $Lines[$Index]
    $next = $null
    if ($Index + 1 -lt $Lines.Count -and $Lines[$Index + 1].Paragraph -eq $line.Paragraph) { $next = $Lines[$Index + 1] }
    if ($line.Br) { [void]$line.Br.ParentNode.RemoveChild($line.Br) }
    elseif ($next) { [void]$next.Br.ParentNode.RemoveChild($next.Br); $next.Br = $null }
    else {
        $p = $line.Paragraph
        if ($p.SelectNodes("*[local-name()!='pPr' and local-name()!='r' and local-name()!='proofErr'] | *[local-name()='r']/*[local-name()!='rPr' and local-name()!='t']").Count -gt 0) { return }
        if ($p.SelectNodes("preceding-sibling::*[1][local-name()='p'] | following-sibling::*[1][local-name()='p']").Count -eq 0) { return }
        [void]$p.ParentNode.RemoveChild($p)
    }
    $Lines.RemoveAt($Index)
}

function Get-WordFieldCodes {
    #     フィールドの結果として表示している文字（w:t）→ フィールドの種類と引数（「TITLE \* MERGEFORMAT」など。入れ子なら内側から順の配列）
    param($Doc, $Nsm)
    $map = @{}
    $open = New-Object System.Collections.Generic.List[object]
    foreach ($n in $Doc.SelectNodes('//w:fldChar | //w:instrText | //w:t', $Nsm)) {
        if ($n.LocalName -eq 'fldChar') {
            $type = $n.GetAttribute('fldCharType', $wordNs)
            if ($type -eq 'begin') { $open.Add([pscustomobject]@{ Code = ''; Result = $false }) }
            elseif ($open.Count -gt 0) { if ($type -eq 'separate') { $open[$open.Count - 1].Result = $true } elseif ($type -eq 'end') { $open.RemoveAt($open.Count - 1) } }
        }
        elseif ($n.LocalName -eq 'instrText') { if ($open.Count -gt 0) { $open[$open.Count - 1].Code += $n.InnerText } }
        else {
            $codes = New-Object System.Collections.Generic.List[string]
            for ($i = $open.Count - 1; $i -ge 0; $i--) { if ($open[$i].Result) { $codes.Add($open[$i].Code.Trim()) } }
            foreach ($f in $n.SelectNodes('ancestor::w:fldSimple', $Nsm)) { $codes.Add($f.GetAttribute('instr', $wordNs).Trim()) }
            if ($codes.Count -gt 0) { $map[$n] = $codes.ToArray() }
        }
    }
    return $map
}

# 文書のプロパティ → @(パーツ, 要素の名前, 画面での名前)
$wordProperties = @{
    title = @('docProps/core.xml', 'title', 'タイトル'); subject = @('docProps/core.xml', 'subject', '件名'); keywords = @('docProps/core.xml', 'keywords', 'キーワード')
    comments = @('docProps/core.xml', 'description', 'コメント'); category = @('docProps/core.xml', 'category', '分類')
    company = @('docProps/app.xml', 'Company', '会社名'); manager = @('docProps/app.xml', 'Manager', '管理者')
}

function Update-WordSources {
    #     置換した文字のうち、別のところから表示しているものは、開いたとき・更新したときに元の文字に戻るので、元のほうも置換する:
    #     文書のプロパティ・カスタム XML とつながった内容コントロール（w:dataBinding。表紙のタイトルなど）と、プロパティを表示するフィールド（TITLE・DOCPROPERTY など）。
    #     ほかの文書やファイル名などから表示しているフィールドは直せないので、名前を Unfixed に足す。返り値: 置換したプロパティの記録
    param($Package, $Doc, $Nsm, $Nodes, [hashtable] $Sources, [hashtable] $Unfixed)

    $wanted = New-Object System.Collections.Generic.List[object]    # @{ Part; Find（要素を探す処理）; Label }
    $fields = $null
    foreach ($t in $Nodes) {
        if ($null -eq $t.ParentNode) { continue }
        foreach ($sdt in $t.SelectNodes('ancestor::w:sdt', $Nsm)) {
            $binding = $sdt.SelectSingleNode('w:sdtPr/w:dataBinding', $Nsm)
            if ($null -eq $binding) { continue }
            $id = $binding.GetAttribute('storeItemID', $wordNs)
            $part = $null
            if ($id -eq '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}') { $part = 'docProps/core.xml' }
            elseif ($id -eq '{6668398D-A668-4E3E-A5EB-62B293D839F1}') { $part = 'docProps/app.xml' }
            else {
                foreach ($name in @($Package.Entries.Keys | Where-Object { $_ -match '^customxml/itemprops\d+\.xml$' })) {
                    if ((Read-PartXml -Package $Package -PartName $name).DocumentElement.GetAttribute('itemID', 'http://schemas.openxmlformats.org/officeDocument/2006/customXml') -eq $id) { $part = $name -replace 'itemprops(\d+)\.xml$', 'item$1.xml' }
                }
            }
            if ($part) { $wanted.Add([pscustomobject]@{ Part = $part; XPath = $binding.GetAttribute('xpath', $wordNs); Prefixes = $binding.GetAttribute('prefixMappings', $wordNs); Label = $null }) }
        }
        if ($null -eq $fields) { $fields = Get-WordFieldCodes $Doc $Nsm }
        foreach ($code in @($fields[$t])) {
            if (-not $code) { continue }
            $words = @([regex]::Matches($code, '"([^"]*)"|(\S+)') | ForEach-Object { $_.Groups[1].Value + $_.Groups[2].Value })
            $kind = $words[0].ToUpperInvariant()
            $key = $kind.ToLowerInvariant()
            if ($kind -eq 'DOCPROPERTY' -and $words.Count -gt 1) { $key = $words[1].ToLowerInvariant() }
            if (@('TITLE', 'SUBJECT', 'KEYWORDS', 'COMMENTS', 'DOCPROPERTY') -contains $kind) {
                if ($wordProperties.ContainsKey($key)) { $wanted.Add([pscustomobject]@{ Part = $wordProperties[$key][0]; XPath = ("//*[local-name()='{0}']" -f $wordProperties[$key][1]); Prefixes = ''; Label = $wordProperties[$key][2] }) }
                elseif ($words.Count -gt 1) { $wanted.Add([pscustomobject]@{ Part = 'docProps/custom.xml'; XPath = ("//*[local-name()='property'][translate(@name,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz')='{0}']/*" -f $key.Replace("'", '')); Prefixes = ''; Label = $words[1] }) }
            }
            elseif (@('FILENAME', 'AUTHOR', 'LASTSAVEDBY', 'USERNAME', 'USERINITIALS', 'USERADDRESS', 'TEMPLATE', 'INFO', 'DOCVARIABLE', 'MERGEFIELD', 'LINK', 'INCLUDETEXT', 'DATABASE') -contains $kind) { $Unfixed[$kind] = $true }
        }
    }

    foreach ($w in $wanted) {
        $key = $w.Part.ToLowerInvariant()
        if (-not $Sources.ContainsKey($key)) { $Sources[$key] = [pscustomobject]@{ Doc = (Read-PartXmlForEdit -Package $Package -PartName $w.Part); Changed = $false; Done = @{} } }
        $source = $Sources[$key]
        if ($null -eq $source.Doc) { continue }
        $names = New-Object System.Xml.XmlNamespaceManager($source.Doc.NameTable)
        foreach ($m in [regex]::Matches($w.Prefixes, "xmlns:([\w.-]+)\s*=\s*(?:'([^']*)'|""([^""]*)"")")) { $names.AddNamespace($m.Groups[1].Value, $m.Groups[2].Value + $m.Groups[3].Value) }
        # 書き方のおかしい XPath は、Word も読めない（つながっていないのと同じ）
        try { $node = $source.Doc.SelectSingleNode($w.XPath, $names) } catch { $node = $null }
        if ($null -eq $node -or $node.SelectNodes('*').Count -gt 0) { continue }
        # カスタムのプロパティのうち、数値や日付は変えない
        if ($key -eq 'docprops/custom.xml' -and @('lpwstr', 'lpstr', 'bstr') -notcontains $node.LocalName) { continue }
        # いくつものところに表示していても、置換するのは 1 回だけ
        if ($source.Done.ContainsKey($node)) { continue }
        $source.Done[$node] = $true
        $res = Invoke-StringReplace ([string]$node.InnerText)
        if (-not $res) { continue }
        $node.InnerText = $res[1]
        $source.Changed = $true
        $label = $w.Label
        if (-not $label) { foreach ($p in $wordProperties.Values) { if ($p[0] -eq $w.Part -and $p[1] -eq $node.LocalName) { $label = $p[2] } } }
        if ($label) { New-ReplaceItem '文書のプロパティ' $label 'プロパティ' $res[0] $res[1] }
    }
}

function Test-WordPartIncluded {
    #     -SheetNamePattern・-SheetNameExclude は、Word では部分の名前（本文・ヘッダーなど）で見る（Search-Excel と同じ）
    param([string] $Name)
    if ($SheetNamePattern -and $Name -notmatch $SheetNamePattern) { return $false }
    if ($SheetNameExclude -and $Name -match $SheetNameExclude) { return $false }
    return $true
}

function Get-WordReplacePlan {
    #     Word の文書を読み、置換する箇所と、書き換えたパーツの内容を求める（ファイルはまだ書き換えない）。
    #     置換する文字の選び方と場所の書き方は Search-Excel -IncludeWord と同じ
    param([string] $FilePath)

    $items = New-Object System.Collections.Generic.List[object]
    $changes = @{}
    $sources = @{}
    $unfixed = @{}
    $charts = New-Object System.Collections.Generic.List[string]    # 元の表に置換前の文字が残るグラフ
    $pkg = Open-ZipPackage -FilePath $FilePath
    try {
        $commentAt = @{}   # コメントの番号 → 本文の場所
        foreach ($part in (Get-WordParts $pkg -ForEdit)) {
            if (-not (Test-WordPartIncluded $part.Name)) { continue }
            $nsm = New-WordNamespaceManager $part.Doc
            $written = New-Object System.Collections.Generic.List[object]
            $edited = $false
            $kind = '段落'; $want = $wantValue
            if ($part.Name -eq 'ヘッダー' -or $part.Name -eq 'フッター') { $kind = 'ヘッダー・フッター'; $want = $wantHeaderFooter }

            foreach ($b in @(Get-WordBlocks $part.Doc $nsm)) {
                if ($wantComment -and $part.Name -eq '本文') {
                    foreach ($c in $b.Node.SelectNodes('.//w:commentRangeStart | .//w:commentReference', $nsm)) { $id = $c.GetAttribute('id', $wordNs); if (-not $commentAt.ContainsKey($id)) { $commentAt[$id] = $b.Cell } }
                }
                if (-not $want) { continue }
                if ($b.Kind -eq '表') { $itemKind = '表' } else { $itemKind = $kind }
                foreach ($cell in $b.Paragraphs) {
                    foreach ($p in $cell) {
                        $pieces = Get-WordPieces $p $nsm
                        $res = Invoke-TextReplace $pieces
                        if (-not $res) { continue }
                        $edited = $true
                        foreach ($t in @(Write-WordPieces $pieces $nsm)) { $written.Add($t) }
                        $items.Add((New-ReplaceItem $part.Name $b.Cell $itemKind $res[0].Trim() $res[1].Trim()))
                    }
                }
            }

            if ($wantShape -and ($part.Name -eq '本文' -or $want)) {
                # 互換用の写し（mc:Fallback）も同じように置換する（記録は 1 回だけ）
                $boxes = @(Get-WordTextBoxes $part.Doc $nsm) + @($part.Doc.SelectNodes('//w:txbxContent[ancestor::mc:Fallback]', $nsm) | ForEach-Object { [pscustomobject]@{ Name = $null; Node = $_ } })
                foreach ($box in $boxes) {
                    $lines = Get-WordTextLines (Get-WordTextBoxParagraphs $box.Node $nsm) $nsm
                    $pieces = @($lines | ForEach-Object { $_.Nodes })
                    $res = Invoke-LinesReplace $lines 'Remove-WordLine'
                    if (-not $res) { continue }
                    $edited = $true
                    foreach ($t in @(Write-WordPieces $pieces $nsm)) { $written.Add($t) }
                    if ($box.Name) { $items.Add((New-ReplaceItem $part.Name $box.Name '図形' $res[0] $res[1] $box.Name)) }
                }
                $rels = $null
                foreach ($g in @(Get-WordGraphics $part.Doc)) {
                    if ($null -eq $rels) { $rels = Get-PartRelationships -Package $pkg -PartName $part.Part }
                    $shown = @{}
                    foreach ($res in (Update-GraphicText $pkg $g.Node $rels $changes $shown)) { $items.Add((New-ReplaceItem $part.Name $g.Name '図形' $res[0] $res[1] $g.Name)) }
                    if ($shown.Count -gt 0) { $charts.Add($g.Name) }
                }
            }

            if (-not $edited) { continue }
            foreach ($it in @(Update-WordSources $pkg $part.Doc $nsm $written $sources $unfixed)) { $items.Add($it) }
            $changes[$part.Part.ToLowerInvariant()] = ConvertTo-XmlString $part.Doc
        }

        if ($wantComment -and (Test-WordPartIncluded '本文')) {
            $doc = Read-PartXmlForEdit -Package $pkg -PartName 'word/comments.xml'
            if ($null -ne $doc) {
                $nsm = New-WordNamespaceManager $doc
                $edited = $false
                foreach ($cm in $doc.SelectNodes('//w:comment', $nsm)) {
                    foreach ($p in $cm.SelectNodes('.//w:p', $nsm)) {
                        $pieces = Get-WordPieces $p $nsm
                        $res = Invoke-TextReplace $pieces
                        if (-not $res) { continue }
                        $null = @(Write-WordPieces $pieces $nsm)
                        $edited = $true
                        $items.Add((New-ReplaceItem '本文' ([string]$commentAt[$cm.GetAttribute('id', $wordNs)]) 'コメント' $res[0].Trim() $res[1].Trim() $cm.GetAttribute('author', $wordNs)))
                    }
                }
                if ($edited) { $changes['word/comments.xml'] = ConvertTo-XmlString $doc }
            }
        }
        foreach ($name in @($sources.Keys)) { if ($sources[$name].Changed) { $changes[$name] = ConvertTo-XmlString $sources[$name].Doc } }
    }
    finally { $pkg.Zip.Dispose() }

    if ($unfixed.Count -gt 0) {
        Write-Warning ('{0}: ファイル名や、ほかの文書などから表示している文字（フィールド {1}）も置換しますが、Word で更新すると元の文字に戻ります' -f [System.IO.Path]::GetFileName($FilePath), ((@($unfixed.Keys) | Sort-Object) -join '・'))
    }
    if ($charts.Count -gt 0) {
        Write-Warning ('{0}: グラフの系列名・項目名（{1}）も置換しますが、グラフの元の表は変えません。Word でグラフの「データの編集」をすると元の文字に戻るので、元の表も直してください' -f [System.IO.Path]::GetFileName($FilePath), ($charts -join '、'))
    }
    return [pscustomobject]@{ Items = $items; Changes = $changes }
}

function Get-FileStamp {
    #     ファイルの更新日時と大きさ。置換する箇所を調べた後に、ファイルが保存し直されていないかを確かめるのに使う
    param([string] $FilePath)
    $info = New-Object System.IO.FileInfo($FilePath)
    return '{0}|{1}' -f $info.LastWriteTimeUtc.Ticks, $info.Length
}

function Assert-FileUnchanged {
    #     置換する箇所を調べた後に、ほかの人の保存や OneDrive・SharePoint の同期でファイルが更新されていたら例外にする。
    #     調べたときの内容から求めたパーツを新しい内容に書き込むと、共有文字列の番号がずれるなどして文字が変わったり、ファイルが壊れたりする
    param([string] $FilePath, [string] $Stamp)
    if ((Get-FileStamp $FilePath) -ne $Stamp) {
        throw '置換する箇所を調べた後にファイルが更新されたため、書き換えていません（ほかの人の保存や OneDrive・SharePoint の同期など）。もう一度実行してください'
    }
}

function Get-FileSignature {
    # 先頭 4 バイトで実体を判定する（パスワード付きのファイルは中身が暗号化された OLE 形式になる）
    param([string] $FilePath)
    $fs = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
    try {
        $buf = New-Object byte[] 4
        if ($fs.Read($buf, 0, 4) -lt 4) { return 'Unknown' }
        if ($buf[0] -eq 0x50 -and $buf[1] -eq 0x4B) { return 'Zip' }
        if ($buf[0] -eq 0xD0 -and $buf[1] -eq 0xCF) { return 'Ole' }
        return 'Unknown'
    }
    finally { $fs.Dispose() }
}

# ---------------------------------------------------------------- 実行


$files = New-Object System.Collections.Generic.List[object]
$seen = @{}
# -BackupDir の中（前に残したファイル）は置換しない。名前の先頭が同じだけのフォルダ（「旧版」に対する「旧版_資料」など）は置換する
$backupPrefix = $null
if ($BackupDir) { $backupPrefix = $BackupDir.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar }
$markerOf = @{}
$keptFolders = @{}   # 前に書き換える前のファイルを残したフォルダ（中は書き換えない）
$oldFormat = @{}     # 古い形式のため扱わないファイル
$oldWord = @{}       # 古い形式（.doc）のため扱わない Word の文書
$wordFiles = @{}     # Word の文書（-IncludeWord が無いので扱わない）
foreach ($p in $Path) {
    $found = @(Get-PathItem $p)
    if ($found.Count -eq 0) { Write-Warning "見つかりません: $p"; continue }
    foreach ($item in $found) {
        if ($item.PSIsContainer) {
            $root = $item.FullName.TrimEnd('\', '/')
            $list = Get-FolderFile $item.FullName -NoRecurse:$NoRecurse
        }
        else {
            $root = [System.IO.Path]::GetDirectoryName($item.FullName)
            $list = @($item)
        }
        foreach ($f in $list) {
            if ($f.Extension -eq '.doc' -and -not $f.Name.StartsWith('~$')) { $oldWord[$f.FullName] = $f.FullName.Substring($root.Length).TrimStart('\', '/') }
            if (@('.xls', '.xlsb') -contains $f.Extension -and -not $f.Name.StartsWith('~$')) { $oldFormat[$f.FullName] = $f.FullName.Substring($root.Length).TrimStart('\', '/') }
            if ($f.Name.StartsWith('~$')) { continue }
            $isWord = Test-WordPath $f.FullName
            if (-not $isWord -and @('.xlsx', '.xlsm', '.xltx', '.xltm') -notcontains $f.Extension) { continue }
            if ($backupPrefix -and $f.FullName.StartsWith($backupPrefix, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($OutXlsx -and [string]::Equals($f.FullName, $OutXlsx, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($seen.ContainsKey($f.FullName)) { continue }
            if ($item.PSIsContainer) {
                $kept = Get-BackupFolderOf $f.FullName $root $markerOf
                if ($kept) { $keptFolders[$kept] = $true; continue }
            }
            if ($isWord -and -not $IncludeWord) { $wordFiles[$f.FullName] = $f.FullName.Substring($root.Length).TrimStart('\', '/'); continue }
            $seen[$f.FullName] = $true
            $files.Add([pscustomobject]@{ Info = $f; Root = $root; Relative = $f.FullName.Substring($root.Length).TrimStart('\', '/'); IsWord = $isWord })
        }
    }
}
if ($keptFolders.Count -gt 0) { Write-Host ('前に残した「書き換える前のファイル」のフォルダの中は、書き換えません: {0}' -f ((@($keptFolders.Keys) | Sort-Object) -join '、')) }
Write-OldFormatNotice $oldFormat '置換していない'
Write-OldFormatNotice $oldWord '置換していない' -Word
if ($wordFiles.Count -gt 0) { Write-Warning ('Word の文書は置換していません（{0} 件）: {1}。Word も置換するときは、-IncludeWord（画面では「Word の文書も置き換える」）を付けてください' -f $wordFiles.Count, (Join-FileName $wordFiles.Values)) }
if ($files.Count -eq 0) { Write-Warning ('対象の Excel ファイル（.xlsx / .xlsm）{0}がありません。' -f $(if ($IncludeWord) { 'と Word の文書（.docx / .docm）' })); return }
$backupFolders = Get-BackupFolderNames $files.ToArray()
$renamed = New-Object System.Collections.Generic.List[string]   # 前に残したファイルと名前が同じため、番号を付けて残したもの

# ---- まず全ファイルを読んで、置換する箇所を求める（ファイルはまだ変えない）
$results = New-Object System.Collections.Generic.List[object]
$plans = New-Object System.Collections.Generic.List[object]
$newResult = {
    param($Entry, $Item, [string] $Result, [string] $Detail)
    $r = [pscustomobject]@{
        File = $Entry.Relative; Location = ''; Sheet = ''; Cell = ''; Kind = ''; Before = ''; After = ''; Name = ''
        Result = $Result; Detail = $Detail; Change = $Detail; Path = $Entry.Info.FullName
    }
    if ($Item) {
        foreach ($k in @('Location', 'Sheet', 'Cell', 'Kind', 'Before', 'After', 'Name')) { $r.$k = $Item.$k }
        $short = { param($t) if ($t.Length -gt 40) { $t.Substring(0, 40) + '…' } else { $t } }
        $r.Change = '{0} → {1}' -f (& $short $Item.Before), (& $short $Item.After)
    }
    $r.PSObject.TypeNames.Insert(0, 'ReplaceExcel.Item')
    return $r
}
$index = 0
$progressWatch = [System.Diagnostics.Stopwatch]::StartNew()   # 進み具合を最後に出してからの時間（表示にも時間がかかるので、0.2 秒おきに出す）
foreach ($entry in $files) {
    $index++
    if ($index -eq 1 -or $progressWatch.ElapsedMilliseconds -ge 200 -or $entry.Info.Length -gt 1MB) {
        Write-Progress -Activity '置換する箇所を探しています' -Status ("{0}/{1}  {2}" -f $index, $files.Count, $entry.Relative) -PercentComplete ([int](100 * $index / $files.Count))
        $progressWatch.Restart()
    }
    try {
        if ((Get-FileSignature $entry.Info.FullName) -ne 'Zip') { $results.Add((& $newResult $entry $null 'スキップ' 'パスワードで保護されているか、Excel・Word のファイルではないため読めません')); continue }
        # 読む前の更新日時と大きさ（書き換える直前に、変わっていないかを確かめる）
        $stamp = Get-FileStamp $entry.Info.FullName
        if ($entry.IsWord) { $plan = Get-WordReplacePlan $entry.Info.FullName } else { $plan = Get-ReplacePlan $entry.Info.FullName }
        if ($plan.Items.Count -eq 0) { continue }
        if ($entry.Info.IsReadOnly) {
            # 確定版などで意図的に読み取り専用にしていることが多いので、書き換えない
            $results.Add((& $newResult $entry $null 'スキップ' ('読み取り専用のファイルです（一致した箇所: {0} か所）' -f $plan.Items.Count)))
            continue
        }
        $plans.Add([pscustomobject]@{ Entry = $entry; Plan = $plan; Stamp = $stamp })
    }
    catch {
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        $msg = $ex.Message
        if ($ex -is [System.IO.InvalidDataException]) { $msg = "ファイルが壊れているか、Excel・Word の形式ではありません（$msg）" }
        $results.Add((& $newResult $entry $null '失敗' $msg))
        Write-Warning ("{0}: {1}" -f $entry.Relative, $msg)
    }
}
Write-Progress -Activity '置換する箇所を探しています' -Completed

$total = 0
foreach ($p in $plans) { $total += $p.Plan.Items.Count }
Write-Host ''
if ($total -eq 0) {
    Write-Host ("{0} ファイルを調べました。置換する箇所はありません。" -f $files.Count)
    $results
    return
}

# ---- 置換する箇所を見せてから、まとめて確認する
if ($ListPath) { Write-Host ("置換リスト: {0}（{1} 件）" -f $ListPath, $script:Rules.Count) }
Write-Host ("{0} ファイル・{1} か所を置換します。" -f $plans.Count, $total)
$shown = 0
foreach ($p in $plans) {
    foreach ($it in $p.Plan.Items) {
        if ($shown -ge 20) { break }
        Write-Host ("  {0}  {1}  {2}: {3} → {4}" -f $p.Entry.Relative, $it.Location, $it.Kind, $it.Before, $it.After)
        $shown++
    }
}
if ($total -gt $shown) { Write-Host ("  …ほか {0} か所" -f ($total - $shown)) }

$go = $true
if (-not $WhatIfPreference -and -not $Force) {
    $go = $PSCmdlet.ShouldContinue(('{0} ファイル・{1} か所を置換します。よろしいですか？' -f $plans.Count, $total), '置換の確認')
}

foreach ($p in $plans) {
    $entry = $p.Entry
    $result = '置換予定'
    $detail = ''
    if (-not $go) { $result = '中止' }
    elseif ($PSCmdlet.ShouldProcess($entry.Relative, ('{0} か所を置換' -f $p.Plan.Items.Count))) {
        try {
            if (Test-FileLocked $entry.Info.FullName) { throw 'ファイルを開いているため書き換えられません（Excel や Word で閉じてから実行してください）' }
            Assert-FileUnchanged $entry.Info.FullName $p.Stamp
            if ($BackupDir) {
                $numbered = Save-BackupFile $entry $BackupDir $backupFolders 'Replace-Excel.ps1'
                if ($numbered) { $renamed.Add($numbered) }
                # 残しているあいだに更新されたときも書き換えない
                Assert-FileUnchanged $entry.Info.FullName $p.Stamp
            }
            Save-ZipPackage -FilePath $entry.Info.FullName -Changes $p.Plan.Changes
            if ($BackupDir) { Complete-BackupRecord $BackupDir $entry.Info.FullName }
            $result = '置換'
        }
        catch {
            $ex = $_.Exception
            while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
            $result = '失敗'
            $detail = $ex.Message
            Write-Warning ("{0}: {1}" -f $entry.Relative, $detail)
        }
    }
    foreach ($it in $p.Plan.Items) {
        $r = & $newResult $entry $it $result $detail
        $results.Add($r)
    }
}

$results

if ($OutXlsx) {
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($r in $results) {
        $row = @{ Values = @($r.File, $r.Location, $r.Kind, $r.Result, $r.Before, $r.After, $r.Detail) }
        if ($r.Sheet) {
            $loc = ''
            if ($r.Cell -and -not (Test-WordPath $r.Path)) { $loc = "'{0}'!{1}" -f $r.Sheet.Replace("'", "''"), $r.Cell }
            $row.Link = @{ Column = 1; Path = $r.Path; Location = $loc }
        }
        $rows.Add($row)
    }
    try {
        Export-Workbook -FilePath $OutXlsx -Sheets @(@{
            Name = '置換結果'
            Columns = @(@{ Header = 'ファイル'; Width = 36 }, @{ Header = '場所'; Width = 20 }, @{ Header = '種類'; Width = 9 }, @{ Header = '結果'; Width = 9 },
                @{ Header = '置換前'; Width = 45 }, @{ Header = '置換後'; Width = 45 }, @{ Header = '詳細'; Width = 30 })
            Rows = $rows
        })
    }
    catch {
        Write-Warning ("結果を保存できませんでした（同名のファイルを Excel で開いていませんか）: {0} : {1}" -f $OutXlsx, $_.Exception.Message)
        $OutXlsx = $null
    }
}

Write-Host ''
$counts = $results | Group-InOrder Result | ForEach-Object { '{0} {1}' -f $_.Name, $_.Count }
Write-Host ("{0} ファイルを調べました: {1}" -f $files.Count, ($counts -join ' / '))
if ($BackupDir -and @($results | Where-Object Result -eq '置換').Count -gt 0) { Write-Host "置換前のファイル: $BackupDir" }
if ($renamed.Count -gt 0) { Write-Host ('  前に残したファイルと名前が同じため、上書きせずに番号を付けて残したもの: {0}' -f ($renamed -join '、')) }
if ($OutXlsx) { Write-Host "結果を保存しました: $OutXlsx" }

# .SYNOPSIS
#     複数の Excel ファイル（-IncludeWord で Word の文書も）の文字を一括で置換します（Excel・Word 不要）。
#
# .DESCRIPTION
#     Search-Excel.ps1 と同じ指定で、セルの値・コメント・図形（グラフ・SmartArt も）の文字・ヘッダー／フッター・入力規則のリスト
#     （-Target Formula で数式も）を置換します。
#     システム名・版数・旧称の書き換えなどに使えます。
#
#     まず全ファイルを調べて置換する箇所を表示し、確認してから書き換えます（-WhatIf なら表示だけ、-Force なら確認なし）。
#     文字列の一部だけに付けた書式（赤字・太字など）は、置換していない文字ではそのまま保ちます。
#     置換後の文字の一部として一致した箇所は置換しません（「ユーザ」→「ユーザー」を何度実行しても「ユーザーー」にならない）。
#     -ListPath で、CSV の置換リストに沿って複数の置換をまとめて行えます。
#     書き換えるのは置換した文字を含むパーツだけで、ほかの部分はそのままです。
#     数式のあるブックは、開いたときに再計算されるようにします（置換したセルを参照する数式が、古い文字のまま表示されないように）。
#
#     読み取り専用のファイル、パスワード付きのファイルは書き換えません。Excel で開いているファイルは失敗として知らせます。
#     確認を待つあいだなどにファイルが更新されたとき（ほかの人の保存や OneDrive・SharePoint の同期）も、書き換えずに失敗として知らせます。
#
# .PARAMETER Pattern
#     置換する文字（正規表現）。-SimpleMatch を付けると、そのままの文字として扱います。
#
# .PARAMETER Replacement
#     置換後の文字。正規表現のときは $1 などで一致した部分を使えます（-SimpleMatch のときはそのままの文字）。空文字なら削除します。
#     正規表現のときは、\L$0 で一致した文字を小文字に、\U$0 で大文字にできます（\L$1・\U$1 なども可。すぐ後ろの $ の 1 つだけに効きます）。
#
# .PARAMETER ListPath
#     置換リストの CSV。複数の置換をまとめて行います（-Pattern / -Replacement の代わり）。
#     「置換前」「置換後」の列が必要で、「正規表現」の列が ○ / 1 / true の行は正規表現として扱います（UTF-8 / Shift_JIS）。
#     Test-ExcelTerms.ps1 -OutCsv で作った置換リストをそのまま使えます。
#
# .PARAMETER Path
#     対象のファイルまたはフォルダ（複数可・ワイルドカード可）。既定はカレントフォルダ。
#
# .PARAMETER SimpleMatch
#     Pattern を正規表現ではなく、そのままの文字として扱います。
#
# .PARAMETER CaseSensitive
#     英字の大文字と小文字を区別します。
#
# .PARAMETER Target
#     置換する対象。Value（セルの文字列）/ Formula（数式）/ Comment（コメント）
#     / Shape（図形・テキストボックスの文字と、グラフのタイトルなどに書き込んだ文字・SmartArt の文字）/ HeaderFooter（ヘッダー・フッター）/ Validation（入力規則のリストとメッセージ）。
#     既定は Formula 以外のすべて。数式を置換すると、開いたときに再計算されるようにします。
#     共有数式（コピーした数式）は、写しのセルもそれぞれの位置の数式で置換します。一部のセルだけが変わるときは、
#     各セルに数式を書いて共有をやめます。入力規則のうち、ほかのシートの範囲を参照するリストや条件の数式は
#     Formula を指定したときに置換します。ヘッダー・フッターの書式（フォントなど）とページ番号などの項目はそのままです。
#     図形・グラフ・SmartArt は、改行をまたぐ文字も置換します（「受注↵管理」の「受注管理」を「販売管理」にすると「販売↵管理」）。
#
# .PARAMETER IncludeWord
#     Word の文書（.docx / .docm）も置換します。Target の Value は本文・表・脚注、HeaderFooter はヘッダー・フッター、
#     Comment はコメント、Shape はテキストボックス・グラフ・SmartArt です。-SheetNamePattern と -SheetNameExclude は、本文・ヘッダーなどの部分の名前で見ます。
#     付けないときは、置換していない Word の文書の名前を知らせます。古い形式（.doc）は置換できないので、あれば名前を知らせます。
#
# .PARAMETER NoRecurse
#     フォルダを指定したとき、サブフォルダを見ません。
#
# .PARAMETER SkipHiddenSheets
#     非表示のシートは置換しません。
#
# .PARAMETER SheetNamePattern
#     この正規表現に一致する名前のシートだけを置換します。
#
# .PARAMETER SheetNameExclude
#     この正規表現に一致する名前のシートは置換しません。
#
# .PARAMETER BackupDir
#     書き換える前のファイルを、このフォルダに同じ相対パスで残します。
#     -Path に別々のフォルダ（ファイルならそのフォルダ）を指定したときは、そのフォルダの名前のフォルダ（同じ名前があれば「第1回 (2)」）に分けます。
#     前に残したファイルと名前が同じときは上書きせず、「見積書 (2).xlsx」のように番号を付けて残します。
#     このフォルダには印のファイル「書き換える前のファイル.txt」を置きます（設計書を読むツールは、印のあるフォルダを読みません）。
#
# .PARAMETER Force
#     確認せずに置換します。
#
# .PARAMETER OutXlsx
#     置換した（する）箇所の一覧を、該当セルへのリンク付きで xlsx に保存します。
#
# .EXAMPLE
#     # Word の文書も一緒に置換する
#     .\Replace-Excel.ps1 '受注管理システム' '販売管理システム' D:\設計書 -SimpleMatch -IncludeWord -BackupDir D:\置換前
#
# .EXAMPLE
#     # まず -WhatIf で置換する箇所を確かめる
#     .\Replace-Excel.ps1 '受注管理システム' '販売管理システム' D:\設計書 -SimpleMatch -WhatIf
#
# .EXAMPLE
#     # 確認してから置換し、元のファイルを残す
#     .\Replace-Excel.ps1 '受注管理システム' '販売管理システム' D:\設計書 -SimpleMatch -BackupDir D:\置換前
#
# .EXAMPLE
#     # 置換リスト（Test-ExcelTerms.ps1 -OutCsv で作ったものなど）でまとめて置換する
#     .\Replace-Excel.ps1 -ListPath D:\置換リスト.csv -Path D:\設計書 -WhatIf
#
# .EXAMPLE
#     # 正規表現: 「第1.0版」→「第1.1版」のように版数だけを書き換える（表紙シートだけ）
#     .\Replace-Excel.ps1 '第(\d+)\.0版' '第$1.1版' D:\設計書 -SheetNamePattern '^表紙$'
#
# .EXAMPLE
#     # ORDER_ID・T_ORDER のような語を小文字にする（\U$0 なら大文字）
#     .\Replace-Excel.ps1 '[A-Z][A-Z0-9]*_[A-Z0-9_]+' '\L$0' D:\設計書 -WhatIf
#
# .NOTES
#     要件: PowerShell 5.1 以降。.xlsx / .xlsm（.xltx / .xltm）が対象で、.xls / .xlsb は置換できません。
#     シート名、名前の定義、数値・日付のセルは置換しません。改行をまたぐ文字を置換するのは、図形・グラフ・SmartArt だけです（セルでは改行も含めて指定してください）。
#     同じフォルダに ExcelTools.psm1 が必要です。
