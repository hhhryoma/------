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
    [switch] $PreserveCase,

    [ValidateSet('Value', 'Formula', 'Comment', 'Shape', 'HeaderFooter', 'Validation')]
    [string[]] $Target = @('Value', 'Comment', 'Shape', 'HeaderFooter', 'Validation'),

    [switch] $IncludeWord,
    [switch] $IncludeName,
    [switch] $IncludeFileName,
    [switch] $NoRecurse,
    [switch] $SkipHiddenSheets,

    [string] $SheetNamePattern,
    [string] $SheetNameExclude,

    [string] $Selection,

    [string] $SearchResult,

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

# ---- -SearchResult: 一覧に書いた文への置き換えを、置換の規則（New-ReplaceRule）と同じ形で扱うためのもの


class WrittenEdit {
    #     元の文の中の、変える部分（正規表現の一致と同じ使い方をする）
    [int] $Index
    [int] $Length
    [string] $Value
    [string] $New
    WrittenEdit([int] $index, [int] $length, [string] $value, [string] $new) { $this.Index = $index; $this.Length = $length; $this.Value = $value; $this.New = $new }
    [string] Result([string] $to) { return $this.New }
}

class WrittenText {
    #     文を、一覧に書いた文にするときの、変える部分を求める。変わらない文字はそのまま残すので、部分ごとの書式（太字・色など）が変わらない
    #     Space: 改行を空白とみなす（Word の表の行。一覧ではセルの中の改行を空白にしている）
    [string] $Old
    [string] $New
    [bool] $Space
    WrittenText([string] $old, [string] $new, [bool] $space) { $this.Old = $old; $this.New = [WrittenText]::ToLine($new); $this.Space = $space }

    static [string] ToLine([string] $text) {
        if ($text.IndexOf([char]10) -lt 0 -and $text.IndexOf([char]13) -lt 0) { return $text }
        return $text.Replace("`r`n", '↵').Replace("`n", '↵').Replace("`r", '↵')
    }

    static [string] Flat([string] $text) {
        #     比べる形にする（改行は ↵。Excel に書けない文字と、前後の空白を除く）
        $line = [WrittenText]::ToLine($text)
        if ([regex]::IsMatch($line, '[\x00-\x1F\uFFFE\uFFFF]')) { $line = [regex]::Replace($line, '[\x00-\x1F\uFFFE\uFFFF]', '') }
        return $line.Trim()
    }

    [string] Shape([string] $text) {
        if ($this.Space) { return [regex]::Replace($text, '\s*\n\s*', ' ') }
        return [WrittenText]::ToLine($text)
    }

    [bool] IsMatch([string] $text) { return [WrittenText]::Flat($this.Shape($text)) -ceq [WrittenText]::Flat($this.Old) }

    static [string[]] Tokens([string] $text) {
        #     英数字は続き、ほかは 1 文字ずつに分ける
        $list = New-Object System.Collections.Generic.List[string]
        foreach ($m in [regex]::Matches($text, '[\uD800-\uDBFF][\uDC00-\uDFFF]|[0-9A-Za-z]+|[\s\S]')) { $list.Add($m.Value) }
        return $list.ToArray()
    }

    [object] Simple([string] $text) {
        #     部分が 1 つだけで改行の無い文字は、変える部分を求めなくても、前後の空白のほかを書いた文にすればよい。その文を返す（当てはまらなければ $null）
        if ($text.IndexOfAny([char[]]"`n`r↵") -ge 0 -or $this.New.IndexOf([char]'↵') -ge 0 -or $this.Old.Length -eq 0) { return $null }
        $lead = 0; $tail = 0
        if (-not [char]::IsWhiteSpace($this.Old[0])) { $lead = $text.Length - $text.TrimStart().Length }
        if (-not [char]::IsWhiteSpace($this.Old[$this.Old.Length - 1])) { $tail = $text.Length - $text.TrimEnd().Length }
        if ($lead + $tail -ge $text.Length) { return $null }
        return $text.Substring(0, $lead) + $this.New + $text.Substring($text.Length - $tail)
    }

    [object[]] Matches([string] $text) {
        $none = New-Object System.Collections.Generic.List[object]
        # 一覧の書き方にした文字の位置 → 元の文の位置（改行が 2 文字のときや、空白にまとめたときのため）
        $line = $this.Shape($text)
        $at = $null
        if ($line.Length -ne $text.Length) {
            $at = New-Object 'int[]' ($line.Length + 1)
            $pattern = "`r`n"
            if ($this.Space) { $pattern = '\s*\n\s*' }
            $breaks = [regex]::Matches($text, $pattern)
            $b = 0; $p = 0
            for ($i = 0; $i -lt $line.Length; $i++) {
                $at[$i] = $p
                if ($b -lt $breaks.Count -and $p -eq $breaks[$b].Index) { $p += $breaks[$b].Length; $b++ } else { $p++ }
            }
            $at[$line.Length] = $text.Length
        }
        # 一覧に出ていない前後の空白（Word の段落の字下げなど）は変えない
        $lead = 0; $tail = 0
        if ($this.Old.Length -gt 0 -and -not [char]::IsWhiteSpace($this.Old[0])) { $lead = $line.Length - $line.TrimStart().Length }
        if ($this.Old.Length -gt 0 -and -not [char]::IsWhiteSpace($this.Old[$this.Old.Length - 1])) { $tail = $line.Length - $line.TrimEnd().Length }
        $a = [WrittenText]::Tokens($line.Substring($lead, $line.Length - $lead - $tail))
        $z = [WrittenText]::Tokens($this.New)
        $head = 0
        while ($head -lt $a.Length -and $head -lt $z.Length -and $a[$head] -ceq $z[$head]) { $head++ }
        $foot = 0
        while ($foot -lt $a.Length - $head -and $foot -lt $z.Length - $head -and $a[$a.Length - 1 - $foot] -ceq $z[$z.Length - 1 - $foot]) { $foot++ }
        $n = $a.Length - $head - $foot
        $m = $z.Length - $head - $foot
        if ($n -eq 0 -and $m -eq 0) { return $none.ToArray() }

        # 変える部分（元の文字の並びの From〜To を、新しい並びの From2〜To2 にする）
        $parts = New-Object System.Collections.Generic.List[int[]]
        if ($n -eq 0 -or $m -eq 0 -or $n * $m -gt 10000) { $parts.Add([int[]]@($head, ($head + $n), $head, ($head + $m))) }
        else {
            # いちばん長い共通の並びを残す（離れたところをいくつも変えたとき、間の文字の書式を変えないため）
            $w = $m + 1
            $size = New-Object 'int[]' (($n + 1) * $w)
            for ($i = $n - 1; $i -ge 0; $i--) {
                for ($j = $m - 1; $j -ge 0; $j--) {
                    if ($a[$head + $i] -ceq $z[$head + $j]) { $size[$i * $w + $j] = $size[($i + 1) * $w + $j + 1] + 1 }
                    else { $size[$i * $w + $j] = [math]::Max($size[($i + 1) * $w + $j], $size[$i * $w + $j + 1]) }
                }
            }
            $i = 0; $j = 0; $i0 = 0; $j0 = 0
            while ($i -lt $n -and $j -lt $m) {
                if ($a[$head + $i] -ceq $z[$head + $j]) {
                    if ($i -gt $i0 -or $j -gt $j0) { $parts.Add([int[]]@(($head + $i0), ($head + $i), ($head + $j0), ($head + $j))) }
                    $i++; $j++; $i0 = $i; $j0 = $j
                }
                elseif ($size[($i + 1) * $w + $j] -ge $size[$i * $w + $j + 1]) { $i++ }
                else { $j++ }
            }
            if ($n -gt $i0 -or $m -gt $j0) { $parts.Add([int[]]@(($head + $i0), ($head + $n), ($head + $j0), ($head + $m))) }
        }

        $start = New-Object 'int[]' ($a.Length + 1)
        $start[0] = $lead
        for ($i = 0; $i -lt $a.Length; $i++) { $start[$i + 1] = $start[$i] + $a[$i].Length }
        $newline = "`n"
        if ($text.Contains("`r`n")) { $newline = "`r`n" }
        $edits = New-Object System.Collections.Generic.List[object]
        $end = 0   # 前の変える部分の終わり
        foreach ($p in $parts) {
            $from = $p[0]; $to = $p[1]; $from2 = $p[2]; $to2 = $p[3]
            # 足すだけのところは、隣の文字と一緒に置き換える（隣の文字と同じ書式になる）。前の変える部分のすぐ後ろなら、そこに足す（「E001」→「(E001)」など）
            $join = $false
            if ($from -eq $to) {
                if ($from -gt $end) { $from--; $from2-- } elseif ($edits.Count -gt 0) { $join = $true } elseif ($to -lt $a.Length) { $to++; $to2++ } else { continue }
            }
            $added = ''
            for ($k = $from2; $k -lt $to2; $k++) { $added += $z[$k] }
            if ($join) { $edits[$edits.Count - 1].New += $added.Replace('↵', $newline); continue }
            $end = $to
            $first = $start[$from]; $last = $start[$to]
            if ($null -ne $at) { $first = $at[$first]; $last = $at[$last] }
            $edits.Add([WrittenEdit]::new($first, $last - $first, $text.Substring($first, $last - $first), $added.Replace('↵', $newline)))
        }
        return $edits.ToArray()
    }
}

class WrittenSet {
    #     一覧に書いた文のある箇所の、元の文の集まり（関係の無い箇所を手早く除く）
    [System.Collections.Generic.HashSet[string]] $Texts
    WrittenSet() { $this.Texts = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal) }
    [bool] IsMatch([string] $text) { return $this.Texts.Contains([WrittenText]::Flat($text)) }
}

$regexOptions = [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
if (-not $CaseSensitive) { $regexOptions = $regexOptions -bor [System.Text.RegularExpressions.RegexOptions]::IgnoreCase }

if ($PreserveCase -and $CaseSensitive) { throw '-PreserveCase（元の文字の大文字・小文字に合わせる）と -CaseSensitive（大文字と小文字を区別する）は、同時に指定できません。order・Order・ORDER をまとめて変えるときは -PreserveCase だけ、書いたとおりの文字だけを変えるときは -CaseSensitive だけにしてください。' }

function Set-WordCase {
    #     1 つの語（Word）の大文字・小文字を、元の語（Like）に合わせる: ORDER → SALES、order → sales、Order → Sales
    param([string] $Like, [string] $Word)
    $upper = $Like.ToUpperInvariant(); $lower = $Like.ToLowerInvariant()
    if ($Like -ceq $lower) { return $Word.ToLowerInvariant() }
    if ($Like -ceq $upper -and $Like.Length -gt 1) { return $Word.ToUpperInvariant() }
    # SalesNo のように混ざった語は、2 文字目からは書いたとおりにする
    $mixed = $Word -cne $Word.ToUpperInvariant() -and $Word -cne $Word.ToLowerInvariant()
    if ($Like.Substring(1) -ceq $lower.Substring(1)) {
        if ($Like.Length -gt 1 -and -not $mixed) { $Word = $Word.ToLowerInvariant() }
        return $Word.Substring(0, 1).ToUpperInvariant() + $Word.Substring(1)
    }
    if (-not $mixed) { return $Word }
    if ([char]::IsUpper($Like[0])) { return $Word.Substring(0, 1).ToUpperInvariant() + $Word.Substring(1) }
    return $Word.Substring(0, 1).ToLowerInvariant() + $Word.Substring(1)
}

function Convert-TextCase {
    #     文字（Text）の大文字・小文字を、元の文字（Like）に合わせる。英字の続きを 1 つの語とみなし、語ごとに合わせる（Order_No・ORDER_NO → Sales_No）。
    #     元の文字と同じ語は、元のまま残す（Order_No → Sales_Order_No の Order と No）。どちらに合わせるか決められなければ、書いたとおり
    param([string] $Like, [string] $Text)
    $from = @([regex]::Matches($Like, '[\p{Lu}\p{Ll}]+') | ForEach-Object { $_.Value })
    $words = @([regex]::Matches($Text, '[\p{Lu}\p{Ll}]+'))
    if ($from.Count -eq 0 -or $words.Count -eq 0) { return $Text }
    $new = New-Object 'string[]' $words.Count
    $same = { param([string] $A, [string] $B) [string]::Equals($A, $B, [System.StringComparison]::OrdinalIgnoreCase) }
    # 前と後ろの、同じ語
    $head = 0
    while ($head -lt $from.Count -and $head -lt $words.Count -and (& $same $from[$head] $words[$head].Value)) { $new[$head] = $from[$head]; $head++ }
    $tail = 0
    while ($tail -lt $from.Count - $head -and $tail -lt $words.Count - $head -and (& $same $from[$from.Count - 1 - $tail] $words[$words.Count - 1 - $tail].Value)) {
        $new[$words.Count - 1 - $tail] = $from[$from.Count - 1 - $tail]; $tail++
    }
    $rest = $words.Count - $head - $tail
    $like_ = @(for ($i = $head; $i -lt $from.Count - $tail; $i++) { $from[$i] })
    if ($like_.Count -ne $rest) {
        # 語の数が違うときは、全体の書き方（すべて大文字・すべて小文字・語の頭だけ大文字）に合わせる。T_ORDER の T のような 1 文字は見ない
        if ($like_.Count -eq 0) { $like_ = $from }
        $long = @($like_ | Where-Object { $_.Length -gt 1 })
        if ($long.Count -eq 0) { $long = $like_ }
        $style = @($long | ForEach-Object {
                if ($_ -ceq $_.ToLowerInvariant()) { 'a' } elseif ($_ -ceq $_.ToUpperInvariant()) { 'AA' } elseif ($_.Substring(1) -ceq $_.Substring(1).ToLowerInvariant()) { 'Aa' } else { '' }
            } | Select-Object -Unique)
        if ($style.Count -ne 1 -or -not $style[0]) { $like_ = $null } else { $like_ = @(for ($i = 0; $i -lt $rest; $i++) { [string]$style[0] }) }
    }
    $sb = New-Object System.Text.StringBuilder
    $pos = 0
    for ($i = 0; $i -lt $words.Count; $i++) {
        $w = $words[$i]
        $value = $new[$i]
        if (-not $value) { $value = $w.Value; if ($null -ne $like_) { $value = Set-WordCase $like_[$i - $head] $w.Value } }
        [void]$sb.Append($Text, $pos, $w.Index - $pos).Append($value)
        $pos = $w.Index + $w.Length
    }
    return $sb.Append($Text, $pos, $Text.Length - $pos).ToString()
}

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
    # -PreserveCase: 置換後の文字を、一致した文字の大文字・小文字に合わせる。\L・\U を書いたときは、書いたとおりにする。
    # $1 などは一致した文字のままなので、ほかの部分（Mask。$1 などは U+0000 にしておく）だけを合わせる
    $case = $PreserveCase -and $null -eq $parts -and $To -cmatch '[\p{Lu}\p{Ll}]'
    $tokens = @()
    if ($case -and -not $Literal) { $tokens = @([regex]::Matches($To, '\$(?:[$&`''+_]|\d+|\{\w+\})') | ForEach-Object { $_.Value }) }
    $mask = $To
    if ($tokens.Count -gt 0) { $mask = [regex]::Replace($To, '\$(?:[$&`''+_]|\d+|\{\w+\})', "`0") }
    # Hit: 一致する文字があった。HitOriginal: 上の行で置き換える前の文字に一致した（置換リストの知らせに使う）
    return [pscustomobject]@{ Find = $Find; Rx = $rx; To = $To; Literal = $Literal; Protect = $protect; Parts = $parts; Case = $case; Tokens = $tokens; Mask = $mask; Hit = $false; HitOriginal = $false }
}

$script:Cased = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::Ordinal)
function Get-CasedReplacement {
    #     -PreserveCase のときの、一致した箇所を置き換える文字
    param($Rule, $Match)
    $plain = $Rule.To
    if (-not $Rule.Literal) { $plain = $Match.Result($Rule.To) }
    # 大文字・小文字だけを変える置換（WEB → Web）は、書いたとおりにする
    if ([string]::Equals($plain, $Match.Value, [System.StringComparison]::OrdinalIgnoreCase)) { return $plain }
    $like = $Match.Value
    if ($Rule.Tokens.Count -gt 0) {
        # $1 などで残す部分は除いて見る（ORDER(\w*) → SALES$1 で OrderNo に一致したら、Order だけを見て SalesNo にする）
        $chars = $like.ToCharArray()
        foreach ($t in $Rule.Tokens) {
            $name = $t.Trim('$', '{', '}')
            if ($name -eq '&' -or $name -notmatch '^\w+$') { continue }
            $g = $Match.Groups[$name]
            if (-not $g.Success) { continue }
            for ($i = $g.Index - $Match.Index; $i -lt $g.Index - $Match.Index + $g.Length; $i++) { if ($i -ge 0 -and $i -lt $chars.Length) { $chars[$i] = [char]0 } }
        }
        $left = [string]::new($chars)
        if ($left -cmatch '[\p{Lu}\p{Ll}]') { $like = $left }
    }
    $key = $like + "`n`0" + $Rule.Mask
    if (-not $script:Cased.ContainsKey($key)) { $script:Cased[$key] = Convert-TextCase $like $Rule.Mask }
    $text = $script:Cased[$key]
    if ($Rule.Tokens.Count -eq 0) { return $text }
    $pieces = $text.Split([char]0)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append($pieces[0])
    $written = $Rule.Mask.Split([char]0)
    for ($i = 0; $i -lt $Rule.Tokens.Count; $i++) {
        $kept = $Match.Result($Rule.Tokens[$i])
        $piece = $pieces[$i + 1]
        # 残した文字に続けて小文字で書いた部分は、語の途中とみなす（(order) → $1s で Order は Orders。元の文字でそこから新しい語が始まるとき（myOrder の Order）は除く）
        if ($piece -and $kept -cmatch '\p{Ll}$' -and [char]::IsUpper($piece[0]) -and [char]::IsLower($written[$i + 1][0])) {
            $g = $Match.Groups[$Rule.Tokens[$i].Trim('$', '{', '}').Replace('&', '0')]
            $next = $g.Index + $g.Length - $Match.Index
            if ($next -ge $Match.Length -or -not [char]::IsUpper($Match.Value[$next])) { $piece = $piece.Substring(0, 1).ToLowerInvariant() + $piece.Substring(1) }
        }
        [void]$sb.Append($kept).Append($piece)
    }
    return $sb.ToString()
}

function Get-RuleReplacement {
    #     一致した箇所を置き換える文字（$1 などと、\L$1・\U$1 を展開したもの）
    param($Rule, $Match)
    if ($Rule.Case) { return Get-CasedReplacement $Rule $Match }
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
if ($SearchResult) {
    # どこを何に変えるかは一覧に書いてあるので、ほかの指定はできない（Read-WrittenList）
    $extra = @(@('Pattern', 'Replacement', 'ListPath', 'Path', 'SimpleMatch', 'CaseSensitive', 'PreserveCase', 'Target', 'IncludeWord', 'IncludeName', 'IncludeFileName', 'NoRecurse', 'SkipHiddenSheets', 'SheetNamePattern', 'SheetNameExclude', 'Selection') |
            Where-Object { $PSBoundParameters.ContainsKey($_) })
    if ($extra.Count -gt 0) { throw ('-SearchResult と {0} は同時に指定できません（どこを何に変えるかは、検索の結果に書いたとおりにします）。' -f (($extra | ForEach-Object { '-' + $_ }) -join '・')) }
}
elseif ($ListPath) {
    if ($PSBoundParameters.ContainsKey('Pattern')) { throw '-Pattern と -ListPath は同時に指定できません。' }
    $ListPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ListPath)
    if (-not (Test-Path -LiteralPath $ListPath)) { throw "置換リストが見つかりません: $ListPath" }
    if ([System.IO.Path]::GetExtension($ListPath) -match '^\.xls') { throw "置換リストには CSV を指定してください。Excel で作ったときは、「名前を付けて保存」で「CSV UTF-8 (コンマ区切り)」を選んで保存し直します: $ListPath" }
    $line = 1
    $listText = @(Read-TextFile $ListPath)
    foreach ($row in @($listText | ConvertFrom-Csv)) {
        $line++
        $names = @($row.PSObject.Properties | ForEach-Object { $_.Name })
        if ($names -notcontains '置換前' -or $names -notcontains '置換後') {
            $head = @(($listText -join "`n") -split "`r?`n")[0]
            if ($head.Length -gt 80) { $head = $head.Substring(0, 80) + '…' }
            $why = '1 行目を「置換前,置換後」の見出しにしてください'
            if ($head.IndexOf("`t") -ge 0 -and $head.IndexOf(',') -lt 0) { $why = '列の区切りがタブです。コンマで区切った CSV にしてください' }
            throw ('置換リストには「置換前」「置換後」の列が必要です。{0}（いまの 1 行目: {1}）: {2}' -f $why, $head.Replace("`t", ' '), $ListPath)
        }
        if (-not $row.'置換前') { continue }
        $isRegex = $names -contains '正規表現' -and @('○', '〇', '1', 'true', 'yes', 'はい') -contains ([string]$row.'正規表現').Trim().ToLowerInvariant()
        try { $script:Rules.Add((New-ReplaceRule $row.'置換前' ([string]$row.'置換後') (-not $isRegex))) }
        catch { throw ("置換リストの {0} 行目: {1}" -f $line, $_.Exception.Message) }
    }
    if ($script:Rules.Count -eq 0) { throw "置換リストに置換の規則がありません: $ListPath" }
    # 前後の空白は、書いた人が気づいていないことが多い（「受注番号 」は、後ろに空白のある箇所だけに一致する）
    $spaced = @($script:Rules | Where-Object { $_.Literal -and ($_.Find -ne $_.Find.Trim() -or $_.To -ne $_.To.Trim()) } | ForEach-Object { '「{0}」→「{1}」' -f $_.Find, $_.To })
    if ($spaced.Count -gt 0) { Write-Warning ('置換リストに、前か後ろに空白のある文字があります。空白も含めて置換します（{0} 件）: {1}' -f $spaced.Count, (Join-FileName $spaced)) }
}
else {
    if (-not $Pattern) { throw '置換する文字（-Pattern）と置換後の文字（-Replacement）、置換リスト（-ListPath）、置換後の文を書いた検索の結果（-SearchResult）のどれかを指定してください。' }
    if (-not $PSBoundParameters.ContainsKey('Replacement')) { throw '置換後の文字（-Replacement）を指定してください（削除するなら空文字 '''' を指定）。' }
    $script:Rules.Add((New-ReplaceRule $Pattern $Replacement ([bool]$SimpleMatch)))
}
# どれかの規則に一致するかを確かめる正規表現。文字そのものを探す規則は 1 つにまとめる（置換リストが長いときのため）
$script:RuleChecks = @($script:Rules | Where-Object { -not $_.Literal } | ForEach-Object { $_.Rx })
$literals = @($script:Rules | Where-Object { $_.Literal } | ForEach-Object { [regex]::Escape($_.Find) })
if ($literals.Count -gt 0) { $script:RuleChecks += New-Object System.Text.RegularExpressions.Regex(($literals -join '|'), $regexOptions) }

# セルの中で、途中に改行や空白が入った語（Find-GapText。置換しないので知らせる）。シートを選んで置換するときは、選ばなかったシートの文字か分からないので見ない
$script:GapRx = $null
if ($wantValue -and -not ($SheetNamePattern -or $SheetNameExclude -or $SkipHiddenSheets)) {
    $gapPatterns = @($script:Rules | Where-Object { $_.Literal -or [regex]::Escape($_.Find) -ceq $_.Find } | ForEach-Object { Get-GapPattern $_.Find } | Where-Object { $_ })
    if ($gapPatterns.Count -gt 0) { $script:GapRx = [regex]::new(($gapPatterns -join '|'), $regexOptions) }
}

# 数・日付のセルに一致するかもしれない規則（2026/12/01・1234567・\d{4} など）。画面に見える形（2026年12月1日・1,234,567）は、セルの値の形にする
$numberRules = @(foreach ($r in $script:Rules) {
        if (-not $r.Literal) {
            # SCR\d{3} のように、英字や漢字などを必ず含むもの（|・? などで省けないもの）は、数・日付のセルには一致しないので、確かめない（速さのため）
            if ($r.Rx.ToString() -notmatch '[|?*(\[]|\{0' -and ($r.Rx.ToString() -replace '\\.', '') -match '(?![Ee])\p{L}') { continue }
            # 前の一致を指す \1 などは、ほかの規則とつなぐと番号がずれるので除く
            if ($r.Rx.ToString() -match '[\d.\[/:+-]|\\[a-zA-Z]' -and ($script:Rules.Count -eq 1 -or $r.Rx.ToString() -notmatch '\\[1-9k]')) { '(?:' + $r.Rx.ToString() + ')' }
        }
        else {
            $stored = Get-StoredForm $r.Find
            if ($stored) { [regex]::Escape($stored) } elseif ($r.Find -match '^[\d./:+Ee -]*\d[\d./:+Ee -]*$') { [regex]::Escape($r.Find) }
        }
    })
$script:NumberPattern = $numberRules -join '|'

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

if ($SearchResult) {
    $SearchResult = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($SearchResult)
    if (-not (Test-Path -LiteralPath $SearchResult -PathType Leaf)) { throw "検索の結果（-SearchResult）が見つかりません: $SearchResult" }
    if (@('.xlsx', '.xlsm') -notcontains [System.IO.Path]::GetExtension($SearchResult)) { throw "検索の結果（-SearchResult）には、Search-Excel.ps1 -OutXlsx（画面では「文字を探す（検索）」）で作った Excel（.xlsx）を指定してください: $SearchResult" }
    if ($OutXlsx -and [string]::Equals($OutXlsx, $SearchResult, [System.StringComparison]::OrdinalIgnoreCase)) { throw '-OutXlsx には、-SearchResult と違うファイルを指定してください。' }
}

if ($Selection) {
    $Selection = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Selection)
    if (-not (Test-Path -LiteralPath $Selection -PathType Leaf)) { throw "箇所の一覧（-Selection）が見つかりません: $Selection" }
    if (@('.xlsx', '.xlsm') -notcontains [System.IO.Path]::GetExtension($Selection)) { throw "箇所の一覧（-Selection）には、-WhatIf -OutXlsx（画面では「試しに実行」）で作った Excel（.xlsx）を指定してください: $Selection" }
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

# ConvertTo-OoxmlEscape で変わるかもしれない文字
$script:EscapeRx = [regex]::new('_x[0-9A-Fa-f]{4}|[\x00-\x08\x0B-\x1F\uD800-\uDFFF\uFFFE\uFFFF]', [System.Text.RegularExpressions.RegexOptions]::Compiled)

function ConvertTo-OoxmlEscape {
    #     ConvertFrom-OoxmlEscape の逆（Excel と同じ書き方）。CR・制御文字・対になっていないサロゲートなど XML にそのまま書けない文字は _xHHHH_ にする。
    #     もとからある「_x0041_」の形の文字は、戻したときにエスケープと読まれないよう先頭の _ を _x005F_ にする
    #     （_xHHHH の後ろの文字が _xHHHH_ になるときも同じ）
    param([string] $Text)
    # ほとんどの文字には、エスケープするものが無い
    if (-not $script:EscapeRx.IsMatch($Text)) { return $Text }
    $Text = [regex]::Replace($Text, '_(?=x[0-9A-Fa-f]{4}(?:_|[\x00-\x08\x0B-\x1F\uD800-\uDFFF\uFFFE\uFFFF]))', '_x005F_')
    return [regex]::Replace($Text, '[\x00-\x08\x0B-\x1F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]', { param($m) '_x{0:X4}_' -f [int][char]$m.Value })
}

function Get-NodeText {
    #     文字の部分（<t> 要素）の並びをつなげた文字。Escaped なら、部分ごとにエスケープ（_x000D_ など）を戻す
    param($Nodes, [switch] $Escaped)
    if ($Nodes.Count -eq 1) {
        $t = [string]$Nodes[0].InnerText
        if ($Escaped -and $t.IndexOf('_x') -ge 0) { $t = ConvertFrom-OoxmlEscape $t }
        return $t
    }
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
    if ($null -eq $script:Written -and -not (Test-AnyRuleMatch $text)) { return $null }
    $changed = $false
    $original = $text
    $done = @()
    foreach ($rule in $script:Rules) {
        if (-not $rule.Rx.IsMatch($text)) { continue }
        $rule.Hit = $true
        if (-not $rule.HitOriginal -and (-not $changed -or $rule.Rx.IsMatch($original))) { $rule.HitOriginal = $true }
        if (Invoke-RuleReplace $nodes $rule -PreserveSpace:$PreserveSpace -Escaped:$Escaped) {
            $changed = $true
            $text = Get-NodeText $nodes -Escaped:$Escaped
            foreach ($d in $done) { Add-RuleChain $d $rule }
            $done += $rule
        }
    }
    if (-not $changed) { return $null }
    $after = Get-NodeText $nodes
    if ($after -ceq $before) { return $null }
    return @($before, $after)
}

function Find-LeftText {
    #     シートの XML から、置換する文字の残っている数式のセル（Formulas）と、条件付き書式の範囲（Formats）を探す。
    #     数式は、" " で囲んで直接書いた文字だけを見る（セル番地・関数の名前などは、置換する文字ではない）。その中のシート名（INDIRECT("受注一覧!B2") など）は、
    #     置換していないシート名として別に知らせるので除く
    param([string] $Xml, [string[]] $SheetNames)

    # 同じ文字の数式がいくつも並ぶことが多いので、" " の文字の種類ごとに 1 回だけ調べる。返り値: 残っている文字（" " 付き）
    $findLeft = {
        param([string[]] $Texts)
        $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
        foreach ($m in [regex]::Matches(($Texts -join "`n"), '"(?:[^"]|"")*"')) { [void]$seen.Add($m.Value) }
        foreach ($quoted in $seen) {
            $text = $quoted.Substring(1, $quoted.Length - 2).Replace('""', '"')
            if ($text.Contains('!')) { foreach ($n in $SheetNames) { $text = $text.Replace("'" + $n.Replace("'", "''") + "'!", '').Replace($n + '!', '') } }
            if ($text -and (Test-AnyRuleMatch $text)) { $quoted }
        }
    }
    $formulas = New-Object System.Collections.Generic.List[string]
    if (-not $wantFormula) {
        $cells = [regex]::Matches($Xml, '<(?:\w+:)?c(\s[^>]*)?>\s*<(?:\w+:)?f(\s[^>]*)?>([^<]*?(?:"|&quot;)[^<]*)<')
        $texts = @(foreach ($m in $cells) { [System.Net.WebUtility]::HtmlDecode($m.Groups[3].Value) })
        $words = @(& $findLeft $texts)
        for ($i = 0; $words.Count -gt 0 -and $i -lt $texts.Count; $i++) {
            $left = $false
            foreach ($w in $words) { if ($texts[$i].Contains($w)) { $left = $true; break } }
            if (-not $left) { continue }
            # コピーした数式（共有数式）は、先頭のセルにだけ数式があるので、範囲で書く
            $place = [regex]::Match($cells[$i].Groups[2].Value, '\bref="([^"]+)"').Groups[1].Value
            if (-not $place) { $place = [regex]::Match($cells[$i].Groups[1].Value, '\br="([^"]+)"').Groups[1].Value }
            $formulas.Add($place)
        }
    }
    $formats = New-Object System.Collections.Generic.List[string]
    foreach ($m in [regex]::Matches($Xml, '(?s)<(?:\w+:)?conditionalFormatting[\s>].*?</(?:\w+:)?conditionalFormatting>')) {
        $texts = @(foreach ($x in [regex]::Matches($m.Value, '<(?:\w+:)?(?:formula|f)>([^<]+)<')) { [System.Net.WebUtility]::HtmlDecode($x.Groups[1].Value) })
        if (@(& $findLeft $texts).Count -eq 0) { continue }
        $place = [regex]::Match($m.Value, '\bsqref="([^"]+)"|<(?:\w+:)?sqref>([^<]+)<')
        $place = ($place.Groups[1].Value + $place.Groups[2].Value).Trim()
        if (-not $formats.Contains($place)) { $formats.Add($place) }
    }
    return [pscustomobject]@{ Formulas = $formulas; Formats = $formats }
}

function Find-NumberCells {
    #     置換する文字に一致する、数・日付のセルを探す（Search-Excel では見つかるのに、文字ではないので置換しない）。返り値: Search-Excel の結果
    param([string] $FilePath)

    if (-not $script:NumberPattern) { return }
    $options = @{ Pattern = $script:NumberPattern; Path = $FilePath; Target = 'Value'; CaseSensitive = $CaseSensitive; SkipHiddenSheets = $SkipHiddenSheets }
    if ($SheetNamePattern) { $options.SheetNamePattern = $SheetNamePattern }
    if ($SheetNameExclude) { $options.SheetNameExclude = $SheetNameExclude }
    # 数の書式の文字（空白など）だけの一致は除く
    & (Join-Path $PSScriptRoot 'Search-Excel.ps1') @options 6>$null 3>$null | Where-Object { [regex]::Match($_.Text, $script:NumberPattern, $regexOptions).Value -match '\d' }
}

function Select-NumberCell {
    #     Find-NumberCells の結果のうち、数・日付を直接入力したセル（文字のセルと、数式のセルを除く）の番地を、シートの XML を見て選ぶ
    param([string] $Xml, $Hits)
    foreach ($h in $Hits) {
        $m = [regex]::Match($Xml, ('<(?:\w+:)?c\s(?=[^>]*\br="{0}")([^>]*)>\s*<(?:\w+:)?v[ >]' -f $h.Cell))
        if ($m.Success -and $m.Groups[1].Value -notmatch '\bt="(?!n"|d")') { $h.Cell }
    }
}

function Get-LeftPlace {
    #     残っている場所（Find-LeftText）の書き方。1 つのシートで 1 つにまとめる（受注一覧!C1 など 3 か所）
    param([string] $Sheet, $Places)
    if ($Places.Count -eq 0) { return }
    $text = $Sheet
    if ($Places[0]) { $text = '{0}!{1}' -f $Sheet, $Places[0] }
    if ($Places.Count -gt 1) { $text += ' など {0} か所' -f $Places.Count }
    return [pscustomobject]@{ Text = $text; Count = $Places.Count }
}

function Invoke-StringReplace {
    #     文字列に置換の規則を当てる。返り値: 置換したら @(置換前, 置換後)、一致しなければ $null
    param([string] $Text)
    return Invoke-TextReplace @([pscustomobject]@{ InnerText = $Text })
}

$script:Chains = [ordered]@{}   # 上の行で置き換えた文字を、下の行がもう一度置き換えた組（Add-RuleChain）

function Add-RuleChain {
    #     First の後に Then が同じ文字を置き換えたとき、First の置換後の文字そのものを Then が置き換えるなら、組を覚える。
    #     「A → B」の後の「B → A」（入れ替えるつもりの行）や、「01 → 02」の後の「02 → 03」（番号をずらすつもりの行）は、思った結果にならない
    param($First, $Then)
    $key = '{0}|{1}' -f $script:Rules.IndexOf($First), $script:Rules.IndexOf($Then)
    if ($script:Chains.Contains($key)) { return }
    $script:Chains[$key] = $null
    if (-not $First.To -or -not ($First.Literal -or $First.To.IndexOf('$') -lt 0)) { return }
    $node = [pscustomobject]@{ InnerText = $First.To }
    if (Invoke-RuleReplace @($node) $Then) { $script:Chains[$key] = [pscustomobject]@{ Then = $Then; Text = ('{0} → {1} → {2}' -f $First.Find, $First.To, $node.InnerText) } }
}

function Write-ListNotice {
    #     置換リストの行のうち、もう一度置き換えた組と、置き換える箇所の無かった行を知らせる
    if (-not $ListPath) { return }
    # 「A → ★1」「B → A」「★1 → B」のように、間に使うだけの文字（★1）は、もとの文書に無いので知らせない
    $chains = @($script:Chains.Values | Where-Object { $_ -and $_.Then.HitOriginal } | ForEach-Object { $_.Text })
    if ($chains.Count -gt 0) {
        Write-Warning ('置換リストは上の行から順に置き換えるので、上の行で置き換えた文字を、下の行がもう一度置き換えています（{0} 組）: {1}。2 つの語を入れ替えるときは「A → ★1」「B → A」「★1 → B」の順に、番号をずらすときは「02 → 03」「01 → 02」のように後の番号から書いてください' -f $chains.Count, (Join-FileName $chains))
    }
    $unused = @($script:Rules | Where-Object { -not $_.Hit } | ForEach-Object { '「{0}」' -f $_.Find })
    if ($unused.Count -gt 0) { Write-Host ('置換リストのうち、置き換える箇所が無かった行（{0} 件。上の行で先に置き換わったものも含みます）: {1}' -f $unused.Count, (Join-FileName $unused)) }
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

function Get-RuledText {
    #     1 つの文字に、1 つの規則の置換をした文字（変わらなければ同じ文字）
    param([string] $Text, $Rule)
    if ($Rule.Rx -is [WrittenText]) {
        $new = $Rule.Rx.Simple($Text)
        if ($null -ne $new) { return $new }
    }
    $protected = @()
    if ($Rule.Protect) { $protected = @($Rule.Protect.Matches($Text)) }
    $sb = [System.Text.StringBuilder]::new()
    $pos = 0
    foreach ($m in $Rule.Rx.Matches($Text)) {
        if ($m.Length -eq 0 -or ($protected.Count -gt 0 -and (Test-ProtectedMatch $Rule $protected $m.Index $m.Length))) { continue }
        [void]$sb.Append($Text, $pos, $m.Index - $pos).Append([string](Get-RuleReplacement $Rule $m))
        $pos = $m.Index + $m.Length
    }
    return $sb.Append($Text, $pos, $Text.Length - $pos).ToString()
}

function Invoke-RuleReplace {
    #     文字の部分（<t> 要素）の並びをつなげた文字列で 1 つの規則の置換をし、置換後の文字を元の部分に配り直す。
    #     置換した文字は一致した箇所の先頭がある部分に入れるので、ほかの文字の書式（部分ごとの太字・色など）は変わらない。
    #     空文字に一致した箇所と、置換後の文字の一部として一致した箇所は置換しない。
    #     Escaped なら、エスケープ（_x000D_ など）を戻した文字で一致させ（エスケープの途中では一致しない）、書き換えた部分だけエスケープし直す。返り値: 置換したか
    param($TextNodes, $Rule, [switch] $PreserveSpace, [switch] $Escaped)

    $nodes = @($TextNodes)
    if ($nodes.Count -eq 1) {
        # 部分が 1 つだけの文字（ほとんどがこの形）は、配り直すものが無い
        $full = Get-NodeText $nodes -Escaped:$Escaped
        $t = Get-RuledText $full $Rule
        if ($t -ceq $full) { return $false }
        if ($Escaped) { $t = ConvertTo-OoxmlEscape $t }
        $nodes[0].InnerText = $t
        if ($PreserveSpace -and $t -ne $t.Trim()) { [void]$nodes[0].SetAttribute('space', $xmlNs, 'preserve') }
        return $true
    }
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

    # 書式の分かれていない文字（<t> だけ）は、探さなくてよい
    $nodes = @($Element.FirstChild)
    if ($Element.ChildNodes.Count -ne 1 -or $nodes[0].LocalName -ne 't') { $nodes = @($Element.SelectNodes(".//*[local-name()='t'][not(ancestor::*[local-name()='rPh'])]")) }
    $res = Invoke-TextReplace $nodes -PreserveSpace -Escaped
    if ($null -eq $res) { return $null }
    foreach ($ph in @($Element.SelectNodes("*[local-name()='rPh']"))) { [void]$Element.RemoveChild($ph) }
    return $res
}

function Get-SheetCells {
    #     シートのセルを、番地・行・列と合わせて順に返す（r 属性を省略するツールで作られたファイル向けに位置を数える）
    #     Col（列番号）は、-WithColumn のときだけ求める
    param([System.Xml.XmlDocument] $Doc, [switch] $WithColumn)
    $list = New-Object System.Collections.Generic.List[object]
    $rowNo = 0
    foreach ($row in $Doc.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) {
        $r = $row.GetAttribute('r')
        if ($r) { $rowNo = [int]$r } else { $rowNo++ }
        $colNo = 0; $last = $null
        foreach ($c in $row.ChildNodes) {
            if ($c.LocalName -ne 'c') { continue }
            $ref = $c.GetAttribute('r')
            if ($ref) { $last = $ref; if ($WithColumn) { $colNo = Get-ColumnIndex $ref } }
            else {
                if ($last) { $colNo = Get-ColumnIndex $last; $last = $null }
                $colNo++; $ref = (ConvertTo-ColumnName $colNo) + $rowNo
            }
            $list.Add([pscustomobject]@{ Ref = $ref; Row = $rowNo; Col = $colNo; Cell = $c })
        }
    }
    return , $list
}

function Update-SharedFormulas {
    #     共有数式（Excel が数式をコピーしたときの保存形式。先頭のセルにだけ数式があり、写しのセルはそれを位置に合わせてずらして使う）を置換する。
    #     写しのセルも、それぞれの位置の数式で置換する。置換した後も「先頭の数式をずらしたもの」になっていれば先頭の数式だけを書き換え、
    #     一部のセルだけが変わるときなどは、各セルに数式を書いて共有をやめる。
    #     返り値: 共有数式のセル番地 → 置換する箇所の記録、変わらなければ $null
    param($Cells, [string] $SheetName)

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
            if ($null -ne $script:Written) { Set-FormulaRule $SheetName $m.Ref $m.Text }
            $res = Invoke-StringReplace $m.Text
            if (-not $res) { continue }
            $result[$m.Ref] = New-ReplaceItem $SheetName $m.Ref '数式' ('=' + $res[0]) ('=' + $res[1])
            if (Test-Chosen $result[$m.Ref] -AnyAfter:($script:Masks.Count -gt 0)) { $m.New = $res[1]; $changed = $true }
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
    #     返り値: 置換する位置ごとの記録
    param([System.Xml.XmlDocument] $Doc, [string] $FileName, [string] $SheetName)

    $result = New-Object System.Collections.Generic.List[object]
    foreach ($hf in @($Doc.SelectNodes("//*[local-name()='headerFooter']/*"))) {
        $label = Get-HeaderFooterName $hf.LocalName
        if (-not $label -or -not $hf.InnerText) { continue }
        if ($null -ne $script:Written) { foreach ($item in @(Set-HeaderFooterText $hf $SheetName $label)) { $result.Add($item) }; continue }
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
        $original = @($tokens | ForEach-Object { $_.InnerText })
        foreach ($r in $runs) { if (Invoke-TextReplace $r.ToArray()) { $changed = $true } }
        if (-not $changed) { continue }
        # ヘッダー・フッターは 255 文字まで（超えると Excel が開くときに修復する）
        $tooLong = '{0}: シート「{1}」の{2}は、置換すると 255 文字を超えるため置換しません。' -f $FileName, $SheetName, $label
        if ((Join-HeaderFooterText $tokens).Length -gt 255) { Write-Warning $tooLong; continue }
        $after = Get-HeaderFooterSections $tokens
        $items = New-Object System.Collections.Generic.List[object]
        foreach ($key in @('L', 'C', 'R')) {
            $b = [string](@($before | Where-Object { $_.Key -eq $key }) | ForEach-Object { $_.Text })
            $a = [string](@($after | Where-Object { $_.Key -eq $key }) | ForEach-Object { $_.Text })
            if ($a -ceq $b) { continue }
            $item = New-ReplaceItem $SheetName $null 'ヘッダー・フッター' $b $a ('{0}（{1}）' -f $label, @{ L = '左'; C = '中央'; R = '右' }[$key])
            if (-not (Test-Chosen $item)) { for ($i = 0; $i -lt $tokens.Count; $i++) { if ($tokens[$i].Section -eq $key) { $tokens[$i].InnerText = $original[$i] } } }
            $items.Add($item)
        }
        $text = Join-HeaderFooterText $tokens
        if ($text.Length -gt 255) { Write-Warning $tooLong; continue }
        foreach ($item in $items) { $result.Add($item) }
        $hf.InnerText = $text
    }
    return , $result
}

function Update-DataValidations {
    #     入力規則のリスト（"未着手,完了" のように直接書いたもの）と、入力時・エラーのメッセージを置換する。
    #     ほかのシートの範囲を参照するリストや条件の数式は、-Target Formula のときだけ置換する。
    #     返り値: 置換する箇所ごとの記録
    param([System.Xml.XmlDocument] $Doc, [string] $FileName, [string] $SheetName)

    $result = New-Object System.Collections.Generic.List[object]
    foreach ($dv in @($Doc.SelectNodes("//*[local-name()='dataValidation']"))) {
        $range = Get-ValidationRange $dv
        $first = ($range -split '[\s:]')[0]
        foreach ($v in (Get-ValidationTexts $dv)) {
            $isFormula = -not $v.IsList -and -not $v.Attribute
            $text = $v.Text
            if ($isFormula) { $text = $text.Substring(1) }
            if ($null -ne $script:Written) { Set-ValidationRule $SheetName $first ('{0}（{1}）' -f $v.Name, $range) $v }
            elseif (($isFormula -and -not $wantFormula) -or (-not $isFormula -and -not $wantValidation)) { continue }
            $res = Invoke-StringReplace $text
            if (-not $res) { continue }
            $new = $res[1]
            if ($v.IsList) {
                # 直接書いたリストは 255 文字まで（超えると Excel が開くときに修復する）
                if ($new.Length -gt 255) {
                    Write-Warning ("{0}: 入力規則のリスト（{1}!{2}）は、置換すると 255 文字を超えるため置換しません。" -f $FileName, $SheetName, $range)
                    continue
                }
            }
            $before = $res[0]; $after = $new
            if ($isFormula) { $before = '=' + $before; $after = '=' + $after }
            $item = New-ReplaceItem $SheetName $first '入力規則' $before $after ('{0}（{1}）' -f $v.Name, $range)
            $result.Add($item)
            if (-not (Test-Chosen $item -AnyAfter:($isFormula -and $script:Masks.Count -gt 0))) { continue }
            if ($v.IsList) { $v.Node.InnerText = '"' + $new.Replace('"', '""') + '"' }
            elseif ($v.Attribute) { $v.Node.SetAttribute($v.Attribute, $new) }
            else { $v.Node.InnerText = $new }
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

function Get-PivotHeaderPlace {
    #     置換したセルのうち、ピボットテーブルの元の表の見出しのもの（シート名!セル）を返す。見出しの文字が変わると、ピボットテーブルを
    #     更新したときに、その項目が表から外れるため
    param($Package, $Items)
    $places = New-Object System.Collections.Generic.List[string]
    foreach ($key in @($Package.Entries.Keys)) {
        if ($key -notmatch '^xl/pivotcache/pivotcachedefinition\d*\.xml$') { continue }
        $doc = Read-PartXml -Package $Package -PartName $key
        if ($null -eq $doc) { continue }
        foreach ($source in @($doc.SelectNodes("//*[local-name()='worksheetSource'][@sheet][@ref]"))) {
            if (Get-RelationshipIdAttribute $source) { continue }   # ほかのブックの表
            $m = [regex]::Match($source.GetAttribute('ref'), '^\$?([A-Z]+)\$?(\d*):\$?([A-Z]+)\$?\d*$')
            if (-not $m.Success) { continue }
            $row = $m.Groups[2].Value
            if (-not $row) { $row = '1' }   # 列だけの範囲（A:D）
            $first = Get-ColumnIndex $m.Groups[1].Value
            $last = Get-ColumnIndex $m.Groups[3].Value
            foreach ($it in $Items) {
                if ($it.Keep -or $it.Kind -ne '値' -or $it.Sheet -ne $source.GetAttribute('sheet') -or $it.Cell -notmatch ('^([A-Z]+)' + $row + '$')) { continue }
                $col = Get-ColumnIndex $Matches[1]
                if ($col -ge $first -and $col -le $last -and -not $places.Contains($it.Location)) { $places.Add($it.Location) }
            }
        }
    }
    return , $places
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
    if ($null -ne $script:Written) { return Set-LinesText $Lines $Remove }
    $changed = $false
    $texts = $null
    $original = $null
    $done = @()
    foreach ($rule in $script:Rules) {
        # 一致する行も、改行をまたぐ一致も無い規則は飛ばす（置換リストが長いときのため）
        if ($null -eq $texts) { $texts = @($lines | ForEach-Object { -join @($_.Nodes | ForEach-Object { $_.InnerText }) }); $texts += (-join $texts); if ($null -eq $original) { $original = $texts } }
        $any = $false
        foreach ($t in $texts) { if ($rule.Rx.IsMatch($t)) { $any = $true; break } }
        if (-not $any) { continue }
        $rule.Hit = $true
        if (-not $rule.HitOriginal) { foreach ($t in $original) { if ($rule.Rx.IsMatch($t)) { $rule.HitOriginal = $true; break } } }
        $r = Invoke-LinesRuleReplace $lines $rule
        if (-not $r.Changed) { continue }
        $changed = $true
        $texts = $null
        foreach ($d in $done) { Add-RuleChain $d $rule }
        $done += $rule
        # 後ろの行から消す。全部の行が空になったときは、1 行は残す（文字の入れ物には段落が 1 つ要る）
        foreach ($i in @($r.Emptied | Sort-Object -Descending)) { if ($lines.Count -gt 1) { & $Remove $lines $i } }
    }
    if (-not $changed) { return $null }
    $after = Get-ShapeText $lines
    if ($after -ceq $before) { return $null }
    return @($before, $after)
}

function Test-ShapeMatch {
    #     図形の文字が、どれかの規則に一致するか（段落ごと・段落をつないだ文字のどちらかで。一致しない図形を手早く除く）
    param($Body)
    if ($null -ne $script:Written) { return Test-AnyRuleMatch (Get-ElementText $Body) }
    $all = New-Object System.Text.StringBuilder
    foreach ($line in (Get-ShapeTextLines (Get-BodyParagraphs $Body))) {
        $text = -join @($line.Nodes | ForEach-Object { $_.InnerText })
        if (Test-AnyRuleMatch $text) { return $true }
        [void]$all.Append($text)
    }
    return Test-AnyRuleMatch $all.ToString()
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
    if ($Cell) { $location = $Sheet + '!' + $Cell }
    if ($script:Masks.Count -gt 0) { $Before = Expand-Mask $Before -Old; $After = Expand-Mask $After }
    # No: -Selection の一覧の行番号
    return [pscustomobject]@{ Sheet = $Sheet; Cell = $Cell; Location = $location; Kind = $Kind; Before = (ConvertTo-OneLine $Before); After = (ConvertTo-OneLine $After); Name = $Name; Keep = ''; No = 0 }
}

# ---------------------------------------------------------------- 置換する箇所の一覧（-Selection）


$script:Places = $null    # -Selection のとき: ファイル → (箇所 → @{ Rows（一覧の行の順の @{ Chosen; After }）; Seen（見つけた数） })
$script:PlaceFile = ''    # いま調べているファイル（一覧の「ファイル」の列と同じ書き方）
$script:PlaceSkip = $null # いま調べているファイルの、一覧で × の箇所にしか無いセルの文字（置換してみなくてよい。記録は Add-KeptPlace で一覧から作る）
$script:PlaceLast = $null # いま調べているファイルの、箇所 → 最後に決めた「置換しない理由」（同じ箇所の写しを、同じように扱うため）
$keepUnchosen = '一覧で ○ にしていない箇所です'
$keepUnlisted = '一覧に無い箇所です'
$keepChanged = '置換後の文字が、一覧と違います'

$script:ControlRx = [regex]::new('[\x00-\x1F\uFFFE\uFFFF]', [System.Text.RegularExpressions.RegexOptions]::Compiled)

function ConvertTo-PlaceText {
    #     一覧の文字と比べる形にする（Excel に書けない文字と、前後の空白を除く）
    param([string] $Text)
    if ($Text.Length -gt 32767) { $Text = $Text.Substring(0, 32767) }
    if ($Text.IndexOf('_x') -ge 0) { $Text = ConvertFrom-OoxmlEscape $Text }
    if ($script:ControlRx.IsMatch($Text)) { $Text = $script:ControlRx.Replace($Text, '') }
    return $Text.Trim()
}

function Get-PlaceKey {
    param([string] $Location, [string] $Kind, [string] $Before)
    if ($Kind.Trim() -eq 'ファイル名') { $Location = '' }
    return (ConvertTo-PlaceText $Location) + "`n" + $Kind.Trim() + "`n" + (ConvertTo-PlaceText $Before)
}

function Read-ListCells {
    #     一覧の Excel（置換する箇所の一覧・検索の結果）のセルの文字を読む。SheetName があれば、そのシートだけ。
    #     返り値: Sheets（シート名 → (行番号 → (列の文字 → 文字))）・TextOnly（文字のセルだけだったか）
    param([string] $FilePath, [string] $SheetName)

    $sheets = Read-TextCells $FilePath $SheetName
    if ($null -ne $sheets) { return [pscustomobject]@{ Sheets = $sheets; TextOnly = $true } }
    $more = @{}
    if ($SheetName) { $more.SheetNamePattern = '^' + [regex]::Escape($SheetName) + '$' }
    $sheets = [ordered]@{}
    foreach ($hit in @(& (Join-Path $PSScriptRoot 'Search-Excel.ps1') -Pattern '(?s).' -Path $FilePath -Target Value @more 6>$null 3>$null)) {
        if ($hit.Cell -notmatch '^([A-Z]+)(\d+)$') { continue }
        $no = [int]$Matches[2]
        if (-not $sheets.Contains($hit.Sheet)) { $sheets[$hit.Sheet] = New-Object 'System.Collections.Generic.SortedDictionary[int,hashtable]' }
        if (-not $sheets[$hit.Sheet].ContainsKey($no)) { $sheets[$hit.Sheet][$no] = @{} }
        $sheets[$hit.Sheet][$no][$Matches[1]] = [string]$hit.Text
    }
    return [pscustomobject]@{ Sheets = $sheets; TextOnly = $false }
}

function Read-TextCells {
    #     文字のセルだけのブックを、直接読む（行の多い一覧を Search-Excel で読むと、時間がかかるため。読める文字は同じ）。
    #     数・日付などのセルがあれば $null（表示形式に合わせた文字にするので、Search-Excel で読む）
    param([string] $FilePath, [string] $SheetName)

    $element = [System.Xml.XmlNodeType]::Element
    $sheets = [ordered]@{}
    $digits = [char[]]'0123456789'; $breaks = [char[]]"`r`n"
    try { $pkg = Open-ZipPackage -FilePath $FilePath } catch { return $null }
    try {
        $book = Get-WorkbookSheetParts $pkg
        $parts = @(@($book.Rels | Where-Object { $_.Kind -eq 'sharedStrings' } | ForEach-Object { @{ Name = $null; Part = $_.Target } }) +
            @($book.Sheets.Keys | Where-Object { -not $SheetName -or $_ -eq $SheetName } | ForEach-Object { @{ Name = $_; Part = $book.Sheets[$_] } }))
        $strings = [System.Collections.Generic.List[string]]::new()
        $sb = [System.Text.StringBuilder]::new()
        foreach ($part in $parts) {
            $reader = New-PartXmlReader -Package $pkg -PartName $part.Part
            if ($null -eq $reader) { return $null }
            $rows = $null
            if ($null -ne $part.Name) { $rows = [System.Collections.Generic.SortedDictionary[int, hashtable]]::new() }
            $row = $null; $rowNo = -1
            $ref = ''; $type = ''; $value = $null; $phonetic = $false
            $advance = $true
            try {
                while (-not $advance -or $reader.Read()) {
                    $advance = $true
                    $name = $reader.LocalName
                    if ($reader.NodeType -eq $element) {
                        if ($name -eq 't') {
                            $t = $reader.ReadElementContentAsString()
                            $advance = $false
                            if (-not $phonetic) { [void]$sb.Append($t) }
                        }
                        elseif ($name -eq 'c') {
                            $ref = $reader.GetAttribute('r'); $type = $reader.GetAttribute('t'); $value = $null
                            if (-not $ref) { return $null }
                            [void]$sb.Clear()
                        }
                        elseif ($name -eq 'v') { $value = $reader.ReadElementContentAsString(); $advance = $false }
                        elseif ($name -eq 'si') { [void]$sb.Clear(); if ($reader.IsEmptyElement) { $strings.Add('') } }
                        elseif ($name -eq 'rPh') { $phonetic = -not $reader.IsEmptyElement }
                        continue
                    }
                    if ($reader.NodeType -ne [System.Xml.XmlNodeType]::EndElement) { continue }
                    if ($name -eq 'rPh') { $phonetic = $false; continue }
                    if ($name -eq 'si') { $strings.Add($sb.ToString()); continue }
                    if ($name -eq 'sheetData') { break }
                    if ($name -ne 'c') { continue }
                    if ($type -eq 's') {
                        $index = 0
                        if (-not [int]::TryParse($value, [ref]$index) -or $index -lt 0 -or $index -ge $strings.Count) { continue }
                        $text = $strings[$index]
                    }
                    elseif ($type -eq 'inlineStr') { $text = $sb.ToString() }
                    elseif ($type -eq 'str') { $text = $value }
                    elseif ($null -eq $value) { continue }
                    else { return $null }
                    if (-not $text) { continue }
                    if ($text.IndexOf('_x') -ge 0 -or $text.IndexOfAny($breaks) -ge 0) { $text = ConvertTo-CellText $text }
                    $column = $ref.TrimEnd($digits)
                    $no = [int]$ref.Substring($column.Length)
                    if ($no -ne $rowNo) {
                        $rowNo = $no
                        if (-not $rows.TryGetValue($no, [ref]$row)) { $row = @{}; $rows[$no] = $row }
                    }
                    $row[$column] = $text
                }
            }
            finally { $reader.Dispose() }
            if ($null -ne $rows -and $rows.Count -gt 0) { $sheets[$part.Name] = $rows }
        }
    }
    catch { return $null }
    finally { $pkg.Zip.Dispose() }
    return $sheets
}

function ConvertTo-CellText {
    #     セルの文字を、Search-Excel の結果と同じ形にする（エスケープを戻し、改行を ↵ にする）
    param([string] $Text)
    $Text = ConvertFrom-OoxmlEscape $Text
    return $Text.Replace("`r`n", '↵').Replace("`n", '↵').Replace("`r", '↵')
}

function Read-PlaceList {
    #     置換する箇所の一覧（-WhatIf -OutXlsx の結果の Excel）を読む。「置換する」が ○ の行だけを置換する
    param([string] $FilePath)

    # 開いたままだと、保存していない × を読めない（× を付けた箇所まで置換してしまう）
    if (-not (New-Object System.IO.FileInfo($FilePath)).IsReadOnly -and (Test-FileLocked $FilePath)) { throw "箇所の一覧を開いているようです。保存して閉じてから、もう一度実行してください: $FilePath" }
    $rows = (Read-ListCells $FilePath '置換結果').Sheets['置換結果']
    if ($null -eq $rows) { $rows = @{} }
    $names = @('置換する', 'ファイル', '場所', '種類', '置換前', '置換後')
    $column = @{}
    $head = @($rows.Keys | Where-Object { @($rows[$_].Values) -contains '置換する' })[0]
    if ($null -ne $head) { foreach ($c in $rows[$head].Keys) { $column[$rows[$head][$c].Trim()] = $c } }
    $lack = @($names | Where-Object { -not $column.ContainsKey($_) })
    if ($lack.Count -gt 0) { throw ('箇所の一覧に、「{0}」の列がありません。-WhatIf -OutXlsx（画面では「試しに実行」）で作った Excel を指定してください: {1}' -f ($lack -join '」「'), $FilePath) }

    $script:Places = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
    $chosen = 0; $kept = 0
    $odd = New-Object System.Collections.Generic.List[string]
    $links = New-Object System.Collections.Generic.List[string]
    foreach ($no in $rows.Keys) {
        if ([int]$no -le [int]$head) { continue }
        $v = @{}
        foreach ($n in $names) { $v[$n] = [string]$rows[$no][$column[$n]] }
        if (-not $v['種類'].Trim() -or -not $v['ファイル'].Trim()) { continue }
        $mark = $v['置換する'].Trim()
        $yes = '○〇◯OoＯｏ'.Contains($mark) -and $mark.Length -eq 1
        $no_ = -not $mark -or ($mark.Length -eq 1 -and '×✕✖✗✘☓XxＸｘ'.Contains($mark))
        if (@('リンク', 'プロパティ') -contains $v['種類'].Trim()) {
            # 名前や、つながっている文字に合わせて直すので、1 つずつは選べない
            if ($mark -and $no_) { $links.Add("$no 行目") }
            continue
        }
        if (-not $yes -and -not $no_) { $odd.Add("$no 行目「$mark」"); continue }
        if ($yes) { $chosen++ } else { $kept++ }
        $file = $v['ファイル'].Trim().Replace('/', '\')
        if (-not $script:Places.ContainsKey($file)) { $script:Places[$file] = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal) }
        $before = ConvertTo-PlaceText $v['置換前']
        $key = (ConvertTo-PlaceText $v['場所']) + "`n" + $v['種類'].Trim() + "`n" + $before
        if ($v['種類'].Trim() -eq 'ファイル名') { $key = "`nファイル名`n" + $before }
        if (-not $script:Places[$file].ContainsKey($key)) { $script:Places[$file][$key] = [pscustomobject]@{ Rows = [System.Collections.Generic.List[object]]::new(); Seen = 0; Kind = $v['種類'].Trim(); Location = $v['場所'].Trim(); Before = $v['置換前']; Match = $before; Label = ('{0} {1}' -f $v['ファイル'].Trim(), $v['場所'].Trim()).Trim() } }
        $script:Places[$file][$key].Rows.Add([pscustomobject]@{ Chosen = $yes; After = $v['置換後']; No = $no })
    }
    if ($odd.Count -gt 0) { throw ('箇所の一覧の「置換する」には、○ か × を入れてください: {0}' -f (Join-FileName $odd)) }
    if ($chosen + $kept -eq 0) { throw "箇所の一覧に、置換する箇所の行がありません: $FilePath" }
    if ($links.Count -gt 0) { Write-Warning ('種類が「リンク」「プロパティ」の行は、ファイル名やシート名などに合わせて直すので、× にしても直します: {0}' -f (Join-FileName $links)) }
    Write-Host ('箇所の一覧: {0}（置換する {1} か所・そのままにする {2} か所）' -f $FilePath, $chosen, $kept)
}

function Set-PlaceFile {
    #     これから調べるファイル（Test-Chosen で使う）
    param([string] $Relative)
    $script:PlaceFile = $Relative.Replace('/', '\')
    $script:PlaceLast = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::Ordinal)
    $script:PlaceSkip = $null
    if ($null -eq $script:Places -or -not $script:Places.ContainsKey($script:PlaceFile)) { return }
    # セルの文字とそのまま比べるので、エスケープの形のあるものは入れない（入れない文字は、ほかの箇所と同じように、置換してみて × なら戻す）
    $script:PlaceSkip = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $wanted = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    foreach ($place in $script:Places[$script:PlaceFile].Values) {
        if ($place.Kind -ne '値') { continue }
        foreach ($row in $place.Rows) { if ($row.Chosen) { [void]$wanted.Add($place.Match) } elseif ($place.Match.IndexOf('_x') -lt 0) { [void]$script:PlaceSkip.Add($place.Match) } }
    }
    $script:PlaceSkip.ExceptWith($wanted)
}

function Test-PlaceChosen {
    #     一覧に ○ の箇所があるか。Relative のファイルか、Kind の種類だけを見る
    param([string] $Relative, [string[]] $Kind)
    $names = @($script:Places.Keys)
    if ($Relative) { $names = @($Relative.Replace('/', '\') | Where-Object { $script:Places.ContainsKey($_) }) }
    foreach ($name in $names) {
        foreach ($place in $script:Places[$name].Values) {
            if ($Kind -and $Kind -notcontains $place.Kind) { continue }
            foreach ($row in $place.Rows) { if ($row.Chosen) { return $true } }
        }
    }
    return $false
}

function Add-KeptPlace {
    #     いまのファイルの一覧で × の箇所のうち、まだ記録していないものを、一覧の行の順になるように Items に足す
    param($Items)
    if ($null -eq $script:Places -or -not $script:Places.ContainsKey($script:PlaceFile)) { return }
    $kept = New-Object System.Collections.Generic.List[object]
    foreach ($place in $script:Places[$script:PlaceFile].Values) {
        for ($i = $place.Seen; $i -lt $place.Rows.Count; $i++) {
            $row = $place.Rows[$i]
            if ($row.Chosen) { continue }
            $sheet = $place.Location; $cell = ''
            $at = $sheet.LastIndexOf('!')
            if ($at -ge 0 -and @('シート名', '名前の定義') -notcontains $place.Kind) { $cell = $sheet.Substring($at + 1); $sheet = $sheet.Substring(0, $at) }
            $item = New-ReplaceItem $sheet $cell $place.Kind $place.Before $row.After
            $item.Keep = $keepUnchosen
            $item.No = $row.No
            $kept.Add($item)
        }
    }
    if ($kept.Count -eq 0) { return }
    $kept = @($kept | Sort-Object -Property No)
    $found = $Items.ToArray()
    $Items.Clear()
    $k = 0
    foreach ($it in $found) {
        if ($it.No -gt 0) { while ($k -lt $kept.Count -and $kept[$k].No -lt $it.No) { $Items.Add($kept[$k]); $k++ } }
        $Items.Add($it)
    }
    while ($k -lt $kept.Count) { $Items.Add($kept[$k]); $k++ }
}

function Test-Chosen {
    #     -Selection の一覧で ○ の箇所か（-Selection が無ければ、いつも置換する）。置換しないときは、記録の Keep に理由を入れる。
    #     同じ場所に同じ文字の箇所がいくつもあるときは、見つけた順に、一覧の行の順と合わせる。
    #     AnyAfter: 置換後の文字は比べない（シート名を × にすると、数式の中のシート名も変わらないため）
    #     Unique: 1 つしかない箇所（シート名など。何度調べても同じ答えにする）
    #     Copy: 前に決めた箇所の写し（互換用の代替表示など）。前と同じ答えにする
    param($Item, [switch] $AnyAfter, [switch] $Unique, [switch] $Copy)
    if ($null -eq $script:Places) { return $true }
    $key = Get-PlaceKey $Item.Location $Item.Kind $Item.Before
    $reason = $keepUnlisted
    if ($Copy) { $reason = ''; if ($script:PlaceLast.ContainsKey($key)) { $reason = $script:PlaceLast[$key] } }
    elseif ($script:Places.ContainsKey($script:PlaceFile) -and $script:Places[$script:PlaceFile].ContainsKey($key)) {
        $place = $script:Places[$script:PlaceFile][$key]
        if ($Unique) { $place.Seen = 1 } else { $place.Seen++ }
        if ($place.Seen -le $place.Rows.Count) {
            $row = $place.Rows[$place.Seen - 1]
            $Item.No = $row.No
            $reason = ''
            if (-not $row.Chosen) { $reason = $keepUnchosen }
            elseif (-not $AnyAfter -and (ConvertTo-PlaceText $row.After) -cne (ConvertTo-PlaceText $Item.After)) { $reason = $keepChanged }
        }
    }
    $script:PlaceLast[$key] = $reason
    $Item.Keep = $reason
    return -not $reason
}

function Assert-PlaceCount {
    #     同じ場所に同じ文字の箇所がいくつもあり、数が一覧と違うときは、どれを残すのか決められないので例外にする
    if ($null -eq $script:Places -or -not $script:Places.ContainsKey($script:PlaceFile)) { return }
    foreach ($place in $script:Places[$script:PlaceFile].Values) {
        if ($place.Seen -eq 0 -or $place.Seen -eq $place.Rows.Count) { continue }
        $chosen = @($place.Rows | Where-Object { $_.Chosen }).Count
        if ($chosen -gt 0 -and ($chosen -lt $place.Rows.Count -or $place.Seen -gt $place.Rows.Count)) {
            throw ('同じ文字の箇所の数が一覧と違うため、どれを残すのか決められません（{0}）。もう一度 -WhatIf（画面では「試しに実行」）で一覧を作り、選び直してください' -f $place.Label)
        }
    }
}

function Write-PlaceNotice {
    #     一覧と合わなかった箇所を知らせる。Broken: 読めなかった・書き換えないファイル（Relative）
    param($Kept, $Broken)
    if ($null -eq $script:Places) { return }
    $seen = 0; $chosen = 0
    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($file in $script:Places.Keys) {
        foreach ($place in $script:Places[$file].Values) {
            $count = 0
            foreach ($row in $place.Rows) { if ($row.Chosen) { $count++ } }
            if ($count -eq 0) { continue }   # × だけの箇所は、調べていないことがある
            $chosen += $count
            $seen += $place.Seen
            if ($place.Seen -ge $place.Rows.Count -or @($Broken | Where-Object { $_.Replace('/', '\') -eq $file }).Count -gt 0) { continue }
            for ($i = $place.Seen; $i -lt $place.Rows.Count; $i++) { if ($place.Rows[$i].Chosen) { $missing.Add($place.Label) } }
        }
    }
    foreach ($reason in @($keepUnlisted, $keepChanged)) {
        $list = @($Kept | Where-Object { $_.Item.Keep -eq $reason } | ForEach-Object { ('{0} {1}' -f $_.File, $_.Item.Location).Trim() })
        if ($list.Count -gt 0) { Write-Warning ('{0}ので、置換しません（{1} か所）: {2}' -f $(if ($reason -eq $keepUnlisted) { '一覧に無い箇所な' } else { '置換後の文字が一覧と違う' }), $list.Count, (Join-FileName $list)) }
    }
    if ($chosen -eq 0) { return }
    if ($seen -eq 0) { Write-Warning '一覧の箇所が、1 つも見つかりません。置換前・置換後の文字や、調べるフォルダが、一覧を作ったときと同じか確かめてください（もう置換したときも、見つかりません）' }
    elseif ($missing.Count -gt 0) { Write-Warning ('一覧で ○ の箇所のうち、見つからないものがあります（{0} か所）。もう置換したか、一覧を作った後に変わっています: {1}' -f $missing.Count, (Join-FileName $missing)) }
}

function Invoke-Place {
    #     文書の 1 つの要素（Element）を置換し、記録を返す（変わらなければ $null）。-Selection で選んでいない箇所は、元に戻して、記録の Keep に理由を入れる。
    #     Replace: 要素を置換して @(置換前, 置換後) を返す処理。Place: @{ Sheet; Cell; Name; Copy（前に決めた箇所の写しか） }
    param([System.Xml.XmlNode] $Element, [scriptblock] $Replace, $Place, [string] $Kind)
    if ($null -ne $script:Written) { return Invoke-WrittenPlace $Element $Replace $Place $Kind }
    $original = $null
    if ($null -ne $script:Places) { $original = $Element.CloneNode($true) }
    $res = & $Replace $Element
    if (-not $res) { return $null }
    $item = New-ReplaceItem $Place.Sheet $Place.Cell $Kind $res[0] $res[1] $Place.Name
    if (-not (Test-Chosen $item -Copy:([bool]$Place.Copy))) { [void]$Element.ParentNode.ReplaceChild($original, $Element) }
    return $item
}

$replaceText = { param($e) Invoke-TextReplace @($e) }
$replaceEscapedText = { param($e) Invoke-TextReplace @($e) -Escaped }
$replaceRichText = { param($e) Invoke-RichTextReplace $e }
$replaceShapeText = { param($e) Invoke-ShapeTextReplace (Get-BodyParagraphs $e) }

# ---------------------------------------------------------------- 検索の結果に書いた文への置き換え（-SearchResult）


$script:Written = $null       # -SearchResult のとき: ファイルのフルパス → 一覧の行の並び
$script:WrittenRows = $null   # いま調べているファイルの、場所と種類 → 行の並び
$script:WrittenLast = $null   # いま調べているファイルの、最後に使った行（同じ箇所の写しを、同じように扱うため）
$script:GraphicParts = $null  # いま調べているグラフ・SmartArt の、文字の部分ごとの @{ Old; New; Used }
$script:GraphicShared = $false
$fieldLabels = '&\[(?:ページ番号|総ページ数|日付|時刻|パス|ファイル名|シート名|図)\]'
$script:WrittenWhy = @{
    Header    = 'テーブルの見出しのセルは、列の名前と合わせる必要があります。Excel で直してください'
    Formula   = '数式の結果を表示しているセルです。元のセルを置き換えていれば、ファイルを開いたときに新しい文になります'
    Number    = '数・日付・TRUE などのセルです。数を別の数に変えるほかは、Excel で直してください'
    Name      = '名前の定義は、Excel の「数式」タブの「名前の管理」で直してください'
    Text      = '数式は、" " で囲んだ文字だけを変えられます。ほかのところは Excel で直してください'
    Equal     = '数式の行には、「=」で始まる文を書いてください（Excel で数式を文字として入れるには、先頭に '' を付けます）'
    Lines     = 'グラフや図（SmartArt）の文は、改行の印（↵）の数を変えないでください'
    Cells     = 'Word の表の行は、セルの区切り（ | ）の数を変えないでください'
    Paragraph = 'セルの中の段落をまたいで書き換えているので、どの段落に入れるか決められません。Word で直してください'
    Field     = 'ヘッダー・フッターの &[ページ番号] などの項目は、数と順番を変えないでください'
    Long      = 'Excel に入れられる長さを超えます。文を短くしてください'
    Empty     = '文字の入っていないところに文を足すことになるので、Excel や Word で直してください'
    Gone      = '検索した後に、無くなったか、場所が変わっています。もう一度検索してください'
    Changed   = '検索した後に、文が変わっています。もう一度検索してください'
    Already   = 'もう置き換えてあります'
    Twice     = '同じ箇所の行が 2 つあります。先の行だけを使いました'
    Missing   = 'ファイルが見つかりません。検索した後に、名前や場所が変わっていないか確かめてください'
    OldFormat = '古い形式のファイルは書き換えられません。{0}。そのあと、もう一度検索してください' -f (Get-OldFormatHint '.xlsx・.docx')
    Number2   = '「置換後」が日付・％・金額などの数になっていて、書いたとおりの文か分かりません。先頭に '' を付けて、文字として書いてください'
    Zero      = '「置換後」が数になっていて、先頭の 0 や、長い番号の終わりの桁が消えているかもしれません。先頭に '' を付けて、文字として書いてください'
    Error     = '「置換後」の数式がエラーになっています。「=」から始まる文をそのまま書くときは、先頭に '' を付けてください'
    Start     = '「置換後」が = で始まる文字になっています。数式のつもりなら、セルの書式を「標準」にして入れ直してください'
    Other     = 'この箇所は書き換えられません。Excel や Word で直してください'
}

function Read-WrittenList {
    #     検索の結果（Search-Excel -OutXlsx）を読む。「置換後」に文を書いた行だけを、書いた文に置き換える（空欄の行は変えない）
    param([string] $FilePath)

    # 開いたままだと、保存していない文を読めない
    if (-not (New-Object System.IO.FileInfo($FilePath)).IsReadOnly -and (Test-FileLocked $FilePath)) { throw "検索の結果を開いているようです。保存して閉じてから、もう一度実行してください: $FilePath" }
    $read = Read-ListCells $FilePath
    $sheets = $read.Sheets
    $names = @('ファイル', '場所', '種類', '内容', 'フルパス')
    $sheet = $null; $head = 0; $column = @{}
    foreach ($s in $sheets.Keys) {
        foreach ($no in $sheets[$s].Keys) {
            $found = @{}
            foreach ($c in $sheets[$s][$no].Keys) {
                $title = $sheets[$s][$no][$c].Trim()
                if ($title -like '置換後*') { $title = '置換後' }
                if (-not $found.ContainsKey($title)) { $found[$title] = $c }
            }
            if (@($names | Where-Object { -not $found.ContainsKey($_) }).Count -eq 0) { $sheet = $s; $head = $no; $column = $found }
            break   # 見出しは、文字のある最初の行だけを見る
        }
        if ($sheet) { break }
    }
    if (-not $sheet) { throw "検索の結果ではないようです（「$($names -join '」「')」の列がありません）。Search-Excel.ps1 -OutXlsx（画面では「文字を探す（検索）」）で作った Excel を指定してください: $FilePath" }
    # 「条件」のシート（どう検索したか）。結果の「条件」に引き継ぐ
    $script:WrittenFrom = @{}
    if ($sheets.Contains('条件')) { foreach ($cells in $sheets['条件'].Values) { if ($cells['A'] -and -not $script:WrittenFrom.ContainsKey($cells['A'])) { $script:WrittenFrom[$cells['A']] = [string]$cells['B'] } } }
    if (-not $column.ContainsKey('置換後')) { throw "検索の結果に「置換後」の列がありません。もう一度検索して作り直すか、1 行目に「置換後」と書いた列を足してください: $FilePath" }

    # 「置換後」のセルの種類（文字・数・エラー）。数や日付になっていると、書いたつもりの文と違うことがある
    $types = @{}
    if (-not $read.TextOnly) {
        $pkg = Open-ZipPackage -FilePath $FilePath
        try {
            $wb = Get-WorkbookSheetParts $pkg
            $plain = New-Object System.Collections.Generic.List[bool]    # スタイルの番号 → 表示形式が標準・数値・文字列か
            if ($wb.StylesPart) {
                $doc = Read-PartXml -Package $pkg -PartName $wb.StylesPart
                foreach ($xf in $doc.SelectNodes("/*/*[local-name()='cellXfs']/*[local-name()='xf']")) { $plain.Add((@('', '0', '1', '49') -contains $xf.GetAttribute('numFmtId'))) }
            }
            $reader = New-PartXmlReader -Package $pkg -PartName $wb.Sheets[$sheet]
            try {
                while ($reader.Read()) {
                    if ($reader.NodeType -ne [System.Xml.XmlNodeType]::Element -or $reader.LocalName -ne 'c') { continue }
                    $ref = [string]$reader.GetAttribute('r')
                    if ($ref -notmatch ('^' + $column['置換後'] + '\d+$')) { continue }
                    $type = [string]$reader.GetAttribute('t')
                    if (-not $type -or $type -eq 'n') {
                        $type = 'n'
                        $style = [int]('0' + $reader.GetAttribute('s'))
                        if ($style -lt $plain.Count -and -not $plain[$style]) { $type = 'd' }
                    }
                    $types[$ref] = $type
                }
            }
            finally { $reader.Dispose() }
        }
        finally { $pkg.Zip.Dispose() }
    }

    $script:Written = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
    $count = 0; $blank = 0; $filled = 0
    foreach ($no in $sheets[$sheet].Keys) {
        if ($no -le $head) { continue }
        $v = @{}
        foreach ($n in $names) { $v[$n] = [string]$sheets[$sheet][$no][$column[$n]] }
        $file = $v['フルパス'].Trim()
        if (-not $file -or -not $v['種類'].Trim()) { continue }
        $count++
        $new = [string]$sheets[$sheet][$no][$column['置換後']]
        $row = [pscustomobject]@{ No = $no; File = $v['ファイル'].Trim(); Path = $file; Location = $v['場所'].Trim(); Kind = $v['種類'].Trim(); Name = [string]$sheets[$sheet][$no][$column['名前']]
            Old = $v['内容']; New = $null; Used = $false; Done = $false; Reason = '' }
        if (-not $new.Trim() -or $new -ceq $row.Old) { $blank++ }
        else {
            $filled++
            $row.New = $new
            $type = $types[$column['置換後'] + $no]
            if ($type -eq 'e') { $row.Reason = $script:WrittenWhy.Error }
            elseif ($type -eq 'd') { $row.Reason = $script:WrittenWhy.Number2 }
            elseif ($type -eq 'n') { if ($row.Old -match '^0\d' -or $new -match '\d{15}|E\+') { $row.Reason = $script:WrittenWhy.Zero } }
            elseif ($row.Kind -eq '名前の定義') { $row.Reason = $script:WrittenWhy.Name }
            elseif ($new.StartsWith('=') -and -not $row.Old.StartsWith('=')) { $row.Reason = $script:WrittenWhy.Start }
            if (-not $row.Reason -and $row.Old.StartsWith('=') -and @('数式', '入力規則') -contains $row.Kind -and -not $new.StartsWith('=')) { $row.Reason = $script:WrittenWhy.Equal }
        }
        if (-not $script:Written.ContainsKey($file)) { $script:Written[$file] = New-Object System.Collections.Generic.List[object] }
        $script:Written[$file].Add($row)
    }
    if ($count -eq 0) { throw "検索の結果に、見つかった箇所の行がありません: $FilePath" }
    if ($filled -eq 0) { throw "「置換後」に、変える文がどの行にも書かれていません。変えたい行の「置換後」に、変えた後の文を書いて保存してください（「内容」を書き換えても、置き換わりません）: $FilePath" }
    Write-Host ('検索の結果: {0}（置き換える {1} 行・空欄なので変えない {2} 行）' -f $FilePath, $filled, $blank)
}

function Get-WrittenFile {
    #     一覧のファイルのうち、書き換えるもの（シート名を変えるときは、リンクを直すために全部）を、見つかった順に返す
    $all = @($script:Written.Values | ForEach-Object { $_ } | Where-Object { $_.Kind -eq 'シート名' -and $null -ne $_.New -and -not $_.Reason }).Count -gt 0
    foreach ($path in $script:Written.Keys) {
        $rows = $script:Written[$path]
        $change = @($rows | Where-Object { $null -ne $_.New -and -not $_.Reason })
        if ($change.Count -eq 0 -and -not $all) { continue }
        $why = ''
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { $why = $script:WrittenWhy.Missing }
        elseif (@('.xls', '.xlsb', '.doc') -contains [System.IO.Path]::GetExtension($path)) { $why = $script:WrittenWhy.OldFormat }
        if ($why) { foreach ($r in $change) { $r.Reason = $why }; continue }
        $info = New-Object System.IO.FileInfo($path)
        # 検索したフォルダ（残すファイルのフォルダの分け方と、表示する名前を、検索の結果と同じにする）
        $relative = $info.Name
        $root = $info.DirectoryName
        $name = $rows[0].File.Replace('/', '\')
        if ($info.FullName.Replace('/', '\').EndsWith('\' + $name, [System.StringComparison]::OrdinalIgnoreCase)) {
            $relative = $info.FullName.Substring($info.FullName.Length - $name.Length)
            $root = $info.FullName.Substring(0, $info.FullName.Length - $name.Length).TrimEnd('\', '/')
        }
        [pscustomobject]@{ Info = $info; Root = $root; Relative = $relative; IsWord = (Test-WordPath $info.FullName) }
    }
}

function Set-WrittenFile {
    #     これから調べるファイルの、一覧の行を用意する
    param([string] $FilePath)
    $script:WrittenRows = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)
    $script:WrittenLast = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)
    $set = [WrittenSet]::new()
    $kinds = @{}
    foreach ($r in $script:Written[$FilePath]) {
        $r.Used = $false
        $key = $r.Location + "`n" + $r.Kind
        if (-not $script:WrittenRows.ContainsKey($key)) { $script:WrittenRows[$key] = [System.Collections.Generic.List[object]]::new() }
        $script:WrittenRows[$key].Add($r)
        if ($null -eq $r.New -or $r.Reason) { continue }
        [void]$set.Texts.Add([WrittenText]::Flat($r.Old))
        $kinds[$r.Kind] = $true
    }
    $script:Rules = @()
    $script:RuleChecks = @($set)
    # 書いた行のある種類だけを調べる
    $script:wantValue = $kinds.ContainsKey('値') -or $kinds.ContainsKey('段落') -or $kinds.ContainsKey('表')
    $script:wantFormula = $kinds.ContainsKey('数式')
    $script:wantComment = $kinds.ContainsKey('コメント')
    $script:wantShape = $kinds.ContainsKey('図形')
    $script:wantHeaderFooter = $kinds.ContainsKey('ヘッダー・フッター')
    $script:wantValidation = $kinds.ContainsKey('入力規則')
}

function Find-WrittenRow {
    #     場所（Invoke-Place の Place）・種類・いまの文が合う、一覧の行を返す（無いとき・「置換後」が空欄のときは $null）。
    #     同じ場所に同じ文の箇所がいくつもあるときは、見つけた順に、一覧の行の順と合わせる（空欄の行も 1 つと数える）
    param($Place, [string] $Kind, [string] $Text)
    $location = [string]$Place.Sheet
    if ($Place.Cell) { $location = '{0}!{1}' -f $Place.Sheet, $Place.Cell }
    $key = $location.Trim() + "`n" + $Kind
    $flat = [WrittenText]::Flat($Text)
    $row = $null
    if ($Place.Copy) { [void]$script:WrittenLast.TryGetValue($key + "`n" + $flat, [ref]$row) }
    else {
        $rows = $null
        if (-not $script:WrittenRows.TryGetValue($key, [ref]$rows)) { return $null }
        foreach ($r in $rows) {
            if ($r.Used -or [WrittenText]::Flat($r.Old) -cne $flat) { continue }
            if ($Place.Name -and $r.Name -and $r.Name.Trim() -cne ([string]$Place.Name).Trim()) { continue }
            $row = $r
            break
        }
        if (-not $row) { return $null }
        $row.Used = $true
        $script:WrittenLast[$key + "`n" + $flat] = $row
    }
    if (-not $row -or $null -eq $row.New -or $row.Reason) { return $null }
    return $row
}

function Set-WrittenRule {
    #     次の置換で使う規則を、一覧の行（Old・New。置換した箇所の記録なら Before・After）にする。$null なら、何も置換しない
    param($Row, [switch] $Space)
    # -SearchResult でないときは、指定された規則を変えない（ふつうの置換でも通る処理から呼ぶため）
    if ($null -eq $script:Written) { return }
    if (-not $Row) { $script:Rules = @(); return }
    $old = $Row.Old; $new = $Row.New
    if ($Row.PSObject.Properties['Before']) { $old = $Row.Before; $new = $Row.After }
    $script:Rules = @([pscustomobject]@{ Find = $old; Rx = [WrittenText]::new($old, $new, [bool]$Space); To = $new; Literal = $false; Protect = $null; Parts = $null; Hit = $false; HitOriginal = $false })
}

function Set-WrittenReason {
    param($Row, [string] $Reason)
    if ($Row -and -not $Row.Reason) { $Row.Reason = $Reason }
}

function Test-NumberText {
    #     数のセルにそのまま書ける、ふつうの書き方の数か（007・1,234・1E+20 などは、書いたとおりに残らないので除く）
    param([string] $Text)
    return $Text.Trim() -match '^-?(?:0|[1-9]\d*)(?:\.\d+)?$' -and ($Text -replace '\D', '').Length -le 15
}

function Test-WrittenNumber {
    #     一覧に、数を別の数に変える行があるか（そのシートの行だけを見る）
    param([string] $FilePath, [string] $Sheet)
    foreach ($r in $script:Written[$FilePath]) {
        if ($r.Kind -eq '値' -and $null -ne $r.New -and -not $r.Reason -and $r.Location.StartsWith($Sheet + '!') -and (Test-NumberText $r.Old) -and (Test-NumberText $r.New)) { return $true }
    }
    return $false
}

function Complete-WrittenRow {
    #     書いた文に置き換えた行に印を付けて、記録を返す
    param($Row, $Place, [string] $Kind)
    $Row.Done = $true
    return New-ReplaceItem $Place.Sheet $Place.Cell $Kind $Row.Old $Row.New $Row.Name
}

function Get-ElementText {
    #     文書の要素（セルの文字列・コメント・図形など）の、いまの文（Search-Excel と同じ）
    param($Element)
    if ($Element.ChildNodes.Count -eq 1 -and $Element.FirstChild.LocalName -eq 't') { return ConvertFrom-OoxmlEscape $Element.InnerText }
    if ($Element.SelectSingleNode("*[local-name()='p']")) { return Get-ShapeText (Get-ShapeTextLines (Get-BodyParagraphs $Element)) }
    $nodes = $Element.SelectNodes(".//*[local-name()='t'][not(ancestor::*[local-name()='rPh'])]")
    if ($nodes.Count -gt 0) { return Get-NodeText $nodes -Escaped }
    return ConvertFrom-OoxmlEscape $Element.InnerText
}

function Invoke-WrittenPlace {
    #     Invoke-Place の、-SearchResult のときの処理
    param([System.Xml.XmlNode] $Element, [scriptblock] $Replace, $Place, [string] $Kind)
    $text = Get-ElementText $Element
    if ($null -ne $script:GraphicParts) { $row = Find-GraphicPart $text -Copy:([bool]$Place.Copy) } else { $row = Find-WrittenRow $Place $Kind $text }
    if (-not $row) { return $null }
    Set-WrittenRule $row
    $res = & $Replace $Element
    Set-WrittenRule $null
    if (-not $res) { return $null }
    if ($null -ne $script:GraphicParts) { return New-ReplaceItem $Place.Sheet $Place.Cell $Kind $res[0] $res[1] $Place.Name }
    return Complete-WrittenRow $row $Place $Kind
}

function Set-LinesText {
    #     文字の行の並び（図形・テキストボックス・Word のコメント）を、一覧に書いた文（いまの規則）にする。
    #     変わらない行はそのまま残し、変わる行は上から順に組にする。行が減ったら残りの行を消し、増えたら最後の行に改行を足して入れる。
    #     Remove: 行を消す関数の名前。返り値: 変えたら @(前, 後)、変わらなければ $null
    param($Lines, [string] $Remove)
    if (@($script:Rules).Count -eq 0) { return $null }
    $rule = $script:Rules[0]
    $row = $rule.Rx
    $before = Get-ShapeText $Lines
    $split = { param([string] $Text) , @($Text.Split([string[]]@('↵'), [System.StringSplitOptions]::None)) }
    $old = & $split ([WrittenText]::ToLine($row.Old))
    $new = & $split $row.New
    # Word の空の段落は、一覧の文に出ていない
    $at = New-Object System.Collections.Generic.List[int]
    $texts = New-Object System.Collections.Generic.List[string]
    $skipBlank = $Remove -eq 'Remove-WordLine'
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        $t = -join @($Lines[$i].Nodes | ForEach-Object { $_.InnerText })
        if ($skipBlank -and -not $t.Trim()) { continue }
        $at.Add($i); $texts.Add($t)
    }
    if ($skipBlank) {
        if (@($old | Where-Object { -not $_.Trim() }).Count -gt 0) { $new = @($new | Where-Object { $_.Trim() }) }
        $old = @($old | Where-Object { $_.Trim() })
    }
    else { while ($texts.Count -gt 0 -and -not $texts[$texts.Count - 1]) { $texts.RemoveAt($texts.Count - 1); $at.RemoveAt($at.Count - 1) } }
    $same = { param([string] $A, [string] $B) [WrittenText]::Flat($A) -ceq [WrittenText]::Flat($B) }
    if ($texts.Count -eq 0 -or -not (& $same ($texts -join '↵') ($old -join '↵'))) { return $null }

    $head = 0
    while ($head -lt $texts.Count -and $head -lt $new.Count -and (& $same $texts[$head] $new[$head])) { $head++ }
    $foot = 0
    while ($foot -lt $texts.Count - $head -and $foot -lt $new.Count - $head -and (& $same $texts[$texts.Count - 1 - $foot] $new[$new.Count - 1 - $foot])) { $foot++ }
    $from = $texts.Count - $head - $foot
    $to = $new.Count - $head - $foot
    $target = @{}   # 行の番号（texts の） → 新しい文
    if ($from -eq 0) {
        # 行を足すだけのときは、上の行（いちばん上に足すときは、下の行）に続ける
        $added = @(for ($k = 0; $k -lt $to; $k++) { $new[$head + $k] })
        if ($head -gt 0) { $target[$head - 1] = (@($texts[$head - 1]) + $added) -join "`n" } else { $target[0] = ($added + @($texts[0])) -join "`n" }
    }
    for ($k = 0; $k -lt [math]::Min($from, $to); $k++) { $target[$head + $k] = $new[$head + $k] }
    if ($from -gt 0 -and $to -gt $from) { $target[$head + $from - 1] = (@(for ($k = $from - 1; $k -lt $to; $k++) { $new[$head + $k] })) -join "`n" }
    foreach ($i in $target.Keys) { if ($Lines[$at[$i]].Nodes.Count -eq 0) { $script:LinesFailed = $true; return $null } }

    foreach ($i in $target.Keys) {
        $nodes = $Lines[$at[$i]].Nodes.ToArray()
        # 改行は、下で図形の改行（<a:br>）にする（Word は Write-WordPieces が <w:br> にする）
        $line = [pscustomobject]@{ Old = $texts[$i]; New = $target[$i] }
        Set-WrittenRule $line
        [void](Invoke-RuleReplace $nodes $script:Rules[0])
        if (-not $skipBlank) { foreach ($n in $nodes) { Split-ShapeRun $n } }
    }
    $script:Rules = @($rule)
    for ($k = $from - 1; $k -ge $to; $k--) { if ($Lines.Count -gt 1) { & $Remove $Lines $at[$head + $k] } }
    return @($before, $row.New)
}

function Split-ShapeRun {
    #     図形の文字（<a:r> の <a:t>）の中の改行を、図形の改行（<a:br>）にする
    param($TextNode)
    $parts = @($TextNode.InnerText.Replace("`r`n", "`n").Split([char]10))
    if ($parts.Count -le 1) { return }
    $run = $TextNode.ParentNode
    $TextNode.InnerText = $parts[0]
    $last = $run
    for ($i = 1; $i -lt $parts.Count; $i++) {
        $br = $run.OwnerDocument.CreateElement($run.Prefix, 'br', $run.NamespaceURI)
        $style = $run.SelectSingleNode("*[local-name()='rPr']")
        if ($style) { [void]$br.AppendChild($style.CloneNode($true)) }
        $next = $run.CloneNode($true)
        $next.SelectSingleNode("*[local-name()='t']").InnerText = $parts[$i]
        [void]$run.ParentNode.InsertAfter($br, $last)
        [void]$run.ParentNode.InsertAfter($next, $br)
        $last = $next
    }
}

function Split-WrittenText {
    #     区切り（セルの「 | 」・行の ↵ など）でつないだ文を、書いた文から、元の部分ごとの文に分ける。区切りの数が違えば $null。
    #     Parts: 元の部分ごとの文（中に区切りと同じ文字があってもよい）
    param([string] $New, [string[]] $Parts, [string] $Separator)
    $pieces = @($New.Split([string[]]@($Separator), [System.StringSplitOptions]::None))
    $counts = @($Parts | ForEach-Object { @(([string]$_).Split([string[]]@($Separator), [System.StringSplitOptions]::None)).Count })
    if (($counts | Measure-Object -Sum).Sum -ne $pieces.Count) { return $null }
    $at = 0
    $result = New-Object System.Collections.Generic.List[string]
    foreach ($n in $counts) { $result.Add(($pieces[$at..($at + $n - 1)] -join $Separator)); $at += $n }
    return , $result.ToArray()
}

function Find-GraphicRow {
    #     グラフ・SmartArt の、一覧の行を返す。一覧では 1 つの図の文字を ↵ でつないであるので、部分（タイトル・系列名・図の中の文字など）ごとに分けて、
    #     $script:GraphicParts に入れる
    param($Package, $Node, $Rels, $Place, [bool] $Shown)
    $found = Get-GraphicFrameTexts -Package $Package -Frame $Node -DrawingRels $Rels -Shown:$Shown
    $texts = @(foreach ($t in $found) { [WrittenText]::ToLine($t) })
    if ($texts.Count -eq 0) { return $null }
    $row = Find-WrittenRow $Place '図形' ($texts -join '↵')
    if (-not $row) { return $null }
    $new = Split-WrittenText ([WrittenText]::ToLine($row.New)) $texts '↵'
    if ($null -eq $new) { Set-WrittenReason $row $script:WrittenWhy.Lines; return $null }
    $script:GraphicParts = @(for ($i = 0; $i -lt $texts.Count; $i++) { [pscustomobject]@{ Old = $texts[$i]; New = $new[$i]; Used = $false } })
    # 表を参照する文字（Word）は、同じ文字がいくつあっても、一覧には 1 回だけ出ている
    $script:GraphicShared = $Shown
    return $row
}

function Find-GraphicPart {
    #     グラフ・SmartArt の中の文字に合う部分を返す（変えないなら $null）。Copy: 前に置き換えた部分の写し
    param([string] $Text, [switch] $Copy)
    $flat = [WrittenText]::Flat($Text)
    foreach ($p in $script:GraphicParts) {
        if ([WrittenText]::Flat($p.Old) -cne $flat) { continue }
        if ($Copy) { if ($p.Old -cne $p.New) { return $p }; continue }
        if ($p.Used -and -not $script:GraphicShared) { continue }
        $p.Used = $true
        if ($p.Old -ceq $p.New) { return $null }
        return $p
    }
}

function Test-FormulaText {
    #     数式の変わるところが、" " で囲んだ文字だけか（ほかを変えると、参照先が変わったり、開けないファイルになったりする）。返り値: できない理由（できるなら空）
    param([string] $Old, [string] $New)
    $rx = '"(?:[^"]|"")*"'
    if ([regex]::Replace([WrittenText]::ToLine($Old), $rx, '""').Trim() -cne [regex]::Replace([WrittenText]::ToLine($New), $rx, '""').Trim()) { return $script:WrittenWhy.Text }
    foreach ($m in [regex]::Matches($New, $rx)) { if ($m.Length -gt 257) { return $script:WrittenWhy.Long } }
    if ($New.Length -gt 8192) { return $script:WrittenWhy.Long }
    return ''
}

function Set-FormulaRule {
    #     数式（先頭の = を除いた文字）を、一覧に書いた数式にする規則を用意する
    param([string] $SheetName, [string] $Ref, [string] $Text)
    Set-WrittenRule $null
    $row = Find-WrittenRow @{ Sheet = $SheetName; Cell = $Ref } '数式' ('=' + $Text)
    if (-not $row) { return }
    $why = Test-FormulaText $row.Old $row.New
    if ($why) { Set-WrittenReason $row $why; return }
    $row.Done = $true
    Set-WrittenRule ([pscustomobject]@{ Old = $row.Old.TrimStart().Substring(1); New = $row.New.TrimStart().Substring(1) })
}

function Set-ValidationRule {
    #     入力規則の文字（Get-ValidationTexts の 1 つ）を、一覧に書いた文にする規則を用意する
    param([string] $SheetName, [string] $Ref, [string] $Name, $Validation)
    Set-WrittenRule $null
    $row = Find-WrittenRow @{ Sheet = $SheetName; Cell = $Ref; Name = $Name } '入力規則' $Validation.Text
    if (-not $row) { return }
    $why = ''
    $old = $row.Old; $new = $row.New
    if (-not $Validation.IsList -and -not $Validation.Attribute) {
        $why = Test-FormulaText $old $new
        $old = $old.TrimStart().Substring(1); $new = $new.TrimStart().Substring(1)
    }
    elseif ($new.Length -gt $(if ($Validation.Attribute -like '*Title') { 32 } elseif ($Validation.Attribute -eq 'error') { 225 } else { 255 })) { $why = $script:WrittenWhy.Long }
    if ($why) { Set-WrittenReason $row $why; return }
    $row.Done = $true
    Set-WrittenRule ([pscustomobject]@{ Old = $old; New = $new })
}

function Set-HeaderFooterText {
    #     ヘッダー・フッター（oddHeader などの要素）の、左・中央・右の文を、一覧に書いた文にする。返り値: 置き換えた位置ごとの記録
    param($Element, [string] $SheetName, [string] $Label)
    foreach ($key in @('L', 'C', 'R')) {
        $tokens = Split-HeaderFooterText $Element.InnerText
        $section = @((Get-HeaderFooterSections $tokens) | Where-Object { $_.Key -eq $key })[0]
        if (-not $section) { continue }
        $place = @{ Sheet = $SheetName; Name = ('{0}（{1}）' -f $Label, $section.Section) }
        $row = Find-WrittenRow $place 'ヘッダー・フッター' $section.Text
        if (-not $row) { continue }

        # ページ番号などの項目で区切った、文字の並び（Tokens は文字、After はその並びの前にある区切りの番号）
        $runs = New-Object System.Collections.Generic.List[object]
        $runs.Add([pscustomobject]@{ Tokens = (New-Object System.Collections.Generic.List[object]); After = -1 })
        $labels = New-Object System.Collections.Generic.List[string]
        for ($i = 0; $i -lt $tokens.Count; $i++) {
            $t = $tokens[$i]
            if ($t.Section -ne $key) { continue }
            if ($t.Kind -eq 'Field') { $labels.Add($t.InnerText); $runs.Add([pscustomobject]@{ Tokens = (New-Object System.Collections.Generic.List[object]); After = $i }) }
            else {
                if ($t.Kind -eq 'Text') { $runs[$runs.Count - 1].Tokens.Add($t) }
                if ($runs[$runs.Count - 1].Tokens.Count -eq 0) { $runs[$runs.Count - 1].After = $i }
            }
        }
        $new = [WrittenText]::ToLine($row.New)
        $written = @([regex]::Matches($new, $fieldLabels) | ForEach-Object { $_.Value })
        if (($written -join "`n") -cne ($labels -join "`n")) { Set-WrittenReason $row $script:WrittenWhy.Field; continue }
        $texts = [regex]::Split($new, $fieldLabels)
        for ($i = $runs.Count - 1; $i -ge 0; $i--) {
            $run = $runs[$i]
            $old = -join @($run.Tokens | ForEach-Object { $_.InnerText })
            if ($run.Tokens.Count -eq 0) {
                if ($texts[$i]) { $tokens.Insert($run.After + 1, [pscustomobject]@{ Section = $key; Kind = 'Text'; Raw = ''; InnerText = $texts[$i].Replace('↵', "`n") }) }
                continue
            }
            Set-WrittenRule ([pscustomobject]@{ Old = $old; New = $texts[$i] })
            [void](Invoke-TextReplace $run.Tokens.ToArray())
            Set-WrittenRule $null
        }
        $text = Join-HeaderFooterText $tokens
        if ($text.Length -gt 255) { Set-WrittenReason $row $script:WrittenWhy.Long; continue }
        $Element.InnerText = $text
        Complete-WrittenRow $row $place 'ヘッダー・フッター'
    }
}

function Get-WrittenSheetRow {
    #     シート名を変える行（無ければ $null）
    param([string] $Name)
    $rows = $null
    if (-not $script:WrittenRows.TryGetValue($Name.Trim() + "`nシート名", [ref]$rows)) { return $null }
    foreach ($r in $rows) { if ($null -ne $r.New -and -not $r.Reason -and [WrittenText]::Flat($r.Old) -ceq [WrittenText]::Flat($Name)) { return $r } }
}

function Get-WrittenSheetName {
    param([string] $Name)
    $row = Get-WrittenSheetRow $Name
    if ($row) { return $row.New.Trim().Replace('↵', "`n") }
    return $Name
}

function Set-ThreadNoteRule {
    #     スレッド形式のコメントの互換用のメモ（全部のコメントの文が 1 つに入っている）を、置き換えたコメントに合わせる規則を用意する
    param($Items)
    $script:Rules = @(foreach ($it in $Items) {
            $lines = @($it.Before.Split([string[]]@('↵'), [System.StringSplitOptions]::None) | ForEach-Object { [regex]::Escape($_.Trim()) })
            New-ReplaceRule ('(?-i)(?<=\n[ \t]*)' + ($lines -join '[ \t]*\r?\n[ \t]*') + '(?=[ \t]*(?:\r?\n|\z))') $it.After.Replace('$', '$$').Replace('↵', "`n") $false
        })
}

function Update-WrittenStrings {
    #     共有文字列のセルを、一覧に書いた文にする。同じ文字列を使うセルでも、セルごとに違う文にできるように、新しい文字列を足してセルを付け替える
    #     （Repoint: シートのパーツ → セル番地 → 新しい番号）。返り値: 変えたか
    param($Package, [string] $PartName, $Sheets, $Items, [hashtable] $Repoint, [hashtable] $Changes)
    $doc = Read-PartXmlForEdit -Package $Package -PartName $PartName
    $list = @($doc.DocumentElement.SelectNodes("*[local-name()='si']"))
    $texts = @{}
    for ($i = 0; $i -lt $list.Count; $i++) {
        if (-not (Test-RichTextMatch $list[$i])) { continue }
        $text = Get-ElementText $list[$i]
        if (Test-AnyRuleMatch $text) { $texts[$i] = $text }
    }
    if ($texts.Count -eq 0) { return $false }
    $uses = @{}   # 番号 → @{ Kept（変えないセルの数）; Texts（新しい文 → セルの並び） }
    foreach ($i in $texts.Keys) { $uses[$i] = @{ Kept = 0; Texts = (New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)) } }
    foreach ($sh in $Sheets) {
        if ($sh.IsChart) { continue }
        foreach ($x in (Get-SharedStringCells $Package $sh $texts)) {
            $place = @{ Sheet = $sh.Name; Cell = $x.Ref }
            $row = $null
            if ($x.Ref) { $row = Find-WrittenRow $place '値' $texts[$x.Index] }
            if ($row -and $sh.Headers.ContainsKey($x.Ref)) { Set-WrittenReason $row $script:WrittenWhy.Header; $row = $null }
            $use = $uses[$x.Index]
            if (-not $row) { $use.Kept++; continue }
            if (-not $use.Texts.ContainsKey($row.New)) { $use.Texts[$row.New] = New-Object System.Collections.Generic.List[object] }
            $use.Texts[$row.New].Add([pscustomobject]@{ Sheet = $sh; Place = $place; Row = $row })
        }
    }
    $root = $doc.DocumentElement
    $added = 0; $changed = $false
    foreach ($i in @($uses.Keys | Sort-Object)) {
        $alone = $uses[$i].Kept -eq 0 -and $uses[$i].Texts.Count -eq 1
        foreach ($new in $uses[$i].Texts.Keys) {
            $cells = $uses[$i].Texts[$new]
            $si = $list[$i]
            if (-not $alone) { $si = $list[$i].CloneNode($true) }
            Set-WrittenRule $cells[0].Row
            $res = Invoke-RichTextReplace $si
            Set-WrittenRule $null
            if (-not $res) { continue }
            $changed = $true
            if (-not $alone) { [void]$root.AppendChild($si) }
            foreach ($c in $cells) {
                if (-not $alone) {
                    if (-not $Repoint.ContainsKey($c.Sheet.Part)) { $Repoint[$c.Sheet.Part] = @{} }
                    $Repoint[$c.Sheet.Part][$c.Place.Cell] = $list.Count + $added
                }
                $Items.Add((Complete-WrittenRow $c.Row $c.Place '値'))
            }
            if (-not $alone) { $added++ }
        }
    }
    if (-not $changed) { return $false }
    if ($added -gt 0 -and $root.HasAttribute('uniqueCount')) { $root.SetAttribute('uniqueCount', [string]([int]$root.GetAttribute('uniqueCount') + $added)) }
    $Changes[$PartName.ToLowerInvariant()] = ConvertTo-XmlString $doc
    return $true
}

function Set-WordBlockText {
    #     Word の段落・表の行（Get-WordBlocks）を、一覧に書いた文にする。返り値: 書き換えた w:t の並び（できなければ $null）
    param($Block, $Row, $Nsm)
    $written = New-Object System.Collections.Generic.List[object]
    if ($Block.Kind -ne '表') {
        $pieces = Get-WordPieces $Block.Node $Nsm
        Set-WrittenRule $Row
        $res = Invoke-TextReplace $pieces
        Set-WrittenRule $null
        if (-not $res) { return $null }
        foreach ($t in @(Write-WordPieces $pieces $Nsm)) { $written.Add($t) }
        return , $written
    }

    $flat = { param([string] $Text) ($Text -replace '\s*\n\s*', ' ') }
    $new = [WrittenText]::ToLine($Row.New)
    if ($new.EndsWith(' |')) { $new += ' ' }   # 最後のセルが空のとき、書いた人が消しやすい空白を補う
    if ($new.StartsWith('| ')) { $new = ' ' + $new }
    $old = @($Block.Cells | ForEach-Object { & $flat $_ })
    $texts = Split-WrittenText $new $old ' | '
    if ($null -eq $texts) { Set-WrittenReason $Row $script:WrittenWhy.Cells; return $null }
    $plan = New-Object System.Collections.Generic.List[object]    # @{ Paragraph; Old; New }
    for ($c = 0; $c -lt $old.Count; $c++) {
        if ([WrittenText]::Flat($texts[$c]) -ceq [WrittenText]::Flat($old[$c])) { continue }
        $paras = @(foreach ($p in $Block.Paragraphs[$c]) { $t = Get-WordParagraphText $p $Nsm; if ($t) { [pscustomobject]@{ Paragraph = $p; Old = (& $flat $t); New = '' } } })
        if ($paras.Count -eq 0) { Set-WrittenReason $Row $script:WrittenWhy.Empty; return $null }
        if ($paras.Count -eq 1) { $paras[0].New = $texts[$c]; $plan.Add($paras[0]); continue }
        # いくつもの段落をつないだ文なので、変える部分がどの段落かを見て、段落ごとの文にする
        $joined = @($paras | ForEach-Object { $_.Old }) -join ' '
        $edits = @([WrittenText]::new($joined, $texts[$c], $false).Matches($joined))
        $start = 0; $used = 0
        foreach ($p in $paras) {
            $end = $start + $p.Old.Length
            $text = $p.Old
            for ($k = $edits.Count - 1; $k -ge 0; $k--) {
                $from = $edits[$k].Index; $length = $edits[$k].Length; $add = $edits[$k].New
                # 段落の先頭に足すときは、前の段落との間の空白と一緒になっている
                if ($from -eq $start - 1 -and $add.StartsWith(' ')) { $from++; $length--; $add = $add.Substring(1) }
                if ($from -lt $start -or $from + $length -gt $end) { continue }
                $text = $text.Remove($from - $start, $length).Insert($from - $start, $add)
                $used++
            }
            if ($text -cne $p.Old) { $p.New = $text; $plan.Add($p) }
            $start = $end + 1
        }
        if ($used -ne $edits.Count) { Set-WrittenReason $Row $script:WrittenWhy.Paragraph; return $null }
    }
    foreach ($p in $plan) {
        $pieces = Get-WordPieces $p.Paragraph $Nsm
        Set-WrittenRule ([pscustomobject]@{ Old = $p.Old; New = $p.New }) -Space
        if (Invoke-TextReplace $pieces) { foreach ($t in @(Write-WordPieces $pieces $Nsm)) { $written.Add($t) } }
        Set-WrittenRule $null
    }
    if ($written.Count -eq 0 -and $plan.Count -eq 0) { return $null }
    return , $written
}

function Set-LeftReason {
    #     書いた文に置き換えられなかった行の理由を、いまのファイルを見て決める
    param([string] $FilePath)
    $left = @($script:Written[$FilePath] | Where-Object { $null -ne $_.New -and -not $_.Done -and -not $_.Reason })
    if ($left.Count -eq 0) { return }
    $now = @{}
    foreach ($h in @(& (Join-Path $PSScriptRoot 'Search-Excel.ps1') -Pattern '(?s).' -Path $FilePath -IncludeWord 6>$null 3>$null)) {
        $key = $h.Location + "`n" + $h.Kind
        if (-not $now.ContainsKey($key)) { $now[$key] = New-Object System.Collections.Generic.List[string] }
        $now[$key].Add([WrittenText]::Flat($h.Text))
    }
    $done = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    foreach ($r in $script:Written[$FilePath]) { if ($r.Done) { [void]$done.Add($r.Location + "`n" + $r.Kind + "`n" + $r.Old) } }
    $cells = New-Object System.Collections.Generic.List[object]    # 文字でないかもしれないセル
    foreach ($r in $left) {
        $key = $r.Location + "`n" + $r.Kind
        $texts = $now[$key]
        if ($null -eq $texts) { $r.Reason = $script:WrittenWhy.Gone; continue }
        if ($texts -ccontains [WrittenText]::Flat($r.New)) { $r.Reason = $script:WrittenWhy.Already; continue }
        if ($texts -cnotcontains [WrittenText]::Flat($r.Old)) { $r.Reason = $script:WrittenWhy.Changed; continue }
        if ($done.Contains($key + "`n" + $r.Old)) { $r.Reason = $script:WrittenWhy.Twice; continue }
        $r.Reason = $script:WrittenWhy.Other
        if ($r.Kind -eq '値' -and $r.Location.Contains('!')) { $cells.Add($r) }
    }
    if ($cells.Count -eq 0) { return }
    $pkg = Open-ZipPackage -FilePath $FilePath
    try {
        $parts = (Get-WorkbookSheetParts $pkg).Sheets
        foreach ($g in @($cells | Group-InOrder { $_.Location.Substring(0, $_.Location.LastIndexOf('!')) })) {
            if (-not $parts.Contains($g.Name)) { continue }
            $rows = @{}
            foreach ($r in $g.Group) { $rows[$r.Location.Substring($g.Name.Length + 1)] = $r }
            $reader = New-PartXmlReader -Package $pkg -PartName $parts[$g.Name]
            $r = $null
            try {
                while ($reader.Read()) {
                    if ($reader.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
                    if ($reader.LocalName -eq 'c') {
                        $r = $rows[[string]$reader.GetAttribute('r')]
                        # 数・日付・TRUE・エラー（文字は s・str・inlineStr）
                        if ($r -and @('', 'n', 'd', 'b', 'e') -contains [string]$reader.GetAttribute('t')) { $r.Reason = $script:WrittenWhy.Number }
                    }
                    elseif ($r -and $reader.LocalName -eq 'f') { $r.Reason = $script:WrittenWhy.Formula }
                }
            }
            finally { $reader.Dispose() }
        }
    }
    finally { $pkg.Zip.Dispose() }
}

function Write-WrittenNotice {
    #     書いた文に置き換えられなかった行を、理由ごとに知らせる
    $left = @($script:Written.Values | ForEach-Object { $_ } | Where-Object { $null -ne $_.New -and $_.Reason } | Sort-Object No)
    foreach ($g in @($left | Group-InOrder Reason)) {
        $places = @($g.Group | Select-Object -First 5 | ForEach-Object { '{0} 行目 {1}（{2}）' -f $_.No, $_.Location, $_.File }) -join '、'
        if ($g.Count -gt 5) { $places += ' ほか {0} 行' -f ($g.Count - 5) }
        if ($g.Name -ceq $script:WrittenWhy.Already) { Write-Host ('もう置き換えてある行（{0} 行）: {1}' -f $g.Count, $places) }
        else { Write-Warning ('置き換えていない行があります（{0} 行）: {1}。{2}' -f $g.Count, $places, $g.Name) }
    }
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
    #     Place: グラフのある場所（Invoke-Place と同じ）。返り値: 置換する箇所ごとの記録
    param($Package, [string] $PartName, [hashtable] $Changes, $Place, [hashtable] $Shown)

    $result = New-Object System.Collections.Generic.List[object]
    $doc = Read-PartXmlForEdit -Package $Package -PartName $PartName
    if ($null -eq $doc) { return , $result }
    $edited = $false
    if ($null -ne $Shown) {
        $said = [System.Collections.Hashtable]::new([System.StringComparer]::Ordinal)    # 項目名は系列ごとに同じものがあるので、記録は 1 回だけ（置換前の文字 → 記録）
        foreach ($n in @($doc.SelectNodes("//*[local-name()='strCache' or local-name()='multiLvlStrCache']//*[local-name()='v'] | //*[local-name()='txData'][*[local-name()='f']]/*[local-name()='v'] | //*[local-name()='strDim']//*[local-name()='pt']"))) {
            if ($null -ne $script:Written) { Set-WrittenRule (Find-GraphicPart $n.InnerText) }
            $res = Invoke-TextReplace @($n)
            if (-not $res) { continue }
            if (-not $said.ContainsKey($res[0])) {
                $said[$res[0]] = New-ReplaceItem $Place.Sheet $Place.Cell '図形' $res[0] $res[1] $Place.Name
                [void](Test-Chosen $said[$res[0]] -Copy:([bool]$Place.Copy))
                $result.Add($said[$res[0]])
            }
            if ($said[$res[0]].Keep) { $n.InnerText = $res[0]; continue }
            $edited = $true
            $Shown[$PartName] = $true
        }
    }
    # どの文字かの決め方は Search-Excel と同じ
    foreach ($n in @($doc.SelectNodes("//*[local-name()='rich'] | //*[local-name()='ser']/*[local-name()='tx']/*[local-name()='v'] | //*[local-name()='txData'][not(*[local-name()='f'])]/*[local-name()='v']"))) {
        $item = Invoke-Place $n $(if ($n.LocalName -eq 'rich') { $replaceShapeText } else { $replaceText }) $Place '図形'
        if ($item) { $result.Add($item); if (-not $item.Keep) { $edited = $true } }
    }
    if ($edited) {
        # 新しい種類のグラフ（chartEx）のタイトルは、書式（cx:txPr）の中にも同じ文字の写しがある
        $copy = @{ Sheet = $Place.Sheet; Cell = $Place.Cell; Name = $Place.Name; Copy = $true }
        foreach ($n in @($doc.SelectNodes("//*[local-name()='txPr'][.//*[local-name()='t']]"))) { [void](Invoke-Place $n $replaceShapeText $copy '図形') }
        $Changes[$PartName.ToLowerInvariant()] = ConvertTo-XmlString $doc
    }
    foreach ($u in @((Get-PartRelationships -Package $Package -PartName $PartName) | Where-Object { $_.Kind -eq 'chartUserShapes' })) {
        $userDoc = Read-PartXmlForEdit -Package $Package -PartName $u.Target
        if ($null -eq $userDoc) { continue }
        $edited = $false
        foreach ($body in @($userDoc.SelectNodes("//*[local-name()='sp']/*[local-name()='txBody']"))) {
            $item = Invoke-Place $body $replaceShapeText $Place '図形'
            if ($item) { $result.Add($item); if (-not $item.Keep) { $edited = $true } }
        }
        if ($edited) { $Changes[$u.Target.ToLowerInvariant()] = ConvertTo-XmlString $userDoc }
    }
    return , $result
}

function Update-SmartArtText {
    #     SmartArt の文字（ノードごと）を置換する。Excel が表示に使う絵の写し（diagrams/drawingN.xml）の同じ文字も、同じように置換する。
    #     Place: SmartArt のある場所（Invoke-Place と同じ）。返り値: 置換するノードごとの記録
    param($Package, [string] $PartName, $DrawingRels, [hashtable] $Changes, $Place)

    $result = New-Object System.Collections.Generic.List[object]
    $doc = Read-PartXmlForEdit -Package $Package -PartName $PartName
    if ($null -eq $doc) { return , $result }
    # 段落の数と置換前の文字 → @{ Count（段落の数）; Keep（同じ文字のノードごとの、置換しないか。文書の順）; At（絵の写しで、次に見るノード） }
    $nodes = [System.Collections.Hashtable]::new([System.StringComparer]::Ordinal)
    foreach ($t in @($doc.SelectNodes("//*[local-name()='pt']/*[local-name()='t']"))) {
        $paras = Get-BodyParagraphs $t
        $key = '{0}|{1}' -f $paras.Count, (Get-ShapeText (Get-ShapeTextLines $paras))
        $item = Invoke-Place $t $replaceShapeText $Place '図形'
        if (-not $item -and $null -eq $script:Written) { continue }
        if ($item) { $result.Add($item) }
        if (-not $nodes.ContainsKey($key)) { $nodes[$key] = @{ Count = $paras.Count; Keep = (New-Object System.Collections.Generic.List[bool]); Items = (New-Object System.Collections.Generic.List[object]); At = 0 } }
        $nodes[$key].Keep.Add(($null -eq $item -or [bool]$item.Keep))
        $nodes[$key].Items.Add($item)
    }
    if (@($result | Where-Object { -not $_.Keep }).Count -eq 0) { return , $result }
    $Changes[$PartName.ToLowerInvariant()] = ConvertTo-XmlString $doc

    $ext = $doc.SelectSingleNode("//*[local-name()='dataModelExt']")
    if ($null -eq $ext) { return , $result }
    $rel = @($DrawingRels | Where-Object { $_.Id -eq $ext.GetAttribute('relId') })[0]
    if ($null -eq $rel) { return , $result }
    $picture = Read-PartXmlForEdit -Package $Package -PartName $rel.Target
    if ($null -eq $picture) { return , $result }
    $counts = @($nodes.Values | ForEach-Object { $_.Count } | Sort-Object -Unique -Descending)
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
                $node = $nodes[('{0}|{1}' -f $n, (Get-ShapeText (Get-ShapeTextLines $group)))]
                if ($null -eq $node) { continue }
                $keep = $node.Keep[[math]::Min($node.At, $node.Keep.Count - 1)]
                if ($null -ne $script:Written) { Set-WrittenRule $node.Items[[math]::Min($node.At, $node.Keep.Count - 1)] }
                $node.At++
                if (-not $keep -and (Invoke-ShapeTextReplace $group)) { $edited = $true }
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
    #     グラフ・SmartArt（a:graphic か、それを持つ要素）の文字を置換する。返り値: 置換する箇所ごとの記録
    param($Package, $Node, $Rels, [hashtable] $Changes, $Place, [hashtable] $Shown)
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
    $row = $null
    if ($null -ne $script:Written) {
        $row = Find-GraphicRow $Package $Node $Rels $Place ($null -ne $Shown)
        if (-not $row) { return , $none }
        try { if ($chart) { [void](Update-ChartText $Package $target.Target $Changes $Place $Shown) } else { [void](Update-SmartArtText $Package $target.Target $Rels $Changes $Place) } }
        finally { $script:GraphicParts = $null; Set-WrittenRule $null }
        $none.Add((Complete-WrittenRow $row $Place '図形'))
        return , $none
    }
    if ($chart) { return , (Update-ChartText $Package $target.Target $Changes $Place $Shown) }
    return , (Update-SmartArtText $Package $target.Target $Rels $Changes $Place)
}

function Get-ShapePlace {
    #     シートの図形（xdr:sp・xdr:graphicFrame）の場所（Invoke-Place の Place）
    param($Node, [string] $SheetName)
    $place = @{ Sheet = $SheetName; Cell = $null; Name = $null; Copy = ($null -ne $Node.SelectSingleNode("ancestor::*[local-name()='Fallback']")) }
    $nv = $Node.SelectSingleNode("*[local-name()='nvSpPr' or local-name()='nvGraphicFramePr']/*[local-name()='cNvPr']")
    if ($nv) { $place.Name = $nv.GetAttribute('name') }
    $from = $Node.SelectSingleNode("ancestor::*[local-name()='twoCellAnchor' or local-name()='oneCellAnchor'][1]/*[local-name()='from']")
    if ($from) {
        $col = $from.SelectSingleNode("*[local-name()='col']"); $row = $from.SelectSingleNode("*[local-name()='row']")
        if ($col -and $row) { $place.Cell = (ConvertTo-ColumnName ([int]$col.InnerText + 1)) + ([int]$row.InnerText + 1) }
    }
    return $place
}

function Update-SheetShapes {
    #     シートの描画（drawingN.xml）の図形・テキストボックスと、グラフ・SmartArt の文字を置換する。返り値: 置換する箇所の記録（グラフ・SmartArt は、タイトルやノードごと）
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
                # 場所を調べるのは、一致する図形だけにする
                if ($null -eq $body -or -not (Test-ShapeMatch $body)) { continue }
                $place = Get-ShapePlace $node $SheetName
                $item = Invoke-Place $body $replaceShapeText $place '図形'
                if (-not $item) { continue }
                if (-not $item.Keep) { $edited = $true }
                $found = @($item)
            }
            else {
                if ($null -eq $drawingRels) { $drawingRels = Get-PartRelationships -Package $Package -PartName $rel.Target }
                $place = Get-ShapePlace $node $SheetName
                $found = Update-GraphicText $Package $node $drawingRels $Changes $place
            }
            # 互換用の代替表示（mc:Fallback）は同じ図形の写しなので、置換はするが記録はしない
            if ($place.Copy) { continue }
            foreach ($item in $found) { $items.Add($item) }
        }
        if ($edited) { $Changes[$rel.Target.ToLowerInvariant()] = ConvertTo-XmlString $doc }
    }
    return , $items
}

# ---------------------------------------------------------------- 1 ファイルの置換の計画


# ---------------------------------------------------------------- シート名・名前の定義と、それを参照するところ


$script:FormulaRx = Get-FormulaTokenRx
$script:LinkTextRx = New-Object System.Text.RegularExpressions.Regex('\b(?:INDIRECT|HYPERLINK)\(', 'IgnoreCase')
$script:Renames = @{}      # ブックのパス → Get-NameChange の結果（-IncludeName のとき、全部のブックを先に調べておく）
$script:LinkedBooks = @{}  # リンク先のブックのパス → シート名（Sheets）と名前の定義（Names）（無い・読めないブックなら $null）
$script:RuledNames = New-Object 'System.Collections.Generic.Dictionary[string,string]'
$script:Masks = New-Object System.Collections.Generic.List[object]
$script:LinkChanged = $false

function Get-RuledName {
    #     名前に置換の規則を当てたもの（一致しなければ同じ名前）
    param([string] $Name)
    if (-not $script:RuledNames.ContainsKey($Name)) {
        $res = Invoke-StringReplace $Name
        $script:RuledNames[$Name] = $(if ($res) { $res[1] } else { $Name })
    }
    return $script:RuledNames[$Name]
}

function Test-SheetIncluded {
    #     -SkipHiddenSheets・-SheetNamePattern・-SheetNameExclude の条件に合うシートか
    param([string] $Name, [string] $State)
    if ($SkipHiddenSheets -and ($State -eq 'hidden' -or $State -eq 'veryHidden')) { return $false }
    if ($SheetNamePattern -and $Name -notmatch $SheetNamePattern) { return $false }
    if ($SheetNameExclude -and $Name -match $SheetNameExclude) { return $false }
    return $true
}

function Get-SheetNameProblem {
    #     シートの名前にできない理由（できるなら空）
    param([string] $Name)
    if (-not $Name.Trim()) { return '名前が空になる' }
    if ($Name.Length -gt 31) { return '31 文字を超える' }
    if ($Name -match '[:\\/?*\[\]\x00-\x1f]') { return 'シート名に使えない文字（: \ / ? * [ ] と改行）が入る' }
    if ($Name.StartsWith("'") -or $Name.EndsWith("'")) { return "先頭か末尾が ' になる" }
    if (@('History', '履歴') -contains $Name) { return 'Excel が使う名前になる' }
    return ''
}

function Get-DefinedNameProblem {
    #     名前の定義の名前にできない理由（できるなら空）
    param([string] $Name)
    if ($Name.Length -gt 255) { return '255 文字を超える' }
    if ($Name -notmatch '^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\?]*$') { return '名前に使えない文字が入る' }
    if ($Name -match '^(?:[A-Za-z]{1,3}\d+|[Rr]\d*(?:[Cc]\d*)?|[Cc]\d*|true|false)$') { return 'セルの番地と区別できない' }
    return ''
}

function New-NameItem {
    #     名前の定義を置換する記録
    param([string] $Name, [string] $New)
    $item = New-ReplaceItem '' $null '名前の定義' $Name $New $Name
    $item.Location = $Name
    return $item
}

function Get-NameChange {
    #     ブックのシート名・名前の定義を置換すると、どう変わるかを求める。
    #     戻り値: Sheets・Names（変わるものだけの 元の名前 → 新しい名前）・All（元のシート名）・Final・FinalNames（置換した後のシート名・名前の定義）・
    #     Notes（置換できないものの知らせ）・Protected（ブックの構成が保護されているか）・Kept（-Selection で選んでいないので変えないものの記録）
    param($Package, [System.Xml.XmlDocument] $Workbook)

    $ignoreCase = [System.StringComparer]::OrdinalIgnoreCase
    $result = [pscustomobject]@{
        Sheets = New-Object 'System.Collections.Generic.Dictionary[string,string]' $ignoreCase
        Names = New-Object 'System.Collections.Generic.Dictionary[string,string]' $ignoreCase
        All = New-Object 'System.Collections.Generic.HashSet[string]' $ignoreCase
        Final = New-Object 'System.Collections.Generic.HashSet[string]' $ignoreCase
        FinalNames = New-Object 'System.Collections.Generic.HashSet[string]' $ignoreCase
        Notes = New-Object System.Collections.Generic.List[string]
        Kept = New-Object System.Collections.Generic.List[object]
        ReadOnly = $false
    }
    # 全角・半角や大文字・小文字だけが違う名前は、Excel では同じ名前とみなされることがあるので、同じものとして重なりを調べる
    $fold = { param([string] $s) $s.Normalize([System.Text.NormalizationForm]::FormKC).ToLowerInvariant() }
    $lock = $Workbook.SelectSingleNode("//*[local-name()='workbookProtection']")
    $locked = $lock -and @('1', 'true') -contains $lock.GetAttribute('lockStructure')

    $list = @(foreach ($s in $Workbook.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
            $name = $s.GetAttribute('name')
            [void]$result.All.Add($name)
            $new = $name
            if (Test-SheetIncluded $name $s.GetAttribute('state')) { if ($null -ne $script:Written) { $new = Get-WrittenSheetName $name } else { $new = Get-RuledName $name } }
            $reason = ''
            if ($new -cne $name) {
                $reason = Get-SheetNameProblem $new
                if (-not $reason -and $locked) { $reason = 'ブックの構成が保護されている' }
                if ($reason) { $result.Notes.Add(('シート名「{0}」（{1}ため）' -f $name, $reason)); $new = $name }
            }
            [pscustomobject]@{ Name = $name; New = $new; Included = (Test-SheetIncluded $name $s.GetAttribute('state')) }
        })
    # ほかのシートと同じ名前になるものは変えない。戻した名前がまた重なることがあるので、重ならなくなるまで繰り返す。
    # -Selection で選んでいないものは、その後で元の名前に戻し、もう一度重なりを調べる
    foreach ($last in $false, $true) {
        do {
            $again = $false
            $count = @{}
            foreach ($x in $list) { $count[(& $fold $x.New)] = 1 + $count[(& $fold $x.New)] }
            foreach ($x in $list) {
                if ($x.New -ceq $x.Name -or $count[(& $fold $x.New)] -le 1) { continue }
                $result.Notes.Add(('シート名「{0}」（ほかのシートと同じ「{1}」になるため）' -f $x.Name, $x.New))
                $x.New = $x.Name
                $again = $true
            }
        } while ($again)
        if ($last -or -not $IncludeName -or $null -eq $script:Places) { break }
        foreach ($x in $list) {
            if ($x.New -ceq $x.Name) { continue }
            $item = New-ReplaceItem $x.Name $null 'シート名' $x.Name $x.New
            if (-not (Test-Chosen $item -Unique)) { $result.Kept.Add($item); $x.New = $x.Name }
        }
    }
    foreach ($x in $list) {
        [void]$result.Final.Add($x.New)
        if ($x.New -cne $x.Name) { $result.Sheets[$x.Name] = $x.New }
    }

    # 名前の定義。同じ名前がシートごとにあれば、全部同じように変わる
    $names = [ordered]@{}
    $used = @{}
    foreach ($n in $Workbook.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']")) {
        $name = $n.GetAttribute('name')
        $used[(& $fold $name)] = $true
        # 印刷範囲など Excel が使う名前・マクロの名前・スライサーの名前（中身が #N/A）は変えない
        if ($name -like '_xl*' -or $n.InnerText -eq '#N/A' -or @('hidden', 'function', 'vbProcedure', 'xlm', 'macro' | Where-Object { @('1', 'true') -contains $n.GetAttribute($_) }).Count -gt 0) { continue }
        $scope = 0
        if ([int]::TryParse($n.GetAttribute('localSheetId'), [ref]$scope)) { if ($scope -ge $list.Count -or -not $list[$scope].Included) { continue } }
        elseif ($SheetNamePattern) { continue }
        $names[$name] = Get-RuledName $name
    }
    $changing = @($names.Keys | Where-Object { $names[$_] -cne $_ })
    if ($changing.Count -gt 0) {
        # テーブルの名前とも重ならないようにする
        foreach ($key in @($Package.Entries.Keys)) {
            if ($key -notlike 'xl/tables/*.xml') { continue }
            $doc = Read-PartXml -Package $Package -PartName $key
            if ($doc) { $used[(& $fold $doc.DocumentElement.GetAttribute('displayName'))] = $true }
        }
    }
    foreach ($name in $changing) {
        $new = $names[$name]
        $reason = Get-DefinedNameProblem $new
        if (-not $reason -and $used.ContainsKey((& $fold $new)) -and (& $fold $new) -cne (& $fold $name)) { $reason = "ほかと同じ「$new」になる" }
        if ($reason) { $result.Notes.Add(('名前の定義「{0}」（{1}ため）' -f $name, $reason)); continue }
        if ($IncludeName) {
            $item = New-NameItem $name $new
            if (-not (Test-Chosen $item -Unique)) { $result.Kept.Add($item); continue }
        }
        $used[(& $fold $new)] = $true
        $result.Names[$name] = $new
    }
    foreach ($n in $Workbook.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']")) {
        $name = $n.GetAttribute('name')
        [void]$result.FinalNames.Add($(if ($result.Names.ContainsKey($name)) { $result.Names[$name] } else { $name }))
    }
    return $result
}

function Get-WorkbookPart {
    #     ブック本体のパーツの名前（通常は xl/workbook.xml）
    param($Package)
    foreach ($rel in (Get-PartRelationships -Package $Package -PartName '')) { if ($rel.Kind -eq 'officeDocument') { return $rel.Target } }
    return 'xl/workbook.xml'
}

function Get-LinkedBook {
    #     リンク先のブックのパス。同じ PC・共有フォルダのブックでなければ空
    param([string] $Target, [string] $Dir)
    $path = Get-LinkedFile $Target $Dir
    if ($path -notmatch '\.xl[st][xm]$') { return '' }
    if ($IncludeFileName -and -not $script:Renames[$path]) {
        # 前に名前を変えたファイルへの、古い名前のままのリンク
        $leaf = Get-NewFileName $path
        if ($leaf) { return [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($path), $leaf) }
    }
    return $path
}

function Convert-LinkedSheet {
    #     ほかのブックのシート名（-DefinedName なら名前の定義）を、そのブックで変えた後の名前にする（変わらなければ空）。
    #     今回いっしょに変えるもののほか、前に変えてリンクだけが古い名前で残っているもの（そのブックに今の名前が無く、置換した名前がある）も直す
    param([string] $Target, [string] $Name, [string] $Dir, [switch] $DefinedName)
    $new = Get-RuledName $Name
    if ($new -ceq $Name) { return '' }
    $path = Get-LinkedBook $Target $Dir
    if (-not $path) { return '' }
    $change = $script:Renames[$path]
    if ($change -and -not $change.ReadOnly) {
        $renamed = $change.Sheets; $final = $change.Final
        if ($DefinedName) { $renamed = $change.Names; $final = $change.FinalNames }
        if ($renamed.ContainsKey($Name)) { return $renamed[$Name] }
    }
    else {
        if (-not $script:LinkedBooks.ContainsKey($path)) {
            $script:LinkedBooks[$path] = $null
            try {
                if ([System.IO.File]::Exists($path)) {
                    $package = Open-ZipPackage -FilePath $path
                    try {
                        $doc = Read-PartXml -Package $package -PartName (Get-WorkbookPart $package)
                        $found = [pscustomobject]@{ Sheets = (New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)); Names = (New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)) }
                        foreach ($s in $doc.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) { [void]$found.Sheets.Add($s.GetAttribute('name')) }
                        foreach ($n in $doc.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']")) { [void]$found.Names.Add($n.GetAttribute('name')) }
                        $script:LinkedBooks[$path] = $found
                    }
                    finally { $package.Zip.Dispose() }
                }
            }
            catch { $script:LinkedBooks[$path] = $null }
        }
        if ($null -eq $script:LinkedBooks[$path]) { return '' }
        $final = $script:LinkedBooks[$path].Sheets
        if ($DefinedName) { $final = $script:LinkedBooks[$path].Names }
    }
    if ($final.Contains($Name) -or -not $final.Contains($new)) { return '' }
    return $new
}

function ConvertTo-SheetQualifier {
    #     数式の中のシート名（「一覧!」「'一覧 2'!」）。' が無くてよいとはっきり言える名前のほかは ' で囲む（囲んでも意味は同じ）
    param([string] $Name, [bool] $Quoted)
    if (-not $Quoted -and $Name -match '^[A-Za-z_\u3005\u3041-\u3096\u30A1-\u30FA\u30FC\u4E00-\u9FFF][A-Za-z0-9_\u3005\u3041-\u3096\u30A1-\u30FA\u30FC\u4E00-\u9FFF]*$' -and
        $Name -notmatch '^(?:[A-Za-z]{1,3}\d+|[Rr]\d*(?:[Cc]\d*)?|[Cc]\d*|true|false)$') { return $Name + '!' }
    return "'" + $Name.Replace("'", "''") + "'!"
}

function Convert-SheetQualifier {
    #     数式のシート名（Text。「一覧」や、複数のシートにまたがる「一覧:詳細」）を変えた「名前!」。変わらなければ空
    param([string] $Text, [bool] $Quoted, $Map)
    if ($Map.Sheets.ContainsKey($Text)) { return ConvertTo-SheetQualifier $Map.Sheets[$Text] $Quoted }
    $colon = $Text.IndexOf(':')
    if ($colon -le 0) { return '' }
    $a = $Text.Substring(0, $colon); $b = $Text.Substring($colon + 1)
    if (-not $Map.All.Contains($a)) {
        # 「A1:一覧!B2」のような、範囲の終わりに付いたシート名
        if ($Map.Sheets.ContainsKey($b)) { return $a + ':' + (ConvertTo-SheetQualifier $Map.Sheets[$b] $false) }
        return ''
    }
    if (-not $Map.Sheets.ContainsKey($a) -and -not $Map.Sheets.ContainsKey($b)) { return '' }
    if ($Map.Sheets.ContainsKey($a)) { $a = $Map.Sheets[$a] }
    if ($Map.Sheets.ContainsKey($b)) { $b = $Map.Sheets[$b] }
    $x = ConvertTo-SheetQualifier $a $Quoted; $y = ConvertTo-SheetQualifier $b $Quoted
    if ($x.StartsWith("'") -or $y.StartsWith("'")) { return "'{0}:{1}'!" -f $a.Replace("'", "''"), $b.Replace("'", "''") }
    return $x.TrimEnd('!') + ':' + $y
}

function Protect-Name {
    #     数式の文字を置換するあいだ、名前を印（文書では使わない文字）にしておく。後で Expand-Mask で新しい名前に戻す
    param([string] $Old, [string] $New, $Map)
    if (-not $Map.Mask) { return $New }
    $script:Masks.Add([pscustomobject]@{ Old = $Old; New = $New })
    $digits = [System.Convert]::ToString($script:Masks.Count - 1, 16)
    return [string][char]0xFDD0 + (-join @($digits.ToCharArray() | ForEach-Object { [char](0xFDD2 + [System.Convert]::ToInt32([string]$_, 16)) })) + [string][char]0xFDD1
}

function Expand-Mask {
    #     Protect-Name の印を、新しい名前（-Old なら元の名前）に戻す。-Xml なら XML の中の文字として書く
    param([string] $Text, [switch] $Old, [switch] $Xml)
    if ($script:Masks.Count -eq 0 -or $Text.IndexOf([char]0xFDD0) -lt 0) { return $Text }
    return [regex]::Replace($Text, '\uFDD0([\uFDD2-\uFDE1]+)\uFDD1', {
            param($m)
            $id = [System.Convert]::ToInt32((-join @($m.Groups[1].Value.ToCharArray() | ForEach-Object { ([int]$_ - 0xFDD2).ToString('x') })), 16)
            $t = $script:Masks[$id].New
            if ($Old) { $t = $script:Masks[$id].Old }
            if ($Xml) { $t = ConvertTo-XmlText $t }
            $t
        })
}

function Convert-ReferenceToken {
    param($Match, [string] $Formula, $Map)
    $g = $Match.Groups
    if ($g['t'].Success) {
        # INDIRECT("一覧!A1")・HYPERLINK("#一覧!A1")・HYPERLINK("[設計書.xlsx]一覧!A1") のような、文字列の中のシート名
        if (-not $Map.LinkText) { return $Match.Value }
        $m = [regex]::Match($Match.Value, '^"(?<h>#|\[[^\]"]+\]|[^"#\[\]'']+#)?(?<w>''(?<q>(?:[^'']|'''')+)''|(?<s>[^''!"]+))!')
        if (-not $m.Success) { return $Match.Value }
        $quoted = $m.Groups['q'].Success
        $name = $m.Groups['s'].Value
        if ($quoted) { $name = $m.Groups['q'].Value.Replace("''", "'") }
        $name = $name.Replace('""', '"')
        $head = $m.Groups['h'].Value
        $book = ''
        $inner = ''
        if ($head.Length -gt 1) { $book = $head.TrimEnd('#').Trim('[', ']') }
        elseif ($quoted -and $name -match '^(.*)\[([^\]]+)\](.*)$') { $book = $Matches[1] + $Matches[2]; $inner = $Matches[1] + '[' + $Matches[2] + ']'; $name = $Matches[3] }
        if ($book) {
            if ($Map.Mask) { return $Match.Value }
            $new = Convert-LinkedSheet $book $name $Map.Dir
            if (-not $new) { return $Match.Value }
            $script:LinkChanged = $true
            $qualifier = ConvertTo-SheetQualifier ($inner + $new) $quoted
        }
        else {
            $qualifier = Convert-SheetQualifier $name $quoted $Map
            if (-not $qualifier) { return $Match.Value }
        }
        return '"' + $head + (Protect-Name ($m.Groups['w'].Value + '!') $qualifier.Replace('"', '""') $Map) + $Match.Value.Substring($m.Length)
    }
    $link = ''; $name = ''; $quoted = $false
    if ($g['q'].Success) {
        $quoted = $true
        $name = $g['q'].Value.Substring(1, $g['q'].Length - 2).Replace("''", "'")
        if ($name -match '^\[(\d+)\](.*)$') { $link = $Matches[1]; $name = $Matches[2] }
    }
    elseif ($g['x'].Success) { $link = $g['x'].Value; $name = $g['s'].Value }
    elseif ($g['s'].Success) { $name = $g['s'].Value }
    elseif ($g['n'].Success) {
        $name = $g['n'].Value
        if (-not $Map.Names.ContainsKey($name)) { return $Match.Value }
        $end = $Match.Index + $Match.Length
        $next = ''
        if ($end -lt $Formula.Length) { $next = $Formula.Substring($end, 1) }
        # 関数の名前・列の範囲（A:A）は、同じつづりの名前があっても書き換えない
        if ($next -eq '(' -and -not $Map.Lambdas.ContainsKey($name)) { return $Match.Value }
        if ($name -match '^[A-Za-z]{1,3}$' -and ($next -eq ':' -or ($Match.Index -gt 0 -and $Formula.Substring($Match.Index - 1, 1) -eq ':'))) { return $Match.Value }
        return $g['z'].Value + (Protect-Name $name $Map.Names[$name] $Map)
    }
    else { return $Match.Value }

    if ($link) {
        # ほかのブックのシート（[1]一覧!A1）
        if ($Map.Mask -or -not $name -or -not $Map.Links.ContainsKey($link)) { return $Match.Value }
        $parts = @($name.Split(':')); $changed = $false
        for ($i = 0; $i -lt $parts.Count; $i++) {
            $new = Convert-LinkedSheet $Map.Links[$link] $parts[$i] $Map.Dir
            if ($new) { $parts[$i] = $new; $changed = $true }
        }
        if (-not $changed) { return $Match.Value }
        $new = $parts -join ':'
        $qualifier = ConvertTo-SheetQualifier $new ($quoted -or $parts.Count -gt 1)
        if ($qualifier.StartsWith("'")) { return "'[{0}]{1}'!" -f $link, $new.Replace("'", "''") }
        return '[{0}]{1}' -f $link, $qualifier
    }
    $qualifier = Convert-SheetQualifier $name $quoted $Map
    if (-not $qualifier) { return $Match.Value }
    return Protect-Name $Match.Value $qualifier $Map
}

# 「一覧!売上範囲」のように、シート名を付けた名前
$script:ScopedNameRx = New-Object System.Text.RegularExpressions.Regex(
    '"(?:[^"]|"")*"|(?<k>(?:''(?!\[\d)(?:[^'']|'''')+''|(?<![\]\w])[^\s''"!\[\](){},;:=<>+\-*/^&%#$@~|`]+)!)(?<n>[^\s''"!\[\](){},;:=<>+\-*/^&%#$@~|`]+)(?![(!]|[^\s''"!\[\](){},;:=<>+\-*/^&%#$@~|`])')

function Convert-Reference {
    #     数式の中の、このブックのシート名・名前の定義と、ほかのブックのシート名を、変えた後の名前にする
    param([string] $Formula, $Map)
    if (-not $Formula) { return $Formula }
    if ($Formula.IndexOf('!') -lt 0 -and $Map.Names.Count -eq 0) { return $Formula }
    if ($Map.Names.Count -gt 0) {
        $Formula = $script:ScopedNameRx.Replace($Formula, {
                param($m)
                if (-not $m.Groups['n'].Success -or -not $Map.Names.ContainsKey($m.Groups['n'].Value)) { return $m.Value }
                $m.Groups['k'].Value + (Protect-Name $m.Groups['n'].Value $Map.Names[$m.Groups['n'].Value] $Map)
            })
    }
    $Map.LinkText = $script:LinkTextRx.IsMatch($Formula)
    return $script:FormulaRx.Replace($Formula, { param($m) Convert-ReferenceToken $m $Formula $Map })
}

function Convert-LinkLocation {
    #     ハイパーリンクの場所（「一覧!A1」「'一覧 2'!A1」、または名前の定義）。Target があれば、ほかのブックの場所
    param([string] $Location, $Map, [string] $Target)
    $convertName = {
        param([string] $Name)
        if (-not $Target) { if ($Map.Names.ContainsKey($Name)) { return $Map.Names[$Name] }; return $Name }
        # A1・A1:B5・R1C1 のようなセルの番地は、名前の定義ではない
        if ($Name -match '^(?:\$?[A-Za-z]{1,3}\$?\d+(?::.*)?|[Rr]\d+[Cc]\d+(?::.*)?)$') { return $Name }
        $new = Convert-LinkedSheet $Target $Name $Map.Dir -DefinedName
        if ($new) { return $new }
        return $Name
    }
    $m = [regex]::Match($Location, '^(#?)(?:''((?:[^'']|'''')+)''|([^''!]+))!')
    if (-not $m.Success) { return (& $convertName $Location) }
    $quoted = $m.Groups[2].Success
    $name = $m.Groups[3].Value
    if ($quoted) { $name = $m.Groups[2].Value.Replace("''", "'") }
    $qualifier = ''
    if ($Target) {
        $new = Convert-LinkedSheet $Target $name $Map.Dir
        if ($new) { $qualifier = ConvertTo-SheetQualifier $new $quoted }
    }
    else { $qualifier = Convert-SheetQualifier $name $quoted $Map }
    if (-not $qualifier) { $qualifier = $m.Value.Substring($m.Groups[1].Length) }
    return $m.Groups[1].Value + $qualifier + (& $convertName $Location.Substring($m.Length))
}

function Get-ExternalTarget {
    #     パーツから外へのリンク（Id → リンク先）
    param($Package, [string] $PartName)
    $result = @{}
    $slash = $PartName.LastIndexOf([char]'/')
    $name = $PartName.Substring(0, $slash + 1) + '_rels/' + $PartName.Substring($slash + 1) + '.rels'
    if (-not $Package.Entries.ContainsKey($name.ToLowerInvariant())) { return $result }
    $doc = Read-PartXml -Package $Package -PartName $name
    foreach ($r in $doc.SelectNodes("//*[local-name()='Relationship'][@TargetMode='External']")) { $result[$r.GetAttribute('Id')] = $r.GetAttribute('Target') }
    return $result
}

# ---------------------------------------------------------------- ファイルの名前と、それを指すリンク


$script:FileNames = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)   # 名前を変えるファイルのパス → 新しい名前
$script:KeptFileNames = @{}   # -Selection で選んでいないので名前を変えないファイルのパス → 記録
$script:WebLinks = New-Object System.Collections.Generic.List[string]     # 名前を変えるファイルと同じ名前のファイルを指す、URL のリンク（直せない）
$script:CodeFiles = New-Object System.Collections.Generic.List[string]    # マクロ・外部データの接続のあるブック（中のファイル名は直せない）
$script:DocumentLeaf = '[^\\/\[\]#*?"<>|]+?\.(?:xl[st][xm]|doc[xm])'

function Get-RuledFileName {
    #     ファイル名（拡張子は変えない）に置換の規則を当てたもの
    param([string] $Name)
    return (Get-RuledName ([System.IO.Path]::GetFileNameWithoutExtension($Name))) + [System.IO.Path]::GetExtension($Name)
}

function Get-FileNameProblem {
    #     ファイルの名前にできない理由（できるなら空）。Name は拡張子を除いた新しい名前、New は新しいフルパス
    #     （使えない文字が入っているかもしれないので、New を Path クラスに渡さない。Windows PowerShell では例外になる）
    param([string] $Name, [string] $New, [string] $Old)
    if ($name -match '[\\/:*?"<>|\x00-\x1f]') { return 'ファイル名に使えない文字（\ / : * ? " < > | と改行）が入る' }
    if (-not $name.Trim()) { return '名前が空になる' }
    if ($name -match '[\[\]]' -and [System.IO.Path]::GetFileName($Old) -notmatch '[\[\]]') { return 'Excel がリンクで使う文字（[ ]）が入る' }
    if ($name -match '^\s|[\s.]$' -and [System.IO.Path]::GetFileNameWithoutExtension($Old) -notmatch '^\s|[\s.]$') { return '先頭か末尾が空白などになる' }
    if ($name.StartsWith('~$') -or $name -match '^(?:CON|PRN|AUX|NUL|COM\d|LPT\d)(?:\.|$)') { return 'Windows や Office が使う名前になる' }
    if ($New.Length -gt $Old.Length -and $New.Length -gt 218) { return 'フォルダを含めて 218 文字を超え、Excel で開けなくなる' }
    return ''
}

function Get-FileNamePlan {
    #     対象のファイルの名前がどう変わるかを求め、FileNames に入れる（リンクも直すので、中を読む前に全部のファイルを調べる）。
    #     戻り値: 変えられないものの知らせ（名前（理由））
    param($Files)
    $found = @(foreach ($e in $Files) {
            $new = Get-RuledFileName $e.Info.Name
            if ($new -ceq $e.Info.Name) { continue }
            [pscustomobject]@{ Entry = $e; Old = $e.Info.FullName; New = $e.Info.DirectoryName.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar + $new; Leaf = $new; Reason = '' }
        })
    $count = @{}
    foreach ($x in $found) {
        $x.Reason = Get-FileNameProblem $x.Leaf.Substring(0, $x.Leaf.Length - $x.Entry.Info.Extension.Length) $x.New $x.Old
        if (-not $x.Reason -and $x.Entry.Info.IsReadOnly) { $x.Reason = '読み取り専用の' }
        if (-not $x.Reason) {
            # 大文字と小文字だけを変えるときは、変える前のファイル自身が見つかる
            $same = @([System.IO.Directory]::GetFiles($x.Entry.Info.DirectoryName) | Where-Object { [string]::Equals($_, $x.New, [System.StringComparison]::OrdinalIgnoreCase) -and $_ -cne $x.Old })
            if ($same.Count -gt 0) { $x.Reason = '同じ名前のファイル「{0}」がある' -f $x.Leaf }
        }
        if (-not $x.Reason) {
            # 中を読めないファイルは書き換えないので、名前も変えない
            try { if ((Get-FileSignature $x.Old) -ne 'Zip') { throw 'zip' }; (Open-ZipPackage -FilePath $x.Old).Zip.Dispose() } catch { $x.Reason = '中を読めない' }
        }
        if (-not $x.Reason) { $count[$x.New.ToLowerInvariant()] = 1 + $count[$x.New.ToLowerInvariant()] }
    }
    foreach ($x in $found) {
        if (-not $x.Reason -and $count[$x.New.ToLowerInvariant()] -gt 1) { $x.Reason = 'ほかのファイルと同じ「{0}」になる' -f $x.Leaf }
        if ($x.Reason) { '{0}（{1}ため）' -f $x.Entry.Relative, $x.Reason; continue }
        $item = New-ReplaceItem '' $null 'ファイル名' $x.Entry.Info.Name $x.Leaf
        Set-PlaceFile $x.Entry.Relative
        if (Test-Chosen $item -Unique) { $script:FileNames[$x.Old] = $x.Leaf } else { $script:KeptFileNames[$x.Old] = $item }
    }
}

function Get-NewFileName {
    #     リンク先のファイルの新しい名前。変わらなければ空。
    #     今回いっしょに変えるファイルのほか、前に変えてリンクだけが古い名前で残っているもの（元の名前のファイルが無く、置換した名前のファイルがある）も
    param([string] $FilePath)
    if ($script:FileNames.ContainsKey($FilePath)) { return $script:FileNames[$FilePath] }
    $leaf = [System.IO.Path]::GetFileName($FilePath)
    $new = Get-RuledFileName $leaf
    if ($new -ceq $leaf -or $new -match '[\\/:*?"<>|]' -or [System.IO.File]::Exists($FilePath)) { return '' }
    if ([System.IO.File]::Exists([System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($FilePath), $new))) { return $new }
    return ''
}

function Convert-LinkedFile {
    #     リンク先（「..\設計書\一覧.xlsx#一覧!A1」「file:///C:\設計書\一覧.xlsx」など）のファイルの名前を、変えた後の名前にする（変わらなければ空）
    param([string] $Target, [string] $Dir)
    $m = [regex]::Match($Target, '^(?<dir>(?:.*?[\\/])?)(?<leaf>' + $script:DocumentLeaf + ')(?<rest>(?:[#!?].*)?)$', 'IgnoreCase, Singleline')
    if (-not $m.Success) { return '' }
    $leaf = $m.Groups['leaf'].Value
    if ($Target -match '^[A-Za-z][A-Za-z0-9+.\-]+:' -and $Target -notmatch '^file:') {
        # SharePoint などの URL は、どのファイルを指しているか分からないので直さない（同じ名前なら知らせる）
        $name = [uri]::UnescapeDataString($leaf)
        if (@($script:FileNames.Keys | Where-Object { [System.IO.Path]::GetFileName($_) -eq $name }).Count -gt 0) { $script:WebLinks.Add($name) }
        return ''
    }
    $path = Get-LinkedFile ($m.Groups['dir'].Value + $leaf) $Dir
    if (-not $path) { return '' }
    $new = Get-NewFileName $path
    if (-not $new) { return '' }
    # 元の書き方（%E5%8F%97 のような書き方・空白だけを %20 にした書き方・そのままの文字）に合わせる
    if ($leaf -match '%[89A-Fa-f][0-9A-Fa-f]') { $new = [uri]::EscapeDataString($new) }
    elseif ($leaf -match '%[0-9A-Fa-f]{2}' -or $m.Groups['dir'].Value -match '%20') { $new = $new.Replace('%', '%25').Replace(' ', '%20').Replace('#', '%23') }
    # 「…一覧.xlsx!一覧![一覧.xlsx]一覧 グラフ 1」（Word に貼ったグラフ）のように、後ろにもファイル名がある
    return $m.Groups['dir'].Value + $new + $m.Groups['rest'].Value.Replace('[' + $leaf + ']', '[' + $new + ']')
}

function Convert-FileLinkText {
    #     数式の中の文字（HYPERLINK("一覧.xlsx#一覧!A1")・HYPERLINK("[一覧.xlsx]一覧!A1")・INDIRECT("'C:\設計書\[一覧.xlsx]一覧'!A1") など）にあるファイルの名前を直す
    param([string] $Formula, [string] $Dir)
    return [regex]::Replace($Formula, '"(?:[^"]|"")*"', {
            param($m)
            $text = $m.Value.Substring(1, $m.Length - 2)
            $b = [regex]::Match($text, "^(?<q>'?)(?<dir>[^\[\]]*)\[(?<leaf>" + $script:DocumentLeaf + ')\](?<rest>.*)$', 'IgnoreCase, Singleline')
            if ($b.Success) {
                $new = Convert-LinkedFile ($b.Groups['dir'].Value + $b.Groups['leaf'].Value) $Dir
                if (-not $new) { return $m.Value }
                return '"' + $b.Groups['q'].Value + $b.Groups['dir'].Value + '[' + $new.Substring($b.Groups['dir'].Length) + ']' + $b.Groups['rest'].Value + '"'
            }
            $new = Convert-LinkedFile $text $Dir
            if (-not $new) { return $m.Value }
            return '"' + $new + '"'
        })
}

function Update-FileLinks {
    #     名前を変えるファイルを指しているリンク（ハイパーリンク・図形のリンク・ほかのブックへの参照・HYPERLINK などの数式・Word のフィールド）を直す。
    #     Sheets は Excel のシート（Word なら空）。戻り値: Items（直した箇所）・Formula（数式を直したか）
    param($Package, [string] $FilePath, [hashtable] $Changes, $Sheets, [string] $WorkbookPart)
    $result = [pscustomobject]@{ Items = (New-Object System.Collections.Generic.List[object]); Formula = $false }
    $dir = [System.IO.Path]::GetDirectoryName($FilePath)
    $readPart = {
        param([string] $Key)
        if ($null -ne $Changes[$Key]) { return $Changes[$Key] }
        $reader = New-Object System.IO.StreamReader($Package.Entries[$Key].Open())
        try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
    }
    $owner = @{}   # パーツ → シート名（リンクの場所を知らせるため）
    foreach ($sh in $Sheets) {
        $owner[$sh.Part.ToLowerInvariant()] = $sh.Name
        foreach ($rel in (Get-PartRelationships -Package $Package -PartName $sh.Part)) { if ($rel.Kind -eq 'drawing') { $owner[$rel.Target.ToLowerInvariant()] = $sh.Name } }
    }

    foreach ($key in @($Package.Entries.Keys)) {
        if (-not $key.EndsWith('.rels')) { continue }
        $text = & $readPart $key
        if ($text.IndexOf('External', [System.StringComparison]::Ordinal) -lt 0 -or $text -notmatch '\.(?:xl[st]|doc)[xm]') { continue }
        $doc = ConvertFrom-XmlStringForEdit $text
        $part = $key -replace '_rels/|\.rels$', ''
        $edited = $false
        $source = $null
        foreach ($r in @($doc.SelectNodes("//*[local-name()='Relationship'][@TargetMode='External']"))) {
            $old = $r.GetAttribute('Target')
            $new = Convert-LinkedFile $old $dir
            if (-not $new) { continue }
            $r.SetAttribute('Target', $new)
            $edited = $true
            $cell = ''
            if ($owner.ContainsKey($part) -and $part -notlike 'xl/drawings/*') {
                if ($null -eq $source) { $source = [regex]::Matches((& $readPart $part), '<(?:\w+:)?hyperlink\s[^>]*>') }
                foreach ($h in $source) { if ($h.Value -match ('\sr:id="{0}"' -f [regex]::Escape($r.GetAttribute('Id'))) -and $h.Value -match '\sref="([A-Z]+\d+)') { $cell = $Matches[1]; break } }
            }
            $place = [string]$owner[$part]
            if ($part -like 'word/*') { $place = Get-WordPlace $part }
            if ($part -like 'word/charts/*') {
                # リンク貼り付けしたグラフの系列（「[一覧.xlsx]一覧!$A$1」）
                $chart = & $readPart $part
                $name = { param([string] $s) '[' + (ConvertTo-XmlText ([uri]::UnescapeDataString(($s -replace '^.*[\\/]', '')))) + ']' }
                $renamed = $chart.Replace((& $name $old), (& $name $new))
                if ($renamed -cne $chart) { $Changes[$part] = $renamed }
            }
            $item = New-ReplaceItem $place $cell 'リンク' ([uri]::UnescapeDataString($old)) ([uri]::UnescapeDataString($new))
            # Excel 2019 以降は、ほかのブックへの参照を 2 通り（相対パスとフルパス）で持つ。記録は 1 回だけにする
            if ($part -notlike 'xl/externallinks/*' -or @($result.Items | Where-Object { $_.Name -eq $part }).Count -eq 0) { if ($part -like 'xl/externallinks/*') { $item.Name = $part }; $result.Items.Add($item) }
        }
        if ($edited) { $Changes[$key] = ConvertTo-XmlString $doc }
    }
    foreach ($it in $result.Items) { if ($it.Name -like 'xl/externallinks/*') { $it.Name = '' } }

    if ($WorkbookPart) {
        # 数式の中の文字
        $formulaRx = '(?:HYPERLINK|INDIRECT)\('
        foreach ($key in @(@($Sheets | Where-Object { -not $_.IsChart } | ForEach-Object { $_.Part.ToLowerInvariant() }) + @($WorkbookPart.ToLowerInvariant()))) {
            $sh = $Sheets | Where-Object { $_.Part.ToLowerInvariant() -eq $key } | Select-Object -First 1
            $text = $Changes[$key]
            if ($null -eq $text) { $text = $(if ($sh) { Get-SheetText $Package $sh } else { & $readPart $key }) }
            if ($text -notmatch $formulaRx -or $text -notmatch '\.(?:xl[st]|doc)[xm]') { continue }
            $doc = ConvertFrom-XmlStringForEdit $text
            $edited = $false
            foreach ($n in @($doc.SelectNodes("//*[local-name()='f' or local-name()='definedName' or local-name()='formula' or local-name()='formula1' or local-name()='formula2'][not(*)]"))) {
                $old = $n.InnerText
                if ($old -notmatch $formulaRx) { continue }
                $new = Convert-FileLinkText $old $dir
                if ($new -ceq $old) { continue }
                $n.InnerText = $new
                $edited = $true
                $cell = ''
                if ($n.LocalName -eq 'f' -and $n.ParentNode.LocalName -eq 'c') { $cell = $n.ParentNode.GetAttribute('r') }
                $result.Items.Add((New-ReplaceItem ([string]$owner[$key]) $cell 'リンク' ('=' + $old) ('=' + $new)))
            }
            if ($edited) { $Changes[$key] = ConvertTo-XmlString $doc; $result.Formula = $true }
        }
        $hasCode = $Package.Entries.ContainsKey('xl/vbaproject.bin')
        if (-not $hasCode -and $Package.Entries.ContainsKey('xl/connections.xml')) { $hasCode = (& $readPart 'xl/connections.xml') -match 'Mashup|\.(?:xl[st]|doc)[xm]' }
        if ($hasCode) { $script:CodeFiles.Add([System.IO.Path]::GetFileName($FilePath)) }
    }
    else {
        foreach ($key in @($Package.Entries.Keys)) {
            if ($key -notmatch '^word/[^/]+\.xml$') { continue }
            $text = & $readPart $key
            if ($text -notmatch 'instrText|fldSimple' -or $text -notmatch '\.(?:xl[st]|doc)[xm]') { continue }
            $doc = ConvertFrom-XmlStringForEdit $text
            $found = @(Update-WordFieldLinks $doc $dir)
            if ($found.Count -eq 0) { continue }
            foreach ($f in $found) { $result.Items.Add((New-ReplaceItem (Get-WordPlace $key) $null 'リンク' $f[0] $f[1])) }
            $Changes[$key] = ConvertTo-XmlString $doc
        }
        if ($Package.Entries.ContainsKey('word/vbaproject.bin')) { $script:CodeFiles.Add([System.IO.Path]::GetFileName($FilePath)) }
    }
    return $result
}

function Convert-WordFieldCode {
    #     Word のフィールド（HYPERLINK "一覧.xlsx" \l "一覧!A1"・LINK Excel.Sheet.12 "C:\\設計書\\一覧.xlsx" "一覧!R1C1" など）にあるファイルの名前（-Sheet ならブックのシート名と名前の定義）を直す
    param([string] $Code, [string] $Dir, [switch] $Sheet)
    $field = Read-WordFieldCode $Code
    if ($field.Words.Count -lt 2) { return $Code }
    $text = @($field.Words | ForEach-Object { $_.Text })
    $new = @($text)
    $book = $field.Book; $item = $field.Item; $anchor = $field.Anchor

    if ($Sheet) {
        if ($book -lt 0) { return $Code }
        $new[$book] = Convert-LinkedPlace $text[$book] $Dir
        if ($anchor -gt 0) { $new[$anchor] = Convert-LinkLocation $text[$anchor] ([pscustomobject]@{ Names = @{}; Dir = $Dir }) $text[$book] }
        if ($item -gt 0) { $new[$item] = Convert-LinkItem $text[$item] $text[$book] $Dir }
    }
    else {
        for ($i = 1; $i -lt $text.Count; $i++) {
            $file = Convert-LinkedFile $text[$i] $Dir
            if (-not $file) { continue }
            $new[$i] = $file
            if ($i -eq $book -and $item -gt 0) { $new[$item] = $text[$item].Replace('[' + ($text[$i] -replace '^.*[\\/]') + ']', '[' + ($file -replace '^.*[\\/]') + ']') }
        }
    }
    $result = $Code
    for ($i = $text.Count - 1; $i -ge 1; $i--) {
        if ($new[$i] -ceq $text[$i]) { continue }
        $word = $field.Words[$i]
        $value = $new[$i]
        if ($word.Escaped) { $value = $value.Replace('\', '\\') }
        if ($word.Quoted -or $value -match '\s') { $value = '"' + $value + '"' }
        $result = $result.Substring(0, $word.Index) + $value + $result.Substring($word.Index + $word.Length)
    }
    return $result
}

function Convert-LinkItem {
    #     Word に貼った Excel の表・グラフの場所（「一覧!R1C1:R5C3」「一覧![一覧.xlsx]一覧 グラフ 1」、または名前の定義）のシート名と名前を直す。
    #     ここでは、空白のある名前でも ' で囲まない
    param([string] $Item, [string] $Book, [string] $Dir)
    $mark = $Item.IndexOf('!')
    if ($mark -lt 0) {
        $new = Convert-LinkedSheet $Book $Item $Dir -DefinedName
        if ($new) { return $new }
        return $Item
    }
    $name = $Item.Substring(0, $mark); $rest = $Item.Substring($mark + 1)
    $quote = $name -match "^'.+'$"
    if ($quote) { $name = $name.Substring(1, $name.Length - 2).Replace("''", "'") }
    $sheet = Convert-LinkedSheet $Book $name $Dir
    if (-not $sheet) { $sheet = $name }
    $m = [regex]::Match($rest, '^\[[^\]]*\]')
    if ($m.Success) {
        if ($rest.Substring($m.Length).StartsWith($name, [System.StringComparison]::OrdinalIgnoreCase)) { $rest = $m.Value + $sheet + $rest.Substring($m.Length + $name.Length) }
    }
    elseif ($rest -notmatch '^[Rr]\d+[Cc]\d+') {
        $new = Convert-LinkedSheet $Book $rest $Dir -DefinedName
        if ($new) { $rest = $new }
    }
    if ($quote) { $sheet = "'" + $sheet.Replace("'", "''") + "'" }
    return $sheet + '!' + $rest
}

function Convert-LinkedPlace {
    #     リンク先（「一覧.xlsx#一覧!A1」「file:///C:\設計書\一覧.xlsx!一覧!R1C1:R5C3」）の、ブックの後ろに付いたシート名と名前を直す
    param([string] $Target, [string] $Dir)
    $m = [regex]::Match($Target, '^(?<book>[^#]*?\.xl[st][xm])(?<mark>[#!])(?<place>.+)$', 'IgnoreCase, Singleline')
    if (-not $m.Success) { return $Target }
    $book = $m.Groups['book'].Value
    $place = $m.Groups['place'].Value
    $escaped = $place -match '%[0-9A-Fa-f]{2}'
    if ($escaped) { $place = [uri]::UnescapeDataString($place) }
    if ($m.Groups['mark'].Value -eq '#') { $new = Convert-LinkLocation $place ([pscustomobject]@{ Names = @{}; Dir = $Dir }) $book } else { $new = Convert-LinkItem $place $book $Dir }
    if ($new -ceq $place) { return $Target }
    if ($escaped) { $new = $new.Replace('%', '%25').Replace(' ', '%20') }
    return $book + $m.Groups['mark'].Value + $new
}

function Update-WordFieldLinks {
    #     Word のフィールド（HYPERLINK・LINK・INCLUDETEXT など）にあるファイルの名前（-Sheet ならシート名と名前の定義）を直す。戻り値: @(前, 後) の並び
    param([System.Xml.XmlDocument] $Doc, [string] $Dir, [switch] $Sheet)
    foreach ($field in @(Get-WordFields $Doc)) {
        $new = Convert-WordFieldCode $field.Code $Dir -Sheet:$Sheet
        if ($new -ceq $field.Code) { continue }
        # いくつもの部分に分かれているときは、先頭にまとめる
        if ($field.Attribute) { $field.Attribute.Value = $new }
        else { for ($i = 0; $i -lt $field.Nodes.Count; $i++) { $field.Nodes[$i].InnerText = $(if ($i -eq 0) { $new } else { '' }) } }
        , @($field.Code.Trim(), $new.Trim())
    }
}

function Get-WordPlace {
    #     パーツの、画面での名前
    param([string] $Part)
    if ($Part -like 'word/header*') { return 'ヘッダー' }
    if ($Part -like 'word/footer*') { return 'フッター' }
    if ($Part -like 'word/footnotes*') { return '脚注' }
    if ($Part -like 'word/endnotes*') { return '文末脚注' }
    return '本文'
}

function Update-WordSheetLinks {
    #     Word の文書にある、Excel のシートや名前の定義へのリンクを、そのブックで変えた後の名前にする:
    #     文字や図形のリンク・フィールド（HYPERLINK・LINK など）・貼り付けた表やグラフ（リンク貼り付け）。戻り値: 直した箇所
    param($Package, [string] $FilePath, [hashtable] $Changes)
    $dir = [System.IO.Path]::GetDirectoryName($FilePath)
    $map = [pscustomobject]@{ Names = @{}; Dir = $dir }
    foreach ($key in @($Package.Entries.Keys)) {
        if ($key -notmatch '^word/(?:(?:charts/)?_rels/[^/]+\.rels|(?:charts/)?[^/]+\.xml)$' -or $key -match '^word/(?:styles|settings|fonttable|numbering|websettings)\.xml$') { continue }
        $text = $Changes[$key]
        if ($null -eq $text) {
            $reader = New-Object System.IO.StreamReader($Package.Entries[$key].Open())
            try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
        }
        $part = $key -replace '_rels/|\.rels$', ''
        $place = Get-WordPlace $part
        $edited = $false
        if ($key.EndsWith('.rels')) {
            if ($text -notmatch '\.xl[st][xm][#!]') { continue }
            $doc = ConvertFrom-XmlStringForEdit $text
            foreach ($r in @($doc.SelectNodes("//*[local-name()='Relationship'][@TargetMode='External']"))) {
                $old = $r.GetAttribute('Target')
                $new = Convert-LinkedPlace $old $dir
                if ($new -ceq $old) { continue }
                $r.SetAttribute('Target', $new)
                $edited = $true
                New-ReplaceItem $place $null 'リンク' ([uri]::UnescapeDataString($old)) ([uri]::UnescapeDataString($new))
            }
        }
        else {
            $isChart = $key -like 'word/charts/*'
            if ($(if ($isChart) { $text -notmatch 'externalData' } else { $text -notmatch 'instrText|fldSimple|:hyperlink ' })) { continue }
            $targets = Get-ExternalTarget $Package $part
            $doc = ConvertFrom-XmlStringForEdit $text
            if ($isChart) {
                # リンク貼り付けしたグラフの系列（「[一覧.xlsx]一覧!$A$1」「一覧!$A$1」）
                $data = $doc.SelectSingleNode("//*[local-name()='externalData']")
                $book = ''
                $id = ''
                if ($data) { $id = Get-RelationshipIdAttribute $data }
                if ($id) { $book = [string]$targets[$id] }
                if (-not $book) { continue }
                foreach ($f in @($doc.SelectNodes("//*[local-name()='f'][not(*)]"))) {
                    $new = Convert-ChartFormula $f.InnerText $book $dir
                    if ($new -ceq $f.InnerText) { continue }
                    if (-not $edited) { New-ReplaceItem $place $null 'リンク' ('グラフ: ' + $f.InnerText) ('グラフ: ' + $new) }
                    $f.InnerText = $new
                    $edited = $true
                }
            }
            else {
                foreach ($h in @($doc.SelectNodes("//*[local-name()='hyperlink']"))) {
                    # r:id が無ければ、文書の中のしおりへのリンク
                    $id = Get-RelationshipIdAttribute $h
                    if (-not $id) { continue }
                    $book = [string]$targets[$id]
                    if (-not $book) { continue }
                    foreach ($a in @($h.SelectNodes("@*[local-name()='anchor' or local-name()='docLocation']"))) {
                        $old = $a.Value
                        $new = Convert-LinkLocation $old $map $book
                        if ($new -ceq $old) { continue }
                        $a.Value = $new
                        $edited = $true
                        $file = [uri]::UnescapeDataString($book)
                        New-ReplaceItem $place $null 'リンク' ($file + '#' + $old) ($file + '#' + $new)
                    }
                }
                foreach ($f in @(Update-WordFieldLinks $doc $dir -Sheet)) { $edited = $true; New-ReplaceItem $place $null 'リンク' $f[0] $f[1] }
            }
        }
        if ($edited) { $Changes[$key] = ConvertTo-XmlString $doc }
    }
}

function Convert-ChartFormula {
    #     Word にリンク貼り付けしたグラフの系列の数式にある、シート名と名前の定義を直す
    param([string] $Formula, [string] $Book, [string] $Dir)
    return [regex]::Replace($Formula, "(?:'(?<b>\[[^\]]*\])?(?<q>(?:[^']|'')+)'|(?<b>\[[^\]]*\])?(?<s>[^\s'""!\[\](),:]*))!(?<n>[^\s'""!\[\](),:$]+(?![!\w]))?", {
            param($m)
            $name = $m.Groups['s'].Value + $m.Groups['q'].Value.Replace("''", "'")
            $sheet = ''
            if ($name) { $sheet = Convert-LinkedSheet $Book $name $Dir }
            $place = $m.Groups['n'].Value
            if ($place) { $new = Convert-LinkedSheet $Book $place $Dir -DefinedName; if ($new) { $place = $new } }
            $head = $m.Value.Substring(0, $m.Length - $m.Groups['n'].Length)
            if ($sheet) {
                $q = ConvertTo-SheetQualifier $sheet $m.Groups['q'].Success
                if (-not $m.Groups['b'].Success) { $head = $q }
                elseif ($q.StartsWith("'")) { $head = "'" + $m.Groups['b'].Value + $q.Substring(1) }
                else { $head = $m.Groups['b'].Value + $q }
            }
            $head + $place
        })
}

function New-ReferenceMap {
    #     Convert-Reference に渡す、名前の変わり方。Mask なら、変える名前を印にする（Protect-Name）
    param($Package, [string] $WorkbookPart, [System.Xml.XmlDocument] $Workbook, [string] $Dir, $Sheets, $Names, $All, [switch] $Mask)
    $links = @{}
    if (-not $Mask) {
        $byId = @{}
        foreach ($rel in (Get-PartRelationships -Package $Package -PartName $WorkbookPart)) { if ($rel.Kind -eq 'externalLink') { $byId[$rel.Id] = $rel.Target } }
        $no = 0
        foreach ($r in $Workbook.SelectNodes("//*[local-name()='externalReferences']/*[local-name()='externalReference']")) {
            $no++
            $part = $byId[(Get-RelationshipIdAttribute $r)]
            if (-not $part) { continue }
            $doc = Read-PartXml -Package $Package -PartName $part
            if ($null -eq $doc) { continue }
            $book = $doc.SelectSingleNode("//*[local-name()='externalBook']")
            if ($null -eq $book) { continue }
            $target = (Get-ExternalTarget $Package $part)[(Get-RelationshipIdAttribute $book)]
            if ($target) { $links[[string]$no] = $target }
        }
    }
    $lambdas = @{}
    foreach ($n in $Workbook.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']")) { if ($n.InnerText -match '^_xlfn\.LAMBDA\(') { $lambdas[$n.GetAttribute('name')] = $true } }
    return [pscustomobject]@{ Sheets = $Sheets; Names = $Names; All = $All; Links = $links; Lambdas = $lambdas; Dir = $Dir; Mask = [bool]$Mask; LinkText = $false }
}

function Update-References {
    #     シート名・名前の定義を変え、それを参照するところ（数式・リンク・グラフ・入力規則・条件付き書式・図形・フォーム・ピボットテーブルの元の表など）を全部直す。
    #     ほかのブックのシートを参照するところも、そのブックで名前が変わっていれば直す。対象外のシートの参照も、直さないと壊れるので直す。
    #     返り値: Items（ほかのブックへのリンクを直した箇所）・Count（直した参照の数）・Built（シート名を文字で組み立てる数式のセル）
    param($Package, [string] $WorkbookPart, [System.Xml.XmlDocument] $Workbook, [string] $FilePath, $Change, $Sheets, [hashtable] $Changes)

    $result = [pscustomobject]@{ Items = (New-Object System.Collections.Generic.List[object]); Count = 0; Built = (New-Object System.Collections.Generic.List[string]) }
    $map = New-ReferenceMap $Package $WorkbookPart $Workbook ([System.IO.Path]::GetDirectoryName($FilePath)) $Change.Sheets $Change.Names $Change.All
    $olds = @($Change.Sheets.Keys) + @($Change.Names.Keys)
    # 元の名前が出てこないパーツは読まない。XML で書き方が変わる文字（& ' など）のある名前なら、全部読んで確かめる
    $oldRx = $null
    if ($olds.Count -gt 0 -and @($olds | Where-Object { $_ -notmatch '^[\p{L}\p{N}_ .\-（）()・]+$' }).Count -eq 0) {
        $oldRx = New-Object System.Text.RegularExpressions.Regex(((@($olds | ForEach-Object { [regex]::Escape($_) }) + '&#') -join '|'), 'IgnoreCase, CultureInvariant')
    }
    $owner = @{}   # パーツ → シート名（リンクの場所を知らせるため）
    foreach ($sh in $Sheets) {
        $owner[$sh.Part.ToLowerInvariant()] = $sh.Name
        foreach ($rel in (Get-PartRelationships -Package $Package -PartName $sh.Part)) { if ($rel.Kind -eq 'drawing') { $owner[$rel.Target.ToLowerInvariant()] = $sh.Name } }
    }
    $workbookKey = $WorkbookPart.ToLowerInvariant()
    $formulaPath = "//*[local-name()='f' or local-name()='formula' or local-name()='formula1' or local-name()='formula2' or local-name()='calculatedColumnFormula' or local-name()='totalsRowFormula' or local-name()='definedName'][not(*)]"
    $attributePath = '//@textlink | //@cellRange | //@fmlaLink | //@fmlaRange | //@fmlaTxbx | //@fmlaGroup | //@fmlaPict | //@linkedCell | //@listFillRange | //@link | ' + "//*[local-name()='cfvo'][@type='formula']/@val"

    foreach ($key in @($Package.Entries.Keys)) {
        if ($key -notmatch '\.(?:xml|vml|rels)$') { continue }
        if ($key -match '^(?:\[content_types\]\.xml|_rels/|customxml/|docprops/(?!app\.xml$)|xl/(?:sharedstrings|styles|calcchain|metadata|connections)\.xml$|xl/(?:theme|media|threadedcomments|persons|richdata|model|querytables|diagrams|embeddings)/|xl/comments)') { continue }
        $text = $Changes[$key]
        if ($null -eq $text) {
            $reader = New-Object System.IO.StreamReader($Package.Entries[$key].Open())
            try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
        }
        $isSheet = $owner.ContainsKey($key) -and $key -notlike 'xl/drawings/*'

        if ($key.EndsWith('.rels')) {
            # 図形のリンクなど（Target="#一覧!A1"、Target="設計書.xlsx#一覧!A1"）
            if ($text.IndexOf('#') -lt 0) { continue }
            $doc = ConvertFrom-XmlStringForEdit $text
            $edited = $false
            foreach ($r in @($doc.SelectNodes("//*[local-name()='Relationship']"))) {
                $target = $r.GetAttribute('Target')
                $hash = $target.IndexOf('#')
                if ($hash -lt 0 -or $r.GetAttribute('Type') -notlike '*/hyperlink') { continue }
                $book = $target.Substring(0, $hash)
                $old = [uri]::UnescapeDataString($target.Substring($hash + 1))
                $new = Convert-LinkLocation $old $map $book
                if ($new -ceq $old) { continue }
                $r.SetAttribute('Target', $book + '#' + $new.Replace('%', '%25').Replace(' ', '%20'))
                $edited = $true; $result.Count++
                if ($book) { $result.Items.Add((New-ReplaceItem ([string]$owner[($key -replace '_rels/|\.rels$', '')]) $null 'リンク' ([uri]::UnescapeDataString($book) + '#' + $old) ([uri]::UnescapeDataString($book) + '#' + $new))) }
            }
            if ($edited) { $Changes[$key] = ConvertTo-XmlString $doc }
            continue
        }
        if ($key.EndsWith('.vml')) {
            # フォームのボタンなどの古い形式の図形。XML として正しくないことがあるため、文字列のまま書き換える
            $new = [regex]::Replace($text, '<x:(Fmla(?!Macro)\w+)>([^<]*)</x:\1>', {
                    param($m)
                    $f = [System.Net.WebUtility]::HtmlDecode($m.Groups[2].Value)
                    '<x:{0}>{1}</x:{0}>' -f $m.Groups[1].Value, $(if (($n = Convert-Reference $f $map) -cne $f) { ConvertTo-XmlText $n } else { $m.Groups[2].Value })
                })
            if ($new -cne $text) { $Changes[$key] = $new; $result.Count++ }
            continue
        }

        # ほかのブックのシートを参照するところがあるかもしれないか
        $linked = ($map.Links.Count -gt 0 -and $text -match '\[\d+\]') -or ($text.IndexOf('.xl', [System.StringComparison]::OrdinalIgnoreCase) -ge 0 -and $text -match 'HYPERLINK\(|INDIRECT\(') -or ($isSheet -and $text -match '\slocation="' -and $text -match '<(?:\w+:)?hyperlink ')
        $builds = $isSheet -and $Change.Sheets.Count -gt 0 -and $text -match 'INDIRECT\('
        if ($key -like 'xl/externallinks/*') { $linked = $true }
        if (-not $linked -and -not $builds -and ($olds.Count -eq 0 -or ($oldRx -and -not $oldRx.IsMatch($text)))) { continue }

        $doc = ConvertFrom-XmlStringForEdit $text
        $edited = $false
        if ($key -like 'xl/externallinks/*') {
            # リンク先のブックのシート名の控え
            $book = $doc.SelectSingleNode("//*[local-name()='externalBook']")
            if ($null -eq $book) { continue }
            $target = (Get-ExternalTarget $Package $key)[(Get-RelationshipIdAttribute $book)]
            if (-not $target) { continue }
            foreach ($s in @($book.SelectNodes("*[local-name()='sheetNames']/*[local-name()='sheetName']"))) {
                $old = $s.GetAttribute('val')
                $new = Convert-LinkedSheet $target $old $map.Dir
                if (-not $new) { continue }
                $s.SetAttribute('val', $new)
                $edited = $true
                $file = [uri]::UnescapeDataString(($target -replace '^.*[\\/]', ''))
                $result.Items.Add((New-ReplaceItem '' $null 'リンク' ('[{0}]{1}' -f $file, $old) ('[{0}]{1}' -f $file, $new)))
            }
            if ($edited) { $Changes[$key] = ConvertTo-XmlString $doc }
            continue
        }
        if ($key -eq 'docprops/app.xml') {
            # ファイルのプロパティにある、シートと名前の一覧
            foreach ($n in @($doc.SelectNodes("//*[local-name()='TitlesOfParts']//*[local-name()='lpstr']"))) {
                $old = $n.InnerText
                if ($Change.Sheets.ContainsKey($old)) { $new = $Change.Sheets[$old] } elseif ($Change.Names.ContainsKey($old)) { $new = $Change.Names[$old] } else { $new = Convert-Reference $old $map }
                if ($new -cne $old) { $n.InnerText = $new; $edited = $true }
            }
            if ($edited) { $Changes[$key] = ConvertTo-XmlString $doc }
            continue
        }
        if ($key -eq $workbookKey) {
            foreach ($s in @($doc.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']"))) {
                if ($Change.Sheets.ContainsKey($s.GetAttribute('name'))) { $s.SetAttribute('name', $Change.Sheets[$s.GetAttribute('name')]); $edited = $true }
            }
            foreach ($n in @($doc.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']"))) {
                if ($Change.Names.ContainsKey($n.GetAttribute('name'))) { $n.SetAttribute('name', $Change.Names[$n.GetAttribute('name')]); $edited = $true }
            }
        }
        $path = $formulaPath
        if ($key -like 'xl/charts/*') { $path += " | //*[local-name()='sqref'][not(*)]" }
        foreach ($n in @($doc.SelectNodes($path))) {
            $old = $n.InnerText
            if (-not $old) { continue }
            $script:LinkChanged = $false
            $new = Convert-Reference $old $map
            $cell = ''
            if ($isSheet -and $n.LocalName -eq 'f' -and $n.ParentNode.LocalName -eq 'c') { $cell = $n.ParentNode.GetAttribute('r') }
            if ($builds -and $cell -and $script:LinkTextRx.IsMatch($old) -and $old -match '"''?!') { $result.Built.Add(('{0}!{1}' -f $owner[$key], $cell)) }
            if ($new -ceq $old) { continue }
            $n.InnerText = $new
            $edited = $true; $result.Count++
            if ($script:LinkChanged) { $result.Items.Add((New-ReplaceItem ([string]$owner[$key]) $cell 'リンク' ('=' + $old) ('=' + $new))) }
        }
        foreach ($a in @($doc.SelectNodes($attributePath))) {
            $new = Convert-Reference $a.Value $map
            if ($new -cne $a.Value) { $a.Value = $new; $edited = $true; $result.Count++ }
        }
        # ピボットテーブル・統合の元の表
        foreach ($e in @($doc.SelectNodes("//*[local-name()='worksheetSource' or local-name()='rangeSet' or local-name()='dataRef']"))) {
            if (Get-RelationshipIdAttribute $e) { continue }
            foreach ($pair in @(@('sheet', $Change.Sheets), @('name', $Change.Names))) {
                $old = $e.GetAttribute($pair[0])
                if ($old -and $pair[1].ContainsKey($old)) { $e.SetAttribute($pair[0], $pair[1][$old]); $edited = $true; $result.Count++ }
            }
        }
        if ($isSheet) {
            $targets = $null
            foreach ($h in @($doc.SelectNodes("//*[local-name()='hyperlinks']/*[local-name()='hyperlink'][@location]"))) {
                $id = Get-RelationshipIdAttribute $h
                $target = ''
                if ($id) {
                    if ($null -eq $targets) { $targets = Get-ExternalTarget $Package $key }
                    $target = [string]$targets[$id]
                    if (-not $target) { continue }
                }
                $old = $h.GetAttribute('location')
                $new = Convert-LinkLocation $old $map $target
                if ($new -ceq $old) { continue }
                $h.SetAttribute('location', $new)
                $edited = $true; $result.Count++
                if ($target) { $file = [uri]::UnescapeDataString($target); $result.Items.Add((New-ReplaceItem $owner[$key] (($h.GetAttribute('ref') -split ':')[0]) 'リンク' ($file + '#' + $old) ($file + '#' + $new))) }
            }
        }
        if ($edited) { $Changes[$key] = ConvertTo-XmlString $doc }
    }
    return $result
}

# ---------------------------------------------------------------- ブックの置換


function Get-ReplacePlan {
    #     ファイルを読み、置換する箇所と、書き換えたパーツの内容を求める（ファイルはまだ書き換えない）
    param([string] $FilePath)

    $items = New-Object System.Collections.Generic.List[object]
    $changes = @{}
    $warnings = New-Object System.Collections.Generic.List[string]
    $leftNames = New-Object System.Collections.Generic.List[string]   # 置換していないシート名・名前の定義
    $leftFormulas = @(); $leftFormats = @(); $leftNumbers = @()   # 置換していない、数式の中の文字・条件付き書式の条件・数や日付のセル
    $numberCells = @{}
    if ($wantValue) { foreach ($h in @(Find-NumberCells $FilePath)) { $numberCells[$h.Sheet] = @($numberCells[$h.Sheet] | Where-Object { $_ }) + $h } }
    $references = 0
    $script:Masks.Clear()
    $pkg = Open-ZipPackage -FilePath $FilePath
    try {
        $wbPart = Get-WorkbookPart $pkg
        $wbDoc = Read-PartXml -Package $pkg -PartName $wbPart
        if ($null -eq $wbDoc) { throw 'Excel ブックではありません（workbook.xml が見つかりません）' }
        $relById = @{}
        $sstPart = $null
        foreach ($rel in (Get-PartRelationships -Package $pkg -PartName $wbPart)) {
            $relById[$rel.Id] = $rel
            if ($rel.Kind -eq 'sharedStrings') { $sstPart = $rel.Target }
        }

        $gaps = @()
        if ($script:GapRx) { $gaps = @(Find-GapText $pkg $sstPart @($relById.Values | Where-Object { $_.Kind -eq 'worksheet' } | ForEach-Object { $_.Target }) $script:GapRx) }

        # 対象のシート（-SheetNamePattern などで外したシートの文字は変えない）
        $sheets = New-Object System.Collections.Generic.List[object]
        foreach ($s in $wbDoc.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
            $rel = $relById[(Get-RelationshipIdAttribute $s)]
            if ($null -eq $rel -or ($rel.Kind -ne 'worksheet' -and $rel.Kind -ne 'chartsheet' -and $rel.Kind -notmatch 'macrosheet')) { continue }
            $name = $s.GetAttribute('name')
            $included = Test-SheetIncluded $name $s.GetAttribute('state')
            $headers = @{}
            $sheetRels = $null
            if ($included) { $sheetRels = Get-PartRelationships -Package $pkg -PartName $rel.Target }
            if ($included -and $rel.Kind -ne 'chartsheet') { $headers = Get-TableHeaderCells $pkg $sheetRels }
            $sheets.Add([pscustomobject]@{ Name = $name; Part = $rel.Target; Included = $included; Headers = $headers; IsChart = ($rel.Kind -eq 'chartsheet'); Rels = $sheetRels; Text = $null; Left = $null })
        }
        $skippedHeaders = New-Object System.Collections.Generic.List[string]

        # ---- シート名・名前の定義
        $change = $script:Renames[$FilePath]
        if (-not $change) { $change = Get-NameChange $pkg $wbDoc }
        $renames = $IncludeName -and ($change.Sheets.Count + $change.Names.Count) -gt 0
        if ($IncludeName) {
            foreach ($n in $change.Notes) { $warnings.Add("置換できません: $n") }
            foreach ($s in $change.Sheets.Keys) {
                $items.Add((New-ReplaceItem $s $null 'シート名' $s $change.Sheets[$s]))
                if ($null -ne $script:Written) { [void](Complete-WrittenRow (Get-WrittenSheetRow $s) @{ Sheet = $s } 'シート名') }
            }
            foreach ($n in $change.Names.Keys) { $items.Add((New-NameItem $n $change.Names[$n])) }
            foreach ($it in $change.Kept) { $items.Add($it) }
        }
        else {
            foreach ($s in $change.Sheets.Keys) { $leftNames.Add($s) }
            foreach ($n in $change.Names.Keys) { $leftNames.Add($n) }
        }
        # 数式の文字を置換するとき、数式の中のシート名・名前は文字として置換しない（実際のシートの名前と合わなくなり、参照が壊れるため）。
        # シート名を変えないときも、置換した名前のシートがブックに無ければ守る（あれば、参照先を別のシートに変える置換なのでそのまま）
        $mask = $null
        if ($wantFormula) {
            $maskSheets = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
            $maskNames = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($s in $change.All) {
                $ruled = Get-RuledName $s
                if ($ruled -ceq $s -or (-not $IncludeName -and $change.All.Contains($ruled))) { continue }
                $maskSheets[$s] = $(if ($IncludeName -and $change.Sheets.ContainsKey($s)) { $change.Sheets[$s] } else { $s })
            }
            $allNames = @($wbDoc.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']") | ForEach-Object { $_.GetAttribute('name') })
            foreach ($n in $allNames) {
                $ruled = Get-RuledName $n
                if ($ruled -ceq $n -or (-not $IncludeName -and $allNames -contains $ruled)) { continue }
                $maskNames[$n] = $(if ($IncludeName -and $change.Names.ContainsKey($n)) { $change.Names[$n] } else { $n })
            }
            if ($maskSheets.Count + $maskNames.Count -gt 0) { $mask = New-ReferenceMap $pkg $wbPart $wbDoc '' $maskSheets $maskNames $change.All -Mask }
        }

        # ---- 値（共有文字列）: 置換した文字列を使っているセルを探す
        $repoint = @{}    # シートのパーツ → (セル番地 → 新しい共有文字列の番号)
        $sstDoc = $null
        $sstChanged = @{}
        $wrote = $false
        if ($null -ne $script:Written) { $wrote = $wantValue -and $sstPart -and (Update-WrittenStrings $pkg $sstPart $sheets $items $repoint $changes) }
        elseif ($wantValue -and $sstPart) {
            $sstDoc = Read-PartXmlForEdit -Package $pkg -PartName $sstPart
            $siList = @($sstDoc.DocumentElement.SelectNodes("*[local-name()='si']"))
            for ($i = 0; $i -lt $siList.Count; $i++) {
                if ($null -ne $script:PlaceSkip -and $script:PlaceSkip.Contains($siList[$i].InnerText)) { continue }
                if (-not (Test-RichTextMatch $siList[$i])) { continue }
                $orig = $siList[$i].CloneNode($true)
                $res = Invoke-RichTextReplace $siList[$i]
                if ($res) { $sstChanged[$i] = [pscustomobject]@{ Before = $res[0]; After = $res[1]; Orig = $orig; New = $siList[$i]; In = New-Object System.Collections.Generic.List[object]; Out = 0; Items = New-Object System.Collections.Generic.List[object] } }
            }
            if ($sstChanged.Count -gt 0) {
                foreach ($sh in $sheets) {
                    if ($sh.IsChart) { continue }
                    foreach ($x in (Get-SharedStringCells $pkg $sh $sstChanged)) {
                        if ($sh.Included -and $x.Ref -and -not $sh.Headers.ContainsKey($x.Ref)) {
                            $item = New-ReplaceItem $sh.Name $x.Ref '値' $sstChanged[$x.Index].Before $sstChanged[$x.Index].After
                            $sstChanged[$x.Index].Items.Add($item)
                            if (Test-Chosen $item) { $sstChanged[$x.Index].In.Add(@($sh, $x.Ref)) } else { $sstChanged[$x.Index].Out++ }
                        }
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
                    foreach ($item in $c.Items) { $items.Add($item) }
                    if ($c.In.Count -eq 0) { [void]$root.ReplaceChild($c.Orig, $c.New); continue }
                    if ($c.Out -gt 0) {
                        # 対象外のシートや、置換しないセルでも使っている文字列は元のまま残し、置換後の文字列を末尾に足して対象のセルだけ付け替える
                        [void]$root.ReplaceChild($c.Orig, $c.New)
                        [void]$root.AppendChild($c.New)
                        $newIndex = $siList.Count + $appended
                        $appended++
                        foreach ($x in $c.In) {
                            if (-not $repoint.ContainsKey($x[0].Part)) { $repoint[$x[0].Part] = @{} }
                            $repoint[$x[0].Part][$x[1]] = $newIndex
                        }
                    }
                }
                if (@($sstChanged.Values | Where-Object { $_.In.Count -gt 0 }).Count -gt 0) {
                    if ($appended -gt 0 -and $root.HasAttribute('uniqueCount')) { $root.SetAttribute('uniqueCount', [string]([int]$root.GetAttribute('uniqueCount') + $appended)) }
                    $changes[$sstPart.ToLowerInvariant()] = ConvertTo-XmlString $sstDoc
                }
            }
        }

        # ---- シートごと: セル内の文字列・共有文字列の付け替え・数式、コメント、図形
        $formulaChanged = $false
        $valueChanged = $wrote -or @($sstChanged.Values | Where-Object { $_.In.Count -gt 0 }).Count -gt 0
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
            if (($wantValue -or $wantFormula) -and $null -eq $script:Written) { $sh.Left = Find-LeftText $raw $sheets.Name }
            if ($numberCells.ContainsKey($sh.Name)) { $leftNumbers += @(Get-LeftPlace $sh.Name @(Select-NumberCell $raw $numberCells[$sh.Name])) }
            # 書いた文が数なら、数のセルも変えられる（番号の振り直しなど）
            $wantNumber = $null -ne $script:Written -and $wantValue -and (Test-WrittenNumber $FilePath $sh.Name)
            $needCells = $wantNumber -or $repoint.ContainsKey($sh.Part) -or ($wantValue -and $raw.Contains('inlineStr')) -or ($wantFormula -and $raw -match '<(\w+:)?f[ >]')
            $needSheet = $needCells -or
                ($wantHeaderFooter -and $raw -match '<(\w+:)?(odd|even|first)(Header|Footer)>') -or (($wantValidation -or $wantFormula) -and $raw -match '<(\w+:)?dataValidation[ >]')
            if ($needSheet) {
                $doc = Read-PartXmlForEdit -Package $pkg -PartName $sh.Part
                $map = $repoint[$sh.Part]
                $edited = $false
                if ($mask) {
                    foreach ($f in @($doc.SelectNodes("//*[local-name()='c']/*[local-name()='f'] | //*[local-name()='dataValidation']//*[local-name()='formula1' or local-name()='formula2' or local-name()='f'][not(*)]"))) {
                        $t = Convert-Reference $f.InnerText $mask
                        if ($t -cne $f.InnerText) { $f.InnerText = $t }
                    }
                }
                $cells = @()
                if ($needCells) { $cells = Get-SheetCells $doc -WithColumn:$wantFormula }
                $shared = @{}
                if ($wantFormula) { $shared = Update-SharedFormulas $cells $sh.Name }
                foreach ($x in $cells) {
                    $c = $x.Cell; $ref = $x.Ref
                    if ($map -and $map.ContainsKey($ref)) {
                        $v = $c.SelectSingleNode("*[local-name()='v']")
                        $v.InnerText = [string]$map[$ref]
                        $edited = $true
                    }
                    if ($wantNumber -and @('', 'n') -contains $c.GetAttribute('t') -and -not $c.SelectSingleNode("*[local-name()='f']")) {
                        $v = $c.SelectSingleNode("*[local-name()='v']")
                        $place = @{ Sheet = $sh.Name; Cell = $ref }
                        $row = $null
                        if ($v -and (Test-NumberText $v.InnerText)) { $row = Find-WrittenRow $place '値' $v.InnerText }
                        if ($row -and (Test-NumberText $row.New)) {
                            $v.InnerText = $row.New.Trim()
                            $items.Add((Complete-WrittenRow $row $place '値'))
                            $edited = $true; $valueChanged = $true
                        }
                    }
                    if ($wantValue -and $c.GetAttribute('t') -eq 'inlineStr') {
                        $is = $c.SelectSingleNode("*[local-name()='is']")
                        if ($is -and $sh.Headers.ContainsKey($ref)) {
                            if ($null -ne $script:Written) { Set-WrittenReason (Find-WrittenRow @{ Sheet = $sh.Name; Cell = $ref } '値' (Get-ElementText $is)) $script:WrittenWhy.Header }
                            elseif (Test-AnyRuleMatch (ConvertFrom-OoxmlEscape $is.InnerText)) { $skippedHeaders.Add(('{0}!{1}' -f $sh.Name, $ref)) }
                        }
                        elseif ($is -and ($null -eq $script:PlaceSkip -or -not $script:PlaceSkip.Contains($is.InnerText)) -and (Test-RichTextMatch $is)) {
                            $item = Invoke-Place $is $replaceRichText @{ Sheet = $sh.Name; Cell = $ref } '値'
                            if ($item) { $items.Add($item); if (-not $item.Keep) { $edited = $true; $valueChanged = $true } }
                        }
                    }
                    if ($wantFormula) {
                        $item = $null
                        if ($shared.ContainsKey($ref)) { $item = $shared[$ref] }
                        else {
                            $f = $c.SelectSingleNode("*[local-name()='f']")
                            if ($f -and $f.InnerText) {
                                if ($null -ne $script:Written) { Set-FormulaRule $sh.Name $ref $f.InnerText }
                                $res = Invoke-TextReplace @($f)
                                if ($res) {
                                    $item = New-ReplaceItem $sh.Name $ref '数式' ('=' + $res[0]) ('=' + $res[1])
                                    if (-not (Test-Chosen $item -AnyAfter:($script:Masks.Count -gt 0))) { $f.InnerText = $res[0] }
                                }
                            }
                        }
                        if ($item) { $items.Add($item); if (-not $item.Keep) { $edited = $true; $formulaChanged = $true } }
                    }
                }
                if ($wantHeaderFooter) {
                    foreach ($h in (Update-HeaderFooter $doc ([System.IO.Path]::GetFileName($FilePath)) $sh.Name)) { $items.Add($h); if (-not $h.Keep) { $edited = $true } }
                }
                if ($wantValidation -or $wantFormula) {
                    foreach ($v in (Update-DataValidations $doc ([System.IO.Path]::GetFileName($FilePath)) $sh.Name)) { $items.Add($v); if (-not $v.Keep) { $edited = $true } }
                }
                if ($edited) { $changes[$sh.Part.ToLowerInvariant()] = ConvertTo-XmlString $doc }
            }

            if (-not $wantComment -and -not $wantShape) { continue }
            $rels = $sh.Rels
            if ($wantComment) {
                # スレッド形式のコメントは本文を置換する。互換用のメモにも同じ文字があるので、メモも置換して記録は 1 回だけにする
                $threaded = @{}
                $keptThread = @{}   # -Selection で選んでいないコメントのあるスレッドのセル（互換用のメモも変えない）
                foreach ($rel in @($rels | Where-Object { $_.Kind -eq 'threadedComment' })) {
                    $doc = Read-PartXmlForEdit -Package $pkg -PartName $rel.Target
                    if ($null -eq $doc) { continue }
                    $edited = $false
                    foreach ($tc in $doc.SelectNodes("//*[local-name()='threadedComment']")) {
                        $text = $tc.SelectSingleNode("*[local-name()='text']")
                        if ($null -eq $text) { continue }
                        $item = Invoke-Place $text $replaceEscapedText @{ Sheet = $sh.Name; Cell = $tc.GetAttribute('ref') } 'コメント'
                        if ($item) { $items.Add($item); if ($item.Keep) { $keptThread[$tc.GetAttribute('ref')] = $true } else { $edited = $true } }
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
                        $ref = $cm.GetAttribute('ref')
                        if ($threaded.ContainsKey($ref)) {
                            if ($null -ne $script:Written) { Set-ThreadNoteRule @($items | Where-Object { $_.Kind -eq 'コメント' -and $_.Sheet -eq $sh.Name -and $_.Cell -eq $ref }) }
                            if (-not $keptThread.ContainsKey($ref) -and (Invoke-RichTextReplace $text)) { $edited = $true }
                            continue
                        }
                        $item = Invoke-Place $text $replaceRichText @{ Sheet = $sh.Name; Cell = $ref } 'コメント'
                        if ($item) { $items.Add($item); if (-not $item.Keep) { $edited = $true } }
                    }
                    if ($edited) { $changes[$rel.Target.ToLowerInvariant()] = ConvertTo-XmlString $doc }
                }
            }
            if ($wantShape) { foreach ($it in (Update-SheetShapes $pkg $rels $sh.Name $changes)) { $items.Add($it) } }
        }

        $pivotHeaders = Get-PivotHeaderPlace $pkg $items
        if ($pivotHeaders.Count -gt 0) {
            $warnings.Add(('ピボットテーブルの元の表の見出しを置換{0}（{1}）。ピボットテーブルを更新すると、その項目が表から外れるので、項目を置き直してください' -f $(if ($WhatIfPreference) { 'します' } else { 'しました' }), (Join-FileName $pivotHeaders)))
        }

        # ---- シート名・名前の定義を参照するところ（ほかのブックのシートへのリンクも）
        if ($IncludeName) {
            $found = Update-References $pkg $wbPart $wbDoc $FilePath $change $sheets $changes
            foreach ($it in $found.Items) { $items.Add($it) }
            $references = $found.Count
            if ($found.Built.Count -gt 0) { $warnings.Add(('シート名を文字で組み立てる数式（INDIRECT など）は直していません。正しく表示されるか確かめてください: {0}' -f (Join-FileName $found.Built))) }
            if ($renames -and $pkg.Entries.ContainsKey('xl/vbaproject.bin')) { $warnings.Add('マクロの中のシート名・名前は直していません。マクロが動くか確かめてください') }
            if ($change.Names.Count -gt 0 -and $pkg.Entries.ContainsKey('xl/connections.xml')) { $warnings.Add('外部データの接続（Power Query など）の中の名前は直していません。更新できるか確かめてください') }
        }
        foreach ($key in @($changes.Keys)) { $changes[$key] = Expand-Mask $changes[$key] -Xml }

        # ---- 名前を変えるファイルを指しているリンク
        $linkFormula = $false
        if ($IncludeFileName) {
            $found = Update-FileLinks $pkg $FilePath $changes $sheets $wbPart
            # 同じリンクのシート名とファイル名を両方変えたときは、記録を 1 件にまとめる
            $sameLink = @{}
            foreach ($it in $items) { if ($it.Kind -eq 'リンク' -and $it.Cell) { $sameLink[$it.Location] = $it } }
            foreach ($it in $found.Items) {
                $prev = $sameLink[$it.Location]
                if ($prev -and $it.Cell -and ($prev.After -ceq $it.Before -or $prev.After.StartsWith($it.Before + '#', [System.StringComparison]::Ordinal))) { $prev.After = $it.After + $prev.After.Substring($it.Before.Length) }
                else { $items.Add($it) }
            }
            $linkFormula = $found.Formula
        }

        # ---- 数式の中の文字と条件付き書式の条件は、置換しないで知らせる（COUNTIF の結果や色が変わっても、気づけないため）。シート名などに合わせて直したものは除く
        foreach ($sh in $sheets) {
            if (-not $sh.Left -or $sh.Left.Formulas.Count + $sh.Left.Formats.Count -eq 0) { continue }
            $xml = $changes[$sh.Part.ToLowerInvariant()]
            if ($xml) { $sh.Left = Find-LeftText $xml $sheets.Name }
            # 書き換えた後に見て探せるように、変えた後のシート名で知らせる
            $name = $sh.Name
            if ($IncludeName -and -not $WhatIfPreference -and $change.Sheets.ContainsKey($name)) { $name = $change.Sheets[$name] }
            $leftFormulas += @(Get-LeftPlace $name $sh.Left.Formulas)
            $leftFormats += @(Get-LeftPlace $name $sh.Left.Formats)
        }

        # ---- 数式を変えたとき・数式のあるブックでセルの文字を変えたときは、開いたときに再計算させる。
        #      保存されている計算結果は古く、指定しないと、置換したセルを参照する数式（=表紙!C3 など）が古い文字のまま表示されるため
        #      シート名を変えたときも同じ（シート名を表示する数式や、シート名を文字で組み立てる数式があるため）
        $recalculate = $formulaChanged -or $linkFormula
        if (-not $recalculate -and ($valueChanged -or $renames)) {
            foreach ($sh in $sheets) { if (-not $sh.IsChart -and (Get-SheetText $pkg $sh) -match '<(\w+:)?f[ />]') { $recalculate = $true; break } }
        }
        if ($recalculate) {
            $wbXml = $changes[$wbPart.ToLowerInvariant()]
            if (-not $wbXml) {
                $entry = Get-PackageEntry -Package $pkg -PartName $wbPart
                $sr = New-Object System.IO.StreamReader($entry.Open())
                try { $wbXml = $sr.ReadToEnd() } finally { $sr.Dispose() }
            }
            $changes[$wbPart.ToLowerInvariant()] = Set-FullCalcOnLoad $wbXml
        }
    }
    finally { $pkg.Zip.Dispose() }

    if ($skippedHeaders.Count -gt 0) {
        Write-Warning ("{0}: テーブルの見出しのセルは、テーブルの列名と一致している必要があるため置換しません: {1}" -f [System.IO.Path]::GetFileName($FilePath), (($skippedHeaders | Select-Object -Unique) -join ', '))
    }
    foreach ($w in $warnings) { Write-Warning ('{0}: {1}' -f [System.IO.Path]::GetFileName($FilePath), $w) }
    return [pscustomobject]@{ Items = $items; Changes = $changes; Sheets = $change.Sheets; References = $references; LeftNames = $leftNames; LeftFormulas = $leftFormulas; LeftFormats = $leftFormats; LeftNumbers = $leftNumbers; LeftGaps = $gaps }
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
    param($Package, $Doc, $Nsm, $Nodes, [hashtable] $Sources, [hashtable] $Unfixed, $Rows)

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
            if ($part) { $wanted.Add([pscustomobject]@{ Part = $part; XPath = $binding.GetAttribute('xpath', $wordNs); Prefixes = $binding.GetAttribute('prefixMappings', $wordNs); Label = $null; Text = (-join @($sdt.SelectNodes('w:sdtContent//w:t', $Nsm) | ForEach-Object { $_.InnerText })) }) }
        }
        if ($null -eq $fields) { $fields = Get-WordFieldCodes $Doc $Nsm }
        foreach ($code in @($fields[$t])) {
            if (-not $code) { continue }
            $words = @([regex]::Matches($code, '"([^"]*)"|(\S+)') | ForEach-Object { $_.Groups[1].Value + $_.Groups[2].Value })
            $kind = $words[0].ToUpperInvariant()
            $key = $kind.ToLowerInvariant()
            if ($kind -eq 'DOCPROPERTY' -and $words.Count -gt 1) { $key = $words[1].ToLowerInvariant() }
            # 同じ段落の中で、同じフィールドが表示している文字
            $shownText = -join @($t.SelectNodes('ancestor::w:p[1]//w:t', $Nsm) | Where-Object { $fields[$_] -and @($fields[$_]) -ccontains $code } | ForEach-Object { $_.InnerText })
            if (@('TITLE', 'SUBJECT', 'KEYWORDS', 'COMMENTS', 'DOCPROPERTY') -contains $kind) {
                if ($wordProperties.ContainsKey($key)) { $wanted.Add([pscustomobject]@{ Part = $wordProperties[$key][0]; XPath = ("//*[local-name()='{0}']" -f $wordProperties[$key][1]); Prefixes = ''; Label = $wordProperties[$key][2]; Text = $shownText }) }
                elseif ($words.Count -gt 1) { $wanted.Add([pscustomobject]@{ Part = 'docProps/custom.xml'; XPath = ("//*[local-name()='property'][translate(@name,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz')='{0}']/*" -f $key.Replace("'", '')); Prefixes = ''; Label = $words[1]; Text = $shownText }) }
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
        if ($null -ne $script:Written) {
            # 書いた文に置き換えた箇所に出ていた文字だけを、いま表示している文字に合わせる
            $value = [string]$node.InnerText
            $res = $null
            if ($value -and $value -cne $w.Text -and @($Rows | Where-Object { $_.Done -and $_.Old.Contains($value) }).Count -gt 0) { $res = @($value, $w.Text) }
        }
        else { $res = Invoke-StringReplace ([string]$node.InnerText) }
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
                if ($null -ne $script:Written) {
                    $place = @{ Sheet = $part.Name; Cell = $b.Cell }
                    $row = Find-WrittenRow $place $itemKind $b.Text
                    if (-not $row) { continue }
                    $texts = Set-WordBlockText $b $row $nsm
                    if ($null -eq $texts) { continue }
                    foreach ($t in $texts) { $written.Add($t) }
                    $edited = $true
                    $items.Add((Complete-WrittenRow $row $place $itemKind))
                    continue
                }
                foreach ($cell in $b.Paragraphs) {
                    foreach ($p in $cell) {
                        $pieces = Get-WordPieces $p $nsm
                        $res = Invoke-TextReplace $pieces
                        if (-not $res) { continue }
                        $item = New-ReplaceItem $part.Name $b.Cell $itemKind $res[0].Trim() $res[1].Trim()
                        $items.Add($item)
                        if (-not (Test-Chosen $item)) { continue }
                        $edited = $true
                        foreach ($t in @(Write-WordPieces $pieces $nsm)) { $written.Add($t) }
                    }
                }
            }

            if ($wantShape -and ($part.Name -eq '本文' -or $want)) {
                # 互換用の写し（mc:Fallback）も同じように置換する（記録は 1 回だけ）
                $boxes = @(Get-WordTextBoxes $part.Doc $nsm) + @($part.Doc.SelectNodes('//w:txbxContent[ancestor::mc:Fallback]', $nsm) | ForEach-Object { [pscustomobject]@{ Name = $null; Node = $_ } })
                $keptBoxes = @{}   # -Selection で選んでいないテキストボックス（mc:AlternateContent）
                $boxRows = @{}     # -SearchResult のとき: テキストボックス（mc:AlternateContent） → 一覧の行
                foreach ($box in $boxes) {
                    $lines = Get-WordTextLines (Get-WordTextBoxParagraphs $box.Node $nsm) $nsm
                    $pieces = @($lines | ForEach-Object { $_.Nodes })
                    $parent = $box.Node.SelectSingleNode('ancestor::mc:AlternateContent[1]', $nsm)
                    if (-not $box.Name -and $parent -and $keptBoxes.ContainsKey($parent)) { continue }
                    if ($null -ne $script:Written) {
                        # 互換用の写しは、元のテキストボックスと同じ行を使う
                        $place = @{ Sheet = $part.Name; Cell = $box.Name; Name = $box.Name }
                        if ($box.Name) { $row = Find-WrittenRow $place '図形' (Get-WordTextBoxText $box.Node $nsm); if ($parent) { $boxRows[$parent] = $row } }
                        elseif ($parent) { $row = $boxRows[$parent] }
                        else { $row = $null }
                        Set-WrittenRule $row
                    }
                    if ($box.Name -and $null -ne $script:Places) {
                        # 行を消すと元に戻せないので、先に、すぐ後ろに置いた写しで試して決める
                        $copy = $box.Node.CloneNode($true)
                        [void]$box.Node.ParentNode.InsertAfter($copy, $box.Node)
                        $res = Invoke-LinesReplace (Get-WordTextLines (Get-WordTextBoxParagraphs $copy $nsm) $nsm) 'Remove-WordLine'
                        [void]$copy.ParentNode.RemoveChild($copy)
                        if (-not $res) { continue }
                        $item = New-ReplaceItem $part.Name $box.Name '図形' $res[0] $res[1] $box.Name
                        if (-not (Test-Chosen $item)) { $items.Add($item); if ($parent) { $keptBoxes[$parent] = $true }; continue }
                    }
                    $res = Invoke-LinesReplace $lines 'Remove-WordLine'
                    if (-not $res) { continue }
                    $edited = $true
                    foreach ($t in @(Write-WordPieces $pieces $nsm)) { $written.Add($t) }
                    if ($box.Name) {
                        $items.Add((New-ReplaceItem $part.Name $box.Name '図形' $res[0] $res[1] $box.Name))
                        if ($null -ne $script:Written) { $items[$items.Count - 1] = Complete-WrittenRow $row $place '図形' }
                    }
                }
                Set-WrittenRule $null
                $rels = $null
                foreach ($g in @(Get-WordGraphics $part.Doc)) {
                    if ($null -eq $rels) { $rels = Get-PartRelationships -Package $pkg -PartName $part.Part }
                    $shown = @{}
                    foreach ($it in (Update-GraphicText $pkg $g.Node $rels $changes @{ Sheet = $part.Name; Cell = $g.Name; Name = $g.Name } $shown)) { $items.Add($it) }
                    if ($shown.Count -gt 0) { $charts.Add($g.Name) }
                }
            }

            if (-not $edited) { continue }
            foreach ($it in @(Update-WordSources $pkg $part.Doc $nsm $written $sources $unfixed $(if ($null -ne $script:Written) { $script:Written[$FilePath] }))) { $items.Add($it) }
            $changes[$part.Part.ToLowerInvariant()] = ConvertTo-XmlString $part.Doc
        }

        if ($wantComment -and (Test-WordPartIncluded '本文')) {
            $doc = Read-PartXmlForEdit -Package $pkg -PartName 'word/comments.xml'
            if ($null -ne $doc) {
                $nsm = New-WordNamespaceManager $doc
                $edited = $false
                foreach ($cm in $doc.SelectNodes('//w:comment', $nsm)) {
                    if ($null -ne $script:Written) {
                        $place = @{ Sheet = '本文'; Cell = [string]$commentAt[$cm.GetAttribute('id', $wordNs)]; Name = $cm.GetAttribute('author', $wordNs) }
                        $lines = Get-WordTextLines $cm.SelectNodes('.//w:p', $nsm) $nsm
                        $pieces = @($lines | ForEach-Object { $_.Nodes })
                        $row = Find-WrittenRow $place 'コメント' (Get-ShapeText $lines)
                        Set-WrittenRule $row
                        if ($row -and (Invoke-LinesReplace $lines 'Remove-WordLine')) {
                            $null = @(Write-WordPieces $pieces $nsm)
                            $edited = $true
                            $items.Add((Complete-WrittenRow $row $place 'コメント'))
                        }
                        Set-WrittenRule $null
                        continue
                    }
                    foreach ($p in $cm.SelectNodes('.//w:p', $nsm)) {
                        $pieces = Get-WordPieces $p $nsm
                        $res = Invoke-TextReplace $pieces
                        if (-not $res) { continue }
                        $item = New-ReplaceItem '本文' ([string]$commentAt[$cm.GetAttribute('id', $wordNs)]) 'コメント' $res[0].Trim() $res[1].Trim() $cm.GetAttribute('author', $wordNs)
                        $items.Add($item)
                        if (-not (Test-Chosen $item)) { continue }
                        $null = @(Write-WordPieces $pieces $nsm)
                        $edited = $true
                    }
                }
                if ($edited) { $changes['word/comments.xml'] = ConvertTo-XmlString $doc }
            }
        }
        foreach ($name in @($sources.Keys)) { if ($sources[$name].Changed) { $changes[$name] = ConvertTo-XmlString $sources[$name].Doc } }
        $sheetLinks = @()
        if ($IncludeName) { $sheetLinks = @(Update-WordSheetLinks $pkg $FilePath $changes); foreach ($it in $sheetLinks) { $items.Add($it) } }
        if ($IncludeFileName) {
            # 同じリンクのシート名とファイル名を両方変えたときは、記録を 1 件にまとめる。リンク先の書き方が同じもの（1 件ずつ）から先に組にし、
            # 残りは、リンク先（ファイル）と場所（w:anchor）を別々に持つリンク（1 つのリンク先をいくつものリンクで使う）として組にする
            $waiting = New-Object System.Collections.Generic.List[object]
            foreach ($it in $sheetLinks) { $waiting.Add($it) }
            $rest = @(foreach ($it in (Update-FileLinks $pkg $FilePath $changes @() '').Items) {
                    $same = $waiting | Where-Object { $_.Location -eq $it.Location -and $_.After -ceq $it.Before } | Select-Object -First 1
                    if ($same) { $same.After = $it.After; [void]$waiting.Remove($same) } else { $it }
                })
            foreach ($it in $rest) {
                $same = @($waiting | Where-Object { $_.Location -eq $it.Location -and $_.After.StartsWith($it.Before + '#', [System.StringComparison]::Ordinal) })
                foreach ($s in $same) { $s.After = $it.After + $s.After.Substring($it.Before.Length); [void]$waiting.Remove($s) }
                if ($same.Count -eq 0) { $items.Add($it) }
            }
            # ファイルの名前も同じように変わるので、更新しても元の文字に戻らない
            if ($script:FileNames.ContainsKey($FilePath)) { $unfixed.Remove('FILENAME') }
        }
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


if ($Selection) { Read-PlaceList $Selection }
if ($SearchResult) { Read-WrittenList $SearchResult; $Path = @() }
$files = New-Object System.Collections.Generic.List[object]
$otherNames = New-Object System.Collections.Generic.List[string]   # 中を置換しない文書（.xls・PowerPoint・PDF など）
$seen = @{}
# -BackupDir の中（前に残したファイル）は置換しない。名前の先頭が同じだけのフォルダ（「旧版」に対する「旧版_資料」など）は置換する
$backupPrefix = $null
if ($BackupDir) { $backupPrefix = $BackupDir.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar }
$markerOf = @{}
$keptFolders = @{}   # 前に書き換える前のファイルを残したフォルダ（中は書き換えない）
$oldFormat = @{}     # 古い形式のため扱わないファイル
$oldWord = @{}       # 古い形式（.doc）のため扱わない Word の文書
$wordFiles = @{}     # Word の文書（-IncludeWord が無いので扱わない）
$unread = @{}        # 中の文字を読めない文書（PowerPoint・PDF など）
$targets = New-Object System.Collections.Generic.List[string]   # 対象の場所（「条件」のシートに書く）
$inFolder = $false
foreach ($p in $Path) {
    $found = @(Get-PathItem $p)
    $targets.Add((Format-ConditionPath $p $found))
    if ($found.Count -eq 0) { Write-Warning "見つかりません: $p"; continue }
    foreach ($item in $found) {
        if ($item.PSIsContainer) {
            $inFolder = $true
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
            if (@('.doc', '.xls', '.xlsb') -contains $f.Extension -or ($isWord -and -not $IncludeWord) -or (Get-OtherFileKind $f)) { $otherNames.Add($f.FullName.Substring($root.Length).TrimStart('\', '/')) }
            if (-not $isWord -and @('.xlsx', '.xlsm', '.xltx', '.xltm') -notcontains $f.Extension) {
                $kind = Get-OtherFileKind $f
                if ($kind) { $unread[$f.FullName] = @{ Kind = $kind; Name = $f.FullName.Substring($root.Length).TrimStart('\', '/') } }
                continue
            }
            if ($backupPrefix -and $f.FullName.StartsWith($backupPrefix, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($OutXlsx -and [string]::Equals($f.FullName, $OutXlsx, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($Selection -and [string]::Equals($f.FullName, $Selection, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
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
if ($SearchResult) {
    foreach ($entry in @(Get-WrittenFile)) { $files.Add($entry) }
    $IncludeWord = @($files | Where-Object { $_.IsWord }).Count -gt 0
    $IncludeName = @($script:Written.Values | ForEach-Object { $_ } | Where-Object { $_.Kind -eq 'シート名' -and $null -ne $_.New -and -not $_.Reason }).Count -gt 0
}
if ($keptFolders.Count -gt 0) { Write-Host ('前に残した「書き換える前のファイル」のフォルダの中は、書き換えません: {0}' -f ((@($keptFolders.Keys) | Sort-Object) -join '、')) }
Write-OldFormatNotice $oldFormat '置換していない'
Write-OldFormatNotice $oldWord '置換していない' -Word
if ($wordFiles.Count -gt 0) { Write-Warning ('Word の文書は置換していません（{0} 件）: {1}。Word も置換するときは、-IncludeWord（画面では「Word の文書も置き換える」）を付けてください' -f $wordFiles.Count, (Join-FileName $wordFiles.Values)) }
if ($unread.Count -gt 0) { Write-Host ('Excel・Word ではないため、置換していないファイル {0}' -f (Format-UnreadFile $unread)) -ForegroundColor Yellow }
if ($files.Count -eq 0 -and -not $SearchResult) { Write-Warning ('対象の Excel ファイル（.xlsx / .xlsm）{0}がありません。' -f $(if ($IncludeWord) { 'と Word の文書（.docx / .docm）' })); return }
$backupFolders = Get-BackupFolderNames $files.ToArray()
$renamed = New-Object System.Collections.Generic.List[string]   # 前に残したファイルと名前が同じため、番号を付けて残したもの

# ---- まず全ファイルを読んで、置換する箇所を求める（ファイルはまだ変えない）
$results = New-Object System.Collections.Generic.List[object]
$plans = New-Object System.Collections.Generic.List[object]
$newResult = {
    param($Entry, $Item, [string] $Result, [string] $Detail)
    $change = $Detail
    if ($Item) {
        $old = $Item.Before; $new = $Item.After
        if ($old.Length -gt 40) { $old = $old.Substring(0, 40) + '…' }
        if ($new.Length -gt 40) { $new = $new.Substring(0, 40) + '…' }
        $change = $old + ' → ' + $new
    }
    else { $Item = @{ Location = ''; Sheet = ''; Cell = ''; Kind = ''; Before = ''; After = ''; Name = '' } }
    $r = [pscustomobject]@{
        File = $Entry.Relative; Location = $Item.Location; Sheet = $Item.Sheet; Cell = $Item.Cell; Kind = $Item.Kind; Before = $Item.Before; After = $Item.After; Name = $Item.Name
        Result = $Result; Detail = $Detail; Change = $change; Path = $Entry.Info.FullName
    }
    $r.PSObject.TypeNames.Insert(0, 'ReplaceExcel.Item')
    return $r
}
# ---- ファイルの名前（リンクも直せるように、全部のファイルの名前がどう変わるかを先に調べる）
if ($IncludeFileName) {
    $notes = @(Get-FileNamePlan $files)
    if ($notes.Count -gt 0) { Write-Warning ('ファイルの名前を置換できません（{0} 件）: {1}' -f $notes.Count, (Join-FileName $notes)) }
    $left = @($otherNames | Where-Object { (Get-RuledFileName ([System.IO.Path]::GetFileName($_))) -cne [System.IO.Path]::GetFileName($_) })
    if ($left.Count -gt 0) { Write-Warning ('中の文字を置換していないファイルは、名前も変えていません（{0} 件）: {1}' -f $left.Count, (Join-FileName $left)) }
    $folders = @(@($files | ForEach-Object { [System.IO.Path]::GetDirectoryName($_.Relative) }) | Where-Object { $_ } | ForEach-Object { $_.Split([char[]]'\/') } | Sort-Object -Unique | Where-Object { (Get-RuledName $_) -cne $_ })
    if ($folders.Count -gt 0) { Write-Warning ('フォルダの名前は変えません（{0} 件）: {1}' -f $folders.Count, (Join-FileName $folders)) }
}
else {
    $left = @(@(@($files | ForEach-Object { $_.Relative }) + @($otherNames)) | Where-Object { (Get-RuledFileName ([System.IO.Path]::GetFileName($_))) -cne [System.IO.Path]::GetFileName($_) })
    if ($left.Count -gt 0 -and ($wantValue -or $wantFormula)) { Write-Warning ('ファイルの名前にも、置換する文字があります（{0} 件）: {1}。名前も置換するときは、-IncludeFileName（画面では「ファイルの名前も置き換える」）を付けてください' -f $left.Count, (Join-FileName $left)) }
}
$leftNames = New-Object System.Collections.Generic.List[string]   # 置換していないシート名・名前の定義
# -Selection のときは、一覧に ○ の箇所があるファイルだけを開く。ファイル名・シート名などを変えるときは、ほかのファイルのリンクも直すので全部開く
$onlyChosen = $null -ne $script:Places -and $script:FileNames.Count -eq 0 -and -not ($IncludeName -and (Test-PlaceChosen -Kind 'シート名', '名前の定義'))
$unopened = 0
$unopenedRows = New-Object System.Collections.Generic.List[object]   # 開いていないファイルの × の箇所（置換した箇所の後に出す）
if ($IncludeName) {
    # ほかのブックからのリンクも直せるように、全部のブックのシート名がどう変わるかを先に調べる（読めないブックは、下で知らせる）
    foreach ($entry in $files) {
        if ($entry.IsWord -or ($onlyChosen -and -not (Test-PlaceChosen $entry.Relative))) { continue }
        try {
            $package = Open-ZipPackage -FilePath $entry.Info.FullName
            try {
                $doc = Read-PartXml -Package $package -PartName (Get-WorkbookPart $package)
                if ($null -eq $doc) { continue }
                Set-PlaceFile $entry.Relative
                if ($SearchResult) { Set-WrittenFile $entry.Info.FullName }
                $change = Get-NameChange $package $doc
                $change.ReadOnly = $entry.Info.IsReadOnly
                $script:Renames[$entry.Info.FullName] = $change
            }
            finally { $package.Zip.Dispose() }
        }
        catch { continue }
    }
}
$leftFormulas = New-Object System.Collections.Generic.List[object]   # 置換していない、数式の中の文字
$leftFormats = New-Object System.Collections.Generic.List[object]    # 置換していない、条件付き書式の条件
$leftNumbers = New-Object System.Collections.Generic.List[object]    # 置換していない、数や日付のセル
$leftGaps = New-Object System.Collections.Generic.List[string]       # 置換していない、途中に改行や空白が入った語
$notMoved = New-Object System.Collections.Generic.List[string]   # 名前を変えられなかったファイル
$keptPlaces = New-Object System.Collections.Generic.List[object]   # -Selection で選んでいないので置換しない箇所
$leftRows = New-Object System.Collections.Generic.List[object]     # -SearchResult で、書いた文に置き換えられない行
$index = 0
$progressWatch = [System.Diagnostics.Stopwatch]::StartNew()   # 進み具合を最後に出してからの時間（表示にも時間がかかるので、0.2 秒おきに出す）
foreach ($entry in $files) {
    $index++
    if ($index -eq 1 -or $progressWatch.ElapsedMilliseconds -ge 200 -or $entry.Info.Length -gt 1MB) {
        Write-Progress -Activity '置換する箇所を探しています' -Status ("{0}/{1}  {2}" -f $index, $files.Count, $entry.Relative) -PercentComplete ([int](100 * $index / $files.Count))
        $progressWatch.Restart()
    }
    if ($onlyChosen -and -not (Test-PlaceChosen $entry.Relative)) {
        # × の箇所は、開かなくても一覧の内容で分かる
        $unopened++
        Set-PlaceFile $entry.Relative
        $kept = New-Object System.Collections.Generic.List[object]
        if ($script:KeptFileNames.ContainsKey($entry.Info.FullName)) { $kept.Add($script:KeptFileNames[$entry.Info.FullName]) }
        Add-KeptPlace $kept
        foreach ($it in $kept) { $keptPlaces.Add([pscustomobject]@{ File = $entry.Relative; Item = $it }); $unopenedRows.Add((& $newResult $entry $it 'そのまま' $it.Keep)) }
        continue
    }
    try {
        if ((Get-FileSignature $entry.Info.FullName) -ne 'Zip') { $results.Add((& $newResult $entry $null 'スキップ' 'パスワードで保護されているか、Excel・Word のファイルではないため読めません')); continue }
        # 読む前の更新日時と大きさ（書き換える直前に、変わっていないかを確かめる）
        $stamp = Get-FileStamp $entry.Info.FullName
        Set-PlaceFile $entry.Relative
        if ($SearchResult) { Set-WrittenFile $entry.Info.FullName }
        if ($entry.IsWord) { $plan = Get-WordReplacePlan $entry.Info.FullName } else { $plan = Get-ReplacePlan $entry.Info.FullName }
        if ($SearchResult) {
            Set-LeftReason $entry.Info.FullName
            foreach ($r in $script:Written[$entry.Info.FullName]) { if ($null -ne $r.New -and $r.Reason) { $leftRows.Add((& $newResult $entry (New-ReplaceItem $r.Location $null $r.Kind $r.Old $r.New $r.Name) 'そのまま' $r.Reason)) } }
        }
        if ($plan.LeftNames) { foreach ($n in $plan.LeftNames) { $leftNames.Add(('{0}（{1}）' -f $n, $entry.Relative)) } }
        foreach ($x in $plan.LeftGaps) { $leftGaps.Add(('「{0}」（{1}）' -f $x, $entry.Relative)) }
        foreach ($x in $plan.LeftFormulas) { $leftFormulas.Add([pscustomobject]@{ Text = ('{0}（{1}）' -f $x.Text, $entry.Relative); Count = $x.Count }) }
        foreach ($x in $plan.LeftNumbers) { $leftNumbers.Add([pscustomobject]@{ Text = ('{0}（{1}）' -f $x.Text, $entry.Relative); Count = $x.Count }) }
        foreach ($x in $plan.LeftFormats) { $leftFormats.Add([pscustomobject]@{ Text = ('{0}（{1}）' -f $x.Text, $entry.Relative); Count = $x.Count }) }
        if ($script:FileNames.ContainsKey($entry.Info.FullName)) { $plan.Items.Insert(0, (New-ReplaceItem '' $null 'ファイル名' $entry.Info.Name $script:FileNames[$entry.Info.FullName])) }
        elseif ($script:KeptFileNames.ContainsKey($entry.Info.FullName)) { $plan.Items.Insert(0, $script:KeptFileNames[$entry.Info.FullName]) }
        Add-KeptPlace $plan.Items
        if ($plan.Items.Count -eq 0) { continue }
        # -Selection で選んでいない箇所（Keep に理由）は、置換しないで記録だけする
        $all = $plan.Items.ToArray()
        if ($null -ne $script:Places) {
            Assert-PlaceCount
            $plan.Items = New-Object System.Collections.Generic.List[object]
            foreach ($it in $all) { if ($it.Keep) { $keptPlaces.Add([pscustomobject]@{ File = $entry.Relative; Item = $it }) } else { $plan.Items.Add($it) } }
            if ($plan.Items.Count -eq 0) { foreach ($it in $all) { $results.Add((& $newResult $entry $it 'そのまま' $it.Keep)) }; continue }
        }
        if ($entry.Info.IsReadOnly) {
            # 確定版などで意図的に読み取り専用にしていることが多いので、書き換えない
            $results.Add((& $newResult $entry $null 'スキップ' ('読み取り専用のファイルです（一致した箇所: {0} か所）' -f $plan.Items.Count)))
            continue
        }
        $plans.Add([pscustomobject]@{ Entry = $entry; Plan = $plan; Stamp = $stamp; All = $all })
    }
    catch {
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        $msg = $ex.Message
        if ($ex -is [System.IO.InvalidDataException]) { $msg = "ファイルが壊れているか、Excel・Word の形式ではありません（$msg）" }
        $results.Add((& $newResult $entry $null '失敗' $msg))
        Write-Warning ("{0}: {1}" -f $entry.Relative, $msg)
        if ($script:FileNames.ContainsKey($entry.Info.FullName)) { $notMoved.Add($entry.Relative) }
    }
}
Write-Progress -Activity '置換する箇所を探しています' -Completed
if ($unopened -gt 0) { Write-Host ('一覧に ○ の箇所が無いファイルは、開いていません（{0} 件）' -f $unopened) }

if ($leftNames.Count -gt 0 -and ($wantValue -or $wantFormula)) { Write-Warning ('シート名・名前の定義にも、置換する文字があります（{0} 件）: {1}。これも置換するときは、-IncludeName（画面では「シートの名前も置き換える」）を付けてください' -f $leftNames.Count, (Join-FileName $leftNames)) }
if ($leftGaps.Count -gt 0) {
    $how = '正規表現（画面では「入れた文字をそのまま置き換える」のチェックを外す）で「{0}」を置換してください（途中の改行や空白は消えます）' -f $gapPatterns[0]
    if ($ListPath) { $how = '置換リストに、「正規表現」の列を ○ にした行（例: {0}）を足してください' -f $gapPatterns[0] }
    Write-Warning ('セルの中で、途中に改行や空白が入った文字は置換していません（{0} 件）: {1}。これも置換するときは、{2}' -f $leftGaps.Count, (Join-FileName $leftGaps), $how)
}
if ($leftNumbers.Count -gt 0) {
    Write-Warning ('数や日付として入力したセルは置換していません（{0} か所）: {1}。文字ではないので、変えるときは Excel で直してください' -f ($leftNumbers | Measure-Object -Property Count -Sum).Sum, (Join-FileName $leftNumbers.Text))
}
if ($leftFormulas.Count -gt 0) {
    Write-Warning ('数式の中に " " で書いた文字は置換していません（{0} か所）: {1}。COUNTIF などの結果が変わることがあります。これも置換するときは、もう一度、-Target Formula（画面では「詳細な設定」の「置き換えるところ」で Formula だけを選ぶ）で実行してください' -f ($leftFormulas | Measure-Object -Property Count -Sum).Sum, (Join-FileName $leftFormulas.Text))
}
if ($leftFormats.Count -gt 0) {
    Write-Warning ('条件付き書式の条件にある文字は置換していません（{0} か所）: {1}。セルの色などが変わることがあるので、Excel の「条件付き書式」の「ルールの管理」で直してください' -f ($leftFormats | Measure-Object -Property Count -Sum).Sum, (Join-FileName $leftFormats.Text))
}

if ($script:FileNames.Count -gt 0) {
    if ($script:WebLinks.Count -gt 0) { $web = @($script:WebLinks | Select-Object -Unique); Write-Warning ('SharePoint などの URL のリンクは直していません。名前を変えるファイルを指していないか確かめてください（{0} 件）: {1}' -f $web.Count, (Join-FileName $web)) }
    if ($script:CodeFiles.Count -gt 0) { Write-Warning ('マクロや外部データの接続（Power Query など）の中にあるファイルの名前は直していません。動くか確かめてください（{0} 件）: {1}' -f $script:CodeFiles.Count, (Join-FileName $script:CodeFiles)) }
}

Write-PlaceNotice $keptPlaces @($results | Where-Object { $_.Result -ne 'そのまま' } | ForEach-Object { $_.File })

if ($SearchResult) {
    Write-WrittenNotice
    # 調べられなかったファイルの行
    $planned = @($files | ForEach-Object { $_.Info.FullName })
    foreach ($full in $script:Written.Keys) {
        if ($planned -contains $full) { continue }
        $lost = [pscustomobject]@{ Relative = $script:Written[$full][0].File; Info = (New-Object System.IO.FileInfo($full)) }
        foreach ($r in $script:Written[$full]) { if ($null -ne $r.New -and $r.Reason) { $leftRows.Add((& $newResult $lost (New-ReplaceItem $r.Location $null $r.Kind $r.Old $r.New $r.Name) 'そのまま' $r.Reason)) } }
    }
}

$total = 0
$references = 0
foreach ($p in $plans) { $total += $p.Plan.Items.Count; if ($p.Plan.References) { $references += $p.Plan.References } }
Write-Host ''
Write-ListNotice
if ($total -eq 0 -and $leftRows.Count -eq 0) {
    Write-Host ("{0} ファイルを調べました。置換する箇所はありません。" -f $files.Count)
    $results
    $unopenedRows
    return
}

# ---- 置換する箇所を見せてから、まとめて確認する
if ($ListPath) { Write-Host ("置換リスト: {0}（{1} 件）" -f $ListPath, $script:Rules.Count) }
Write-Host ("{0} ファイル・{1} か所を置換します。" -f $plans.Count, $total)
$moves = @($plans | Where-Object { $script:FileNames.ContainsKey($_.Entry.Info.FullName) })
if ($moves.Count -gt 0) {
    Write-Host ('次の {0} ファイルは、名前も変えます。SharePoint・Teams・メールなどに貼ったリンクと、ここで指定していないファイルからのリンクは切れることがあります。' -f $moves.Count)
    foreach ($p in @($moves | Select-Object -First 20)) { Write-Host ('  {0} → {1}' -f $p.Entry.Relative, $script:FileNames[$p.Entry.Info.FullName]) }
    if ($moves.Count -gt 20) { Write-Host ('  …ほか {0} ファイル' -f ($moves.Count - 20)) }
}
$shown = $moves.Count
foreach ($p in $plans) {
    foreach ($it in $p.Plan.Items) {
        if ($it.Kind -eq 'ファイル名') { continue }
        if ($shown -ge ($moves.Count + 20)) { break }
        Write-Host ("  {0}  {1}{2}: {3} → {4}" -f $p.Entry.Relative, $(if ($it.Location) { $it.Location + '  ' }), $it.Kind, $it.Before, $it.After)
        $shown++
    }
}
if ($total -gt $shown) { Write-Host ("  …ほか {0} か所" -f ($total - $shown)) }
if ($references -gt 0) { Write-Host ('名前を変えるシートなどを参照している数式・リンク・グラフなども直します（{0} か所）。' -f $references) }

$go = $true
if ($total -gt 0 -and -not $WhatIfPreference -and -not $Force) {
    $go = $PSCmdlet.ShouldContinue(('{0} ファイル・{1} か所を置換します。よろしいですか？' -f $plans.Count, $total), '置換の確認')
}

$newSheets = @{}   # 書き換えたブックのパス → シート名の変わり方（結果のリンク先に使う）
$notWritten = New-Object System.Collections.Generic.List[string]   # シート名を変えられなかったブック
$linksWritten = $false
foreach ($p in $plans) {
    $entry = $p.Entry
    $result = '置換予定'
    $detail = ''
    $newPath = ''      # 名前を変えるファイルの、新しいパス
    $moveError = ''
    if ($script:FileNames.ContainsKey($entry.Info.FullName)) { $newPath = [System.IO.Path]::Combine($entry.Info.DirectoryName, $script:FileNames[$entry.Info.FullName]) }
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
            if ($p.Plan.Changes.Count -gt 0) { Save-ZipPackage -FilePath $entry.Info.FullName -Changes $p.Plan.Changes }
            if ($newPath) {
                try { [System.IO.File]::Move($entry.Info.FullName, $newPath) }
                catch { $moveError = '名前を変えられませんでした: {0}' -f $_.Exception.GetBaseException().Message; Write-Warning ('{0}: {1}' -f $entry.Relative, $moveError) }
            }
            if ($BackupDir) { if ($newPath -and -not $moveError) { Complete-BackupRecord $BackupDir $newPath -Renamed } else { Complete-BackupRecord $BackupDir $entry.Info.FullName } }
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
    if ($p.Plan.Sheets -and $p.Plan.Sheets.Count -gt 0 -and $IncludeName) {
        if ($result -eq '置換') { $newSheets[$(if ($newPath -and -not $moveError) { $newPath } else { $entry.Info.FullName })] = $p.Plan.Sheets } elseif ($result -eq '失敗') { $notWritten.Add($entry.Relative) }
    }
    if ($result -eq '置換' -and @($p.Plan.Items | Where-Object { $_.Kind -eq 'リンク' }).Count -gt 0) { $linksWritten = $true }
    if ($newPath -and ($result -eq '失敗' -or $moveError)) { $notMoved.Add($entry.Relative) }
    foreach ($it in $p.All) {
        if ($it.Keep) {
            $r = & $newResult $entry $it 'そのまま' $it.Keep
            if ($result -eq '置換' -and $newPath -and -not $moveError) { $r.Path = $newPath }
            $results.Add($r)
            continue
        }
        $r = & $newResult $entry $it $result $detail
        if ($it.Kind -eq 'ファイル名' -and $moveError) { $r.Result = '失敗'; $r.Detail = $moveError; $r.Change = $moveError }
        if ($result -eq '置換' -and $newPath -and -not $moveError) { $r.Path = $newPath }
        $results.Add($r)
    }
}
foreach ($r in $unopenedRows) { $results.Add($r) }
foreach ($r in $leftRows) { $results.Add($r) }

if ($notWritten.Count -gt 0 -and $linksWritten) { Write-Warning ('ほかのブックからのリンクは新しいシート名に直しましたが、次のブックのシート名は変えられませんでした。ブックを閉じてから、もう一度実行してください: {0}' -f (Join-FileName $notWritten)) }
if ($notMoved.Count -gt 0 -and $linksWritten) { Write-Warning ('ほかのファイルのリンクは新しいファイル名に直しましたが、次のファイルの名前は変えられませんでした。ファイルを閉じてから、もう一度実行してください: {0}' -f (Join-FileName $notMoved)) }

$results

function Get-ChangedSpans {
    #     置換前・置換後の文（一覧に出す形。改行は ↵）の中で、変わる部分。返り値: Old・New（先頭の位置, 長さ の並び）。
    #     置換の規則をもう一度当てて求め、結果が置換後の文と同じときだけ使う。違うとき（一覧に書いた文への置き換え・リンク・名前の置き換えなど）は、2 つの文を比べて求める
    param([string] $Before, [string] $After)

    $old = New-Object System.Collections.Generic.List[object]
    $new = New-Object System.Collections.Generic.List[object]
    if ($Before -ceq $After) { return @{ Old = $old; New = $new } }
    $text = $Before.Replace('↵', "`n")
    # 変えた部分。O・OL: 置換前の文での位置と長さ、N・NL: いまの文での位置と長さ
    $spans = New-Object System.Collections.Generic.List[object]
    if ($null -eq $script:Written) {
        foreach ($rule in $script:Rules) {
            $found = $rule.Rx.Matches($text)
            if ($found.Count -eq 0) { continue }
            $protected = @()
            if ($rule.Protect) { $protected = @($rule.Protect.Matches($text)) }
            # 後ろから当てると、前の部分の位置が変わらない
            for ($i = $found.Count - 1; $i -ge 0; $i--) {
                $m = $found[$i]
                if ($m.Length -eq 0 -or (Test-ProtectedMatch $rule $protected $m.Index $m.Length)) { continue }
                $to = Get-RuleReplacement $rule $m
                $text = $text.Substring(0, $m.Index) + $to + $text.Substring($m.Index + $m.Length)
                $delta = $to.Length - $m.Length
                # 前の規則で変えた部分と重なれば、1 つの部分にまとめる
                $from = $m.Index; $end = $m.Index + $m.Length
                $shiftFrom = 0; $shiftEnd = 0
                $rest = New-Object System.Collections.Generic.List[object]
                foreach ($s in $spans) {
                    $gap = $s.OL - $s.NL
                    if ($s.N + $s.NL -le $m.Index) { $shiftFrom += $gap; $shiftEnd += $gap; $rest.Add($s) }
                    elseif ($s.N -ge $m.Index + $m.Length) { $s.N += $delta; $rest.Add($s) }
                    else {
                        $shiftEnd += $gap
                        $from = [math]::Min($from, $s.N); $end = [math]::Max($end, $s.N + $s.NL)
                    }
                }
                $rest.Add(@{ O = $from + $shiftFrom; OL = $end + $shiftEnd - $from - $shiftFrom; N = $from; NL = $end + $delta - $from })
                $spans = $rest
            }
        }
    }
    if ($spans.Count -gt 0 -and $text -ceq $After.Replace('↵', "`n")) {
        foreach ($s in $spans) { $old.Add(@($s.O, $s.OL)); $new.Add(@($s.N, $s.NL)) }
        return @{ Old = $old; New = $new }
    }
    $shift = 0
    foreach ($e in ([WrittenText]::new($Before, $After, $false)).Matches($Before)) {
        $o = $e.Index; $ol = $e.Length; $to = $e.New.Replace("`n", '↵'); $n = $e.Index + $shift; $nl = $to.Length
        $shift += $nl - $ol
        # 足しただけの部分は、足した文字だけを強調する
        if ($to.StartsWith($e.Value, [System.StringComparison]::Ordinal)) { $n += $ol; $nl -= $ol; $ol = 0 }
        elseif ($to.EndsWith($e.Value, [System.StringComparison]::Ordinal)) { $nl -= $ol; $ol = 0 }
        $old.Add(@($o, $ol)); $new.Add(@($n, $nl))
    }
    return @{ Old = $old; New = $new }
}

function Add-ChangeMark {
    #     置換前・置換後の文の、変わる部分に強調の印（Add-HitMark）を付ける。返り値: @(置換前, 置換後)
    param([string] $Before, [string] $After)

    # 規則が 1 つなら（ほとんどがこの形）、同じ正規表現の置き換えだけで印を付けられる。置換後の文と同じになるときだけ使う
    if ($null -eq $script:Written -and $script:Rules.Count -eq 1 -and -not $script:Rules[0].Parts -and -not $script:Rules[0].Case -and $Before -cne $After) {
        $rule = $script:Rules[0]
        $text = $Before.Replace('↵', "`n")
        if (-not ($rule.Protect -and $rule.Protect.IsMatch($text))) {
            $from = [string][char]0xFDD2; $end = [string][char]0xFDD3
            $to = $rule.To
            if ($rule.Literal) { $to = $to.Replace('$', '$$') }
            $new = $rule.Rx.Replace($text, $from + $to + $end)
            if ($new.Replace($from, '').Replace($end, '') -ceq $After.Replace('↵', "`n")) { return @($rule.Rx.Replace($text, $from + '$0' + $end).Replace("`n", '↵'), $new.Replace("`n", '↵')) }
        }
    }
    $spans = Get-ChangedSpans $Before $After
    return @((Add-HitMark $Before $spans.Old), (Add-HitMark $After $spans.New))
}

function Get-ReplaceCondition {
    #     結果の「条件」のシートに書く、置換の条件（New-ConditionSheet の Items）
    param([string] $Counts)

    $use = { param([bool] $On) if ($On) { '対象にした' } else { '対象にしていない' } }
    $how = '本番'
    if ($WhatIfPreference) { $how = '試しに実行（ファイルは書き換えていない）' } elseif (-not $go) { $how = '確認で取りやめた（ファイルは書き換えていない）' }
    $items = [ordered]@{ '実行のしかた' = $how; '結果' = $Counts; '調べたファイル' = '{0} 件' -f $files.Count }
    if ($SearchResult) {
        # 一覧から直すツール（表記ゆれ・重複した ID）から呼ばれたときは、一時的に作った一覧ではなく、使う人が選んだ一覧を書く
        if ($script:WrittenFrom['元にした一覧']) { $items['元にした一覧'] = $script:WrittenFrom['元にした一覧'] }
        else { $items['書いた検索の結果'] = $SearchResult; $items['検索で探した文字'] = $script:WrittenFrom['探した文字'] }
    }
    else {
        $items['置換リスト'] = $ListPath
        $items['置き換える文字'] = @(foreach ($rule in $script:Rules) {
                $text = '「{0}」→「{1}」' -f $rule.Find, $rule.To
                if (-not $rule.To) { $text = '「{0}」を消す' -f $rule.Find }
                if ($ListPath -and -not $rule.Literal) { $text += '（正規表現）' }
                $text
            })
        $items['置き換える箇所を選んだ一覧'] = $Selection
        $items['対象の場所'] = $targets.ToArray()
        if ($inFolder) { $items['中のフォルダ'] = & $use (-not $NoRecurse) }
        if (-not $ListPath) { $items['探し方'] = $(if ($SimpleMatch) { '入れた文字をそのまま探した' } else { '正規表現で探した' }) }
        $items['大文字と小文字'] = $(if ($PreserveCase) { '区別せずに探し、元の文字に合わせた' } elseif ($CaseSensitive) { '区別した' } else { '区別していない' })
        $items['Word の文書'] = & $use $IncludeWord
        $items['シートの名前'] = & $use $IncludeName
        $items['ファイルの名前'] = & $use $IncludeFileName
        $kinds = [ordered]@{ Value = 'セルの文字'; Formula = '数式'; Comment = 'コメント'; Shape = '図形やグラフの文字'; HeaderFooter = 'ヘッダーとフッター'; Validation = '入力規則' }
        $items['置き換えるところ'] = @($kinds.Keys | Where-Object { $Target -contains $_ } | ForEach-Object { $kinds[$_] }) -join '、'
        $items['対象のシートの名前'] = $SheetNamePattern
        $items['除いたシートの名前'] = $SheetNameExclude
        $items['非表示のシート'] = & $use (-not $SkipHiddenSheets)
    }
    if ($BackupDir -and @($results | Where-Object { $_.Result -eq '置換' }).Count -gt 0) { $items['書き換える前のファイル'] = $BackupDir }
    return $items
}

$counts = @($results | Group-InOrder Result | ForEach-Object { '{0} {1}' -f $_.Name, $_.Count }) -join ' / '
if ($OutXlsx) {
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($r in $results) {
        # 置換前・置換後の、変わる文字を赤い太字にする
        $marked = Add-ChangeMark $r.Before $r.After
        # 「置換する」の列は、× にしてから -Selection に指定すると、その箇所を残せる（Read-PlaceList）
        $choice = '○'
        if (-not $r.Kind) { $choice = '' } elseif (@('リンク', 'プロパティ') -contains $r.Kind) { $choice = '自動' } elseif ($r.Result -eq 'そのまま') { $choice = '×' }
        $row = @{ Values = @($choice, $r.File, $r.Location, $r.Kind, $r.Result, @{ Marked = $marked[0] }, @{ Marked = $marked[1] }, $r.Detail) }
        if ($r.Sheet -or $r.Kind -eq 'ファイル名') {
            $loc = ''
            $sheet = $r.Sheet
            if ($newSheets.ContainsKey($r.Path) -and $newSheets[$r.Path].ContainsKey($sheet)) { $sheet = $newSheets[$r.Path][$sheet] }
            if ($r.Cell -and -not (Test-WordPath $r.Path)) { $loc = "'{0}'!{1}" -f $sheet.Replace("'", "''"), $r.Cell }
            # ファイル名の行は場所が無いので、ファイルの列に付ける
            $row.Link = @{ Column = $(if ($r.Location) { 2 } else { 1 }); Path = $r.Path; Location = $loc }
        }
        $rows.Add($row)
    }
    $columns = @(@{ Header = '置換する'; Width = 10; Choices = @('○', '×') }, @{ Header = 'ファイル'; Width = 36 }, @{ Header = '場所'; Width = 20 }, @{ Header = '種類'; Width = 9 }, @{ Header = '結果'; Width = 9 },
        @{ Header = '置換前'; Width = 45 }, @{ Header = '置換後'; Width = 45 }, @{ Header = '詳細'; Width = 30 })
    if ($SearchResult) {
        # 置き換える箇所は検索の結果で選ぶので、「置換する」の列は付けない
        $columns = $columns[1..7]
        foreach ($row in $rows) { $row.Values = $row.Values[1..7]; if ($row.Link) { $row.Link.Column-- } }
    }
    try {
        Export-Workbook -FilePath $OutXlsx -Sheets @(@{ Name = '置換結果'; Columns = $columns; Rows = $rows }, (New-ConditionSheet (Get-ReplaceCondition $counts)))
    }
    catch {
        Write-Warning ("結果を保存できませんでした（同名のファイルを Excel で開いていませんか）: {0} : {1}" -f $OutXlsx, $_.Exception.Message)
        $OutXlsx = $null
    }
}

Write-Host ''
Write-Host ("{0} ファイルを調べました: {1}" -f $files.Count, $counts)
if ($BackupDir -and @($results | Where-Object Result -eq '置換').Count -gt 0) { Write-Host "置換前のファイル: $BackupDir" }
if ($renamed.Count -gt 0) { Write-Host ('  前に残したファイルと名前が同じため、上書きせずに番号を付けて残したもの: {0}' -f ($renamed -join '、')) }
if ($OutXlsx) {
    Write-Host "結果を保存しました: $OutXlsx"
    if ($WhatIfPreference -and -not $SearchResult) { Write-Host '  置換したくない箇所があれば、この Excel の「置換する」を × にして保存し、-Selection（画面では「置き換える箇所を選んだ一覧」）に指定してください' }
}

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
# .PARAMETER SearchResult
#     Search-Excel.ps1 -OutXlsx で作った検索の結果の Excel。「置換後」の列に、変えたい行だけ、変えた後の文（「内容」の全体）を書いて保存したもの。
#     書いた行だけを、書いたとおりの文に置き換えます。場所ごとに違う文にできます。空欄の行は変えません。
#     対象のファイルは一覧の「フルパス」で決まるので、-Path・-Pattern・-Target などは指定しません。検索した後に変わった箇所は、置き換えずに知らせます。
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
# .PARAMETER PreserveCase
#     置換後の文字を、元の文字の大文字・小文字に合わせます。ORDER を SALES に置換すると、order は sales に、Order は Sales になります。
#     ORDER_NO のように続いた語は、語ごとに合わせます（Order_No → Sales_No）。置換リスト（-ListPath）では、すべての行に効きます。
#     大文字・小文字だけを変える置換（WEB → Web）と、\L・\U を書いた置換は、書いたとおりにします。-CaseSensitive とは同時に指定できません。
#
# .PARAMETER Target
#     置換する対象。Value（セルの文字列）/ Formula（数式）/ Comment（コメント）
#     / Shape（図形・テキストボックスの文字と、グラフのタイトルなどに書き込んだ文字・SmartArt の文字）/ HeaderFooter（ヘッダー・フッター）/ Validation（入力規則のリストとメッセージ）。
#     既定は Formula 以外のすべて。数式を置換すると、開いたときに再計算されるようにします。
#     共有数式（コピーした数式）は、写しのセルもそれぞれの位置の数式で置換します。一部のセルだけが変わるときは、
#     各セルに数式を書いて共有をやめます。入力規則のうち、ほかのシートの範囲を参照するリストや条件の数式は
#     Formula を指定したときに置換します。数式の中のシート名・名前の定義は、-IncludeName で実際の名前を変えるときだけ一緒に変えます
#     （置換した後の名前のシートがブックにあるときは、参照先を変える置換とみなして変えます）。ヘッダー・フッターの書式（フォントなど）とページ番号などの項目はそのままです。
#     図形・グラフ・SmartArt は、改行をまたぐ文字も置換します（「受注↵管理」の「受注管理」を「販売管理」にすると「販売↵管理」）。
#
# .PARAMETER IncludeWord
#     Word の文書（.docx / .docm）も置換します。Target の Value は本文・表・脚注、HeaderFooter はヘッダー・フッター、
#     Comment はコメント、Shape はテキストボックス・グラフ・SmartArt です。-SheetNamePattern と -SheetNameExclude は、本文・ヘッダーなどの部分の名前で見ます。
#     付けないときは、置換していない Word の文書の名前を知らせます。古い形式（.doc）は置換できないので、あれば名前を知らせます。
#
# .PARAMETER IncludeName
#     シート名と名前の定義も置換します。変えた名前を参照している数式・リンク・グラフ・入力規則・条件付き書式・印刷範囲・図形・フォーム・
#     ピボットテーブルの元の表も直します（置換の対象にしないシートの中も）。一緒に指定したブックや、すでにシート名を変えたブックへのリンクと参照も直します（Word からのリンクは、-IncludeWord を付けたとき）。
#     シート名にできない名前（31 文字を超える・使えない文字が入る・ほかのシートと同じになる）と、構成を保護したブックのシート名は変えずに知らせます。
#     INDIRECT などでシート名を文字から組み立てる数式と、マクロの中の名前は直せないので、あれば知らせます。
#     付けないときは、置換する文字のあるシート名・名前の定義を知らせます。
#
# .PARAMETER IncludeFileName
#     ファイルの名前（拡張子を除く）も置換します。一緒に指定したファイルの中の、そのファイルへのリンク（ハイパーリンク・図形のリンク・
#     ほかのブックへの参照・HYPERLINK や INDIRECT の数式・Word のフィールド）も直します。前に名前を変えたファイルへの、古い名前のままのリンクも直します。
#     SharePoint・Teams・メールなどに貼ったリンクと、指定していないファイルからのリンクは直せないので、切れることがあります。
#     使えない文字が入る・同じ名前のファイルがある・読み取り専用のファイルなどは、名前を変えずに知らせます。フォルダの名前と、
#     中の文字を置換しないファイル（.xls・PowerPoint・PDF など）の名前は変えません。
#     -BackupDir を付けておくと、Restore-ExcelBackup.ps1 で中身と一緒に名前も戻せます。
#     付けないときは、置換する文字のあるファイルの名前を知らせます。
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
# .PARAMETER Selection
#     置換する箇所を選んだ Excel ファイル。-WhatIf -OutXlsx で作った一覧の「置換する」の列を、置換したくない行だけ × にして保存し、閉じてから指定します。
#     ○ の行の箇所だけを置換します。×・空欄の行、消した行、一覧に無い箇所（一覧を作った後に増えたものなど）は置換しません。
#     一覧に ○ の箇所が無いファイルは開きません。ファイル名・シート名を変えるときは、リンクも直すので全部開きます。
#     ほかの指定（置換前・置換後の文字、フォルダなど）は、一覧を作ったときと同じにしてください。選べるのはセルや図形ごとです（1 つのセルの中の一部だけは選べません）。
#     種類が「リンク」「プロパティ」の行（自動）は、ファイル名・シート名などに合わせて直すので、選べません。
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
#     置換した（する）箇所の一覧を、該当セルへのリンク付きで xlsx に保存します。変わる文字は、「置換前」「置換後」の列で赤い太字になります。「置換する」の列を × にすると、-Selection でその箇所を残せます。
#
# .EXAMPLE
#     # Word の文書も一緒に置換する
#     .\Replace-Excel.ps1 '受注管理システム' '販売管理システム' D:\設計書 -SimpleMatch -IncludeWord -BackupDir D:\置換前
#
# .EXAMPLE
#     # シート名と名前の定義も置換する（参照している数式やリンクも直す）
#     .\Replace-Excel.ps1 '受注' '販売' D:\設計書 -SimpleMatch -IncludeName -BackupDir D:\置換前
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
#     # 置換したくない箇所を残す: 一覧を作り、「置換する」を × にして保存してから、同じ指定に -Selection を付ける
#     .\Replace-Excel.ps1 '受注' '販売' D:\設計書 -SimpleMatch -WhatIf -OutXlsx D:\置換する箇所.xlsx
#     .\Replace-Excel.ps1 '受注' '販売' D:\設計書 -SimpleMatch -Selection D:\置換する箇所.xlsx -BackupDir D:\置換前
#
# .EXAMPLE
#     # 場所ごとに違う文にする: 検索の結果の「置換後」に、変えたい行だけ書いて保存してから、-SearchResult に指定する
#     .\Search-Excel.ps1 '得意先' D:\設計書 -IncludeWord -OutXlsx D:\検索結果.xlsx
#     .\Replace-Excel.ps1 -SearchResult D:\検索結果.xlsx -BackupDir D:\置換前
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
#     # ORDER → SALES、order → sales、Order → Sales をまとめて置換する
#     .\Replace-Excel.ps1 'ORDER' 'SALES' D:\設計書 -SimpleMatch -PreserveCase -WhatIf
#
# .EXAMPLE
#     # ORDER_ID・T_ORDER のような語を小文字にする（\U$0 なら大文字）
#     .\Replace-Excel.ps1 '[A-Z][A-Z0-9]*_[A-Z0-9_]+' '\L$0' D:\設計書 -WhatIf
#
# .NOTES
#     要件: PowerShell 5.1 以降。.xlsx / .xlsm（.xltx / .xltm）が対象で、.xls / .xlsb は置換できません。
#     数値・日付のセルと、テーブル・ピボットテーブルの名前は置換しません。改行をまたぐ文字を置換するのは、図形・グラフ・SmartArt だけです（セルでは改行も含めて指定してください）。
#     同じフォルダに ExcelTools.psm1 が必要です。
