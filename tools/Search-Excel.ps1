[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string] $Pattern,

    [Parameter(Position = 1)]
    [string[]] $Path = @('.'),

    [switch] $SimpleMatch,
    [switch] $CaseSensitive,
    [switch] $IgnoreWidth,

    [ValidateSet('Value', 'Formula', 'Comment', 'Shape', 'SheetName', 'HeaderFooter', 'DefinedName', 'Validation')]
    [string[]] $Target = @('Value', 'Formula', 'Comment', 'Shape', 'SheetName', 'HeaderFooter', 'DefinedName', 'Validation'),

    [switch] $FillMerged,

    [switch] $NoRecurse,
    [switch] $SkipHiddenSheets,

    [switch] $IncludeWord,

    [string] $SheetNamePattern,
    [string] $SheetNameExclude,

    [switch] $NoExcel,

    [switch] $Open,

    [string] $OutCsv,

    [string] $OutXlsx,

    [string[]] $Extensions = @('.xlsx', '.xlsm', '.xltx', '.xltm', '.xls', '.xlsb')
)

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.Xml
Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking

# ---- Excel 定数（COM の列挙体を PowerShell から参照しないで済むよう定義） ----
$xlSheetVisible    = -1
$xlRangeValueDefault = 10
$msoGroup          = 6
$msoTrue           = -1
$msoAutomationSecurityForceDisable = 3

$toolPath  = $PSCommandPath
$invariant = [System.Globalization.CultureInfo]::InvariantCulture
$nfkc      = [System.Text.NormalizationForm]::FormKC

# 組み込みの表示形式のうち日付・時刻のもの（27〜36, 50〜58 は日本語ロケールの和暦・年月日）。46 は経過時間の [h]:mm:ss
$builtinDateFormatIds = @(14..22) + @(27..36) + @(45, 47) + @(50..58)

$wantValue     = $Target -contains 'Value'
$wantFormula   = $Target -contains 'Formula'
$wantComment   = $Target -contains 'Comment'
$wantShape     = $Target -contains 'Shape'
$wantSheetName = $Target -contains 'SheetName'
$wantHeaderFooter = $Target -contains 'HeaderFooter'
$wantDefinedName  = $Target -contains 'DefinedName'
$wantValidation   = $Target -contains 'Validation'

# ---------------------------------------------------------------- 検索条件

$regexOptions = [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
if (-not $CaseSensitive) {
    $regexOptions = $regexOptions -bor [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
}

$patternText = $Pattern
if ($SimpleMatch) {
    if ($IgnoreWidth) { $patternText = $patternText.Normalize($nfkc) }
    $patternText = [regex]::Escape($patternText)
}

try {
    $rx = New-Object System.Text.RegularExpressions.Regex($patternText, $regexOptions)
}
catch {
    throw "検索パターンが正規表現として不正です: $Pattern （文字列として探すなら -SimpleMatch を付けてください） 詳細: $($_.Exception.InnerException.Message)"
}

foreach ($p in @($SheetNamePattern, $SheetNameExclude)) {
    if ($p) {
        try { [void][regex]::new($p) }
        catch { throw "シート名の正規表現が不正です: $p 詳細: $($_.Exception.InnerException.Message)" }
    }
}

# 出力先は PowerShell のカレントからの相対パスとして解決する（.NET のカレントとは異なるため）
if ($OutXlsx) {
    $OutXlsx = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutXlsx)
    if ([System.IO.Path]::GetExtension($OutXlsx) -ne '.xlsx') {
        throw "-OutXlsx の拡張子は .xlsx にしてください: $OutXlsx"
    }
}

if ($Open -and -not (Get-Command Out-GridView -ErrorAction SilentlyContinue)) {
    throw 'この環境では Out-GridView が使えないため、-Open は利用できません（Windows で実行してください）。'
}

# 見つかった 1 件。セルの数だけ作るので、[pscustomobject] と型名の付け足し（遅い）ではなくクラスにする
class SearchExcelHit : System.ICloneable {
    [string] $File
    [string] $Location
    [string] $Sheet
    [string] $Cell
    [string] $Kind
    [string] $Text
    [string] $Name
    [string] $Path
    # 値が数のセル（日付・時刻の書式のものを除く）か。表示・CSV・xlsx には出さない（工数実績の WBS 番号 1.10 が 1.1 の数になったかを見分けるため）
    hidden [bool] $Number

    SearchExcelHit([string] $file, [string] $location, [string] $sheet, [string] $cell, [string] $kind, [string] $text, [string] $name, [string] $path) {
        $this.File = $file; $this.Location = $location; $this.Sheet = $sheet; $this.Cell = $cell
        $this.Kind = $kind; $this.Text = $text; $this.Name = $name; $this.Path = $path
    }

    # 読み取り結果の使い回し（PSObject.Copy）で、写しを作れるようにする
    [object] Clone() {
        $copy = [SearchExcelHit]::new($this.File, $this.Location, $this.Sheet, $this.Cell, $this.Kind, $this.Text, $this.Name, $this.Path)
        $copy.Number = $this.Number
        return $copy
    }
}

Update-TypeData -TypeName 'SearchExcelHit' -DefaultDisplayPropertySet File, Location, Kind, Text -Force -WhatIf:$false

# ---------------------------------------------------------------- ヘルパー

function Test-TextMatch {
    param([string] $Text)

    if ([string]::IsNullOrEmpty($Text)) { return $false }
    if ($IgnoreWidth) { $Text = $Text.Normalize($nfkc) }
    return $rx.IsMatch($Text)
}

function Test-ShapeTextMatch {
    #     図形・テキストボックスの文字は、枠に収めるための改行で語が分かれることが多い（「受注↵一覧」など）。
    #     そのままの文字に加え、改行を除いてつないだ文字でも一致を見る（結果の文字は改行のまま）。
    #     セルの文字は改行が項目の区切りのことが多いので、つながない
    param([string] $Text)

    if (Test-TextMatch $Text) { return $true }
    if ([string]::IsNullOrEmpty($Text) -or $Text.IndexOfAny([char[]]"`r`n") -lt 0) { return $false }
    return Test-TextMatch ($Text -replace '[\r\n]', '')
}

function Test-SheetNameMatch {
    #     シート名が -SheetNamePattern / -SheetNameExclude の条件を満たすか判定する。
    #     いずれも .NET 正規表現、大文字小文字は区別しない。
    param([string] $Name)

    if ($SheetNamePattern -and -not [regex]::IsMatch($Name, $SheetNamePattern, 'IgnoreCase')) { return $false }
    if ($SheetNameExclude -and [regex]::IsMatch($Name, $SheetNameExclude, 'IgnoreCase')) { return $false }
    return $true
}



function ConvertFrom-OoxmlEscape {
    # OOXML の文字列に含まれる _xHHHH_ 形式のエスケープ（改行の _x000D_ など）を戻す
    param([string] $Text)

    if ($Text.IndexOf('_x') -lt 0) { return $Text }
    return [regex]::Replace($Text, '_x([0-9A-Fa-f]{4})_', {
        param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16)
    })
}

function ConvertTo-OneLine {
    param([string] $Text)

    if ($null -eq $Text) { return '' }
    return $Text.Replace("`r`n", '↵').Replace("`n", '↵').Replace("`r", '↵')
}

function Format-ExcelNumber {
    param([double] $Number)
    return $Number.ToString('G15', $invariant)
}

function Format-ExcelDate {
    #     シリアル値を日付文字列にする。整数部が 0 なら時刻のみ（1904 年からの日付のブックでも同じ）、小数部が 0 なら日付のみ。
    param([double] $Serial, [bool] $Date1904)

    try {
        if ($Date1904) {
            $dt = (New-Object DateTime 1904, 1, 1).AddDays($Serial)
        }
        else {
            # Excel は 1900/2/29 を実在扱いするため、それより前は 1 日ずれる
            if ($Serial -lt 61 -and $Serial -ge 1) { $Serial += 1 }
            $dt = [DateTime]::FromOADate($Serial)
        }
        # 浮動小数点の誤差で 12:59:59.999 のようになるのを防ぐため秒に丸める
        $dt = New-Object DateTime ([long]([math]::Round($dt.Ticks / 1e7)) * 10000000L)

        if ([math]::Floor($Serial) -eq 0) { return $dt.ToString('HH:mm:ss', $invariant) }
        if ($dt.TimeOfDay.Ticks -eq 0) { return $dt.ToString('yyyy/MM/dd', $invariant) }
        return $dt.ToString('yyyy/MM/dd HH:mm:ss', $invariant)
    }
    catch {
        return (Format-ExcelNumber $Serial)
    }
}

function ConvertFrom-IsoDate {
    #     日付のセル（t="d"）の値（ISO 8601 の 2026-10-01T09:30:00・2026-10-01、時刻だけの 09:30:00）を、ブックの日付の方式のシリアル値にする。
    #     読めなければ $null
    param([string] $Value, [bool] $Date1904)

    $styles = [System.Globalization.DateTimeStyles]::RoundtripKind -bor [System.Globalization.DateTimeStyles]::NoCurrentDateDefault
    $dt = [DateTime]::MinValue
    if (-not [DateTime]::TryParse($Value, $invariant, $styles, [ref]$dt)) { return $null }
    # 時刻だけの値（日付は 0001/01/01 になる）は、整数部が 0 のシリアル値にする
    if ($dt.Date -eq [DateTime]::MinValue) { return $dt.TimeOfDay.TotalDays }
    if ($Date1904) { return ($dt - (New-Object DateTime 1904, 1, 1)).TotalDays }
    # Excel は 1900/2/29 を実在扱いするため、それより前の日付のシリアル値は 1 小さい（Format-ExcelDate の逆）
    $serial = $dt.ToOADate()
    if ($serial -ge 1 -and $serial -lt 61) { $serial -= 1 }
    return $serial
}

function Format-ExcelElapsed {
    #     シリアル値を、経過時間の表示形式（[h]:mm・[h]:mm:ss・[mm]:ss など）で Excel が表示する形にする（7:30・31:15。秒に丸める）。
    #     [h]・[m]・[s] は 24 時間・60 分を超えても数え、括弧の無い h・m・s は 1 日・1 時間・1 分の中の時・分・秒。
    #     "..." と \x の文字はそのまま書き、ほかの [...]（色など）と _x・*x は書かない
    param([double] $Serial, [string] $Code)

    $seconds = [long][math]::Round([math]::Abs($Serial) * 86400)
    $sb = New-Object System.Text.StringBuilder
    if ($Serial -lt 0 -and $seconds -gt 0) { [void]$sb.Append('-') }
    foreach ($m in [regex]::Matches($Code.Split(';')[0], '"[^"]*"|\\.|[_*].|\[[^\]]*\]|h+|m+|s+|.', 'IgnoreCase')) {
        $t = $m.Value
        $unit = [regex]::Match($t, '^(\[)?(h+|m+|s+)\]?$', 'IgnoreCase')
        if ($unit.Success) {
            $letters = $unit.Groups[2].Value
            switch ($letters.Substring(0, 1).ToLowerInvariant()) {
                'h' { $n = [math]::Floor($seconds / 3600); $within = 24 }
                'm' { $n = [math]::Floor($seconds / 60); $within = 60 }
                default { $n = $seconds; $within = 60 }
            }
            if (-not $unit.Groups[1].Success) { $n = $n % $within }
            [void]$sb.Append(([long]$n).ToString('D' + $letters.Length, $invariant))
        }
        elseif ($t.StartsWith('"')) { [void]$sb.Append($t.Substring(1, $t.Length - 2)) }
        elseif ($t.StartsWith('\')) { [void]$sb.Append($t.Substring(1)) }
        elseif (-not ($t.StartsWith('[') -or $t.StartsWith('_') -or $t.StartsWith('*'))) { [void]$sb.Append($t) }
    }
    return $sb.ToString()
}

function Test-DateFormatCode {
    #     ユーザー定義の表示形式が日付・時刻か判定する。
    #     文字列リテラル（"..."）・エスケープ（\x）・[色] や [$-411] などの [...]・General（日本語の G/標準）を除いてから
    #     y/m/d/h/s、日本語の曜日の a（aaa）、元号の g（ggge）、和暦の年の e が残っていれば日付とみなす。経過時間 [h]:mm は日付扱いしない。
    param([string] $Code)

    if ([string]::IsNullOrEmpty($Code)) { return $false }
    if ($Code -match '\[(h+|m+|s+)\]') { return $false }

    $s = $Code.Split(';')[0]
    $s = [regex]::Replace($s, '"[^"]*"', '')
    $s = [regex]::Replace($s, '\\.', '')
    $s = [regex]::Replace($s, '[_*].', '')
    $s = [regex]::Replace($s, '\[[^\]]*\]', '')
    $s = [regex]::Replace($s, 'General|G/標準', '', 'IgnoreCase')
    $s = [regex]::Replace($s, '[Ee][+-]', '')
    return ($s -match '[yYmMdDhHsSaAgGeE]')
}

# ---------------------------------------------------------------- xlsx（Open XML）の読み取り








function Read-RichText {
    #     XmlReader が <si> / <is> / <text> の開始位置にあるとき、その中の文字列を連結して返す。
    #     ふりがな（<rPh>）は本文ではないので除外する。終了時、リーダーは終了タグの上にある。
    param([System.Xml.XmlReader] $Reader)

    if ($Reader.IsEmptyElement) { return '' }

    $sb    = New-Object System.Text.StringBuilder
    $depth = $Reader.Depth
    $inPhonetic = $false
    $advance = $true
    while ($true) {
        if ($advance -and -not $Reader.Read()) { break }
        $advance = $true

        if ($Reader.NodeType -eq [System.Xml.XmlNodeType]::Element) {
            if ($Reader.LocalName -eq 'rPh' -and -not $Reader.IsEmptyElement) { $inPhonetic = $true }
            elseif ($Reader.LocalName -eq 't') {
                $t = $Reader.ReadElementContentAsString()
                if (-not $inPhonetic) { [void]$sb.Append($t) }
                $advance = $false
            }
        }
        elseif ($Reader.NodeType -eq [System.Xml.XmlNodeType]::EndElement) {
            if ($Reader.Depth -eq $depth) { break }
            if ($Reader.LocalName -eq 'rPh') { $inPhonetic = $false }
        }
    }
    return (ConvertFrom-OoxmlEscape $sb.ToString())
}

function Select-SharedStrings {
    #     共有文字列テーブルから、一致するかもしれない文字列（語を含むもの・文字が分かれて入っているもの）だけを抜き出す。
    #     戻り値: @{ Xml（抜き出した文字列だけのテーブル）; Ids（それぞれの元の番号）; Count（元の文字列の数） }。
    #     抜き出しに向かないもの（決まった文字の無い正規表現・候補が多い・よくある書き方でない）は $null（全部読む）
    param($Package, [string] $PartName)

    if (-not $sharedPick) { return $null }
    $xml = Read-PartText -Package $Package -PartName $PartName
    if ($null -eq $xml) { return $null }
    $script:SharedText = $xml
    $first = $xml.IndexOf('<si', [System.StringComparison]::Ordinal)
    if ($first -lt 0) { return $null }
    $found = $sharedPick.Matches($xml, $first)
    if ($found.Count -gt $maxPicked) { return $null }
    # 途中で切れている・壊れているテーブルを見逃さないよう、全体を読み飛ばして確かめる（壊れていれば、全部読むほうでエラーにする）
    $check = [System.Xml.XmlReader]::Create([System.IO.StringReader]::new($xml), $sheetXmlSettings)
    try { [void]$check.MoveToContent(); $check.Skip(); while ($check.Read()) { } }
    catch [System.Xml.XmlException] { return $null }
    finally { $check.Dispose() }

    $picked = [System.Text.StringBuilder]::new($xml.Substring(0, $first))
    $ids    = New-Object System.Collections.Generic.List[int]
    $id     = -1       # いま見ている文字列の番号
    $at     = $first   # ここまでは数えた
    $lastStart = -1
    foreach ($m in $found) {
        $start = $xml.LastIndexOf('<si', $m.Index, [System.StringComparison]::Ordinal)
        if ($start -lt $first) { $start = $first }
        if ($start -eq $lastStart) { continue }
        $end = $xml.IndexOf('</si>', $start, [System.StringComparison]::Ordinal)
        if ($end -lt 0 -or $xml.IndexOf('<si', $start + 1, $end - $start - 1, [System.StringComparison]::Ordinal) -ge 0) { return $null }
        $id += $sharedItem.Matches($xml.Substring($at, $start + 4 - $at)).Count
        $at = $start + 4
        $lastStart = $start
        [void]$picked.Append($xml.Substring($start, $end + 5 - $start))   # Append($xml, 位置, 長さ) は、PowerShell が全体を char[] に写すので遅い
        $ids.Add($id)
    }
    $count = $id + 1 + $sharedItem.Matches($xml.Substring($at)).Count
    return @{ Xml = $picked.Append('</sst>').ToString(); Ids = $ids; Count = $count }
}

function Read-SharedStrings {
    #     共有文字列テーブルを読み、文字列の配列と「検索に一致するか」の配列を返す。
    #     同じ文字列を参照するセルが多いので、一致判定はここで 1 回だけ行う。
    #     一致しないと先に分かる文字列は読まない（Strings は空のまま、Hits は $false）。
    param($Package, [string] $PartName)

    $strings = New-Object System.Collections.Generic.List[string]
    $hits    = New-Object System.Collections.Generic.List[bool]
    $oneLine = New-Object System.Collections.Generic.List[string]   # 結果に出す形（改行を ↵ にしたもの）

    if ($PartName) {
        $pick = Select-SharedStrings -Package $Package -PartName $PartName
        if ($pick) { $reader = [System.Xml.XmlReader]::Create([System.IO.StringReader]::new($pick.Xml), $sheetXmlSettings) }
        else { $reader = New-PartXmlReader -Package $Package -PartName $PartName }
        if ($null -ne $reader) {
            # 文字列の数が多いブックもあるため、Read-RichText を呼ばずにここで直接読む
            $sb = New-Object System.Text.StringBuilder
            $normalize  = [bool]$IgnoreWidth
            $inPhonetic = $false
            $advance    = $true
            $elementType = [System.Xml.XmlNodeType]::Element
            $endType     = [System.Xml.XmlNodeType]::EndElement
            try {
                while ($true) {
                    if ($advance -and -not $reader.Read()) { break }
                    $advance = $true

                    $nodeType = $reader.NodeType
                    if ($nodeType -eq $elementType) {
                        $name = $reader.LocalName
                        if ($name -eq 't') {
                            $t = $reader.ReadElementContentAsString()
                            if (-not $inPhonetic) { [void]$sb.Append($t) }
                            $advance = $false
                        }
                        elseif ($name -eq 'si') {
                            [void]$sb.Clear()
                            if ($reader.IsEmptyElement) { $strings.Add(''); $hits.Add($false); $oneLine.Add('') }
                        }
                        elseif ($name -eq 'rPh' -and -not $reader.IsEmptyElement) { $inPhonetic = $true }
                    }
                    elseif ($nodeType -eq $endType) {
                        $name = $reader.LocalName
                        if ($name -eq 'si') {
                            $s = $sb.ToString()
                            if ($s.IndexOf('_x') -ge 0) { $s = ConvertFrom-OoxmlEscape $s }
                            $strings.Add($s)
                            $probe = $s
                            if ($normalize) { $probe = $probe.Normalize($nfkc) }
                            $hits.Add($rx.IsMatch($probe))
                            if ($s.IndexOf([char]10) -ge 0 -or $s.IndexOf([char]13) -ge 0) { $oneLine.Add((ConvertTo-OneLine $s)) } else { $oneLine.Add($s) }
                        }
                        elseif ($name -eq 'rPh') { $inPhonetic = $false }
                    }
                }
            }
            finally { $reader.Dispose() }
        }
        if ($pick) {
            # 抜き出した文字列を、元の番号のところに置く
            $allStrings = [string[]]::new($pick.Count); $allHits = [bool[]]::new($pick.Count); $allOneLine = [string[]]::new($pick.Count)
            for ($i = 0; $i -lt $pick.Ids.Count; $i++) {
                $id = $pick.Ids[$i]
                $allStrings[$id] = $strings[$i]; $allHits[$id] = $hits[$i]; $allOneLine[$id] = $oneLine[$i]
            }
            $strings = [System.Collections.Generic.List[string]]::new($allStrings)
            $hits    = [System.Collections.Generic.List[bool]]::new($allHits)
            $oneLine = [System.Collections.Generic.List[string]]::new($allOneLine)
        }
    }

    return [pscustomobject]@{ Strings = $strings; Hits = $hits; OneLine = $oneLine; HitIds = $null; DropNumbers = $false; Filters = @{} }
}

function Read-DateStyles {
    #     styles.xml の cellXfs を読み、スタイル番号ごとに、日付・時刻の書式なら $true、経過時間の書式（[h]:mm など）なら書式の文字、
    #     ほかは $false を返す
    param($Package, [string] $PartName)

    $result = New-Object System.Collections.Generic.List[object]
    if (-not $PartName) { return ,$result }

    $doc = Read-PartXml -Package $Package -PartName $PartName
    if ($null -eq $doc) { return ,$result }

    $customDate = @{}
    foreach ($nf in $doc.SelectNodes("/*/*[local-name()='numFmts']/*[local-name()='numFmt']")) {
        $code = $nf.GetAttribute('formatCode')
        if ($code -match '\[(h+|m+|s+)\]') { $customDate[[int]$nf.GetAttribute('numFmtId')] = $code }
        else { $customDate[[int]$nf.GetAttribute('numFmtId')] = Test-DateFormatCode $code }
    }

    foreach ($xf in $doc.SelectNodes("/*/*[local-name()='cellXfs']/*[local-name()='xf']")) {
        $id = 0
        [void][int]::TryParse($xf.GetAttribute('numFmtId'), [ref]$id)
        if ($customDate.ContainsKey($id)) { $result.Add($customDate[$id]) }
        elseif ($id -eq 46) { $result.Add('[h]:mm:ss') }
        else { $result.Add($builtinDateFormatIds -contains $id) }
    }
    return ,$result
}

function New-Hit {
    param([string] $Kind, [string] $Sheet, [string] $Cell, [string] $Text, [string] $Name)

    # セルの数だけ呼ばれるので、-f や関数の呼び出しを避ける（改行が無ければ ConvertTo-OneLine と同じ）
    $location = $Sheet
    if ($Cell) { $location = $Sheet + '!' + $Cell }
    if ($Text.IndexOf([char]10) -ge 0 -or $Text.IndexOf([char]13) -ge 0) { $Text = ConvertTo-OneLine $Text }

    return [SearchExcelHit]::new($script:CurrentFile, $location, $Sheet, $Cell, $Kind, $Text, $Name, $script:CurrentPath)
}

# ---- 一致しないセルを先に除く（速くするため） ----
#     セルを 1 つずつ見る処理は遅いので、一致しないと分かっているセルを、シートの XML の文字から正規表現でまとめて除いてから見る。
#     除くのは、決まった書き方（<c r="A1" s="3" t="s"><v>12</v></c> など）で、一致しないと言い切れるセルだけ。
#     ほかの書き方のセルは残し、今までどおり 1 つずつ見る（除けなくても、遅くなるだけで結果は変わらない）。

function Get-LiteralWords {
    #     一致する文字に、必ずどれか 1 つは入る語。受注番号|受注日 → その 2 つ、ORDER_[A-Z]+ → ORDER_。\d{4} のように決まった文字の無い正規表現なら空
    if ($SimpleMatch) {
        if ($IgnoreWidth) { return @($Pattern.Normalize($nfkc)) }
        return @($Pattern)
    }
    return @(Get-RegexRequiredWord $Pattern)
}

function Read-PartText {
    #     シートと共有文字列の XML を文字で読む。先に除く処理に向かないもの（大きすぎる・UTF-8 でない・CDATA やコメントがある・
    #     r="A1" から始まらないセルや行がある）は $null を返し、少しずつ読むほうに任せる
    param($Package, [string] $PartName)

    $entry = Get-PackageEntry -Package $Package -PartName $PartName
    if ($null -eq $entry -or $entry.Length -gt 64MB) { return $null }
    $sr = [System.IO.StreamReader]::new($entry.Open(), [System.Text.UTF8Encoding]::new($false, $true), $false)
    try { $xml = $sr.ReadToEnd() }
    catch [System.Text.DecoderFallbackException] { return $null }
    finally { $sr.Dispose() }
    if ($xml.Length -gt 0 -and $xml[0] -eq [char]0xFEFF) { $xml = $xml.Substring(1) }

    $declared = [regex]::Match($xml.Substring(0, [math]::Min(200, $xml.Length)), '^<\?xml[^>]*\sencoding\s*=\s*["'']([^"'']+)')
    if ($declared.Success -and $declared.Groups[1].Value -ne 'utf-8') { return $null }
    if ($xml.IndexOf([char]0) -ge 0 -or $xml.IndexOf('<!', [System.StringComparison]::Ordinal) -ge 0 -or $irregularCell.IsMatch($xml)) { return $null }
    return $xml
}

function Get-CellFilter {
    #     除くセルの正規表現。空のセルと、一致しない共有文字列のセル（$Shared.HitIds が $null なら残す）、
    #     数のセル（$Shared.DropNumbers が $true のとき）、文字・数式のセル（-Text のとき）
    param($Shared, [bool] $Text)

    # 番号の入らないものはどのブックでも同じなので使い回し、入るものはブックの中で使い回す
    $ids = $Shared.HitIds
    $filters = $Shared.Filters
    if (-not $ids) { $filters = $cellFilters }
    $key = '{0}/{1}/{2}' -f ($null -ne $ids), $Shared.DropNumbers, $Text
    if ($filters.ContainsKey($key)) { return $filters[$key] }

    $num   = '-?[0-9]{1,20}(?:\.[0-9]{1,20})?(?:E-[0-9]{1,3})?'
    $forms = @('(?: t="[A-Za-z]+")?(?: ?/>|></c>)')
    if ($null -ne $ids) {
        $other = ''
        if ($ids) { $other = '(?!(?:' + $ids + ')<)' }
        $forms += ' t="s"><v>' + $other + '(?:0|[1-9][0-9]*)</v></c>'
    }
    if ($Shared.DropNumbers) { $forms += '(?: t="n")?><v>' + $num + '</v></c>' }
    if ($Text) {
        $forms += '(?: t="(?:n|str|e)")?><f>[^<&]*</f>(?:<v>[^<&]*</v>|<v ?/>)?</c>'
        $forms += ' t="(?:str|e)"><v>[^<&]*</v></c>'
        $forms += ' t="inlineStr">(?:<is>(?:<t(?: xml:space="preserve")?>[^<&]*</t>|<t ?/>)</is>)?</c>'
    }
    $source = '<c r="[A-Z]+[0-9]+"(?: s="[0-9]+")?(?:' + ($forms -join '|') + ')'
    $options = [System.Text.RegularExpressions.RegexOptions]::None
    if (-not $ids) { $options = [System.Text.RegularExpressions.RegexOptions]::Compiled }   # 作るのに時間がかかるので、使い回すものだけ
    $filters[$key] = [regex]::new($source, $options)
    return $filters[$key]
}

function Remove-UnmatchedCells {
    #     シートの XML から、一致しないと分かっているセルと、セルの無くなった行を除く
    param([string] $Xml, $Shared)

    $textOk = $false
    if ($literalText -and $Shared.DropNumbers -and $Xml.IndexOf('_x', [System.StringComparison]::Ordinal) -lt 0) {
        # シートの XML のどこにも語が無ければ、文字・数式のセルも一致しない
        $probe = $Xml
        if ($IgnoreWidth) { $probe = $probe.Normalize($nfkc) }
        $textOk = -not $literalRx.IsMatch($probe)
    }
    $filter = Get-CellFilter -Shared $Shared -Text $textOk
    return $emptyRow.Replace($filter.Replace($Xml, ''), '')
}

function Search-WorksheetCells {
    #     ワークシートの XML を先頭から順に読み、セルの値・数式を検索する。
    #     一致しないセルを先に除けるシートは除いてから、除けないシート（巨大なシートなど）はそのまま、XmlReader で逐次処理する。
    param($Package, [string] $PartName, [string] $SheetName, $Shared, $DateStyles, [bool] $Date1904)

    $xml = Read-PartText -Package $Package -PartName $PartName
    if ($null -ne $xml) {
        $xml = Remove-UnmatchedCells -Xml $xml -Shared $Shared
        $reader = [System.Xml.XmlReader]::Create([System.IO.StringReader]::new($xml), $sheetXmlSettings)
    }
    else { $reader = New-PartXmlReader -Package $Package -PartName $PartName }
    if ($null -eq $reader) { return }

    $sstStrings = $Shared.Strings
    $sstHits    = $Shared.Hits
    $sstOneLine = $Shared.OneLine
    $file       = $script:CurrentFile
    $path       = $script:CurrentPath
    $elementType = [System.Xml.XmlNodeType]::Element      # 節ごとに型を引かないよう、変数に入れておく
    $endType     = [System.Xml.XmlNodeType]::EndElement
    $dateCount  = $DateStyles.Count
    $normalize  = [bool]$IgnoreWidth
    $numStyle   = [System.Globalization.NumberStyles]::Float
    $num        = 0.0
    $idx        = 0
    # 共有数式の番号 → @(先頭のセルの数式, 行, 列)
    $sharedFormulas = @{}
    # -FillMerged: 値のヒットのセル → 文字と、結合したセルの範囲（mergeCells はセルの後ろにあるので、シートを読み終えてから返す）
    $fill = $FillMerged -and $wantValue
    $filled = @{}
    $filledNumbers = @{}   # そのうち値が数のセル
    $merges = New-Object System.Collections.Generic.List[string]

    # セルごとの処理は回数が多いため、関数呼び出しを避けて直接書いている

    try {
        $row = 0; $col = 0
        $lastRef = $null
        $advance = $true
        $inCell  = $false
        $ref = $null; $type = $null; $style = 0
        $value = $null; $formula = $null; $inline = $null

        while ($true) {
            if ($advance -and -not $reader.Read()) { break }
            $advance = $true

            $nodeType = $reader.NodeType
            if ($nodeType -eq $elementType) {
                $name = $reader.LocalName

                if ($name -eq 'c') {
                    $ref = $reader.GetAttribute('r')
                    if ($ref) {
                        $lastRef = $ref
                    }
                    else {
                        # r 属性を省略するツールで作られたファイル向けに位置を数える
                        if ($lastRef) { $col = Get-ColumnIndex $lastRef; $lastRef = $null }
                        $col++
                        $ref = (ConvertTo-ColumnName $col) + $row
                    }
                    if ($reader.IsEmptyElement) { continue }

                    $type  = $reader.GetAttribute('t')
                    $s     = $reader.GetAttribute('s')
                    $style = 0
                    if ($s) { [void][int]::TryParse($s, [ref]$style) }
                    $value = $null; $formula = $null; $inline = $null
                    $inCell = $true
                }
                elseif ($name -eq 'row') {
                    $r = $reader.GetAttribute('r')
                    if ($r) { $row = [int]$r } else { $row++ }
                    $col = 0; $lastRef = $null
                }
                elseif ($inCell) {
                    if ($name -eq 'v') {
                        $value = $reader.ReadElementContentAsString()
                        $advance = $false
                    }
                    elseif ($name -eq 'f') {
                        $ft = $reader.GetAttribute('t')
                        $si = $reader.GetAttribute('si')
                        $formula = $reader.ReadElementContentAsString()
                        $advance = $false
                        # 共有数式（Excel が数式をコピーしたときの保存形式）の写しのセルは、先頭のセルの数式を位置に合わせてずらして求める
                        if ($wantFormula -and $ft -eq 'shared' -and $si) {
                            $fc = Get-ColumnIndex $ref
                            if ($formula) { $sharedFormulas[$si] = @($formula, $row, $fc) }
                            elseif ($sharedFormulas.ContainsKey($si)) {
                                $master = $sharedFormulas[$si]
                                $formula = Move-FormulaReference $master[0] ($row - $master[1]) ($fc - $master[2])
                            }
                        }
                    }
                    elseif ($name -eq 'is') {
                        $inline = Read-RichText -Reader $reader
                    }
                }
                elseif ($skipElements.Contains($name) -and -not ($fill -and $name -eq 'mergeCells')) {
                    # 検索しない要素（列幅・結合など）は、中身ごと読み飛ばす
                    $reader.Skip()
                    $advance = $false
                }
                elseif ($wantHeaderFooter -and $headerElements.Contains($name)) {
                    $label = Get-HeaderFooterName $name
                    $raw = $reader.ReadElementContentAsString()
                    $advance = $false
                    foreach ($sec in (Get-HeaderFooterSections (Split-HeaderFooterText $raw))) {
                        if (Test-TextMatch $sec.Text) { New-Hit -Kind 'ヘッダー・フッター' -Sheet $SheetName -Cell $null -Text $sec.Text -Name ('{0}（{1}）' -f $label, $sec.Section) }
                    }
                }
                elseif ($wantValidation -and $name -eq 'dataValidation') {
                    # 入力規則（拡張部分の x14:dataValidation も）。小さい要素なので、この要素だけ XML の文書として読む
                    $sub = $reader.ReadSubtree()
                    $dv = New-Object System.Xml.XmlDocument
                    try { $dv.Load($sub) } finally { $sub.Dispose() }
                    $range = Get-ValidationRange $dv.DocumentElement
                    $first = ($range -split '[\s:]')[0]
                    foreach ($v in (Get-ValidationTexts $dv.DocumentElement)) {
                        if (Test-TextMatch $v.Text) { New-Hit -Kind '入力規則' -Sheet $SheetName -Cell $first -Text $v.Text -Name ('{0}（{1}）' -f $v.Name, $range) }
                    }
                }
                elseif ($fill -and $name -eq 'mergeCell') { $merges.Add($reader.GetAttribute('ref')) }
            }
            elseif ($nodeType -eq $endType -and $inCell -and $reader.LocalName -eq 'c') {
                $inCell = $false

                if ($wantFormula -and $formula) {
                    $f = '=' + $formula
                    $probe = $f
                    if ($normalize) { $probe = $probe.Normalize($nfkc) }
                    if ($rx.IsMatch($probe)) {
                        if ($f.IndexOf([char]10) -ge 0 -or $f.IndexOf([char]13) -ge 0) { $f = ConvertTo-OneLine $f }
                        [SearchExcelHit]::new($file, $SheetName + '!' + $ref, $SheetName, $ref, '数式', $f, '', $path)
                    }
                }

                if ($wantValue) {
                    $text = $null
                    $isNumber = $false
                    if ($type -eq 's') {
                        if ([int]::TryParse($value, [ref]$idx) -and $idx -ge 0 -and $idx -lt $sstStrings.Count) {
                            # 回数が多いので New-Hit を呼ばずに作る（共有文字列は読むときに 1 行にしてある）
                            if ($sstHits[$idx]) {
                                if ($fill) { $filled[$ref] = $sstOneLine[$idx] }
                                [SearchExcelHit]::new($file, $SheetName + '!' + $ref, $SheetName, $ref, '値', $sstOneLine[$idx], '', $path)
                            }
                        }
                        continue
                    }
                    elseif ($type -eq 'inlineStr') { $text = $inline }
                    elseif ($type -eq 'b') { if ($value -eq '1') { $text = 'TRUE' } elseif ($null -ne $value) { $text = 'FALSE' } }
                    elseif ($type -eq 'str' -or $type -eq 'e') { $text = ConvertFrom-OoxmlEscape $value }
                    elseif ($type -eq 'd') {
                        # 日付のセル（値は ISO 8601 の文字）は、シリアル値にして日付の表示形式のセルと同じ形にする
                        $serial = ConvertFrom-IsoDate $value $Date1904
                        if ($null -ne $serial) { $text = Format-ExcelDate -Serial $serial -Date1904 $Date1904 } else { $text = ConvertFrom-OoxmlEscape $value }
                    }
                    elseif ($value) {
                        if ([double]::TryParse($value, $numStyle, $invariant, [ref]$num)) {
                            if ($style -lt $dateCount -and $DateStyles[$style]) {
                                # 経過時間の書式（[h]:mm など）は、書式の文字が入っている
                                if ($DateStyles[$style] -is [string]) { $text = Format-ExcelElapsed -Serial $num -Code $DateStyles[$style] }
                                else { $text = Format-ExcelDate -Serial $num -Date1904 $Date1904 }
                            }
                            else { $text = $num.ToString('G15', $invariant); $isNumber = $true }
                        }
                        else { $text = $value }
                    }

                    if ($text) {
                        $probe = $text
                        if ($normalize) { $probe = $probe.Normalize($nfkc) }
                        if ($rx.IsMatch($probe)) {
                            if ($text.IndexOf([char]10) -ge 0 -or $text.IndexOf([char]13) -ge 0) { $text = ConvertTo-OneLine $text }
                            if ($fill) { $filled[$ref] = $text; if ($isNumber) { $filledNumbers[$ref] = $true } }
                            $hit = [SearchExcelHit]::new($file, $SheetName + '!' + $ref, $SheetName, $ref, '値', $text, '', $path)
                            $hit.Number = $isNumber
                            $hit
                        }
                    }
                }
            }
        }
    }
    finally {
        $reader.Dispose()
    }

    # -FillMerged: 結合したセルの左上の値を、範囲の最初の列の下の行のセルにも返す（縦に結合した値を、一覧の表の各行の値として読むため）。
    # 設計書は見出しの右のセルを値として読むので、右の列には返さない。値のあるセルはそのまま
    foreach ($m in $merges) {
        $g = [regex]::Match([string]$m, '^([A-Z]+)(\d+):[A-Z]+(\d+)$')
        if (-not $g.Success) { continue }
        $topLeft = $g.Groups[1].Value + $g.Groups[2].Value
        if (-not $filled.ContainsKey($topLeft)) { continue }
        for ($r = [int]$g.Groups[2].Value + 1; $r -le [int]$g.Groups[3].Value; $r++) {
            $cell = $g.Groups[1].Value + $r
            if (-not $filled.ContainsKey($cell)) {
                $hit = [SearchExcelHit]::new($file, $SheetName + '!' + $cell, $SheetName, $cell, '値', $filled[$topLeft], '', $path)
                $hit.Number = $filledNumbers.ContainsKey($topLeft)
                $hit
            }
        }
    }
}

function Search-SheetComments {
    #     メモ（従来のコメント）とスレッド形式のコメントを検索する。
    #     スレッド形式のコメントには互換用のメモも付くため、同じセルのメモは重複として除く。
    param($Package, $Rels, [string] $SheetName)

    $threadedCells = @{}

    foreach ($rel in @($Rels | Where-Object { $_.Kind -eq 'threadedComment' })) {
        $doc = Read-PartXml -Package $Package -PartName $rel.Target -KeepSpace
        if ($null -eq $doc) { continue }
        foreach ($tc in $doc.SelectNodes("//*[local-name()='threadedComment']")) {
            $cell = $tc.GetAttribute('ref')
            $threadedCells[$cell] = $true
            $textNode = $tc.SelectSingleNode("*[local-name()='text']")
            if ($null -eq $textNode) { continue }
            $text = ConvertFrom-OoxmlEscape $textNode.InnerText
            if (Test-TextMatch $text) { New-Hit -Kind 'コメント' -Sheet $SheetName -Cell $cell -Text $text }
        }
    }

    foreach ($rel in @($Rels | Where-Object { $_.Kind -eq 'comments' })) {
        $doc = Read-PartXml -Package $Package -PartName $rel.Target -KeepSpace
        if ($null -eq $doc) { continue }

        $authors = @($doc.SelectNodes("//*[local-name()='authors']/*[local-name()='author']") | ForEach-Object { $_.InnerText })
        foreach ($c in $doc.SelectNodes("//*[local-name()='commentList']/*[local-name()='comment']")) {
            $cell = $c.GetAttribute('ref')
            if ($threadedCells.ContainsKey($cell)) { continue }

            $sb = New-Object System.Text.StringBuilder
            foreach ($t in $c.SelectNodes(".//*[local-name()='t'][not(ancestor::*[local-name()='rPh'])]")) {
                [void]$sb.Append($t.InnerText)
            }
            $text = ConvertFrom-OoxmlEscape $sb.ToString()

            $author = $null
            $aid = 0
            if ([int]::TryParse($c.GetAttribute('authorId'), [ref]$aid) -and $aid -lt $authors.Count) { $author = $authors[$aid] }

            if (Test-TextMatch $text) { New-Hit -Kind 'コメント' -Sheet $SheetName -Cell $cell -Text $text -Name $author }
        }
    }
}

function Search-SheetShapes {
    #     描画パーツ（drawingN.xml）の図形・テキストボックスと、グラフ・SmartArt の文字を検索する。
    #     グラフ・SmartArt は 1 つを 1 件にし、文字は要素（タイトル・軸ラベル・ノードなど）ごとに改行でつなぐ（一致は要素ごとに見る）。
    #     セル番地は図形の左上が乗っているセル（グラフシートなど位置がセルにないものは空）。
    param($Package, $Rels, [string] $SheetName)

    foreach ($rel in @($Rels | Where-Object { $_.Kind -eq 'drawing' })) {
        $doc = Read-PartXml -Package $Package -PartName $rel.Target -KeepSpace
        if ($null -eq $doc) { continue }
        $drawingRels = $null

        foreach ($node in $doc.SelectNodes("//*[local-name()='sp' or local-name()='graphicFrame']")) {
            # 互換用の代替表示（mc:Fallback）は同じ図形の重複（新しい種類のグラフでは「このグラフは利用できません」の図形）なので除く
            if ($null -ne $node.SelectSingleNode("ancestor::*[local-name()='Fallback']")) { continue }

            if ($node.LocalName -eq 'sp') {
                $body = $node.SelectSingleNode("*[local-name()='txBody']")
                if ($null -eq $body) { continue }
                $text = Get-TextBodyText $body
                if (-not $text.Trim([char[]]" `t`r`n") -or -not (Test-ShapeTextMatch $text)) { continue }   # 空白だけの図形は出さない
                $nv = $node.SelectSingleNode("*[local-name()='nvSpPr']/*[local-name()='cNvPr']")
            }
            else {
                if ($null -eq $drawingRels) { $drawingRels = Get-PartRelationships -Package $Package -PartName $rel.Target }
                $texts = Get-GraphicFrameTexts -Package $Package -Frame $node -DrawingRels $drawingRels
                if (@($texts | Where-Object { Test-ShapeTextMatch $_ }).Count -eq 0) { continue }
                $text = $texts -join "`n"
                $nv = $node.SelectSingleNode("*[local-name()='nvGraphicFramePr']/*[local-name()='cNvPr']")
            }

            $shapeName = $null
            if ($null -ne $nv) { $shapeName = $nv.GetAttribute('name') }

            $cell = $null
            $from = $node.SelectSingleNode("ancestor::*[local-name()='twoCellAnchor' or local-name()='oneCellAnchor'][1]/*[local-name()='from']")
            if ($null -ne $from) {
                $c = $from.SelectSingleNode("*[local-name()='col']")
                $r = $from.SelectSingleNode("*[local-name()='row']")
                if ($null -ne $c -and $null -ne $r) {
                    $cell = (ConvertTo-ColumnName ([int]$c.InnerText + 1)) + ([int]$r.InnerText + 1)
                }
            }

            New-Hit -Kind '図形' -Sheet $SheetName -Cell $cell -Text $text -Name $shapeName
        }
    }
}

function Search-DefinedNames {
    #     名前の定義（名前の管理）の名前と参照範囲・数式を検索する。
    #     Excel が内部で使う非表示の名前（フィルターの範囲など）は除く。印刷範囲などは Print_Area のように表示する。
    #     シートに限った名前はそのシート、ブック全体の名前はシートなしにする（-SheetNamePattern を指定したときは対象外）
    param([System.Xml.XmlDocument] $WorkbookXml)

    $sheets = @($WorkbookXml.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']"))
    foreach ($dn in $WorkbookXml.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']")) {
        if (@('1', 'true') -contains $dn.GetAttribute('hidden')) { continue }
        $scope = ''
        $id = 0
        if ([int]::TryParse($dn.GetAttribute('localSheetId'), [ref]$id) -and $id -ge 0 -and $id -lt $sheets.Count) {
            $scope = $sheets[$id].GetAttribute('name')
            $state = $sheets[$id].GetAttribute('state')
            if ($SkipHiddenSheets -and ($state -eq 'hidden' -or $state -eq 'veryHidden')) { continue }
        }
        if (-not (Test-SheetNameMatch $scope)) { continue }
        $name = $dn.GetAttribute('name') -replace '^_xlnm\.', ''
        $text = '=' + $dn.InnerText
        if ((Test-TextMatch $name) -or (Test-TextMatch $text)) {
            # 場所は Excel の書き方（シートに限った名前は シート名!名前）にする
            $hit = New-Hit -Kind '名前の定義' -Sheet $scope -Cell $null -Text $text -Name $name
            $hit.Location = $name
            if ($scope) { $hit.Location = '{0}!{1}' -f $scope, $name }
            $hit
        }
    }
}

function Search-OpenXmlWorkbook {
    param([string] $FilePath)

    $pkg = Open-ZipPackage -FilePath $FilePath
    try {
        # ブック本体の場所はルートのリレーションから求める（通常は xl/workbook.xml）
        $wbPart = 'xl/workbook.xml'
        foreach ($rel in (Get-PartRelationships -Package $pkg -PartName '')) {
            if ($rel.Kind -eq 'officeDocument') { $wbPart = $rel.Target; break }
        }

        $wbDoc = Read-PartXml -Package $pkg -PartName $wbPart
        if ($null -eq $wbDoc) {
            throw 'Excel ブックではありません（workbook.xml が見つかりません）'
        }

        $date1904 = $false
        $wbPr = $wbDoc.SelectSingleNode("//*[local-name()='workbookPr']")
        if ($null -ne $wbPr) { $date1904 = @('1', 'true') -contains $wbPr.GetAttribute('date1904') }

        $wbRels = Get-PartRelationships -Package $pkg -PartName $wbPart
        $relById = @{}
        $sstPart = $null; $stylesPart = $null
        foreach ($rel in $wbRels) {
            $relById[$rel.Id] = $rel
            if ($rel.Kind -eq 'sharedStrings') { $sstPart = $rel.Target }
            elseif ($rel.Kind -eq 'styles') { $stylesPart = $rel.Target }
        }

        $shared = $null
        $dateStyles = $null
        if ($wantValue) {
            $script:SharedText = ''   # 共有文字列の XML（Select-SharedStrings で読んだもの）
            $shared     = Read-SharedStrings -Package $pkg -PartName $sstPart
            $dateStyles = Read-DateStyles -Package $pkg -PartName $stylesPart
            if ($gapRx) {
                $sheetParts = @()
                if (-not $sstPart) { $sheetParts = @($wbRels | Where-Object { $_.Kind -eq 'worksheet' } | ForEach-Object { $_.Target }) }
                $script:GapTexts = @(Find-GapText $pkg $sstPart $sheetParts $gapRx $script:SharedText)
            }
        }
        else {
            $shared = [pscustomobject]@{ Strings = @(); Hits = @(); OneLine = @(); HitIds = ''; DropNumbers = $true; Filters = @{} }
            $dateStyles = @()
        }
        # 先に除いてよいセル（Remove-UnmatchedCells）。経過時間の書式に文字があると（[h]"時間" など）、数のセルにも文字が出るので、数のセルは残す
        if ($wantValue) {
            $shared.DropNumbers = $literalNumber -and @($dateStyles | Where-Object { $_ -is [string] -and $_ -notmatch '^[\[\]hms:.0;@ ]*$' }).Count -eq 0
            $ids = New-Object System.Collections.Generic.List[string]
            $at = $shared.Hits.IndexOf($true)
            while ($at -ge 0 -and $ids.Count -le $maxSharedIds) { $ids.Add([string]$at); $at = $shared.Hits.IndexOf($true, $at + 1) }
            if ($ids.Count -le $maxSharedIds) { $shared.HitIds = $ids -join '|' }
        }

        foreach ($sheet in $wbDoc.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
            $sheetName = $sheet.GetAttribute('name')
            $state     = $sheet.GetAttribute('state')

            if ($SkipHiddenSheets -and ($state -eq 'hidden' -or $state -eq 'veryHidden')) { continue }
            if (-not (Test-SheetNameMatch $sheetName)) { continue }

            if ($wantSheetName -and (Test-TextMatch $sheetName)) {
                New-Hit -Kind 'シート名' -Sheet $sheetName -Cell $null -Text $sheetName
            }

            $rel = $relById[(Get-RelationshipIdAttribute $sheet)]
            if ($null -eq $rel) { continue }
            # グラフシートは、グラフとグラフに置いた図形の文字だけを見る
            if ($rel.Kind -eq 'chartsheet') {
                if ($wantShape) { Search-SheetShapes -Package $pkg -Rels (Get-PartRelationships -Package $pkg -PartName $rel.Target) -SheetName $sheetName }
                continue
            }
            # ダイアログシートなどセルを持たないシートは中身を見ない（マクロシートのリレーションの種類は xlMacrosheet・xlIntlMacrosheet）
            if ($rel.Kind -ne 'worksheet' -and $rel.Kind -notmatch 'macrosheet') { continue }

            if ($wantValue -or $wantFormula -or $wantHeaderFooter -or $wantValidation) {
                Search-WorksheetCells -Package $pkg -PartName $rel.Target -SheetName $sheetName `
                    -Shared $shared -DateStyles $dateStyles -Date1904 $date1904
            }

            if ($wantComment -or $wantShape) {
                $sheetRels = Get-PartRelationships -Package $pkg -PartName $rel.Target
                if ($sheetRels.Count -gt 0) {
                    if ($wantComment) { Search-SheetComments -Package $pkg -Rels $sheetRels -SheetName $sheetName }
                    if ($wantShape)   { Search-SheetShapes -Package $pkg -Rels $sheetRels -SheetName $sheetName }
                }
            }
        }

        if ($wantDefinedName) { Search-DefinedNames -WorkbookXml $wbDoc }
    }
    finally {
        $pkg.Zip.Dispose()
    }
}

# ---------------------------------------------------------------- Word（.docx / .docm）の読み取り

function Search-WordDocument {
    #     Word の本文の段落と表の行・テキストボックス・グラフ・SmartArt・ヘッダー・フッター・脚注・コメントを検索する（読み方は ExcelTools.psm1 の Get-WordBlocks）。
    #     シートの列は部分（本文・ヘッダー・フッター・脚注・文末脚注）、セルの列は「段落 n」「表 n の m 行目」。
    #     表は行ごとに 1 件にし、内容はセルを「 | 」でつなぐ（セルをまたいで一致させない）
    param([string] $FilePath)

    $pkg = Open-ZipPackage -FilePath $FilePath
    try {
        $parts = Get-WordParts $pkg
        $nsm = New-WordNamespaceManager $parts[0].Doc
        $wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

        $commentAt = @{}   # コメントの番号 → 本文の場所
        foreach ($part in $parts) {
            $kind = '段落'; $want = $wantValue
            if ($part.Name -eq 'ヘッダー' -or $part.Name -eq 'フッター') { $kind = 'ヘッダー・フッター'; $want = $wantHeaderFooter }
            if (-not (Test-SheetNameMatch $part.Name)) { continue }
            foreach ($b in (Get-WordBlocks $part.Doc $nsm)) {
                if ($part.Name -eq '本文') {
                    foreach ($c in $b.Node.SelectNodes('.//w:commentRangeStart | .//w:commentReference', $nsm)) { $id = $c.GetAttribute('id', $wordNs); if (-not $commentAt.ContainsKey($id)) { $commentAt[$id] = $b.Cell } }
                }
                if (-not $want) { continue }
                if ($b.Kind -eq '表') {
                    if (@($b.Cells | Where-Object { Test-TextMatch $_ }).Count -gt 0) { New-Hit -Kind '表' -Sheet $part.Name -Cell $b.Cell -Text $b.Text }
                }
                elseif (Test-TextMatch $b.Text) { New-Hit -Kind $kind -Sheet $part.Name -Cell $b.Cell -Text $b.Text }
            }
            if ($wantShape -and ($part.Name -eq '本文' -or $want)) {
                foreach ($box in (Get-WordTextBoxes $part.Doc $nsm)) {
                    if (Test-ShapeTextMatch $box.Text) { New-Hit -Kind '図形' -Sheet $part.Name -Cell $box.Name -Text $box.Text -Name $box.Name }
                }
                $rels = $null
                foreach ($g in (Get-WordGraphics $part.Doc)) {
                    if ($null -eq $rels) { $rels = Get-PartRelationships -Package $pkg -PartName $part.Part }
                    $texts = Get-GraphicFrameTexts -Package $pkg -Frame $g.Node -DrawingRels $rels -Shown
                    if (@($texts | Where-Object { Test-ShapeTextMatch $_ }).Count -gt 0) { New-Hit -Kind '図形' -Sheet $part.Name -Cell $g.Name -Text ($texts -join "`n") -Name $g.Name }
                }
            }
        }

        if ($wantComment -and (Test-SheetNameMatch '本文')) {
            foreach ($cm in (Read-WordComments $pkg)) {
                if (Test-TextMatch $cm.Text) { New-Hit -Kind 'コメント' -Sheet '本文' -Cell ([string]$commentAt[$cm.Id]) -Text $cm.Text -Name $cm.Author }
            }
        }
    }
    finally {
        $pkg.Zip.Dispose()
    }
}

function Test-WordFile {
    param([string] $FilePath)
    return @('.docx', '.docm') -contains [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
}

# ---------------------------------------------------------------- xls / xlsb（Excel COM）の読み取り

$script:Excel      = $null
$script:ExcelPids  = @()
$script:ExcelError = $null

function Get-ExcelApplication {
    #     .xls / .xlsb を最初に見つけた時点で Excel を起動する（xlsx だけなら起動しない）
    if ($null -ne $script:Excel) { return $script:Excel }
    if ($script:ExcelError) { throw $script:ExcelError }

    $before = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    try {
        $xl = New-Object -ComObject Excel.Application
    }
    catch {
        $script:ExcelError = "Excel を起動できないため、.xls / .xlsb を読めません。詳細: $($_.Exception.Message)"
        throw $script:ExcelError
    }
    $after = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $script:ExcelPids = @($after | Where-Object { $before -notcontains $_ })

    $xl.Visible          = $false
    $xl.DisplayAlerts    = $false
    $xl.AskToUpdateLinks = $false
    $xl.EnableEvents     = $false
    $xl.ScreenUpdating   = $false
    try { $xl.AutomationSecurity = $msoAutomationSecurityForceDisable }
    catch { Write-Warning ("AutomationSecurity を設定できませんでした（マクロが無効化されません）: {0}" -f $_.Exception.Message) }

    $script:Excel = $xl
    return $xl
}

function Close-ExcelApplication {
    if ($null -ne $script:Excel) {
        try { $script:Excel.Quit() } catch { }
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:Excel) } catch { }
        $script:Excel = $null
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }

    # Quit しても残ることがあるため、自分が起動したプロセスだけ確実に落とす
    foreach ($procId in $script:ExcelPids) {
        if (Get-Process -Id $procId -ErrorAction SilentlyContinue) {
            Start-Sleep -Seconds 2
            if (Get-Process -Id $procId -ErrorAction SilentlyContinue) {
                Write-Verbose "残存した Excel プロセスを終了します (PID: $procId)"
                Stop-Process -Id $procId -Force -ErrorAction SilentlyContinue
            }
        }
    }
    $script:ExcelPids = @()
}

function Format-ComValue {
    param($Value)

    if ($null -eq $Value) { return $null }
    if ($Value -is [DateTime]) {
        if ($Value.Date -eq (New-Object DateTime 1899, 12, 30)) { return $Value.ToString('HH:mm:ss', $invariant) }
        if ($Value.TimeOfDay.Ticks -eq 0) { return $Value.ToString('yyyy/MM/dd', $invariant) }
        return $Value.ToString('yyyy/MM/dd HH:mm:ss', $invariant)
    }
    if ($Value -is [double] -or $Value -is [decimal]) { return Format-ExcelNumber ([double]$Value) }
    if ($Value -is [bool]) { if ($Value) { return 'TRUE' } else { return 'FALSE' } }
    if ($Value -is [int]) {
        # COM はセルのエラー値（#N/A など）を整数で返す
        switch ($Value) {
            -2146826281 { return '#DIV/0!' }
            -2146826246 { return '#N/A' }
            -2146826259 { return '#NAME?' }
            -2146826288 { return '#NULL!' }
            -2146826252 { return '#NUM!' }
            -2146826265 { return '#REF!' }
            -2146826273 { return '#VALUE!' }
        }
    }
    return [string]$Value
}

function Get-ComChartTexts {
    #     Excel で読むグラフ（Chart。グラフシートも）の文字: タイトル・軸ラベルと、グラフの中に置いた図形の文字
    param($Chart)

    $list = New-Object System.Collections.Generic.List[string]
    try { if ($Chart.HasTitle) { $list.Add([string]$Chart.ChartTitle.Text) } } catch { }
    try { foreach ($ax in $Chart.Axes()) { try { if ($ax.HasTitle) { $list.Add([string]$ax.AxisTitle.Text) } } catch { } } } catch { }
    try { foreach ($s in $Chart.Shapes) { try { if ($s.TextFrame2.HasText) { $list.Add([string]$s.TextFrame2.TextRange.Text) } } catch { } } } catch { }
    return ,$list
}

function Search-ComShape {
    #     図形 1 つ（グループは中の図形ごと）。グラフ・SmartArt は 1 つを 1 件にし、文字は要素ごとに改行でつなぐ（一致は要素ごとに見る）。
    #     -Chart を渡すとグラフシートのグラフ（位置のセルは空、名前はシート名）
    param($Shape, [string] $SheetName, $Chart)

    $texts = $null
    try {
        if ($null -ne $Chart) {
            $texts = Get-ComChartTexts $Chart
        }
        else {
            if ($Shape.Type -eq $msoGroup) {
                foreach ($child in $Shape.GroupItems) { Search-ComShape -Shape $child -SheetName $SheetName }
                return
            }
            # HasSmartArt・HasChart は Excel 2010 から。無い版では、ふつうの図形として読む
            $smartArt = $false; $hasChart = $false
            try { $smartArt = ($Shape.HasSmartArt -eq $msoTrue) } catch { }
            try { $hasChart = ($Shape.HasChart -eq $msoTrue) } catch { }
            if ($smartArt) {
                $texts = New-Object System.Collections.Generic.List[string]
                foreach ($n in $Shape.SmartArt.AllNodes) { try { $texts.Add([string]$n.TextFrame2.TextRange.Text) } catch { } }
            }
            elseif ($hasChart) { $texts = Get-ComChartTexts $Shape.Chart }
            else {
                if (-not $Shape.TextFrame2.HasText) { return }
                $texts = @([string]$Shape.TextFrame2.TextRange.Text)
            }
        }
    }
    catch { return }

    $texts = @($texts | ForEach-Object { $_.Replace("`r", "`n") } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if (@($texts | Where-Object { Test-ShapeTextMatch $_ }).Count -eq 0) { return }
    $text = $texts -join "`n"

    if ($null -ne $Chart) {
        New-Hit -Kind '図形' -Sheet $SheetName -Cell $null -Text $text -Name $SheetName
        return
    }

    $cell = $null
    try { $cell = $Shape.TopLeftCell.Address($false, $false) } catch { }
    New-Hit -Kind '図形' -Sheet $SheetName -Cell $cell -Text $text -Name $Shape.Name
}

function Search-ComWorkbook {
    param([string] $FilePath)

    if ($FilePath.Length -gt 218) {
        throw ("パスが長すぎます（{0} 文字）。Excel はフルパス 218 文字までしか開けません。" -f $FilePath.Length)
    }

    $xl = Get-ExcelApplication
    $wb = $null
    try {
        # 読み取り専用・リンク更新なし。ダミーのパスワードを渡し、保護ファイルで入力待ちにならないようにする
        try {
            $wb = $xl.Workbooks.Open($FilePath, 0, $true, [Type]::Missing, 'x', 'x', $true)
        }
        catch {
            if ($_.Exception.Message -match 'パスワード|password') { throw }
            Write-Verbose ("省略可能引数つきの Open に失敗したため簡易形式で開き直します: {0}" -f $_.Exception.Message)
            $wb = $xl.Workbooks.Open($FilePath, 0, $true)
        }

        foreach ($ws in $wb.Worksheets) {
            $sheetName = [string]$ws.Name
            if ($SkipHiddenSheets -and $ws.Visible -ne $xlSheetVisible) { continue }
            if (-not (Test-SheetNameMatch $sheetName)) { continue }

            if ($wantSheetName -and (Test-TextMatch $sheetName)) {
                New-Hit -Kind 'シート名' -Sheet $sheetName -Cell $null -Text $sheetName
            }

            if ($wantValue -or $wantFormula) {
                $used = $ws.UsedRange
                $top  = [int]$used.Row
                $left = [int]$used.Column
                $rows = [int]$used.Rows.Count
                $cols = [int]$used.Columns.Count

                # 1 セルずつ COM を呼ぶと遅いので、範囲全体を配列で受け取る
                $values = $null; $formulas = $null
                if ($wantValue) {
                    try { $values = $used.Value($xlRangeValueDefault) } catch { $values = $used.Value2 }
                }
                if ($wantFormula) { $formulas = $used.Formula }

                for ($r = 1; $r -le $rows; $r++) {
                    for ($c = 1; $c -le $cols; $c++) {
                        $addr = $null

                        if ($wantFormula) {
                            if ($rows -eq 1 -and $cols -eq 1) { $f = [string]$formulas } else { $f = [string]$formulas[$r, $c] }
                            if ($f.StartsWith('=') -and (Test-TextMatch $f)) {
                                $addr = (ConvertTo-ColumnName ($left + $c - 1)) + ($top + $r - 1)
                                New-Hit -Kind '数式' -Sheet $sheetName -Cell $addr -Text $f
                            }
                        }

                        if ($wantValue) {
                            if ($rows -eq 1 -and $cols -eq 1) { $v = $values } else { $v = $values[$r, $c] }
                            $text = Format-ComValue $v
                            if ($text -and (Test-TextMatch $text)) {
                                if (-not $addr) { $addr = (ConvertTo-ColumnName ($left + $c - 1)) + ($top + $r - 1) }
                                $hit = New-Hit -Kind '値' -Sheet $sheetName -Cell $addr -Text $text
                                $hit.Number = ($v -is [double] -or $v -is [decimal])
                                $hit
                            }
                        }
                    }
                }
            }

            if ($wantComment) {
                foreach ($cm in $ws.Comments) {
                    try {
                        $text = ([string]$cm.Text()).Replace("`r", "`n")
                        if (Test-TextMatch $text) {
                            New-Hit -Kind 'コメント' -Sheet $sheetName -Cell $cm.Parent.Address($false, $false) -Text $text -Name $cm.Author
                        }
                    }
                    catch { }
                }
            }

            if ($wantShape) {
                foreach ($sh in $ws.Shapes) { Search-ComShape -Shape $sh -SheetName $sheetName }
            }
        }

        # グラフシート（Worksheets に入らない）: シート名と、グラフ・グラフに置いた図形の文字
        foreach ($ch in $wb.Charts) {
            $sheetName = [string]$ch.Name
            if ($SkipHiddenSheets -and $ch.Visible -ne $xlSheetVisible) { continue }
            if (-not (Test-SheetNameMatch $sheetName)) { continue }
            if ($wantSheetName -and (Test-TextMatch $sheetName)) {
                New-Hit -Kind 'シート名' -Sheet $sheetName -Cell $null -Text $sheetName
            }
            if ($wantShape) { Search-ComShape -Shape $null -SheetName $sheetName -Chart $ch }
        }
    }
    finally {
        if ($null -ne $wb) {
            try { $wb.Close($false) } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch { }
        }
    }
}

# ---------------------------------------------------------------- 検索結果を xlsx に保存


function Get-HitSpans {
    #     見つかった文（結果の「内容」。改行は ↵）の中で、一致した部分（先頭の位置, 長さ）。どこが一致したか分からなければ空
    param([string] $Text, [string] $Kind)

    $plain = $Text.Replace('↵', "`n")
    $found = {
        param([string] $Line, $At)
        # At: Line の位置 → Text の位置（$null なら同じ）
        $map = $null
        if ($IgnoreWidth) {
            # 半角・全角をそろえると長さが変わるので、文字ごと（濁点などは前の文字と一緒）にそろえて、元の位置を覚える
            $sb = New-Object System.Text.StringBuilder
            $map = New-Object System.Collections.Generic.List[int]
            $ends = New-Object System.Collections.Generic.List[int]
            foreach ($c in [regex]::Matches($Line, '(?:[\uD800-\uDBFF][\uDC00-\uDFFF]|[\s\S])[\p{M}\uFF9E\uFF9F]*')) {
                $n = $c.Value.Normalize($nfkc)
                [void]$sb.Append($n)
                for ($k = 0; $k -lt $n.Length; $k++) { $map.Add($c.Index); $ends.Add($c.Index + $c.Length) }
            }
            $whole = $sb.ToString()
            if ($whole -cne $Line.Normalize($nfkc)) { return }
            $Line = $whole
        }
        foreach ($m in $rx.Matches($Line)) {
            if ($m.Length -eq 0) { continue }
            $a = $m.Index; $b = $m.Index + $m.Length
            if ($null -ne $map) { $a = $map[$a]; $b = $ends[$b - 1] }
            if ($null -ne $At) { $a = $At[$a]; $b = $At[$b - 1] + 1 }
            , @($a, ($b - $a))
        }
    }
    $spans = @(& $found $plain $null)
    if ($spans.Count -eq 0 -and $plain -cne $Text) { $spans = @(& $found $Text $null) }
    # 図形の文字は、改行をまたいでも見つける（Test-ShapeTextMatch）
    if ($plain.IndexOf([char]10) -ge 0 -and ($spans.Count -eq 0 -or $Kind -eq '図形')) {
        $at = New-Object System.Collections.Generic.List[int]
        for ($i = 0; $i -lt $plain.Length; $i++) { if ($plain[$i] -ne [char]10) { $at.Add($i) } }
        $spans += @(& $found $plain.Replace("`n", '') $at)
    }
    if ($spans.Count -eq 0) {
        # 表のセルやグラフの文字は 1 つずつ見つける（^受注番号$ など）ので、分けて見る
        foreach ($p in [regex]::Matches($plain, '(?:(?!\n| \| )[\s\S])+')) { foreach ($s in @(& $found $p.Value $null)) { $spans += , @(($p.Index + $s[0]), $s[1]) } }
    }
    return , $spans
}

function Export-HitsToXlsx {
    #     検索結果を xlsx に書き出す（Excel 不要）。「置換後」に変えたい文を書いて保存すると、Replace-Excel.ps1 -SearchResult で書いた行だけを置き換えられる。
    #     「場所」列は、クリックすると該当ファイルのそのセルが開くハイパーリンクにする。「内容」の見つかった文字は、赤い太字にする
    #     Conditions: 「条件」のシートに書く、検索の条件（New-ConditionSheet）
    param($Hits, [string] $FilePath, $Conditions)

    $rows = New-Object System.Collections.Generic.List[object]
    $mark = "$([char]0xFDD2)`$0$([char]0xFDD3)"   # 一致した文字を、強調の印（Add-HitMark）で囲む
    foreach ($h in $Hits) {
        # 改行が無く、全角・半角を区別するとき（ほとんどがこの形）は、見つけたときと同じ正規表現でそのまま印を付ける
        $text = $h.Text
        if (-not $IgnoreWidth -and $text.IndexOf([char]0x21B5) -lt 0) { $text = $rx.Replace($text, $mark) }
        if ($text.Length -eq $h.Text.Length) { $text = Add-HitMark $h.Text (Get-HitSpans $h.Text $h.Kind) }
        # シート名のヒットや位置不明の図形は A1 にリンクする
        $cell = $h.Cell
        if (-not $cell) { $cell = 'A1' }
        # シートの無いもの（ブック全体の名前の定義）と Word の文書はファイルを開くだけにする
        $location = $null
        if ($h.Sheet -and -not (Test-WordFile $h.Path)) { $location = "'{0}'!{1}" -f $h.Sheet.Replace("'", "''"), $cell }
        $rows.Add(@{
            Values = @($h.File, $h.Location, $h.Sheet, $h.Cell, $h.Kind, @{ Marked = $text }, '', $h.Name, $h.Path)
            Link   = @{ Column = 1; Path = $h.Path; Location = $location; Tooltip = ('{0} を開く' -f $h.File) }
        })
    }

    Export-Workbook -FilePath $FilePath -Sheets @(@{
        Name    = '検索結果'
        Columns = @(
            @{ Header = 'ファイル'; Width = 34 }, @{ Header = '場所'; Width = 24 }, @{ Header = 'シート'; Width = 16 },
            @{ Header = 'セル'; Width = 8 }, @{ Header = '種類'; Width = 9 }, @{ Header = '内容'; Width = 60 }, @{ Header = '置換後（変える行だけ書く）'; Width = 60; Input = $true },
            @{ Header = '名前'; Width = 18 }, @{ Header = 'フルパス'; Width = 60 })
        Rows    = $rows
    }, (New-ConditionSheet $Conditions))
}

# ---------------------------------------------------------------- 検索結果を Excel で開く

$msoAutomationSecurityByUI = 2

function Get-RunningExcel {
    #     起動中の Excel を取得する。無ければ $null。
    #     Windows PowerShell 5.1 は Marshal.GetActiveObject を使う。
    #     PowerShell 7（.NET Core）には同メソッドが無いため oleaut32 を直接呼ぶ。
    try { return [System.Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch { }

    try {
        if (-not ('SearchExcel.Ole' -as [type])) {
            Add-Type -Namespace SearchExcel -Name Ole -MemberDefinition @"
[DllImport("ole32.dll", PreserveSig = false)]
public static extern void CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);
[DllImport("oleaut32.dll", PreserveSig = false)]
[return: MarshalAs(UnmanagedType.IUnknown)]
public static extern object GetActiveObject(ref Guid clsid, IntPtr reserved);
"@
        }
        $clsid = [guid]::Empty
        [SearchExcel.Ole]::CLSIDFromProgID('Excel.Application', [ref]$clsid)
        return [SearchExcel.Ole]::GetActiveObject([ref]$clsid, [IntPtr]::Zero)
    }
    catch { return $null }
}

function Open-HitInExcel {
    #     ヒットしたファイルを（読み取り専用ではなく）通常どおり開き、該当セルを選択する。
    #     起動中の Excel があればそれを使い、既に開いているブックはそのまま切り替える。
    param($Hit)

    $xl = Get-RunningExcel
    if ($null -eq $xl) {
        $xl = New-Object -ComObject Excel.Application
    }
    $xl.Visible = $true
    $xl.UserControl = $true   # スクリプト終了後も Excel を閉じないようにする

    $wb = $null
    foreach ($w in $xl.Workbooks) {
        if ([string]::Equals([string]$w.FullName, $Hit.Path, [System.StringComparison]::OrdinalIgnoreCase)) { $wb = $w; break }
    }

    if ($null -eq $wb) {
        # 自動化で開いたブックは既定でマクロが有効になるため、
        # 手で開いたときと同じくセキュリティセンターの設定に従わせる
        $saved = $xl.AutomationSecurity
        try {
            $xl.AutomationSecurity = $msoAutomationSecurityByUI
            $wb = $xl.Workbooks.Open($Hit.Path)
        }
        finally {
            try { $xl.AutomationSecurity = $saved } catch { }
        }
    }

    $wb.Activate()
    if (-not $Hit.Sheet) { return }
    $ws = $wb.Sheets.Item($Hit.Sheet)
    if ($ws.Visible -ne $xlSheetVisible) {
        Write-Warning ("シート「{0}」は非表示のため、ブックだけ開きました: {1}" -f $Hit.Sheet, $Hit.File)
        return
    }
    $ws.Activate()

    if ($Hit.Cell) {
        # Goto の第 2 引数 true で、セルが画面左上に来るようスクロールする
        $xl.Goto($ws.Range($Hit.Cell), $true)
    }
    if ($Hit.Kind -eq '図形' -and $Hit.Name) {
        try { $ws.Shapes.Item($Hit.Name).Select() } catch { }
    }
}

function Show-HitPicker {
    #     検索結果を一覧ウィンドウに出し、選んだ行を Excel で開く
    param($Hits)

    $selected = @($Hits |
        Select-Object File, Sheet, Cell, Kind, Text, Name, Path |
        Out-GridView -Title 'Excel で開く行を選んで OK を押してください（Ctrl / Shift で複数選択）' -PassThru)

    foreach ($h in $selected) {
        if (Test-WordFile $h.Path) {
            # Word の文書は開くだけ（場所は Ctrl+F で探す）
            try { Invoke-Item -LiteralPath $h.Path; Write-Host ("Word で開きました: {0}（{1} {2}）。Ctrl+F で探してください" -f $h.File, $h.Sheet, $h.Cell) }
            catch { Write-Warning ("開けませんでした: {0} : {1}" -f $h.File, $_.Exception.Message) }
            continue
        }
        try { Open-HitInExcel -Hit $h }
        catch { Write-Warning ("開けませんでした: {0} {1}!{2} : {3}" -f $h.File, $h.Sheet, $h.Cell, $_.Exception.Message) }
    }
}

# ---------------------------------------------------------------- 対象ファイルの列挙

function Get-FileSignature {
    # 先頭 4 バイトで実体を判定する（拡張子と中身が違うファイル・暗号化ファイル対策）
    param([string] $FilePath)

    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    $fs = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
    try {
        $buf = New-Object byte[] 4
        $n = $fs.Read($buf, 0, 4)
        if ($n -lt 4) { return 'Unknown' }
        if ($buf[0] -eq 0x50 -and $buf[1] -eq 0x4B) { return 'Zip' }
        if ($buf[0] -eq 0xD0 -and $buf[1] -eq 0xCF -and $buf[2] -eq 0x11 -and $buf[3] -eq 0xE0) { return 'Ole' }
        return 'Unknown'
    }
    finally { $fs.Dispose() }
}

# 一致しないセルを先に除く処理の準備（Remove-UnmatchedCells）
$literalWords  = @(Get-LiteralWords)
$literalLevel  = Get-SearchWordLevel $literalWords
$literalNumber = $literalLevel -ge 1   # 数のセルを除ける
$literalText   = $literalLevel -ge 2   # 文字・数式のセルも除ける（語がシートの XML に無いとき）
$literalRx     = [regex]::new((@($literalWords | ForEach-Object { [regex]::Escape($_) }) -join '|'), $regexOptions)
# 共有文字列のうち、読むもの（Select-SharedStrings）: 語を含むもの・書式で文字が分かれているもの（<r>）・別の書き方の文字（&…;・_x000D_）が入るもの。
# 改行などの入る語と、-IgnoreWidth（文字をそろえてから比べる）では使わない
$sharedPick    = $null
if ($literalWords.Count -gt 0 -and -not $IgnoreWidth -and @($literalWords -match '[\x00-\x1F]').Count -eq 0) {
    $sharedPick = [regex]::new('<r[\s>]|&|_x|' + $literalRx.ToString(), $regexOptions)
}
# セルの中で、途中に改行や空白が入った語（Find-GapText）。決まった語を探すときだけ。シートを選んで探すときは、選ばなかったシートの文字か分からないので見ない
$gapRx = $null
if ($wantValue -and -not ($SheetNamePattern -or $SheetNameExclude -or $SkipHiddenSheets) -and ($SimpleMatch -or [regex]::Escape($Pattern) -ceq $Pattern)) {
    $gapPattern = Get-GapPattern $Pattern
    if ($gapPattern) { $gapRx = [regex]::new($gapPattern, $regexOptions) }
}
$sharedItem    = [regex]::new('<si[\s/>]')
$maxPicked     = 500
$maxSharedIds  = 200
$cellFilters   = @{}
$emptyRow      = [regex]::new('<row r="[0-9]+"[^<>]*>\s*</row>')
$irregularCell = [regex]::new('<(?:c|row)(?:>|/|\s(?!r="))')
$headerElements = [System.Collections.Generic.HashSet[string]]::new([string[]]@('oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'))
$skipElements   = [System.Collections.Generic.HashSet[string]]::new([string[]]@('sheetPr', 'sheetViews', 'cols', 'mergeCells', 'conditionalFormatting', 'hyperlinks', 'rowBreaks', 'colBreaks', 'ignoredErrors', 'tableParts', 'protectedRanges', 'autoFilter'))
if (-not ($wantValue -or $wantFormula)) { [void]$skipElements.Add('sheetData') }
$sheetXmlSettings = [System.Xml.XmlReaderSettings]::new()
$sheetXmlSettings.DtdProcessing  = [System.Xml.DtdProcessing]::Prohibit
$sheetXmlSettings.XmlResolver    = $null
$sheetXmlSettings.IgnoreComments = $true

function Read-SearchFile {
    #     1 つのファイルを検索する。戻り値: @{ Hits; Error（読めなかった理由。読めたら $null）; Later; Gaps（途中に改行や空白が入った語） }
    #     Ahead: 順番より先に読むとき。Excel で読むものと読めなかったものは、Later を $true にして返し、順番が来たときに 1 つだけで読む
    param($Entry, [switch] $Ahead)

    $file = $Entry.Info
    $script:CurrentFile = $Entry.Relative
    $script:CurrentPath = $file.FullName
    $result = @{ Hits = @(); Error = $null; Later = $false; Gaps = @() }
    $script:GapTexts = @()
    try {
        $ext = $file.Extension.ToLowerInvariant()
        $sig = Get-FileSignature -FilePath $file.FullName
        if ($file.Length -eq 0) { throw '中身が空のファイル（0 バイト）です。コピーや保存が途中で止まっていないか確かめてください' }

        if (Test-WordFile $file.FullName) {
            if ($sig -eq 'Ole') { throw 'パスワードか秘密度ラベルで保護（暗号化）されているため読めません' }
            $result.Hits = @(Search-WordDocument -FilePath $file.FullName)
        }
        elseif ($ext -eq '.xlsb' -or ($sig -eq 'Ole' -and $ext -eq '.xls') -or $sig -eq 'Unknown') {
            if ($Ahead) { $result.Later = $true }
            elseif ($ext -ne '.xlsb' -and $ext -ne '.xls') {
                # .xlsx なのに中身が Excel の形式でないもの。暗号化のソフトを通すと Excel では開けることがあるので、Excel でも開いてみる
                $reason = 'ファイルが壊れているか、Excel 形式ではありません'
                if ($NoExcel) { throw $reason }
                try { $result.Hits = @(Search-ComWorkbook -FilePath $file.FullName) }
                catch {
                    if (-not $script:ExcelError) { $reason += '（Excel でも開けませんでした）' }
                    throw $reason
                }
            }
            elseif ($NoExcel) { Write-Verbose "スキップ（-NoExcel 指定のため .xls / .xlsb は対象外）: $($Entry.Relative)" }
            else { $result.Hits = @(Search-ComWorkbook -FilePath $file.FullName) }
        }
        elseif ($sig -eq 'Ole') {
            throw 'パスワードか秘密度ラベルで保護（暗号化）されているため読めません'
        }
        else {
            $result.Hits = @(Search-OpenXmlWorkbook -FilePath $file.FullName)
            $result.Gaps = $script:GapTexts
        }
    }
    catch {
        if ($Ahead) { $result.Later = $true; return $result }
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        $result.Error = $ex.Message
        if ($ex -is [System.IO.InvalidDataException]) { $result.Error = "ファイルが壊れているか、Excel・Word の形式ではありません（$($ex.Message)）" }
    }
    return $result
}

# ファイルが多いときは、残りを分けて同時に読む（Get-ToolResult）。別の実行空間で動いているときは、渡されたファイルを読んで終わる
$readItem = { param($Item, $Ahead) Read-SearchFile ([pscustomobject]@{ Info = [System.IO.FileInfo]::new($Item.Path); Relative = $Item.Relative }) -Ahead:$Ahead }
if (Test-ToolWorker $toolPath) { Invoke-ToolWorker $readItem; return }

$extSet = @{}
if ($IncludeWord) { $Extensions = @($Extensions) + @('.docx', '.docm') }
foreach ($e in $Extensions) {
    $k = $e.ToLowerInvariant()
    if (-not $k.StartsWith('.')) { $k = '.' + $k }
    $extSet[$k] = $true
}

$files = New-Object System.Collections.Generic.List[object]
$seen  = @{}
$oldWord = @{}   # 古い形式（.doc）のため探さない文書
$wordFiles = @{} # Word の文書（-IncludeWord が無いので探さない）
$unread = @{}    # 中の文字を読めない文書（PowerPoint・PDF など）
$writeUnread = {
    #     探していないファイルを知らせる（黙って飛ばすと、「見つからない」と「探していない」の区別が付かない）
    if ($wordFiles.Count -gt 0) { Write-Host ('Word の文書は探していません（{0} 件）: {1}。Word も探すときは、-IncludeWord（画面では「Word の文書も探す」）を付けてください' -f $wordFiles.Count, (Join-FileName $wordFiles.Values)) -ForegroundColor Yellow }
    if ($unread.Count -gt 0) { Write-Host ('Excel・Word ではないため、探していないファイル {0}' -f (Format-UnreadFile $unread)) -ForegroundColor Yellow }
}

$places = New-Object System.Collections.Generic.List[string]   # 探した場所（「条件」のシートに書く）
$inFolder = $false
foreach ($p in $Path) {
    $items = @(Get-PathItem $p)
    $places.Add((Format-ConditionPath $p $items))
    if ($items.Count -eq 0) {
        Write-Warning "見つかりません: $p"
        continue
    }

    foreach ($item in $items) {
        if ($item.PSIsContainer) {
            $inFolder = $true
            $root  = $item.FullName.TrimEnd('\', '/')
            $found = Get-FolderFile $item.FullName -NoRecurse:$NoRecurse
        }
        else {
            $root  = [System.IO.Path]::GetDirectoryName($item.FullName)
            $found = @($item)
        }

        foreach ($f in $found) {
            if ($IncludeWord -and $f.Extension -eq '.doc' -and -not $f.Name.StartsWith('~$')) { $oldWord[$f.FullName] = $f.FullName.Substring($root.Length).TrimStart('\', '/') }
            if (-not $extSet.ContainsKey($f.Extension.ToLowerInvariant())) {
                # 拡張子を選んで探すとき（-Extensions）は、選ばなかったものを知らせない
                if ($PSBoundParameters.ContainsKey('Extensions') -or $f.Name.StartsWith('~$')) { continue }
                $rel = $f.FullName.Substring($root.Length).TrimStart('\', '/')
                if (-not $IncludeWord -and @('.docx', '.docm', '.doc') -contains $f.Extension) { $wordFiles[$f.FullName] = $rel; continue }
                # 前回の -OutCsv の出力は知らせない
                if ($OutCsv -and [string]::Equals($f.FullName, $OutCsv, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
                $kind = Get-OtherFileKind $f
                if ($kind) { $unread[$f.FullName] = @{ Kind = $kind; Name = $rel } }
                continue
            }
            if ($f.Name.StartsWith('~$')) { continue }   # Excel・Word の一時ファイル
            if ($seen.ContainsKey($f.FullName)) { continue }
            # 前回の -OutXlsx の出力が検索フォルダ内にあっても、それ自体は検索しない
            if ($OutXlsx -and [string]::Equals($f.FullName, $OutXlsx, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            $seen[$f.FullName] = $true

            $rel = $f.FullName
            if ($rel.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) {
                $rel = $rel.Substring($root.Length).TrimStart('\', '/')
            }
            $files.Add([pscustomobject]@{ Info = $f; Relative = $rel })
        }
    }
}

Write-OldFormatNotice $oldWord '探していない' -Word
if ($files.Count -eq 0) {
    Write-Warning '検索対象の Excel ファイルがありません。'
    & $writeUnread
    return
}

# ---------------------------------------------------------------- 検索

$allHits    = New-Object System.Collections.Generic.List[object]
$failures   = New-Object System.Collections.Generic.List[object]
$hitFiles   = 0
$gapFound   = New-Object System.Collections.Generic.List[string]   # 途中に改行や空白が入った語（「受注↵番号（ファイル）」）
$stopwatch  = [System.Diagnostics.Stopwatch]::StartNew()
$progressWatch = [System.Diagnostics.Stopwatch]::StartNew()   # 進み具合を最後に出してからの時間

# 読み取り結果の使い回し（New-QualityReport.ps1 が各ツールを続けて実行するあいだ、$global:ExcelToolsSearchCache に置く）。
# 同じファイル（パス・更新日時・サイズ）を同じ条件で検索したときは、ファイルを読み直さずに前の結果を使う
$cache = $null
if ($global:ExcelToolsSearchCache -is [hashtable]) { $cache = $global:ExcelToolsSearchCache }
$cacheOptions = @($Pattern, [bool]$SimpleMatch, [bool]$CaseSensitive, [bool]$IgnoreWidth, (@($Target | Sort-Object) -join ','), [bool]$SkipHiddenSheets, $SheetNamePattern, $SheetNameExclude, [bool]$NoExcel, [bool]$FillMerged) -join "`n"

$workOptions = @{
    Pattern = $Pattern; Target = $Target; SimpleMatch = $SimpleMatch; CaseSensitive = $CaseSensitive; IgnoreWidth = $IgnoreWidth; FillMerged = $FillMerged
    SkipHiddenSheets = $SkipHiddenSheets; SheetNamePattern = $SheetNamePattern; SheetNameExclude = $SheetNameExclude; NoExcel = $true
}
$work = New-ToolWork $toolPath $workOptions @($files | ForEach-Object { @{ Path = $_.Info.FullName; Relative = $_.Relative; Length = $_.Info.Length } }) -Serial:([bool]$cache)

try {
    $index = 0
    foreach ($entry in $files) {
        $index++
        $file = $entry.Info

        # 進み具合の表示は 1 回 10 ミリ秒ほどかかる（Windows PowerShell 5.1）ので、0.2 秒おきと、時間のかかりそうな大きいファイルのときだけ出す
        if ($index -eq 1 -or $progressWatch.ElapsedMilliseconds -ge 200 -or $file.Length -gt 1MB) {
            Write-Progress -Activity 'Excel を検索中' -Status ("{0}/{1}  {2}" -f $index, $files.Count, $entry.Relative) `
                -PercentComplete ([int](100 * $index / $files.Count))
            $progressWatch.Restart()
        }

        $cacheKey = $null
        $result = $null
        if ($cache) {
            $cacheKey = '{0}|{1}|{2}|{3}' -f $file.FullName.ToLowerInvariant(), $file.LastWriteTimeUtc.Ticks, $file.Length, $cacheOptions
            if ($cache.ContainsKey($cacheKey)) {
                $result = @{ Hits = @($cache[$cacheKey] | ForEach-Object { $c = $_.PSObject.Copy(); $c.File = $entry.Relative; $c }); Error = $null }
                $cache['__Reused'] = [int]$cache['__Reused'] + 1
                $cacheKey = $null
            }
        }
        if ($null -eq $result) {
            $result = Get-ToolResult $work ($index - 1) $readItem
            # 別の実行空間で作った結果は、その実行空間のクラスのものなので、ここのクラスで作り直す
            for ($i = 0; $i -lt $result.Hits.Count; $i++) {
                $h = $result.Hits[$i]
                if ($h -is [SearchExcelHit]) { break }
                $result.Hits[$i] = [SearchExcelHit]::new($h.File, $h.Location, $h.Sheet, $h.Cell, $h.Kind, $h.Text, $h.Name, $h.Path)
                $result.Hits[$i].Number = $h.Number
            }
        }

        if ($result.Error) {
            $failures.Add([pscustomobject]@{ File = $entry.Relative; Error = $result.Error })
            Write-Warning ("読めませんでした: {0} : {1}" -f $entry.Relative, $result.Error)
        }
        else {
            # 使い回す分は写しを置く（呼び出し側が結果を書き換えても、次の呼び出しに響かないように）
            if ($cacheKey) { $cache[$cacheKey] = @($result.Hits | ForEach-Object { $_.PSObject.Copy() }) }
            foreach ($g in $result.Gaps) { $gapFound.Add(('「{0}」（{1}）' -f $g, $entry.Relative)) }
            if ($result.Hits.Count -gt 0) {
                $hitFiles++
                foreach ($h in $result.Hits) {
                    $allHits.Add($h)
                    if (-not $Open) { $h }   # -Open 時は一覧ウィンドウに出すのでコンソールには流さない
                }
            }
        }
    }
}
finally {
    Write-Progress -Activity 'Excel を検索中' -Completed
    Stop-ToolWork $work
    Close-ExcelApplication
}

$stopwatch.Stop()

# ---------------------------------------------------------------- 結果

if ($OutCsv) {
    $encoding = 'UTF8'
    if ($PSVersionTable.PSVersion.Major -ge 6) { $encoding = 'utf8BOM' }

    $allHits |
        Select-Object @{ n = 'ファイル'; e = { $_.File } },
                      @{ n = 'シート'; e = { $_.Sheet } },
                      @{ n = 'セル'; e = { $_.Cell } },
                      @{ n = '種類'; e = { $_.Kind } },
                      @{ n = '内容'; e = { $_.Text } },
                      @{ n = '名前'; e = { $_.Name } },
                      @{ n = 'フルパス'; e = { $_.Path } } |
        Export-Csv -LiteralPath $OutCsv -NoTypeInformation -Encoding $encoding
}

$xlsxSaved = $false
if ($OutXlsx) {
    try {
        $kinds = [ordered]@{ Value = 'セルの値'; Formula = '数式'; Comment = 'コメント'; Shape = '図形やグラフの文字'; SheetName = 'シート名'; HeaderFooter = 'ヘッダーとフッター'; DefinedName = '名前の定義'; Validation = '入力規則' }
        Export-HitsToXlsx -Hits $allHits -FilePath $OutXlsx -Conditions ([ordered]@{
            '探した文字' = $Pattern
            '見つかった件数' = '{0} 件（{1} ファイル）' -f $allHits.Count, $hitFiles
            '探したファイル' = '{0} 件' -f ($files.Count - $failures.Count)
            '読めなかったファイル' = @($failures | ForEach-Object { $_.File })
            '探した場所' = $places.ToArray()
            '中のフォルダ' = $(if ($inFolder) { if ($NoRecurse) { '探していない' } else { '探した' } })
            '探し方' = $(if ($SimpleMatch) { '入れた文字をそのまま探した' } else { '正規表現で探した' })
            '大文字と小文字' = $(if ($CaseSensitive) { '区別した' } else { '区別していない' })
            '全角と半角' = $(if ($IgnoreWidth) { '区別していない' } else { '区別した' })
            'Word の文書' = $(if ($IncludeWord) { '探した' } else { '探していない' })
            '探したところ' = @($kinds.Keys | Where-Object { $Target -contains $_ } | ForEach-Object { $kinds[$_] }) -join '、'
            '対象のシートの名前' = $SheetNamePattern
            '除いたシートの名前' = $SheetNameExclude
            '非表示のシート' = $(if ($SkipHiddenSheets) { '探していない' } else { '探した' })
            '結合したセル' = $(if ($FillMerged) { '結合したどの行にも出した' })
            '探した拡張子' = $(if ($PSBoundParameters.ContainsKey('Extensions')) { @($extSet.Keys | Sort-Object) -join '、' })
        })
        $xlsxSaved = $true
    }
    catch {
        Write-Warning ("xlsx を保存できませんでした（同名のファイルを Excel で開いていませんか）: {0} : {1}" -f $OutXlsx, $_.Exception.Message)
    }
}

Write-Host ''
Write-Host ("{0} ファイル中 {1} ファイルで {2} 件ヒット（{3:N1} 秒）" -f $files.Count, $hitFiles, $allHits.Count, $stopwatch.Elapsed.TotalSeconds)
if ($failures.Count -gt 0) {
    # 1 件ずつ警告で知らせてあるので、色は付けない（画面の「確かめてほしいこと」で 2 回数えない）
    Write-Host ("読めなかったファイル {0} 件" -f $failures.Count)
    foreach ($f in $failures) { Write-Host ("  {0} : {1}" -f $f.File, $f.Error) }
}
& $writeUnread
if ($files.Count -gt 0) {
    # 画面に見えるとおりの日付・金額や、全角・半角の違いで見つからないとき、理由に気づけるようにする
    $stored = $null
    if ($Target -contains 'Value') {
        $stored = Get-StoredForm $Pattern -IgnoreWidth:$IgnoreWidth
        if ($stored) { Write-Host ('数や日付のセルは、画面の表示とは違う形で探します。「{0}」でも探してください（「{1}」では、文字で入力したものだけが見つかります）' -f $stored, $Pattern) -ForegroundColor Yellow }
    }
    if ($gapFound.Count -gt 0) {
        Write-Host ('セルの中で、途中に改行や空白が入った文字は見つけていません（{0} 件）: {1}。これも探すときは、正規表現（画面では「入れた文字をそのまま探す」のチェックを外す）で「{2}」を探してください' -f $gapFound.Count, (Join-FileName $gapFound), $gapPattern) -ForegroundColor Yellow
    }
    elseif (-not $stored -and $allHits.Count -eq 0) {
        if ($Pattern -cne $Pattern.Trim()) { Write-Host '探す文字の前か後ろに空白があります。空白を消して、もう一度探してください' -ForegroundColor Yellow }
        elseif (-not $IgnoreWidth -and $Pattern -match '[0-9A-Za-z０-９Ａ-Ｚａ-ｚァ-ヶｦ-ﾟ]') { Write-Host '全角と半角は、違う文字として探しました。区別しないで探すときは、-IgnoreWidth（画面では「詳細な設定」の「全角と半角を区別しない」）を付けてください' -ForegroundColor Yellow }
    }
}
if ($OutCsv) { Write-Host "結果を保存しました: $OutCsv" }
if ($xlsxSaved) { Write-Host "結果を保存しました: $OutXlsx" }

if ($Open -and $allHits.Count -gt 0) { Show-HitPicker -Hits $allHits }

# .SYNOPSIS
#     フォルダ配下の Excel ファイルを横断して文字列を検索します（Excel 版 grep）。
#
# .DESCRIPTION
#     セルの値・数式・コメント（メモ）・図形やテキストボックスの文字・シート名・ヘッダー／フッター・
#     名前の定義・入力規則を検索し、ヒットしたファイル・シート・セル番地・内容を一覧表示します。
#
#     xlsx / xlsm / xltx / xltm 形式は ZIP 内の XML を直接読むため Excel を起動せず高速です。
#     Excel がインストールされていない端末でも動作します。
#     xls / xlsb 形式はファイル形式上 XML で読めないため、見つかった場合のみ Excel を起動して読みます。
#
#     -IncludeWord を付けると、Word の文書（.docx / .docm）の本文の段落・表・テキストボックス・ヘッダー・フッター・
#     脚注・コメントも検索します（Word は不要）。シートの列は「本文」「ヘッダー」などの部分、セルの列は「段落 3」
#     「表 1 の 2 行目」「テキストボックス 1」です（提出前チェックの Word の場所と同じ）。表は行ごとに 1 件にし、内容はセルを「 | 」でつないで出します。
#
#     結果はオブジェクトとして出力されるので、Where-Object や Export-Csv にそのまま渡せます。
#     プロパティ: File（相対パス） / Location（シート!セル） / Sheet / Cell / Kind / Text / Name / Path
#
# .PARAMETER Pattern
#     検索する文字列。既定では .NET 正規表現として扱い、大文字小文字は区別しません。
#
# .PARAMETER Path
#     検索するフォルダまたはファイル（複数指定可、ワイルドカード可）。省略時はカレントフォルダ。
#
# .PARAMETER SimpleMatch
#     Pattern を正規表現ではなく、そのままの文字列として検索します。
#     「(株)」「1.5」「[済]」のように記号を含む文字列を探すときに使います。
#
# .PARAMETER CaseSensitive
#     大文字と小文字を区別します。
#
# .PARAMETER IgnoreWidth
#     全角と半角を区別しません（Unicode NFKC 正規化で比較）。「ＡＢＣ」「ABC」、「ｶﾅ」「カナ」が一致します。
#     正規表現で使う場合、パターンは半角で書いてください。
#
# .PARAMETER Target
#     検索対象。Value（セルの値） / Formula（数式） / Comment（コメント・メモ） / Shape（図形の文字）
#     / SheetName（シート名） / HeaderFooter（ヘッダー・フッター） / DefinedName（名前の定義）
#     / Validation（入力規則のリスト・条件・メッセージ）から複数指定できます。既定はすべて。
#     図形の文字は、改行をまたいでも一致します（「受注↵一覧」が「受注一覧」で見つかる）。セルの値は改行をまたぎません。
#     Shape には、グラフ（タイトル・軸ラベルなどに書き込んだ文字、セルを参照しない系列名、グラフの中のテキストボックス）・
#     SmartArt の文字と、グラフシートのグラフ・図形も入ります。グラフ・SmartArt は 1 つを 1 件にし、文字を要素ごとに改行でつなぎます
#     （一致は要素ごとに見ます）。
#     共有数式（コピーした数式）は、写しのセルも位置をずらした数式で検索します。
#     HeaderFooter・DefinedName・Validation は xlsx / xlsm だけが対象です（.xls / .xlsb では検索しません）。
#
# .PARAMETER FillMerged
#     結合したセルの値を、結合した範囲の最初の列の、下の行のセルにも返します（Target の Value）。
#     縦に結合した手順・期待結果などを、一覧の表の各行の値として読むときに使います。右の列のセルには返しません。
#     付けなければ、結合したセルは左上のセルだけを返します。Excel で読むファイル（.xls / .xlsb）も左上のセルだけです。
#
# .PARAMETER NoRecurse
#     サブフォルダを検索しません。
#
# .PARAMETER SkipHiddenSheets
#     非表示シートを検索しません（既定では非表示シートも検索します）。
#
# .PARAMETER IncludeWord
#     Word の文書（.docx / .docm）も検索します。Target の Value は本文・表・脚注、HeaderFooter はヘッダー・フッター、
#     Comment はコメント、Shape はテキストボックス・グラフ・SmartArt です。「送る」の検索はこれを付けて実行します。
#     -Open で選んだ Word の行は、文書を Word で開くだけです（場所は Ctrl+F で探してください）。
#     古い形式（.doc）は検索できないので、あれば名前を知らせます。
#
# .PARAMETER SheetNamePattern
#     検索対象とするシート名の正規表現（大文字小文字は区別しません）。
#
# .PARAMETER SheetNameExclude
#     除外するシート名の正規表現。SheetNamePattern より優先されます。
#
# .PARAMETER NoExcel
#     Excel を起動しません。.xls / .xlsb は検索対象から外れます。
#
# .PARAMETER Open
#     検索結果を一覧ウィンドウ（Out-GridView）に表示し、選んだ行のファイルを Excel で開いて
#     該当セルを選択します。図形のヒットは図形を選択します。複数行を選ぶとすべて開きます。
#     読み取り専用ではなく通常どおり開きます。Windows 専用です。
#
# .PARAMETER OutCsv
#     結果を CSV（UTF-8 BOM 付き、Excel でそのまま開ける）に保存します。
#
# .PARAMETER OutXlsx
#     結果を Excel ファイル（.xlsx）に保存します。Excel がなくても作成できます。
#     「場所」列はハイパーリンクになっており、クリックすると該当ファイルのそのセルが開きます。
#     見つかった文字は、「内容」の列で赤い太字になります。見出し行の固定とオートフィルターを設定済みです。
#     「置換後」の列に変えた後の文を書いて保存すると、Replace-Excel.ps1 -SearchResult で、書いた行だけを置き換えられます。
#
# .PARAMETER Extensions
#     対象とする拡張子。既定は .xlsx .xlsm .xltx .xltm .xls .xlsb
#
# .EXAMPLE
#     .\Search-Excel.ps1 '顧客ID' D:\Docs
#
# .EXAMPLE
#     # 記号を含む文字列をそのまま探す
#     .\Search-Excel.ps1 '(株)山田' D:\Docs -SimpleMatch
#
# .EXAMPLE
#     # VLOOKUP を使っている数式だけを探して CSV に保存
#     .\Search-Excel.ps1 'VLOOKUP' D:\Docs -Target Formula -OutCsv D:\vlookup.csv
#
# .EXAMPLE
#     # 結果を一覧ウィンドウで絞り込みながら見る
#     .\Search-Excel.ps1 'TODO|要確認' D:\Docs | Out-GridView
#
# .EXAMPLE
#     # Word の設計書も一緒に探す
#     .\Search-Excel.ps1 '受注番号' D:\Docs -IncludeWord -OutXlsx D:\検索結果.xlsx
#
# .EXAMPLE
#     # 結果一覧から選んだセルを Excel で開く
#     .\Search-Excel.ps1 'TODO' D:\Docs -Open
#
# .NOTES
#     要件: PowerShell 5.1 以降。.xls / .xlsb を検索する場合のみデスクトップ版 Excel が必要です。
