[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $Path,

    [Parameter(Mandatory = $true, Position = 1)]
    [string] $OutXlsx,

    [string] $SheetNamePattern,

    [string] $SheetNameExclude,

    [switch] $SkipHiddenSheets,

    [switch] $NoRecurse,

    [switch] $NoExcel
)

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression
Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking

$MainNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$RelNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$DrawNs = 'http://schemas.openxmlformats.org/drawingml/2006/main'
$ChartNs = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
$PackageRelNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
$SheetTypeBase = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
$IndexSheetName = '目次'

# まとめたブックに引き継がないリレーション（ピボットテーブル・スライサー・外部データなど。値はセルに残る）
$DroppedKinds = @{
    pivotTable       = 'ピボットテーブルは、値だけの表にした'
    slicer           = 'スライサー・タイムラインを除いた'
    timeline         = 'スライサー・タイムラインを除いた'
    queryTable       = '外部データの取り込みの設定を除いた'
    tableSingleCells = 'XML の対応付けを除いた'
    namedSheetView   = ''
    webExtension     = ''
}

# ---------------------------------------------------------------- 共通


function New-NameMap {
    #     シート名・名前の辞書（大文字小文字を区別しない）
    return , [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
}

function Add-Note {
    #     引き継がなかったもの・変えたものを、いま写しているシートの備考に数える
    param([string] $Text)
    if (-not $Text) { return }
    $script:Notes[$Text] = 1 + [int]$script:Notes[$Text]
}

function Get-NoteTexts {
    if ($script:Notes.Count -eq 0) { return @() }
    return @($script:Notes.Keys | ForEach-Object { if ($script:Notes[$_] -gt 1) { '{0}（{1} か所）' -f $_, $script:Notes[$_] } else { $_ } })
}

function Remove-Node {
    param($Node)
    if ($Node -and $Node.ParentNode) { [void]$Node.ParentNode.RemoveChild($Node) }
}

function Select-Nodes {
    #     SelectNodes の結果を配列にする（書き換えながら回せるように）
    param($Node, [string] $XPath)
    return @($Node.SelectNodes($XPath, $script:Ns))
}

function Get-NameTable {
    #     文書に出てくる要素・属性の名前の表。Get(名前) が $null なら、その名前の要素・属性は文書のどこにも無い。
    #     シートはセルが多く、1 回探すごとに全部のセルを見るので、無いものを探さないように、先にこれを見る
    param($Node)
    $doc = $Node.OwnerDocument
    if ($null -eq $doc) { $doc = $Node }
    return $doc.NameTable
}

# ---------------------------------------------------------------- まとめたブック（書き出し先）


function New-OutputBook {
    param([string] $FilePath)
    $stream = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $settings.NewLineHandling = [System.Xml.NewLineHandling]::Entitize
    $sharedStream = New-Object System.IO.MemoryStream
    $writer = [System.Xml.XmlWriter]::Create($sharedStream, $settings)
    $writer.WriteStartDocument($true)
    $writer.WriteStartElement('', 'sst', $MainNs)
    return [pscustomobject]@{
        Stream = $stream
        Zip = (New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create, $true))
        Counters = @{}                      # パーツ名の連番（フォルダ・種類ごと）
        Defaults = @{}                      # 拡張子 → 種類（[Content_Types].xml）
        Overrides = (New-Object System.Collections.Generic.List[object])
        Rels = (New-Object System.Collections.Generic.List[object])   # ブックのリレーション
        Sheets = (New-Object System.Collections.Generic.List[object])
        DefinedNames = (New-Object System.Collections.Generic.List[string])
        UsedNames = (New-NameMap)           # ブックの名前とテーブル名（同じ名前は使えない）→ 定義の文字
        ExternalLinks = (New-Object System.Collections.Generic.List[string])
        Persons = [ordered]@{}
        Strings = 0
        SharedStream = $sharedStream
        SharedWriter = $writer
        TableId = 0
        ShapeBlock = 0                      # 図形の番号（_x0000_s1025 など）の 1024 ごとの区切り
        Dynamic = $false                    # 動的配列数式があるか
        Checkbox = $false                   # セルのチェックボックスがあるか
        Iterate = $false
        Styles = $null
        ThemePart = $null
    }
}

function Register-ContentType {
    param([string] $Name, [string] $Type)
    $ext = [System.IO.Path]::GetExtension($Name).TrimStart('.').ToLowerInvariant()
    if ($ext -and $ext -ne 'xml') {
        if (-not $script:Out.Defaults.ContainsKey($ext)) { $script:Out.Defaults[$ext] = $Type; return }
        if ($script:Out.Defaults[$ext] -eq $Type) { return }
    }
    $script:Out.Overrides.Add(@($Name, $Type))
}

function Write-OutText {
    param([string] $Name, [string] $Text, [string] $Type)
    $writer = New-Object System.IO.StreamWriter($script:Out.Zip.CreateEntry($Name, [System.IO.Compression.CompressionLevel]::Optimal).Open(), (New-Object System.Text.UTF8Encoding($false)))
    try { $writer.Write($Text) } finally { $writer.Dispose() }
    if ($Type) { Register-ContentType $Name $Type }
}

function Write-OutXml {
    #     書き換えた XML のパーツを書く（文字列にせず、そのまま ZIP に書く）
    param([string] $Name, [System.Xml.XmlDocument] $Doc, [string] $Type)
    $to = $script:Out.Zip.CreateEntry($Name, [System.IO.Compression.CompressionLevel]::Optimal).Open()
    try { Write-XmlStream $Doc $to } finally { $to.Dispose() }
    Register-ContentType $Name $Type
}

function Write-OutEntry {
    #     元のブックのパーツを、中身を変えずに写す
    param($Entry, [string] $Name, [string] $Type)
    $to = $script:Out.Zip.CreateEntry($Name, [System.IO.Compression.CompressionLevel]::Optimal).Open()
    try {
        $from = $Entry.Open()
        try { $from.CopyTo($to) } finally { $from.Dispose() }
    }
    finally { $to.Dispose() }
    Register-ContentType $Name $Type
}

function New-PartName {
    #     元のパーツ名（xl/drawings/drawing1.xml）から、まとめたブックで重ならない名前（xl/drawings/drawing12.xml）を作る
    param([string] $Source)
    $m = [regex]::Match($Source.TrimStart('/'), '^(.*?)\d*(\.[^./]+)?$')
    $key = $m.Groups[1].Value.ToLowerInvariant() + $m.Groups[2].Value.ToLowerInvariant()
    $script:Out.Counters[$key] = 1 + [int]$script:Out.Counters[$key]
    return '{0}{1}{2}' -f $m.Groups[1].Value, $script:Out.Counters[$key], $m.Groups[2].Value
}

function Add-OutRelationship {
    #     ブック（xl/workbook.xml）のリレーションを足し、その Id を返す
    param([string] $Kind, [string] $Target, [string] $Type)
    $id = 'rId{0}' -f ($script:Out.Rels.Count + 1)
    if (-not $Type) { $Type = "$RelNs/$Kind" }
    $script:Out.Rels.Add(@($id, $Type, $Target))
    return $id
}

# ---------------------------------------------------------------- 元のブックを読む


function Read-ContentTypes {
    param($Package)
    $defaults = @{}; $overrides = @{}
    $doc = Read-PartXml -Package $Package -PartName '[Content_Types].xml'
    if ($doc) {
        foreach ($n in $doc.DocumentElement.ChildNodes) {
            if ($n.LocalName -eq 'Default') { $defaults[$n.GetAttribute('Extension').ToLowerInvariant()] = $n.GetAttribute('ContentType') }
            elseif ($n.LocalName -eq 'Override') { $overrides[$n.GetAttribute('PartName').TrimStart('/').ToLowerInvariant()] = $n.GetAttribute('ContentType') }
        }
    }
    return [pscustomobject]@{ Defaults = $defaults; Overrides = $overrides }
}

function Get-PartContentType {
    param($Book, [string] $Part)
    $key = $Part.TrimStart('/').ToLowerInvariant()
    if ($Book.Types.Overrides.ContainsKey($key)) { return $Book.Types.Overrides[$key] }
    $ext = [System.IO.Path]::GetExtension($key).TrimStart('.')
    if ($Book.Types.Defaults.ContainsKey($ext)) { return $Book.Types.Defaults[$ext] }
    return 'application/octet-stream'
}

function Read-ThemeColors {
    #     テーマの色（番号 → RRGGBB）と、見出し・本文のフォント。テーマが無ければ $null
    param($Package, [string] $Part)
    if (-not $Part) { return $null }
    $entry = Get-PackageEntry -Package $Package -PartName $Part
    if ($null -eq $entry) { return $null }
    # ほとんどのブックは同じ（標準の）テーマなので、同じ中身なら前に読んだものを使う
    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
    if ($script:Themes.ContainsKey($xml)) { return $script:Themes[$xml] }
    $doc = Read-PartXml -Package $Package -PartName $Part
    $colors = @{}
    $scheme = $doc.SelectSingleNode("//*[local-name()='clrScheme']")
    if ($null -eq $scheme) { return $null }
    foreach ($n in $scheme.ChildNodes) {
        if ($n.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
        $c = @($n.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })[0]
        if ($null -eq $c) { continue }
        $hex = $c.GetAttribute('lastClr')
        if (-not $hex) { $hex = $c.GetAttribute('val') }
        if ($hex -match '^[0-9A-Fa-f]{6}$') { $colors[$n.LocalName] = $hex.ToUpperInvariant() }
    }
    $fonts = @{}
    foreach ($pair in @(@('majorFont', 'mj'), @('minorFont', 'mn'))) {
        $font = $doc.SelectSingleNode("//*[local-name()='fontScheme']/*[local-name()='$($pair[0])']")
        if ($null -eq $font) { continue }
        foreach ($k in @(@('latin', 'lt'), @('ea', 'ea'))) {
            $face = ''
            $e = $font.SelectSingleNode("*[local-name()='$($k[0])']")
            if ($e) { $face = $e.GetAttribute('typeface') }
            if (-not $face -and $k[0] -eq 'ea') {
                $e = $font.SelectSingleNode("*[local-name()='font'][@script='Jpan']")
                if ($e) { $face = $e.GetAttribute('typeface') }
            }
            $fonts[('+{0}-{1}' -f $pair[1], $k[1])] = $face
        }
    }
    $script:Themes[$xml] = [pscustomobject]@{ Colors = $colors; Fonts = $fonts }
    return $script:Themes[$xml]
}

function Test-SheetSelected {
    param([string] $Name, [string] $State)
    if ($SkipHiddenSheets -and $State -and $State -ne 'visible') { return $false }
    if ($SheetNamePattern -and -not [regex]::IsMatch($Name, $SheetNamePattern, 'IgnoreCase')) { return $false }
    if ($SheetNameExclude -and [regex]::IsMatch($Name, $SheetNameExclude, 'IgnoreCase')) { return $false }
    return $true
}

function Open-SourceBook {
    #     元のブックを開き、シートの一覧・名前・スタイルなどを読む。まとめられないブックは例外にする
    param($File)

    $package = Open-ZipPackage $File.ReadPath
    try {
        $info = Get-WorkbookSheetParts $package
        $doc = $info.Doc
        if ($doc.DocumentElement.NamespaceURI -ne $MainNs) { throw '「Strict Open XML ブック」の形式です。Excel で開き、ふつうの「Excel ブック」で保存し直してください' }
        $rels = $info.Rels
        $theme = @($rels | Where-Object { $_.Kind -eq 'theme' })[0]
        $themePart = $null
        if ($theme) { $themePart = $theme.Target }
        $pr = $doc.SelectSingleNode('/m:workbook/m:workbookPr', $script:Ns)
        $calc = $doc.SelectSingleNode('/m:workbook/m:calcPr', $script:Ns)

        $sheets = New-Object System.Collections.Generic.List[object]
        $sheetIndex = New-NameMap
        foreach ($s in $doc.SelectNodes('/m:workbook/m:sheets/m:sheet', $script:Ns)) {
            $rid = Get-RelationshipIdAttribute $s
            $rel = @($rels | Where-Object { $_.Id -eq $rid })[0]
            $name = $s.GetAttribute('name'); $state = $s.GetAttribute('state')
            $kind = ''
            if ($rel) { $kind = $rel.Kind }
            $sheet = [pscustomobject]@{ Name = $name; State = $state; Kind = $kind; Part = $null; NewName = $null; OutIndex = -1; NewPart = $null; Notes = @() }
            if ($rel) { $sheet.Part = $rel.Target }
            $sheetIndex[$name] = $sheets.Count
            $sheets.Add($sheet)
        }
        return [pscustomobject]@{
            File = $File; No = 0; Package = $package; Doc = $doc; Rels = $rels
            Types = (Read-ContentTypes $package)
            WorkbookPart = $info.WorkbookPart; StylesPart = $info.StylesPart; ThemePart = $themePart
            Theme = (Read-ThemeColors $package $themePart)
            Date1904 = ($pr -and @('1', 'true') -contains $pr.GetAttribute('date1904'))
            CalcId = $(if ($calc) { $calc.GetAttribute('calcId') } else { '' })
            Iterate = ($calc -and @('1', 'true') -contains $calc.GetAttribute('iterate'))
            OldChart = (Test-OldChartBook $package)
            HasMacro = (@($rels | Where-Object { $_.Kind -eq 'vbaProject' }).Count -gt 0)
            Sheets = $sheets; SheetIndex = $sheetIndex
            NameMap = (New-NameMap); BrokenNames = (New-NameMap); LambdaNames = (New-NameMap)
            LinkMap = @{}; PartMap = @{}; BlockMap = @{}; TableNames = @{}
            StringOffset = 0; IsBase = $false; Styles = $null
            ColorMap = $null; Palette = $null; FontsDiffer = $false; Scale = 1.0; DefaultFontDiffers = $false; Mdw = 7
            DynamicCells = @{}; Checkboxes = @{}
        }
    }
    catch { $package.Zip.Dispose(); throw }
}

# ---------------------------------------------------------------- 数式（シート名・名前・外部参照の番号の書き換え）


$script:FormulaRx = Get-FormulaTokenRx

# シートの名前・場所やファイル名を文字で組み立てる数式と、ピボットテーブルを読む数式。シート名が変わると違う値になるため、値だけにする
$script:ValueOnlyRx = New-Object System.Text.RegularExpressions.Regex('\bCELL\("filename"|\bGETPIVOTDATA\(|_xlfn\.SHEETS?\(', 'IgnoreCase')
$script:LinkTextRx = New-Object System.Text.RegularExpressions.Regex('\b(?:INDIRECT|HYPERLINK)\(', 'IgnoreCase')

function Get-SheetQualifier {
    #     数式のシート名（Text。「表紙」や「表紙:一覧」）を、まとめたブックのシート名（'1_表紙'!）にする。
    #     このブックに無いシートなら $null、まとめていないシートなら $script:Missing を立てる
    param([string] $Text)
    $index = $script:Book.SheetIndex
    if ($index.ContainsKey($Text)) {
        $new = $script:Book.Sheets[$index[$Text]].NewName
        if (-not $new) { $script:Missing = $true; return $null }
        return "'{0}'!" -f $new.Replace("'", "''")
    }
    $colon = $Text.IndexOf(':')
    if ($colon -le 0) { return $null }
    $a = $Text.Substring(0, $colon); $b = $Text.Substring($colon + 1)
    if (-not $index.ContainsKey($b)) { return $null }
    if (-not $index.ContainsKey($a)) {
        # 「A1:表紙!B2」のような、範囲の終わりに付いたシート名
        $second = Get-SheetQualifier $b
        if ($null -eq $second) { return $null }
        return $a + ':' + $second
    }
    # 複数のシートにまたがる範囲（表紙:一覧!A1）。間のシートも全部まとめているときだけ、同じ意味になる
    $lo = [math]::Min($index[$a], $index[$b]); $hi = [math]::Max($index[$a], $index[$b])
    for ($i = $lo; $i -le $hi; $i++) { if (-not $script:Book.Sheets[$i].NewName) { $script:Missing = $true; return $null } }
    return "'{0}:{1}'!" -f $script:Book.Sheets[$index[$a]].NewName.Replace("'", "''"), $script:Book.Sheets[$index[$b]].NewName.Replace("'", "''")
}

function Convert-FormulaToken {
    param($Match, [string] $Formula)
    $g = $Match.Groups
    if ($g['t'].Success) {
        # INDIRECT("表紙!A1")・HYPERLINK("#表紙!A1") のような、文字列の中のシート名
        if (-not $script:HasLinkText) { return $Match.Value }
        $m = [regex]::Match($Match.Value, '^"(#?)(?:''((?:[^'']|'''')+)''|([^''!"]+))!')
        if (-not $m.Success) { return $Match.Value }
        $name = $m.Groups[3].Value
        if ($m.Groups[2].Success) { $name = $m.Groups[2].Value.Replace("''", "'") }
        $new = Get-SheetQualifier $name.Replace('""', '"')
        if (-not $new) { return $Match.Value }
        return '"' + $m.Groups[1].Value + $new.Replace('"', '""') + $Match.Value.Substring($m.Length)
    }
    if ($g['q'].Success) {
        $inner = $g['q'].Value.Substring(1, $g['q'].Length - 2).Replace("''", "'")
        $m = [regex]::Match($inner, '^\[(\d+)\](.*)$')
        if ($m.Success) {
            if (-not $script:Book.LinkMap.ContainsKey($m.Groups[1].Value)) { return $Match.Value }
            return "'[{0}]{1}'!" -f $script:Book.LinkMap[$m.Groups[1].Value], $m.Groups[2].Value.Replace("'", "''")
        }
        $new = Get-SheetQualifier $inner
        if ($new) { return $new }
        return $Match.Value
    }
    if ($g['x'].Success) {
        if (-not $script:Book.LinkMap.ContainsKey($g['x'].Value)) { return $Match.Value }
        return '[{0}]{1}!' -f $script:Book.LinkMap[$g['x'].Value], $g['s'].Value
    }
    if ($g['s'].Success) {
        $new = Get-SheetQualifier $g['s'].Value
        if ($new) { return $new }
        return $Match.Value
    }
    if ($g['n'].Success) {
        $name = $g['n'].Value
        if ($script:Book.BrokenNames.ContainsKey($name)) { $script:Missing = $true; return $Match.Value }
        if (-not $script:Book.NameMap.ContainsKey($name)) { return $Match.Value }
        $end = $Match.Index + $Match.Length
        $next = ''
        if ($end -lt $Formula.Length) { $next = $Formula.Substring($end, 1) }
        # 関数の名前・列の範囲（A:A）は、同じつづりの名前があっても書き換えない（LAMBDA の名前は関数のように使う）
        if ($next -eq '(' -and -not $script:Book.LambdaNames.ContainsKey($name)) { return $Match.Value }
        if ($name -match '^[A-Za-z]{1,3}$' -and ($next -eq ':' -or ($Match.Index -gt 0 -and $Formula.Substring($Match.Index - 1, 1) -eq ':'))) { return $Match.Value }
        return $g['z'].Value + $script:Book.NameMap[$name]
    }
    return $Match.Value
}

function Convert-Formula {
    #     数式のシート名・名前・外部参照の番号を、まとめたブックのものにする。
    #     まとめていないシートを参照するときは $null（呼び出し側で、数式を値にする・設定を除くなどする）
    param([string] $Formula)
    if (-not $Formula) { return $Formula }
    if ($Formula.IndexOf('!') -lt 0 -and $Formula.IndexOf('[') -lt 0 -and $script:Book.NameMap.Count -eq 0 -and $script:Book.BrokenNames.Count -eq 0) { return $Formula }
    $script:Missing = $false
    $script:HasLinkText = $script:LinkTextRx.IsMatch($Formula)
    $result = $script:FormulaRx.Replace($Formula, { param($m) Convert-FormulaToken $m $Formula })
    if ($script:Missing) { return $null }
    return $result
}

function Test-ValueOnlyFormula {
    #     シート名を文字で組み立てる数式（INDIRECT("'"&A1&"'!B2") など）・ファイル名やシート名を表示する数式か
    param([string] $Formula)
    if ($script:ValueOnlyRx.IsMatch($Formula)) { return $true }
    return ($Formula.IndexOf('!') -ge 0 -and $script:LinkTextRx.IsMatch($Formula) -and $Formula -match '"''?!')
}

# ---------------------------------------------------------------- リンク先のパス


function Convert-LinkTarget {
    #     元のブックのフォルダからの相対パスのリンク先を、まとめたブックのフォルダからのパスにする
    param([string] $Target)
    if (-not $Target -or $Target -match '^(?:[A-Za-z][A-Za-z0-9+.\-]*:|[\\/#])') { return $Target }
    $dir = [System.IO.Path]::GetDirectoryName($script:Book.File.ReadPath)
    if ([string]::Equals($dir.TrimEnd('\', '/'), $script:OutDir.TrimEnd('\', '/'), [System.StringComparison]::OrdinalIgnoreCase)) { return $Target }
    $path = $Target; $fragment = ''
    $hash = $Target.IndexOf('#')
    if ($hash -ge 0) { $path = $Target.Substring(0, $hash); $fragment = $Target.Substring($hash) }
    try { $full = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($dir, [uri]::UnescapeDataString($path))) } catch { return $Target }
    $from = $script:OutDir.TrimEnd('\', '/') -split '[\\/]'
    $to = $full -split '[\\/]'
    $same = 0
    while ($same -lt $from.Count -and $same -lt $to.Count - 1 -and [string]::Equals($from[$same], $to[$same], [System.StringComparison]::OrdinalIgnoreCase)) { $same++ }
    $escape = { param([string] $s) $s.Replace('%', '%25').Replace(' ', '%20').Replace('#', '%23') }
    # 別のドライブ・別のサーバーなら、フルパスにする
    $minimum = 1
    if ($full.StartsWith('\\')) { $minimum = 4 }
    if ($same -lt $minimum) { return 'file:///' + (& $escape $full) + $fragment }
    $parts = @(@('..') * ($from.Count - $same)) + @($to[$same..($to.Count - 1)])
    return (& $escape ($parts -join '/')) + $fragment
}

# ---------------------------------------------------------------- 色（テーマが違うブックの色を、見た目のまま固定の色にする）


function Set-BookColors {
    #     まとめたブックのテーマ・色の並びと違う色を調べる（ColorMap・Palette・FontsDiffer）
    param($Book, $BaseTheme, $BasePalette)
    $names = @('lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink')
    $Book.ColorMap = @{}
    if ($Book.Theme -and $BaseTheme) {
        for ($i = 0; $i -lt $names.Count; $i++) {
            $c = $Book.Theme.Colors[$names[$i]]
            if ($c -and $c -ne $BaseTheme.Colors[$names[$i]]) { $Book.ColorMap["$i"] = $c; $Book.ColorMap[$names[$i]] = $c }
        }
        foreach ($k in $Book.Theme.Fonts.Keys) { if ($Book.Theme.Fonts[$k] -ne $BaseTheme.Fonts[$k]) { $Book.FontsDiffer = $true } }
    }
    $Book.Palette = @{}
    $own = $Book.Styles.Palette
    for ($i = 0; $i -lt 64; $i++) {
        if ($i -lt $own.Count -and $own[$i] -ne $BasePalette[$i]) { $Book.Palette["$i"] = $own[$i] }
    }
}

function Convert-SheetColors {
    #     セルの書式・条件付き書式などの色（theme・indexed）
    param($Node)
    if ($script:Book.ColorMap.Count -eq 0 -and $script:Book.Palette.Count -eq 0) { return }
    $names = Get-NameTable $Node
    if ($script:Book.ColorMap.Count -gt 0 -and $names.Get('theme')) {
        foreach ($c in (Select-Nodes $Node './/*[@theme]')) {
            $hex = $script:Book.ColorMap[$c.GetAttribute('theme')]
            if (-not $hex) { continue }
            $c.RemoveAttribute('theme')
            $c.SetAttribute('rgb', "FF$hex")
        }
    }
    if ($script:Book.Palette.Count -gt 0 -and $names.Get('indexed')) {
        foreach ($c in (Select-Nodes $Node './/*[@indexed]')) {
            $hex = $script:Book.Palette[$c.GetAttribute('indexed')]
            if (-not $hex) { continue }
            $c.RemoveAttribute('indexed')
            $c.SetAttribute('rgb', "FF$hex")
        }
    }
}

function Convert-DrawingColors {
    #     図形・グラフの色（schemeClr）とフォント（+mn-ea など）
    param($Doc)
    if ($script:Book.ColorMap.Count -gt 0) {
        $alias = @{ tx1 = 'dk1'; bg1 = 'lt1'; tx2 = 'dk2'; bg2 = 'lt2' }
        foreach ($c in (Select-Nodes $Doc '//a:schemeClr')) {
            $name = $c.GetAttribute('val')
            if ($alias.ContainsKey($name)) { $name = $alias[$name] }
            $hex = $script:Book.ColorMap[$name]
            if (-not $hex) { continue }
            $new = $Doc.CreateElement($c.Prefix, 'srgbClr', $DrawNs)
            $new.SetAttribute('val', $hex)
            while ($c.FirstChild) { [void]$new.AppendChild($c.FirstChild) }
            [void]$c.ParentNode.ReplaceChild($new, $c)
        }
    }
    if ($script:Book.FontsDiffer) {
        foreach ($f in (Select-Nodes $Doc "//a:*[starts-with(@typeface, '+m')]")) {
            $face = $script:Book.Theme.Fonts[$f.GetAttribute('typeface')]
            if ($face) { $f.SetAttribute('typeface', $face) }
        }
    }
}

# ---------------------------------------------------------------- スタイル（使っている書式だけを、1 つの styles.xml にまとめる）


function Read-BookStyles {
    #     元のブックの styles.xml を、番号で引けるようにする
    param($Package, [string] $Part)
    $doc = $null
    if ($Part) { $doc = Read-PartXmlForEdit -Package $Package -PartName $Part }
    $mdw = Get-MaxDigitWidth -Doc $doc
    if ($null -eq $doc) {
        $doc = New-Object System.Xml.XmlDocument
        $doc.LoadXml(('<styleSheet xmlns="{0}"><fonts><font><sz val="11"/><name val="游ゴシック"/><family val="3"/><charset val="128"/></font></fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' -f $MainNs) +
            '<borders><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
            '<cellStyles><cellStyle name="標準" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
    }
    $s = [pscustomobject]@{ Doc = $doc; Items = @{}; Formats = @{}; Palette = (Get-IndexedColors); Maps = @{}; Mdw = $mdw }
    foreach ($k in @('fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles')) {
        $s.Items[$k] = @($doc.SelectNodes("/m:styleSheet/m:$k/m:*", $script:Ns))
        $s.Maps[$k] = @{}
    }
    foreach ($n in $doc.SelectNodes('/m:styleSheet/m:numFmts/m:numFmt', $script:Ns)) { $s.Formats[$n.GetAttribute('numFmtId')] = $n.GetAttribute('formatCode') }
    $custom = @($doc.SelectNodes('/m:styleSheet/m:colors/m:indexedColors/m:rgbColor', $script:Ns))
    if ($custom.Count -gt 0) {
        $s.Palette = @($custom | ForEach-Object { $rgb = $_.GetAttribute('rgb').ToUpperInvariant(); if ($rgb.Length -gt 6) { $rgb.Substring($rgb.Length - 6) } else { $rgb } })
    }
    return $s
}

function New-KeyTable {
    #     文字をそのまま（大文字小文字を区別して）比べる表
    return , (New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal))
}

function New-OutputStyles {
    #     最初のブックの styles.xml を、まとめたブックのスタイルの土台にする
    param($BaseStyles)
    $doc = $BaseStyles.Doc
    foreach ($n in (Select-Nodes $doc '//m:xf[m:extLst]')) { Convert-XfExtension $n }
    foreach ($n in (Select-Nodes $doc '//m:dxf/m:extLst')) { Remove-Node $n }
    $out = [pscustomobject]@{ Doc = $doc; Containers = @{}; Keys = @{}; Counts = @{}; FormatIds = (New-KeyTable); Formats = @{}; NextFormat = 164; StyleByBuiltin = @{}; StyleByName = (New-NameMap); TableStyles = (New-NameMap); XfKeys = (New-KeyTable) }
    $order = @('numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst')
    for ($i = 0; $i -lt $order.Count - 2; $i++) {
        $k = $order[$i]
        $e = $doc.SelectSingleNode("/m:styleSheet/m:$k", $script:Ns)
        if ($null -eq $e) {
            $e = $doc.CreateElement($doc.DocumentElement.Prefix, $k, $MainNs)
            $before = $null
            for ($j = $i + 1; $j -lt $order.Count -and -not $before; $j++) { $before = $doc.SelectSingleNode("/m:styleSheet/m:$($order[$j])", $script:Ns) }
            [void]$doc.DocumentElement.InsertBefore($e, $before)
        }
        $out.Containers[$k] = $e
        $out.Keys[$k] = New-KeyTable
        $n = 0
        foreach ($item in $e.ChildNodes) {
            if ($item.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
            $key = $item.OuterXml
            if (-not $out.Keys[$k].ContainsKey($key)) { $out.Keys[$k][$key] = $n }
            $n++
        }
        $out.Counts[$k] = $n
    }
    foreach ($id in $BaseStyles.Formats.Keys) {
        $out.Formats[$id] = $BaseStyles.Formats[$id]
        if (-not $out.FormatIds.ContainsKey($BaseStyles.Formats[$id])) { $out.FormatIds[$BaseStyles.Formats[$id]] = $id }
        $n = 0
        if ([int]::TryParse($id, [ref]$n) -and $n -ge $out.NextFormat) { $out.NextFormat = $n + 1 }
    }
    foreach ($c in $BaseStyles.Items['cellStyles']) {
        $xfId = $c.GetAttribute('xfId')
        if ($c.GetAttribute('builtinId')) { $out.StyleByBuiltin[$c.GetAttribute('builtinId') + '/' + $c.GetAttribute('iLevel')] = $xfId }
        $out.StyleByName[$c.GetAttribute('name')] = $xfId
    }
    foreach ($t in $BaseStyles.Items['tableStyles']) { $out.TableStyles[$t.GetAttribute('name')] = $true }
    return $out
}

function Add-StyleItem {
    #     スタイルの部品を足し、その番号を返す（同じものがあれば、その番号。-Always なら必ず足す）
    param([string] $Kind, $Node, [switch] $Always)
    $styles = $script:Out.Styles
    $key = $Node.OuterXml
    if (-not $Always -and $styles.Keys[$Kind].ContainsKey($key)) { return $styles.Keys[$Kind][$key] }
    [void]$styles.Containers[$Kind].AppendChild($Node)
    $index = $styles.Counts[$Kind]
    $styles.Counts[$Kind] = $index + 1
    if (-not $styles.Keys[$Kind].ContainsKey($key)) { $styles.Keys[$Kind][$key] = $index }
    return $index
}

function Add-StyleXml {
    #     XML の文字列で書いたスタイルの部品を足す（目次のシートの書式）
    param([string] $Kind, [string] $Xml)
    $fragment = $script:Out.Styles.Doc.CreateDocumentFragment()
    $fragment.InnerXml = $Xml -replace '^<(\w+)', ('<$1 xmlns="{0}"' -f $MainNs)
    return Add-StyleItem $Kind $fragment.FirstChild
}

function Get-MergedFormat {
    #     表示形式の番号
    param([string] $Id)
    $own = $script:Book.Styles.Formats
    if ($script:Book.IsBase -or -not $Id -or -not $own.ContainsKey($Id)) { return $Id }
    $styles = $script:Out.Styles
    $code = $own[$Id]
    if ($styles.FormatIds.ContainsKey($code)) { return $styles.FormatIds[$code] }
    $new = $Id
    if ([int]$Id -ge 164 -or $styles.Formats.ContainsKey($Id)) { $new = [string]$styles.NextFormat; $styles.NextFormat++ }
    $e = $styles.Doc.CreateElement($styles.Doc.DocumentElement.Prefix, 'numFmt', $MainNs)
    $e.SetAttribute('numFmtId', $new)
    $e.SetAttribute('formatCode', $code)
    [void]$styles.Containers['numFmts'].AppendChild($e)
    $styles.Counts['numFmts']++
    $styles.Formats[$new] = $code
    $styles.FormatIds[$code] = $new
    return $new
}

function Get-MergedStylePart {
    #     フォント・塗りつぶし・罫線・差分の書式（dxf）の番号
    param([string] $Kind, [string] $Index)
    if ($script:Book.IsBase -or $Index -eq '') { return $Index }
    $map = $script:Book.Styles.Maps[$Kind]
    if ($map.ContainsKey($Index)) { return $map[$Index] }
    $items = $script:Book.Styles.Items[$Kind]
    $i = 0
    if (-not [int]::TryParse($Index, [ref]$i) -or $i -ge $items.Count) {
        # 番号が範囲の外（壊れたスタイル）なら、書式なしにする
        if ($Kind -eq 'dxfs') { return [string](Add-StyleXml 'dxfs' '<dxf/>') }
        return '0'
    }
    # 書き換えるところが無く、同じものがもうあれば、写しを作らずにその番号を使う（ブックが違っても、ほとんどは同じ書式）
    $xml = $items[$i].OuterXml
    $same = $script:Out.Styles.Keys[$Kind][$xml]
    if ($null -ne $same -and -not $xml.Contains('extLst') -and ($script:Book.ColorMap.Count -eq 0 -or -not $xml.Contains('theme')) -and
        ($script:Book.Palette.Count -eq 0 -or -not $xml.Contains('indexed')) -and (-not $script:Book.FontsDiffer -or -not $xml.Contains('scheme'))) {
        $map[$Index] = [string]$same
        return $map[$Index]
    }
    $node = $script:Out.Styles.Doc.ImportNode($items[$i], $true)
    foreach ($n in (Select-Nodes $node './m:extLst')) { Remove-Node $n }
    Convert-SheetColors $node
    if ($script:Book.FontsDiffer) { foreach ($n in (Select-Nodes $node './m:scheme')) { Remove-Node $n } }
    $map[$Index] = [string](Add-StyleItem $Kind $node)
    return $map[$Index]
}

function Convert-XfExtension {
    #     セルの書式の付加情報（別のパーツを参照する）。セルのチェックボックスだけを引き継ぐ
    param($Xf)
    if (-not $Xf.HasChildNodes) { return }
    foreach ($ext in (Select-Nodes $Xf './m:extLst/m:ext')) {
        $c = $ext.SelectSingleNode("*[local-name()='xfComplement']")
        if ($c -and $script:Book.Checkboxes.ContainsKey($c.GetAttribute('i'))) { $c.SetAttribute('i', '0'); $script:Out.Checkbox = $true } else { Remove-Node $ext }
    }
    foreach ($n in (Select-Nodes $Xf './m:extLst[not(m:ext)]')) { Remove-Node $n }
}

function Get-MergedXfNumbers {
    #     xf の番号（表示形式・フォント・塗りつぶし・罫線の順）の、まとめたブックでの番号
    param($Source)
    $own = $script:Book.Styles
    $v = $Source.GetAttribute('numFmtId')
    if ($own.Formats.ContainsKey($v)) { Get-MergedFormat $v } else { $v }
    foreach ($pair in @(@('fontId', 'fonts'), @('fillId', 'fills'), @('borderId', 'borders'))) {
        $v = $Source.GetAttribute($pair[0])
        if (-not $v) { $v = '0' }
        $new = $own.Maps[$pair[1]][$v]
        if ($null -eq $new) { $new = Get-MergedStylePart $pair[1] $v }
        $new
    }
}

function Convert-XfNode {
    #     xf の番号を、まとめたブックのもの（Get-MergedXfNumbers の結果）にした写し
    param($Source, $Numbers)
    $node = $script:Out.Styles.Doc.ImportNode($Source, $true)
    Convert-XfExtension $node
    $node.SetAttribute('numFmtId', $Numbers[0])
    $node.SetAttribute('fontId', $Numbers[1])
    $node.SetAttribute('fillId', $Numbers[2])
    $node.SetAttribute('borderId', $Numbers[3])
    return $node
}

function Get-MergedCellStyle {
    #     セルのスタイル（標準・見出し 1 など）の番号。同じスタイルがあればそれを使い、無ければ足す
    param([string] $XfId)
    $own = $script:Book.Styles
    if (-not $XfId) { $XfId = '0' }
    if ($own.Maps['cellStyles'].ContainsKey($XfId)) { return $own.Maps['cellStyles'][$XfId] }
    $styles = $script:Out.Styles
    $result = '0'
    $style = @($own.Items['cellStyles'] | Where-Object { $_.GetAttribute('xfId') -eq $XfId })[0]
    $i = [int]$XfId
    if ($style -and $i -lt $own.Items['cellStyleXfs'].Count) {
        $name = $style.GetAttribute('name')
        $builtin = $style.GetAttribute('builtinId')
        if ($builtin -and $styles.StyleByBuiltin.ContainsKey($builtin + '/' + $style.GetAttribute('iLevel'))) { $result = $styles.StyleByBuiltin[$builtin + '/' + $style.GetAttribute('iLevel')] }
        elseif ($styles.StyleByName.ContainsKey($name)) { $result = $styles.StyleByName[$name] }
        else {
            $result = [string](Add-StyleItem 'cellStyleXfs' (Convert-XfNode $own.Items['cellStyleXfs'][$i] @(Get-MergedXfNumbers $own.Items['cellStyleXfs'][$i])) -Always)
            $node = $styles.Doc.ImportNode($style, $true)
            foreach ($n in (Select-Nodes $node './m:extLst')) { Remove-Node $n }
            $node.SetAttribute('xfId', $result)
            [void](Add-StyleItem 'cellStyles' $node -Always)
            $styles.StyleByName[$name] = $result
            if ($builtin) { $styles.StyleByBuiltin[$builtin + '/' + $style.GetAttribute('iLevel')] = $result }
        }
    }
    $own.Maps['cellStyles'][$XfId] = $result
    return $result
}

function Get-MergedXf {
    #     セルの書式（s 属性）の番号
    param([string] $Index)
    $own = $script:Book.Styles
    $map = $own.Maps['cellXfs']
    if ($map.ContainsKey($Index)) { return $map[$Index] }
    $i = 0
    $result = '0'
    if ([int]::TryParse($Index, [ref]$i) -and $i -lt $own.Items['cellXfs'].Count) {
        $source = $own.Items['cellXfs'][$i]
        $numbers = @(Get-MergedXfNumbers $source)
        $xfId = $source.GetAttribute('xfId')
        $style = $own.Maps['cellStyles'][$xfId]
        if ($null -eq $style) { $style = Get-MergedCellStyle $xfId }
        $numbers += $style
        # 元の xf と番号が同じなら、結果も同じ（ブックが違っても、ほとんどは同じ書式）。付加情報があるものは、ブックによって変わるので除く
        $xml = $source.OuterXml
        $key = ''
        if (-not $xml.Contains('extLst')) { $key = ($numbers -join '/') + $xml }
        if ($key -and $script:Out.Styles.XfKeys.ContainsKey($key)) { $result = $script:Out.Styles.XfKeys[$key] }
        else {
            $node = Convert-XfNode $source $numbers
            $node.SetAttribute('xfId', $numbers[4])
            # スタイル（標準など）の中身はブックごとに違うことがあるので、このセルの書式をそのまま使うと書く
            foreach ($a in @('applyNumberFormat', 'applyFont', 'applyFill', 'applyBorder', 'applyAlignment', 'applyProtection')) { $node.SetAttribute($a, '1') }
            $result = [string](Add-StyleItem 'cellXfs' $node)
            if ($key) { $script:Out.Styles.XfKeys[$key] = $result }
        }
    }
    $map[$Index] = $result
    return $result
}

function Add-TableStyle {
    #     ブック独自のテーブルのスタイル
    param([string] $Name)
    if ($script:Book.IsBase -or -not $Name -or $script:Out.Styles.TableStyles.ContainsKey($Name)) { return }
    $source = @($script:Book.Styles.Items['tableStyles'] | Where-Object { $_.GetAttribute('name') -eq $Name })[0]
    if ($null -eq $source) { return }
    $node = $script:Out.Styles.Doc.ImportNode($source, $true)
    foreach ($e in (Select-Nodes $node './m:tableStyleElement[@dxfId]')) { $e.SetAttribute('dxfId', (Get-MergedStylePart 'dxfs' $e.GetAttribute('dxfId'))) }
    [void](Add-StyleItem 'tableStyles' $node -Always)
    $script:Out.Styles.TableStyles[$Name] = $true
}

# ---------------------------------------------------------------- 名前の定義とテーブルの名前


function Get-UniqueName {
    #     ほかのブックと重なる名前・テーブル名を「名前_2」のように変える
    param([string] $Name)
    $candidate = $Name
    for ($n = $script:Book.No; $script:Out.UsedNames.ContainsKey($candidate); $n++) { $candidate = '{0}_{1}' -f $Name, $n }
    return $candidate
}

function Set-BookNames {
    #     このブックのテーブルと名前の定義の、まとめたブックでの名前を決め、名前の定義を書き換えて足す
    $book = $script:Book
    foreach ($sheet in $book.Sheets) {
        if (-not $sheet.Part) { continue }
        foreach ($rel in (Get-PartRelationships -Package $book.Package -PartName $sheet.Part)) {
            if ($rel.Kind -ne 'table') { continue }
            $doc = Read-PartXml -Package $book.Package -PartName $rel.Target
            if ($null -eq $doc) { continue }
            $name = $doc.DocumentElement.GetAttribute('displayName')
            # まとめていないシートのテーブルを使う数式は、値にする
            if (-not $sheet.NewName) { $book.BrokenNames[$name] = $true; continue }
            $new = Get-UniqueName $name
            $script:Out.UsedNames[$new] = 'テーブル'
            $book.TableNames[$rel.Target.ToLowerInvariant()] = $new
            if ($new -ne $name) { $book.NameMap[$name] = $new; $sheet.Notes = @($sheet.Notes) + "テーブルの名前を変えた: $name → $new" }
        }
    }

    $items = New-Object System.Collections.Generic.List[object]
    foreach ($n in $book.Doc.SelectNodes('/m:workbook/m:definedNames/m:definedName', $script:Ns)) {
        # マクロの名前（VBA・Excel 4.0 マクロ）は引き継がない
        if (@('vbProcedure', 'macro', 'xlm', 'function' | Where-Object { @('1', 'true') -contains $n.GetAttribute($_) }).Count -gt 0) { continue }
        $name = $n.GetAttribute('name'); $local = $n.GetAttribute('localSheetId'); $text = $n.InnerText
        $item = [pscustomobject]@{ Node = $n; Name = $name; NewName = $name; Local = $local; Text = $text; Skip = $false }
        if ($local -ne '') {
            $i = 0
            if (-not [int]::TryParse($local, [ref]$i) -or $i -ge $book.Sheets.Count -or -not $book.Sheets[$i].NewName) { continue }
            $item.Local = $book.Sheets[$i].OutIndex
        }
        else {
            if ($script:Out.UsedNames.ContainsKey($name) -and $text.IndexOf('!') -lt 0 -and $script:Out.UsedNames[$name] -eq $text) { continue }
            $item.NewName = Get-UniqueName $name
            $script:Out.UsedNames[$item.NewName] = $text
            if ($text -match '^_xlfn\.LAMBDA\(') { $book.LambdaNames[$name] = $true }
            if ($item.NewName -ne $name) {
                $book.NameMap[$name] = $item.NewName
                if (@('1', 'true') -notcontains $n.GetAttribute('hidden')) { Add-Note "名前の定義を変えた: $name → $($item.NewName)" }
            }
        }
        $items.Add($item)
    }
    # まとめていないシートを指す名前は除く。その名前を使う名前も除くので、増えなくなるまで繰り返す
    do {
        $again = $false
        foreach ($item in $items) {
            if ($item.Skip -or $null -ne (Convert-Formula $item.Text)) { continue }
            $item.Skip = $true
            if ($item.Name -notlike '_xlnm.*') { $book.BrokenNames[$item.Name] = $true; $again = $true; Add-Note 'まとめていないシートを指す名前の定義を除いた' }
        }
    } while ($again)
    foreach ($item in $items) {
        if ($item.Skip) { continue }
        $text = Convert-Formula $item.Text
        # 壊れた印刷範囲などは、書くと Excel が修復を求めることがある
        if ($item.Name -like '_xlnm.*' -and $text -match '#REF!') { continue }
        $attributes = ''
        if ($item.Local -is [int]) { $attributes += ' localSheetId="{0}"' -f $item.Local }
        if (@('1', 'true') -contains $item.Node.GetAttribute('hidden')) { $attributes += ' hidden="1"' }
        $comment = $item.Node.GetAttribute('comment')
        if ($comment) { $attributes += ' comment="{0}"' -f (ConvertTo-XmlText $comment) }
        $script:Out.DefinedNames.Add(('<definedName name="{0}"{1}>{2}</definedName>' -f (ConvertTo-XmlText $item.NewName), $attributes, (ConvertTo-XmlText $text)))
    }
}

# ---------------------------------------------------------------- パーツ（図形・画像・グラフ・コメント・テーブルなど）を写す


function Get-MergedShapeId {
    #     図形の番号（_x0000_s1025 など）。ブックごとに 1024 ごとの区切りを割り当て直し、ほかのブックのシートと重ならないようにする
    param([int] $Id)
    return (Get-MergedShapeBlock ([math]::Floor($Id / 1024))) * 1024 + ($Id % 1024)
}

function Get-MergedShapeBlock {
    param([int] $Block)
    if (-not $script:Book.BlockMap.ContainsKey($Block)) {
        $script:Out.ShapeBlock++
        $script:Book.BlockMap[$Block] = $script:Out.ShapeBlock
    }
    return $script:Book.BlockMap[$Block]
}

function Convert-VmlText {
    #     コメントの枠・フォームのボタンなどの古い形式の図形（VML）。XML として正しくないことがあるため、文字列のまま書き換える
    param([string] $Text)
    $Text = [regex]::Replace($Text, '(<o:idmap\b[^>]*?\bdata=")([\d,\s]+)(")', {
            param($m)
            $blocks = @($m.Groups[2].Value -split ',' | Where-Object { $_.Trim() } | ForEach-Object { Get-MergedShapeBlock ([int]$_.Trim()) })
            $m.Groups[1].Value + ($blocks -join ',') + $m.Groups[3].Value
        })
    $Text = [regex]::Replace($Text, '_x0000_s(\d+)', { param($m) '_x0000_s{0}' -f (Get-MergedShapeId ([int]$m.Groups[1].Value)) })
    $Text = [regex]::Replace($Text, '<x:FmlaMacro>[^<]*</x:FmlaMacro>\s*', '')
    return [regex]::Replace($Text, '<x:(Fmla\w+)>([^<]*)</x:\1>', {
            param($m)
            $f = Convert-Formula ([System.Net.WebUtility]::HtmlDecode($m.Groups[2].Value))
            if ($null -eq $f) { return '' }
            '<x:{0}>{1}</x:{0}>' -f $m.Groups[1].Value, (ConvertTo-XmlText $f)
        })
}

function Convert-DrawingPart {
    param($Doc)
    # スライサー・タイムラインの枠
    foreach ($g in (Select-Nodes $Doc "//a:graphicData[contains(@uri, 'slicer')]")) {
        $anchor = $g
        while ($anchor -and $anchor.LocalName -notlike '*Anchor') { $anchor = $anchor.ParentNode }
        if ($anchor) { Remove-Node $anchor }
        Add-Note 'スライサー・タイムラインを除いた'
    }
    foreach ($n in (Select-Nodes $Doc '//*[@macro]')) { if ($n.GetAttribute('macro')) { $n.SetAttribute('macro', '') } }
    foreach ($n in (Select-Nodes $Doc '//*[@textlink]')) {
        if (-not $n.GetAttribute('textlink')) { continue }
        $f = Convert-Formula $n.GetAttribute('textlink')
        if ($null -eq $f) { $n.RemoveAttribute('textlink'); Add-Note '図形とセルのつながりを除いた（まとめていないシートを参照。文字は残る）' } else { $n.SetAttribute('textlink', $f) }
    }
    foreach ($n in (Select-Nodes $Doc "//*[local-name()='cameraTool']")) {
        $f = Convert-Formula $n.GetAttribute('cellRange')
        if ($null -eq $f) { Remove-Node $n } else { $n.SetAttribute('cellRange', $f) }
    }
    foreach ($n in (Select-Nodes $Doc "//@spid")) {
        $m = [regex]::Match($n.Value, '^_x0000_s(\d+)$')
        if ($m.Success) { $n.Value = '_x0000_s{0}' -f (Get-MergedShapeId ([int]$m.Groups[1].Value)) }
    }
    Convert-DrawingColors $Doc
}

# グラフの要素の並び順（ファイル形式の定義のとおり）。「名前=値」は、Excel 2007 の書き方で省略したときの意味。
# キーは要素の名前。系列（ser）だけは「グラフの種類/ser」
$script:OldChartDefaults = & {
    $labels = 'numFmt spPr txPr dLblPos showLegendKey=0 showVal=0 showCatName=0 showSerName=0 showPercent=0 showBubbleSize=0 separator'
    $axis = 'axId scaling delete=0 axPos majorGridlines minorGridlines title numFmt majorTickMark=out minorTickMark=none tickLblPos spPr txPr crossAx crosses crossesAt'
    $lineSer = 'idx order tx spPr marker dPt dLbls trendline errBars cat val xVal yVal smooth=0 extLst'
    $barSer = 'idx order tx spPr invertIfNegative=0 pictureOptions dPt dLbls trendline errBars cat val shape extLst'
    $area = 'grouping varyColors=0 ser dLbls dropLines gapDepth axId extLst'
    $bar = 'barDir grouping varyColors=0 ser dLbls gapWidth gapDepth overlap serLines shape axId extLst'
    $pie = 'ofPieType varyColors=0 ser dLbls gapWidth splitType splitPos custSplit secondPieSize serLines firstSliceAng holeSize extLst'
    $surface = 'wireframe=0 ser bandFmts axId extLst'
    $orders = @{
        chartSpace = 'date1904=0 lang roundedCorners=0 style clrMapOvr pivotSource protection chart spPr txPr externalData printSettings userShapes extLst'
        chart = 'title autoTitleDeleted=0 pivotFmts view3D floor sideWall backWall plotArea legend plotVisOnly=0 dispBlanksAs=gap showDLblsOverMax=0 extLst'
        view3D = 'rotX hPercent rotY depthPercent rAngAx=0 perspective extLst'
        title = 'tx layout overlay=0 spPr txPr extLst'
        legend = 'legendPos legendEntry layout overlay=0 spPr txPr extLst'
        dLbls = "dLbl delete $labels showLeaderLines=0 leaderLines extLst"; dLbl = "idx delete layout tx $labels extLst"
        dPt = 'idx invertIfNegative=0 marker bubble3D=0 explosion spPr pictureOptions extLst'
        trendline = 'name spPr trendlineType order period forward backward intercept dispRSqr=0 dispEq=0 trendlineLbl extLst'
        errBars = 'errDir errBarType errValType noEndCap=0 plus minus val spPr extLst'
        dTable = 'showHorzBorder=0 showVertBorder=0 showOutline=0 showKeys=0 spPr txPr extLst'
        catAx = "$axis auto=0 lblAlgn lblOffset tickLblSkip tickMarkSkip noMultiLvlLbl=0 extLst"
        dateAx = "$axis auto=0 lblOffset baseTimeUnit majorUnit majorTimeUnit minorUnit minorTimeUnit extLst"
        serAx = "$axis tickLblSkip tickMarkSkip extLst"; valAx = "$axis crossBetween majorUnit minorUnit dispUnits extLst"
        'lineChart/ser' = $lineSer; 'line3DChart/ser' = $lineSer; 'scatterChart/ser' = $lineSer; 'barChart/ser' = $barSer; 'bar3DChart/ser' = $barSer
        'bubbleChart/ser' = 'idx order tx spPr invertIfNegative=0 dPt dLbls trendline errBars xVal yVal bubbleSize bubble3D=0 extLst'
        lineChart = 'grouping varyColors=0 ser dLbls dropLines hiLowLines upDownBars marker=0 smooth=0 axId extLst'
        scatterChart = 'scatterStyle varyColors=0 ser dLbls axId extLst'; radarChart = 'radarStyle varyColors=0 ser dLbls axId extLst'
        line3DChart = $area; areaChart = $area; area3DChart = $area; barChart = $bar; bar3DChart = $bar
        pieChart = $pie; pie3DChart = $pie; doughnutChart = $pie; ofPieChart = $pie; surfaceChart = $surface; surface3DChart = $surface
        bubbleChart = 'varyColors=0 ser dLbls bubble3D=0 bubbleScale showNegBubbles=0 sizeRepresents axId extLst'
    }
    $map = @{}
    foreach ($key in $orders.Keys) {
        $place = @{}; $values = [ordered]@{}
        foreach ($word in $orders[$key].Split(' ')) {
            $name, $value = $word.Split('=')
            $place[$name] = $place.Count
            if ($value) { $values[$name] = $value }
        }
        $map[$key] = [pscustomobject]@{ Place = $place; Values = $values }
    }
    $map
}

function Test-OldChartBook {
    #     Excel 2007 の書き方のブックか（docProps/app.xml の AppVersion が 12。同じ書き方をするほかのソフトも、この番号を書く）
    param($Package)
    try { $doc = Read-PartXml -Package $Package -PartName 'docProps/app.xml' } catch { return $false }
    if ($null -eq $doc) { return $false }
    $version = $doc.DocumentElement.SelectSingleNode("*[local-name()='AppVersion']")
    return ($null -ne $version -and $version.InnerText.Trim() -match '^12(\.|$)')
}

function Add-OldChartDefaults {
    #     Excel 2007 の書き方のグラフで省略されている設定を、書き足す。
    #     省略したときの意味は、ブックを作った Excel の版で変わる（2007 は「しない」、あとの版は「する」）。まとめたブックは 2007 のものではないので、
    #     そのまま写すと、ラベルに系列名や凡例の印が付き、空のセルが 0 の点になる
    param($Doc)
    foreach ($node in (Select-Nodes $Doc '//c:*')) {
        $key = $node.LocalName
        if ($key -eq 'ser') { $key = $node.ParentNode.LocalName + '/ser' }
        $spec = $script:OldChartDefaults[$key]
        if ($null -eq $spec) { continue }
        $children = @($node.ChildNodes | Where-Object { $_.NamespaceURI -eq $ChartNs })
        $names = @($children | ForEach-Object { $_.LocalName })
        if ($key -like 'dLbl*' -and $names -contains 'delete') { continue }   # 消したラベルには、ほかの設定を書けない
        foreach ($name in $spec.Values.Keys) {
            if ($names -contains $name) { continue }
            if ($name -eq 'showLeaderLines' -and $null -eq $node.SelectSingleNode('ancestor::c:pieChart | ancestor::c:pie3DChart | ancestor::c:ofPieChart | ancestor::c:doughnutChart', $script:Ns)) { continue }
            $new = $Doc.CreateElement($node.Prefix, $name, $ChartNs)
            $new.SetAttribute('val', $spec.Values[$name])
            $place = $spec.Place[$name]
            $next = $null
            foreach ($c in $node.ChildNodes) { if ($c.NamespaceURI -eq $ChartNs -and $spec.Place[$c.LocalName] -gt $place) { $next = $c; break } }
            [void]$node.InsertBefore($new, $next)
        }
    }
}

function Convert-ChartPart {
    param($Doc)
    if ($script:Book.OldChart) { Add-OldChartDefaults $Doc }
    foreach ($n in (Select-Nodes $Doc '//c:pivotSource | //c:pivotFmts')) { Remove-Node $n }
    foreach ($n in (Select-Nodes $Doc "//*[local-name()='pivotOptions']")) { Remove-Node $n.ParentNode }
    foreach ($n in (Select-Nodes $Doc "//*[local-name()='f' or local-name()='sqref'][not(*)]")) {
        $f = Convert-Formula $n.InnerText
        if ($null -ne $f) { $n.InnerText = $f; continue }
        # まとめていないシートを参照するグラフは、保存してある値のグラフにする（strRef・numRef → 値そのもの）
        Add-Note 'グラフの元の表を、保存してある値にした（まとめていないシートを参照）'
        $ref = $n.ParentNode
        $cache = @($ref.ChildNodes | Where-Object { $_.LocalName -like '*Cache' })[0]
        if ($ref.NamespaceURI -ne $ChartNs -or $null -eq $cache) { $n.InnerText = '#REF!'; continue }
        if ($ref.ParentNode.LocalName -eq 'tx') {
            $v = $Doc.CreateElement($ref.Prefix, 'v', $ChartNs)
            $v.InnerText = (@($cache.SelectNodes('.//c:v', $script:Ns) | ForEach-Object { $_.InnerText }) -join ' ')
            if ($ref.ParentNode.ParentNode.LocalName -ne 'ser') { $n.InnerText = '#REF!'; continue }
            [void]$ref.ParentNode.ReplaceChild($v, $ref)
            continue
        }
        if ($ref.LocalName -notmatch '^(str|num)Ref$') { $n.InnerText = '#REF!'; continue }
        $literal = $Doc.CreateElement($ref.Prefix, ($ref.LocalName -replace 'Ref$', 'Lit'), $ChartNs)
        while ($cache.FirstChild) { [void]$literal.AppendChild($cache.FirstChild) }
        [void]$ref.ParentNode.ReplaceChild($literal, $ref)
    }
    Convert-DrawingColors $Doc
}

function Convert-TablePart {
    param($Doc, [string] $Part)
    $table = $Doc.DocumentElement
    $script:Out.TableId++
    $table.SetAttribute('id', [string]$script:Out.TableId)
    $new = $script:Book.TableNames[$Part.ToLowerInvariant()]
    if ($new) { $table.SetAttribute('name', $new); $table.SetAttribute('displayName', $new) }
    # 外部データの取り込みのテーブルは、ふつうのテーブルにする
    foreach ($a in @('tableType', 'connectionId')) { $table.RemoveAttribute($a) }
    foreach ($n in (Select-Nodes $table '//*[@queryTableFieldId]')) { $n.RemoveAttribute('queryTableFieldId') }
    foreach ($n in (Select-Nodes $table 'descendant-or-self::m:*')) {
        foreach ($a in @($n.Attributes)) {
            if ($a.LocalName -match 'DxfId$|^dxfId$') { $a.Value = Get-MergedStylePart 'dxfs' $a.Value }
            elseif ($a.LocalName -match 'CellStyle$') { [void]$n.Attributes.Remove($a) }
        }
    }
    foreach ($n in (Select-Nodes $table '//m:calculatedColumnFormula | //m:totalsRowFormula')) {
        $f = Convert-Formula $n.InnerText
        if ($null -eq $f -or (Test-ValueOnlyFormula $f)) {
            if ($n.LocalName -eq 'totalsRowFormula') { $n.ParentNode.RemoveAttribute('totalsRowFunction') }
            Remove-Node $n
        }
        else { $n.InnerText = $f }
    }
    $info = $table.SelectSingleNode('m:tableStyleInfo', $script:Ns)
    if ($info) { Add-TableStyle $info.GetAttribute('name') }
}

function Convert-FormulaAttributes {
    #     属性に書いた数式（フォームのボタンなどのつながるセル）
    param($Node, [string[]] $Names)
    foreach ($a in $Names) {
        $v = $Node.GetAttribute($a)
        if (-not $v) { continue }
        $f = Convert-Formula $v
        if ($null -eq $f) { $Node.RemoveAttribute($a) } else { $Node.SetAttribute($a, $f) }
    }
}

function Copy-Relationships {
    #     パーツのリレーションを、リンク先のパーツごと写す。戻り値: 除いたリレーションの Id
    param([string] $Part, [string] $NewPart)
    $dropped = @{}
    $slash = $Part.LastIndexOf([char]'/')
    $doc = Read-PartXml -Package $script:Book.Package -PartName ($Part.Substring(0, $slash) + '/_rels/' + $Part.Substring($slash + 1) + '.rels')
    if ($null -eq $doc) { return $dropped }
    $sb = New-Object System.Text.StringBuilder
    foreach ($r in $doc.SelectNodes("//*[local-name()='Relationship']")) {
        $type = $r.GetAttribute('Type'); $target = $r.GetAttribute('Target'); $id = $r.GetAttribute('Id')
        $kind = $type.Substring($type.LastIndexOf([char]'/') + 1)
        if ($DroppedKinds.ContainsKey($kind)) { Add-Note $DroppedKinds[$kind]; $dropped[$id] = $true; continue }
        $mode = ''
        if ($r.GetAttribute('TargetMode') -eq 'External') { $mode = ' TargetMode="External"'; $target = Convert-LinkTarget $target }
        elseif ($target.StartsWith('#')) {
            $f = Convert-Formula ([uri]::UnescapeDataString($target.Substring(1)))
            if ($null -ne $f) { $target = '#' + $f }
        }
        else {
            $new = Copy-Part (Resolve-PartName -SourcePart $Part -TargetPath $target) $kind
            if ($new) { $target = '/' + $new }
        }
        [void]$sb.Append(('<Relationship Id="{0}" Type="{1}" Target="{2}"{3}/>' -f (ConvertTo-XmlText $id), (ConvertTo-XmlText $type), (ConvertTo-XmlText $target), $mode))
    }
    if ($sb.Length -gt 0) {
        $slash = $NewPart.LastIndexOf([char]'/')
        Write-OutText ($NewPart.Substring(0, $slash) + '/_rels/' + $NewPart.Substring($slash + 1) + '.rels') ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{0}">{1}</Relationships>' -f $PackageRelNs, $sb.ToString())
    }
    return $dropped
}

function Copy-Part {
    #     パーツ（図形・画像・グラフ・コメントなど）を、つながっているパーツごと写す。戻り値: 新しいパーツ名（元のブックに無ければ $null）
    param([string] $Part, [string] $Kind)
    $key = $Part.ToLowerInvariant()
    if ($script:Book.PartMap.ContainsKey($key)) { return $script:Book.PartMap[$key] }
    $entry = Get-PackageEntry -Package $script:Book.Package -PartName $Part
    if ($null -eq $entry) { return $null }
    $name = New-PartName $Part
    $script:Book.PartMap[$key] = $name
    $type = Get-PartContentType $script:Book $Part
    [void](Copy-Relationships $Part $name)

    if ($Kind -eq 'vmlDrawing') {
        $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
        Write-OutText $name (Convert-VmlText $text) $type
        return $name
    }
    if (@('drawing', 'chart', 'chartEx', 'chartUserShapes', 'table', 'comments', 'ctrlProp') -notcontains $Kind -and $Kind -notlike 'diagram*') {
        Write-OutEntry $entry $name $type
        return $name
    }
    $doc = Read-PartXmlForEdit -Package $script:Book.Package -PartName $Part
    switch -Regex ($Kind) {
        '^(drawing|chartUserShapes)$' { Convert-DrawingPart $doc }
        '^chart(Ex)?$' { Convert-ChartPart $doc }
        '^table$' { Convert-TablePart $doc $Part }
        '^comments$' { Convert-SheetColors $doc; Convert-Phonetics $doc }
        '^ctrlProp$' { Convert-FormulaAttributes $doc.DocumentElement @('fmlaLink', 'fmlaRange', 'fmlaTxbx', 'fmlaGroup') }
        '^diagram' { Convert-DrawingColors $doc }
    }
    Write-OutXml $name $doc $type
    return $name
}

function Convert-Phonetics {
    #     ふりがなの書式（フォントの番号）
    param($Node)
    if ($script:Book.IsBase -or -not (Get-NameTable $Node).Get('phoneticPr')) { return }
    foreach ($p in (Select-Nodes $Node './/m:phoneticPr')) { $p.SetAttribute('fontId', (Get-MergedStylePart 'fonts' $p.GetAttribute('fontId'))) }
}

# ---------------------------------------------------------------- シート


function Convert-HeaderFooter {
    #     ヘッダー／フッターのファイル名（&F）・シート名（&A）・フォルダ（&Z）を、元のファイルとシートの名前の文字にする
    param([string] $Text, [string] $SheetName)
    if ($Text -notmatch '&[FAZfaz]') { return $Text }
    $file = $script:Book.File.Path
    $result = New-Object System.Text.StringBuilder
    $last = 0
    $afterSize = $false
    foreach ($m in [regex]::Matches($Text, '&(?:"[^"]*"|K[0-9A-Fa-f]{6}|K\d\d[+\-]\d{3}|\d+|[\s\S])')) {
        if ($m.Index -gt $last) { $afterSize = $false }
        [void]$result.Append($Text.Substring($last, $m.Index - $last))
        $last = $m.Index + $m.Length
        $value = $null
        switch ($m.Value.ToUpperInvariant()) {
            '&F' { $value = [System.IO.Path]::GetFileName($file) }
            '&A' { $value = $SheetName }
            '&Z' { $value = [System.IO.Path]::GetDirectoryName($file) + [System.IO.Path]::DirectorySeparatorChar }
        }
        if ($null -ne $value) {
            # 文字の大きさ（&12）のすぐ後ろに数字で始まる名前が続くと、大きさの続きと読まれる
            if ($afterSize -and $value -match '^\d') { [void]$result.Append(' ') }
            [void]$result.Append($value.Replace('&', '&&'))
        }
        else { [void]$result.Append($m.Value) }
        $afterSize = $m.Value -match '^&\d+$'
    }
    [void]$result.Append($Text.Substring($last))
    # ヘッダー／フッターは 255 文字まで
    if ($result.Length -gt 255) { return $Text }
    return $result.ToString()
}

function Convert-CellFormula {
    #     セルの数式を書き換える。まとめたブックで正しく計算できない数式は除いて、保存してある値を残す
    param($Cell, $FormulaNode, [hashtable] $DroppedShared)
    $text = $FormulaNode.InnerText
    $shared = $FormulaNode.GetAttribute('t') -eq 'shared'
    $drop = $false
    if (-not $text) {
        # 共有数式の写し。先頭のセルの数式を除いたなら、写しも除く
        $drop = ($shared -and $DroppedShared.ContainsKey($FormulaNode.GetAttribute('si')))
        if (-not $drop) { return }
        Add-Note $DroppedShared[$FormulaNode.GetAttribute('si')]
    }
    else {
        $reason = ''
        $new = $null
        if (Test-ValueOnlyFormula $text) { $reason = '数式を値にした（シート名・ファイル名を文字で扱う数式、ピボットテーブルを読む数式）' }
        else {
            $new = Convert-Formula $text
            if ($null -eq $new) { $reason = '数式を値にした（まとめていないシートを参照）' }
        }
        if (-not $reason) {
            if ($new -cne $text) { $FormulaNode.InnerText = $new }
            return
        }
        Add-Note $reason
        if ($shared) { $DroppedShared[$FormulaNode.GetAttribute('si')] = $reason }
    }
    [void]$Cell.RemoveChild($FormulaNode)
    $Cell.RemoveAttribute('cm')
}

function Convert-SheetCells {
    #     セルの数式・書式の番号・文字列の番号を書き換える。
    #     セルの数だけ回るところは、プロパティ（.Value など）ではなくメソッド（get_Value() など）で読み書きする。
    #     PowerShell は XML のプロパティを毎回探すので、10 倍以上遅い
    param($Doc, $Names)
    $book = $script:Book
    if ($Names.Get('cm') -or $Names.Get('vm')) {
        foreach ($c in (Select-Nodes $Doc '/m:worksheet/m:sheetData/m:row/m:c[@cm or @vm]')) { Convert-CellMetadata $c }
    }
    if ($Names.Get('f')) {
        $dropped = @{}
        foreach ($f in (Select-Nodes $Doc '/m:worksheet/m:sheetData/m:row/m:c/m:f')) { Convert-CellFormula $f.ParentNode $f $dropped }
    }
    # 最初のブックは、書式と文字列の番号が変わらない
    if ($book.IsBase) { return }

    $map = $book.Styles.Maps['cellXfs']
    $default = Get-MergedXf '0'
    # 行と、セルの書式の番号（書いてある順）
    foreach ($a in (Select-Nodes $Doc '/m:worksheet/m:sheetData/m:row/@s | /m:worksheet/m:sheetData/m:row/m:c/@s')) {
        $s = $a.get_Value()
        if (-not $s) { continue }
        $new = $map[$s]
        if ($null -eq $new) { $new = Get-MergedXf $s }
        if ($new -ne $s) { $a.set_Value($new) }
    }
    if ($default -ne '0') {
        foreach ($c in (Select-Nodes $Doc '/m:worksheet/m:sheetData/m:row/m:c[not(@s) or @s=""]')) { $c.SetAttribute('s', $default) }
    }
    $offset = $book.StringOffset
    if ($offset -gt 0) {
        foreach ($v in (Select-Nodes $Doc '/m:worksheet/m:sheetData/m:row/m:c[@t="s"]/m:v[1]')) { $v.set_InnerText([string]([int]$v.get_InnerText() + $offset)) }
    }
}

function Convert-CellMetadata {
    #     セルの付加情報。動的配列数式（FILTER など）の印だけを引き継ぐ
    param($Cell)
    $cm = $Cell.GetAttribute('cm')
    if ($cm) {
        if ($script:Book.DynamicCells.ContainsKey($cm)) { $Cell.SetAttribute('cm', '1'); $script:Out.Dynamic = $true }
        else { $Cell.RemoveAttribute('cm') }
    }
    if ($Cell.GetAttribute('vm')) {
        if ($Cell.GetAttribute('t') -eq 'e') { Add-Note 'セルの中に配置した画像を引き継げない' }
        $Cell.RemoveAttribute('vm')
    }
}

function Convert-FormulaNodes {
    #     入力規則・条件付き書式・スパークラインの数式。まとめていないシートを参照するものは、Owner の要素ごと除く
    param($Doc, [string] $XPath, [string] $Owner, [string] $Label)
    foreach ($n in (Select-Nodes $Doc $XPath)) {
        if (-not $n.InnerText) { continue }
        $f = Convert-Formula $n.InnerText
        if ($null -ne $f) { if ($f -cne $n.InnerText) { $n.InnerText = $f }; continue }
        $target = $n
        while ($target -and $target.LocalName -ne $Owner) { $target = $target.ParentNode }
        if ($null -eq $target) { continue }
        $parent = $target.ParentNode
        if ($null -eq $parent) { continue }
        Remove-Node $target
        Add-Note ('{0}を除いた（まとめていないシートを参照）' -f $Label)
        # 空になった入れ物（dataValidations など）は書かない。入れ物に件数があれば直す
        while ($parent -and @('worksheet', 'extLst') -notcontains $parent.LocalName -and @(Get-ElementChildren $parent $Owner).Count -eq 0) { $up = $parent.ParentNode; Remove-Node $parent; $parent = $up }
        if ($parent -and $parent.LocalName -ne 'worksheet' -and $parent.GetAttribute('count')) { $parent.SetAttribute('count', [string]@(Get-ElementChildren $parent $Owner).Count) }
    }
}

function Get-ElementChildren {
    #     子の要素（sqref は、条件付き書式の適用先なので数えない）
    param($Node, [string] $Owner)
    return @($Node.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element -and $_.LocalName -ne 'sqref' })
}

function Convert-ColumnWidth {
    #     標準のフォントの文字の幅が違うブックの列の幅を、見た目の幅が変わらないようにする
    param($Doc)
    $scale = $script:Book.Scale
    $format = { param([double] $v) ([math]::Round($v * $scale, 4)).ToString([System.Globalization.CultureInfo]::InvariantCulture) }
    $fmt = $Doc.SelectSingleNode('/m:worksheet/m:sheetFormatPr', $script:Ns)
    if ($scale -ne 1.0) {
        foreach ($c in (Select-Nodes $Doc '/m:worksheet/m:cols/m:col[@width]')) { $c.SetAttribute('width', (& $format ([double]::Parse($c.GetAttribute('width'), [System.Globalization.CultureInfo]::InvariantCulture)))) }
        if ($fmt) {
            $width = $fmt.GetAttribute('defaultColWidth')
            if ($width) { $value = [double]::Parse($width, [System.Globalization.CultureInfo]::InvariantCulture) }
            else { $value = (Get-SheetGeometry -Doc $Doc -Mdw $script:Book.Mdw).ColDefault / $script:Book.Mdw }
            $fmt.SetAttribute('defaultColWidth', (& $format $value))
        }
    }
    if ($fmt -and $script:Book.DefaultFontDiffers) { $fmt.SetAttribute('customHeight', '1') }
}

function Convert-SheetPart {
    #     シートを書き換えて写す
    param($Sheet)
    $book = $script:Book
    $doc = Read-PartXmlForEdit -Package $book.Package -PartName $Sheet.Part
    $root = $doc.DocumentElement
    $names = Get-NameTable $doc

    # 画面の表示・VBA の名前・ユーザー設定のビュー
    if ($names.Get('codeName')) { foreach ($n in (Select-Nodes $doc '/*/m:sheetPr[@codeName]')) { $n.RemoveAttribute('codeName') } }
    foreach ($n in (Select-Nodes $doc '/*/m:sheetViews/m:sheetView')) {
        $n.RemoveAttribute('tabSelected')
        if ($n.GetAttribute('workbookViewId') -ne '0') { if ($n.ParentNode.SelectNodes('m:sheetView', $script:Ns).Count -gt 1) { Remove-Node $n } else { $n.SetAttribute('workbookViewId', '0') } }
    }
    foreach ($n in (Select-Nodes $doc '/*/m:customSheetViews | /*/m:dataConsolidate | /*/m:smartTags | /*/m:webPublishItems | /*/m:cellWatches')) { Remove-Node $n }

    if ($root.LocalName -eq 'worksheet') {
        Convert-SheetCells $doc $names
        if (-not $book.IsBase) {
            foreach ($c in (Select-Nodes $doc '/m:worksheet/m:cols/m:col[@style]')) { $c.SetAttribute('style', (Get-MergedXf $c.GetAttribute('style'))) }
            if ($names.Get('dxfId')) { foreach ($n in (Select-Nodes $doc '//m:cfRule[@dxfId] | //m:colorFilter[@dxfId] | //m:sortCondition[@dxfId]')) { $n.SetAttribute('dxfId', (Get-MergedStylePart 'dxfs' $n.GetAttribute('dxfId'))) } }
            Convert-SheetColors $doc
            Convert-Phonetics $doc
            Convert-ColumnWidth $doc
        }
        if ($names.Get('pivot')) { foreach ($n in (Select-Nodes $doc '//*[@pivot]')) { $n.RemoveAttribute('pivot') } }
        if ($names.Get('dataValidation')) { Convert-FormulaNodes $doc '//m:dataValidation/m:formula1 | //m:dataValidation/m:formula2' 'dataValidation' '入力規則' }
        if ($names.Get('cfRule')) { Convert-FormulaNodes $doc '//m:cfRule/m:formula' 'cfRule' '条件付き書式' }
        if ($names.Get('dataValidation')) { Convert-FormulaNodes $doc "//*[local-name()='dataValidation']//xm:f" 'dataValidation' '入力規則' }
        if ($names.Get('cfRule')) { Convert-FormulaNodes $doc "//*[local-name()='cfRule']//xm:f" 'cfRule' '条件付き書式' }
        if ($names.Get('sparkline')) { Convert-FormulaNodes $doc "//*[local-name()='sparkline']/xm:f" 'sparkline' 'スパークライン' }
        if ($names.Get('sparklineGroup')) {
            foreach ($n in (Select-Nodes $doc "//*[local-name()='sparklineGroup']/xm:f")) {
                $f = Convert-Formula $n.InnerText
                if ($null -eq $f) { Remove-Node $n } else { $n.InnerText = $f }
            }
        }
        if ($names.Get('hyperlink')) {
            foreach ($h in (Select-Nodes $doc '/m:worksheet/m:hyperlinks/m:hyperlink[@location]')) {
                if (Get-RelationshipIdAttribute $h) { continue }
                $f = Convert-Formula $h.GetAttribute('location')
                if ($null -ne $f) { $h.SetAttribute('location', $f); continue }
                Add-Note 'リンクを除いた（まとめていないシートへのリンク）'
                $links = $h.ParentNode
                Remove-Node $h
                if (@(Get-ElementChildren $links).Count -eq 0) { Remove-Node $links }
            }
        }
        if ($names.Get('controlPr') -or $names.Get('control') -or $names.Get('oleObject')) {
            foreach ($n in (Select-Nodes $doc '//m:controlPr')) { $n.RemoveAttribute('macro'); Convert-FormulaAttributes $n @('linkedCell', 'listFillRange') }
            foreach ($n in (Select-Nodes $doc '//m:oleObject[@link]')) { Convert-FormulaAttributes $n @('link') }
            foreach ($n in (Select-Nodes $doc '//m:control[@shapeId] | //m:oleObject[@shapeId]')) { $n.SetAttribute('shapeId', [string](Get-MergedShapeId ([int]$n.GetAttribute('shapeId')))) }
        }
        if ($names.Get('extLst')) {
            # スライサーなど、引き継がないパーツを指す拡張
            foreach ($n in (Select-Nodes $doc "/m:worksheet/m:extLst/m:ext[*[local-name()='slicerList' or local-name()='timelineRefs' or local-name()='webExtensions']]")) { Remove-Node $n }
            foreach ($n in (Select-Nodes $doc '/m:worksheet/m:extLst[not(m:ext)]')) { Remove-Node $n }
        }
    }
    elseif (-not $book.IsBase) { Convert-SheetColors $doc }

    foreach ($n in (Select-Nodes $doc '/*/m:headerFooter/m:*')) {
        $text = Convert-HeaderFooter $n.InnerText $Sheet.Name
        if ($text -cne $n.InnerText) { $n.InnerText = $text }
    }

    $Sheet.NewPart = New-PartName $Sheet.Part
    [void](Copy-Relationships $Sheet.Part $Sheet.NewPart)
    Write-OutXml $Sheet.NewPart $doc (Get-PartContentType $book $Sheet.Part)
}

# ---------------------------------------------------------------- 1 つのブックをまとめる


function Get-NewSheetName {
    #     「ブックの番号_元のシート名」。31 文字に収まらなければ後ろを切り、同じ名前になれば ~2 などを付ける
    param([int] $No, [string] $Name, $Used)
    $base = '{0}_{1}' -f $No, $Name
    for ($n = 1; $true; $n++) {
        $suffix = ''
        if ($n -gt 1) { $suffix = "~$n" }
        $max = 31 - $suffix.Length
        $candidate = $base
        if ($candidate.Length -gt $max) {
            $candidate = $candidate.Substring(0, $max)
            # 2 文字で 1 字の文字（絵文字・一部の漢字）の途中で切らない
            if ([char]::IsHighSurrogate($candidate[$candidate.Length - 1])) { $candidate = $candidate.Substring(0, $candidate.Length - 1) }
        }
        $candidate = $candidate.TrimEnd("'") + $suffix
        if ($Used.Add($candidate)) { return $candidate }
    }
}

function Add-SharedStrings {
    #     共有文字列（セルの文字）を足す。セルの番号は StringOffset だけずれる
    $part = @($script:Book.Rels | Where-Object { $_.Kind -eq 'sharedStrings' })[0]
    if ($null -eq $part) { return }
    $doc = Read-PartXmlForEdit -Package $script:Book.Package -PartName $part.Target
    if ($null -eq $doc) { return }
    $script:Book.StringOffset = $script:Out.Strings
    if (-not $script:Book.IsBase) { Convert-SheetColors $doc; Convert-Phonetics $doc }
    foreach ($si in $doc.DocumentElement.ChildNodes) {
        if ($si.LocalName -ne 'si') { continue }
        $si.WriteTo($script:Out.SharedWriter)
        $script:Out.Strings++
    }
}

function Read-DynamicCells {
    #     動的配列数式の印（セルの cm 属性）の番号
    $part = @($script:Book.Rels | Where-Object { $_.Kind -eq 'sheetMetadata' })[0]
    if ($null -eq $part) { return }
    $doc = Read-PartXml -Package $script:Book.Package -PartName $part.Target
    if ($null -eq $doc) { return }
    $types = @($doc.SelectNodes('/m:metadata/m:metadataTypes/m:metadataType', $script:Ns) | ForEach-Object { $_.GetAttribute('name') })
    $n = 0
    foreach ($bk in $doc.SelectNodes('/m:metadata/m:cellMetadata/m:bk', $script:Ns)) {
        $n++
        $rc = $bk.SelectSingleNode('m:rc', $script:Ns)
        if ($rc -and $types[([int]$rc.GetAttribute('t')) - 1] -eq 'XLDAPR') { $script:Book.DynamicCells["$n"] = $true }
    }
}

function Read-Checkboxes {
    #     セルのチェックボックスの書式（xf の xfComplement）の番号
    $part = @($script:Book.Rels | Where-Object { $_.Kind -eq 'FeaturePropertyBag' })[0]
    if ($null -eq $part) { return }
    $doc = Read-PartXml -Package $script:Book.Package -PartName $part.Target
    if ($null -eq $doc) { return }
    $bags = @($doc.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'bag' })
    $follow = { param($Bag, [string] $Key) if ($Bag) { $id = $Bag.SelectSingleNode("*[local-name()='bagId'][@k='$Key']"); if ($id) { $bags[[int]$id.InnerText] } } }
    $n = 0
    foreach ($id in $doc.SelectNodes("//*[local-name()='bag'][@type='XFComplements']/*[@k='MappedFeaturePropertyBags']/*[local-name()='bagId']")) {
        $control = & $follow (& $follow $bags[[int]$id.InnerText] 'XFControls') 'CellControl'
        if ($control -and $control.GetAttribute('type') -eq 'Checkbox') { $script:Book.Checkboxes["$n"] = $true }
        $n++
    }
}

function Add-ExternalLinks {
    #     ほかのブックを参照する数式の番号（[1]）と、参照先のパスを引き継ぐ
    $n = 0
    foreach ($e in $script:Book.Doc.SelectNodes('/m:workbook/m:externalReferences/m:externalReference', $script:Ns)) {
        $n++
        $rid = Get-RelationshipIdAttribute $e
        $rel = @($script:Book.Rels | Where-Object { $_.Id -eq $rid })[0]
        if ($null -eq $rel) { continue }
        $new = Copy-Part $rel.Target 'externalLink'
        if (-not $new) { continue }
        $script:Out.ExternalLinks.Add((Add-OutRelationship 'externalLink' "/$new"))
        $script:Book.LinkMap["$n"] = $script:Out.ExternalLinks.Count
    }
}

function Add-Persons {
    #     スレッド形式のコメントの書いた人
    foreach ($rel in @($script:Book.Rels | Where-Object { $_.Kind -eq 'person' })) {
        $doc = Read-PartXml -Package $script:Book.Package -PartName $rel.Target
        if ($null -eq $doc) { continue }
        foreach ($p in $doc.SelectNodes("/*/*[local-name()='person']")) {
            $id = $p.GetAttribute('id')
            if (-not $script:Out.Persons.Contains($id)) { $script:Out.Persons[$id] = $p.OuterXml }
        }
    }
}

function Add-Book {
    #     1 つのブックのシートを、まとめたブックに足す
    param($Book, $Base)
    $script:Book = $Book
    $script:Notes = [ordered]@{}
    Read-Checkboxes
    if ($Book.IsBase) { $script:Out.Styles = New-OutputStyles $Book.Styles }
    Set-BookColors $Book $Base.Theme $Base.Styles.Palette
    $baseFont = $Base.Styles.Items['fonts'][0]; $ownFont = $Book.Styles.Items['fonts'][0]
    if (-not $Book.IsBase -and $baseFont -and $ownFont) {
        $key = { param($f) (@('name', 'sz' | ForEach-Object { $e = $f.SelectSingleNode("m:$_", $script:Ns); if ($e) { $e.GetAttribute('val') } }) -join '/') }
        $Book.DefaultFontDiffers = (& $key $baseFont) -ne (& $key $ownFont)
        $Book.Scale = $Book.Mdw / $Base.Mdw
    }
    if ($Book.Iterate) { $script:Out.Iterate = $true }

    Read-DynamicCells
    Add-ExternalLinks
    Add-SharedStrings
    Set-BookNames
    Add-Persons
    if ($Book.HasMacro) { Add-Note 'マクロを除いた' }
    $bookNotes = @(Get-NoteTexts)

    foreach ($sheet in $Book.Sheets) {
        if (-not $sheet.NewName) { continue }
        $script:Notes = [ordered]@{}
        Convert-SheetPart $sheet
        # ブック全体のこと（マクロ・名前の定義）は、そのブックの最初のシートに書く
        $sheet.Notes = @($bookNotes) + @($sheet.Notes) + @(Get-NoteTexts)
        $bookNotes = @()
        $kind = 'worksheet'
        if ($sheet.Kind -eq 'chartsheet') { $kind = 'chartsheet' }
        $id = Add-OutRelationship $kind ('/' + $sheet.NewPart)
        $script:Out.Sheets.Add([pscustomobject]@{ Book = $Book; Sheet = $sheet; Id = $id })
    }
}

# ---------------------------------------------------------------- 目次と、ブック全体のパーツ


function Get-StateText {
    param([string] $State, [string] $Kind)
    $text = '表示'
    if ($State -eq 'hidden') { $text = '非表示' }
    elseif ($State -eq 'veryHidden') { $text = '非表示（VBA で設定）' }
    if ($Kind -eq 'chartsheet') { $text += '・グラフシート' }
    return $text
}

function ConvertTo-IndexSheetXml {
    #     目次のシート（まとめたシートごとに、元のファイル・元のシート・更新日時・元の場所・備考）。終わりに、まとめなかったファイルと理由
    $font = '<sz val="10"/>{0}<name val="游ゴシック"/><family val="3"/><charset val="128"/>'
    $normal = Add-StyleXml 'fonts' ('<font>' + ($font -f '') + '</font>')
    $bold = Add-StyleXml 'fonts' ('<font><b/>' + ($font -f '') + '</font>')
    $blue = Add-StyleXml 'fonts' ('<font><u/>' + ($font -f '<color rgb="FF0563C1"/>') + '</font>')
    $fill = Add-StyleXml 'fills' '<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill>'
    $side = 'style="thin"><color rgb="FFBFBFBF"/>'
    $border = Add-StyleXml 'borders' "<border><left $side</left><right $side</right><top $side</top><bottom $side</bottom><diagonal/></border>"
    $noFill = Add-StyleXml 'fills' '<fill><patternFill patternType="none"/></fill>'
    $xf = { param($f, $l, $extra) Add-StyleXml 'cellXfs' ('<xf numFmtId="{3}" fontId="{0}" fillId="{1}" borderId="{2}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' -f $f, $l, $border, $extra) }
    $head = & $xf $bold $fill 0
    $text = & $xf $normal $noFill 0
    $link = & $xf $blue $noFill 0
    $date = & $xf $normal $noFill 22

    $columns = @(@('No', 6), @('まとめたシート', 30), @('元のファイル', 44), @('元のシート', 28), @('状態', 12), @('元のファイルの更新日時', 18), @('元のファイルの場所', 60), @('引き継がなかったもの・変えたもの', 50))
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append(('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{0}"><sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/><cols>' -f $MainNs))
    for ($i = 0; $i -lt $columns.Count; $i++) { [void]$sb.Append(('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($i + 1), $columns[$i][1])) }
    [void]$sb.Append('</cols><sheetData><row r="1">')
    for ($i = 0; $i -lt $columns.Count; $i++) { [void]$sb.Append(('<c r="{0}1" s="{1}" t="inlineStr">{2}</c>' -f (ConvertTo-ColumnName ($i + 1)), $head, (ConvertTo-InlineStringXml $columns[$i][0]))) }
    [void]$sb.Append('</row>')
    $links = New-Object System.Text.StringBuilder
    # ファイル名・場所などは、シートの数だけ同じ文字が続くので、変換したものを使い回す
    $strings = New-KeyTable
    $dateCell = {
        param($Row, $Value)
        $serial = ($Value - [datetime]'1899-12-30').TotalDays
        if ($script:Date1904) { $serial -= 1462 }
        '<c r="F{0}" s="{1}"><v>{2}</v></c>' -f $Row, $date, $serial.ToString('R', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    $r = 1
    foreach ($s in $script:Out.Sheets) {
        $r++
        $file = $s.Book.File
        $visible = -not $s.Sheet.State -or $s.Sheet.State -eq 'visible'
        $nameStyle = $text
        if ($visible) {
            $nameStyle = $link
            $target = "'{0}'!A1" -f $s.Sheet.NewName.Replace("'", "''")
            # グラフシートにはセルが無いので、シートだけを指すリンクは作れない
            if ($s.Sheet.Kind -eq 'chartsheet') { $nameStyle = $text }
            else { [void]$links.Append(('<hyperlink ref="B{0}" location="{1}" display="{2}"/>' -f $r, (ConvertTo-XmlText $target), (ConvertTo-XmlText $s.Sheet.NewName))) }
        }
        [void]$sb.Append(('<row r="{0}"><c r="A{0}" s="{1}"><v>{2}</v></c>' -f $r, $text, $s.Book.No))
        $values = @(@('B', $s.Sheet.NewName, $nameStyle), @('C', $file.Name, $text), @('D', $s.Sheet.Name, $text), @('E', (Get-StateText $s.Sheet.State $s.Sheet.Kind), $text))
        foreach ($v in $values) {
            if (-not $strings.ContainsKey($v[1])) { $strings[$v[1]] = ConvertTo-InlineStringXml $v[1] }
            [void]$sb.Append(('<c r="{0}{1}" s="{2}" t="inlineStr">{3}</c>' -f $v[0], $r, $v[2], $strings[$v[1]]))
        }
        [void]$sb.Append((& $dateCell $r $file.Modified))
        foreach ($v in @(@('G', $file.Path), @('H', ($s.Sheet.Notes -join "`n")))) {
            if (-not $strings.ContainsKey($v[1])) { $strings[$v[1]] = ConvertTo-InlineStringXml $v[1] }
            $is = $strings[$v[1]]
            if ($is) { [void]$sb.Append(('<c r="{0}{1}" s="{2}" t="inlineStr">{3}</c>' -f $v[0], $r, $text, $is)) } else { [void]$sb.Append(('<c r="{0}{1}" s="{2}"/>' -f $v[0], $r, $text)) }
        }
        [void]$sb.Append('</row>')
    }
    # まとめなかったファイルも、まとめたブックだけを見て気づけるように書く
    foreach ($n in $script:NotMerged) {
        $r++
        [void]$sb.Append(('<row r="{0}">' -f $r))
        foreach ($v in @(@('A', ''), @('B', '（まとめていません）'), @('C', $n.Name), @('D', $n.Sheet), @('E', ''), @('F', ''), @('G', $n.Path), @('H', $n.Reason))) {
            if ($v[0] -eq 'F' -and $n.Modified) { [void]$sb.Append((& $dateCell $r $n.Modified)); continue }
            if ($v[1]) { [void]$sb.Append(('<c r="{0}{1}" s="{2}" t="inlineStr">{3}</c>' -f $v[0], $r, $text, (ConvertTo-InlineStringXml $v[1]))) } else { [void]$sb.Append(('<c r="{0}{1}" s="{2}"/>' -f $v[0], $r, $text)) }
        }
        [void]$sb.Append('</row>')
    }
    [void]$sb.Append(('</sheetData><autoFilter ref="A1:H{0}"/>' -f $r))
    if ($links.Length -gt 0) { [void]$sb.Append('<hyperlinks>').Append($links.ToString()).Append('</hyperlinks>') }
    [void]$sb.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/></worksheet>')
    $script:Out.DefinedNames.Insert(0, ('<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">''{0}''!$A$1:$H${1}</definedName>' -f $IndexSheetName, $r))
    return $sb.ToString().Replace('<sheetViews><sheetView tabSelected', '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView tabSelected')
}

function Write-WorkbookParts {
    #     目次・スタイル・文字列・ブックの構成を書いて、ZIP を閉じる
    param($Base, $ThemeBook)
    $out = $script:Out
    $office = 'application/vnd.openxmlformats-officedocument.'
    $indexPart = New-PartName 'xl/worksheets/sheet1.xml'
    Write-OutText $indexPart (ConvertTo-IndexSheetXml) ($SheetTypeBase + 'worksheet+xml')
    $indexId = Add-OutRelationship 'worksheet' "/$indexPart"

    if ($ThemeBook) {
        $script:Book = $ThemeBook
        $theme = Copy-Part $ThemeBook.ThemePart 'theme'
        if ($theme) { [void](Add-OutRelationship 'theme' "/$theme") }
    }
    foreach ($k in @($out.Styles.Containers.Keys)) {
        $e = $out.Styles.Containers[$k]
        if ($out.Styles.Counts[$k] -eq 0) { Remove-Node $e } else { $e.SetAttribute('count', [string]$out.Styles.Counts[$k]) }
    }
    Write-OutXml 'xl/styles.xml' $out.Styles.Doc ($SheetTypeBase + 'styles+xml')
    [void](Add-OutRelationship 'styles' '/xl/styles.xml')

    $out.SharedWriter.WriteEndElement()
    $out.SharedWriter.WriteEndDocument()
    $out.SharedWriter.Dispose()
    if ($out.Strings -gt 0) {
        $to = $out.Zip.CreateEntry('xl/sharedStrings.xml', [System.IO.Compression.CompressionLevel]::Optimal).Open()
        try { $out.SharedStream.WriteTo($to) } finally { $to.Dispose() }
        Register-ContentType 'xl/sharedStrings.xml' ($SheetTypeBase + 'sharedStrings+xml')
        [void](Add-OutRelationship 'sharedStrings' '/xl/sharedStrings.xml')
    }
    if ($out.Dynamic) {
        Write-OutText 'xl/metadata.xml' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><metadata xmlns="{0}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>' -f $MainNs) ($SheetTypeBase + 'sheetMetadata+xml')
        [void](Add-OutRelationship 'sheetMetadata' '/xl/metadata.xml')
    }
    if ($out.Checkbox) {
        Write-OutText 'xl/featurePropertyBag/featurePropertyBag.xml' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>' 'application/vnd.ms-excel.featurepropertybag+xml'
        [void](Add-OutRelationship 'FeaturePropertyBag' '/xl/featurePropertyBag/featurePropertyBag.xml' 'http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag')
    }
    if ($out.Persons.Count -gt 0) {
        Write-OutText 'xl/persons/person.xml' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">{0}</personList>' -f (@($out.Persons.Values) -join '')) 'application/vnd.ms-excel.person+xml'
        [void](Add-OutRelationship 'person' '/xl/persons/person.xml' 'http://schemas.microsoft.com/office/2017/10/relationships/person')
    }

    $wb = New-Object System.Text.StringBuilder
    $date = ''
    if ($script:Date1904) { $date = ' date1904="1"' }
    [void]$wb.Append(('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{0}" xmlns:r="{1}"><workbookPr{2}/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000" tabRatio="800"/></bookViews><sheets>' -f $MainNs, $RelNs, $date))
    [void]$wb.Append(('<sheet name="{0}" sheetId="1" r:id="{1}"/>' -f $IndexSheetName, $indexId))
    $n = 1
    foreach ($s in $out.Sheets) {
        $n++
        $state = ''
        if ($s.Sheet.State -and $s.Sheet.State -ne 'visible') { $state = ' state="{0}"' -f $s.Sheet.State }
        [void]$wb.Append(('<sheet name="{0}" sheetId="{1}"{2} r:id="{3}"/>' -f (ConvertTo-XmlText $s.Sheet.NewName), $n, $state, $s.Id))
    }
    [void]$wb.Append('</sheets>')
    if ($out.ExternalLinks.Count -gt 0) { [void]$wb.Append('<externalReferences>' + (@($out.ExternalLinks | ForEach-Object { '<externalReference r:id="{0}"/>' -f $_ }) -join '') + '</externalReferences>') }
    [void]$wb.Append('<definedNames>' + ($out.DefinedNames -join '') + '</definedNames>')
    $calc = $Base.CalcId
    if (-not $calc) { $calc = '191029' }
    $iterate = ''
    if ($out.Iterate) { $iterate = ' iterate="1"' }
    [void]$wb.Append(('<calcPr calcId="{0}"{1}/></workbook>' -f $calc, $iterate))
    Write-OutText 'xl/workbook.xml' $wb.ToString() ($SheetTypeBase + 'sheet.main+xml')
    Write-OutText 'xl/_rels/workbook.xml.rels' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{0}">{1}</Relationships>' -f $PackageRelNs, (@($out.Rels | ForEach-Object { '<Relationship Id="{0}" Type="{1}" Target="{2}"/>' -f $_[0], $_[1], (ConvertTo-XmlText $_[2]) }) -join ''))

    $ct = New-Object System.Text.StringBuilder
    [void]$ct.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>')
    foreach ($ext in @($out.Defaults.Keys)) { if (@('rels', 'xml') -notcontains $ext) { [void]$ct.Append(('<Default Extension="{0}" ContentType="{1}"/>' -f (ConvertTo-XmlText $ext), (ConvertTo-XmlText $out.Defaults[$ext]))) } }
    foreach ($o in $out.Overrides) { [void]$ct.Append(('<Override PartName="/{0}" ContentType="{1}"/>' -f (ConvertTo-XmlText $o[0]), (ConvertTo-XmlText $o[1]))) }
    Write-OutText '[Content_Types].xml' ($ct.ToString() + '</Types>')
}

function Close-OutputBook {
    if ($null -eq $script:Out) { return }
    try { $script:Out.Zip.Dispose() } finally { $script:Out.Stream.Dispose(); $script:Out = $null }
}

# ---------------------------------------------------------------- 入力のファイル


function Skip-SourceFile {
    #     まとめられないファイルを除き、知らせて、目次に書くために覚える
    param($File, [string] $Reason, [string] $Detail)
    if ($Detail) { $Detail = "（$Detail）" }
    $File.ReadPath = $null
    Write-Warning ('{0}: {1}{2}' -f $Reason, $File.Path, $Detail)
    $script:NotMerged.Add(@{ Name = $File.Name; Path = $File.Path; Modified = $File.Modified; Reason = $Reason + $Detail })
}

function Skip-SourceSheet {
    param($File, [string] $Sheet, [string] $Reason)
    # 途中で読めないブックが見つかると、ほかのブックを開き直すので、同じシートを 2 回覚えない
    if (@($script:NotMerged | Where-Object { $_.Path -eq $File.Path -and $_.Sheet -eq $Sheet }).Count -gt 0) { return }
    Write-Warning ('{0}: {1} の {2}' -f $Reason, $File.Name, $Sheet)
    $script:NotMerged.Add(@{ Name = $File.Name; Path = $File.Path; Sheet = $Sheet; Modified = $File.Modified; Reason = $Reason })
}

function Convert-OldBooks {
    #     .xls・.xlsb を、Excel で .xlsx の写しにする（一時フォルダに保存する。元のファイルは変えない）
    param($Files, [string] $TempDir)
    $old = @($Files | Where-Object { @('.xls', '.xlsb') -contains $_.Extension })
    if ($old.Count -eq 0) { return }
    if ($NoExcel) { foreach ($f in $old) { Skip-SourceFile $f "$($f.Extension) は Excel が無いと読めないので、まとめません（-NoExcel を指定）" }; return }
    $excel = $null
    try { $excel = New-Object -ComObject Excel.Application }
    catch { foreach ($f in $old) { Skip-SourceFile $f "$($f.Extension) を読むには Excel が必要なので、まとめません（.xlsx で保存し直してください）" }; return }
    try {
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.AskToUpdateLinks = $false
        $excel.EnableEvents = $false
        try { $excel.AutomationSecurity = 3 } catch { }   # マクロを動かさない
        New-Item -ItemType Directory -Force -Path $TempDir | Out-Null
        $n = 0
        foreach ($f in $old) {
            $n++
            $wb = $null
            $copy = Join-Path $TempDir ('{0}.xlsx' -f $n)
            try {
                # 読み取り専用・リンク更新なし。ダミーのパスワードを渡し、保護ファイルで入力待ちにならないようにする
                try { $wb = $excel.Workbooks.Open($f.Path, 0, $true, [Type]::Missing, 'x', 'x', $true) }
                catch {
                    if ($_.Exception.Message -match 'パスワード|password') { throw }
                    $wb = $excel.Workbooks.Open($f.Path, 0, $true)
                }
                $wb.SaveAs($copy, 51)
                $f.ReadPath = $copy
            }
            catch { Skip-SourceFile $f 'Excel で開けないので、まとめません' $_.Exception.Message }
            finally {
                if ($null -ne $wb) {
                    try { $wb.Close($false) } catch { }
                    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch { }
                }
            }
        }
    }
    finally {
        try { $excel.Quit() } catch { }
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) } catch { }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

function Open-SourceBooks {
    #     まとめるブックを開き、番号とシートの新しい名前を決める
    param($Files)
    $books = New-Object System.Collections.Generic.List[object]
    $used = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    [void]$used.Add($IndexSheetName)
    $narrow = $SkipHiddenSheets -or $SheetNamePattern -or $SheetNameExclude
    $index = 0
    foreach ($f in $Files) {
        if (-not $f.ReadPath) { continue }
        try { $book = Open-SourceBook $f }
        catch {
            # ZIP として読めない（パスワード付き・破損）ときの .NET の文（英語）は出さない
            if ($_.Exception.InnerException -is [System.IO.InvalidDataException]) { Skip-SourceFile $f '開けないので、まとめません（壊れているか、パスワードが付いています）' }
            else { Skip-SourceFile $f '開けないので、まとめません' $_.Exception.Message }
            continue
        }
        if ($books.Count -gt 0 -and $book.Date1904 -ne $books[0].Date1904) {
            $book.Package.Zip.Dispose()
            Skip-SourceFile $f '日付の数え方（1904 年から計算する設定）がほかのブックと違い、日付がずれるので、まとめません'
            continue
        }
        $no = $books.Count + 1
        $selected = 0
        foreach ($s in $book.Sheets) {
            if ($narrow -and -not (Test-SheetSelected $s.Name $s.State)) { continue }
            if (@('worksheet', 'chartsheet') -notcontains $s.Kind) { Skip-SourceSheet $f $s.Name 'ワークシートでもグラフシートでもないので（マクロシートなど）、まとめません'; continue }
            if ($null -eq (Get-PackageEntry -Package $book.Package -PartName $s.Part)) { Skip-SourceSheet $f $s.Name 'シートの中身が無いので、まとめません'; continue }
            $s.NewName = Get-NewSheetName $no $s.Name $used
            $index++
            $s.OutIndex = $index
            $selected++
        }
        if ($selected -eq 0) {
            $book.Package.Zip.Dispose()
            Skip-SourceFile $f 'まとめるシートが無いので、除きました'
            continue
        }
        $book.No = $no
        $book.Styles = Read-BookStyles $book.Package $book.StylesPart
        $book.Mdw = $book.Styles.Mdw
        $books.Add($book)
    }
    return , $books
}

# ---------------------------------------------------------------- 実行


$script:OutPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutXlsx)
if ([System.IO.Path]::GetExtension($script:OutPath) -ne '.xlsx') { throw "保存先は .xlsx のファイルにしてください: $OutXlsx" }
$script:OutDir = [System.IO.Path]::GetDirectoryName($script:OutPath)

$script:Ns = New-Object System.Xml.XmlNamespaceManager((New-Object System.Xml.NameTable))
$script:Ns.AddNamespace('m', $MainNs)
$script:Ns.AddNamespace('a', $DrawNs)
$script:Ns.AddNamespace('c', $ChartNs)
$script:Ns.AddNamespace('xm', 'http://schemas.microsoft.com/office/excel/2006/main')

$script:Out = $null
$script:Notes = [ordered]@{}
$script:NotMerged = New-Object System.Collections.Generic.List[object]   # まとめなかったファイル・シート（目次の終わりに書く）
$script:Themes = New-KeyTable               # テーマの XML → 色とフォント
$tempDir = Join-Path ([System.IO.Path]::GetTempPath()) ('Merge-Excel_' + [guid]::NewGuid().ToString('N'))
$tempFile = $script:OutPath + '.~tmp' + [guid]::NewGuid().ToString('N').Substring(0, 8)
$books = $null
try {
    $files = Get-MergeSourceFiles -Paths $Path -OutPath $script:OutPath -SkipTools @([System.IO.Path]::GetFileName($PSCommandPath)) -NoRecurse:$NoRecurse -NotMerged $script:NotMerged
    if ($files.Count -eq 0) { throw 'まとめる Excel のファイルがありません' }
    Convert-OldBooks $files $tempDir
    New-Item -ItemType Directory -Force -Path $script:OutDir | Out-Null

    # 途中で読めないブックが見つかったら、そのブックを除いて最初からまとめ直す（書きかけのシートを残さないため）
    while ($true) {
        $books = Open-SourceBooks $files
        if ($books.Count -eq 0) { throw 'まとめられる Excel のファイルがありませんでした' }
        $base = $books[0]
        $base.IsBase = $true
        $script:Date1904 = $base.Date1904
        $themeBook = @($books | Where-Object { $_.Theme })[0]
        if ($themeBook -and -not $base.Theme) { $base.Theme = $themeBook.Theme }
        $script:Out = New-OutputBook $tempFile
        Write-OutText '_rels/.rels' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{0}"><Relationship Id="rId1" Type="{1}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="{1}/custom-properties" Target="docProps/custom.xml"/></Relationships>' -f $PackageRelNs, $RelNs)
        Write-OutText 'docProps/custom.xml' (ConvertTo-OutputMarkerXml ([System.IO.Path]::GetFileName($PSCommandPath))) 'application/vnd.openxmlformats-officedocument.custom-properties+xml'
        $failed = $false
        foreach ($book in $books) {
            Write-Progress -Activity 'Excel をまとめています' -Status $book.File.Name -PercentComplete (100 * ($book.No - 1) / $books.Count)
            try { Add-Book $book $base }
            catch {
                Write-Verbose $_.ScriptStackTrace
                Skip-SourceFile $book.File '読めないところがあるので、まとめません' $_.Exception.Message
                $failed = $true
                break
            }
        }
        if (-not $failed) { break }
        Close-OutputBook
        foreach ($b in $books) { $b.Package.Zip.Dispose() }
    }
    Write-WorkbookParts $base $themeBook
    $sheets = $script:Out.Sheets.ToArray()
    Close-OutputBook
    Write-Progress -Activity 'Excel をまとめています' -Completed
    try { [System.IO.File]::Copy($tempFile, $script:OutPath, $true) }
    catch { throw "保存できませんでした。同名のファイルを Excel で開いていませんか: $($script:OutPath)（$($_.Exception.Message)）" }
}
finally {
    Close-OutputBook
    if ($books) { foreach ($b in $books) { $b.Package.Zip.Dispose() } }
    Remove-Item -LiteralPath $tempFile -Force -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath $tempDir) { Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue }
}

$skipped = @($files | Where-Object { -not $_.ReadPath }).Count
Write-Host ('{0} ファイル・{1} シートを 1 つにまとめました: {2}' -f $books.Count, $sheets.Count, $script:OutPath)
if ($skipped -gt 0) { Write-Host ('まとめなかったファイル: {0} 件（「{1}」のシートの終わりに、理由と一緒に書きました）' -f $skipped, $IndexSheetName) }
$noted = @($sheets | Where-Object { $_.Sheet.Notes.Count -gt 0 }).Count
if ($noted -gt 0) { Write-Host ('引き継がなかったもの・変えたものがあるシート: {0} 枚（「{1}」のシートの右端の列にあります）' -f $noted, $IndexSheetName) }

foreach ($s in $sheets) {
    [pscustomobject]@{ No = $s.Book.No; Sheet = $s.Sheet.NewName; SourceFile = $s.Book.File.Name; SourceSheet = $s.Sheet.Name; State = (Get-StateText $s.Sheet.State $s.Sheet.Kind); SourcePath = $s.Book.File.Path; Modified = $s.Book.File.Modified; Note = ($s.Sheet.Notes -join '、') }
}

# .SYNOPSIS
#     複数の Excel を、元のファイルとシートが分かる形で 1 つのブックにまとめます（Excel 不要）。
#
# .DESCRIPTION
#     指定したファイル・フォルダの中のブックのシートを、書式・図形・画像・グラフごと 1 つの .xlsx に写します。元のファイルは変えません。
#
#       ・先頭に「目次」のシートを作り、シートごとに、元のファイル・元のシート・更新日時・元の場所（フルパス）を書きます。
#         まとめたシートの名前をクリックすると、そのシートを開きます
#       ・シートの名前は「ブックの番号_元のシート名」（1_表紙・2_表紙）にします。31 文字を超える分は切りますが、元の名前は目次に残ります
#       ・シートどうしを参照する数式・名前の定義・入力規則・条件付き書式・グラフ・リンクは、新しいシート名に直します
#       ・ヘッダー／フッターのファイル名（&F）・シート名（&A）は、元の名前の文字にするので、印刷しても元のファイルが分かります
#       ・テーブル名・名前の定義がほかのブックと重なるときは「名前_2」のように変え、数式も直します
#
#     マクロ・ピボットテーブル・スライサーなど、引き継がないものがあります（値はセルに残ります）。引き継がなかったものは、
#     目次の右端の列にシートごとに書きます。
#     まとめたブックには印を付けるので、設計書のフォルダに置いても、設計書を読むツールは読みません。
#
# .PARAMETER Path
#     まとめるファイル・フォルダ（複数・ワイルドカード可）。指定した順にまとめます。フォルダの中はパスの順です。
#
# .PARAMETER OutXlsx
#     まとめたブックの保存先（.xlsx）。同じ名前のファイルがあれば上書きします。
#
# .PARAMETER SheetNamePattern
#     まとめるシートの名前（正規表現）。指定した名前のシートだけをまとめます。
#
# .PARAMETER SheetNameExclude
#     まとめないシートの名前（正規表現。例: '^(表紙|改訂履歴)$'）。
#
# .PARAMETER SkipHiddenSheets
#     非表示のシートをまとめません。省略すると、非表示のまままとめます。
#
# .PARAMETER NoRecurse
#     サブフォルダの中のファイルをまとめません。
#
# .PARAMETER NoExcel
#     Excel を起動しません（.xls・.xlsb はまとめません）。
#
# .EXAMPLE
#     # フォルダの中の Excel を全部まとめる
#     .\Merge-Excel.ps1 D:\設計書\詳細設計 D:\詳細設計_まとめ.xlsx
#
# .EXAMPLE
#     # ファイルを選んでまとめる（表紙と改訂履歴は除く）
#     .\Merge-Excel.ps1 -Path D:\設計書\画面一覧.xlsx, D:\設計書\テーブル定義書.xlsx -OutXlsx D:\まとめ.xlsx -SheetNameExclude '^(表紙|改訂履歴)$'
#
# .OUTPUTS
#     まとめたシートごとに 1 件（No・Sheet・SourceFile・SourceSheet・State・SourcePath・Modified・Note）。
#
# .NOTES
#     要件: PowerShell 5.1 以降。.xls・.xlsb をまとめるときだけ Excel が必要です。同じフォルダに ExcelTools.psm1 が必要です。
