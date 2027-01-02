#     tools 以下のスクリプトで共通に使う部品。Excel ファイル（Open XML）を Excel なしで読み書きする。
#
#     使い方（スクリプトの先頭で）:
#         Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
#
#     このファイルは UTF-8（BOM 付き）で保存すること（Windows PowerShell 5.1 が日本語を正しく読むため）。

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.Xml

$invariant = [System.Globalization.CultureInfo]::InvariantCulture

# 外部実体の読み込みを禁止して XML を読む（XXE 対策）
$script:XmlSettings = New-Object System.Xml.XmlReaderSettings
$script:XmlSettings.DtdProcessing  = [System.Xml.DtdProcessing]::Prohibit
$script:XmlSettings.XmlResolver    = $null
$script:XmlSettings.IgnoreComments = $true
$script:XmlSettings.CloseInput     = $true
# 書き換えるパーツを読むとき（コメントも残す）
$script:XmlEditSettings = $script:XmlSettings.Clone()
$script:XmlEditSettings.IgnoreComments = $false

# ---------------------------------------------------------------- 共通

function ConvertTo-ColumnName {
    # 1 始まりの列番号を A, B, ..., Z, AA, ... に変換する
    param([int] $Index)

    $name = ''
    while ($Index -gt 0) {
        $m = ($Index - 1) % 26
        $name = [string][char](65 + $m) + $name
        $Index = [int][math]::Floor(($Index - 1) / 26)
    }
    return $name
}

$script:ColumnIndexes = @{}   # 列の文字 → 列番号（Get-ColumnIndex）

function Get-ColumnIndex {
    # "AB12" のようなセル番地から列番号（1 始まり）を取り出す
    param([string] $Ref)

    # セルの数だけ呼ばれることがあるので、列の文字だけ（"AB"）のときは、一度求めた番号を使う
    $col = $script:ColumnIndexes[$Ref]
    if ($null -ne $col) { return $col }
    $col = 0
    foreach ($ch in $Ref.ToUpperInvariant().ToCharArray()) {
        if ($ch -lt 'A' -or $ch -gt 'Z') { break }
        $col = $col * 26 + ([int]$ch - 64)
    }
    if ($Ref.Length -le 3 -and $Ref -match '^[A-Za-z]+$') { $script:ColumnIndexes[$Ref] = $col }
    return $col
}

$script:XmlSpecial = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF<>&"'']')   # XML の文字にするとき、除く文字と置き換える文字（ConvertTo-XmlText）

function ConvertTo-XmlText {
    param([string] $Text)
    if ($null -eq $Text) { return '' }
    if (-not $script:XmlSpecial.IsMatch($Text)) { return $Text }
    $Text = [regex]::Replace($Text, '[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]', '')
    return [System.Security.SecurityElement]::Escape($Text)
}

function Read-TextFile {
    #     テキストファイル（CSV など）を読む。BOM 付き・BOM なしの UTF-8 と、Excel が日本語の Windows で保存する Shift_JIS に対応する
    param([string] $Path)
    # Excel で開いている最中のファイルも読めるよう、共有モードで開く（ReadAllBytes は開いている CSV を読めない）
    $stream = New-Object System.IO.FileStream($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
    try {
        $buffer = New-Object System.IO.MemoryStream
        $stream.CopyTo($buffer)
        $bytes = $buffer.ToArray()
    }
    finally { $stream.Dispose() }
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) { return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3) }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2) }
    try { return (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) }
    catch { return [System.Text.Encoding]::GetEncoding(932).GetString($bytes) }
}

function Group-InOrder {
    #     Group-Object と同じく値ごとにまとめ（大文字小文字は区別しない）、まとまりを最初に出てきた順に返す。
    #     Group-Object のまとまりの並びは、Windows PowerShell 5.1 では出てきた順、PowerShell 7 では値の順と違うため、
    #     並びが結果に出るところ（同じ数のときに選ぶもの・表や件数の並び）は、これでまとめて版によらずそろえる。
    #     Property: プロパティ名か、値を返すスクリプトブロック（$_ が要素）
    #     戻り値: @{ Name; Count; Group; Index（最初に出てきた順。0 始まり） } の並び
    param(
        [Parameter(Mandatory = $true, Position = 0)] $Property,
        [Parameter(ValueFromPipeline = $true)] $InputObject
    )
    begin {
        $map = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
        $order = New-Object System.Collections.Generic.List[object]
    }
    process {
        if ($Property -is [scriptblock]) { $key = [string](ForEach-Object -InputObject $InputObject -Process $Property) }
        else { $key = [string]$InputObject.$Property }
        if (-not $map.ContainsKey($key)) {
            $map[$key] = New-Object System.Collections.Generic.List[object]
            $order.Add($key)
        }
        $map[$key].Add($InputObject)
    }
    end {
        for ($i = 0; $i -lt $order.Count; $i++) {
            $items = $map[$order[$i]]
            [pscustomobject]@{ Name = $order[$i]; Count = $items.Count; Group = $items.ToArray(); Index = $i }
        }
    }
}

# ---------------------------------------------------------------- 読み取り（xlsx / xlsm の ZIP パッケージ）

function Open-ZipPackage {
    param([string] $FilePath)

    # Excel で開いている最中のファイルも読めるよう、共有モードで開く
    $share  = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    $stream = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    }
    catch {
        $stream.Dispose()
        throw
    }

    # パーツ名の大文字小文字が規定と違うファイルがあるため、小文字で引けるようにしておく
    $entries = @{}
    foreach ($e in $zip.Entries) { $entries[$e.FullName.ToLowerInvariant()] = $e }

    return [pscustomobject]@{ Zip = $zip; Entries = $entries }
}

function Get-PackageEntry {
    param($Package, [string] $PartName)
    return $Package.Entries[$PartName.TrimStart('/').ToLowerInvariant()]
}

function New-PartXmlReader {
    param($Package, [string] $PartName)

    $entry = Get-PackageEntry -Package $Package -PartName $PartName
    if ($null -eq $entry) { return $null }
    return [System.Xml.XmlReader]::Create($entry.Open(), $script:XmlSettings)
}

function Test-PartText {
    #     パーツの XML に Text（要素の名前など）があるか。パーツが無ければ $false
    param($Package, [string] $PartName, [string] $Text)
    if (-not $PartName) { return $false }
    $entry = Get-PackageEntry -Package $Package -PartName $PartName
    if ($null -eq $entry) { return $false }
    $sr = New-Object System.IO.StreamReader($entry.Open())
    try { return $sr.ReadToEnd().Contains($Text) } finally { $sr.Dispose() }
}

function Get-GapPattern {
    #     語の途中に改行や空白が入った文字（「受注↵番号」「氏　名」）を探す正規表現。受注番号 → 受\s*注\s*番\s*号。
    #     英数字の間には入れない（「ID」で「API Design」に一致しないように）。短い語・空白のある語・英数字だけの語は空
    param([string] $Word)
    if ($Word.Length -lt 2 -or $Word.Length -gt 60 -or $Word -match '\s') { return '' }
    $sb = New-Object System.Text.StringBuilder
    $any = $false
    for ($i = 0; $i -lt $Word.Length; $i++) {
        [void]$sb.Append([regex]::Escape([string]$Word[$i]))
        if ($i + 1 -lt $Word.Length -and -not [char]::IsLowSurrogate($Word[$i + 1]) -and ([int]$Word[$i] -gt 127 -or [int]$Word[$i + 1] -gt 127)) { [void]$sb.Append('\s*'); $any = $true }
    }
    if ($any) { return $sb.ToString() }
    return ''
}

function Find-GapText {
    #     セルの文字のうち、語の途中に改行や空白が入っているもの（前後の文字を付けて 1 行にしたもの。同じものは 1 つ）。
    #     セルの検索・置換は改行や空白をまたいでは一致しないので、残っていることに気づけるようにする。Regex: Get-GapPattern の正規表現。
    #     PartName: 共有文字列のパーツ。Excel 以外が作ったブックには無いことがあるので、そのときはシート（セルに直接書いた文字）を見る
    #     Text: 共有文字列の XML をもう読んであれば、その文字（読み直さない）
    param($Package, [string] $PartName, [string[]] $SheetParts, [regex] $Regex, [string] $Text)
    $parts = @($PartName)
    if (-not $PartName) { $parts = @($SheetParts); $Text = '' }
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    foreach ($part in $parts) {
        $xml = $Text
        if (-not $xml) {
            $entry = Get-PackageEntry -Package $Package -PartName $part
            if ($null -eq $entry) { continue }
            $sr = New-Object System.IO.StreamReader($entry.Open())
            try { $xml = $sr.ReadToEnd() } finally { $sr.Dispose() }
        }
        $xml = $xml.Replace('_x000D_', '')
        # Excel 以外が作ったブックでは、日本語が &#21463; の形で書かれていることがある
        if ($xml.IndexOf('&#', [System.StringComparison]::Ordinal) -ge 0) {
            $xml = [regex]::Replace($xml, '&#([0-9]{2,5});', { param($c) $n = [int]$c.Groups[1].Value; if ($n -eq 10 -or $n -eq 13 -or ($n -gt 127 -and $n -lt 65536)) { [string][char]$n } else { $c.Value } })
        }
        foreach ($hit in $Regex.Matches($xml)) {
            if ($hit.Value -notmatch '\s') { continue }
            $from = $xml.LastIndexOf([char]'>', $hit.Index) + 1
            # セルの文字（<t>）だけを見る（シートの XML には、数式・入力規則などの文字もある）
            if ($xml.LastIndexOf('<t', $hit.Index, [System.StringComparison]::Ordinal) -ne $xml.LastIndexOf([char]'<', $hit.Index)) { continue }
            $from = [math]::Max($from, $hit.Index - 8)
            $to = $xml.IndexOf([char]'<', $hit.Index)
            if ($to -lt 0) { $to = $xml.Length }
            $to = [math]::Min($to, $hit.Index + $hit.Length + 8)
            $found = [regex]::Replace($xml.Substring($from, $to - $from).Trim(), '[\r\n]+', '↵')
            if ($seen.Add($found)) { $found }
        }
    }
}

function Read-PartXml {
    #     KeepSpace: 空白だけの要素（図形の文字の <a:t> </a:t> など）の空白も残す。付けないと空の要素になる
    param($Package, [string] $PartName, [switch] $KeepSpace)

    $entry = Get-PackageEntry -Package $Package -PartName $PartName
    if ($null -eq $entry) { return $null }
    $reader = [System.Xml.XmlReader]::Create($entry.Open(), $script:XmlSettings)
    try {
        $doc = [System.Xml.XmlDocument]::new()
        $doc.XmlResolver = $null
        $doc.PreserveWhitespace = [bool]$KeepSpace
        $doc.Load($reader)
        return $doc
    }
    finally {
        $reader.Dispose()
    }
}

function Read-PartXmlForEdit {
    #     書き換えるパーツを読む。空白やコメントも含めてそのまま保つ（書き戻したときに、変えていない文字列が変わらないように）
    param($Package, [string] $PartName)

    $entry = Get-PackageEntry -Package $Package -PartName $PartName
    if ($null -eq $entry) { return $null }
    $reader = [System.Xml.XmlReader]::Create($entry.Open(), $script:XmlEditSettings)
    try {
        $doc = [System.Xml.XmlDocument]::new()
        $doc.XmlResolver = $null
        $doc.PreserveWhitespace = $true
        $doc.Load($reader)
        return $doc
    }
    finally { $reader.Dispose() }
}

function Write-XmlStream {
    #     XmlDocument を、UTF-8 でストリームに書く（書き方は ConvertTo-XmlString と同じ。ストリームは閉じない）
    param([System.Xml.XmlDocument] $Document, [System.IO.Stream] $Stream)

    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $settings.Indent = $false
    $settings.NewLineHandling = [System.Xml.NewLineHandling]::Entitize
    $writer = [System.Xml.XmlWriter]::Create($Stream, $settings)
    try { $Document.Save($writer) } finally { $writer.Dispose() }
}

function ConvertFrom-XmlStringForEdit {
    #     パーツの XML の文字列を、Read-PartXmlForEdit と同じように読む
    param([string] $Text)
    $reader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($Text)), $script:XmlEditSettings)
    try {
        $doc = [System.Xml.XmlDocument]::new()
        $doc.XmlResolver = $null
        $doc.PreserveWhitespace = $true
        $doc.Load($reader)
        return $doc
    }
    finally { $reader.Dispose() }
}

function ConvertTo-XmlString {
    #     XmlDocument を、UTF-8 の宣言付きの文字列にする（字下げや改行は足さない）。
    #     属性の中の改行・タブ（入力規則のメッセージなどの &#10;）と文字の中の CR は文字参照で書く（そのまま書くと、読むときに空白・改行に変わる）。
    #     文字の中の改行（LF）はそのまま書く
    param([System.Xml.XmlDocument] $Document)

    $ms = New-Object System.IO.MemoryStream
    Write-XmlStream $Document $ms
    return [System.Text.Encoding]::UTF8.GetString($ms.ToArray())
}

function Resolve-PartName {
    # リレーションの Target（相対パス）をパッケージ内の絶対パーツ名にする
    param([string] $SourcePart, [string] $TargetPath)

    if ($TargetPath.StartsWith('/')) { return $TargetPath.TrimStart('/') }

    $dir = ''
    $slash = $SourcePart.LastIndexOf([char]'/')
    if ($slash -ge 0) { $dir = $SourcePart.Substring(0, $slash) }

    $parts = [System.Collections.Generic.List[string]]::new()
    if ($dir) { foreach ($seg in $dir.Split('/')) { $parts.Add($seg) } }
    foreach ($seg in $TargetPath.Split('/')) {
        if ($seg -eq '..') { if ($parts.Count -gt 0) { $parts.RemoveAt($parts.Count - 1) } }
        elseif ($seg -ne '.' -and $seg -ne '') { $parts.Add($seg) }
    }
    return ($parts -join '/')
}

function Get-PartRelationships {
    #     パーツのリレーション（_rels/*.rels）を読み、Id / 種類 / 解決済みパーツ名を返す
    param($Package, [string] $PartName)

    $slash = $PartName.LastIndexOf([char]'/')
    if ($slash -ge 0) {
        $relsName = $PartName.Substring(0, $slash) + '/_rels/' + $PartName.Substring($slash + 1) + '.rels'
    }
    else {
        $relsName = '_rels/' + $PartName + '.rels'
    }

    $list = New-Object System.Collections.Generic.List[object]
    # 無いことが多く、シートごとに呼ばれるので、開く前に有無を見る
    if (-not $Package.Entries.ContainsKey($relsName.TrimStart('/').ToLowerInvariant())) { return ,$list }
    $doc = Read-PartXml -Package $Package -PartName $relsName
    if ($null -eq $doc) { return ,$list }

    $folder = ''
    if ($slash -ge 0) { $folder = $PartName.Substring(0, $slash + 1) }
    foreach ($rel in $doc.SelectNodes("//*[local-name()='Relationship']")) {
        if ($rel.GetAttribute('TargetMode') -eq 'External') { continue }
        $type = $rel.GetAttribute('Type')
        # ほとんどは「worksheets/sheet1.xml」のように下のパーツなので、つなぐだけでよい（ファイルとシートの数だけ呼ばれるので、関数を呼ばない）
        $target = $rel.GetAttribute('Target')
        if ($target -match '^/|(?:^|/)\.{0,2}(?:/|$)') { $target = Resolve-PartName -SourcePart $PartName -TargetPath $target }
        else { $target = $folder + $target }
        $list.Add([pscustomobject]@{
            Id     = $rel.GetAttribute('Id')
            Kind   = $type.Substring($type.LastIndexOf([char]'/') + 1)
            Target = $target
        })
    }
    return ,$list
}

function Get-RelationshipIdAttribute {
    # r:id 属性を名前空間（Transitional / Strict）によらず取り出す
    param([System.Xml.XmlElement] $Element)

    # ほとんどは Transitional なので、先に見る（属性を順に見るより速い）
    $id = $Element.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    if ($id) { return $id }
    foreach ($a in $Element.Attributes) {
        if ($a.LocalName -eq 'id' -and $a.NamespaceURI -like '*relationships') { return $a.Value }
    }
    return $null
}

# ---------------------------------------------------------------- 図形・画像を読む（xlsx / xlsm の描画パーツ。Compare-Excel・Test-ScreenNumbers）


$script:ImageHash = [System.Security.Cryptography.SHA256]::Create()

function Get-ImageSize {
    #     画像の大きさ（ピクセル。PNG・JPEG・GIF・BMP）。わからなければ 0, 0
    param([byte[]] $Bytes)
    $n = $Bytes.Length
    $be = { param($i) [int]([long]$Bytes[$i] * 16777216 + [long]$Bytes[$i + 1] * 65536 + [long]$Bytes[$i + 2] * 256 + [long]$Bytes[$i + 3]) }
    if ($n -ge 24 -and $Bytes[0] -eq 0x89 -and $Bytes[1] -eq 0x50 -and $Bytes[2] -eq 0x4E -and $Bytes[3] -eq 0x47) { return @((& $be 16), (& $be 20)) }
    if ($n -ge 10 -and $Bytes[0] -eq 0x47 -and $Bytes[1] -eq 0x49 -and $Bytes[2] -eq 0x46) { return @(([int]$Bytes[6] + [int]$Bytes[7] * 256), ([int]$Bytes[8] + [int]$Bytes[9] * 256)) }
    if ($n -ge 26 -and $Bytes[0] -eq 0x42 -and $Bytes[1] -eq 0x4D) { return @([System.BitConverter]::ToInt32($Bytes, 18), [math]::Abs([System.BitConverter]::ToInt32($Bytes, 22))) }
    if ($n -ge 4 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xD8) {
        # JPEG: SOF（C0〜CF のうち C4・C8・CC を除く）の高さと幅
        $i = 2
        while ($i + 8 -lt $n) {
            if ($Bytes[$i] -ne 0xFF) { $i++; continue }
            $m = $Bytes[$i + 1]
            if ($m -eq 0xFF) { $i++; continue }
            if ($m -ge 0xC0 -and $m -le 0xCF -and $m -ne 0xC4 -and $m -ne 0xC8 -and $m -ne 0xCC) { return @(([int]$Bytes[$i + 7] * 256 + [int]$Bytes[$i + 8]), ([int]$Bytes[$i + 5] * 256 + [int]$Bytes[$i + 6])) }
            if ($m -eq 0x01 -or ($m -ge 0xD0 -and $m -le 0xD9)) { $i += 2; continue }
            $i += 2 + [int]$Bytes[$i + 2] * 256 + [int]$Bytes[$i + 3]
        }
    }
    return @(0, 0)
}

function Get-DrawingXfrm {
    #     図形の位置と大きさ（xfrm の off・ext。グループは中の図形の座標の chOff・chExt も）。無ければ $null
    param([System.Xml.XmlElement] $Node)
    $x = $Node.SelectSingleNode("*[local-name()='spPr' or local-name()='grpSpPr']/*[local-name()='xfrm'] | *[local-name()='xfrm']")
    if (-not $x) { return $null }
    $get = { param($name, $a, $b) $e = $x.SelectSingleNode("*[local-name()='$name']"); if ($e) { , @([double]$e.GetAttribute($a), [double]$e.GetAttribute($b)) } }
    $off = & $get 'off' 'x' 'y'
    $ext = & $get 'ext' 'cx' 'cy'
    if (-not $off -or -not $ext) { return $null }
    $chOff = & $get 'chOff' 'x' 'y'
    $chExt = & $get 'chExt' 'cx' 'cy'
    if (-not $chOff) { $chOff = $off }
    if (-not $chExt) { $chExt = $ext }
    return [pscustomobject]@{ X = $off[0]; Y = $off[1]; W = $ext[0]; H = $ext[1]; CX = $chOff[0]; CY = $chOff[1]; CW = $chExt[0]; CH = $chExt[1] }
}

function Get-MediaInfo {
    #     画像のパーツの、中身の要約（Hash。読めなければ空）と大きさ（Width Height。わからなければ 0）。Images はパーツ名 → 返り値（使い回す）
    param($Package, [string] $PartName, [hashtable] $Images)
    if ($Images.ContainsKey($PartName)) { return $Images[$PartName] }
    $info = [pscustomobject]@{ Hash = ''; Width = 0; Height = 0 }
    $entry = Get-PackageEntry -Package $Package -PartName $PartName
    if ($entry) {
        $ms = New-Object System.IO.MemoryStream
        $st = $entry.Open()
        try { $st.CopyTo($ms) } finally { $st.Dispose() }
        $bytes = $ms.ToArray()
        $info.Hash = ([System.BitConverter]::ToString($script:ImageHash.ComputeHash($bytes))).Replace('-', '').Substring(0, 16).ToLowerInvariant()
        $size = Get-ImageSize $bytes
        $info.Width = $size[0]; $info.Height = $size[1]
    }
    $Images[$PartName] = $info
    return $info
}

function Add-DrawingItem {
    #     図形を 1 つ一覧に足す（グループなら中のものも）。Top はいちばん外のグループ（Name と、グループの座標での X Y W H。
    #     シートに直接置いたものは $null）、Transform はグループの中の図形の座標を、いちばん外のグループの座標にする倍率と移動（SX TX SY TY）
    param($Items, [System.Xml.XmlElement] $Node, $Anchor, [string] $Cell, [string] $ParentPath, $Top, $Transform, $Package, $Rels, [hashtable] $Images, [switch] $Figures)
    $nv = $Node.SelectSingleNode("*[starts-with(local-name(), 'nv')]/*[local-name()='cNvPr']")
    $name = ''; $hidden = $false; $descr = ''
    if ($nv) { $name = $nv.GetAttribute('name'); $hidden = @('1', 'true') -contains $nv.GetAttribute('hidden'); $descr = $nv.GetAttribute('descr') }
    $text = ''
    if ($Node.LocalName -eq 'sp') {
        # 段落と、段落の中の改行（<a:br>。Shift+Enter の改行）を改行にしてつなぐ（Search-Excel と同じ）
        $text = (@($Node.SelectNodes("*[local-name()='txBody']/*[local-name()='p']") | ForEach-Object { -join @($_.SelectNodes(".//*[local-name()='t' or local-name()='br']") | ForEach-Object { if ($_.LocalName -eq 'br') { "`n" } else { $_.InnerText } }) }) -join "`n").TrimEnd("`n")
    }
    elseif ($Figures -and $Node.LocalName -eq 'graphicFrame') { $text = (Get-GraphicFrameTexts -Package $Package -Frame $Node -DrawingRels $Rels) -join "`n" }
    $path = $name
    if ($ParentPath) { $path = $ParentPath + '/' + $name }
    $item = [pscustomobject]@{
        Name = $name; Kind = $Node.LocalName; Text = $text; Descr = $descr; Path = $path; Key = ''; Group = ''; Cell = $Cell; Anchor = $Anchor; Box = $null
        Hidden = $hidden; Bounds = $null; Size = $null; Crop = $null; Look = ''; Hash = ''; Media = ''; Width = 0; Height = 0
    }
    # 見た目の要約: 名前・番号（nvSpPr など）と、グループの中の図形（それぞれの要約がある）を除いた XML。
    # 画像などへの参照の番号（r:embed）は保存し直すと変わることがあるので除く（画像の中身は Hash で比べる）
    $look = -join @($Node.ChildNodes | Where-Object { $_ -is [System.Xml.XmlElement] -and -not $_.LocalName.StartsWith('nv') -and @('sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp', 'AlternateContent') -notcontains $_.LocalName } | ForEach-Object { $_.OuterXml })
    $look = [regex]::Replace($look, '\s\w+:(?:embed|link|id)="[^"]*"', '')
    $item.Look = ([System.BitConverter]::ToString($script:ImageHash.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($look)))).Replace('-', '').Substring(0, 16).ToLowerInvariant()
    $xf = Get-DrawingXfrm $Node
    if ($Top) {
        $item.Group = $Top.Name
        if ($xf -and $Transform -and $Top.W -gt 0 -and $Top.H -gt 0) {
            $item.Box = [pscustomobject]@{
                X = ($Transform.TX + $Transform.SX * $xf.X - $Top.X) / $Top.W; Y = ($Transform.TY + $Transform.SY * $xf.Y - $Top.Y) / $Top.H
                W = $Transform.SX * $xf.W / $Top.W; H = $Transform.SY * $xf.H / $Top.H
            }
            $item.Size = [pscustomobject]@{ W = $item.Box.W * $Top.W; H = $item.Box.H * $Top.H }
        }
    }
    elseif ($xf -and $xf.W -gt 0 -and $xf.H -gt 0) { $item.Size = [pscustomobject]@{ W = $xf.W; H = $xf.H } }
    if ($Node.LocalName -eq 'pic') {
        # 画像の中身は、パーツごとに 1 回だけ読む（同じ画像を何か所にも貼ったとき）
        $blip = $Node.SelectSingleNode("*[local-name()='blipFill']/*[local-name()='blip']")
        # トリミング（srcRect の l t r b。1/1000 %）
        $src = $Node.SelectSingleNode("*[local-name()='blipFill']/*[local-name()='srcRect']")
        if ($src) {
            $crop = @{}
            foreach ($k in @('l', 't', 'r', 'b')) { $v = 0.0; [void][double]::TryParse($src.GetAttribute($k), [System.Globalization.NumberStyles]::Float, $invariant, [ref]$v); $crop[$k] = $v / 100000 }
            if ($crop.l -or $crop.t -or $crop.r -or $crop.b) { $item.Crop = [pscustomobject]@{ L = $crop.l; T = $crop.t; R = $crop.r; B = $crop.b } }
        }
        $rid = $null
        if ($blip) { foreach ($at in $blip.Attributes) { if ($at.LocalName -eq 'embed' -and $at.NamespaceURI -like '*relationships') { $rid = $at.Value } } }
        $target = $null
        if ($rid) { $target = @($Rels | Where-Object { $_.Id -eq $rid })[0] }
        if ($target) {
            $info = Get-MediaInfo $Package $target.Target $Images
            $item.Media = $target.Target; $item.Hash = $info.Hash; $item.Width = $info.Width; $item.Height = $info.Height
        }
    }
    $Items.Add($item)
    if ($Node.LocalName -ne 'grpSp') { return }
    # グループの中: 中の図形の座標（chOff・chExt）を、いちばん外のグループの座標にする
    $t = $null; $top2 = $Top
    if ($xf) {
        $sx = 1.0; if ($xf.CW -ne 0) { $sx = $xf.W / $xf.CW }
        $sy = 1.0; if ($xf.CH -ne 0) { $sy = $xf.H / $xf.CH }
        if ($Top) {
            if ($Transform) { $t = [pscustomobject]@{ SX = $Transform.SX * $sx; TX = $Transform.TX + $Transform.SX * ($xf.X - $xf.CX * $sx); SY = $Transform.SY * $sy; TY = $Transform.TY + $Transform.SY * ($xf.Y - $xf.CY * $sy) } }
        }
        else {
            $t = [pscustomobject]@{ SX = $sx; TX = $xf.X - $xf.CX * $sx; SY = $sy; TY = $xf.Y - $xf.CY * $sy }
            $top2 = [pscustomobject]@{ Name = $name; X = $xf.X; Y = $xf.Y; W = $xf.W; H = $xf.H }
        }
    }
    elseif (-not $Top) { $top2 = [pscustomobject]@{ Name = $name; X = 0; Y = 0; W = 0; H = 0 } }
    foreach ($child in $Node.ChildNodes) {
        if ($child -isnot [System.Xml.XmlElement]) { continue }
        # 互換用の書き方（mc:AlternateContent）は、Choice の中の図形を使う
        if ($child.LocalName -eq 'AlternateContent') { $child = $child.SelectSingleNode("*[local-name()='Choice']/*[local-name()='sp' or local-name()='pic' or local-name()='grpSp' or local-name()='graphicFrame' or local-name()='cxnSp']") }
        if (-not $child -or @('sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp') -notcontains $child.LocalName) { continue }
        Add-DrawingItem -Items $Items -Node $child -Anchor $Anchor -Cell $Cell -ParentPath $path -Top $top2 -Transform $t -Package $Package -Rels $Rels -Images $Images -Figures:$Figures
    }
}

function Read-SheetDrawingItems {
    #     シートの図形・画像（描画パーツ）を、文書の順に読む（グループの中のものも。互換用の代替表示（mc:Fallback）は除く）。
    #       Name・Kind（sp 図形 / pic 画像 / grpSp グループ / graphicFrame グラフ / cxnSp 線）・Text・Descr（代替テキスト）
    #       Path（グループの中なら「グループ名/名前」）・Key（Path#同じ Path の何番目か）・Group（グループの中なら、いちばん外のグループの名前）
    #       Cell（シートに置いた図形の左上のセル）・Anchor（R1 C1 OX OY と、R2 C2 EX EY（セルに合わせる）または W H。ピクセル。
    #       位置で置いたもの（absoluteAnchor）は、その位置のセルとセルの左上からのずれ。列の幅・行の高さは Get-SheetGeometry の目安）
    #       Box（グループの中のもの。いちばん外のグループの中での X Y W H の割合）・Hidden（非表示）
    #       Size（表示の大きさ W H。EMU。わからなければ $null）・Bounds（シートの上の位置と大きさ。Set-DrawingBounds で求める）
    #       Crop（画像のトリミング L T R B の割合。無ければ $null）・Look（名前を除いた見た目（位置・書式・文字）の要約）
    #       画像: Hash（中身の要約）・Media（パーツ名）・Width Height（画像の大きさ。わからなければ 0）
    #     Images は画像のパーツ名 → 中身の要約と大きさ（同じブックの中で使い回す）
    #     Figures: グラフ・SmartArt の文字も Text に入れる（Get-GraphicFrameTexts。付けないときは空）
    param($Package, [string] $SheetPart, [hashtable] $Images, [switch] $Figures)
    $items = New-Object System.Collections.Generic.List[object]
    $px = { param($node, $name) $n = $node.SelectSingleNode("*[local-name()='$name']"); if ($n) { [int][math]::Round([double]$n.InnerText / 9525) } else { 0 } }
    $num = { param($node, $name) $n = $node.SelectSingleNode("*[local-name()='$name']"); if ($n) { [int]$n.InnerText } else { 0 } }
    $geometry = $null
    # Get-PartRelationships は一覧を 1 つのまとまりで返すので、いったん変数に入れてから絞り込む
    $rels = Get-PartRelationships -Package $Package -PartName $SheetPart
    foreach ($rel in @($rels | Where-Object { $_.Kind -eq 'drawing' })) {
        $doc = Read-PartXml -Package $Package -PartName $rel.Target
        if (-not $doc) { continue }
        $drawingRels = Get-PartRelationships -Package $Package -PartName $rel.Target
        foreach ($a in $doc.SelectNodes("//*[(local-name()='twoCellAnchor' or local-name()='oneCellAnchor' or local-name()='absoluteAnchor') and not(ancestor::*[local-name()='Fallback'])]")) {
            $obj = $a.SelectSingleNode("*[local-name()='sp' or local-name()='pic' or local-name()='graphicFrame' or local-name()='grpSp' or local-name()='cxnSp']")
            $from = $a.SelectSingleNode("*[local-name()='from']")
            $pos = $a.SelectSingleNode("*[local-name()='pos']")
            if (-not $obj -or -not ($from -or $pos)) { continue }
            if ($from) { $anchor = [ordered]@{ R1 = (& $num $from 'row') + 1; C1 = (& $num $from 'col') + 1; OX = (& $px $from 'colOff'); OY = (& $px $from 'rowOff') } }
            else {
                # 位置で置いたもの（absoluteAnchor）は、シートの左上からの位置（EMU）にあるセルと、セルの左上からのずれにする
                if ($null -eq $geometry) {
                    $styles = @((Get-PartRelationships -Package $Package -PartName (Get-WorkbookSheetParts $Package).WorkbookPart) | Where-Object { $_.Kind -eq 'styles' } | ForEach-Object { $_.Target })[0]
                    $geometry = Get-SheetGeometry (Read-PartXml -Package $Package -PartName $SheetPart) (Get-MaxDigitWidth $Package $styles)
                }
                $x = [double]$pos.GetAttribute('x') / 9525; $y = [double]$pos.GetAttribute('y') / 9525
                $m = [regex]::Match((Get-SheetCell $geometry $x $y), '^([A-Z]+)(\d+)$')
                $anchor = [ordered]@{ R1 = [int]$m.Groups[2].Value; C1 = (Get-ColumnIndex $m.Groups[1].Value) }
                $p = Get-SheetPoint $geometry $anchor.C1 $anchor.R1
                $anchor.OX = [int][math]::Round($x - $p[0]); $anchor.OY = [int][math]::Round($y - $p[1])
            }
            $to = $a.SelectSingleNode("*[local-name()='to']")
            $ext = $a.SelectSingleNode("*[local-name()='ext']")
            if ($to) { $anchor.R2 = (& $num $to 'row') + 1; $anchor.C2 = (& $num $to 'col') + 1; $anchor.EX = (& $px $to 'colOff'); $anchor.EY = (& $px $to 'rowOff') }
            elseif ($ext) { $anchor.W = [int][math]::Round([double]$ext.GetAttribute('cx') / 9525); $anchor.H = [int][math]::Round([double]$ext.GetAttribute('cy') / 9525) }
            else { continue }
            $anchor = [pscustomobject]$anchor
            $cell = (ConvertTo-ColumnName $anchor.C1) + $anchor.R1
            Add-DrawingItem -Items $items -Node $obj -Anchor $anchor -Cell $cell -ParentPath '' -Top $null -Transform $null -Package $Package -Rels $drawingRels -Images $Images -Figures:$Figures
        }
    }
    $seen = @{}
    foreach ($it in $items) { $seen[$it.Path] = 1 + [int]$seen[$it.Path]; $it.Key = '{0}#{1}' -f $it.Path, $seen[$it.Path] }
    return , $items
}

function Get-PrintAreas {
    #     名前の定義 _xlnm.Print_Area（'シート'!$A$1:$H$40,'シート'!$J$1:$K$5）を、行・列の範囲の一覧にする。
    #     列全体（'シート'!$A:$H）は 1〜1048576 行目、行全体（'シート'!$1:$40）は A〜XFD 列の範囲にする
    param([string] $Text)
    $areas = New-Object System.Collections.Generic.List[object]
    # シート名（'一覧'!・コンマを含む 'A,B'! など）を除いてから、コンマで区切る
    foreach ($ref in [regex]::Replace([string]$Text, "'(?:[^']|'')*'!|[^',!]*!", '').Split(',')) {
        $cell = [regex]::Match($ref.Trim(), '^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$')
        $cols = [regex]::Match($ref.Trim(), '^\$?([A-Z]+):\$?([A-Z]+)$')
        $rows = [regex]::Match($ref.Trim(), '^\$?(\d+):\$?(\d+)$')
        if ($cell.Success) {
            $c0 = Get-ColumnIndex $cell.Groups[1].Value; $r0 = [int]$cell.Groups[2].Value
            $c1 = $c0; $r1 = $r0
            if ($cell.Groups[3].Success) { $c1 = Get-ColumnIndex $cell.Groups[3].Value; $r1 = [int]$cell.Groups[4].Value }
        }
        elseif ($cols.Success) { $c0 = Get-ColumnIndex $cols.Groups[1].Value; $c1 = Get-ColumnIndex $cols.Groups[2].Value; $r0 = 1; $r1 = 1048576 }
        elseif ($rows.Success) { $r0 = [int]$rows.Groups[1].Value; $r1 = [int]$rows.Groups[2].Value; $c0 = 1; $c1 = 16384 }
        else { continue }
        $areas.Add([pscustomobject]@{ R0 = $r0; R1 = $r1; C0 = $c0; C1 = $c1 })
    }
    return , $areas
}

function ConvertTo-PrintAreaText {
    #     印刷範囲（Get-PrintAreas の 1 つ）を Excel と同じ形の文字にする。列全体は A:H、行全体は 1:40、それ以外は A1:H40
    param($Area)
    if ($Area.R0 -eq 1 -and $Area.R1 -ge 1048576) { return '{0}:{1}' -f (ConvertTo-ColumnName $Area.C0), (ConvertTo-ColumnName $Area.C1) }
    if ($Area.C0 -eq 1 -and $Area.C1 -ge 16384) { return '{0}:{1}' -f $Area.R0, $Area.R1 }
    return '{0}{1}:{2}{3}' -f (ConvertTo-ColumnName $Area.C0), $Area.R0, (ConvertTo-ColumnName $Area.C1), $Area.R1
}

function Get-MaxDigitWidth {
    #     列の幅（文字数）をピクセルにするための、標準フォントの数字 1 文字の幅（ピクセル）の目安。
    #     日本語のフォント（游ゴシック・ＭＳ Ｐゴシックなど）は 11 ポイントで 8、欧文のフォント（Calibri など）は 7
    #     Doc: 読んである styles.xml（あれば、パーツを読み直さない）
    param($Package, [string] $StylesPart, $Doc)
    if ($null -eq $Doc -and $StylesPart) { $Doc = Read-PartXml -Package $Package -PartName $StylesPart }
    if ($null -eq $Doc) { return 7 }
    $font = $Doc.SelectSingleNode("//*[local-name()='fonts']/*[local-name()='font']")
    if ($null -eq $font) { return 7 }
    $name = ''; $size = 11.0
    $n = $font.SelectSingleNode("*[local-name()='name']")
    if ($n) { $name = $n.GetAttribute('val') }
    $z = $font.SelectSingleNode("*[local-name()='sz']")
    if ($z) { [void][double]::TryParse($z.GetAttribute('val'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$size) }
    $base = 7
    if ($name -match '[^\x00-\x7F]|Yu Gothic|Meiryo|MS P?Gothic|MS P?Mincho') { $base = 8 }
    return [math]::Max(4, [math]::Round($base * $size / 11))
}

function Get-SheetGeometry {
    #     シートの列の幅・行の高さ（ピクセル。非表示は 0）。図形の位置をシートの上のピクセルにするため（Get-SheetPoint）。
    #     Mdw は標準のフォントの数字 1 文字の幅（Get-MaxDigitWidth）。列の幅は目安で、Excel の表示と少し違うことがある
    param([System.Xml.XmlDocument] $Doc, [int] $Mdw = 7)
    $num = { param([string] $Text, [double] $Default) $v = 0.0; if ($Text -and [double]::TryParse($Text, [System.Globalization.NumberStyles]::Float, $invariant, [ref]$v)) { $v } else { $Default } }
    $fmt = $Doc.SelectSingleNode("//*[local-name()='sheetFormatPr']")
    # 既定の列の幅: 指定が無ければ、基本の幅（8 文字）と余白 5 ピクセルを 8 ピクセルの倍数に切り上げたもの（Calibri 11 で 64）
    $base = 8
    if ($fmt -and $fmt.GetAttribute('baseColWidth')) { $base = & $num $fmt.GetAttribute('baseColWidth') 8 }
    $colDefault = [int]([math]::Ceiling(($base * $Mdw + 5) / 8) * 8)
    if ($fmt -and $fmt.GetAttribute('defaultColWidth')) { $colDefault = [int][math]::Round((& $num $fmt.GetAttribute('defaultColWidth') 9.14) * $Mdw) }
    $rowDefault = 20
    if ($fmt -and $fmt.GetAttribute('defaultRowHeight')) { $rowDefault = [int][math]::Round((& $num $fmt.GetAttribute('defaultRowHeight') 15) * 4 / 3) }
    # 列は「min〜max 列の幅」の範囲のまま持つ（最後の列までまとめて指定した <col max="16384"> もあるため）
    $cols = New-Object System.Collections.Generic.List[object]
    foreach ($c in $Doc.SelectNodes("//*[local-name()='cols']/*[local-name()='col']")) {
        $min = 0; $max = 0
        if (-not [int]::TryParse($c.GetAttribute('min'), [ref]$min) -or -not [int]::TryParse($c.GetAttribute('max'), [ref]$max)) { continue }
        $px = [int][math]::Round((& $num $c.GetAttribute('width') ($colDefault / $Mdw)) * $Mdw)
        if (@('1', 'true') -contains $c.GetAttribute('hidden')) { $px = 0 }
        $cols.Add(@($min, $max, $px))
    }
    $rows = @{}
    foreach ($row in $Doc.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row'][@ht or @hidden]")) {
        $r = 0
        if (-not [int]::TryParse($row.GetAttribute('r'), [ref]$r)) { continue }
        if (@('1', 'true') -contains $row.GetAttribute('hidden')) { $rows[$r] = 0; continue }
        if ($row.GetAttribute('ht')) { $rows[$r] = [int][math]::Round((& $num $row.GetAttribute('ht') 15) * 4 / 3) }
    }
    # 行の上端を早く求めるため、高さを指定した行を番号の順に並べ、そこまでの既定の高さとの差の合計を持つ
    $keys = [int[]]@($rows.Keys)
    [Array]::Sort($keys)
    $prefix = New-Object 'double[]' ($keys.Count + 1)
    for ($i = 0; $i -lt $keys.Count; $i++) { $prefix[$i + 1] = $prefix[$i] + $rows[$keys[$i]] - $rowDefault }
    return [pscustomobject]@{ ColDefault = $colDefault; Cols = $cols; RowDefault = $rowDefault; RowKeys = $keys; RowPrefix = $prefix }
}

function Get-SheetPoint {
    #     セル（Col・Row は 1 から）の左上からのずれ（ピクセル）を、シートの左上からの位置（X, Y）にする
    param($Geometry, [int] $Col, [int] $Row, [double] $OffsetX = 0, [double] $OffsetY = 0)
    $x = ($Col - 1) * $Geometry.ColDefault
    foreach ($c in $Geometry.Cols) {
        $hi = [math]::Min($c[1], $Col - 1)
        if ($hi -ge $c[0]) { $x += ($hi - $c[0] + 1) * ($c[2] - $Geometry.ColDefault) }
    }
    # $Row より前にある、高さを指定した行の数
    $n = [Array]::BinarySearch($Geometry.RowKeys, $Row)
    if ($n -lt 0) { $n = -bnot $n }
    return @(($x + $OffsetX), (($Row - 1) * $Geometry.RowDefault + $Geometry.RowPrefix[$n] + $OffsetY))
}

function Get-SheetCell {
    #     シートの左上からの位置（ピクセル）にあるセルの番地（A1 の形）
    param($Geometry, [double] $X, [double] $Y)
    # 左端・上端が位置より前にある最後の列・行を、二分探索で探す（幅 0 の非表示の列・行は、その次の列・行になる）
    $lo = 1; $hi = 16384
    while ($lo -lt $hi) { $mid = [int][math]::Floor(($lo + $hi + 1) / 2); if ((Get-SheetPoint $Geometry $mid 1)[0] -le $X) { $lo = $mid } else { $hi = $mid - 1 } }
    $col = $lo
    $lo = 1; $hi = 1048576
    while ($lo -lt $hi) { $mid = [int][math]::Floor(($lo + $hi + 1) / 2); if ((Get-SheetPoint $Geometry 1 $mid)[1] -le $Y) { $lo = $mid } else { $hi = $mid - 1 } }
    return '{0}{1}' -f (ConvertTo-ColumnName $col), $lo
}

function Set-DrawingBounds {
    #     図形・画像（Read-SheetDrawingItems）のシートの上の位置と大きさ（Bounds: X Y W H。シートの左上からのピクセル）を求める。
    #     グループの中のものは、グループの中での位置（Box）から求める（Box の無いものはグループと同じ）。
    #     Bounds の Geometry は、位置からセルを求めるとき（Get-SheetCell）に使うシートの列の幅・行の高さ
    param($Items, $Geometry)
    foreach ($it in $Items) {
        $a = $it.Anchor
        $p1 = Get-SheetPoint $Geometry $a.C1 $a.R1 $a.OX $a.OY
        if ($a.PSObject.Properties['R2']) { $p2 = Get-SheetPoint $Geometry $a.C2 $a.R2 $a.EX $a.EY }
        else { $p2 = @(($p1[0] + $a.W), ($p1[1] + $a.H)) }
        $x = $p1[0]; $y = $p1[1]
        $w = [math]::Max(0, $p2[0] - $p1[0]); $h = [math]::Max(0, $p2[1] - $p1[1])
        if ($it.Group -and $it.Box) { $x += $it.Box.X * $w; $y += $it.Box.Y * $h; $w *= $it.Box.W; $h *= $it.Box.H }
        $it.Bounds = [pscustomobject]@{ X = $x; Y = $y; W = $w; H = $h; Geometry = $Geometry }
    }
}

function Read-BookDrawings {
    #     .xlsx / .xlsm のシート名 → 図形・画像の一覧（Read-SheetDrawingItems。シートの順）。描画パーツの無い形式（.xls など）は $null。
    #     Bounds を付けると、シートの上の位置と大きさ（Bounds）も求める。Figures を付けると、グラフ・SmartArt の文字も読む。読めないブックは例外
    param([string] $FilePath, [switch] $Bounds, [switch] $Figures)
    if (@('.xlsx', '.xlsm', '.xltx', '.xltm') -notcontains [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()) { return $null }
    $result = [ordered]@{}
    $pkg = Open-ZipPackage $FilePath
    try {
        $parts = Get-WorkbookSheetParts $pkg
        $images = @{}
        $mdw = $null
        foreach ($name in $parts.Sheets.Keys) {
            $items = Read-SheetDrawingItems $pkg $parts.Sheets[$name] $images -Figures:$Figures
            if ($Bounds -and $items.Count -gt 0) {
                if ($null -eq $mdw) { $mdw = Get-MaxDigitWidth $pkg (@((Get-PartRelationships -Package $pkg -PartName $parts.WorkbookPart) | Where-Object { $_.Kind -eq 'styles' } | ForEach-Object { $_.Target })[0]) }
                $doc = Read-PartXml -Package $pkg -PartName $parts.Sheets[$name]
                if ($doc) { Set-DrawingBounds $items (Get-SheetGeometry $doc $mdw) }
            }
            $result[$name] = $items
        }
    }
    finally { $pkg.Zip.Dispose() }
    return $result
}

# ---------------------------------------------------------------- 書き換え（xlsx / xlsm の一部のパーツだけ）


function Save-ZipPackage {
    #     ZIP パッケージの一部のパーツだけを書き換えて保存する。変更しないパーツは同じ名前・日時・中身で書き直す
    #     （ZipArchive は圧縮済みのままコピーできないため展開して書き直す）。
    #     Changes: パーツ名（小文字）→ 新しい内容。NewParts: 足すパーツ名 → 内容（末尾に足す）。
    #     OutPath を省略すると元のファイルに上書きする。その際、NTFS の代替データストリーム（インターネットから取得した
    #     ファイルの印 Zone.Identifier など）やアクセス権・作成日時を失わないよう、元のファイルを開いて中身だけを書き換える
    param([string] $FilePath, [hashtable] $Changes, $NewParts, [string] $OutPath)

    $target = $OutPath
    if (-not $target) { $target = $FilePath + '.~tmp' + [guid]::NewGuid().ToString('N').Substring(0, 8) }
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $src = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
    try {
        $inZip = New-Object System.IO.Compression.ZipArchive($src, [System.IO.Compression.ZipArchiveMode]::Read)
        $mode = [System.IO.FileMode]::Create
        if (-not $OutPath) { $mode = [System.IO.FileMode]::CreateNew }
        $dst = New-Object System.IO.FileStream($target, $mode, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        try {
            $outZip = New-Object System.IO.Compression.ZipArchive($dst, [System.IO.Compression.ZipArchiveMode]::Create)
            try {
                foreach ($e in $inZip.Entries) {
                    $o = $outZip.CreateEntry($e.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
                    $o.LastWriteTime = $e.LastWriteTime
                    $os = $o.Open()
                    try {
                        $key = $e.FullName.ToLowerInvariant()
                        if ($Changes -and $Changes.ContainsKey($key)) {
                            $bytes = $utf8.GetBytes($Changes[$key])
                            $os.Write($bytes, 0, $bytes.Length)
                        }
                        else {
                            $is = $e.Open()
                            try { $is.CopyTo($os) } finally { $is.Dispose() }
                        }
                    }
                    finally { $os.Dispose() }
                }
                if ($NewParts) {
                    foreach ($name in $NewParts.Keys) {
                        $writer = New-Object System.IO.StreamWriter($outZip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal).Open(), $utf8)
                        try { $writer.Write($NewParts[$name]) } finally { $writer.Dispose() }
                    }
                }
            }
            finally { $outZip.Dispose() }
        }
        finally { $dst.Dispose() }
    }
    finally { $src.Dispose() }
    if ($OutPath) { return }

    # 元のファイルに上書きする
    $written = $false
    try {
        $in = [System.IO.File]::OpenRead($target)
        try {
            $out = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
            try {
                $out.SetLength(0)
                $in.CopyTo($out)
                $written = $true
            }
            finally { $out.Dispose() }
        }
        finally { $in.Dispose() }
    }
    catch {
        if (-not $written) {
            # 途中で失敗した場合は、書き換え後の内容で置き換えて壊れた状態を残さない
            try { [System.IO.File]::Copy($target, $FilePath, $true); $written = $true } catch { }
        }
        if (-not $written) { throw ("書き換えに失敗しました。書き換え後の内容が {0} に残っています: {1}" -f $target, $_.Exception.Message) }
    }
    Remove-Item -LiteralPath $target -Force -ErrorAction SilentlyContinue
}

function Test-FileLocked {
    # Excel で開いているファイルは書き換えられないので、先に確かめる
    param([string] $FilePath)
    try {
        $fs = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        $fs.Dispose()
        return $false
    }
    catch { return $true }
}

function Get-BackupFolderNames {
    #     -BackupDir（書き換える前のファイルを残すフォルダ）の中で、対象のフォルダ（ファイルを指定したときはそのフォルダ）ごとに
    #     分けるフォルダの名前（対象のフォルダ → 名前）。Entries は対象のファイルの一覧（Root に対象のフォルダ）。
    #     対象のフォルダが 1 つなら分けない（空）。複数あれば、同じ相対パスのファイルが重ならないように、そのフォルダの名前のフォルダに分ける
    #     （名前が同じフォルダは「第1回 (2)」）
    param([object[]] $Entries)
    $names = @{}
    foreach ($e in $Entries) {
        if ($names.ContainsKey($e.Root)) { continue }
        $name = [System.IO.Path]::GetFileName($e.Root)
        if (-not $name) { $name = $e.Root -replace '[\\/:]', '' }   # ドライブ（D:）
        $sub = $name
        $n = 1
        while (@($names.Values) -contains $sub) { $n++; $sub = '{0} ({1})' -f $name, $n }
        $names[$e.Root] = $sub
    }
    if ($names.Count -le 1) { return @{} }
    return $names
}

function Get-BackupPath {
    #     書き換える前のファイルを残すパス。同じ名前のファイルが既にあれば（前に残したものなど）、上書きせずに「見積書 (2).xlsx」のように番号を付ける
    param([string] $Dest)
    $dir = [System.IO.Path]::GetDirectoryName($Dest)
    $base = [System.IO.Path]::GetFileNameWithoutExtension($Dest)
    $ext = [System.IO.Path]::GetExtension($Dest)
    $candidate = $Dest
    $n = 1
    while (Test-Path -LiteralPath $candidate) { $n++; $candidate = Join-Path $dir ('{0} ({1}){2}' -f $base, $n, $ext) }
    return $candidate
}

# ---------------------------------------------------------------- 書き出し（xlsx）


# 部分ごとに書式を付けた文字列のフォント（削除は赤の取り消し線、追加は赤の太字・下線、見つかった文字は赤の太字）
$runFont = '<sz val="10"/>{0}<rFont val="游ゴシック"/><family val="3"/><charset val="128"/>'
$script:RichFonts = @{
    ''         = $runFont -f ''
    'Deleted'  = '<strike/>' + ($runFont -f '<color rgb="FFC00000"/>')
    'Inserted' = '<b/><u/>' + ($runFont -f '<color rgb="FFC00000"/>')
}
$script:MarkPairs = @("$([char]0xFDD2)$([char]0xFDD3)", "$([char]0xFDD3)$([char]0xFDD2)", "$([char]0xFDD2)", "$([char]0xFDD3)")
# ConvertTo-MarkedXml の、ふつうの部分と、強調する部分（赤の太字）の始まり
$script:MarkOpen = @(('<r><rPr>' + ($runFont -f '') + '</rPr><t xml:space="preserve">'), ('<r><rPr><b/>' + ($runFont -f '<color rgb="FFFF0000"/>') + '</rPr><t xml:space="preserve">'))

function Add-HitMark {
    #     文字の一部（Spans: @(先頭の位置, 長さ) の並び）を、強調の印（U+FDD2・U+FDD3。文書では使わない文字）で囲む。重なる部分・続く部分はまとめる。
    #     Export-Workbook の Values に @{ Marked = 印の付いた文字 } を渡すと、囲んだ部分を赤い太字にする
    param([string] $Text, $Spans)
    $sb = New-Object System.Text.StringBuilder
    $pos = 0; $open = $false
    foreach ($s in @($Spans | Where-Object { $_ -and $_[1] -gt 0 } | Sort-Object { [int]$_[0] })) {
        $from = [int]$s[0]; $end = [math]::Min($from + [int]$s[1], $Text.Length)
        if ($from -gt $pos -or -not $open) {
            if ($from -lt $pos) { $from = $pos }
            if ($open) { [void]$sb.Append([char]0xFDD3) }
            [void]$sb.Append($Text, $pos, $from - $pos).Append([char]0xFDD2)
            $open = $true; $pos = $from
        }
        if ($end -gt $pos) { [void]$sb.Append($Text, $pos, $end - $pos); $pos = $end }
    }
    if ($open) { [void]$sb.Append([char]0xFDD3) }
    return $sb.Append($Text, $pos, $Text.Length - $pos).ToString()
}

function ConvertTo-MarkedXml {
    #     強調の印（Add-HitMark）で囲んだ部分を、赤い太字にした <is> 要素。検索で見つかった数だけ呼ばれるので、文字の置き換えだけで作る
    param([string] $Text)
    # 長さの無い一致と、続いている一致の印を除く
    $Text = $Text.Replace($script:MarkPairs[0], '').Replace($script:MarkPairs[1], '')
    # Excel のセルに入る長さを超えるときは、強調しない
    if ($Text.Length -gt 32767) { $Text = $Text.Replace($script:MarkPairs[2], '').Replace($script:MarkPairs[3], ''); if ($Text.Length -gt 32767) { $Text = $Text.Substring(0, 32767) } }
    if ($Text.Length -eq 0) { return '' }
    if ($script:XmlSpecial.IsMatch($Text)) { $Text = ConvertTo-XmlText $Text }
    if ($Text.IndexOf([char]0xFDD2) -lt 0) { return '<is><t xml:space="preserve">' + $Text + '</t></is>' }
    $xml = $script:MarkOpen[0] + $Text.Replace($script:MarkPairs[2], '</t></r>' + $script:MarkOpen[1]).Replace($script:MarkPairs[3], '</t></r>' + $script:MarkOpen[0]) + '</t></r>'
    return '<is>' + $xml.Replace($script:MarkOpen[0] + '</t></r>', '') + '</is>'
}

function ConvertTo-InlineStringXml {
    #     セルの文字列を <is> 要素にする（空なら ''）。
    #     @{ Runs = @(@{ Text; Style }) } を渡すと、部分ごとに書式を付ける（Style: Deleted / Inserted / なし）。
    #     @{ Marked = Add-HitMark の文字 } を渡すと、印の付いた部分を赤い太字にする
    param($Value)

    if ($Value -is [System.Collections.IDictionary] -and $Value.Contains('Marked')) { return ConvertTo-MarkedXml $Value.Marked }

    if ($Value -is [System.Collections.IDictionary] -and $Value.Contains('Runs')) {
        # 書式が同じ隣どうしの部分はつなげる
        $parts = New-Object System.Collections.Generic.List[object]
        foreach ($run in $Value.Runs) {
            $t = [string]$run.Text
            if ($t.Length -eq 0) { continue }
            $st = [string]$run.Style
            if (-not $script:RichFonts.ContainsKey($st)) { $st = '' }
            if ($parts.Count -gt 0 -and $parts[$parts.Count - 1][0] -eq $st) { $parts[$parts.Count - 1][1] += $t }
            else { $parts.Add(@($st, $t)) }
        }
        if ($parts.Count -eq 0) { return '' }
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('<is>')
        foreach ($part in $parts) {
            [void]$sb.Append('<r><rPr>').Append($script:RichFonts[$part[0]]).Append('</rPr><t xml:space="preserve">').Append((ConvertTo-XmlText $part[1])).Append('</t></r>')
        }
        return $sb.Append('</is>').ToString()
    }
    $v = [string]$Value
    if ($v.Length -eq 0) { return '' }
    if ($v.Length -gt 32767) { $v = $v.Substring(0, 32767) }
    return ('<is><t xml:space="preserve">{0}</t></is>' -f (ConvertTo-XmlText $v))
}

function ConvertTo-ChartXml {
    #     Export-Workbook のシートの表から作るグラフの XML（Excel 不要。DrawingML のグラフ）
    #     Chart: @{ Type = 'Line' | 'Scatter' | 'Column'; Title; Category（0 始まりの列。Line・Column の項目、Scatter の X）;
    #               Series = @(@{ Column（0 始まりの列）; Name（無ければ見出し）; Type = 'Line'（Column のグラフに重ねる折れ線）; Secondary（右の軸）; Rows = @(行の位置) }) ;
    #               XTitle; YTitle; SecondaryTitle; SecondaryPercent（右の軸を % にする）; Labels（Scatter で系列の名前を点に表示）; Width; Height（セルの数） }
    #     データは 2 行目から LastRow 行目まで（Series の Rows を渡すと、その行だけ。1 行目が 2 行目にあたる）
    param($Chart, [string] $SheetName, [int] $LastRow)
    $sheetRef = "'" + $SheetName.Replace("'", "''") + "'"
    $range = {
        param([int] $Col, $Rows)
        $c = ConvertTo-ColumnName ($Col + 1)
        # @(0) は if では偽になるため、数で確かめる
        if ($null -ne $Rows -and @($Rows).Count -gt 0) { return '{0}!${1}${2}' -f $sheetRef, $c, ([int]@($Rows)[0] + 2) }
        return '{0}!${1}$2:${1}${2}' -f $sheetRef, $c, $LastRow
    }
    $text = {
        param([string] $Value, [int] $Size, [bool] $Bold)
        $b = ''
        if ($Bold) { $b = ' b="1"' }
        return ('<c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="{0}"{1}/></a:pPr><a:r><a:rPr lang="ja-JP" sz="{0}"{1}/><a:t>{2}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/>' -f $Size, $b, (ConvertTo-XmlText $Value))
    }
    $seriesName = {
        param($Ser)
        if ($Ser.Name) { return '<c:tx><c:v>{0}</c:v></c:tx>' -f (ConvertTo-XmlText $Ser.Name) }
        return '<c:tx><c:strRef><c:f>{0}!${1}$1</c:f></c:strRef></c:tx>' -f $sheetRef, (ConvertTo-ColumnName ($Ser.Column + 1))
    }
    $valueAxis = {
        param([int] $Id, [int] $Cross, [string] $Pos, [string] $Title, [bool] $Grid, [bool] $Percent, [bool] $AtMax)
        $x = '<c:valAx><c:axId val="{0}"/><c:scaling><c:orientation val="minMax"/>' -f $Id
        if ($Percent) { $x += '<c:max val="1"/><c:min val="0"/>' }
        $x += '</c:scaling><c:delete val="0"/><c:axPos val="{0}"/>' -f $Pos
        if ($Grid) { $x += '<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>' }
        if ($Title) { $x += '<c:title>' + (& $text $Title 900 $false) + '</c:title>' }
        if ($Percent) { $x += '<c:numFmt formatCode="0%" sourceLinked="0"/>' } else { $x += '<c:numFmt formatCode="General" sourceLinked="1"/>' }
        $x += '<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="{0}"/>' -f $Cross
        if ($AtMax) { $x += '<c:crosses val="max"/>' } else { $x += '<c:crosses val="autoZero"/>' }
        $x += '<c:crossBetween val="between"/></c:valAx>'
        return $x
    }
    $categoryAxis = {
        param([int] $Id, [int] $Cross, [string] $Title, [bool] $Hidden)
        $x = '<c:catAx><c:axId val="{0}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="{1}"/><c:axPos val="b"/>' -f $Id, $(if ($Hidden) { 1 } else { 0 })
        if ($Title) { $x += '<c:title>' + (& $text $Title 900 $false) + '</c:title>' }
        $x += '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="{0}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' -f $Cross
        return $x
    }

    # 系列の色（テーマの色に頼ると、テーマの無いブックでは色が付かないアプリがあるため、色を書く）
    $palette = @('4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '264478', '9E480E')
    $plot = New-Object System.Text.StringBuilder
    $series = @($Chart.Series)
    $index = 0
    if ($Chart.Type -eq 'Scatter') {
        [void]$plot.Append('<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>')
        foreach ($ser in $series) {
            [void]$plot.Append(('<c:ser><c:idx val="{0}"/><c:order val="{0}"/>' -f $index) + (& $seriesName $ser))
            # 点だけ（線を引かない）
            [void]$plot.Append(('<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr><a:solidFill><a:srgbClr val="{0}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker>' -f $palette[0]))
            if ($Chart.Labels) { [void]$plot.Append('<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr><c:dLblPos val="r"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="1"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>') }
            [void]$plot.Append(('<c:xVal><c:numRef><c:f>{0}</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>{1}</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser>' -f (& $range $Chart.Category $ser.Rows), (& $range $ser.Column $ser.Rows)))
            $index++
        }
        [void]$plot.Append('<c:axId val="5001"/><c:axId val="5002"/></c:scatterChart>')
        [void]$plot.Append((& $valueAxis 5001 5002 'b' $Chart.XTitle $false $false $false))
        [void]$plot.Append((& $valueAxis 5002 5001 'l' $Chart.YTitle $true $false $false))
    }
    else {
        $main = @($series | Where-Object { -not $_.Secondary -and -not ($Chart.Type -eq 'Column' -and $_.Type -eq 'Line') })
        $overlay = @($series | Where-Object { $_.Secondary -or ($Chart.Type -eq 'Column' -and $_.Type -eq 'Line') })
        $writeSeries = {
            param($List, [bool] $AsLine)
            foreach ($ser in $List) {
                [void]$plot.Append(('<c:ser><c:idx val="{0}"/><c:order val="{0}"/>' -f $script:chartSeriesIndex) + (& $seriesName $ser))
                $color = $palette[$script:chartSeriesIndex % $palette.Count]
                if ($AsLine) { [void]$plot.Append(('<c:spPr><a:ln w="22225" cap="rnd"><a:solidFill><a:srgbClr val="{0}"/></a:solidFill><a:round/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>' -f $color)) }
                else { [void]$plot.Append(('<c:spPr><a:solidFill><a:srgbClr val="{0}"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>' -f $color)) }
                [void]$plot.Append(('<c:cat><c:strRef><c:f>{0}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>{1}</c:f></c:numRef></c:val>' -f (& $range $Chart.Category $null), (& $range $ser.Column $null)))
                if ($AsLine) { [void]$plot.Append('<c:smooth val="0"/>') }
                [void]$plot.Append('</c:ser>')
                $script:chartSeriesIndex++
            }
        }
        $script:chartSeriesIndex = 0
        if ($Chart.Type -eq 'Column') {
            [void]$plot.Append('<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>')
            & $writeSeries $main $false
            [void]$plot.Append('<c:gapWidth val="60"/><c:axId val="5001"/><c:axId val="5002"/></c:barChart>')
        }
        else {
            [void]$plot.Append('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>')
            & $writeSeries $main $true
            [void]$plot.Append('<c:marker val="1"/><c:axId val="5001"/><c:axId val="5002"/></c:lineChart>')
        }
        if ($overlay.Count -gt 0) {
            [void]$plot.Append('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>')
            & $writeSeries $overlay $true
            $ids = '<c:axId val="5001"/><c:axId val="5002"/>'
            if (@($overlay | Where-Object Secondary).Count -gt 0) { $ids = '<c:axId val="5003"/><c:axId val="5004"/>' }
            [void]$plot.Append('<c:marker val="1"/>' + $ids + '</c:lineChart>')
        }
        [void]$plot.Append((& $categoryAxis 5001 5002 $Chart.XTitle $false))
        [void]$plot.Append((& $valueAxis 5002 5001 'l' $Chart.YTitle $true $false $false))
        if (@($overlay | Where-Object Secondary).Count -gt 0) {
            [void]$plot.Append((& $categoryAxis 5003 5004 '' $true))
            [void]$plot.Append((& $valueAxis 5004 5003 'r' $Chart.SecondaryTitle $false ([bool]$Chart.SecondaryPercent) $true))
        }
    }
    $legend = '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'
    if ($Chart.Type -eq 'Scatter' -and $Chart.Labels) { $legend = '' }
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart><c:title>{0}</c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>{1}</c:plotArea>{2}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:latin typeface="游ゴシック"/><a:ea typeface="游ゴシック"/></a:defRPr></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr></c:chartSpace>' -f (& $text $Chart.Title 1200 $true), $plot.ToString(), $legend)
}

function ConvertTo-ShapeAnchorXml {
    #     図形を描画（drawing）の twoCellAnchor にする（Export-Workbook の Shapes）。位置と大きさはます目の数（列・行は 0 始まり）。
    #       Box:   @{ Type = 'Box'; Id; Name; Col; Row; Width; Height; Text = @(中央寄せの行...); Body = @(左寄せの行...); Fill; Line; Dash }（1 行目は太字）
    #       Text:  @{ Type = 'Text'; Id; Name; Col; Row; Width; Height; Text = @(行...); Align（ctr（既定）・l・r） }（枠と塗りの無い文字）
    #       Arrow: @{ Type = 'Arrow'; Id; Name; From = @(列, 行); To = @(列, 行); StartShape; StartSite; EndShape; EndSite; Head; Dash }
    #              To の側に矢じり（Head なら From の側にも）。StartSite・EndSite は四角の接続点（0: 上・1: 左・2: 下・3: 右）
    #     CellEmu: 1 ます目の大きさ（EMU。既定は 10 ピクセル）。図形はセルに付けるので、列の幅が違っても形は崩れない
    param($Shape, [long] $CellEmu = 95250)
    $anchor = {
        param([int] $C1, [int] $R1, [int] $C2, [int] $R2)
        '<xdr:from><xdr:col>{0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{3}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' -f $C1, $R1, $C2, $R2
    }
    $paragraphs = {
        param($Lines, [string] $Align, [int] $Size, [bool] $BoldFirst)
        $sb = New-Object System.Text.StringBuilder
        $i = 0
        foreach ($line in @($Lines | Where-Object { $null -ne $_ })) {
            $bold = ''
            if ($BoldFirst -and $i -eq 0) { $bold = ' b="1"' }
            $i++
            if (-not [string]$line) { [void]$sb.Append(('<a:p><a:pPr algn="{0}"/><a:endParaRPr lang="ja-JP" sz="{1}"/></a:p>' -f $Align, $Size)); continue }
            [void]$sb.Append(('<a:p><a:pPr algn="{0}"/><a:r><a:rPr lang="ja-JP" altLang="en-US" sz="{1}"{2}><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr><a:t>{3}</a:t></a:r></a:p>' -f $Align, $Size, $bold, (ConvertTo-XmlText ([string]$line))))
        }
        return $sb.ToString()
    }
    $name = ConvertTo-XmlText ([string]$Shape.Name)
    if ($Shape.Type -eq 'Arrow') {
        $x1 = [int]$Shape.From[0]; $y1 = [int]$Shape.From[1]; $x2 = [int]$Shape.To[0]; $y2 = [int]$Shape.To[1]
        $flip = ''
        if ($x1 -gt $x2) { $flip += ' flipH="1"' }
        if ($y1 -gt $y2) { $flip += ' flipV="1"' }
        $cx = [Math]::Min($x1, $x2); $cy = [Math]::Min($y1, $y2)
        $connect = ''
        if ($null -ne $Shape.StartShape) { $connect += '<a:stCxn id="{0}" idx="{1}"/>' -f $Shape.StartShape, $Shape.StartSite }
        if ($null -ne $Shape.EndShape) { $connect += '<a:endCxn id="{0}" idx="{1}"/>' -f $Shape.EndShape, $Shape.EndSite }
        $dash = ''
        if ($Shape.Dash) { $dash = '<a:prstDash val="dash"/>' }
        $head = ''
        if ($Shape.Head) { $head = '<a:headEnd type="triangle"/>' }
        return ('<xdr:twoCellAnchor>{0}<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="{1}" name="{2}"/><xdr:cNvCxnSpPr>{3}</xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr><a:xfrm{4}><a:off x="{5}" y="{6}"/><a:ext cx="{7}" cy="{8}"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr val="404040"/></a:solidFill>{9}{10}<a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp><xdr:clientData/></xdr:twoCellAnchor>' -f
            (& $anchor $cx $cy ([Math]::Max($x1, $x2)) ([Math]::Max($y1, $y2))), $Shape.Id, $name, $connect, $flip, ($cx * $CellEmu), ($cy * $CellEmu), ([Math]::Abs($x2 - $x1) * $CellEmu), ([Math]::Abs($y2 - $y1) * $CellEmu), $dash, $head)
    }
    $c = [int]$Shape.Col; $r = [int]$Shape.Row; $w = [int]$Shape.Width; $h = [int]$Shape.Height
    $xfrm = '<a:xfrm><a:off x="{0}" y="{1}"/><a:ext cx="{2}" cy="{3}"/></a:xfrm>' -f ($c * $CellEmu), ($r * $CellEmu), ($w * $CellEmu), ($h * $CellEmu)
    if ($Shape.Type -eq 'Text') {
        return ('<xdr:twoCellAnchor>{0}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{1}" name="{2}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr>{3}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="overflow" horzOverflow="overflow" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="ctr"/><a:lstStyle/>{4}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>' -f
            (& $anchor $c $r ($c + $w) ($r + $h)), $Shape.Id, $name, $xfrm, (& $paragraphs $Shape.Text $(if ($Shape.Align) { $Shape.Align } else { 'ctr' }) 900 $false))
    }
    $fill = '<a:noFill/>'
    if ($Shape.Fill) { $fill = '<a:solidFill><a:srgbClr val="{0}"/></a:solidFill>' -f $Shape.Fill }
    $lineColor = '404040'
    if ($Shape.Line) { $lineColor = $Shape.Line }
    $dash = ''
    if ($Shape.Dash) { $dash = '<a:prstDash val="dash"/>' }
    $text = (& $paragraphs $Shape.Text 'ctr' 1000 $true) + (& $paragraphs $Shape.Body 'l' 900 $false)
    if (-not $text) { $text = '<a:p><a:endParaRPr lang="ja-JP" sz="1000"/></a:p>' }
    return ('<xdr:twoCellAnchor>{0}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{1}" name="{2}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>{3}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{4}<a:ln w="12700"><a:solidFill><a:srgbClr val="{5}"/></a:solidFill>{6}</a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" lIns="45720" tIns="18288" rIns="45720" bIns="18288" rtlCol="0" anchor="ctr"/><a:lstStyle/>{7}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>' -f
        (& $anchor $c $r ($c + $w) ($r + $h)), $Shape.Id, $name, $xfrm, $fill, $lineColor, $dash, $text)
}

# ---------------------------------------------------------------- ガントチャート形式の進捗管理票（Export-Workbook の Gantt のシート）


function Get-GanttDates {
    #     ガントチャートの日付の列（各列の最初の日）。Unit: Day（1 日 1 列）・Week（月曜始まりの 1 週 1 列）・Auto（期間が 92 日までは Day）。
    #     期間はタスクの最初の日から最後の日まで（あとで延びてもよいように、日ごとは 2 週、週ごとは 4 週を足す）。
    #     戻り値: @{ Unit = 'Day' か 'Week'; Dates = 日付の配列 }
    param([datetime] $From, [datetime] $To, [string] $Unit = 'Auto')
    $From = $From.Date; $To = $To.Date
    if ($To -lt $From) { $t = $From; $From = $To; $To = $t }
    if ($Unit -eq 'Auto') { if (($To - $From).TotalDays + 1 -le 92) { $Unit = 'Day' } else { $Unit = 'Week' } }
    # 月曜から始める
    $first = $From.AddDays(-(([int]$From.DayOfWeek + 6) % 7))
    $dates = New-Object System.Collections.Generic.List[datetime]
    if ($Unit -eq 'Day') {
        $last = $To.AddDays(14)
        $last = $last.AddDays((7 - [int]$last.DayOfWeek) % 7)   # 日曜まで
        for ($d = $first; $d -le $last; $d = $d.AddDays(1)) { $dates.Add($d) }
    }
    else {
        $last = $To.AddDays(28)
        for ($d = $first; $d -le $last; $d = $d.AddDays(7)) { $dates.Add($d) }
    }
    return [pscustomobject]@{ Unit = $Unit; Dates = $dates.ToArray() }
}

function Get-GanttStatus {
    #     進捗管理票の「状態」の数式と同じ判定（完了・遅延・未着手・予定どおり。予定の日付が無ければ ''）。Measure-Progress.ps1 と同じく、
    #     営業日（土日と Holidays を除く）で数えた遅れが 1 日以上なら遅延: 見込終了（基準日以降）があれば予定終了との差、予定終了を過ぎていれば
    #     過ぎた営業日と残りの作業の日数、それ以外は予定の進捗との差（Measure-Progress.ps1 の四捨五入（偶数への丸め）で 1 以上 = 0.5 より大きい）
    param($PlanStart, $PlanEnd, $ActualEnd, $Progress, [datetime] $AsOf, $Holidays, $Forecast)
    $rate = 0.0
    if ($Progress -is [double] -or $Progress -is [int]) { $rate = [double]$Progress }
    if ($rate -ge 1 -or $ActualEnd -is [datetime]) { return '完了' }
    if ($PlanStart -isnot [datetime] -or $PlanEnd -isnot [datetime]) { return '' }
    $count = {
        #     A から B までの営業日の数（両端を含む。B が前なら 0 以下。Excel の NETWORKDAYS と同じ）
        param([datetime] $A, [datetime] $B)
        $sign = 1
        if ($B -lt $A) { $t = $A; $A = $B; $B = $t; $sign = -1 }
        $n = 0
        for ($d = $A.Date; $d -le $B.Date; $d = $d.AddDays(1)) {
            if ($d.DayOfWeek -ne [DayOfWeek]::Saturday -and $d.DayOfWeek -ne [DayOfWeek]::Sunday -and -not ($Holidays -and $Holidays.Contains($d))) { $n++ }
        }
        $sign * $n
    }
    $planDays = [math]::Max(1, (& $count $PlanStart $PlanEnd))
    if ($Forecast -is [datetime] -and $Forecast -ge $AsOf) { $late = (& $count $PlanEnd.AddDays(1) $Forecast) -gt 0 }
    elseif ($AsOf -gt $PlanEnd) { $late = (& $count $PlanEnd.AddDays(1) $AsOf) -gt 0 -or (1 - $rate) * $planDays -gt 0.5 }
    elseif ($AsOf -ge $PlanStart) {
        $planned = 1.0
        if ($AsOf -lt $PlanEnd) { $planned = (& $count $PlanStart $AsOf) / $planDays }
        $late = ($planned - $rate) * $planDays -gt 0.5
    }
    else { $late = $false }
    if ($late) { return '遅延' }
    if ($AsOf -lt $PlanStart) { return '未着手' }
    return '予定どおり'
}

function ConvertTo-GanttSheetXml {
    #     ガントチャート形式の進捗管理票のシートの XML（Export-Workbook から呼ぶ）。左に WBS の列（Columns・Rows）、右に日付の列を並べ、
    #     バー（予定・遅延・実績・親のタスク）・今日の線・土日と休日の色を条件付き書式で描く（Excel で実績を入力すると変わる）。
    #       1 行目: タイトルと基準日（=TODAY()。書き換えられる）・月、2 行目: 曜日（日ごと。休日の名前の範囲にある日は「祝」）、3 行目: 見出しと日付、4 行目から: タスク
    #     Gantt: @{ Dates; Unit（Day・Week）; Fields = @{ Wbs; Predecessors; PlanStart; PlanEnd; ActualStart; ActualEnd; Progress; Status; Forecast（無ければ $null）}（Values の位置。0 始まり）;
    #             AsOf; Holidays（HashSet[datetime]）; HolidayName（休日の名前の範囲）; Title }
    #     Rows の Summary が真の行は親のタスク（太字・灰色のバー。状態の数式は書かない）
    #     戻り値: @{ Xml; FilterRef（オートフィルターの範囲） }
    param($Sheet, [bool] $Selected)
    $g = $Sheet.Gantt
    $leftCount = @($Sheet.Columns).Count
    $dates = @($g.Dates)
    $isDay = $g.Unit -eq 'Day'
    $firstRow = 4
    $lastRow = $firstRow + $Sheet.Rows.Count - 1
    if ($lastRow -lt $firstRow) { $lastRow = $firstRow }
    $firstDateCol = $leftCount + 1
    $lastDateCol = $leftCount + $dates.Count
    $colOf = { param([int] $Index) ConvertTo-ColumnName ($Index + 1) }   # Values の位置 → 列名
    $dc = ConvertTo-ColumnName $firstDateCol
    $asOfRef = '${0}$1' -f (ConvertTo-ColumnName $leftCount)
    $f = $g.Fields
    $ps = & $colOf $f.PlanStart; $pe = & $colOf $f.PlanEnd; $as = & $colOf $f.ActualStart; $ae = & $colOf $f.ActualEnd; $pr = & $colOf $f.Progress
    $stCol = $null
    if ($null -ne $f.Status) { $stCol = & $colOf $f.Status }
    $fcCol = $null
    if ($null -ne $f.Forecast) { $fcCol = & $colOf $f.Forecast }
    $dateFields = @(@($f.PlanStart, $f.PlanEnd, $f.ActualStart, $f.ActualEnd, $f.Forecast) | Where-Object { $null -ne $_ })
    $textFields = @(@($f.Wbs, $f.Predecessors) | Where-Object { $null -ne $_ })
    $hol = $g.HolidayName
    $asOfSerial = (ConvertTo-ExcelDate $g.AsOf).ToString('R', $invariant)

    $xml = New-Object System.Text.StringBuilder
    [void]$xml.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    # 印刷は横 1 ページに収める
    [void]$xml.Append('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>')
    [void]$xml.Append(('<dimension ref="A1:{0}{1}"/>' -f (ConvertTo-ColumnName $lastDateCol), $lastRow))
    $tab = ''
    if ($Selected) { $tab = ' tabSelected="1"' }
    $topLeft = '{0}{1}' -f $dc, $firstRow
    [void]$xml.Append(('<sheetViews><sheetView{0} workbookViewId="0"><pane xSplit="{1}" ySplit="3" topLeftCell="{2}" activePane="bottomRight" state="frozen"/><selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="{2}" sqref="{2}"/></sheetView></sheetViews>' -f $tab, $leftCount, $topLeft))
    [void]$xml.Append('<sheetFormatPr defaultRowHeight="18"/><cols>')
    for ($i = 0; $i -lt $leftCount; $i++) { [void]$xml.Append(('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($i + 1), $Sheet.Columns[$i].Width)) }
    $dateWidth = '3.6'
    if (-not $isDay) { $dateWidth = '5.6' }
    [void]$xml.Append(('<col min="{0}" max="{1}" width="{2}" customWidth="1"/></cols><sheetData>' -f $firstDateCol, $lastDateCol, $dateWidth))

    # 1 行目: タイトル・基準日・月
    [void]$xml.Append('<row r="1">')
    if ($g.Title) { [void]$xml.Append(('<c r="A1" s="15" t="inlineStr"><is><t>{0}</t></is></c>' -f (ConvertTo-XmlText $g.Title))) }
    if ($leftCount -ge 2) { [void]$xml.Append(('<c r="{0}1" s="16" t="inlineStr"><is><t>基準日</t></is></c>' -f (ConvertTo-ColumnName ($leftCount - 1)))) }
    # 基準日は、進捗管理票では =TODAY()（開くたびに今日）、結果の報告（FixedAsOf）では -AsOf の日付のまま
    if ($g.FixedAsOf) { [void]$xml.Append(('<c r="{0}1" s="17"><v>{1}</v></c>' -f (ConvertTo-ColumnName $leftCount), $asOfSerial)) }
    else { [void]$xml.Append(('<c r="{0}1" s="17"><f>TODAY()</f><v>{1}</v></c>' -f (ConvertTo-ColumnName $leftCount), $asOfSerial)) }
    for ($i = 0; $i -lt $dates.Count; $i++) {
        # 月の見出し: 最初の列（すぐ次の月になるときは書かない）と、月の変わる列（日付の列は狭いので、右のセルにはみ出して見える文字にする）
        $newMonth = $i -gt 0 -and $dates[$i].Month -ne $dates[$i - 1].Month
        $firstMonth = $i -eq 0 -and @($dates | Select-Object -First 4 | Where-Object { $_.Month -ne $dates[0].Month }).Count -eq 0
        if ($newMonth -or $firstMonth) {
            [void]$xml.Append(('<c r="{0}1" s="8" t="inlineStr"><is><t>{1}年{2}月</t></is></c>' -f (ConvertTo-ColumnName ($firstDateCol + $i)), $dates[$i].Year, $dates[$i].Month))
        }
    }
    [void]$xml.Append('</row>')
    # 2 行目: 曜日（日ごと）。休日の名前の範囲にある日は「祝」（休日のシートに足すと変わる）
    [void]$xml.Append('<row r="2">')
    if ($isDay) {
        $names = '日月火水木金土'
        for ($i = 0; $i -lt $dates.Count; $i++) {
            $col = ConvertTo-ColumnName ($firstDateCol + $i)
            $label = $names.Substring([int]$dates[$i].DayOfWeek, 1)
            if ($g.Holidays -and $g.Holidays.Contains($dates[$i])) { $label = '祝' }
            $formula = 'IF(COUNTIF({0},{1}$3)>0,"祝",MID("日月火水木金土",WEEKDAY({1}$3),1))' -f $hol, $col
            [void]$xml.Append(('<c r="{0}2" s="7" t="str"><f>{1}</f><v>{2}</v></c>' -f $col, (ConvertTo-XmlText $formula), $label))
        }
    }
    [void]$xml.Append('</row>')
    # 3 行目: 見出しと日付
    [void]$xml.Append('<row r="3">')
    for ($i = 0; $i -lt $leftCount; $i++) {
        [void]$xml.Append(('<c r="{0}3" s="1" t="inlineStr"><is><t>{1}</t></is></c>' -f (ConvertTo-ColumnName ($i + 1)), (ConvertTo-XmlText $Sheet.Columns[$i].Header)))
    }
    $headerStyle = 5
    if (-not $isDay) { $headerStyle = 6 }
    for ($i = 0; $i -lt $dates.Count; $i++) {
        [void]$xml.Append(('<c r="{0}3" s="{1}"><v>{2}</v></c>' -f (ConvertTo-ColumnName ($firstDateCol + $i)), $headerStyle, (ConvertTo-ExcelDate $dates[$i]).ToString('R', $invariant)))
    }
    [void]$xml.Append('</row>')

    # タスクの行
    $r = $firstRow - 1
    foreach ($row in $Sheet.Rows) {
        $r++
        $summary = [bool]$row.Summary
        [void]$xml.Append(('<row r="{0}">' -f $r))
        for ($i = 0; $i -lt $leftCount; $i++) {
            $col = ConvertTo-ColumnName ($i + 1)
            if ($null -ne $f.Status -and $i -eq $f.Status) {
                if ($summary) { [void]$xml.Append(('<c r="{0}{1}" s="11"/>' -f $col, $r)); continue }
                # 状態: 完了（進捗率 100% か実績終了あり）・遅延（営業日の遅れが 1 日以上。Get-GanttStatus と同じ）・未着手・予定どおり
                $P = 'MAX(1,NETWORKDAYS({0}{2},{1}{2},{3}))' -f $ps, $pe, $r, $hol
                $late = 'IF({0}>{1}{2},OR(NETWORKDAYS({1}{2}+1,{0},{3})>0,(1-N({4}{2}))*{5}>0.5),IF({0}>={6}{2},(IF({0}>={1}{2},1,NETWORKDAYS({6}{2},{0},{3})/{5})-N({4}{2}))*{5}>0.5,FALSE))' -f $asOfRef, $pe, $r, $hol, $pr, $P, $ps
                if ($fcCol) { $late = 'IF(AND({0}{1}<>"",{0}{1}>={2}),NETWORKDAYS({3}{1}+1,{0}{1},{4})>0,{5})' -f $fcCol, $r, $asOfRef, $pe, $hol, $late }
                $formula = 'IF(OR(N({0}{1})>=1,{2}{1}<>""),"完了",IF(OR({3}{1}="",{4}{1}=""),"",IF({5},"遅延",IF({6}<{3}{1},"未着手","予定どおり"))))' -f $pr, $r, $ae, $ps, $pe, $late, $asOfRef
                $forecast = $null
                if ($null -ne $f.Forecast) { $forecast = $row.Values[$f.Forecast] }
                $cached = Get-GanttStatus $row.Values[$f.PlanStart] $row.Values[$f.PlanEnd] $row.Values[$f.ActualEnd] $row.Values[$f.Progress] $g.AsOf $g.Holidays $forecast
                [void]$xml.Append(('<c r="{0}{1}" s="2" t="str"><f>{2}</f><v>{3}</v></c>' -f $col, $r, (ConvertTo-XmlText $formula), (ConvertTo-XmlText $cached)))
                continue
            }
            $raw = $row.Values[$i]
            if ($raw -is [datetime]) {
                $s = 4; if ($summary) { $s = 12 }
                [void]$xml.Append(('<c r="{0}{1}" s="{2}"><v>{3}</v></c>' -f $col, $r, $s, (ConvertTo-ExcelDate $raw).ToString('R', $invariant)))
                continue
            }
            $isRate = $i -eq $f.Progress
            if ($raw -is [int] -or $raw -is [long] -or $raw -is [double]) {
                $s = 2
                if ($isRate) { $s = 10; if ($summary) { $s = 14 } } elseif ($summary) { $s = 13 }
                [void]$xml.Append(('<c r="{0}{1}" s="{2}"><v>{3}</v></c>' -f $col, $r, $s, ([double]$raw).ToString('R', $invariant)))
                continue
            }
            $s = 2
            if ($isRate) { $s = 10 }
            if ($summary) { $s = 11; if ($isRate) { $s = 14 } }
            # 空の日付の列（実績開始・実績終了など）は日付の書式にしておく（値だけ貼り付けた日付も yyyy/mm/dd で見え、日付として読める）
            if ($dateFields -contains $i -and -not ([string]$raw)) { $s = 4; if ($summary) { $s = 12 } }
            # WBS 番号・先行は文字列の書式（あとから入力した 2.10 を Excel が数の 2.1 にしないように）
            if ($textFields -contains $i) { $s = 18; if ($summary) { $s = 19 } }
            $content = ConvertTo-InlineStringXml $raw
            if ($content) { [void]$xml.Append(('<c r="{0}{1}" s="{2}" t="inlineStr">{3}</c>' -f $col, $r, $s, $content)) }
            else { [void]$xml.Append(('<c r="{0}{1}" s="{2}"/>' -f $col, $r, $s)) }
        }
        # 日付の列は、枠線だけのセル（バーは条件付き書式）
        [void]$xml.Append(('<c r="{0}{1}" s="9"/>' -f $dc, $r))
        if ($lastDateCol -gt $firstDateCol) {
            for ($c = $firstDateCol + 1; $c -le $lastDateCol; $c++) { [void]$xml.Append(('<c r="{0}{1}" s="9"/>' -f (ConvertTo-ColumnName $c), $r)) }
        }
        [void]$xml.Append('</row>')
    }
    [void]$xml.Append('</sheetData>')
    $filterRef = 'A3:{0}{1}' -f (ConvertTo-ColumnName $leftCount), $lastRow
    [void]$xml.Append(('<autoFilter ref="{0}"/>' -f $filterRef))

    # 条件付き書式（前のものほど優先。数式は範囲の左上のセルを基準にした相対参照）
    $lastCol = ConvertTo-ColumnName $lastDateCol
    $grid = '{0}{1}:{2}{3}' -f $dc, $firstRow, $lastCol, $lastRow
    $gridWithHeader = '{0}2:{1}{2}' -f $dc, $lastCol, $lastRow
    $d = '{0}$3' -f $dc        # その列の日付
    $inPlan = {
        param([int] $Row)
        if ($isDay) { 'AND({0}>=${1}{2},{0}<=${3}{2})' -f $d, $ps, $Row, $pe }
        else { 'AND(${1}{2}<>"",${1}{2}<={0}+6,${3}{2}>={0})' -f $d, $ps, $Row, $pe }   # 週ごと: その週（月曜から 7 日）と期間が重なる
    }
    if ($isDay) {
        $work = 'AND({0}$2<>"土",{0}$2<>"日",{0}$2<>"祝")' -f $dc
        $inActual = 'AND(${1}{2}<>"",{0}>=${1}{2},{0}<=IF(${3}{2}<>"",${3}{2},{4}))' -f $d, $as, $firstRow, $ae, $asOfRef
        $today = '{0}={1}' -f $d, $asOfRef
    }
    else {
        $work = 'TRUE'
        $inActual = 'AND(${1}{2}<>"",${1}{2}<={0}+6,IF(${3}{2}<>"",${3}{2},{4})>={0})' -f $d, $as, $firstRow, $ae, $asOfRef
        $today = 'AND({1}>={0},{1}<={0}+6)' -f $d, $asOfRef
    }
    $rule = {
        param([int] $Priority, [int] $Dxf, [string] $Formula, [bool] $Stop)
        $stopAttr = ''
        if ($Stop) { $stopAttr = ' stopIfTrue="1"' }
        '<cfRule type="expression" dxfId="{0}" priority="{1}"{2}><formula>{3}</formula></cfRule>' -f $Dxf, $Priority, $stopAttr, (ConvertTo-XmlText $Formula)
    }
    # 親のタスク（次の行の WBS 番号が「この行の番号.」で始まる。行を足しても数式で決まる）
    $wb = & $colOf 0
    $isParent = 'AND(${0}{1}<>"",LEFT(SUBSTITUTE(${0}{2},"-","."),LEN(SUBSTITUTE(${0}{1},"-","."))+1)=SUBSTITUTE(${0}{1},"-",".")&".")' -f $wb, $firstRow, ($firstRow + 1)
    # タスクの行: 実績（濃い青）・遅延のタスクの予定（橙）・親のタスクの予定（灰）・予定（薄い青）・土日と休日（灰色の列）。
    # 1 つの範囲にまとめる（Excel は priority の順、LibreOffice は書いた順に最初に当てはまるものを使う）。今日の線は Excel ではいちばん先に
    # 重ねて描くが、LibreOffice ではバーを消さないよう後の範囲に書く
    $plan = & $inPlan $firstRow
    $fills = New-Object System.Text.StringBuilder
    $priority = 1
    [void]$fills.Append((& $rule (++$priority) 0 ('AND({0},{1})' -f $inActual, $work) $true))
    if ($stCol) { [void]$fills.Append((& $rule (++$priority) 1 ('AND({0},{1},${2}{3}="遅延")' -f $plan, $work, $stCol, $firstRow) $true)) }
    if ($fcCol) {
        # 見込みの延び（赤）: 終わっていないタスクの、予定終了の後ろから見込終了まで（週ごとは、その週が予定終了より後にかかる列）
        $pastPlan = '{0}>${1}{2}' -f $d, $pe, $firstRow
        if (-not $isDay) { $pastPlan = '{0}+6>${1}{2}' -f $d, $pe, $firstRow }
        $beyond = 'AND(${0}{1}<>"",${2}{1}<>"",N(${3}{1})<1,${4}{1}="",{5},{6}<=${0}{1})' -f $fcCol, $firstRow, $pe, $pr, $ae, $pastPlan, $d
        [void]$fills.Append((& $rule (++$priority) 6 ('AND({0},{1})' -f $beyond, $work) $true))
    }
    [void]$fills.Append((& $rule (++$priority) 2 ('AND({0},{1},{2})' -f $plan, $work, $isParent) $true))
    [void]$fills.Append((& $rule (++$priority) 3 ('AND({0},{1})' -f $plan, $work) $true))
    if ($isDay) { [void]$fills.Append((& $rule (++$priority) 4 ('NOT({0})' -f $work) $false)) }
    [void]$xml.Append(('<conditionalFormatting sqref="{0}">{1}</conditionalFormatting>' -f $grid, $fills.ToString()))
    # 曜日・日付の見出しの土日・休日
    if ($isDay) { [void]$xml.Append(('<conditionalFormatting sqref="{0}2:{1}3">{2}</conditionalFormatting>' -f $dc, $lastCol, (& $rule (++$priority) 4 ('NOT({0})' -f $work) $false))) }
    # 今日の線（赤い縦線。ほかの色と重ねる）
    [void]$xml.Append(('<conditionalFormatting sqref="{0}">{1}</conditionalFormatting>' -f $gridWithHeader, (& $rule 1 5 $today $false)))
    # 進捗率のデータバー
    [void]$xml.Append(('<conditionalFormatting sqref="{0}{1}:{0}{2}"><cfRule type="dataBar" priority="{3}"><dataBar><cfvo type="num" val="0"/><cfvo type="num" val="1"/><color rgb="FF63BE7B"/></dataBar></cfRule></conditionalFormatting>' -f $pr, $firstRow, $lastRow, (++$priority)))
    [void]$xml.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>')
    return [pscustomobject]@{ Xml = $xml.ToString(); FilterRef = $filterRef }
}

function New-WbsGuideSheet {
    #     WBS・進捗管理票に入れる「説明」のシート（使い方・列の意味と記入する時・バーの色の凡例）。Export-Workbook の Sheets の 1 つ。
    #     Headers: WBS のシートの列の見出し（その順に、ある列だけを説明する）。Gantt: 進捗管理票（ガントチャート。色の凡例を入れる。
    #     色のセルは、ガントチャートのあるブックのスタイルを使う）。Extra: ツールごとの説明の行（@(区分, 列・色, 説明, 記入) の並び）
    #     見出しは、進捗・週次報告が WBS の表として読まない言葉にする（タスク・項目・開始・終了などを使わない）
    param([string[]] $Headers, [bool] $Gantt, $Extra)
    $rows = New-Object System.Collections.Generic.List[object]
    $add = { param($a, $b, $c, $d) $rows.Add(@{ Values = @($a, $b, $c, $d) }) }
    if ($Gantt) {
        & $add '使い方' '毎日（遅くとも週に 1 回）' '実績開始・実績終了・進捗率を記入します。終わったら実績終了を記入します（進捗率 100% でも完了になります）' ''
        & $add '使い方' '遅れそうなとき' '見込終了に、終わりそうな日を記入します。予定終了の後ろに見込みの延び（赤）が描かれ、状態が「遅延」になります' ''
        & $add '使い方' '状態・バー' '状態・バー・基準日の線は、数式と条件付き書式で自動で変わります。基準日（右上）は開いた日（=TODAY()）です。報告日などの日付に書き換えても使えます' ''
        & $add '使い方' '集計' 'Measure-Progress.ps1（遅れ・SPI・完了見込み）と New-WeeklyReport.ps1（週次報告）が、このファイルをそのまま WBS として読みます' ''
        & $add '使い方' '行を足す' '行を挿入し、上の行の「状態」の数式をコピーします（条件付き書式は広がります）。WBS 番号・先行は文字のまま入ります（2.10 が 2.1 になりません）' ''
        & $add '使い方' '休日' '「休日」シートに日付を足すと、曜日の「祝」・バー・状態の営業日に入ります' ''
        & $add '使い方' '置き場所' '元の WBS と同じフォルダに置かないでください（進捗・週次報告が両方を読みます）' ''
    }
    else {
        & $add '使い方' '記入' '作業が進んだら、実績開始・実績終了・進捗率・実績工数を記入します（実績終了か進捗率 100% で完了）' ''
        & $add '使い方' '集計' 'Measure-Progress.ps1（遅れ・SPI・完了見込み）・New-WeeklyReport.ps1（週次報告）・Measure-Effort.ps1（工数）が、このファイルをそのまま WBS として読みます' ''
        & $add '使い方' 'ガントチャート' 'Measure-Progress.ps1 -OutGantt で、Excel で記入するとバーと状態が変わる進捗管理票（ガントチャート）にできます' ''
    }
    foreach ($e in @($Extra)) { if ($e) { & $add $e[0] $e[1] $e[2] $e[3] } }
    $about = [ordered]@{
        'WBS番号'        = @('タスクの番号（1・1.1 など）。下に 1.1 などのタスクがある番号は親のタスクで、進捗の集計では数えません', '計画のとき')
        'タスク名'       = @('作業の名前', '計画のとき')
        '成果物'         = @('その作業で作るもの', '計画のとき')
        '担当者'         = @('担当する人', '計画のとき')
        '先行'           = @('先に終わっていないといけないタスクの WBS 番号（「1.1, 2.3」のように複数可。親の番号はその下のすべて）。完了見込みの計算に使います', '計画のとき')
        '予定開始'       = @('予定の最初の日（土日・休日を除いた営業日で数えます）', '計画のとき')
        '予定終了'       = @('予定の最後の日', '計画のとき')
        '予定工数'       = @('予定の工数（人日）。PV・EV の重みです', '計画のとき')
        '実績開始'       = @('作業を始めた日', '始めたとき')
        '実績終了'       = @('作業が終わった日（記入すると完了）', '終わったとき')
        '見込終了'       = @('遅れそうなタスクの、終わりそうな日', '遅れそうなとき')
        '進捗率'         = @('0〜100%（100% で完了）', '毎日・毎週')
        '実績工数'       = @('かかった工数（人日）。CPI に使います', '毎日・毎週')
        '状態'           = @('完了・遅延（営業日で 1 日以上の遅れ）・未着手・予定どおり。数式で決まります', '（記入しない）')
        '見積もりの根拠' = @('規模の見積もり（種類・難易度・規模）', '')
    }
    foreach ($h in @($Headers)) { if ($about.Contains([string]$h)) { & $add '列' $h $about[[string]$h][0] $about[[string]$h][1] } }
    if ($Gantt) {
        foreach ($c in @(
                @(20, '実績（濃い青）: 実績開始から実績終了まで（終わっていなければ基準日まで）'),
                @(23, '予定（薄い青）: 予定開始から予定終了まで'),
                @(21, '遅延のタスクの予定（橙）'),
                @(25, '見込みの延び（赤）: 終わっていないタスクの、予定終了の翌日から見込終了まで'),
                @(22, '親のタスクの予定（灰）'),
                @(24, '土日・休日の列（薄い灰色。バーは描きません）'),
                @(26, '基準日の列（赤い縦線）'))) {
            & $add '色' @{ Text = ''; StyleId = $c[0] } $c[1] ''
        }
        & $add '色' '進捗率の緑のバー' '進捗率（0〜100%）' ''
    }
    return @{ Name = '説明'; Columns = @(@{ Header = '区分'; Width = 8 }, @{ Header = '列・色'; Width = 22 }, @{ Header = '説明'; Width = 90 }, @{ Header = '記入'; Width = 14 }); Rows = $rows }
}

function New-GanttSheets {
    #     ガントチャート形式の進捗管理票のシート（Export-Workbook の Sheets）。Tasks の各要素: @{ Wbs; Task; Owner; PlanStart; PlanEnd; Effort;
    #     ActualStart; ActualEnd; Forecast; Progress（0〜1）; ActualEffort; Summary（親のタスク）}（日付は datetime か $null、数は double か $null）。
    #     Predecessors（先行。WBS 番号）・Forecast（見込終了）・ActualEffort（実績工数）の列は、値のあるタスクがあるときか、Include に名前があるときだけ置く。
    #     見込終了の列があれば、終わっていないタスクの予定終了の後ろから見込終了までを、見込みの延び（赤）として描く。
    #     FixedAsOf: 基準日を =TODAY() にせず、AsOf の日付のままにする（結果の報告に入れるとき）
    #     休日のシート（日付・名前）と、その範囲の名前「休日」も作る（曜日の「祝」と状態の営業日に使う。休日を足すと変わる）。
    #     戻り値: @{ Sheets = @(ガントチャートのシート, 休日のシート); Unit; Dates }
    param($Tasks, [datetime] $AsOf, $Holidays, [string] $Unit = 'Auto', [string] $Name = 'ガントチャート', [string] $Title = '進捗管理票', [string[]] $Include, [bool] $FixedAsOf)
    $holidaySet = New-Object 'System.Collections.Generic.HashSet[datetime]'
    foreach ($h in @($Holidays)) { if ($h -is [datetime]) { [void]$holidaySet.Add($h.Date) } }
    $all = @(foreach ($t in $Tasks) { foreach ($d in @($t.PlanStart, $t.PlanEnd, $t.ActualStart, $t.ActualEnd, $t.Forecast)) { if ($d -is [datetime]) { $d } } })
    if ($all.Count -eq 0) { throw 'ガントチャートにするタスクに、予定開始・予定終了の日付がありません' }
    $span = Get-GanttDates (@($all | Sort-Object)[0]) (@($all | Sort-Object)[-1]) $Unit
    $hasForecast = @($Tasks | Where-Object { $_.Forecast -is [datetime] }).Count -gt 0 -or @($Include) -contains 'Forecast'
    $hasActualEffort = @($Tasks | Where-Object { $null -ne $_.ActualEffort -and '' -ne $_.ActualEffort }).Count -gt 0 -or @($Include) -contains 'ActualEffort'
    $hasPredecessors = @($Tasks | Where-Object { $_.PSObject.Properties['Predecessors'] -and [string]$_.Predecessors }).Count -gt 0 -or @($Include) -contains 'Predecessors'
    $columns = New-Object System.Collections.Generic.List[object]
    $add = { param($h, $w) $columns.Add(@{ Header = $h; Width = $w }); return $columns.Count - 1 }
    $fields = @{}
    $fields.Wbs = & $add 'WBS番号' 7
    $null = & $add 'タスク名' 30
    $null = & $add '担当者' 9
    $iPredecessors = $null; if ($hasPredecessors) { $iPredecessors = & $add '先行' 7; $fields.Predecessors = $iPredecessors }
    $fields.PlanStart = & $add '予定開始' 10.5
    $fields.PlanEnd = & $add '予定終了' 10.5
    $iEffort = & $add '予定工数' 6.5
    $fields.ActualStart = & $add '実績開始' 10.5
    $fields.ActualEnd = & $add '実績終了' 10.5
    $iForecast = $null; if ($hasForecast) { $iForecast = & $add '見込終了' 10.5; $fields.Forecast = $iForecast }
    $fields.Progress = & $add '進捗率' 6.5
    $iActualEffort = $null; if ($hasActualEffort) { $iActualEffort = & $add '実績工数' 6.5 }
    $fields.Status = & $add '状態' 10.5
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($t in $Tasks) {
        $v = New-Object object[] $columns.Count
        for ($i = 0; $i -lt $v.Count; $i++) { $v[$i] = '' }
        $v[0] = [string]$t.Wbs; $v[1] = [string]$t.Task; $v[2] = [string]$t.Owner
        if ($null -ne $iPredecessors -and $t.PSObject.Properties['Predecessors']) { $v[$iPredecessors] = [string]$t.Predecessors }
        foreach ($pair in @(@($fields.PlanStart, $t.PlanStart), @($fields.PlanEnd, $t.PlanEnd), @($fields.ActualStart, $t.ActualStart), @($fields.ActualEnd, $t.ActualEnd), @($iForecast, $t.Forecast))) {
            if ($null -ne $pair[0] -and $pair[1] -is [datetime]) { $v[$pair[0]] = $pair[1].Date }
        }
        foreach ($pair in @(@($iEffort, $t.Effort), @($fields.Progress, $t.Progress), @($iActualEffort, $t.ActualEffort))) {
            if ($null -ne $pair[0] -and ($pair[1] -is [double] -or $pair[1] -is [int])) { $v[$pair[0]] = [double]$pair[1] }
        }
        $rows.Add(@{ Values = $v; Summary = [bool]$t.Summary })
    }
    $gantt = @{ Dates = $span.Dates; Unit = $span.Unit; Fields = $fields; AsOf = $AsOf.Date; Holidays = $holidaySet; HolidayName = '休日'; Title = $Title; FixedAsOf = $FixedAsOf }
    $holidayRows = New-Object System.Collections.Generic.List[object]
    foreach ($h in @($holidaySet | Sort-Object)) { $holidayRows.Add(@{ Values = @($h, '') }) }
    # 休日の範囲（あとから休日を足せるように 300 行まで）
    $holidaySheet = @{ Name = '休日'; Columns = @(@{ Header = '日付'; Width = 12 }, @{ Header = '名前'; Width = 20 }); Rows = $holidayRows; Names = @{ '休日' = '$A$2:$A$300' } }
    return [pscustomobject]@{ Sheets = @(@{ Name = $Name; Columns = $columns.ToArray(); Rows = $rows; Gantt = $gantt }, $holidaySheet); Unit = $span.Unit; Dates = $span.Dates }
}

function Export-Workbook {
    #     複数シートの表を xlsx に書き出す（Excel 不要）。各シートは見出し行の固定とオートフィルター付き。
    #     Sheets: @(@{ Name; Columns = @(@{ Header; Width }); Rows = @(@{ Values = @(...); Link = @{ Column; Path; Location; Tooltip } }) })
    #       Values の数値（int / long / double）は数値のセルとして、日付（datetime）は日付のセル（yyyy/mm/dd）として書く
    #       Values に @{ Runs = @(@{ Text; Style }) } を渡すと、部分ごとに書式を付けた文字列にする（Style: Deleted / Inserted / なし）
    #       Values に @{ Marked = Add-HitMark の文字 } を渡すと、印の付いた部分（見つかった文字など）を赤い太字にする
    #       Columns に Choices（文字の並び）を渡すと、その列に、選んで入れられるリスト（入力規則）を付ける
    #       Columns の Input = $true は、使う人が書き込む列。セルに色を付ける。行に Choices = @{ 列（0 始まり） = "'シート'!$H$2:$H$4" } を渡すと、その範囲から選ぶリストを付ける。
    #       行の Suggestions は、Choices と同じ形で、範囲に無い文字も書ける（候補を見せるだけの）リスト
    #       Link は Values の Column 番目（0 始まり）のセルに付ける外部リンク。Path のファイルの Location（'シート'!セル）を開く
    #       Charts: そのシートの表から作るグラフ（ConvertTo-ChartXml）。表の右に縦に並べて置く
    #       Shapes: 図形（四角・文字・矢印。ConvertTo-ShapeAnchorXml）。Grid: @{ ColumnWidth; RowHeight } で、列と行を同じ大きさのます目にし、
    #       枠線を消す（図のシート）。Columns が空のシートは表を書かず、Title があれば A1 に書く
    #       Gantt: ガントチャート形式の進捗管理票のシートにする（ConvertTo-GanttSheetXml。New-GanttSheets で作る）
    #       Names: ブックの名前の範囲（名前 → '$A$2:$A$300' のようなそのシートの範囲）
    param($Sheets, [string] $FilePath)

    $font = '<sz val="10"/><name val="游ゴシック"/><family val="3"/><charset val="128"/>'
    $sheetEntries = New-Object System.Collections.Generic.List[object]
    $definedNames = New-Object System.Text.StringBuilder
    $chartParts = [ordered]@{}   # パーツの名前 → XML（グラフと、その置き場所の描画）
    $chartCount = 0; $drawingCount = 0

    $index = 0
    $hasFormulas = $false
    foreach ($s in $Sheets) {
        $index++
        if ($s.Gantt) {
            $gx = ConvertTo-GanttSheetXml $s ($index -eq 1)
            $sheetEntries.Add([pscustomobject]@{ Name = $s.Name; Xml = $gx.Xml; Rels = ''; HasLinks = $false })
            [void]$definedNames.Append(('<definedName name="_xlnm._FilterDatabase" localSheetId="{0}" hidden="1">''{1}''!{2}</definedName>' -f ($index - 1), (ConvertTo-XmlText $s.Name.Replace("'", "''")), ($gx.FilterRef -replace '([A-Z]+)(\d+)', '$$$1$$$2')))
            $hasFormulas = $true
            continue
        }
        $colCount = @($s.Columns | Where-Object { $_ }).Count
        $hasTable = $colCount -gt 0
        $lastCol  = 'A'
        if ($hasTable) { $lastCol = ConvertTo-ColumnName $colCount }
        $rowCount = $s.Rows.Count + 1

        $xml   = New-Object System.Text.StringBuilder
        $rels  = New-Object System.Text.StringBuilder
        $links = New-Object System.Text.StringBuilder
        [void]$xml.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
        [void]$xml.Append(('<dimension ref="A1:{0}{1}"/>' -f $lastCol, $rowCount))
        $tab = ''
        if ($index -eq 1) { $tab = ' tabSelected="1"' }
        if ($s.Grid) {
            # 図のシート: 枠線を消し、列と行を同じ大きさのます目にする（図形はます目の数で置く）
            [void]$xml.Append(('<sheetViews><sheetView showGridLines="0"{0} workbookViewId="0"/></sheetViews>' -f $tab))
            [void]$xml.Append(('<sheetFormatPr defaultColWidth="{0}" defaultRowHeight="{1}" customHeight="1"/>' -f ([double]$s.Grid.ColumnWidth).ToString('R', $invariant), ([double]$s.Grid.RowHeight).ToString('R', $invariant)))
        }
        else {
            [void]$xml.Append(('<sheetViews><sheetView{0} workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>' -f $tab))
            [void]$xml.Append('<sheetFormatPr defaultRowHeight="18"/>')
        }
        if ($hasTable) {
            [void]$xml.Append('<cols>')
            for ($i = 0; $i -lt $colCount; $i++) {
                [void]$xml.Append(('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($i + 1), $s.Columns[$i].Width))
            }
            [void]$xml.Append('</cols><sheetData><row r="1">')
            for ($i = 0; $i -lt $colCount; $i++) {
                [void]$xml.Append(('<c r="{0}1" s="1" t="inlineStr"><is><t>{1}</t></is></c>' -f (ConvertTo-ColumnName ($i + 1)), (ConvertTo-XmlText $s.Columns[$i].Header)))
            }
            [void]$xml.Append('</row>')
        }
        else {
            [void]$xml.Append('<sheetData>')
            if ($s.Title) { [void]$xml.Append(('<row r="1"><c r="A1" t="inlineStr"><is><t>{0}</t></is></c></row>' -f (ConvertTo-XmlText $s.Title))) }
        }
        [void]$rels.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')

        # セルの数だけ回るので、列の名前は先に求め、文字だけのセル（ほとんどのセル）は関数を呼ばずに書く
        $colNames = @(for ($i = 1; $i -le $colCount; $i++) { ConvertTo-ColumnName $i })
        $inputs = @(for ($i = 0; $i -lt $colCount; $i++) { [bool]$s.Columns[$i].Input })
        $linkTargets = [System.Collections.Hashtable]::new([System.StringComparer]::Ordinal)   # リンク先のパス → file:/// 形式
        $rowChoices = [ordered]@{}   # 選ぶ範囲 → 選ぶリストを付けるセル
        $rowSuggestions = [ordered]@{}   # セル → 候補の範囲
        $r = 1; $linkCount = 0
        foreach ($row in $s.Rows) {
            $r++
            [void]$xml.Append('<row r="').Append($r).Append('">')
            $linkColumn = -1
            if ($row.Link) { $linkColumn = $row.Link.Column }
            if ($row.Choices) {
                foreach ($i in $row.Choices.Keys) {
                    if (-not $rowChoices.Contains($row.Choices[$i])) { $rowChoices[$row.Choices[$i]] = New-Object System.Collections.Generic.List[string] }
                    $rowChoices[$row.Choices[$i]].Add($colNames[$i] + $r)
                }
            }
            if ($row.Suggestions) { foreach ($i in $row.Suggestions.Keys) { $rowSuggestions[$colNames[$i] + $r] = $row.Suggestions[$i] } }
            for ($i = 0; $i -lt $colCount; $i++) {
                $raw = $row.Values[$i]
                if ($inputs[$i]) {
                    if (-not $raw) { [void]$xml.Append('<c r="').Append($colNames[$i]).Append($r).Append('" s="5"/>') }
                    else { [void]$xml.Append('<c r="').Append($colNames[$i]).Append($r).Append('" s="5" t="inlineStr">').Append((ConvertTo-InlineStringXml ([string]$raw))).Append('</c>') }
                    continue
                }
                if ($null -eq $raw) { continue }
                if ($raw -is [string]) {
                    if ($raw.Length -eq 0) { continue }
                    if ($raw.Length -gt 32767) { $raw = $raw.Substring(0, 32767) }
                    if ($script:XmlSpecial.IsMatch($raw)) { $raw = ConvertTo-XmlText $raw }
                    [void]$xml.Append('<c r="').Append($colNames[$i]).Append($r)
                    if ($i -eq $linkColumn) { [void]$xml.Append('" s="3" t="inlineStr"><is><t xml:space="preserve">') }
                    else { [void]$xml.Append('" s="2" t="inlineStr"><is><t xml:space="preserve">') }
                    [void]$xml.Append($raw).Append('</t></is></c>')
                    continue
                }
                if ($raw -is [hashtable] -and $raw.ContainsKey('Marked')) {
                    # 見つかった文字の強調（検索では数が多いので、先に済ませる）
                    $content = ConvertTo-MarkedXml $raw.Marked
                    if ($content) { [void]$xml.Append('<c r="').Append($colNames[$i]).Append($r).Append('" s="2" t="inlineStr">').Append($content).Append('</c>') }
                    continue
                }
                if ($raw -is [int] -or $raw -is [long] -or $raw -is [double]) {
                    # 数値は数値のセルとして書く（文字列にすると Excel で「数値が文字列として保存」の警告が出る）
                    [void]$xml.Append(('<c r="{0}{1}" s="2"><v>{2}</v></c>' -f $colNames[$i], $r, ([double]$raw).ToString('R', $invariant)))
                    continue
                }
                if ($raw -is [datetime]) {
                    # 日付は日付のセルとして書く（Excel で並べ替え・計算ができ、Search-Excel では yyyy/MM/dd で読める）
                    [void]$xml.Append(('<c r="{0}{1}" s="4"><v>{2}</v></c>' -f $colNames[$i], $r, (ConvertTo-ExcelDate $raw).ToString('R', $invariant)))
                    continue
                }
                if ($raw -is [System.Collections.IDictionary] -and $raw.Contains('StyleId')) {
                    # 書式を決めたセル（説明のシートの色の凡例など。ガントチャートのあるブックのスタイルの番号）
                    $content = ConvertTo-InlineStringXml $raw.Text
                    if ($content) { [void]$xml.Append(('<c r="{0}{1}" s="{2}" t="inlineStr">{3}</c>' -f $colNames[$i], $r, [int]$raw.StyleId, $content)) }
                    else { [void]$xml.Append(('<c r="{0}{1}" s="{2}"/>' -f $colNames[$i], $r, [int]$raw.StyleId)) }
                    continue
                }
                $content = ConvertTo-InlineStringXml $raw
                if (-not $content) { continue }
                $style = 2
                if ($i -eq $linkColumn) { $style = 3 }
                [void]$xml.Append(('<c r="{0}{1}" s="{2}" t="inlineStr">{3}</c>' -f $colNames[$i], $r, $style, $content))
            }
            [void]$xml.Append('</row>')

            if ($row.Link) {
                if ($linkCount -ge 65530) {
                    # Excel の 1 シートあたりのハイパーリンクの上限
                    if ($linkCount -eq 65530) { Write-Warning ("シート「{0}」のリンクが上限（65,530 個）に達したため、{1} 行目以降にはリンクを付けていません。" -f $s.Name, $r) }
                    $linkCount++
                    continue
                }
                $linkCount++
                # Excel が他ブックへのリンクを保存するときと同じ file:/// 形式にする。URI で意味を持つ文字（% # ? 空白など）は %xx にする
                # （そのままでは「#」から後ろをブックの中の場所と、「%41」を「A」と読まれ、別のファイルを開くため）。日本語などはそのまま
                $target = $linkTargets[$row.Link.Path]
                if ($null -eq $target) {
                    $target = [regex]::Replace($row.Link.Path, '[\x00-\x20"#%<>?\[\]^`{|}\x7F]', { param($m) '%{0:X2}' -f [int][char]$m.Value })
                    if ($target.StartsWith('/')) { $target = 'file://' + $target } else { $target = 'file:///' + $target }
                    $target = ConvertTo-XmlText $target
                    $linkTargets[$row.Link.Path] = $target
                }
                $tip = ''
                if ($row.Link.Tooltip) { $tip = ' tooltip="{0}"' -f (ConvertTo-XmlText $row.Link.Tooltip) }
                # Location が空ならファイルを開くだけのリンクにする
                if ($row.Link.Location) { $tip = (' location="{0}"' -f (ConvertTo-XmlText $row.Link.Location)) + $tip }
                [void]$rels.Append(('<Relationship Id="rIdL{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{1}" TargetMode="External"/>' -f $linkCount, $target))
                [void]$links.Append(('<hyperlink ref="{0}{1}" r:id="rIdL{2}"{3}/>' -f (ConvertTo-ColumnName ($row.Link.Column + 1)), $r, $linkCount, $tip))
            }
        }
        [void]$xml.Append('</sheetData>')
        if ($hasTable) { [void]$xml.Append(('<autoFilter ref="A1:{0}{1}"/>' -f $lastCol, $rowCount)) }
        $choices = @(for ($i = 0; $i -lt $colCount; $i++) {
                if (-not $s.Columns[$i].Choices -or $rowCount -lt 2) { continue }
                '<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="{0}2:{0}{1}"><formula1>"{2}"</formula1></dataValidation>' -f $colNames[$i], $rowCount, (ConvertTo-XmlText ($s.Columns[$i].Choices -join ','))
            })
        $choices += @(foreach ($range in $rowChoices.Keys) {
                '<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="{0}"><formula1>{1}</formula1></dataValidation>' -f ($rowChoices[$range] -join ' '), (ConvertTo-XmlText $range)
            })
        $choices += @(foreach ($cell in $rowSuggestions.Keys) { '<dataValidation type="list" allowBlank="1" sqref="{0}"><formula1>{1}</formula1></dataValidation>' -f $cell, (ConvertTo-XmlText $rowSuggestions[$cell]) })
        if ($choices.Count -gt 0) { [void]$xml.Append(('<dataValidations count="{0}">{1}</dataValidations>' -f $choices.Count, ($choices -join ''))) }
        if ($linkCount -gt 0) { [void]$xml.Append('<hyperlinks>').Append($links.ToString()).Append('</hyperlinks>') }
        [void]$xml.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape"/>')
        $charts = @($s.Charts | Where-Object { $_ })
        if ($s.Rows.Count -eq 0) { $charts = @() }
        $shapes = @($s.Shapes | Where-Object { $_ })
        if ($charts.Count -gt 0 -or $shapes.Count -gt 0) {
            # グラフと図形は描画（drawing）に置き、描画からグラフを参照する
            $drawingCount++
            $anchors = New-Object System.Text.StringBuilder
            $drawingRels = New-Object System.Text.StringBuilder
            [void]$drawingRels.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
            $top = 1
            for ($ci = 0; $ci -lt $charts.Count; $ci++) {
                $chartCount++
                $chart = $charts[$ci]
                $chartParts["xl/charts/chart$chartCount.xml"] = ConvertTo-ChartXml $chart $s.Name ($s.Rows.Count + 1)
                [void]$drawingRels.Append(('<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{1}.xml"/>' -f ($ci + 1), $chartCount))
                $width = 9; $height = 18
                if ($chart.Width) { $width = $chart.Width }
                if ($chart.Height) { $height = $chart.Height }
                $left = $colCount + 1
                [void]$anchors.Append(('<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>{0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{3}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' -f $left, $top, ($left + $width), ($top + $height)))
                [void]$anchors.Append(('<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{0}" name="{1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId{2}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>' -f ($ci + 2), (ConvertTo-XmlText $chart.Title), ($ci + 1)))
                $top += $height + 1
            }
            foreach ($shape in $shapes) { [void]$anchors.Append((ConvertTo-ShapeAnchorXml $shape)) }
            [void]$drawingRels.Append('</Relationships>')
            $chartParts["xl/drawings/drawing$drawingCount.xml"] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + $anchors.ToString() + '</xdr:wsDr>'
            $chartParts["xl/drawings/_rels/drawing$drawingCount.xml.rels"] = $drawingRels.ToString()
            [void]$rels.Append(('<Relationship Id="rIdD1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{0}.xml"/>' -f $drawingCount))
            [void]$xml.Append('<drawing r:id="rIdD1"/>')
            $hasDrawing = $true
        }
        else { $hasDrawing = $false }
        [void]$xml.Append('</worksheet>')
        [void]$rels.Append('</Relationships>')

        $sheetEntries.Add([pscustomobject]@{ Name = $s.Name; Xml = $xml.ToString(); Rels = $rels.ToString(); HasLinks = ($linkCount -gt 0 -or $hasDrawing) })
        if ($hasTable) { [void]$definedNames.Append(('<definedName name="_xlnm._FilterDatabase" localSheetId="{0}" hidden="1">''{1}''!$A$1:${2}${3}</definedName>' -f ($index - 1), (ConvertTo-XmlText $s.Name.Replace("'", "''")), $lastCol, $rowCount)) }
    }

    foreach ($s in $Sheets) {
        if (-not $s.Names) { continue }
        foreach ($n in $s.Names.Keys) { [void]$definedNames.Append(('<definedName name="{0}">''{1}''!{2}</definedName>' -f (ConvertTo-XmlText $n), (ConvertTo-XmlText $s.Name.Replace("'", "''")), $s.Names[$n])) }
    }

    $ct = New-Object System.Text.StringBuilder
    [void]$ct.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
    $wbSheets = New-Object System.Text.StringBuilder
    $wbRels = New-Object System.Text.StringBuilder
    [void]$wbRels.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
    for ($i = 1; $i -le $sheetEntries.Count; $i++) {
        [void]$ct.Append(('<Override PartName="/xl/worksheets/sheet{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' -f $i))
        [void]$wbSheets.Append(('<sheet name="{0}" sheetId="{1}" r:id="rId{1}"/>' -f (ConvertTo-XmlText $sheetEntries[$i - 1].Name), $i))
        [void]$wbRels.Append(('<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{0}.xml"/>' -f $i))
    }
    foreach ($name in $chartParts.Keys) {
        if ($name -match '^xl/charts/.+\.xml$') { [void]$ct.Append(('<Override PartName="/{0}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' -f $name)) }
        elseif ($name -match '^xl/drawings/[^/]+\.xml$') { [void]$ct.Append(('<Override PartName="/{0}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' -f $name)) }
    }
    # ツールが書き出したブックには、印（ユーザー設定のプロパティ）を付ける。設計書を読むツールは、設計書のフォルダに置いた出力を読まない（Select-DesignFiles）。
    # Excel で保存し直しても残る。ツールから呼ばれていなければ（テストの入力のブックなど）付けない
    $tool = Get-OutputToolName
    $rootRels = '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
    if ($tool) {
        [void]$ct.Append('<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>')
        $rootRels += '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>'
    }
    [void]$ct.Append('</Types>')
    [void]$wbRels.Append(('<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' -f ($sheetEntries.Count + 1)))

    # スタイル 0:標準 1:見出し 2:折り返し・上詰め 3:リンク 4:日付 5:書き込む欄
    $stylesXml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="176" formatCode="yyyy/mm/dd"/></numFmts><fonts count="3"><font>{0}</font><font><b/>{0}</font><font><u/><sz val="10"/><color rgb="FF0563C1"/><name val="游ゴシック"/><family val="3"/><charset val="128"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF9E1"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf><xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf><xf numFmtId="176" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf><xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs><cellStyles count="1"><cellStyle name="標準" xfId="0" builtinId="0"/></cellStyles></styleSheet>' -f $font)
    if ($hasFormulas) {
        # ガントチャートのシートがあるブックのスタイル（標準のスタイル 0〜4 の後ろに足す）。0:標準 1:見出し 2:折り返し・上詰め 3:リンク 4:日付
        # 5〜17: ガントチャート（ConvertTo-GanttSheetXml）5:日の見出し 6:週の見出し 7:曜日 8:月 9:日付のます目 10:進捗率 11〜14:親のタスク（文字・日付・数・進捗率）
        #        15:タイトル 16:基準日の見出し 17:基準日。条件付き書式 0:実績 1:遅延 2:親のタスクの予定 3:予定 4:土日・休日 5:今日
        $ganttStyles = (('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
            '<numFmts count="4"><numFmt numFmtId="176" formatCode="yyyy/mm/dd"/><numFmt numFmtId="177" formatCode="d"/><numFmt numFmtId="178" formatCode="m/d"/><numFmt numFmtId="179" formatCode="yyyy&quot;年&quot;m&quot;月&quot;"/></numFmts>' +
            '<fonts count="5"><font>{0}</font><font><b/>{0}</font><font><u/><sz val="10"/><color rgb="FF0563C1"/><name val="游ゴシック"/><family val="3"/><charset val="128"/></font>' +
            '<font><b/><sz val="12"/><name val="游ゴシック"/><family val="3"/><charset val="128"/></font><font><sz val="9"/><name val="游ゴシック"/><family val="3"/><charset val="128"/></font></fonts>' +
            '<fills count="10"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill>' +
            '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>' +
            # 4〜9: 説明のシートの色の凡例（実績・遅延・親のタスク・予定・土日休日・見込みの延び。条件付き書式のバーと同じ色）
            ((@('2F5597', 'F4B183', '808080', '9DC3E6', 'E7E6E6', 'FF7C80') | ForEach-Object { '<fill><patternFill patternType="solid"><fgColor rgb="FF{0}"/><bgColor indexed="64"/></patternFill></fill>' -f $_ }) -join '') +
            '</fills>' +
            '<borders count="4"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border>' +
            '<border><left style="thin"><color rgb="FFE0E0E0"/></left><right style="thin"><color rgb="FFE0E0E0"/></right><top style="thin"><color rgb="FFE0E0E0"/></top><bottom style="thin"><color rgb="FFE0E0E0"/></bottom><diagonal/></border>' +
            # 3: 説明のシートの基準日の線の凡例（赤い縦線）
            '<border><left style="thin"><color rgb="FFFF0000"/></left><right style="thin"><color rgb="FFFF0000"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders>' +
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="27"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf><xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf><xf numFmtId="176" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="177" fontId="4" fillId="2" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
            '<xf numFmtId="178" fontId="4" fillId="2" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
            '<xf numFmtId="0" fontId="4" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
            '<xf numFmtId="179" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>' +
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1"/>' +
            '<xf numFmtId="9" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="176" fontId="1" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="9" fontId="1" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="right"/></xf>' +
            '<xf numFmtId="176" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1"/>' +
            # 18・19: 文字列の書式（WBS 番号・先行。Excel で 2.10 と入力しても数の 2.1 にしない）。19 は親のタスク
            '<xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
            '<xf numFmtId="49" fontId="1" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            # 20〜26: 説明のシートの色の凡例（20 実績・21 遅延・22 親のタスク・23 予定・24 土日休日・25 見込みの延び・26 基準日の線）
            ((4..9 | ForEach-Object { '<xf numFmtId="0" fontId="0" fillId="{0}" borderId="1" xfId="0" applyFill="1" applyBorder="1"/>' -f $_ }) -join '') +
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="3" xfId="0" applyBorder="1"/></cellXfs>' +
            '<cellStyles count="1"><cellStyle name="標準" xfId="0" builtinId="0"/></cellStyles>' +
            '<dxfs count="7"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FF2F5597"/><bgColor rgb="FF2F5597"/></patternFill></fill></dxf>' +
            '<dxf><fill><patternFill patternType="solid"><fgColor rgb="FFF4B183"/><bgColor rgb="FFF4B183"/></patternFill></fill></dxf>' +
            '<dxf><fill><patternFill patternType="solid"><fgColor rgb="FF808080"/><bgColor rgb="FF808080"/></patternFill></fill></dxf>' +
            '<dxf><fill><patternFill patternType="solid"><fgColor rgb="FF9DC3E6"/><bgColor rgb="FF9DC3E6"/></patternFill></fill></dxf>' +
            '<dxf><fill><patternFill patternType="solid"><fgColor rgb="FFE7E6E6"/><bgColor rgb="FFE7E6E6"/></patternFill></fill></dxf>' +
            '<dxf><border><left style="thin"><color rgb="FFFF0000"/></left><right style="thin"><color rgb="FFFF0000"/></right></border></dxf>' +
            # 6: 見込みの延び（予定終了の後ろから見込終了まで。赤）
            '<dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFF7C80"/><bgColor rgb="FFFF7C80"/></patternFill></fill></dxf></dxfs>' +
            '</styleSheet>') -f $font)
        $stylesXml = $ganttStyles
    }

    $parts = [ordered]@{
        '[Content_Types].xml' = $ct.ToString()
        '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $rootRels + '</Relationships>'
        'xl/workbook.xml' = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>{0}</sheets>{1}{2}</workbook>' -f $wbSheets.ToString(), $(if ($definedNames.Length -gt 0) { '<definedNames>' + $definedNames.ToString() + '</definedNames>' } else { '' }), $(if ($hasFormulas) { '<calcPr calcId="191029" fullCalcOnLoad="1"/>' } else { '' }))
        'xl/_rels/workbook.xml.rels' = $wbRels.ToString()
        'xl/styles.xml' = $stylesXml
    }
    for ($i = 1; $i -le $sheetEntries.Count; $i++) {
        $parts["xl/worksheets/sheet$i.xml"] = $sheetEntries[$i - 1].Xml
        if ($sheetEntries[$i - 1].HasLinks) { $parts["xl/worksheets/_rels/sheet$i.xml.rels"] = $sheetEntries[$i - 1].Rels }
    }
    foreach ($name in $chartParts.Keys) { $parts[$name] = $chartParts[$name] }
    if ($tool) {
        $parts['docProps/custom.xml'] = ConvertTo-OutputMarkerXml $tool
    }

    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $stream = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            foreach ($name in $parts.Keys) {
                $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal).Open(), $utf8)
                try { $writer.Write($parts[$name]) } finally { $writer.Dispose() }
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $stream.Dispose() }
}

# ---------------------------------------------------------------- 設計書（Excel 方眼紙）を読む

$script:Nfkc = [System.Text.NormalizationForm]::FormKC

function Get-IdShape {
    #     ID と同じ形の ID に一致する正規表現（E001 → E[0-9]{3}、MSG-E-0001 → MSG\-E\-[0-9]{4}）。形を決められない ID は空
    #     （番号の無い ID（ERR_REQUIRED）、数だけの ID、英字 1 文字と 1〜2 桁の ID（E1。セルの番地などと区別できない））
    param([string] $Id)
    $t = ([string]$Id).Normalize($script:Nfkc).Trim()
    if ($t -notmatch '\p{L}' -or $t -notmatch '[0-9]' -or $t -match '\s' -or $t -match '^\p{L}[0-9]{1,2}$') { return '' }
    return @([regex]::Matches($t, '[0-9]+|[^0-9]+') | ForEach-Object { if ($_.Value -match '^[0-9]') { '[0-9]{{{0}}}' -f $_.Length } else { [regex]::Escape($_.Value).Replace('-', '\-') } }) -join ''
}

function Expand-IdPattern {
    #     ルールの正規表現の {ID} を、一覧にある ID（Ids）の形に置き換える（E001・W001 があれば (?:E[0-9]{3}|W[0-9]{3})）。
    #     形を決められない ID は、ID のとおりに書いたものだけに一致させる。ID が無ければ、どれにも一致しない (?!) にする
    param([string] $Pattern, [string[]] $Ids)
    if ($Pattern.IndexOf('{ID}') -lt 0) { return $Pattern }
    $parts = @{}
    foreach ($id in $Ids) {
        $shape = Get-IdShape $id
        if (-not $shape) {
            $t = ([string]$id).Normalize($script:Nfkc).Trim()
            # 「OK」のような短い語は、ID のほかの所にも出てくるので探さない
            if ($t -notmatch '\p{L}' -or $t -match '\s' -or $t -notmatch '[0-9_.\-]') { continue }
            $shape = [regex]::Escape($t) + '(?![A-Za-z0-9_])'
        }
        $parts[$shape] = $true
    }
    $list = [string[]]@($parts.Keys)
    # 長いものから試す（E0001-01 と E0001 があるとき、E0001-01 を E0001 と読まない）。順はいつも同じにする
    [Array]::Sort($list, [StringComparer]::Ordinal)
    $list = @($list | Sort-Object @{ e = { -$_.Length } }, @{ e = { [Array]::IndexOf($list, $_) } })
    $body = '(?!)'
    if ($list.Count -gt 0) { $body = '(?:{0})' -f ($list -join '|') }
    return $Pattern.Replace('{ID}', $body)
}

function Get-ColumnIds {
    #     設計書の表の、見出しが Header（メッセージID など）の列に書いてある値（重複なし。Books は ConvertTo-DesignBooks の結果）
    param($Books, [string] $Header)
    $ids = New-Object System.Collections.Generic.List[string]
    $seen = @{}
    $label = ConvertTo-Label $Header
    foreach ($book in $Books.Values) {
        foreach ($grid in $book.Sheets.Values) {
            foreach ($t in (Find-DesignTables $grid @($label) $label)) {
                foreach ($dr in $t.Rows) {
                    $id = ([string]$dr.Cells[$t.ColumnOf[$label]]).Trim()
                    if ($id -and -not $seen.ContainsKey($id)) { $seen[$id] = $true; $ids.Add($id) }
                }
            }
        }
    }
    return $ids.ToArray()
}

function Get-OtherIds {
    #     設計書の中で、ほかの種類の番号を付けている列（イベントID・項目ID・機能ID など）の値。シートのすべてのセルから ID を探すとき、
    #     同じ形の番号（イベントの E001 と、メッセージの E001）を取り違えないようにする（Book は ConvertTo-DesignBooks の結果の 1 冊）
    #     戻り値: @{ Ids = ID（大文字）→ 種類（イベント など）; Cells = 「シート|行|列」→ 種類 }
    param($Book)
    $ids = @{}; $cells = @{}
    $rx = [regex]'^(イベント|画面項目|項目|機能|処理|ボタン|帳票項目|帳票|バッチ|ジョブ|テストケース|テスト|ケース|要件|課題|指摘|レコード|ファイル|テーブル|カラム|API|SQL)(ID|番号|No\.?)$'
    foreach ($sheetName in $Book.Sheets.Keys) {
        $grid = $Book.Sheets[$sheetName]
        $open = @{}   # 列 → 種類
        foreach ($row in $grid.Rows) {
            $labels = $grid.Labels[$row]
            foreach ($col in $grid.Cols[$row]) {
                $head = $rx.Match($labels[$col])
                if ($head.Success) { $open[$col] = $head.Groups[1].Value; continue }
                if (-not $open.ContainsKey($col)) { continue }
                $v = ([string]$grid.Cells[$row][$col]).Normalize($script:Nfkc).Trim()
                # 番号の並びが終わったら（次の節の文など）、その列はそこまで
                if ($v -notmatch '^[A-Za-z][A-Za-z0-9_\-]*$') { $open.Remove($col); continue }
                $ids[$v.ToUpperInvariant()] = $open[$col]
                $cells['{0}|{1}|{2}' -f $sheetName, $row, $col] = $open[$col]
            }
        }
    }
    return @{ Ids = $ids; Cells = $cells }
}

function Read-ScreenDesign {
    #     画面設計書の画面項目定義・イベント定義と、コード定義書・メッセージ一覧を読む（Books は ConvertTo-DesignBooks の結果）。
    #     画面項目定義・イベント定義は、「画面ID」の欄のあるシートだけを読む（AnySheet を付けると、欄の無いシートも読み、Screen は空）。
    #     画面ID が差し込み欄（{{画面ID}}）のままのシート（New-DesignDocument.ps1 の雛形）は読まない
    #     戻り値: @{ Items（画面項目。No は No の列の値、Input は入力のある項目、Digits は桁数（読めなければ $null）、DigitsText は桁数の欄の文字）; Events（イベント）;
    #             Codes（コード区分名 → 表示名の一覧）; Messages（メッセージID（大文字）→ @{ Text（一覧の文言のまま）; File; Sheet; Row }）;
    #             MessageIdPattern（メッセージID の形の正規表現。^ と $ は付けない） }
    #     画面項目・イベントの HeaderRow・Columns は、表の見出しの行と、見出し（ConvertTo-Label 済み）→ 列番号
    param($Books, [switch] $AnySheet)
    $nfkc = [System.Text.NormalizationForm]::FormKC
    $items = New-Object System.Collections.Generic.List[object]
    $events = New-Object System.Collections.Generic.List[object]
    $codes = @{}
    $messages = @{}
    # メッセージID の形（E0001・MSG-E001・MSG_001 など。英字と数字の間を - や _ で区切ってもよい）
    $messageIdShape = '[A-Z]+(?:[_\-][A-Z]+)*[_\-]?\d+'
    $messageIdPattern = '^{0}$' -f $messageIdShape
    foreach ($book in $Books.Values) {
        foreach ($sheetName in $book.Sheets.Keys) {
            $grid = $book.Sheets[$sheetName]
            $screen = Find-LabelValue $grid '画面ID'
            # 画面ID が差し込み欄（{{画面ID}}）のままのシートは雛形なので読まない
            if ($screen -and (Test-PlaceholderId $screen)) { continue }
            # コード定義書: コード区分名ごとの表示名
            foreach ($t in (Find-DesignTables $grid @('コード区分名', '表示名') 'コード区分名')) {
                foreach ($dr in $t.Rows) {
                    $k = ConvertTo-Label ([string]$dr.Cells[$t.ColumnOf['コード区分名']])
                    $name = ([string]$dr.Cells[$t.ColumnOf['表示名']]).Trim()
                    if (-not $k -or -not $name) { continue }
                    if (-not $codes.ContainsKey($k)) { $codes[$k] = New-Object System.Collections.Generic.List[string] }
                    if (-not $codes[$k].Contains($name)) { $codes[$k].Add($name) }
                }
            }
            # メッセージ一覧: メッセージID → 文言
            foreach ($t in (Find-DesignTables $grid @('メッセージID', 'メッセージ') 'メッセージID')) {
                foreach ($dr in $t.Rows) {
                    $id = ([string]$dr.Cells[$t.ColumnOf['メッセージID']]).Normalize($nfkc).Trim().ToUpperInvariant()
                    # 文言は画面に出るとおりに使うので、全角・半角をそろえない（全角の「？」を「?」にしない）
                    $text = ([string]$dr.Cells[$t.ColumnOf['メッセージ']]).Trim()
                    # 画面設計書のメッセージ欄（ID だけを書いた列）は文言ではない
                    if ($id -notmatch $messageIdPattern -or -not $text -or $text.Normalize($nfkc) -match $messageIdPattern -or $messages.ContainsKey($id)) { continue }
                    $messages[$id] = [pscustomobject]@{ Text = $text; File = $book.File; Sheet = $sheetName; Row = $dr.Row }
                }
            }
            if (-not $screen -and -not $AnySheet) { continue }
            $screen = ([string]$screen).Trim()
            $screenName = Find-LabelValue $grid '画面名'
            if ($screenName) { $screenName = $screenName.Trim() }
            # 画面項目定義
            foreach ($t in (Find-DesignTables $grid @('項目名', '桁数') '項目名')) {
                $cell = { param($dr, $name) if ($t.ColumnOf.ContainsKey($name)) { ([string]$dr.Cells[$t.ColumnOf[$name]]).Normalize($nfkc).Trim() } else { '' } }
                # 初期値は期待結果などにそのまま書く文言なので、全角・半角をそろえない（「システム日付－30日」の －）
                $rawCell = { param($dr, $name) if ($t.ColumnOf.ContainsKey($name)) { ([string]$dr.Cells[$t.ColumnOf[$name]]).Trim() } else { '' } }
                $noCol = Find-NoColumn $t.ColumnOf
                foreach ($dr in $t.Rows) {
                    $io = & $cell $dr '入出力'
                    $digits = & $cell $dr '桁数'
                    # 桁数: 数が 1 つの書き方（20・全角20・20バイト・20文字）はその数、「7,2」（全体と小数の桁数）は全体の 7。範囲（10-20）や「可変」は読まない
                    $digitCount = $null
                    if ($digits -match '^\D*?(\d+)(?:\s*,\s*\d{1,2})?\D*$') { $digitCount = [int]$Matches[1] }
                    $no = ''
                    if ($noCol) { $no = ([string]$dr.Cells[$noCol]).Normalize($nfkc).Trim() }
                    $items.Add([pscustomobject]@{
                            Screen = $screen; ScreenName = $screenName; No = $no; Item = ([string]$dr.Cells[$t.ColumnOf['項目名']]).Trim(); ItemId = (& $cell $dr '項目ID')
                            Kind = (& $cell $dr '区分'); Io = $io; Input = (-not $t.ColumnOf.ContainsKey('入出力') -or $io -match 'I')
                            Type = (& $cell $dr '型'); Digits = $digitCount; DigitsText = $digits
                            Required = ((& $cell $dr '必須') -match '^(○|〇|◯|●|◎|✓|✔|必須|要|Y|YES|1)$'); Initial = (& $rawCell $dr '初期値')
                            Checks = (& $cell $dr '入力チェック'); Note = (& $cell $dr '備考')
                            File = $book.File; Path = $book.Path; Sheet = $sheetName; Row = $dr.Row; HeaderRow = $t.HeaderRow; Columns = $t.ColumnOf
                        })
                }
            }
            # イベント定義
            foreach ($t in (Find-DesignTables $grid @('イベントID', 'イベント名') 'イベントID')) {
                $cell = { param($dr, $name) if ($t.ColumnOf.ContainsKey($name)) { ([string]$dr.Cells[$t.ColumnOf[$name]]).Trim() } else { '' } }
                foreach ($dr in $t.Rows) {
                    $events.Add([pscustomobject]@{
                            Screen = $screen; ScreenName = $screenName; Id = (& $cell $dr 'イベントID'); Name = (& $cell $dr 'イベント名')
                            Trigger = (& $cell $dr 'トリガー'); Summary = (& $cell $dr '処理概要'); Messages = (& $cell $dr 'メッセージ'); Next = (& $cell $dr '遷移先')
                            File = $book.File; Path = $book.Path; Sheet = $sheetName; Row = $dr.Row; HeaderRow = $t.HeaderRow; Columns = $t.ColumnOf
                        })
                }
            }
        }
    }
    return [pscustomobject]@{ Items = $items; Events = $events; Codes = $codes; Messages = $messages; MessageIdPattern = $messageIdShape }
}

function Find-NoColumn {
    #     表の見出し（Find-DesignTables の ColumnOf）のうち、No の列（No・No.・№・項番・番号・#）の列番号。無ければ $null
    param([hashtable] $ColumnOf)
    foreach ($label in @('No', 'No.', '#', '項番', '番号')) { if ($ColumnOf.ContainsKey($label)) { return $ColumnOf[$label] } }
    return $null
}

function ConvertTo-Label {
    #     見出しや項目名を比べるための形（全角・半角をそろえ、空白を除く）
    param([string] $Text)
    if ($null -eq $Text) { return '' }
    return ($Text.Normalize($script:Nfkc) -replace '\s', '')
}

function Read-CsvFile {
    #     設定の CSV を読み、必要な列がそろっているかを確かめる
    param([string] $FilePath, [string[]] $Required, [string] $What)
    if (-not (Test-Path -LiteralPath $FilePath)) { throw "$What が見つかりません: $FilePath" }
    # 見出しが「#」で始まる CSV（Redmine の書き出しのチケット番号の列）は、ConvertFrom-Csv が見出しを注釈として読み飛ばすので、全角の「＃」にして読む。
    # Windows PowerShell の Export-Csv が 1 行目に書く「#TYPE …」は、そのまま読み飛ばさせる
    $text = [regex]::Replace((Read-TextFile $FilePath), '^(\s*"?)#(?!(?i:type)\s)', '$1＃')
    $rows = @($text | ConvertFrom-Csv)
    if ($rows.Count -gt 0) {
        $names = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
        foreach ($r in $Required) { if ($names -notcontains $r) { throw "$What に「$r」の列がありません: $FilePath" } }
    }
    return , $rows
}

function Read-InputCsv {
    #     フォルダの中のデータの CSV（指摘管理表・WBS など）を読む。見出しの重なった CSV など読めないファイルは知らせて
    #     （ReadLog があれば読み取り結果にも書き）、空として返す（フォルダのほかのファイルは読み続ける）
    param([string] $FilePath, [string] $What, $ReadLog, [string[]] $Fields)
    try { return , (Read-CsvFile $FilePath @() $What) }
    catch {
        $name = [System.IO.Path]::GetFileName($FilePath)
        Write-Warning ("{0}: CSV を読めません（{1}）" -f $name, $_.Exception.Message)
        Add-ReadLog $ReadLog $What $name '' $null 0 $null $Fields ('CSV を読めません: ' + $_.Exception.Message)
        return , @()
    }
}

function ConvertTo-DesignBooks {
    #     Search-Excel.ps1 の結果（-Pattern '\S' -Target Value）を、ファイル → シート → 行番号 → 列番号 → 文字 の形にまとめる
    #     戻り値: パス → @{ File; Path; Sheets = シート名 → シート }（ファイル・シートは読んだ順）
    #     シート: @{ Cells = 行番号 → @{ 列番号 → 文字 }; Rows = 行番号（昇順）; Cols = 行番号 → 列番号（昇順）; Labels = 行番号 → @{ 列番号 → ConvertTo-Label 済みの文字 };
    #             Numbers = 行番号 → @{ 列番号 → $true }（値が数のセル。Search-Excel の Number。日付・時刻の書式のものは除く） }
    #     NoLabels: Labels を作らない（使わないツール用。Labels は $null）
    param($Hits, [switch] $NoLabels)
    $books = [ordered]@{}
    $numbers = @{}   # パスとシート名 → 行番号 → @{ 列番号 → $true }
    # セルの数だけ回るので、前のセルと同じブック・シート・行は探し直さない。番地は、一度読んだ列の文字と行の数字を使い回す
    $letters = [char[]]'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    $colOf = @{}; $rowOf = @{}
    $path = $null; $sheet = $null; $rowText = $null
    $sheets = $null; $cells = $null; $rowCells = $null; $row = 0
    foreach ($h in $Hits) {
        $cell = [string]$h.Cell
        $digits = $cell.TrimStart($letters)
        $col = $colOf[$cell.Substring(0, $cell.Length - $digits.Length)]
        $number = $rowOf[$digits]
        if ($null -eq $col -or $null -eq $number) {
            $m = [regex]::Match($cell, '^([A-Z]+)(\d+)$')
            if (-not $m.Success) { continue }
            $col = Get-ColumnIndex $m.Groups[1].Value
            $number = [int]$m.Groups[2].Value
            $colOf[$m.Groups[1].Value] = $col
            $rowOf[$m.Groups[2].Value] = $number
        }
        $hitPath = $h.Path; $hitSheet = $h.Sheet
        if ($hitPath -cne $path -or $null -eq $sheets) {
            if (-not $books.Contains($hitPath)) { $books[$hitPath] = [pscustomobject]@{ File = $h.File; Path = $hitPath; Sheets = [ordered]@{} } }
            $sheets = $books[$hitPath].Sheets
            $path = $hitPath; $cells = $null
        }
        if ($hitSheet -cne $sheet -or $null -eq $cells) {
            if (-not $sheets.Contains($hitSheet)) { $sheets[$hitSheet] = @{} }
            $cells = $sheets[$hitSheet]
            $sheet = $hitSheet; $rowCells = $null
        }
        if ($number -ne $row -or $null -eq $rowCells) {
            $rowCells = $cells[$number]
            if ($null -eq $rowCells) { $rowCells = @{}; $cells[$number] = $rowCells }
            $row = $number
        }
        $rowCells[$col] = [string]$h.Text
        if ($h.Number) {
            $key = $hitPath + '|' + $hitSheet
            $n = $numbers[$key]
            if ($null -eq $n) { $n = @{}; $numbers[$key] = $n }
            if ($null -eq $n[$number]) { $n[$number] = @{} }
            $n[$number][$col] = $true
        }
    }
    # 見出しを探すたびに比べる形へ変換しないよう、先に変換しておく（同じ文字は 1 回だけ）
    $labelOf = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    foreach ($book in $books.Values) {
        foreach ($name in @($book.Sheets.Keys)) {
            $cells = $book.Sheets[$name]
            $rows = [int[]]::new($cells.Count)
            $cells.Keys.CopyTo($rows, 0)
            [Array]::Sort($rows)
            $cols = @{}; $labels = $null
            if (-not $NoLabels) { $labels = @{} }
            foreach ($r in $rows) {
                $rowCells = $cells[$r]
                $c = [int[]]::new($rowCells.Count)
                $rowCells.Keys.CopyTo($c, 0)
                [Array]::Sort($c)
                $cols[$r] = $c
                if ($NoLabels) { continue }
                $l = @{}
                foreach ($col in $c) {
                    $text = $rowCells[$col]
                    $label = $labelOf[$text]
                    if ($null -eq $label) { $label = $text.Normalize($script:Nfkc) -replace '\s', ''; $labelOf[$text] = $label }
                    $l[$col] = $label
                }
                $labels[$r] = $l
            }
            $nums = $numbers[$book.Path + '|' + $name]
            if (-not $nums) { $nums = @{} }
            $book.Sheets[$name] = [pscustomobject]@{ Cells = $cells; Rows = $rows; Cols = $cols; Labels = $labels; Numbers = $nums }
        }
    }
    return $books
}

function Find-LabelCell {
    #     「画面名」などの見出し（ConvertTo-Label 済み）のセルの右にある値と、その行・列。見出しが無ければ $null
    #     Grid は ConvertTo-DesignBooks のシート
    param($Grid, [string] $Label)
    if (-not $Label) { return $null }
    foreach ($row in $Grid.Rows) {
        $cols = $Grid.Cols[$row]
        $labels = $Grid.Labels[$row]
        for ($i = 0; $i -lt $cols.Count - 1; $i++) {
            if ($labels[$cols[$i]] -eq $Label) {
                return [pscustomobject]@{ Value = $Grid.Cells[$row][$cols[$i + 1]].Trim(); Row = $row; Col = $cols[$i + 1] }
            }
        }
    }
    return $null
}

function Find-LabelValue {
    #     「画面名」などの見出しのセルの右にある値（見出しが無ければ $null）
    param($Grid, [string] $Label)
    $c = Find-LabelCell $Grid $Label
    if ($c) { return $c.Value }
    return $null
}

function Find-DesignTables {
    #     見出し（ConvertTo-Label 済み）がすべてそろっている行を探し、その下で KeyHeader の列に値のある行を返す。
    #     「■」で始まる行（次の節）までを 1 つの表とみなす。KeyHeader が無い表では最初の見出しの列を使う
    #     見出しと同じ行（印刷のページごとにくり返した見出し）は、表の続きとみなして飛ばす
    #     List（一覧の表。Read-HeaderRecords）: 「■」の行で表を終えない。値がすべて「■」で始まる行（グループの見出し）と、
    #     キーの列が見出しと同じ行（縦に結合した見出しの下の行）は飛ばす。「■」で始まる値のほかにも値のある行（「■索引: …」の指摘など）は読む
    #     Grid は ConvertTo-DesignBooks のシート
    #     戻り値: @{ HeaderRow; ColumnOf = 見出し → 列番号; Rows = @(@{ Row; Cells = 列番号 → 文字 }) } の一覧
    param($Grid, [string[]] $Headers, [string] $KeyHeader, [switch] $List)
    $tables = New-Object System.Collections.Generic.List[object]
    if (@($Headers).Count -eq 0) { return , $tables }
    $rows = $Grid.Rows
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $labels = $Grid.Labels[$rows[$i]]
        $colOf = @{}
        foreach ($c in $Grid.Cols[$rows[$i]]) { $label = $labels[$c]; if (-not $colOf.ContainsKey($label)) { $colOf[$label] = $c } }
        $ok = $true
        foreach ($hdr in $Headers) { if (-not $colOf.ContainsKey($hdr)) { $ok = $false; break } }
        if (-not $ok) { continue }
        $keyCol = $colOf[$Headers[0]]
        if ($KeyHeader -and $colOf.ContainsKey($KeyHeader)) { $keyCol = $colOf[$KeyHeader] }
        $dataRows = New-Object System.Collections.Generic.List[object]
        for ($j = $i + 1; $j -lt $rows.Count; $j++) {
            $r = $Grid.Cells[$rows[$j]]
            $section = $false
            foreach ($v in $r.Values) { if ($v.TrimStart().StartsWith('■')) { $section = $true; break } }
            if ($section) {
                if (-not $List) { break }
                $heading = $true
                foreach ($v in $r.Values) { if (-not $v.TrimStart().StartsWith('■')) { $heading = $false; break } }
                if ($heading) { continue }
            }
            $repeated = $true
            foreach ($hdr in $Headers) { if ($Grid.Labels[$rows[$j]][$colOf[$hdr]] -ne $hdr) { $repeated = $false; break } }
            if ($repeated) { continue }
            if ($List -and $Grid.Labels[$rows[$j]][$keyCol] -eq $labels[$keyCol]) { continue }
            if ($r.ContainsKey($keyCol) -and $r[$keyCol].Trim()) { $dataRows.Add([pscustomobject]@{ Row = $rows[$j]; Cells = $r }) }
        }
        $tables.Add([pscustomobject]@{ HeaderRow = $rows[$i]; ColumnOf = $colOf; Rows = $dataRows })
        $i = $j - 1
    }
    return , $tables
}

function Read-ScreenList {
    #     画面（画面一覧の表と、画面設計書のヘッダの画面 ID・画面名）。画面設計書の無い画面も、画面一覧にあれば入る
    #     Design は Read-ScreenDesign の結果。戻り値: ID（大文字）→ @{ Id; Name; Missing（遷移先にだけ出てくる画面。Find-ScreenTargets が足す） }
    param($Books, $Design)
    $screens = [ordered]@{}
    foreach ($book in $Books.Values) {
        foreach ($sheetName in $book.Sheets.Keys) {
            $grid = $book.Sheets[$sheetName]
            foreach ($t in (Find-DesignTables $grid @('画面ID', '画面名') '画面ID')) {
                $labels = @($grid.Cols[$t.HeaderRow] | ForEach-Object { $grid.Labels[$t.HeaderRow][$_] })
                $at = [array]::IndexOf($labels, '画面ID')
                if ($at -lt 0 -or $at + 1 -ge $labels.Count -or $labels[$at + 1] -ne '画面名') { continue }
                foreach ($dr in $t.Rows) {
                    $id = ([string]$dr.Cells[$t.ColumnOf['画面ID']]).Normalize($script:Nfkc).Trim()
                    if ($id -match '^[A-Za-z][A-Za-z0-9_\-]*\d' -and -not $screens.Contains($id.ToUpperInvariant())) {
                        $screens[$id.ToUpperInvariant()] = [pscustomobject]@{ Id = $id; Name = ([string]$dr.Cells[$t.ColumnOf['画面名']]).Trim(); Missing = $false }
                    }
                }
            }
        }
    }
    # 画面設計書のヘッダの画面 ID も、画面一覧と同じく全角・半角をそろえる
    foreach ($x in @($Design.Items.ToArray()) + @($Design.Events.ToArray())) {
        $sid = ([string]$x.Screen).Normalize($script:Nfkc).Trim()
        if ($sid -and -not $screens.Contains($sid.ToUpperInvariant())) { $screens[$sid.ToUpperInvariant()] = [pscustomobject]@{ Id = $sid; Name = ([string]$x.ScreenName).Trim(); Missing = $false } }
    }
    return $screens
}

function Find-ScreenTargets {
    #     遷移先の欄（画面 ID か画面名）の画面。Screens は Read-ScreenList の結果（一覧に無い画面 ID は Missing として足す）
    #     戻り値: @{ Screens = 画面の一覧（遷移しない・分からないときは空）; Missing = 一覧に無かった画面 ID; Unknown = 画面が分からない書き方（分かれば空） }
    param([string] $Text, $Screens)
    $targets = New-Object System.Collections.Generic.List[object]
    $missing = New-Object System.Collections.Generic.List[string]
    $result = [pscustomobject]@{ Screens = $targets; Missing = $missing; Unknown = '' }
    $next = ([string]$Text).Normalize($script:Nfkc).Trim()
    # 遷移しないことを表す書き方（-・なし・N/A など）
    if (-not $next -or $next -match '^(?i)(-|－|ー|―|‐|−|×|なし|無し|N/A)$') { return $result }
    foreach ($m in [regex]::Matches($next, '(?<![A-Za-z0-9])[A-Za-z][A-Za-z0-9_\-]*\d[A-Za-z0-9_\-]*')) {
        $id = $m.Value.ToUpperInvariant()
        if (-not $Screens.Contains($id)) {
            $missing.Add($m.Value)
            $Screens[$id] = [pscustomobject]@{ Id = $m.Value; Name = ''; Missing = $true }
        }
        if (-not $targets.Contains($Screens[$id])) { $targets.Add($Screens[$id]) }
    }
    if ($targets.Count -gt 0) { return $result }
    # 画面名だけを書いたとき（いちばん長く合う画面）
    $label = ConvertTo-Label $next
    $best = $null
    foreach ($s in $Screens.Values) {
        $n = ConvertTo-Label $s.Name
        if ($n -and $label.Contains($n) -and (-not $best -or $n.Length -gt (ConvertTo-Label $best.Name).Length)) { $best = $s }
    }
    if ($best) { $targets.Add($best) } else { $result.Unknown = $next }
    return $result
}

# 要件 ID を書く欄（画面概要などの「関連要件 | REQ-002」の見出し）と、要件 ID の形（REQ-002・FR-01・UC-1.2 など。英字と数字）
$script:RequirementFieldLabels = @('関連要件', '要件ID', '要件No', '要件番号', '対応要件', '関連要求', '要求ID', '要求No', '要求番号')
$script:RequirementIdRx = New-Object System.Text.RegularExpressions.Regex('(?<![A-Za-z0-9])[A-Za-z]+(?:[_\-][A-Za-z]+)*[_\-]?\d+(?:[_\-.]\d+)*(?![A-Za-z0-9])')

function Get-RequirementIds {
    #     設計書のシートの「関連要件」「要件ID」などの欄に書いた要件 ID（書いた順）。Grid は ConvertTo-DesignBooks のシート
    param($Grid)
    $ids = New-Object System.Collections.Generic.List[string]
    foreach ($label in $script:RequirementFieldLabels) {
        $value = Find-LabelValue $Grid (ConvertTo-Label $label)
        if (-not $value) { continue }
        foreach ($m in $script:RequirementIdRx.Matches($value.Normalize($script:Nfkc))) { if (-not $ids.Contains($m.Value)) { $ids.Add($m.Value) } }
    }
    return , $ids
}

function Get-IfDirection {
    #     IF の向き。「送受信区分」などに 受信／送信 があればそれ、無ければ「送信元」がこのシステム（システム名）なら送信
    param($Book)
    $system = $null; $from = $null; $kind = $null
    foreach ($sheet in $Book.Sheets.Values) {
        if (-not $system) { $system = Find-LabelValue $sheet 'システム名' }
        if (-not $from) { $from = Find-LabelValue $sheet '送信元' }
        if (-not $kind) {
            foreach ($l in @('送受信区分', '連携区分', '方向', '区分')) {
                $v = Find-LabelValue $sheet $l
                if ($v -match '受信|入力|取込') { $kind = '受信'; break }
                if ($v -match '送信|出力') { $kind = '送信'; break }
            }
        }
    }
    if ($kind) { return $kind }
    if ($from -and $system -and $from.Contains($system)) { return '送信' }
    if ($from -and $system) { return '受信' }
    return '送信'
}

# ---------------------------------------------------------------- 設計書を読むツールが読むファイル・シート


# ツールが書き出したブックの印（docProps/custom.xml のユーザー設定のプロパティの名前。値は書き出したツールのファイル名）
$script:OutputMarkerName = 'ExcelTools'
# 書き換える前のファイルを残したフォルダ（-BackupDir）に置く印のファイル
$script:BackupMarkerName = '書き換える前のファイル.txt'
# そのフォルダに置く、残したファイルの元の場所の記録（Restore-ExcelBackup.ps1 が読む）
$script:BackupRecordName = '元の場所.csv'
$script:BackupRecordHeader = '残したファイル,元の場所,ツール,残した日時,書き換えた後の中身,変えた後の名前'
# 差し込み欄（{{テーブルID}} など。New-DesignDocument.ps1 の雛形）
$script:PlaceholderPattern = '\{\{[^{}]*\}\}'

function Get-OutputToolName {
    #     Export-Workbook を呼んだツール（このモジュールと同じフォルダの .ps1）のファイル名。ツールから呼ばれていなければ $null
    #     （テストの入力のブックなど、ツールの出力でないブックには印を付けないため）
    foreach ($frame in @(Get-PSCallStack)) {
        $s = [string]$frame.ScriptName
        if (-not $s -or [System.IO.Path]::GetExtension($s) -ne '.ps1') { continue }
        if ([string]::Equals([System.IO.Path]::GetDirectoryName($s), $PSScriptRoot, [System.StringComparison]::OrdinalIgnoreCase)) { return [System.IO.Path]::GetFileName($s) }
    }
    return $null
}

function ConvertTo-OutputMarkerXml {
    #     ツールが書き出したブックに付ける印（docProps/custom.xml）の XML。Tool はツールのファイル名
    param([string] $Tool)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="2" name="{0}"><vt:lpwstr>{1}</vt:lpwstr></property></Properties>' -f $script:OutputMarkerName, (ConvertTo-XmlText $Tool))
}

function Get-OutputMarkerTool {
    #     ブックに付いている、ツールの出力の印（ツールのファイル名）。印が無ければ $null
    param($Package)
    $custom = Read-PartXml -Package $Package -PartName 'docProps/custom.xml'
    if ($null -eq $custom) { return $null }
    foreach ($p in $custom.SelectNodes("//*[local-name()='property']")) {
        if ($p.GetAttribute('name') -eq $script:OutputMarkerName) { return $p.InnerText.Trim() }
    }
    return $null
}

function Get-ToolOutputKind {
    #     ブック（xlsx / xlsm）が、ツールの書き出したものかを見分ける。ツールの出力なら、何の出力かの説明（違えば・読めなければ $null）:
    #       - Export-Workbook が印（docProps/custom.xml の ExcelTools）を付けたブック（整合性チェックなどの -OutXlsx）
    #       - Invoke-DesignReview.ps1 のレビュー結果（指摘一覧と観点消化状況のシート。印を付ける前に作ったもの）
    #       - Compare-Excel.ps1 -OutMarkedDir の写し（最後のシートが「差分一覧」で、1 行目が 場所・種類・変更・内容）
    param([string] $FilePath)
    if (@('.xlsx', '.xlsm', '.xltx', '.xltm') -notcontains [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()) { return $null }
    try { $pkg = Open-ZipPackage $FilePath } catch { return $null }
    try {
        $tool = Get-OutputMarkerTool $pkg
        if ($null -ne $tool) { return ('{0} の出力' -f $tool) }
        $sheets = (Get-WorkbookSheetParts $pkg).Sheets
        $names = @($sheets.Keys)
        if ($names -contains '指摘一覧' -and $names -contains '観点消化状況') { return 'Invoke-DesignReview.ps1 のレビュー結果' }
        if ($names.Count -gt 1 -and $names[-1] -match '^差分一覧( \(\d+\))?$') {
            $doc = Read-PartXml -Package $pkg -PartName $sheets[$names[-1]]
            $shared = $null
            $first = @{}
            foreach ($c in @($doc.SelectNodes("//*[local-name()='row'][@r='1']/*[local-name()='c']"))) {
                $text = ''
                $t = $c.GetAttribute('t')
                if ($t -eq 's') {
                    if ($null -eq $shared) {
                        $sst = Read-PartXml -Package $pkg -PartName 'xl/sharedStrings.xml'
                        $shared = @()
                        if ($sst) { $shared = @($sst.SelectNodes("//*[local-name()='si']") | ForEach-Object { $_.InnerText }) }
                    }
                    $i = 0
                    if ([int]::TryParse($c.InnerText, [ref]$i) -and $i -lt $shared.Count) { $text = $shared[$i] }
                }
                else { $text = $c.InnerText }
                $first[($c.GetAttribute('r') -replace '\d', '')] = $text.Trim()
            }
            if ($first['A'] -eq '場所' -and $first['B'] -eq '種類' -and $first['C'] -eq '変更' -and $first['D'] -eq '内容') { return 'Compare-Excel.ps1 の差分の印を付けた写し' }
        }
    }
    catch { }
    finally { $pkg.Zip.Dispose() }
    return $null
}

function Get-BackupFolderOf {
    #     ファイルが、前に書き換える前のファイルを残したフォルダ（印のファイルのあるフォルダ）の中にあれば、そのフォルダ（Root からの相対パス）。無ければ $null。
    #     Root 自体に印があるときは数えない（そのフォルダを指定したときは対象にする）。Cache は調べたフォルダを覚えておくハッシュテーブル
    param([string] $FilePath, [string] $Root, [hashtable] $Cache)
    $backup = $null
    $dir = [System.IO.Path]::GetDirectoryName($FilePath)
    while ($dir -and $dir.TrimEnd('\', '/').Length -gt $Root.Length -and $dir.StartsWith($Root, [System.StringComparison]::OrdinalIgnoreCase)) {
        if (-not $Cache.ContainsKey($dir)) { $Cache[$dir] = Test-Path -LiteralPath (Join-Path $dir $script:BackupMarkerName) }
        if ($Cache[$dir]) { $backup = $dir.Substring($Root.Length).Trim('\', '/') }
        $dir = [System.IO.Path]::GetDirectoryName($dir)
    }
    return $backup
}

function Save-BackupFile {
    #     書き換える前のファイル（Entry。Info・Root・Relative）を -BackupDir に残し、印のファイルを置く。Folders は Get-BackupFolderNames の戻り値。
    #     残せなければ例外にする（呼んだツールは、そのファイルを書き換えない）。
    #     戻り値: 前に残したファイルと名前が同じため番号を付けて残したときは、残したファイルの BackupDir からの相対パス（ほかは $null）
    param($Entry, [string] $BackupDir, [hashtable] $Folders, [string] $Tool)
    $dest = Join-Path $BackupDir $Entry.Relative
    if ($Folders.Count -gt 0) { $dest = Join-Path (Join-Path $BackupDir $Folders[$Entry.Root]) $Entry.Relative }
    try {
        $path = Get-BackupPath $dest
        New-Item -ItemType Directory -Force -Path (Split-Path $path -Parent) -ErrorAction Stop | Out-Null
        Copy-Item -LiteralPath $Entry.Info.FullName -Destination $path -Force -ErrorAction Stop
        Add-BackupRecord $BackupDir $path.Substring($BackupDir.Length).TrimStart('\', '/') $Entry.Info.FullName $Tool
    }
    catch { throw ('書き換える前のファイルを残せないため、書き換えていません: {0}（残す場所: {1}）' -f $_.Exception.Message, $dest) }
    # 設計書を読むツールが、残したファイルを設計書として読まないように、印のファイルを置く
    Add-BackupMarker $BackupDir $Tool
    if ($path -ne $dest) { return $path.Substring($BackupDir.Length).TrimStart('\', '/') }
}

function Add-BackupRecord {
    #     残したファイル（BackupDir からの相対パス）と元の場所を、記録の CSV に 1 行足す。
    #     残りの列「書き換えた後の中身」「変えた後の名前」は空けておき、書き換えが終わってから Complete-BackupRecord で足す
    #     （途中で止まった・失敗したときは空のまま残り、どのファイルがそうなったかが分かる）
    param([string] $BackupDir, [string] $Relative, [string] $FilePath, [string] $Tool)
    $record = Join-Path $BackupDir $script:BackupRecordName
    $values = @($Relative, $FilePath, $Tool, (Get-Date).ToString('yyyy/MM/dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture))
    $line = (@($values | ForEach-Object { '"{0}"' -f $_.Replace('"', '""') }) -join ',') + ','
    if (-not (Test-Path -LiteralPath $record)) { $line = $script:BackupRecordHeader + "`r`n" + $line }
    elseif (-not (Test-EndsWithNewLine $record)) { $line = "`r`n" + $line }
    [System.IO.File]::AppendAllText($record, $line, (New-Object System.Text.UTF8Encoding($true)))
}

function Complete-BackupRecord {
    #     Save-BackupFile で残したファイルを書き換え終わったら呼ぶ。書き換えた後の中身（Get-FileFingerprint）を、記録の最後の行に足す。
    #     ファイルの名前も変えたときは -Renamed を付けて、FilePath に変えた後のパスを渡す（Restore-ExcelBackup.ps1 が、今の場所と元の名前を知るため）
    param([string] $BackupDir, [string] $FilePath, [switch] $Renamed)
    $record = Join-Path $BackupDir $script:BackupRecordName
    try {
        if (Test-EndsWithNewLine $record) { return }
        $line = '"{0}"' -f (Get-FileFingerprint $FilePath)
        if ($Renamed) {
            $line += ',"{0}"' -f [System.IO.Path]::GetFileName($FilePath).Replace('"', '""')
            # 前の版のツールが作った記録には、この列が無い
            $all = [System.IO.File]::ReadAllText($record)
            $first = ($all -split "`r?`n", 2)[0]
            if ($first -notlike '*変えた後の名前*') { [System.IO.File]::WriteAllText($record, $script:BackupRecordHeader + $all.Substring($first.Length), (New-Object System.Text.UTF8Encoding($true))) }
        }
        [System.IO.File]::AppendAllText($record, $line + "`r`n", (New-Object System.Text.UTF8Encoding($true)))
    }
    catch { Write-Verbose ('書き換えた後の中身を記録できませんでした: {0}' -f $_.Exception.Message) }
}

function Test-EndsWithNewLine {
    param([string] $FilePath)
    $fs = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
    try {
        if ($fs.Length -eq 0) { return $true }
        [void]$fs.Seek(-1, [System.IO.SeekOrigin]::End)
        return ($fs.ReadByte() -eq 10)
    }
    finally { $fs.Dispose() }
}

function Get-FileFingerprint {
    #     ファイルの中身を表す文字列（書き換えたあとに、人が直したかを見分けるため）。Office のファイルは、シート・本文などのパーツだけから作る。
    #     SharePoint は、置かれたファイルのプロパティ（docProps・customXml とその参照）を書き足すことがあるので、そこは入れない。
    #     Exact を付けると（または Office のファイルでなければ）、ファイル全体のバイト列から作る
    param([string] $FilePath, [switch] $Exact)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $pkg = $null
        if (-not $Exact) { try { $pkg = Open-ZipPackage $FilePath } catch { $pkg = $null } }
        if ($null -eq $pkg) {
            $fs = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
            try { return 'file:' + [System.BitConverter]::ToString($sha.ComputeHash($fs)).Replace('-', '') } finally { $fs.Dispose() }
        }
        try {
            $lines = New-Object System.Collections.Generic.List[string]
            foreach ($e in $pkg.Zip.Entries) {
                $name = $e.FullName.Replace('\', '/').ToLowerInvariant()
                if ($name -match '^(\[content_types\]\.xml|_rels/.*|docprops/.*|customxml/.*|xl/_rels/workbook\.xml\.rels|word/_rels/document\.xml\.rels)$' -or $name.EndsWith('/')) { continue }
                $stream = $e.Open()
                try { $lines.Add($name + ':' + [System.BitConverter]::ToString($sha.ComputeHash($stream))) } finally { $stream.Dispose() }
            }
            $lines.Sort([System.StringComparer]::Ordinal)
            return 'parts:' + [System.BitConverter]::ToString($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes(($lines -join "`n")))).Replace('-', '')
        }
        finally { $pkg.Zip.Dispose() }
    }
    finally { $sha.Dispose() }
}

function Add-BackupMarker {
    #     書き換える前のファイルを残したフォルダ（-BackupDir）に印のファイルを置く（無ければ）。設計書を読むツールは、印のあるフォルダを読まない
    param([string] $BackupDir, [string] $Tool)
    $marker = Join-Path $BackupDir $script:BackupMarkerName
    if (Test-Path -LiteralPath $marker) { return }
    $text = "このフォルダには、{0} が書き換える前のファイルを残しています。`r`n設計書を読むツール（Test-DesignConsistency.ps1・Measure-DesignSize.ps1 など）は、このファイルのあるフォルダを読みません。`r`n書き換えるツール（Replace-Excel.ps1 など）も、このフォルダの中は書き換えません。`r`n" -f $Tool
    try {
        if (-not (Test-Path -LiteralPath $BackupDir)) { New-Item -ItemType Directory -Force -Path $BackupDir | Out-Null }
        [System.IO.File]::WriteAllText($marker, $text, (New-Object System.Text.UTF8Encoding($true)))
    }
    catch { Write-Verbose ("印のファイルを置けませんでした: {0}" -f $_.Exception.Message) }
}

function Get-PathNameVersion {
    #     ファイルの版数（Get-NameVersion）。ファイル名に無ければ、近いフォルダの名前の版数（v1.0\設計書.xlsx）。無ければ $null
    param([string] $FilePath)
    $v = Get-NameVersion ([System.IO.Path]::GetFileName($FilePath))
    $dir = [System.IO.Path]::GetDirectoryName($FilePath)
    while ($null -eq $v -and $dir) {
        $name = [System.IO.Path]::GetFileName($dir)
        if (-not $name) { break }
        $v = Get-NameVersion $name
        $dir = [System.IO.Path]::GetDirectoryName($dir)
    }
    return $v
}

function Select-DesignFiles {
    #     設計書を読むツール（Test-DesignConsistency・Measure-DesignSize・Export-DesignDiagram・Export-TableDdl・New-TestData・
    #     New-TestSpecDraft・New-GlossaryDraft・Invoke-DesignReview）が読むファイルを集める（Path のファイルと、フォルダの中のファイル）。
    #     次のファイルは読まない（Skipped に入れ、Write-DesignSkipWarning で種類ごとに知らせる）:
    #       - 古い版: 版数（_v1.0・Ver1.0・第1.0版。ファイル名に無ければフォルダ名）だけが違う同じ文書のうち、版数の小さいもの
    #         （同じなら更新日時の古いもの）。New-DocumentRegister.ps1 と同じく、版数を除いたパスが同じものを同じ文書とみなす
    #       - ツールの出力: ツールが書き出したブック（Get-ToolOutputKind）
    #       - 書き換える前のファイル: 指定したフォルダの下の、印のファイル（Add-BackupMarker）のあるフォルダの中（指定したフォルダ自体は読む）
    #       - 古い形式の Word 文書（.doc）: -IncludeWord のとき
    #     Exclude: 読まないファイル・フォルダ（そのツールの -OutXlsx など。知らせない）。Extensions: 読む拡張子（Search-Excel.ps1 と同じ）
    #     戻り値: @{ Paths = Search-Excel の -Path に渡すパス; Files = @(@{ Path; Name; Relative }); RelativeOf = パス → 指定したフォルダからの相対パス;
    #               Skipped = @(@{ Kind; Note }); Reported = 知らせたもの（種類|Note） }（ファイルは見つけた順）
    param([string[]] $Path, [switch] $NoRecurse, [string[]] $Exclude, [switch] $IncludeWord,
        [string[]] $Extensions = @('.xlsx', '.xlsm', '.xltx', '.xltm', '.xls', '.xlsb'))
    $exts = @($Extensions | ForEach-Object { $_.ToLowerInvariant() })
    if ($IncludeWord) { $exts += @('.docx', '.docm') }
    $excluded = @($Exclude | Where-Object { $_ } | ForEach-Object { [System.IO.Path]::GetFullPath($_).TrimEnd('\', '/') })
    $skipped = New-Object System.Collections.Generic.List[object]
    $entries = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $markerOf = @{}
    foreach ($p in $Path) {
        $items = @(Get-PathItem $p)
        if ($items.Count -eq 0) { Write-Warning "見つかりません: $p"; continue }
        foreach ($item in $items) {
            if ($item.PSIsContainer) {
                $root = $item.FullName.TrimEnd('\', '/')
                $found = @(Get-FolderFile $item.FullName -NoRecurse:$NoRecurse)
            }
            else {
                $root = [System.IO.Path]::GetDirectoryName($item.FullName)
                $found = @($item)
            }
            foreach ($f in $found) {
                $oldWord = $IncludeWord -and $f.Extension -eq '.doc'
                if ((-not $oldWord -and $exts -notcontains $f.Extension.ToLowerInvariant()) -or $f.Name.StartsWith('~$')) { continue }
                if (@($excluded | Where-Object { [string]::Equals($f.FullName, $_, [System.StringComparison]::OrdinalIgnoreCase) -or $f.FullName.StartsWith($_ + [System.IO.Path]::DirectorySeparatorChar, [System.StringComparison]::OrdinalIgnoreCase) }).Count -gt 0) { continue }
                if (-not $seen.Add($f.FullName)) { continue }
                $rel = $f.FullName
                if ($rel.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) { $rel = $rel.Substring($root.Length).TrimStart('\', '/') }
                # 書き換える前のファイルを残したフォルダ（指定したフォルダより下で、印のファイルのあるフォルダ）
                $backup = $null
                if ($item.PSIsContainer) { $backup = Get-BackupFolderOf $f.FullName $root $markerOf }
                if ($backup) { $skipped.Add([pscustomobject]@{ Kind = '書き換える前のファイル'; Note = $backup }); continue }
                if ($oldWord) { $skipped.Add([pscustomobject]@{ Kind = '古い形式の Word'; Note = $rel }); continue }
                $output = Get-ToolOutputKind $f.FullName
                if ($output) { $skipped.Add([pscustomobject]@{ Kind = 'ツールの出力'; Note = ('{0}（{1}）' -f $rel, $output) }); continue }
                $entries.Add([pscustomobject]@{ Path = $f.FullName; Name = $f.Name; Relative = $rel; Modified = $f.LastWriteTimeUtc; Key = (Get-VersionlessName $f.FullName); Version = (Get-PathNameVersion $f.FullName) })
            }
        }
    }
    # 同じ文書の古い版は読まない（版数の大きいもの、同じなら更新日時の新しいものを読む）
    $latestOf = @{}
    foreach ($g in @($entries | Group-InOrder Key)) {
        if ($g.Count -lt 2) { continue }
        $zero = New-Object System.Version(0, 0, 0, 0)
        $sorted = @($g.Group | Sort-Object @{ e = { if ($_.Version) { $_.Version } else { $zero } } }, Modified, Path)
        $latest = $sorted[$sorted.Count - 1]
        foreach ($e in $sorted) { if ($e -ne $latest) { $latestOf[$e.Path] = $latest } }
    }
    $files = New-Object System.Collections.Generic.List[object]
    $relativeOf = @{}
    foreach ($e in $entries) {
        if ($latestOf.ContainsKey($e.Path)) { $skipped.Add([pscustomobject]@{ Kind = '古い版'; Note = ('{0} → {1}' -f $e.Relative, $latestOf[$e.Path].Relative) }); continue }
        $files.Add([pscustomobject]@{ Path = $e.Path; Name = $e.Name; Relative = $e.Relative })
        $relativeOf[$e.Path] = $e.Relative
    }
    $reported = New-Object 'System.Collections.Generic.HashSet[string]'
    return [pscustomobject]@{ Paths = [string[]]@($files | ForEach-Object { $_.Path }); Files = $files; RelativeOf = $relativeOf; Skipped = $skipped; Reported = $reported }
}

function Test-PlaceholderId {
    #     ID の欄の値が、差し込み欄（{{テーブルID}} など）のままか（New-DesignDocument.ps1 の雛形のシート）
    param([string] $Text)
    return [regex]::IsMatch([string]$Text, $script:PlaceholderPattern)
}

function Select-DesignHits {
    #     Search-Excel.ps1 の結果（Hits）を、設計書として読むものだけにする。
    #       - Files（Select-DesignFiles の結果）があれば、ファイルの名前（File）を指定したフォルダからの相対パスにする（Search-Excel にはファイルを 1 つずつ渡すため）
    #       - 雛形のシートを除く。名前が ID で終わる見出し（画面ID・テーブルID など）の右の値が、差し込み欄（{{テーブルID}} など）のままのシート
    #         （New-DesignDocument.ps1 -TemplateSheet の雛形）。ほかのシートにも英数字の ID が無いブック（-Template の雛形のブック）は、ブックごと除く
    #     除いたものは Files.Skipped に足す。NoWarning を付けなければ、最後に Write-DesignSkipWarning で知らせる
    param($Hits, $Files, [switch] $NoWarning)
    $list = @($Hits)
    if ($Files) {
        foreach ($h in $list) { if ($Files.RelativeOf.ContainsKey($h.Path)) { $h.File = $Files.RelativeOf[$h.Path] } }
    }
    $cellRx = [regex]'^([A-Z]+)(\d+)$'
    # 見出しの右の値: 行の列の順で、見出しの次のセル
    $nextTo = { param([hashtable] $Cells, [int[]] $Cols, [int] $Index) (ConvertTo-Label $Cells[$Cols[$Index]]).ToUpperInvariant().EndsWith('ID') }
    # 差し込み欄のあるセルと、その行（ブック|シート|行 → 列 → 文字）。行のほかのセル（左の見出し）を集めて、見出しが ID で終わるかを見る
    $rows = @{}
    $found = New-Object System.Collections.Generic.List[object]
    foreach ($h in $list) {
        if ($h.Kind -ne '値' -or ([string]$h.Text).IndexOf('{{') -lt 0 -or -not (Test-PlaceholderId $h.Text)) { continue }
        $m = $cellRx.Match([string]$h.Cell)
        if (-not $m.Success) { continue }
        $key = '{0}|{1}|{2}' -f $h.Path, $h.Sheet, $m.Groups[2].Value
        $rows[$key] = @{}
        $found.Add([pscustomobject]@{ Key = $key; Col = (Get-ColumnIndex $m.Groups[1].Value); Hit = $h })
    }
    if ($found.Count -eq 0) {
        if (-not $NoWarning) { Write-DesignSkipWarning $Files }
        return , $list
    }
    foreach ($h in $list) {
        if ($h.Kind -ne '値') { continue }
        $m = $cellRx.Match([string]$h.Cell)
        if (-not $m.Success) { continue }
        $key = '{0}|{1}|{2}' -f $h.Path, $h.Sheet, $m.Groups[2].Value
        if ($rows.ContainsKey($key)) { $rows[$key][(Get-ColumnIndex $m.Groups[1].Value)] = [string]$h.Text }
    }
    # 雛形のシート（ブック|シート → 知らせる文）と、雛形のシートのあるブック（見つけた順）
    $templates = [ordered]@{}
    $books = [ordered]@{}
    foreach ($v in $found) {
        $sheetKey = '{0}|{1}' -f $v.Hit.Path, $v.Hit.Sheet
        if ($templates.Contains($sheetKey)) { continue }
        $cells = $rows[$v.Key]
        $cols = [int[]]@($cells.Keys)
        [Array]::Sort($cols)
        $i = [Array]::IndexOf($cols, $v.Col)
        if ($i -lt 1 -or -not (& $nextTo $cells $cols ($i - 1))) { continue }
        $what = '{0} が {1}' -f $cells[$cols[$i - 1]].Trim(), $v.Hit.Text.Trim()
        $templates[$sheetKey] = '{0} {1}（{2}）' -f $v.Hit.File, $v.Hit.Sheet, $what
        if (-not $books.Contains($v.Hit.Path)) { $books[$v.Hit.Path] = '{0}（ブックのすべてのシート。{1}）' -f $v.Hit.File, $what }
    }
    # 雛形のブック: 雛形のシートのほかに、ID で終わる見出しの右に英数字の ID（SCR001・T_ORDER など）を書いたシートの無いブック
    $wholeBooks = @{}
    if ($books.Count -gt 0) {
        $other = @{}
        foreach ($h in $list) {
            if ($h.Kind -ne '値' -or -not $books.Contains($h.Path) -or $templates.Contains(('{0}|{1}' -f $h.Path, $h.Sheet))) { continue }
            $m = $cellRx.Match([string]$h.Cell)
            if (-not $m.Success) { continue }
            if (-not $other.ContainsKey($h.Path)) { $other[$h.Path] = @{} }
            $key = '{0}|{1}' -f $h.Sheet, $m.Groups[2].Value
            if (-not $other[$h.Path].ContainsKey($key)) { $other[$h.Path][$key] = @{} }
            $other[$h.Path][$key][(Get-ColumnIndex $m.Groups[1].Value)] = [string]$h.Text
        }
        foreach ($p in @($books.Keys)) {
            $real = $false
            if ($other.ContainsKey($p)) {
                foreach ($cells in $other[$p].Values) {
                    $cols = [int[]]@($cells.Keys)
                    [Array]::Sort($cols)
                    for ($i = 0; $i -lt $cols.Count - 1 -and -not $real; $i++) {
                        if ((& $nextTo $cells $cols $i) -and $cells[$cols[$i + 1]].Normalize($script:Nfkc).Trim() -match '^[A-Za-z0-9][A-Za-z0-9_.\-]*$') { $real = $true }
                    }
                    if ($real) { break }
                }
            }
            if (-not $real) { $wholeBooks[$p] = $true }
        }
    }
    # 知らせる（同じものは 1 回だけ。Invoke-DesignReview.ps1 は同じ設計書を何度か読む）
    if ($Files) {
        $notes = New-Object System.Collections.Generic.List[string]
        foreach ($p in $books.Keys) {
            if ($wholeBooks.ContainsKey($p)) { $notes.Add($books[$p]); continue }
            foreach ($k in $templates.Keys) { if ($k.StartsWith($p + '|')) { $notes.Add($templates[$k]) } }
        }
        foreach ($note in $notes) {
            if (-not $Files.Reported.Contains('雛形|' + $note) -and @($Files.Skipped | Where-Object { $_.Note -eq $note }).Count -eq 0) {
                $Files.Skipped.Add([pscustomobject]@{ Kind = '雛形'; Note = $note })
            }
        }
    }
    if ($templates.Count -gt 0) { $list = @($list | Where-Object { -not $wholeBooks.ContainsKey($_.Path) -and -not $templates.Contains(('{0}|{1}' -f $_.Path, $_.Sheet)) }) }
    if (-not $NoWarning) { Write-DesignSkipWarning $Files }
    return , $list
}

function Write-DesignSkipWarning {
    #     Select-DesignFiles・Select-DesignHits で読まなかったファイル・シートを、種類ごとに 1 回ずつ知らせる（知らせたものは Skipped から除く）
    param($Files)
    if (-not $Files -or $Files.Skipped.Count -eq 0) { return }
    foreach ($g in @($Files.Skipped | Group-InOrder Kind)) {
        $notes = New-Object System.Collections.Generic.List[string]
        foreach ($s in $g.Group) { if (-not $notes.Contains($s.Note)) { $notes.Add($s.Note) } }
        $shown = @($notes | Select-Object -First 3) -join '・'
        if ($notes.Count -gt 3) { $shown += ' ほか {0} 件' -f ($notes.Count - 3) }
        switch ($g.Name) {
            '古い版' { Write-Warning ('古い版 {0} 件は読みませんでした（{1}。版数の大きいファイルだけを読みます）' -f $g.Count, $shown) }
            'ツールの出力' { Write-Warning ('ツールが書き出したファイル {0} 件は、設計書ではないので読みませんでした（{1}。下書きを直して設計書にしたものなど、読ませるときは、Excel の［ファイル］→［情報］→［プロパティ］→［詳細プロパティ］の［ユーザー設定］で「{2}」を削除してください）' -f $g.Count, $shown, $script:OutputMarkerName) }
            '書き換える前のファイル' { Write-Warning ('書き換える前のファイルを残したフォルダの {0} 件は読みませんでした（{1}。印のファイル「{2}」のあるフォルダ）' -f $g.Count, $shown, $script:BackupMarkerName) }
            '古い形式の Word' { Write-Warning ('古い形式（.doc）は扱えないため、読んでいない文書が {0} 件あります（{1}。{2}）' -f $g.Count, $shown, (Get-OldFormatHint '.docx')) }
            '雛形' { Write-Warning ('雛形（差し込み欄のまま）のシート・ブック {0} 件は読みませんでした（{1}）' -f $g.Count, $shown) }
        }
    }
    foreach ($s in $Files.Skipped) { [void]$Files.Reported.Add($s.Kind + '|' + $s.Note) }
    $Files.Skipped.Clear()
}

# ---------------------------------------------------------------- テーブル定義書を読む（Export-TableDdl・New-TestData）


function Read-TableHeaderCandidates {
    #     テーブル定義書の見出しの候補の CSV（tools\ddl\テーブル定義書の見出し.csv）を読む。物理名・データ型の行が無ければ例外
    #     戻り値: 項目 → ConvertTo-Label 済みの候補の配列（CSV に無い項目は空の配列）
    param([string] $FilePath)
    $candidates = @{}
    foreach ($r in (Read-CsvFile $FilePath @('項目', '見出し') 'テーブル定義書の見出し')) {
        $field = ([string]$r.'項目').Trim()
        if (-not $field) { continue }
        $candidates[$field] = @(([string]$r.'見出し') -split '\|' | ForEach-Object { ConvertTo-Label $_ } | Where-Object { $_ })
    }
    foreach ($f in @('物理名', 'データ型')) {
        if (-not $candidates.ContainsKey($f) -or $candidates[$f].Count -eq 0) { throw "テーブル定義書の見出しに「$f」の行がありません: $FilePath" }
    }
    foreach ($f in @('テーブルID', 'テーブル名', '論理名', '桁数', '小数', '主キー', '必須', 'NULL許可', 'デフォルト', '外部キー', '備考', 'インデックス名', 'インデックスのカラム', 'ユニーク')) {
        if (-not $candidates.ContainsKey($f)) { $candidates[$f] = @() }
    }
    return $candidates
}

function Test-MarkedValue {
    #     設計書の必須・PK・ユニークなどの列に、○・Y・1・要 などの印があるか（値の全体で比べる。空白は見ない）
    #     テーブル定義書（Read-TableDesign）と、設計書どうしの属性の比較（Test-DesignConsistency）で同じに読むため
    param([string] $Text)
    $t = ([string]$Text).Normalize($script:Nfkc).ToUpperInvariant() -replace '\s', ''
    return $t -match '^(○|◯|〇|●|✓|✔|Y|YES|TRUE|1|必須|NOTNULL|有|あり|要|PK|UK)$'
}

function Test-BlankValue {
    #     設計書のデフォルト（既定値）などの列の値が、空か「-」「なし」などの値が無いことを表す書き方か
    param([string] $Text)
    $t = ([string]$Text).Normalize($script:Nfkc).Trim()
    return (-not $t) -or $t -match '^(-|－|ー|―|‐|×|なし|N/A)$'
}

function Read-TableDesign {
    #     テーブル定義書のカラム定義（物理名とデータ型の見出しがそろった表）とインデックス定義を、シートごとに読む（Books は ConvertTo-DesignBooks の結果。パスの順に読む）。
    #       Candidates: 見出しの候補（Read-TableHeaderCandidates）
    #       OnFinding: 使わなかった表・カラム（テーブル ID が無い・差し込み欄（{{テーブルID}}）のまま・ほかのシートと同じテーブル・同じシートの 2 つ目からの表・同じカラム）を知らせるスクリプトブロック（引数: 文、場所）
    #     戻り値: @{ Id; Name; File; Sheet; Place; Columns; Indexes } の一覧。場所（Place）は @{ File; Path; Sheet; Cell }
    #       Columns: @{ Name; Logical; BaseType; Length; Scale; PkOrder（主キーの順。主キーでなければ $null）; NotNull; Default; FkTable; FkColumn; Note（備考）; Place; SqlType（空） }
    #       Indexes: @{ Name; Columns; Unique; Place }（インデックス名が空の行は、上の行のインデックスのカラムの続き）
    param($Books, [hashtable] $Candidates, [scriptblock] $OnFinding)
    $nfkc = $script:Nfkc
    $newPlace = { param($Book, [string] $Sheet, [int] $Row, [int] $Col) [pscustomobject]@{ File = $Book.File; Path = $Book.Path; Sheet = $Sheet; Cell = ('{0}{1}' -f (ConvertTo-ColumnName $Col), $Row) } }
    $finding = { param([string] $Message, $Place) if ($OnFinding) { & $OnFinding $Message $Place } }
    # 候補のうち、行の見出しにある最初のもの
    $first = { param($Labels, [string[]] $Names) foreach ($n in $Names) { if ($Labels -contains $n) { return $n } }; return $null }
    # シートのヘッダの値（候補のうち最初に見つかった見出しの右）
    $sheetValue = { param($Grid, [string[]] $Names) foreach ($n in $Names) { $c = Find-LabelCell $Grid $n; if ($c -and $c.Value) { return $c } }; return $null }
    $cell = { param($Row, $ColumnOf, [string] $Label) if (-not $Label -or -not $ColumnOf.ContainsKey($Label)) { return '' }; return [string]$Row.Cells[$ColumnOf[$Label]] }

    $tables = New-Object System.Collections.Generic.List[object]
    $tableById = @{}
    $bookPaths = [string[]]@($Books.Keys)
    [Array]::Sort($bookPaths, [StringComparer]::Ordinal)
    foreach ($bookPath in $bookPaths) {
        $book = $Books[$bookPath]
        foreach ($sheetName in $book.Sheets.Keys) {
            $grid = $book.Sheets[$sheetName]
            # カラム定義の見出し行（物理名とデータ型の見出しがそろっている行）
            $physLabel = $null; $typeLabel = $null
            foreach ($row in $grid.Rows) {
                $labels = @($grid.Labels[$row].Values)
                $p = & $first $labels $Candidates['物理名']
                $t = & $first $labels $Candidates['データ型']
                if ($p -and $t -and $p -ne $t) { $physLabel = $p; $typeLabel = $t; break }
            }
            if (-not $physLabel) { continue }
            # 1 シートに 1 テーブルとして、カラムのある最初の表を使う（「■」の行のあとの表は、テーブルが決まってから使わないことを知らせる）
            $colTables = @(foreach ($found in (Find-DesignTables $grid @($physLabel, $typeLabel) $physLabel)) { if ($found.Rows.Count -gt 0) { $found } })
            if ($colTables.Count -eq 0) { continue }
            $colTable = $colTables[0]
            $cof = $colTable.ColumnOf
            $label = @{}
            foreach ($f in @('論理名', '桁数', '小数', '主キー', '必須', 'NULL許可', 'デフォルト', '外部キー', '備考')) { $label[$f] = & $first @($cof.Keys) $Candidates[$f] }

            $idCell = & $sheetValue $grid $Candidates['テーブルID']
            $headerPlace = & $newPlace $book $sheetName $colTable.HeaderRow $cof[$physLabel]
            if ($idCell) { $tableId = $idCell.Value; $place = & $newPlace $book $sheetName $idCell.Row $idCell.Col }
            elseif ($sheetName -match '^[A-Za-z][A-Za-z0-9_$#]*$') { $tableId = $sheetName; $place = $headerPlace }
            else { & $finding ('テーブル ID（{0}）が見つからないため、このシートの表は使いません' -f ($Candidates['テーブルID'] -join '・')) $headerPlace; continue }
            $tableId = $tableId.Normalize($nfkc).Trim()
            # テーブル ID が差し込み欄（{{テーブルID}}）のままのシートは、New-DesignDocument.ps1 -TemplateSheet の雛形なので使わない
            if (Test-PlaceholderId $tableId) { & $finding ('テーブル ID が差し込み欄（{0}）のままなので、雛形のシートとみなして使いません' -f $tableId) $place; continue }
            $key = $tableId.ToUpperInvariant()
            if ($tableById.ContainsKey($key)) {
                $firstPlace = $tableById[$key].Place
                & $finding ('テーブル {0} はほかのシートでも定義されているため、こちらは使いません（{1} {2}!{3}）' -f $tableId, $firstPlace.File, $firstPlace.Sheet, $firstPlace.Cell) $place
                continue
            }
            foreach ($other in @($colTables | Select-Object -Skip 1)) {
                & $finding ('1 つのシートにカラム定義の表が 2 つ以上あるため、この表は使いません（テーブル {0} には最初の表を使います）' -f $tableId) (& $newPlace $book $sheetName $other.HeaderRow $other.ColumnOf[$physLabel])
            }
            $nameCell = & $sheetValue $grid $Candidates['テーブル名']
            $tableName = ''
            if ($nameCell) { $tableName = $nameCell.Value }

            $cols = New-Object System.Collections.Generic.List[object]
            $colNames = @{}
            $pkSeq = 0
            foreach ($dr in $colTable.Rows) {
                $phys = (& $cell $dr $cof $physLabel).Normalize($nfkc).Trim()
                $cellPlace = & $newPlace $book $sheetName $dr.Row $cof[$physLabel]
                if ($colNames.ContainsKey($phys.ToUpperInvariant())) { & $finding ('{0} のカラム {1} が 2 回定義されています' -f $tableId, $phys) $cellPlace; continue }
                $colNames[$phys.ToUpperInvariant()] = $true
                # データ型（「VARCHAR(100)」のように型に桁数を書いた形も読む）
                $typeText = (& $cell $dr $cof $typeLabel).Normalize($nfkc).Trim()
                $n = ''; $s = ''
                $m = [regex]::Match($typeText, '^(.+?)\s*\(\s*(\d+)\s*(?:,\s*(\d+)\s*)?\)$')
                if ($m.Success) { $typeText = $m.Groups[1].Value; $n = $m.Groups[2].Value; $s = $m.Groups[3].Value }
                $lenText = (& $cell $dr $cof $label['桁数']).Normalize($nfkc).Trim()
                $lm = [regex]::Match($lenText, '^(\d+)(?:\s*[,.]\s*(\d+))?$')
                if ($lm.Success) { $n = $lm.Groups[1].Value; if ($lm.Groups[2].Success) { $s = $lm.Groups[2].Value } }
                $scaleText = (& $cell $dr $cof $label['小数']).Normalize($nfkc).Trim()
                if ($scaleText -match '^\d+$') { $s = $scaleText }
                # 主キー（数字なら主キーの順番、印なら上から順）
                $pkText = (& $cell $dr $cof $label['主キー']).Normalize($nfkc).Trim()
                $pkOrder = $null
                if ($pkText -match '^\d+$' -and [int]$pkText -gt 0) { $pkOrder = [int]$pkText }
                elseif (Test-MarkedValue $pkText) { $pkSeq++; $pkOrder = 1000 + $pkSeq }
                $notNull = $false
                if ($label['必須']) { $notNull = Test-MarkedValue (& $cell $dr $cof $label['必須']) }
                elseif ($label['NULL許可']) {
                    # NULL許可の列: 可・許可・○ などは NULL 可。不可・×・NOT NULL と空は NOT NULL（値の全体で比べ、「不可」を「可」としない）
                    $nullText = (& $cell $dr $cof $label['NULL許可']).Normalize($nfkc).ToUpperInvariant() -replace '\s', ''
                    $notNull = -not ($nullText -match '^(可|許可)$' -or ((Test-MarkedValue $nullText) -and $nullText -notmatch '^(NOTNULL|必須)$'))
                }
                if ($null -ne $pkOrder) { $notNull = $true }
                $default = (& $cell $dr $cof $label['デフォルト']).Trim()
                if (Test-BlankValue $default) { $default = '' }
                $fkTable = ''; $fkColumn = ''
                $fm = [regex]::Match((& $cell $dr $cof $label['外部キー']).Normalize($nfkc), '([A-Za-z_][A-Za-z0-9_$#]*)\s*\.\s*([A-Za-z_][A-Za-z0-9_$#]*)')
                if ($fm.Success) { $fkTable = $fm.Groups[1].Value; $fkColumn = $fm.Groups[2].Value }
                $cols.Add([pscustomobject]@{
                        Name = $phys; Logical = (& $cell $dr $cof $label['論理名']).Trim(); BaseType = $typeText; Length = $n; Scale = $s
                        PkOrder = $pkOrder; NotNull = $notNull; Default = $default; FkTable = $fkTable; FkColumn = $fkColumn; Note = (& $cell $dr $cof $label['備考']).Trim()
                        Place = $cellPlace; SqlType = ''
                    })
            }

            # インデックス定義
            $indexes = New-Object System.Collections.Generic.List[object]
            $ixName = $null; $ixCols = $null
            foreach ($row in $grid.Rows) {
                $labels = @($grid.Labels[$row].Values)
                $a = & $first $labels $Candidates['インデックス名']
                $b = & $first $labels $Candidates['インデックスのカラム']
                if ($a -and $b) { $ixName = $a; $ixCols = $b; break }
            }
            if ($ixName) {
                # インデックス名かカラムのある行を読む（1 行に 1 カラムずつ書き、インデックス名を縦に結合した表では、2 行目からインデックス名が空）。
                # 表の見つけ方は同じなので、インデックス名の列で読んだ表とカラムの列で読んだ表は同じ順に並ぶ
                $nameTables = Find-DesignTables $grid @($ixName, $ixCols) $ixName
                $ixTables = Find-DesignTables $grid @($ixName, $ixCols) $ixCols
                for ($ti = 0; $ti -lt $ixTables.Count; $ti++) {
                    $it = $ixTables[$ti]
                    $rowOf = @{}
                    foreach ($dr in $it.Rows) { $rowOf[$dr.Row] = $dr }
                    foreach ($dr in $nameTables[$ti].Rows) { $rowOf[$dr.Row] = $dr }
                    $rowNumbers = [int[]]@($rowOf.Keys)
                    [Array]::Sort($rowNumbers)
                    $uniqueLabel = & $first @($it.ColumnOf.Keys) $Candidates['ユニーク']
                    $prev = $null
                    foreach ($rn in $rowNumbers) {
                        $dr = $rowOf[$rn]
                        $name = (& $cell $dr $it.ColumnOf $ixName).Normalize($nfkc).Trim()
                        # インデックス名が空の行は、同じ表の上の行のインデックスにカラムを足す（上に無ければ使わない）
                        if (-not $name -and -not $prev) { continue }
                        $list = New-Object System.Collections.Generic.List[string]
                        if (-not $name) { $list.AddRange([string[]]$prev.Columns) }
                        # カラムの区切りは「,」「、」・空白・セル内の改行（↵）
                        $names = @(((& $cell $dr $it.ColumnOf $ixCols).Normalize($nfkc) -split '[,、\s↵]+') | Where-Object { $_ })
                        # 「ORDER_DATE DESC」のような並び順は前のカラムに付ける
                        foreach ($nm in $names) {
                            if ($nm -match '^(?i:ASC|DESC)$' -and $list.Count -gt 0) { $list[$list.Count - 1] = '{0} {1}' -f $list[$list.Count - 1], $nm.ToUpperInvariant() } else { $list.Add($nm) }
                        }
                        if (-not $name) { $prev.Columns = $list.ToArray(); continue }
                        $prev = [pscustomobject]@{
                            Name = $name; Columns = $list.ToArray()
                            Unique = (Test-MarkedValue (& $cell $dr $it.ColumnOf $uniqueLabel)); Place = (& $newPlace $book $sheetName $dr.Row $it.ColumnOf[$ixName])
                        }
                        $indexes.Add($prev)
                    }
                }
            }

            $t = [pscustomobject]@{ Id = $tableId; Name = $tableName; File = $book.File; Sheet = $sheetName; Place = $place; Columns = $cols; Indexes = $indexes }
            $tableById[$key] = $t
            $tables.Add($t)
        }
    }
    return , $tables
}

# ---------------------------------------------------------------- ソースコードを読む（Measure-CodeSize・Test-CodeTrace）


# 言語ごとのコメントの書き方（行コメント・ブロックコメントの開始と終了）と、文字列の囲み（Quote。中の /* や // や # はコメントにしない）
$script:SourceLanguages = @(
    @{ Name = 'C 系'; Ext = @('.c', '.h', '.cpp', '.hpp', '.cc', '.cs', '.java', '.js', '.jsx', '.ts', '.tsx', '.go', '.kt', '.kts', '.swift', '.scala', '.groovy', '.dart', '.rs', '.css', '.scss', '.less'); Line = @('//'); Block = @('/*', '*/'); Quote = @('"', "'", '`') }
    @{ Name = 'PHP'; Ext = @('.php'); Line = @('//', '#'); Block = @('/*', '*/'); Quote = @('"', "'") }
    @{ Name = 'SQL'; Ext = @('.sql', '.pls', '.pks', '.pkb'); Line = @('--'); Block = @('/*', '*/'); Quote = @("'", '"') }
    @{ Name = 'VB'; Ext = @('.vb', '.vbs', '.bas', '.cls', '.frm'); Line = @("'", 'REM '); Block = $null; Quote = @('"') }
    @{ Name = 'Python'; Ext = @('.py'); Line = @('#'); Block = $null; Quote = @('"', "'") }
    @{ Name = 'Ruby'; Ext = @('.rb'); Line = @('#'); Block = @('=begin', '=end'); Quote = @('"', "'") }
    @{ Name = 'シェル'; Ext = @('.sh', '.bash', '.pl'); Line = @('#'); Block = $null; Quote = @('"', "'") }
    @{ Name = 'PowerShell'; Ext = @('.ps1', '.psm1', '.psd1'); Line = @('#'); Block = @('<#', '#>'); Quote = @('"', "'") }
    # HTML・XML の文の ' や " は囲みではない（Don't など）
    @{ Name = 'HTML・XML'; Ext = @('.html', '.htm', '.xml', '.xhtml', '.jsp', '.aspx', '.vue', '.cshtml'); Line = @(); Block = @('<!--', '-->') }
    @{ Name = 'COBOL'; Ext = @('.cob', '.cbl', '.cpy'); Line = @(); Block = $null; Cobol = $true }
)
$script:SourceLanguageOf = @{}
foreach ($l in $script:SourceLanguages) { foreach ($e in $l.Ext) { $script:SourceLanguageOf[$e] = $l } }

function Get-SourceLanguage {
    #     拡張子（.java など）の言語（Name・Ext・Line（行コメント）・Block（ブロックコメントの開始と終了）・Quote（文字列の囲み）・Cobol）。ソースの拡張子でなければ $null
    param([string] $Extension)
    $key = ([string]$Extension).ToLowerInvariant()
    if ($script:SourceLanguageOf.ContainsKey($key)) { return $script:SourceLanguageOf[$key] }
    return $null
}

# ソースのフォルダのうち、既定で数えない・見ないもの（バージョン管理・ライブラリ・ビルドの出力・IDE の設定）。
# Measure-CodeSize.ps1 と Test-CodeTrace.ps1 の -Exclude の既定（同じソースのフォルダから同じファイルを読むよう、ここで 1 つに決める）
$script:SourceExcludeFolders = @('.git', '.svn', 'node_modules', 'bin', 'obj', 'target', 'build', 'dist', 'out', 'vendor', '.vs', '.idea')

function Get-SourceExcludeFolders {
    #     既定で数えない・見ないソースのフォルダの名前（Measure-CodeSize.ps1・Test-CodeTrace.ps1 の -Exclude の既定）
    return , ([string[]]$script:SourceExcludeFolders)
}

function Get-ExcludedSourceFolder {
    #     ソースの相対パス（scr001/OrderController.java など）のフォルダのうち、Exclude の名前のもの（大文字小文字を区別しない）。
    #     戻り値: そのフォルダまでの相対パス（vendor・web/node_modules など。いちばん上のもの）。無ければ $null
    param([string] $Relative, [string[]] $Exclude)
    $segments = @(([string]$Relative) -split '[\\/]')
    for ($i = 0; $i -lt $segments.Count - 1; $i++) {
        if ($Exclude -contains $segments[$i]) { return ($segments[0..$i] -join '/') }
    }
    return $null
}

function Format-ExcludedSourceFolders {
    #     除いたフォルダ（相対パス → ソースのファイルの数）を「out（1 ファイル）・vendor（2 ファイル）」の形にする（名前の順）
    param($Folders)
    $names = [string[]]@($Folders.Keys)
    [Array]::Sort($names, [StringComparer]::OrdinalIgnoreCase)
    return (@($names | ForEach-Object { '{0}（{1} ファイル）' -f $_, $Folders[$_] }) -join '・')
}

function Measure-SourceLines {
    #     1 ファイルの行を、空行・コメント・ステップ（コメント以外の行）に分ける。
    #     文字列（言語の Quote で囲んだもの）と行コメントの中の /* などはブロックコメントの始まりにせず、1 行の中のブロックコメントはすべて見る（閉じなければ次の行もコメント）
    #     CodeText なら、すべての行を左から見て、行の後ろのコメントと行の中のブロックコメントを除いた文字も作る（遅くなるので、要るときだけ）
    #     固定形式の COBOL は、1〜6 桁目（一連番号）と 73 桁目から（識別領域）を見ない（7 桁目が標識、8〜72 桁目がステップの文字）
    #     戻り値: @{ Lines; Blank; Comment; Steps; Code = ステップの行（前後の空白を除いた文字）の一覧;
    #               CodeLines = ステップの行の @{ No（行番号）; Text; CodeText（CodeText のときだけ） } の一覧 }
    param([string] $FilePath, $Language, [switch] $CodeText)
    $text = Read-TextFile $FilePath
    # 最後の改行の後ろは行にしない。空のファイルは 0 行
    $lines = @()
    if ($text) {
        $lines = $text -split "\r\n|\n|\r"
        if ($lines[$lines.Count - 1] -eq '') { $lines = $lines[0..($lines.Count - 2)] }
    }
    $blank = 0; $comment = 0
    $code = New-Object System.Collections.Generic.List[string]
    $codeLines = New-Object System.Collections.Generic.List[object]
    $lineMarks = @($Language.Line)
    # ブロックコメントか文字列の囲みのある言語: 行コメント（REM など英字のものは単語の始まりだけ）・ブロックコメントの始まり・
    # 文字列（\ の後ろの文字は囲みの終わりにしない。閉じなければ行の終わりまで）を探す
    $open = $null; $close = $null; $markRx = $null
    if ($Language.Block -or $Language.Quote) {
        $alts = New-Object System.Collections.Generic.List[string]
        if ($lineMarks.Count -gt 0) { $alts.Add(('(?<line>(?i:{0}))' -f ((@($lineMarks | ForEach-Object { if ($_ -match '^\w') { '(?<!\w)' + [regex]::Escape($_) } else { [regex]::Escape($_) } })) -join '|'))) }
        if ($Language.Block) {
            $open = $Language.Block[0]; $close = $Language.Block[1]
            $alts.Add(('(?<open>{0})' -f [regex]::Escape($open)))
        }
        foreach ($q in $Language.Quote) { $alts.Add(('{0}(?:[^{0}\\]|\\.)*{0}?' -f [regex]::Escape($q))) }
        $markRx = New-Object System.Text.RegularExpressions.Regex(($alts.ToArray() -join '|'))
    }
    $keep = [bool]$CodeText
    $inBlock = $false
    $no = 0
    foreach ($raw in $lines) {
        $no++
        if ($Language.Cobol) {
            # 固定形式の COBOL: 7 桁目が * か / ならコメント。空行の判定と比べる文字は 8〜72 桁目だけ（一連番号だけの行は空行。番号を振り直しても変えた行にしない）
            $area = ''
            if ($raw.Length -gt 7) { $area = $raw.Substring(7, [math]::Min(65, $raw.Length - 7)).Trim() }
            if ($raw.Length -ge 7 -and ($raw[6] -eq '*' -or $raw[6] -eq '/')) { $comment++ }
            elseif (-not $area) { $blank++ }
            else {
                $code.Add($area)
                if ($keep) { $codeLines.Add([pscustomobject]@{ No = $no; Text = $area; CodeText = $area }) } else { $codeLines.Add([pscustomobject]@{ No = $no; Text = $area }) }
            }
            continue
        }
        $t = $raw.Trim()
        if (-not $t) { $blank++; continue }
        $isCode = $false
        $outside = $null
        if ($markRx -and ($keep -or $inBlock -or ($open -and $t.IndexOf($open, [System.StringComparison]::Ordinal) -ge 0))) {
            # 左から順に、ブロックコメントの中なら終わりを、外なら行コメント・ブロックコメントの始まり・文字列を探す。コメントの外の文字（文字列も）があればステップ。
            # CodeText なら、コメントの外の文字をつなぐ（コメントは空白 1 つにする）
            if ($keep) { $outside = New-Object System.Text.StringBuilder }
            $i = 0
            while ($i -lt $t.Length) {
                if ($inBlock) {
                    $end = $t.IndexOf($close, $i, [System.StringComparison]::Ordinal)
                    if ($end -lt 0) { break }
                    $inBlock = $false
                    $i = $end + $close.Length
                    continue
                }
                $m = $markRx.Match($t, $i)
                $stop = $t.Length
                if ($m.Success) { $stop = $m.Index }
                if ($stop -gt $i) {
                    if ($keep) { [void]$outside.Append($t, $i, $stop - $i) }
                    if (-not $isCode -and $t.Substring($i, $stop - $i).Trim()) { $isCode = $true }
                }
                if (-not $m.Success -or $m.Groups['line'].Success) { break }
                if ($m.Groups['open'].Success) { $inBlock = $true; if ($keep) { [void]$outside.Append(' ') } }
                else { $isCode = $true; if ($keep) { [void]$outside.Append($m.Value) } }
                $i = $m.Index + $m.Length
            }
        }
        else {
            # 行コメントで始まらなければステップ（行の後ろのコメントは数えない）
            $isCode = $true
            foreach ($mark in $lineMarks) { if ($t.StartsWith($mark, [System.StringComparison]::OrdinalIgnoreCase)) { $isCode = $false; break } }
        }
        if (-not $isCode) { $comment++; continue }
        $code.Add($t)
        if (-not $keep) { $codeLines.Add([pscustomobject]@{ No = $no; Text = $t }); continue }
        $kept = $t
        if ($null -ne $outside) { $kept = $outside.ToString().Trim() }
        $codeLines.Add([pscustomobject]@{ No = $no; Text = $t; CodeText = $kept })
    }
    return [pscustomobject]@{ Lines = $lines.Count; Blank = $blank; Comment = $comment; Steps = $code.Count; Code = $code; CodeLines = $codeLines }
}

# ---------------------------------------------------------------- 表を見出しの候補で読む（テスト仕様書・障害管理表など）


function ConvertTo-Hours {
    #     工数の文字（1.5・1.5h・1時間30分・1:30・90分）を時間にする（読めなければ $null）。
    #     時刻・経過時間の書式のセルは Search-Excel が「07:30:00」「31:15」の形で返すので、秒も読む
    param([string] $Text)
    $t = ([string]$Text).Normalize($script:Nfkc).Trim() -replace '[,\s]', ''
    if (-not $t) { return $null }
    $invariant = [System.Globalization.CultureInfo]::InvariantCulture
    $m = [regex]::Match($t, '^(\d+):(\d{1,2})(?::(\d{1,2}))?$')
    if ($m.Success) {
        $h = [double]$m.Groups[1].Value + [double]$m.Groups[2].Value / 60
        if ($m.Groups[3].Success) { $h += [double]$m.Groups[3].Value / 3600 }
        return $h
    }
    $m = [regex]::Match($t, '^(?:(\d+(?:\.\d+)?)時間)?(?:(\d+(?:\.\d+)?)分)?$')
    if ($m.Success -and ($m.Groups[1].Success -or $m.Groups[2].Success)) {
        $h = 0.0
        if ($m.Groups[1].Success) { $h += [double]::Parse($m.Groups[1].Value, $invariant) }
        if ($m.Groups[2].Success) { $h += [double]::Parse($m.Groups[2].Value, $invariant) / 60 }
        return $h
    }
    $t = $t -replace '(?i)(h|hr|hrs|時間)$', ''
    $n = 0.0
    if ([double]::TryParse($t, [System.Globalization.NumberStyles]::Float, $invariant, [ref]$n)) { return $n }
    return $null
}

# 合計・小計の行の値（ConvertTo-Label 済みの値の全体で比べる。「設計」は違う）
$script:TotalLabelPattern = '^(総?合計|小計|総計|計|(sub|grand)?total)$'

# 工数実績のファイル名のうち、担当の名前でない部分（年月・日付と、工数実績・日報などのことば）。前から順に除く
$script:FileOwnerNoise = @(
    '(令和|平成)\s*(元|\d{1,2})\s*年度?(\s*\d{1,2}\s*月(\s*\d{1,2}\s*日)?)?(度|分)?',
    '(?<!\d)\d{4}\s*年度?(\s*\d{1,2}\s*月(\s*\d{1,2}\s*日)?)?(度|分)?',
    '(?<!\d)\d{4}\s*[/\-._]\s*\d{1,2}(\s*[/\-._]\s*\d{1,2})?(?!\d)',
    '(?<!\d)(19|20)\d{2}(0[1-9]|1[0-2])((0[1-9]|[12]\d|3[01]))?(?!\d)',
    '(?<!\d)(19|20)\d{2}(?!\d)',
    '(?<!\d)\d{1,2}\s*月(\s*\d{1,2}\s*日)?(度|分)?',
    '工数(実績|管理|報告|入力|集計)?(表|書)?',
    '作業(実績|日報|報告|記録|時間)(表|書)?',
    '(勤務|稼働)(実績)?表?',
    '日報|週報|月報|実績表?|報告書|タイムシート|(?i:time\s*sheet|copy)|コピー')

function Get-FileNameOwner {
    #     担当の列が無い工数実績の、ファイル名の担当（人ごとの日報・工数表。Read-EffortLog）。
    #     年月・日付（2026年10月・令和8年10月・2026-10・202610・20261001・10月度 など）と、工数実績・工数・日報・実績・勤務表などのことば、
    #     区切り（_・-・空白・括弧など）を除いた残りにする（工数実績_佐藤_202610.xlsx・日報(佐藤)2026年10月分.xlsx は 佐藤）。
    #     Owners（WBS の担当）のうち、名前（Get-OwnerKey）が残りに含まれる人が 1 人なら、WBS の書き方にする。残りが無ければファイル名（拡張子を除く）
    param([string] $File, [string[]] $Owners)
    $name = [System.IO.Path]::GetFileNameWithoutExtension((Get-LeafName $File))
    $t = $name.Replace('㋿', '令和').Replace('㍻', '平成').Normalize($script:Nfkc)
    foreach ($p in $script:FileOwnerNoise) { $t = [regex]::Replace($t, $p, ' ') }
    $rest = (@($t -split '[\s_\-~～.,、。・()\[\]{}【】「」『』〔〕<>]+' | Where-Object { $_ }) -join ' ')
    if (-not $rest) { return $name }
    # 名前は区切りの「・」も除いて比べる（ジョン・スミス）
    $restKey = (Get-OwnerKey $rest) -replace '・', ''
    $found = @{}   # 名前 → 書き方
    foreach ($o in $Owners) { $k = (Get-OwnerKey $o) -replace '・', ''; if ($k -and $restKey.Contains($k) -and -not $found.ContainsKey($k)) { $found[$k] = $o } }
    # ほかの名前の一部の名前（山田 太郎 の 山田）は除く
    $keys = @($found.Keys | Where-Object { $k = $_; @($found.Keys | Where-Object { $_.Length -gt $k.Length -and $_.Contains($k) }).Count -eq 0 })
    if ($keys.Count -eq 1) { return $found[$keys[0]] }
    return $rest
}

function Test-SameOwner {
    #     工数実績の担当（Name）が、タスクの担当（Owner。「山田、佐藤」のように複数でもよい）のだれかと同じ人か（Read-EffortLog・Measure-Effort.ps1）。
    #     Get-OwnerKey で比べ、名字だけと氏名（山田・山田 太郎）も同じ人とみなす。どちらかが空なら $false
    param([string] $Name, [string] $Owner)
    $key = Get-OwnerKey $Name
    if (-not $key) { return $false }
    foreach ($o in @(([string]$Owner) -split '[、,，/／;；・]')) {
        $k = Get-OwnerKey $o
        if ($k -and ($k -eq $key -or $k.StartsWith($key) -or $key.StartsWith($k))) { return $true }
    }
    return $false
}

function Read-EffortLog {
    #     工数実績の表（1 行が日付・担当・WBS 番号かタスク・工数）を読む（Measure-Effort.ps1・New-WeeklyReport.ps1）。
    #     その表が無いブック・CSV は、日付を列に並べた工数表（Read-EffortMatrix）として読む（1 つのファイルを両方の形では読まない）
    #       Headers: 見出しの候補の CSV。Tasks: Measure-Progress.ps1 のタスク（WBS 番号、無ければタスク名で対応付ける）
    #       WBS 番号は番号の部分で比べる（「ＷＢＳ１．１」「No.1.1」「1.1 画面設計」「1-1」は 1.1）。同じ番号のタスクが複数あれば
    #       （シートごとに番号を振り直した WBS など）タスク名で選び、決まらなければ対応付けずに警告する。
    #       数のセル（Excel は 1.10 と入れると 1.1 にする）と CSV の WBS 番号 1.1 は、WBS に 1.10 もあればどちらか分からないので、
    #       タスク名、次に担当（Test-SameOwner）の同じタスクで選び、決まらなければ対応付けずに警告する（WBS に 1.1 が無ければ 1.10）
    #       工数は時間で読む（見出しに「人日」があれば HoursPerDay を掛ける）。AsOf より後の日付の行と、合計・小計の行は数えない
    #       日付・担当が空の行は同じ表の上の行のもの。担当の列が無い表は、シート名（表が複数のブック。10月 など月の名前のシートは除く）か、
    #       ファイル名から年月・工数実績などのことばを除いた名前（Get-FileNameOwner。WBS の担当がファイル名にあればその人）を担当にし、
    #       読み取り結果の読んだ項目に書く
    #     戻り値: @{ Entries = @(@{ Date; Owner; WbsNo; TaskName; Hours; Task（Tasks の位置。対応しなければ -1）; Place }); Unreadable; Future }
    param($Inputs, [string] $Headers, $Tasks, [datetime] $AsOf, [double] $HoursPerDay = 8, $Skip, [string] $Exclude, [switch] $NoRecurse, [switch] $NoExcel, $ReadLog)
    # WBS 番号の比べる形（番号の前の WBS・No.・# と、番号の後ろのタスク名などを除く。番号で始まらなければ全体）
    $wbsKey = {
        param([string] $Text)
        $t = ([string]$Text).Normalize($script:Nfkc).Trim()
        $m = [regex]::Match($t, '^(?:(?:WBS|No|#)[\s.:#\-_]*)*((?>\d+(?:[.\-_]\d+)*))(?![0-9A-Za-z])', 'IgnoreCase')
        if ($m.Success) { $t = $m.Groups[1].Value }
        return ($t -replace '[\-_]', '.').TrimEnd('.')
    }
    $byWbs = @{}   # WBS 番号 → タスクの位置の一覧（同じ番号のタスクが複数あれば、すべて）
    $byName = @{}
    $list = @($Tasks)
    for ($i = 0; $i -lt $list.Count; $i++) {
        $no = & $wbsKey $list[$i].WbsNo
        if ($no) {
            if (-not $byWbs.ContainsKey($no)) { $byWbs[$no] = New-Object System.Collections.Generic.List[int] }
            $byWbs[$no].Add($i)
        }
        $k = ConvertTo-NameKey $list[$i].Task
        if ($byName.ContainsKey($k)) { $byName[$k] = -1 } else { $byName[$k] = $i }   # 同じ名前のタスクが複数あれば名前では対応付けない
    }
    # 数のセルの 1.1 が指すかもしれない番号（小数点が 1 つで、後ろが 0 の WBS 番号。1.1 → 1.10・1.100、2 → 2.0）
    $zeroNos = @{}
    foreach ($no in @($byWbs.Keys)) {
        if ($no -notmatch '^\d+\.\d*0$') { continue }
        $short = $no.TrimEnd('0').TrimEnd('.')
        if (-not $zeroNos.ContainsKey($short)) { $zeroNos[$short] = New-Object System.Collections.Generic.List[string] }
        $zeroNos[$short].Add($no)
    }
    # WBS の担当（「山田、佐藤」は 1 人ずつも）。担当の列が無い表のファイル名と比べる
    $ownerNames = New-Object System.Collections.Generic.List[string]
    foreach ($t in $list) {
        $o = ([string]$t.Owner).Trim()
        if (-not $o) { continue }
        foreach ($n in @(@($o) + @($o -split '[、,，/／;；・]'))) { $n = $n.Trim(); if ($n -and -not $ownerNames.Contains($n)) { $ownerNames.Add($n) } }
    }
    $fileOwners = @{}   # ファイルのパス → ファイル名の担当
    $derived = @{}      # ファイル|シート → 読み取り結果に書く担当（ファイル名・シート名から決めたもの）
    $fields = @('日付', '担当', 'WBS番号', 'タスク', '工数')
    $candidates = Read-HeaderCandidates $Headers $fields
    # OnNoTable のスクリプトブロックは Read-HeaderRecords の中で呼ぶので、この関数の変数は名前の重ならない $matrixArgs で渡す
    $matrixArgs = @{ Candidates = $candidates; AsOf = $AsOf; What = '工数実績'; ReadLog = $ReadLog }
    $records = Read-HeaderRecords -Inputs $Inputs -Candidates $candidates -Fields $fields -Need @('工数', @('WBS番号', 'タスク')) `
        -Key @('工数') -What '工数実績' -Skip $Skip -Exclude $Exclude -NoRecurse:$NoRecurse -NoExcel:$NoExcel -ReadLog $ReadLog `
        -OnNoTable { param($Book) Read-EffortMatrix -Book $Book @matrixArgs }
    $monthSheets = @{}  # 月の名前のシート（10月・2026年10月）。人ごとのブックを月でシートに分けたものなので、担当にしない
    foreach ($rec in $records) { $name = [string]$rec.Sheet; if (-not $monthSheets.ContainsKey($name)) { $monthSheets[$name] = [bool]($name -and (Get-YearMonth $name -Whole)) } }
    $entries = New-Object System.Collections.Generic.List[object]
    $unreadable = 0; $future = 0
    $ambiguous = New-Object System.Collections.Generic.List[string]; $ambiguousRows = 0
    $zeroAmbiguous = New-Object System.Collections.Generic.List[string]; $zeroRows = 0
    $last = @{}   # 表ごとの前の行の日付・担当（結合したセルや、同じ日の 2 行目以降の空欄を埋める）
    foreach ($rec in $records) {
        $v = $rec.Values
        # 合計・小計の行（日付・担当・WBS 番号・タスクの欄が「合計」「小計」「計」「Total」など。「設計」は違う）は数えない
        $isTotal = $false
        foreach ($f in @('日付', '担当', 'WBS番号', 'タスク')) { if ((ConvertTo-Label $v[$f]) -match $script:TotalLabelPattern) { $isTotal = $true; break } }
        if ($isTotal) { continue }
        $hours = ConvertTo-Hours $v['工数']
        if ($null -eq $hours) { $unreadable++; continue }
        if ($rec.Labels['工数'] -match '人日') { $hours = $hours * $HoursPerDay }
        $table = '{0}|{1}' -f $rec.Path, $rec.Sheet
        if (-not $last.ContainsKey($table)) { $last[$table] = @{ Date = $null; Owner = '' } }
        $date = ConvertTo-DateValue $v['日付'] $AsOf
        if ($date) { $last[$table].Date = $date } elseif (-not ([string]$v['日付']).Trim()) { $date = $last[$table].Date }
        if ($date -and $date -gt $AsOf) { $future++; continue }
        $owner = ([string]$v['担当']).Trim()
        if ($owner) { $last[$table].Owner = $owner }
        elseif ($rec.Labels['担当']) { $owner = $last[$table].Owner }
        elseif ($rec.SheetCount -gt 1 -and -not $monthSheets[[string]$rec.Sheet]) {
            $owner = $rec.Sheet
            $derived['{0}|{1}' -f $rec.File, $rec.Sheet] = 'シート名から「{0}」' -f $owner
        }
        else {
            if (-not $fileOwners.ContainsKey($rec.Path)) { $fileOwners[$rec.Path] = Get-FileNameOwner $rec.File $ownerNames.ToArray() }
            $owner = $fileOwners[$rec.Path]
            $derived['{0}|{1}' -f $rec.File, $rec.Sheet] = 'ファイル名から「{0}」' -f $owner
        }
        $wbsNo = & $wbsKey $v['WBS番号']
        $taskName = ([string]$v['タスク']).Trim()
        $task = -1
        $found = New-Object System.Collections.Generic.List[int]
        if ($wbsNo -and $byWbs.ContainsKey($wbsNo)) { $found.AddRange($byWbs[$wbsNo]) }
        # 数のセル（CSV は文字か数か分からない）の 1.1 は、WBS の 1.10 かもしれない
        $zero = $false
        if ($wbsNo -and $zeroNos.ContainsKey($wbsNo)) {
            $zero = $true
            if ($null -ne $rec.Numbers) {
                $col = $rec.Columns['WBS番号']
                $numberCols = $rec.Numbers[$rec.Row]
                $zero = [bool]($col -and $numberCols -and $numberCols.ContainsKey($col))
            }
            if ($zero) { foreach ($no in $zeroNos[$wbsNo]) { $found.AddRange($byWbs[$no]) } }
        }
        if ($found.Count -eq 1) { $task = $found[0] }
        elseif ($found.Count -gt 1) {
            # 同じ番号のタスクが複数あれば、タスク名の同じものを選ぶ。1.1 と 1.10 は、次に担当の同じものを選ぶ。決まらなければ、どれかに決めつけない
            $nameKey = ConvertTo-NameKey $taskName
            $same = @($found | Where-Object { $taskName -and (ConvertTo-NameKey $list[$_].Task) -eq $nameKey })
            if ($same.Count -ne 1 -and $zero) { $same = @($found | Where-Object { Test-SameOwner $owner $list[$_].Owner }) }
            if ($same.Count -eq 1) { $task = $same[0] }
            elseif ($zero) {
                $zeroRows++
                $nos = (@($wbsNo) + $zeroNos[$wbsNo].ToArray()) -join '/'
                if (-not $zeroAmbiguous.Contains($nos)) { $zeroAmbiguous.Add($nos) }
            }
            else {
                $ambiguousRows++
                if (-not $ambiguous.Contains($wbsNo)) { $ambiguous.Add($wbsNo) }
            }
        }
        elseif ($taskName -and $byName.ContainsKey((ConvertTo-NameKey $taskName))) { $task = $byName[(ConvertTo-NameKey $taskName)] }
        $cell = '{0} 行目' -f $rec.Row
        if ($rec.Sheet) { $cell = '{0}{1}' -f (ConvertTo-ColumnName $rec.Column), $rec.Row }
        $entries.Add([pscustomobject]@{
                Date = $date; Owner = $owner; WbsNo = $wbsNo; TaskName = $taskName; Hours = $hours; Task = $task
                Place = [pscustomobject]@{ File = $rec.File; Path = $rec.Path; Sheet = $rec.Sheet; Cell = $cell }
            })
    }
    if ($ambiguous.Count -gt 0) {
        Write-Warning ('同じ WBS 番号のタスクが複数あり、タスク名でも決まらない工数 {0} 行は、WBS のタスクに対応付けていません（WBS 番号 {1}{2}）' -f $ambiguousRows, (@($ambiguous | Select-Object -First 5) -join '・'), $(if ($ambiguous.Count -gt 5) { ' ほか' } else { '' }))
    }
    if ($zeroAmbiguous.Count -gt 0) {
        Write-Warning ('WBS 番号が数のセル（または CSV）で 1.1 か 1.10 か分からず、タスク名・担当でも決まらない工数 {0} 行は、WBS のタスクに対応付けていません（WBS 番号 {1}{2}）。WBS 番号の列を文字列の書式にして入れ直すか、タスク名も書いてください' -f $zeroRows, (@($zeroAmbiguous | Select-Object -First 5) -join '・'), $(if ($zeroAmbiguous.Count -gt 5) { ' ほか' } else { '' }))
    }
    # 担当の列が無い表は、ファイル名・シート名から決めた担当を、読み取り結果の読んだ項目に書く
    if ($null -ne $ReadLog) {
        foreach ($l in $ReadLog) {
            $note = $derived['{0}|{1}' -f $l.File, $l.Sheet]
            if ($l.What -ne '工数実績' -or -not $note -or @($l.Found | Where-Object { $_ -match '^担当' }).Count -gt 0) { continue }
            $l.Found = @(@($l.Found | Where-Object { $_ -match '^日付' }) + @('担当（{0}）' -f $note) + @($l.Found | Where-Object { $_ -notmatch '^日付' }))
            $l.Missing = @($l.Missing | Where-Object { $_ -ne '担当' })
        }
    }
    return [pscustomobject]@{ Entries = $entries; Unreadable = $unreadable; Future = $future }
}

function Get-YearMonth {
    #     工数表の上のセル・シート名・ファイル名の年月（2026年10月・令和8年10月・2026/10・2026-10・202610・10月・10月度）を読む。
    #     日付（2026/10/01）は 1 日のものだけを年月とみなす（年月の書式の日付のセル。作成日などの日付と取り違えないため）
    #       Whole: 文字の全体（後ろの「度」「分」「工数」「実績」「表」は除く）が年月のときだけ読む（月の名前のシート（10月度・10月実績）か）
    #     戻り値: @{ Year（無ければ 0）; Month }。無ければ $null
    param([string] $Text, [switch] $Whole)
    $t = ([string]$Text).Replace('㋿', '令和').Replace('㍻', '平成').Normalize($script:Nfkc).Trim()
    if (-not $t) { return $null }
    foreach ($p in @(
            '(?<!\d)(?<y>\d{4})\s*年\s*(?<m>\d{1,2})\s*月(?!\s*\d{1,2}\s*日)',
            '(?<era>令和|平成)\s*(?<y>元|\d{1,2})\s*年\s*(?<m>\d{1,2})\s*月(?!\s*\d{1,2}\s*日)',
            '(?<![\d/\-.])(?<y>\d{4})\s*[/\-.]\s*(?<m>\d{1,2})(?![\d/\-.])',
            '(?<!\d)(?<y>(?:19|20)\d{2})(?<m>0[1-9]|1[0-2])(?!\d)',
            '^(?<y>\d{4})/(?<m>\d{1,2})/0?1$',
            '(?<![\d/\-.年])(?<m>\d{1,2})\s*月(?!\s*\d{1,2}\s*日)')) {
        $m = [regex]::Match($t, $p)
        if (-not $m.Success) { continue }
        if ($Whole -and ($m.Index -ne 0 -or ($t.Substring($m.Length) -replace '\s', '') -notmatch '^(度|分)?(工数)?(実績)?(表)?$')) { continue }
        $year = 0
        if ($m.Groups['y'].Success) {
            if ($m.Groups['y'].Value -eq '元') { $year = 1 } else { $year = [int]$m.Groups['y'].Value }
            if ($m.Groups['era'].Success) { $year += @{ '令和' = 2018; '平成' = 1988 }[$m.Groups['era'].Value] }
            if ($year -lt 1900 -or $year -gt 2100) { continue }
        }
        $month = [int]$m.Groups['m'].Value
        if ($month -ge 1 -and $month -le 12) { return [pscustomobject]@{ Year = $year; Month = $month } }
    }
    return $null
}

function ConvertFrom-DateHeader {
    #     工数表の日付の見出し（2026/10/01・2026年10月1日・10/1・10/1(水)・10月1日・1・1日・1(水)）を読む。後ろの曜日は読み飛ばす。
    #     日付のセルは、表示形式（m/d・d・m/d(aaa)・d"日" など）によらず、Search-Excel が 2026/10/01 の形で返す
    #     戻り値: @{ Year（無ければ 0）; Month（無ければ 0）; Day }。日付の見出しでなければ $null
    param([string] $Text)
    $t = ([string]$Text).Replace('↵', ' ').Normalize($script:Nfkc).Trim()
    # 曜日は括弧の中か、空白・改行の後ろのもの（「10月」の「月」は曜日にしない）
    $weekday = '(?:[月火水木金土日](?:曜日?)?|(?i:(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*\.?))'
    $t = $t -replace ('(?:\s*\(\s*{0}\s*\)|\s+{0})$' -f $weekday), ''
    $year = 0; $month = 0
    $m = [regex]::Match($t, '^(\d{4})\s*[/\-.年]\s*(\d{1,2})\s*[/\-.月]\s*(\d{1,2})\s*日?$')
    if ($m.Success) { $year = [int]$m.Groups[1].Value; $month = [int]$m.Groups[2].Value; $day = [int]$m.Groups[3].Value }
    else {
        $m = [regex]::Match($t, '^(?:(\d{1,2})\s*[/月]\s*)?(\d{1,2})\s*日?$')
        if (-not $m.Success) { return $null }
        if ($m.Groups[1].Success) { $month = [int]$m.Groups[1].Value; if ($month -lt 1) { return $null } }
        $day = [int]$m.Groups[2].Value
    }
    if ($month -gt 12 -or ($year -gt 0 -and $month -lt 1) -or $day -lt 1 -or $day -gt 31) { return $null }
    return [pscustomobject]@{ Year = $year; Month = $month; Day = $day }
}

function Read-EffortMatrix {
    #     日付を列に並べた工数表（行がタスク、列が日付のマトリクス）を読む（Read-EffortLog。工数実績の表が無いブック・CSV）。
    #       見出しの行: WBS 番号かタスクの見出しの右に、日付の見出し（ConvertFrom-DateHeader）が 5 つ以上、日付の順に 7 日以内の間で並ぶ行。
    #       日付はすぐ上・下の行でもよい（日付と曜日の 2 行の見出しなど）。開始・終了・期限・進捗の見出しもある行（日付を並べたガントチャートの WBS）は見出しの行にしない
    #       日だけの見出し（1・2・…）の月は、見出しの行の見出しでも日付でもないセル（左上・日付の上の「2026年10月」など）と表の上のセル（近い順）、
    #       シート名、ファイル名の順に探す（Get-YearMonth）。
    #       年の無いもの（10/1・10月）は、そこで見つかった年、無ければ AsOf の前後半年の年（ConvertTo-DateValue と同じ）。日が左の列より小さければ次の月
    #       日付の列でない列（合計・週計など）と、合計・小計の行、予定・計画の行（予定と実績を 2 行に書く表）は読まない。
    #       実績の行の WBS 番号・タスク・担当が空なら、上の予定の行のもの。工数として読めないセル（休・-・×）と 0 は飛ばす（読めない行として数えない）
    #       見出しの行か表の上に「(人日)」「単位: 人日」があれば、工数の見出しを「…人日」にする（Read-EffortLog が HoursPerDay を掛ける）
    #       SheetCount: 表のあるシートの数。月の名前のシート（10月・2026年10月）は担当ではないので数えない（Read-EffortLog がファイル名を担当にする）
    #     Book: ConvertTo-DesignBooks の 1 ブック。Candidates: 項目 → 見出しの候補（Read-HeaderCandidates）。ReadLog: 読み取り結果を足す
    #     戻り値: Read-HeaderRecords と同じ形の行（工数のセルごと。Values の日付は yyyy/MM/dd、Row・Column は工数のセル）の一覧。表が無ければ $null
    param($Book, [hashtable] $Candidates, [datetime] $AsOf, [string] $What, $ReadLog)
    if (-not $Book) { return $null }
    $fields = @('日付', '担当', 'WBS番号', 'タスク', '工数')
    $invariant = [System.Globalization.CultureInfo]::InvariantCulture
    $plain = @{}
    foreach ($f in @('WBS番号', 'タスク', '担当')) { $plain[$f] = @(foreach ($n in $Candidates[$f]) { $n.TrimEnd('.') }) }
    $newDate = {
        param([int] $y, [int] $m, [int] $d)
        if ($y -lt 1900 -or $y -gt 2100 -or $m -lt 1 -or $m -gt 12 -or $d -lt 1 -or $d -gt [DateTime]::DaysInMonth($y, $m)) { return $null }
        return New-Object DateTime $y, $m, $d
    }
    # 日付の見出しを日付にする（Context: 年月。日だけの見出しは左の列の月、無ければ Context の月）。その月に無い日（2/30）の列は除く
    $resolve = {
        param($Tokens, $Context)
        $dates = New-Object System.Collections.Generic.List[object]
        $prev = $null
        foreach ($tk in $Tokens) {
            $d = $null
            if ($tk.Year -gt 0) { $d = & $newDate $tk.Year $tk.Month $tk.Day }
            elseif ($tk.Month -gt 0) {
                $y = 0
                if ($prev) { $y = $prev.Year; if ($tk.Month -lt $prev.Month) { $y++ } }
                elseif ($Context -and $Context.Year -gt 0) { $y = $Context.Year; if ($tk.Month - $Context.Month -gt 6) { $y-- } elseif ($Context.Month - $tk.Month -gt 6) { $y++ } }
                if ($y -gt 0) { $d = & $newDate $y $tk.Month $tk.Day } else { $d = ConvertTo-DateValue ('{0}/{1}' -f $tk.Month, $tk.Day) $AsOf }
            }
            elseif ($prev) {
                $base = New-Object DateTime $prev.Year, $prev.Month, 1
                if ($tk.Day -le $prev.Day) { $base = $base.AddMonths(1) }
                $d = & $newDate $base.Year $base.Month $tk.Day
            }
            elseif ($Context) {
                if ($Context.Year -gt 0) { $d = & $newDate $Context.Year $Context.Month $tk.Day } else { $d = ConvertTo-DateValue ('{0}/{1}' -f $Context.Month, $tk.Day) $AsOf }
            }
            else { return [pscustomobject]@{ Dates = $dates; NoMonth = $true } }
            if ($d) { $dates.Add([pscustomobject]@{ Col = $tk.Col; Date = $d }); $prev = $d }
        }
        return [pscustomobject]@{ Dates = $dates; NoMonth = $false }
    }
    # 日付が 5 つ以上、左から日付の順に 7 日以内の間で並ぶか（土日を除いた日・週の初めの日も）
    $valid = {
        param($Dates)
        if ($Dates.Count -lt 5) { return $false }
        for ($i = 1; $i -lt $Dates.Count; $i++) {
            $gap = ($Dates[$i].Date - $Dates[$i - 1].Date).TotalDays
            if ($gap -lt 1 -or $gap -gt 7) { return $false }
        }
        return $true
    }

    # 行の、列 After より右の日付の見出し
    $dateTokens = {
        param($Grid, [int] $Row, [int] $After)
        $list = New-Object System.Collections.Generic.List[object]
        if (-not $Grid.Cells.ContainsKey($Row)) { return , $list }
        foreach ($c in $Grid.Cols[$Row]) {
            if ($c -le $After) { continue }
            $tk = ConvertFrom-DateHeader $Grid.Cells[$Row][$c]
            if ($tk) { $list.Add([pscustomobject]@{ Col = $c; Year = $tk.Year; Month = $tk.Month; Day = $tk.Day }) }
        }
        return , $list
    }

    # 見出しの行を探す（シートに表が複数あれば、それぞれ次の見出しの行の前まで）
    $tables = New-Object System.Collections.Generic.List[object]
    foreach ($sheetName in $Book.Sheets.Keys) {
        $grid = $Book.Sheets[$sheetName]
        $above = 0   # 表の上のセルは、前の表の見出しの行より下から探す
        foreach ($row in $grid.Rows) {
            $labels = $grid.Labels[$row]
            # WBS 番号・タスク・担当の見出しの列（Read-HeaderRecords と同じく、候補の前のものから。後ろの「.」は除いて比べる）
            $colOf = @{}
            foreach ($c in $grid.Cols[$row]) { $p = $labels[$c].TrimEnd('.'); if (-not $colOf.ContainsKey($p)) { $colOf[$p] = $c } }
            $cols = @{}; $map = @{}
            foreach ($f in @('WBS番号', 'タスク', '担当')) {
                foreach ($n in $plain[$f]) { if ($colOf.ContainsKey($n)) { $cols[$f] = $colOf[$n]; $map[$f] = $labels[$colOf[$n]]; break } }
            }
            $keyCol = 0
            foreach ($f in @('WBS番号', 'タスク')) { if ($cols.ContainsKey($f) -and $cols[$f] -gt $keyCol) { $keyCol = $cols[$f] } }
            if ($keyCol -eq 0) { continue }
            # 日付は見出しの行か、すぐ上・下の行（日付と曜日の 2 行の見出しなど。WBS 番号・タスクの列が空か見出しと同じ行）
            $dateRow = $row
            $tokens = & $dateTokens $grid $row $keyCol
            if ($tokens.Count -lt 5) {
                foreach ($adj in @(($row - 1), ($row + 1))) {
                    if (-not $grid.Cells.ContainsKey($adj)) { continue }
                    $blank = $true
                    foreach ($f in @('WBS番号', 'タスク')) {
                        if (-not $cols.ContainsKey($f)) { continue }
                        $l = $grid.Labels[$adj][$cols[$f]]
                        if ($l -and $l -ne $map[$f]) { $blank = $false }
                    }
                    if (-not $blank) { continue }
                    $tokens = & $dateTokens $grid $adj $keyCol
                    if ($tokens.Count -ge 5) { $dateRow = $adj; break }
                }
            }
            if ($tokens.Count -lt 5) { continue }
            $firstCol = $tokens[0].Col
            $gantt = $false
            foreach ($r in @($row, $dateRow)) { foreach ($c in $grid.Cols[$r]) { if ($c -lt $firstCol -and $grid.Labels[$r][$c] -match '開始|終了|期限|進捗') { $gantt = $true } } }
            if ($gantt) { continue }
            # 日だけの見出しは、月が分からなくても AsOf の月として並びを確かめる（月は表ごとに後で探す）
            if (-not (& $valid (& $resolve $tokens ([pscustomobject]@{ Year = $AsOf.Year; Month = $AsOf.Month })).Dates)) { continue }
            if ($cols.ContainsKey('担当') -and $cols['担当'] -gt $firstCol) { $cols.Remove('担当'); $map.Remove('担当') }
            $top = [math]::Min($row, $dateRow); $bottom = [math]::Max($row, $dateRow)
            # 2 行の見出しのそれぞれの行を見出しの行としたとき（縦に結合した見出し・日付と同じ日付を曜日の書式で書いた行など）は、下の行のものにする
            $from = $above
            if ($tables.Count -gt 0) {
                $prevTable = $tables[$tables.Count - 1]
                if ($prevTable.Sheet -eq $sheetName -and $prevTable.Bottom -ge $top - 1) { $from = $prevTable.Above; $tables.RemoveAt($tables.Count - 1) }
            }
            $tables.Add([pscustomobject]@{ Sheet = $sheetName; Grid = $grid; Row = $row; DateRow = $dateRow; Top = $top; Bottom = $bottom; Above = $from; Cols = $cols; Map = $map; Tokens = $tokens; FirstCol = $firstCol })
            $above = $bottom
        }
    }
    if ($tables.Count -eq 0) { return $null }

    $sheetCount = @($tables | ForEach-Object { $_.Sheet } | Select-Object -Unique | Where-Object { $null -eq (Get-YearMonth $_ -Whole) }).Count
    $records = New-Object System.Collections.Generic.List[object]
    $handled = $false
    for ($ti = 0; $ti -lt $tables.Count; $ti++) {
        $t = $tables[$ti]
        $grid = $t.Grid
        # 年月・単位を探すセル: 見出しの行（2 行なら両方）の、見出しでも日付でもないセル（日付より左のものから。左上の「2026年10月」、
        # 日付の上の「10月」、右の「合計(人日)」など）と、表の上のセル（近い行から）
        $dateCols = @{}
        foreach ($tk in $t.Tokens) { $dateCols[$tk.Col] = $true }
        $fieldCols = @($t.Cols.Values)
        $near = New-Object System.Collections.Generic.List[string]
        foreach ($left in @($true, $false)) {
            foreach ($r in @(@($t.Top, $t.Bottom) | Select-Object -Unique)) {
                foreach ($c in $grid.Cols[$r]) {
                    if (($c -lt $t.FirstCol) -ne $left -or $fieldCols -contains $c -or ($r -eq $t.DateRow -and $dateCols.ContainsKey($c))) { continue }
                    $near.Add($grid.Cells[$r][$c])
                }
            }
        }
        $aboveRows = @($grid.Rows | Where-Object { $_ -gt $t.Above -and $_ -lt $t.Top })
        [array]::Reverse($aboveRows)
        foreach ($r in $aboveRows) { foreach ($c in $grid.Cols[$r]) { $near.Add($grid.Cells[$r][$c]) } }
        $context = $null
        foreach ($text in ($near.ToArray() + @($t.Sheet, [System.IO.Path]::GetFileNameWithoutExtension($Book.File)))) {
            $context = Get-YearMonth $text
            if ($context) { break }
        }
        $resolved = & $resolve $t.Tokens $context
        if ($resolved.NoMonth) {
            $handled = $true
            Write-Warning ('{0}{1}: 日付の列が日だけで月が分からないため、工数を読んでいません（表の上かシート名に「2026年10月」「10月」などを書いてください）' -f $Book.File, $(if ($t.Sheet) { ' ' + $t.Sheet } else { '' }))
            Add-ReadLog $ReadLog $What $Book.File $t.Sheet $t.Row 0 $null $fields '日付の列の月が分かりません（日だけの見出し）'
            continue
        }
        $dates = $resolved.Dates
        if (-not (& $valid $dates)) { continue }
        $handled = $true
        # 人日の表か（「(人日)」「単位: 人日」。「予定工数(人日)」などの列の見出しは除く）
        $perDay = $false
        foreach ($text in $near) {
            $l = ConvertTo-Label $text
            if ($l -match '(^|[(\[:])人日[)\]]?$' -and $l -notmatch '予定|計画|見積') { $perDay = $true; break }
        }
        $labelMap = @{}
        foreach ($f in $t.Map.Keys) { $labelMap[$f] = $t.Map[$f] }
        $labelMap['日付'] = '{0}～{1} の列' -f $dates[0].Date.ToString('yyyy/MM/dd', $invariant), $dates[$dates.Count - 1].Date.ToString('yyyy/MM/dd', $invariant)
        $labelMap['工数'] = '日付の列のセル'
        if ($perDay) { $labelMap['工数'] = '日付の列のセル・人日' }
        $end = [int]::MaxValue
        if ($ti + 1 -lt $tables.Count -and $tables[$ti + 1].Sheet -eq $t.Sheet) { $end = $tables[$ti + 1].Top }
        $count = 0
        $planKey = $null   # 予定の行の WBS 番号・タスク・担当（下の実績の行が空なら使う）
        foreach ($r in $grid.Rows) {
            if ($r -le $t.Bottom -or $r -ge $end) { continue }
            $cells = $grid.Cells[$r]
            $lab = $grid.Labels[$r]
            $v = @{}
            foreach ($f in $t.Cols.Keys) { $v[$f] = [string]$cells[$t.Cols[$f]] }
            # 見出しと同じ行（縦に結合した見出しの下の行・ページごとの見出し）
            $repeated = $false
            foreach ($f in @('WBS番号', 'タスク')) { if ($t.Cols.ContainsKey($f) -and $lab[$t.Cols[$f]] -eq $t.Map[$f]) { $repeated = $true } }
            if ($repeated) { continue }
            # 日付より左のセルが「合計」「小計」の行、「予定」「計画」の行（予定と実績を 2 行に書く表）と「実績」の行
            $total = $false; $plan = $false; $actual = $false
            foreach ($c in $grid.Cols[$r]) {
                if ($c -ge $t.FirstCol) { break }
                if ($lab[$c] -match $script:TotalLabelPattern) { $total = $true }
                elseif ($lab[$c] -match '^(予定|計画)(工数)?$') { $plan = $true }
                elseif ($lab[$c] -match '^実績(工数)?$') { $actual = $true }
            }
            if ($total) { continue }
            $hasKey = ([string]$v['WBS番号']).Trim() -or ([string]$v['タスク']).Trim()
            if ($plan) {
                if ($hasKey) { $planKey = $v }
                continue
            }
            if (-not $hasKey) {
                if (-not $planKey -or -not $actual) { continue }
                foreach ($f in $planKey.Keys) { if (-not ([string]$v[$f]).Trim()) { $v[$f] = $planKey[$f] } }
            }
            $count++
            foreach ($d in $dates) {
                $text = [string]$cells[$d.Col]
                if (-not $text.Trim()) { continue }
                $hours = ConvertTo-Hours $text
                if ($null -eq $hours -or $hours -eq 0) { continue }
                $values = @{}
                foreach ($f in $v.Keys) { $values[$f] = $v[$f] }
                $values['日付'] = $d.Date.ToString('yyyy/MM/dd', $invariant)
                $values['工数'] = $text
                $records.Add([pscustomobject]@{ Values = $values; Labels = $labelMap; Columns = $t.Cols; File = $Book.File; Path = $Book.Path; Sheet = $t.Sheet; Row = $r; Column = $d.Col; SheetCount = $sheetCount; Numbers = $grid.Numbers })
            }
        }
        Add-ReadLog $ReadLog $What $Book.File $t.Sheet $t.Row $count $labelMap $fields ''
    }
    if (-not $handled) { return $null }
    return , $records
}

function Get-EffortJudgement {
    #     工数の判定: 予定超過（未完了で実績が予定を超えた）・超過の見込み（実績 ÷ 進捗率 が予定 ×（1 + Tolerance）を超える）・
    #     完了・超過（完了して実績が予定 ×（1 + Tolerance）を超えた）。予定が無ければ空
    param($Planned, [double] $Actual, [double] $Progress, [bool] $Done, [double] $Tolerance)
    if ($null -eq $Planned -or $Planned -le 0) { return '' }
    $limit = $Planned * (1 + $Tolerance)
    if ($Done) { if ($Actual -gt $limit) { return '完了・超過' } else { return '' } }
    if ($Actual -gt $Planned) { return '予定超過' }
    if ($Progress -gt 0 -and $Actual / $Progress -gt $limit) { return '超過の見込み' }
    return ''
}

function Read-HeaderCandidates {
    #     見出しの候補の CSV（項目・見出し。見出しは | 区切り）を、項目 → ConvertTo-Label 済みの候補の配列にする。
    #     Fields のうち CSV に無い項目は空の配列
    param([string] $FilePath, [string[]] $Fields)
    $candidates = @{}
    foreach ($r in (Read-CsvFile $FilePath @('項目', '見出し') '見出しの候補')) {
        $field = ([string]$r.'項目').Trim()
        if ($field) { $candidates[$field] = @(([string]$r.'見出し') -split '\|' | ForEach-Object { ConvertTo-Label $_ } | Where-Object { $_ }) }
    }
    foreach ($f in $Fields) { if (-not $candidates.ContainsKey($f)) { $candidates[$f] = @() } }
    return $candidates
}

# 要件一覧の見出し（ID は前のものほど詳しい）
$script:RequirementIdHeaders = @('要件ID', '要件No', '要求ID', '要求No', '要件番号', '要求番号', 'ID', 'No')
$script:RequirementNameHeaders = @('要件名', '要件', '要求名', '要求', '要件内容', '要求内容', '機能要件', '内容', '概要')

function Read-RequirementList {
    #     要件一覧を読む。要件 ID と要件名の見出しがある表で、ID が英字を含むもの（改訂履歴の No などは読まない）
    #       Books: 要件一覧のブック（ConvertTo-DesignBooks）。CsvPaths: 要件一覧の CSV
    #     戻り値: 要件 ID のキー（ConvertTo-Label の大文字）→ @{ Id; Name; Place = @{ File; Path; Sheet; Row; Col; Cell }; NameLabel = 要件名の見出し;
    #             Values = 見出し → 文字（要件の行のすべての列。同じ ID の行が続くときと、ID の無い続きの行は、改行でつなぐ） }（読んだ順）
    param($Books, [string[]] $CsvPaths)
    $list = [ordered]@{}
    $idLabels = @($script:RequirementIdHeaders | ForEach-Object { ConvertTo-Label $_ })
    $nameLabels = @($script:RequirementNameHeaders | ForEach-Object { ConvertTo-Label $_ })
    $addValue = {
        param($Values, [string] $Label, [string] $Text)
        $t = $Text.Trim()
        if (-not $Label -or -not $t) { return }
        if (-not $Values.Contains($Label)) { $Values[$Label] = $t }
        elseif (@($Values[$Label] -split "`n") -notcontains $t) { $Values[$Label] += "`n" + $t }
    }
    foreach ($book in @(if ($Books) { $Books.Values })) {
        $found = $false
        foreach ($sheetName in $book.Sheets.Keys) {
            $grid = $book.Sheets[$sheetName]
            # 要件 ID と要件名の見出しがある行のうち、ID の見出しがいちばん詳しい行（2 行の見出しの「No | 要件」の下の「ID | 内容」など）
            $idLabel = $null; $nameLabel = $null
            foreach ($row in $grid.Rows) {
                $labels = @($grid.Labels[$row].Values)
                $rowIdLabel = @($idLabels | Where-Object { $labels -contains $_ })[0]
                $rowNameLabel = @($nameLabels | Where-Object { $labels -contains $_ })[0]
                if ($rowIdLabel -and $rowNameLabel -and (-not $idLabel -or [Array]::IndexOf($idLabels, $rowIdLabel) -lt [Array]::IndexOf($idLabels, $idLabel))) { $idLabel = $rowIdLabel; $nameLabel = $rowNameLabel }
            }
            if (-not $idLabel) { continue }
            foreach ($t in (Find-DesignTables $grid @($idLabel, $nameLabel) $idLabel)) {
                $idCol = $t.ColumnOf[$idLabel]
                # ID が数字だけの表（改訂履歴の No など。行の番号で、要件 ID ではない）は読まない
                if (@($t.Rows | Where-Object { ([string]$_.Cells[$idCol]).Normalize($script:Nfkc) -match '[A-Za-z]' }).Count -eq 0) { continue }
                $found = $true
                # 列 → 見出し（2 行の見出しで、ID の行に見出しが無い列は、1 つ上の行の見出し）
                $labelOf = @{}
                foreach ($c in @($grid.Cols[$t.HeaderRow - 1] | Where-Object { $_ })) { $labelOf[$c] = $grid.Labels[$t.HeaderRow - 1][$c] }
                foreach ($c in $grid.Cols[$t.HeaderRow]) { $labelOf[$c] = $grid.Labels[$t.HeaderRow][$c] }
                foreach ($dr in $t.Rows) {
                    $id = ([string]$dr.Cells[$idCol]).Trim()
                    $k = (ConvertTo-Label $id).ToUpperInvariant()
                    if (-not $k) { continue }
                    if (-not $list.Contains($k)) {
                        $place = [pscustomobject]@{ File = $book.File; Path = $book.Path; Sheet = $sheetName; Row = $dr.Row; Col = $idCol; Cell = ('{0}{1}' -f (ConvertTo-ColumnName $idCol), $dr.Row) }
                        $list[$k] = [pscustomobject]@{ Id = $id; Name = ([string]$dr.Cells[$t.ColumnOf[$nameLabel]]).Trim(); Place = $place; NameLabel = $nameLabel; Values = [ordered]@{} }
                    }
                    # この行と、すぐ下に続く ID の無い行（1 つの要件を何行かに分けて書いたもの）
                    $row = $dr.Row
                    do {
                        foreach ($c in $grid.Cols[$row]) { & $addValue $list[$k].Values $(if ($labelOf.ContainsKey($c)) { $labelOf[$c] } else { '{0}列' -f (ConvertTo-ColumnName $c) }) $grid.Cells[$row][$c] }
                        $row++
                    } while ($grid.Cells.ContainsKey($row) -and -not ([string]$grid.Cells[$row][$idCol]).Trim() -and @($grid.Cells[$row].Values | Where-Object { $_.TrimStart().StartsWith('■') }).Count -eq 0)
                }
            }
        }
        if (-not $found) { Write-Warning ("{0}: 要件の表が見つかりません（要件ID と要件名の見出しがあり、ID が REQ-001 のように英字を含む表を探します）" -f $book.File) }
    }
    foreach ($csv in @($CsvPaths | Where-Object { $_ })) {
        $file = [System.IO.Path]::GetFileName($csv)
        $rows = Read-CsvFile $csv @() '要件一覧'
        if ($rows.Count -eq 0) { continue }
        $names = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
        # 見出しがいちばん詳しい列（No と要件ID があれば要件ID）
        $idName = @(foreach ($l in $idLabels) { $names | Where-Object { (ConvertTo-Label $_) -eq $l } })[0]
        $nameName = @(foreach ($l in $nameLabels) { $names | Where-Object { (ConvertTo-Label $_) -eq $l } })[0]
        if (-not $idName) { Write-Warning ("{0}: 要件 ID の列が見つかりません" -f $file); continue }
        $line = 1
        foreach ($r in $rows) {
            $line++
            $id = ([string]$r.$idName).Trim()
            $k = (ConvertTo-Label $id).ToUpperInvariant()
            if (-not $k) { continue }
            if (-not $list.Contains($k)) {
                $nameText = ''
                if ($nameName) { $nameText = ([string]$r.$nameName).Trim() }
                $list[$k] = [pscustomobject]@{ Id = $id; Name = $nameText; Place = [pscustomobject]@{ File = $file; Path = $csv; Sheet = ''; Row = $line; Col = 0; Cell = '' }; NameLabel = (ConvertTo-Label $nameName); Values = [ordered]@{} }
            }
            foreach ($n in $names) { & $addValue $list[$k].Values (ConvertTo-Label $n) ([string]$r.$n) }
        }
    }
    return $list
}

function Get-DesignPhase {
    #     設計書の工程: '基本設計' か ''（詳細設計など）。BasicRoots（-BasicDesign で指定したファイル・フォルダのフルパス）の中は基本設計。
    #     それ以外は、ファイル名から上のフォルダへ順に、名前に「基本設計・外部設計・概要設計」か先頭の「BD」（BD01_画面一覧.xlsx）があれば基本設計、
    #     「詳細設計・内部設計」か先頭の「DD」があれば詳細設計（先に見つかったほう）。Test-DesignConsistency.ps1・Test-Traceability.ps1 で同じに見分ける
    param([string] $FilePath, [string[]] $BasicRoots)
    foreach ($root in @($BasicRoots | Where-Object { $_ })) {
        if ([string]::Equals($FilePath, $root, [System.StringComparison]::OrdinalIgnoreCase) -or
            $FilePath.StartsWith($root + '\', [System.StringComparison]::OrdinalIgnoreCase) -or $FilePath.StartsWith($root + '/', [System.StringComparison]::OrdinalIgnoreCase)) { return '基本設計' }
    }
    $segments = @($FilePath.Normalize($script:Nfkc) -split '[\\/]' | Where-Object { $_ })
    for ($i = $segments.Count - 1; $i -ge 0; $i--) {
        $isBasic = $segments[$i] -cmatch '基本設計|外部設計|概要設計|^BD(?=[0-9_\-\s]|$)'
        $isDetail = $segments[$i] -cmatch '詳細設計|内部設計|^DD(?=[0-9_\-\s]|$)'
        if ($isBasic -and -not $isDetail) { return '基本設計' }
        if ($isDetail -and -not $isBasic) { return '' }
    }
    return ''
}

# 開けないことを知らせたフォルダ（ツールを実行するたびにモジュールを読み直すので、空から始まる）
$script:ReportedFolders = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

function Get-FolderExclusion {
    #     フォルダの中で、使わないことにしたもの（画面の「中を選ぶ…」）。無ければ $null。
    #     画面が $global:ExcelToolsExclude に、フォルダのフルパス → そのフォルダからの相対パスの一覧（末尾が \ のものは、そのフォルダの中すべて）を入れる。
    #     引数でなく共通の変数にするのは、フォルダを読むどのツールでも、ツールが中で呼ぶツール（Search-Excel.ps1 など）でも、同じものを除くため
    #     戻り値: @{ Names = 相対パスの一覧; Files = フルパスの集合; Folders = フォルダのフルパス（末尾に区切り）の一覧 }
    param([string] $Folder)
    $all = Get-Variable -Name ExcelToolsExclude -Scope Global -ValueOnly -ErrorAction Ignore
    if (-not $all -or -not $Folder) { return $null }
    $root = $Folder.TrimEnd('\', '/')
    $names = @(foreach ($k in $all.Keys) { if ([string]::Equals(([string]$k).TrimEnd('\', '/'), $root, [System.StringComparison]::OrdinalIgnoreCase)) { $all[$k] } })
    if ($names.Count -eq 0) { return $null }
    $files = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $folders = New-Object System.Collections.Generic.List[string]
    foreach ($n in $names) {
        $full = $root + [System.IO.Path]::DirectorySeparatorChar + $n
        if ($n -match '[\\/]$') { $folders.Add($full) } else { [void]$files.Add($full) }
    }
    return [pscustomobject]@{ Names = $names; Files = $files; Folders = $folders }
}

function Test-ExcludedFile {
    #     ファイルが、使わないことにしたもの（Get-FolderExclusion）か
    param($Exclusion, [string] $FilePath)
    if (-not $Exclusion) { return $false }
    if ($Exclusion.Files.Contains($FilePath)) { return $true }
    foreach ($d in $Exclusion.Folders) { if ($FilePath.StartsWith($d, [System.StringComparison]::OrdinalIgnoreCase)) { return $true } }
    return $false
}

function Write-MissingExclusion {
    #     使わないことにしたものが、もう無いことを知らせる（名前や場所が変わっていると、除かずに使ってしまうため）
    param($Exclusion)
    $missing = @(@($Exclusion.Folders | Where-Object { -not [System.IO.Directory]::Exists($_) }) + @($Exclusion.Files | Where-Object { -not [System.IO.File]::Exists($_) }))
    $missing = @($missing | Where-Object { $script:ReportedFolders.Add('使わない|' + $_) })
    if ($missing.Count -eq 0) { return }
    $shown = @($missing | Select-Object -First 5) -join '、'
    if ($missing.Count -gt 5) { $shown += '、ほか {0} 件' -f ($missing.Count - 5) }
    Write-Warning ('使わないことにしたものが見つかりません。名前や場所が変わっていれば、いまは対象に入っています（画面の「中を選ぶ…」で確かめてください）: {0}' -f $shown)
}

function Get-FolderFile {
    #     フォルダの中のファイル（使わないことにしたものは除く）。開けないフォルダ（アクセス権が無い・パスが長すぎるなど）があれば、その中のファイルを見ていないことを警告で知らせる
    #     （同じフォルダを 2 回読むツールでも、知らせるのは 1 回）
    param([string] $Folder, [string] $Filter, [switch] $NoRecurse)
    $narrow = @{}
    if ($Filter) { $narrow.Filter = $Filter }
    $problems = @()
    $exclusion = Get-FolderExclusion $Folder
    if ($exclusion) {
        Get-ChildItem -LiteralPath $Folder -File @narrow -Recurse:(-not $NoRecurse) -ErrorAction SilentlyContinue -ErrorVariable problems | Where-Object { -not (Test-ExcludedFile $exclusion $_.FullName) }
        Write-MissingExclusion $exclusion
    }
    else { Get-ChildItem -LiteralPath $Folder -File @narrow -Recurse:(-not $NoRecurse) -ErrorAction SilentlyContinue -ErrorVariable problems }
    $problems = @($problems | Where-Object { $script:ReportedFolders.Add(('{0}|{1}' -f $_.TargetObject, $_.Exception.Message)) })
    $shown = 0
    foreach ($e in $problems) {
        if ($shown -ge 10) { Write-Warning ('開けないフォルダが、ほかに {0} か所あります' -f ($problems.Count - $shown)); break }
        $place = [string]$e.TargetObject
        if (-not $place) { $place = $Folder }
        Write-Warning ('開けないため、中のファイルを見ていません: {0} : {1}' -f $place, $e.Exception.Message)
        $shown++
    }
}

function Get-UnreadKind {
    #     中の文字を読めない文書の種類（PowerPoint・PDF など）。読める文書や、文書でないファイル（画像・CSV など）なら空
    param([string] $Extension)
    switch -Regex ($Extension) {
        '^\.(?:pp[ts][xm]?|pot[xm]?)$' { return 'PowerPoint' }
        '^\.pdf$' { return 'PDF' }
        '^\.vsd[xm]?$' { return 'Visio' }
        '^\.(?:rtf|od[tsp]|jt[dt]|xps|one)$' { return 'そのほかの文書' }
    }
    return ''
}

function Get-StoredForm {
    #     画面に見える形の数・日付（1,234,567・¥1,000・15%・2026年12月1日・2026/12/1・令和8年12月1日 など）を、検索と置換で使うセルの値の形
    #     （1234567・1000・0.15・2026/12/01）にする。数・日付でないときと、そのままの形で一致するときは $null
    param([string] $Text, [switch] $IgnoreWidth)

    $invariant = [System.Globalization.CultureInfo]::InvariantCulture
    $plain = $Text.Normalize([System.Text.NormalizationForm]::FormKC).Trim()
    $stored = $null
    if ($plain -match '^[¥\\$]?\s*(-?)(\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?\s*円?$') {
        $stored = $Matches[1] + $Matches[2].Replace(',', '') + $Matches[3]
    }
    elseif ($plain -match '^(-?\d{1,6}(?:\.\d{1,6})?)\s*%$') {
        $stored = ([decimal]::Parse($Matches[1], $invariant) / 100).ToString('G15', $invariant)
    }
    else {
        $year = $null; $month = 0; $day = $null
        if ($plain -match '^(\d{4})\s*[年/.-]\s*(\d{1,2})(?:\s*月|\s*[/.-]\s*(\d{1,2})|\s*月\s*(\d{1,2})\s*日)?$') {
            $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = [string]$Matches[3] + [string]$Matches[4]
        }
        elseif ($plain -match '^(令和|平成|昭和|[RHS])\s*(元|\d{1,2})\s*[年/.-]\s*(\d{1,2})(?:\s*月|\s*[/.-]\s*(\d{1,2})|\s*月\s*(\d{1,2})\s*日)$') {
            $year = 1
            if ($Matches[2] -ne '元') { $year = [int]$Matches[2] }
            $year += @{ '令和' = 2018; 'R' = 2018; '平成' = 1988; 'H' = 1988; '昭和' = 1925; 'S' = 1925 }[$Matches[1]]
            $month = [int]$Matches[3]; $day = [string]$Matches[4] + [string]$Matches[5]
        }
        elseif ($plain -match '^(\d{1,2})\s*(?:/\s*(\d{1,2})|月\s*(\d{1,2})\s*日)$') { $month = [int]$Matches[1]; $day = [string]$Matches[2] + [string]$Matches[3] }
        # 2026.12 は小数、1234-01 は番号かもしれないので、日付にしない
        if (-not $day -and $plain -match '^\d+\.\d+$') { return $null }
        if ($year -and ($year -lt 1900 -or $year -gt 2100)) { return $null }
        if ($month -lt 1 -or $month -gt 12 -or ($day -and ([int]$day -lt 1 -or [int]$day -gt 31))) { return $null }
        $stored = $month.ToString('00')
        if ($year) { $stored = '{0:0000}/{1}' -f $year, $stored }
        if ($day) { $stored += '/' + ([int]$day).ToString('00') }
    }
    $asked = $Text
    if ($IgnoreWidth) { $asked = $plain }
    if (-not $stored -or $stored.Contains($asked)) { return $null }
    return $stored
}

function Get-OtherFileKind {
    #     検索・置換・差分で見ないファイルの種類。Get-UnreadKind の文書と、CSV・テキスト・Excel のアドイン（文字の入っていることが多く、
    #     黙って飛ばすと、「見つからない」「同じ」と「見ていない」の区別が付かないため）。画像などは空
    param([System.IO.FileInfo] $File)
    if ($File.Name -eq $script:BackupMarkerName) { return '' }
    switch -Regex ($File.Extension) {
        '^\.[ct]sv$' { return 'CSV' }
        '^\.(?:txt|md|html?)$' { return 'テキスト' }
        '^\.xlam?$' { return 'アドイン' }
    }
    return Get-UnreadKind $File.Extension
}

function Format-UnreadFile {
    #     読めない文書の知らせの文。「2 件（PowerPoint 1 件・PDF 1 件）: 説明.pptx、手順.pdf」
    #     $Files: フルパス → @{ Kind; Name }
    param([hashtable] $Files)
    $kinds = @($Files.Values | Group-Object { $_.Kind } | Sort-Object Name | ForEach-Object { '{0} {1} 件' -f $_.Name, $_.Count })
    return '{0} 件（{1}）: {2}' -f $Files.Count, ($kinds -join '・'), (Join-FileName @($Files.Values | ForEach-Object { $_.Name }))
}

function Add-SkippedFile {
    #     ツールが扱わない文書（Word・PowerPoint・PDF など。画像・CSV などの文書でないファイルは除く）を、$Files（フルパス → @{ Kind; Name }）に足す。
    #     $Name: 表示する名前（フォルダからの相対パス）、$Except: 知らせない種類
    param([hashtable] $Files, $File, [string] $Name, [string[]] $Except)
    if ($File.Name.StartsWith('~$')) { return }
    $kind = Get-UnreadKind $File.Extension
    if (@('.docx', '.docm', '.doc') -contains $File.Extension) { $kind = 'Word' }
    if ($kind -and $Except -notcontains $kind) { $Files[$File.FullName] = @{ Kind = $kind; Name = $Name } }
}

function Read-FilledBook {
    #     使う人が書き込んだ結果の Excel を読む。開いたままなら、保存していない内容を読めないので止める
    #     戻り値: シート → 行番号 → 列の文字 → 文字
    param([string] $FilePath, [string] $What)
    if (-not (New-Object System.IO.FileInfo($FilePath)).IsReadOnly -and (Test-FileLocked $FilePath)) { throw "${What}を開いているようです。保存して閉じてから、もう一度実行してください: $FilePath" }
    $sheets = @{}
    foreach ($h in @(& (Join-Path $PSScriptRoot 'Search-Excel.ps1') -Pattern '(?s).' -Path ([System.Management.Automation.WildcardPattern]::Escape($FilePath)) -Target Value 6>$null 3>$null)) {
        if ($h.Cell -notmatch '^([A-Z]+)(\d+)$') { continue }
        $c = $Matches[1]; $n = [int]$Matches[2]
        if (-not $sheets.ContainsKey($h.Sheet)) { $sheets[$h.Sheet] = New-Object 'System.Collections.Generic.SortedDictionary[int,hashtable]' }
        if (-not $sheets[$h.Sheet].ContainsKey($n)) { $sheets[$h.Sheet][$n] = @{} }
        $sheets[$h.Sheet][$n][$c] = [string]$h.Text
    }
    return $sheets
}

function Invoke-WrittenReplace {
    #     変えた後の文を書いた一覧（検索の結果の形）を作り、Replace-Excel.ps1 -SearchResult で書き換える。戻り値は、書き換えた箇所
    #     Rows: @(ファイル, 場所, 種類, 内容, 置換後, 名前, フルパス) の並び（置換後が空なら変えない）
    #     Options: Replace-Excel.ps1 の引数（WhatIf・Force・BackupDir・OutXlsx）
    #     Source: 元にした一覧（使う人が選んだ Excel）の場所。結果の「条件」のシートに書く
    #     Wording: 知らせの文の言いかえ（検索の話ではなく、呼んだツールの話として読めるように）
    #     Run: Replace-Excel.ps1 を、受け取った引数で実行する処理。モジュールの中から直接呼ぶと、ツールがモジュールを読み直したときに
    #          ツールの関数まで消えるので、呼んだツールの側で実行する
    param($Rows, [hashtable] $Options, [string] $Source, [System.Collections.IDictionary] $Wording, [scriptblock] $Run)
    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ('書き換える一覧_{0}.xlsx' -f [guid]::NewGuid().ToString('N'))
    try {
        $listRows = @(foreach ($r in $Rows) { @{ Values = $r } })
        Export-Workbook -FilePath $temp -Sheets @(@{ Name = '検索結果'; Rows = $listRows; Columns = @(@('ファイル', '場所', '種類', '内容', '置換後', '名前', 'フルパス') | ForEach-Object { @{ Header = $_; Width = 20 } }) }, (New-ConditionSheet ([ordered]@{ '元にした一覧' = $Source })))
        $Options['SearchResult'] = $temp
        & $Run $Options 3>&1 6>&1 | ForEach-Object {
            if ($_ -is [System.Management.Automation.WarningRecord]) {
                $text = [regex]::Replace($_.Message, '(?<=: |、)\d+ 行目 ', '')
                foreach ($k in $Wording.Keys) { $text = $text.Replace($k, $Wording[$k]) }
                Write-Warning $text
            }
            elseif ($_ -is [System.Management.Automation.InformationRecord]) {
                $m = $_.MessageData
                if ([string]$m -like '検索の結果: *') { return }
                # 画面から実行したときは、色が無い（$null）。Linux では -1 のことがある
                $color = @{}
                if ($m -is [System.Management.Automation.HostInformationMessage] -and $null -ne $m.ForegroundColor -and [int]$m.ForegroundColor -ge 0) { $color['ForegroundColor'] = $m.ForegroundColor }
                Write-Host ([regex]::Replace([string]$m, '(?<=: |、)\d+ 行目 ', '')) @color
            }
            else { $_ }
        }
    }
    finally { if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force -WhatIf:$false -Confirm:$false } }
}

function Write-SkippedNotice {
    #     扱わなかった文書（Add-SkippedFile）を、1 行で知らせる（黙って飛ばすと、フォルダの中を全部見たと思ってしまう）
    #     $Undone: 「チェックしていない」のように、していないこと、$Hint: 続けて書く、どうすればよいか
    param([hashtable] $Files, [string] $Undone, [string] $Hint)
    if ($Files.Count -eq 0) { return }
    Write-Host (('{0}ファイル {1}' -f $Undone, (Format-UnreadFile $Files)) + $(if ($Hint) { "。$Hint" })) -ForegroundColor Yellow
}

# ---------------------------------------------------------------- 何をどう調べた結果かを残す


function New-ConditionSheet {
    #     結果の Excel に付ける「条件」のシート（Export-Workbook の Sheets の 1 つ）。後から結果だけを見ても、何をどこでどう調べたかが分かるようにする
    #     Items: [ordered]@{ 項目 = 内容 }。内容が並びなら行を分ける（項目は最初の行だけに書く）。空の並びと空の文字の項目は書かない
    param($Items)
    $rows = New-Object System.Collections.Generic.List[object]
    $rows.Add(@{ Values = @('実行した日時', [datetime]::Now.ToString('yyyy/MM/dd HH:mm', [cultureinfo]::InvariantCulture)) })
    foreach ($name in $Items.Keys) {
        $label = [string]$name
        foreach ($text in @($Items[$name])) {
            if ([string]::IsNullOrEmpty([string]$text)) { continue }
            $rows.Add(@{ Values = @($label, [string]$text) })
            $label = ''
        }
    }
    return @{ Name = '条件'; Columns = @(@{ Header = '項目'; Width = 28 }, @{ Header = '内容'; Width = 100 }); Rows = $rows }
}

function Format-ConditionPath {
    #     「条件」のシートに書く、対象の場所。Path は指定された文字、Found は Get-PathItem で見つかったもの
    param([string] $Path, $Found)
    $Found = @($Found)
    if ($Found.Count -eq 0) { return $Path + '（見つかりません）' }
    if ($Found.Count -eq 1) {
        $exclusion = $null
        if ($Found[0].PSIsContainer) { $exclusion = Get-FolderExclusion $Found[0].FullName }
        if (-not $exclusion) { return $Found[0].FullName }
        $names = @($exclusion.Names | Select-Object -First 20) -join '、'
        if ($exclusion.Names.Count -gt 20) { $names += '、ほか {0} 件' -f ($exclusion.Names.Count - 20) }
        return '{0}（使わないもの: {1}）' -f $Found[0].FullName, $names
    }
    return '{0}（{1} 件）' -f $Path, $Found.Count
}

function Get-ConditionPlace {
    #     「条件」のシートに書く、対象の場所（指定された文字の並びから）。HasFolder は、フォルダが入っているか（中のフォルダの扱いを書くかどうか）
    param([string[]] $Path)
    $places = New-Object System.Collections.Generic.List[string]
    $hasFolder = $false
    foreach ($p in @($Path | Where-Object { $_ })) {
        $items = @(Get-PathItem $p)
        $places.Add((Format-ConditionPath $p $items))
        if (@($items | Where-Object { $_.PSIsContainer }).Count -gt 0) { $hasFolder = $true }
    }
    return [pscustomobject]@{ Places = $places.ToArray(); HasFolder = $hasFolder }
}

# ---------------------------------------------------------------- 知らせを見落とさないようにする（画面と「送る」から使う）


function Add-RunNotice {
    #     ツールの出した行のうち、知らせ（警告と、黄色の行）を一覧に足す。字下げした行は、すぐ前の知らせの続き。同じ知らせは 1 回だけ
    #     ツールは、確かめてほしいことだけを警告か黄色で出す（結果の件数などは色を付けない）
    param($Notices, [string] $Text, [string] $Color)
    if (@('Yellow', 'DarkYellow') -notcontains $Color -or -not $Text.Trim()) { return }
    if ($Notices.Count -gt 0 -and [char]::IsWhiteSpace($Text[0])) { $Notices[$Notices.Count - 1] += "`n" + $Text.TrimEnd(); return }
    if (-not $Notices.Contains($Text.Trim())) { $Notices.Add($Text.Trim()) }
}

function Add-ResultNotice {
    #     結果のファイルに、知らせを書き足す（結果だけを見ても気づけるように）。Export-Workbook が書いたブックは最後に「知らせ」のシート、
    #     差分の画面（HTML）は上に一覧。ほかのファイル・開いていて書けないファイルはそのままにする。戻り値: 書き足したか
    param([string] $FilePath, $Notices)
    if ($Notices.Count -eq 0 -or -not (Test-Path -LiteralPath $FilePath -PathType Leaf)) { return $false }
    try {
        switch ([System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()) {
            '.xlsx' { return (Add-NoticeSheet $FilePath $Notices) }
            '.html' { return (Add-NoticeHtml $FilePath $Notices) }
        }
    }
    catch { Write-Verbose $_.Exception.Message }
    return $false
}

function Add-NoticeSheet {
    param([string] $FilePath, $Notices)
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    # 途中で失敗しても結果を壊さないように、メモリーの上で直してから書く
    $memory = New-Object System.IO.MemoryStream
    try {
        $bytes = [System.IO.File]::ReadAllBytes($FilePath)
        $memory.Write($bytes, 0, $bytes.Length)
        $zip = New-Object System.IO.Compression.ZipArchive($memory, [System.IO.Compression.ZipArchiveMode]::Update, $true)
        try {
            # ツールの印があり、共有の文字列が無いのは、Export-Workbook が書いたブックだけ（まとめたブックや雛形の写しには足さない）
            if (-not $zip.GetEntry('docProps/custom.xml') -or $zip.GetEntry('xl/sharedStrings.xml')) { return $false }
            $read = { param($Name) $reader = New-Object System.IO.StreamReader($zip.GetEntry($Name).Open(), $utf8); try { $reader.ReadToEnd() } finally { $reader.Dispose() } }
            $workbook = & $read 'xl/workbook.xml'
            if ($workbook.Contains('name="知らせ"')) { return $false }
            $no = [regex]::Matches($workbook, '<sheet ').Count + 1

            $sheet = New-Object System.Text.StringBuilder
            [void]$sheet.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><tabColor rgb="FFFFC000"/></sheetPr>')
            [void]$sheet.Append('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/>')
            [void]$sheet.Append('<cols><col min="1" max="1" width="6" customWidth="1"/><col min="2" max="2" width="120" customWidth="1"/></cols><sheetData>')
            [void]$sheet.Append(('<row r="1"><c r="A1" s="1" t="inlineStr">{0}</c><c r="B1" s="1" t="inlineStr">{1}</c></row>' -f (ConvertTo-InlineStringXml 'No'), (ConvertTo-InlineStringXml '確かめてほしいこと')))
            $r = 1
            foreach ($n in $Notices) {
                $r++
                [void]$sheet.Append(('<row r="{0}"><c r="A{0}" s="2"><v>{1}</v></c><c r="B{0}" s="2" t="inlineStr">{2}</c></row>' -f $r, ($r - 1), (ConvertTo-InlineStringXml $n)))
            }
            [void]$sheet.Append('</sheetData></worksheet>')

            $types = & $read '[Content_Types].xml'
            $rels = & $read 'xl/_rels/workbook.xml.rels'
            $parts = [ordered]@{
                "xl/worksheets/sheet$no.xml" = $sheet.ToString()
                '[Content_Types].xml' = $types.Replace('</Types>', ('<Override PartName="/xl/worksheets/sheet{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>' -f $no))
                'xl/_rels/workbook.xml.rels' = $rels.Replace('</Relationships>', ('<Relationship Id="rIdNotice" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{0}.xml"/></Relationships>' -f $no))
                'xl/workbook.xml' = $workbook.Replace('</sheets>', ('<sheet name="知らせ" sheetId="{0}" r:id="rIdNotice"/></sheets>' -f $no))
            }
            foreach ($name in $parts.Keys) {
                $entry = $zip.GetEntry($name)
                if ($entry) { $entry.Delete() }
                $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal).Open(), $utf8)
                try { $writer.Write($parts[$name]) } finally { $writer.Dispose() }
            }
        }
        finally { $zip.Dispose() }
        [System.IO.File]::WriteAllBytes($FilePath, $memory.ToArray())
        return $true
    }
    finally { $memory.Dispose() }
}

function Add-NoticeHtml {
    param([string] $FilePath, $Notices)
    $html = [System.IO.File]::ReadAllText($FilePath)
    # 差分の画面（compare-excel/viewer.html）の見出しのすぐ下。データの中の同じ文字と取り違えないように、script より前だけを探す
    $script = $html.IndexOf('<script>', [System.StringComparison]::Ordinal)
    $at = $html.IndexOf('</header>', [System.StringComparison]::Ordinal)
    if ($at -lt 0 -or $at -gt $script -or $html.IndexOf('id="summary"', 0, $at, [System.StringComparison]::Ordinal) -lt 0) { return $false }
    $items = @($Notices | ForEach-Object { '<li>' + (ConvertTo-XmlText $_) + '</li>' }) -join ''
    $block = '<details class="notices" open style="flex:none;max-height:30vh;overflow:auto;padding:6px 14px;background:#fff2cc;color:#3b2f00;border-bottom:1px solid #e0b400"><summary style="cursor:pointer;font-weight:bold">確かめてほしいこと {0} 件</summary><ul style="margin:4px 0;white-space:pre-line">{1}</ul></details>' -f $Notices.Count, $items
    $at += '</header>'.Length
    [System.IO.File]::WriteAllText($FilePath, ($html.Substring(0, $at) + "`n" + $block + $html.Substring($at)), (New-Object System.Text.UTF8Encoding($false)))
    return $true
}

function Get-OldFormatHint {
    #     古い形式のファイルを扱えないときに知らせる、直し方（画面の処理の名前は、ツールの一覧.psd1 の Label と同じ）
    param([string] $Extension, [string] $Then = '扱えます')
    return "「古い形式（.xls・.doc）を新しい形式にする」（Convert-OldFormat.ps1）で $Extension にすると$Then"
}

function Write-OldFormatNotice {
    #     古い形式（.xls・.xlsb。-Word なら .doc）のために扱わなかったファイルを、1 つの警告で知らせる（黙って飛ばすと、探し漏れ・直し漏れになる）
    #     $Files: フルパス → 表示する名前、$Undone: 「置換していない」のように、していないこと
    param([hashtable] $Files, [string] $Undone, [switch] $Word)
    if ($Files.Count -eq 0) { return }
    if ($Word) {
        Write-Warning ('古い形式（.doc）は扱えないため、{0}文書が {1} 件あります: {2}。{3}' -f $Undone, $Files.Count, (Join-FileName $Files.Values), (Get-OldFormatHint '.docx'))
        return
    }
    Write-Warning ('古い形式（.xls・.xlsb）は扱えないため、{0}ファイルが {1} 件あります: {2}。{3}' -f $Undone, $Files.Count, (Join-FileName $Files.Values), (Get-OldFormatHint '.xlsx'))
}

function Join-FileName {
    #     ファイル名の並びを、知らせる文の中に書く形にする（多いときは 10 件と残りの件数）
    param($Names)
    $sorted = @($Names | Sort-Object)
    $list = @($sorted | Select-Object -First 10) -join '、'
    if ($sorted.Count -gt 10) { $list += ' ほか {0} 件' -f ($sorted.Count - 10) }
    return $list
}
function Get-PathItem {
    #     引数のパスのファイル・フォルダ。その名前のものがあればそれ（「設計書[旧].xlsx」のように [ ] を含む名前のため）、
    #     無ければワイルドカード（*.xlsx など）として探す。見つからなければ空
    param([string] $Path)
    if (-not $Path) { return @() }
    try { if (Test-Path -LiteralPath $Path) { return @(Get-Item -LiteralPath $Path -Force) } } catch { }
    return @(Get-Item -Path $Path -ErrorAction SilentlyContinue)
}

function Get-InputFiles {
    #     ファイル・フォルダを、Excel（Search-Excel に渡すパス）と CSV に分ける
    param([string[]] $Paths, [string] $What, [switch] $NoRecurse)
    $excel = New-Object System.Collections.Generic.List[string]
    $csv = New-Object System.Collections.Generic.List[object]
    foreach ($p in $Paths) {
        $items = @(Get-PathItem $p)
        if ($items.Count -eq 0) { Write-Warning "${What}が見つかりません: $p"; continue }
        foreach ($item in $items) {
            if ($item.PSIsContainer) {
                if (@(Get-FolderFile $item.FullName -NoRecurse:$NoRecurse | Where-Object { $_.Extension -match '^\.xls[xmb]?$' -and -not $_.Name.StartsWith('~$') }).Count -gt 0) { $excel.Add($item.FullName) }
                foreach ($c in @(Get-FolderFile $item.FullName -Filter '*.csv' -NoRecurse:$NoRecurse)) { $csv.Add($c) }
            }
            elseif ($item.Extension -eq '.csv') { $csv.Add($item) }
            else { $excel.Add([System.Management.Automation.WildcardPattern]::Escape($item.FullName)) }
        }
    }
    return [pscustomobject]@{ Excel = $excel; Csv = $csv }
}

function Get-MergeSourceFiles {
    #     1 つにまとめる Excel のファイル（指定した順。フォルダの中はパスの順）。Merge-Excel.ps1・Join-ExcelTable.ps1 で使う
    #       OutPath: 保存先。フォルダの中にあれば除き、ファイルとして指定されていればエラーにする
    #       SkipTools: フォルダに残っている、このツールの出力（前にまとめたブック）は除く
    #       NotMerged: 渡すと、まとめないファイルを @{ Name; Path; Reason } で足す（まとめたブックの目次に書く）
    #     戻り値: @{ Path; ReadPath（読むファイル。はじめは Path と同じ）; Name（フォルダからの相対パス。ファイルで指定したものはファイル名）; Modified; Extension（小文字） } の一覧
    param([string[]] $Paths, [string] $OutPath, [string[]] $SkipTools, [switch] $NoRecurse, $NotMerged = (New-Object System.Collections.Generic.List[object]))
    $extensions = @('.xlsx', '.xlsm', '.xltx', '.xltm', '.xls', '.xlsb')
    $files = New-Object System.Collections.Generic.List[object]
    $skipped = @{}   # フォルダの中の、まとめない文書（Word・PDF など）と CSV
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    # 前にまとめたブックか（印だけを見る。シートの一覧などは読まない）
    $isMerged = {
        param([string] $FilePath, [string] $Extension)
        if (@('.xlsx', '.xlsm', '.xltx', '.xltm') -notcontains $Extension) { return $false }
        try { $pkg = Open-ZipPackage $FilePath } catch { return $false }
        try { return $SkipTools -contains (Get-OutputMarkerTool $pkg) } catch { return $false } finally { $pkg.Zip.Dispose() }
    }
    foreach ($p in $Paths) {
        $items = @(Get-PathItem $p)
        if ($items.Count -eq 0) { Write-Warning "見つかりません: $p"; continue }
        foreach ($item in $items) {
            $found = @($item)
            if ($item.PSIsContainer) {
                $found = @(foreach ($f in (Get-FolderFile $item.FullName -NoRecurse:$NoRecurse)) {
                        if ($extensions -contains $f.Extension.ToLowerInvariant()) { $f }
                        else {
                            $relative = $f.FullName.Substring($item.FullName.TrimEnd('\', '/').Length).TrimStart('\', '/')
                            Add-SkippedFile $skipped $f $relative
                            # CSV の一覧は、Excel と同じようにまとまると思いやすい
                            if ((Get-OtherFileKind $f) -eq 'CSV') { $skipped[$f.FullName] = @{ Kind = 'CSV'; Name = $relative } }
                        }
                    }) | Sort-Object FullName
            }
            foreach ($f in $found) {
                if ($f.Name.StartsWith('~$')) { continue }
                if ($extensions -notcontains $f.Extension.ToLowerInvariant()) { Write-Warning "Excel のファイルではないので、まとめません: $($f.FullName)"; $NotMerged.Add(@{ Name = $f.Name; Path = $f.FullName; Reason = 'Excel のファイルではないので、まとめません' }); continue }
                $isOutput = $OutPath -and [string]::Equals($f.FullName, $OutPath, [System.StringComparison]::OrdinalIgnoreCase)
                $name = $f.Name
                if ($item.PSIsContainer) {
                    if ($isOutput) { continue }
                    if (& $isMerged $f.FullName $f.Extension.ToLowerInvariant()) { Write-Warning "前にまとめたブックなので、まとめません: $($f.FullName)"; $NotMerged.Add(@{ Name = $f.Name; Path = $f.FullName; Reason = '前にまとめたブックなので、まとめません' }); continue }
                    $name = $f.FullName.Substring($item.FullName.TrimEnd('\', '/').Length).TrimStart('\', '/')
                }
                elseif ($isOutput) { throw "保存先と同じファイルは、まとめられません: $($f.FullName)" }
                if (-not $seen.Add($f.FullName)) { continue }
                $files.Add([pscustomobject]@{ Path = $f.FullName; ReadPath = $f.FullName; Name = $name; Modified = $f.LastWriteTime; Extension = $f.Extension.ToLowerInvariant() })
            }
        }
    }
    Write-SkippedNotice $skipped 'Excel ではないため、まとめていない'
    if ($skipped.Count -gt 0) { $NotMerged.Add(@{ Name = 'Excel ではないファイル'; Path = ''; Reason = 'Excel ではないため、まとめていないファイル ' + (Format-UnreadFile $skipped) }) }
    return , $files
}

function Get-FilePathSet {
    #     ファイル・フォルダの中のファイルのフルパス（大文字小文字を区別しない集合）
    param([string[]] $Paths, [switch] $NoRecurse)
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($p in $Paths) {
        foreach ($item in @(Get-PathItem $p)) {
            if ($item.PSIsContainer) { foreach ($f in @(Get-FolderFile $item.FullName -NoRecurse:$NoRecurse)) { [void]$set.Add($f.FullName) } }
            else { [void]$set.Add($item.FullName) }
        }
    }
    return , $set
}

function Find-CsvHeader {
    #     CSV の列の名前（Names）から、見出しの候補（Candidates。ConvertTo-Label 済み）のうち、先に書いてある候補の列を返す（無ければ $null）。
    #     「No」と「障害番号」のように候補の列が 2 つ以上ある表でも、Excel の表と同じ列を読む（CSV での列の並びによらない）
    param([string[]] $Names, [string[]] $Candidates)
    foreach ($c in $Candidates) {
        foreach ($n in $Names) { if ((ConvertTo-Label $n).TrimEnd('.') -eq $c.TrimEnd('.')) { return $n } }
    }
    return $null
}

function Read-HeaderRecords {
    #     見出しの候補で表を探し、1 行ずつ読む（Excel は Search-Excel.ps1 で、CSV はそのまま）。
    #     Excel は、縦に結合したセルを結合した各行の値として読み、「■」の行は一覧の表として扱う（Find-DesignTables の List）
    #       Candidates: 項目 → 見出しの候補（Read-HeaderCandidates）。Fields: 読む項目
    #       Need: 見出しの行の条件。文字は必ず要る項目、配列はそのうちどれか 1 つが要る項目
    #       Key: 行があるかを決める項目（前から順に、見出しにあるもの）
    #       Skip: 読まないファイルのフルパスの集合。Exclude: 読まないファイル（結果の xlsx など）
    #       ReadLog: 渡すと、ファイル・シートごとの読み取り結果（Add-ReadLog）を足す
    #       OnNoTable: 表が見つからないブック（ConvertTo-DesignBooks の 1 ブック。CSV は 1 行目を見出しの行にした同じ形）を渡して呼ぶ
    #       スクリプトブロック。ほかの形の表として読んだら同じ形の行の一覧（読み取り結果も足す）を、読めなければ $null を返す
    #     戻り値: @{ Values = 項目 → 文字; Labels = 項目 → 見出し; Columns = 項目 → 列番号（CSV は 0）; File; Path; Sheet; Row;
    #             Column（Key の列）; SheetCount（そのブックで表のあるシートの数）;
    #             Numbers（そのシートの値が数のセル。ConvertTo-DesignBooks の Numbers。CSV は文字か数か分からないので $null） }
    param($Inputs, [hashtable] $Candidates, [string[]] $Fields, [object[]] $Need, [string[]] $Key, [string] $What, $Skip, [string] $Exclude, [switch] $NoRecurse, [switch] $NoExcel, $ReadLog, [scriptblock] $OnNoTable)
    $records = New-Object System.Collections.Generic.List[object]
    $test = {
        param($m)
        foreach ($g in $Need) { if (@(@($g) | Where-Object { $m[$_] }).Count -eq 0) { return $false } }
        return $true
    }
    # 見出しと候補は、後ろの「.」を除いて比べる（「No.」「テストNo.」も読む）。表の列を探すため、シートの見出しのまま返す
    $plainCandidates = @{}
    foreach ($f in $Fields) { $plainCandidates[$f] = @(foreach ($n in $Candidates[$f]) { $n.TrimEnd('.') }) }
    $findLabel = {
        param($labels, $plain, $names)
        foreach ($n in $names) { if ($plain -contains $n) { for ($i = 0; $i -lt $plain.Count; $i++) { if ($plain[$i] -eq $n) { return $labels[$i] } } } }
        return $null
    }
    if ($Inputs.Excel.Count -gt 0) {
        # 縦に結合したセル（手順・期待結果など）は、結合した各行の値として読む
        $searchArgs = @{ Pattern = '\S'; Path = $Inputs.Excel.ToArray(); Target = 'Value'; FillMerged = $true }
        if ($NoRecurse) { $searchArgs['NoRecurse'] = $true }
        if ($NoExcel) { $searchArgs['NoExcel'] = $true }
        $hits = @(& (Join-Path $PSScriptRoot 'Search-Excel.ps1') @searchArgs 6>$null | Where-Object {
                -not ($Exclude -and [string]::Equals($_.Path, $Exclude, [System.StringComparison]::OrdinalIgnoreCase)) -and -not ($Skip -and $Skip.Contains($_.Path))
            })
        $books = ConvertTo-DesignBooks $hits
        foreach ($book in $books.Values) {
            # 先に表のあるシートを数える（シートごとに機能を分けたブックでは、シート名を機能にするため）
            $found = New-Object System.Collections.Generic.List[object]
            foreach ($sheetName in $book.Sheets.Keys) {
                $grid = $book.Sheets[$sheetName]
                foreach ($row in $grid.Rows) {
                    $labels = @($grid.Labels[$row].Values)
                    $plain = @($labels -replace '\.+$', '')
                    $m = @{}
                    foreach ($f in $Fields) { $l = & $findLabel $labels $plain $plainCandidates[$f]; if ($l) { $m[$f] = $l } }
                    if (& $test $m) { $found.Add([pscustomobject]@{ Sheet = $sheetName; Grid = $grid; Map = $m }); break }
                }
            }
            if ($found.Count -eq 0) {
                $more = $null
                if ($OnNoTable) { $more = & $OnNoTable $book }
                if ($null -eq $more) { Add-ReadLog $ReadLog $What $book.File '' $null 0 $null $Fields '表が見つかりません（必要な見出しの行がありません）' }
                else { foreach ($r in $more) { $records.Add($r) } }
            }
            foreach ($entry in $found) {
                $map = $entry.Map
                $keyField = @($Key | Where-Object { $map[$_] })[0]
                foreach ($t in (Find-DesignTables $entry.Grid @($map.Values | Sort-Object -Unique) $map[$keyField] -List)) {
                    Add-ReadLog $ReadLog $What $book.File $entry.Sheet $t.HeaderRow $t.Rows.Count $map $Fields ''
                    $cols = @{}
                    foreach ($f in $map.Keys) { $cols[$f] = $t.ColumnOf[$map[$f]] }
                    foreach ($dr in $t.Rows) {
                        $v = @{}
                        foreach ($f in $map.Keys) { $v[$f] = [string]$dr.Cells[$cols[$f]] }
                        $records.Add([pscustomobject]@{ Values = $v; Labels = $map; Columns = $cols; File = $book.File; Path = $book.Path; Sheet = $entry.Sheet; Row = $dr.Row; Column = $cols[$keyField]; SheetCount = $found.Count; Numbers = $entry.Grid.Numbers })
                    }
                }
            }
        }
    }
    foreach ($c in $Inputs.Csv) {
        if ($Skip -and $Skip.Contains($c.FullName)) { continue }
        $rows = Read-InputCsv $c.FullName $What $ReadLog $Fields
        if ($rows.Count -eq 0) { continue }
        $names = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
        $map = @{}
        foreach ($f in $Fields) { $n = Find-CsvHeader $names $Candidates[$f]; if ($n) { $map[$f] = $n } }
        if (-not (& $test $map)) {
            if ($OnNoTable) {
                # 1 行目（見出し）と各行のセルを、Search-Excel の結果と同じ形にしてブックにする
                $cells = New-Object System.Collections.Generic.List[object]
                for ($j = 0; $j -le $rows.Count; $j++) {
                    for ($i = 0; $i -lt $names.Count; $i++) {
                        if ($j -eq 0) { $text = $names[$i] } else { $text = [string]$rows[$j - 1].($names[$i]) }
                        if ($text -match '\S') { $cells.Add([pscustomobject]@{ File = $c.Name; Path = $c.FullName; Sheet = ''; Cell = ('{0}{1}' -f (ConvertTo-ColumnName ($i + 1)), ($j + 1)); Text = $text }) }
                    }
                }
                $book = @((ConvertTo-DesignBooks $cells).Values)[0]
                foreach ($sheet in @($book.Sheets.Values)) { $sheet.Numbers = $null }   # CSV は文字か数か分からない
                $more = & $OnNoTable $book
                if ($null -ne $more) { foreach ($r in $more) { $records.Add($r) }; continue }
            }
            Write-Warning ("{0}: {1}の列が見つかりません" -f $c.Name, $What)
            Add-ReadLog $ReadLog $What $c.Name '' $null 0 $null $Fields '表が見つかりません（必要な見出しの列がありません）'
            continue
        }
        $keyField = @($Key | Where-Object { $map[$_] })[0]
        $before = $records.Count
        $line = 1
        foreach ($r in $rows) {
            $line++
            $v = @{}
            foreach ($f in $map.Keys) { $v[$f] = [string]$r.($map[$f]) }
            if (-not ([string]$v[$keyField]).Trim()) { continue }
            $records.Add([pscustomobject]@{ Values = $v; Labels = $map; Columns = @{}; File = $c.Name; Path = $c.FullName; Sheet = ''; Row = $line; Column = 0; SheetCount = 1; Numbers = $null })
        }
        Add-ReadLog $ReadLog $What $c.Name '' 1 ($records.Count - $before) $map $Fields ''
    }
    return , $records
}

function Add-ReadLog {
    #     読み取り結果（どのファイル・シートの表を、どの見出しで何行読んだか）を ReadLog に足す。ReadLog が $null なら何もしない
    #       Map: 項目 → 読んだ見出し（表が見つからなければ $null）。Fields: 読もうとした項目
    param($ReadLog, [string] $What, [string] $File, [string] $Sheet, $HeaderRow, [int] $Rows, $Map, [string[]] $Fields, [string] $Note)
    if ($null -eq $ReadLog) { return }
    $found = New-Object System.Collections.Generic.List[string]
    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($f in $Fields) {
        if ($Map -and $Map[$f]) {
            if ($Map[$f] -eq (ConvertTo-Label $f)) { $found.Add($f) } else { $found.Add(('{0}（{1}）' -f $f, $Map[$f])) }
        }
        elseif ($Map) { $missing.Add($f) }
    }
    $ReadLog.Add([pscustomobject]@{ What = $What; File = $File; Sheet = $Sheet; HeaderRow = $HeaderRow; Rows = $Rows; Found = $found.ToArray(); Missing = $missing.ToArray(); Note = $Note })
}

function New-ReadLogSheet {
    #     読み取り結果のシート（Export-Workbook の 1 シートの定義）
    param($ReadLog)
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($l in $ReadLog) {
        $header = ''
        if ($null -ne $l.HeaderRow) { $header = [double]$l.HeaderRow }
        $rows.Add(@{ Values = @($l.What, $l.File, $l.Sheet, $header, [double]$l.Rows, ($l.Found -join '、'), ($l.Missing -join '、'), $l.Note) })
    }
    return @{ Name = '読み取り結果'; Columns = @(@{ Header = '種類'; Width = 12 }, @{ Header = 'ファイル'; Width = 30 }, @{ Header = 'シート'; Width = 16 }, @{ Header = '見出しの行'; Width = 9 }, @{ Header = '読んだ行数'; Width = 9 }, @{ Header = '読んだ項目（見出し）'; Width = 50 }, @{ Header = '見出しが無い項目'; Width = 30 }, @{ Header = '備考'; Width = 36 }); Rows = $rows }
}

function Write-ReadLogSummary {
    #     読み取り結果の要約を表示する（表が見つからないファイルと、見出しが無い項目）。
    #     備考のあるもののうち、行を読んだもの（レビューの記録票の形など）は読んだ表として数える
    param($ReadLog)
    foreach ($g in @($ReadLog | Group-InOrder What)) {
        $tables = @($g.Group | Where-Object { -not $_.Note -or $_.Rows -gt 0 })
        $files = @($tables | ForEach-Object { $_.File } | Select-Object -Unique)
        $notFound = @($g.Group | Where-Object { $_.Note -and $_.Rows -eq 0 -and $_.Note -ne $script:EvidenceReadLogNote } | ForEach-Object { $_.File } | Select-Object -Unique)
        $evidence = @($g.Group | Where-Object { $_.Note -eq $script:EvidenceReadLogNote } | ForEach-Object { $_.File } | Select-Object -Unique)
        $line = '読み取り（{0}）: {1} ファイル・{2} 行' -f $g.Name, $files.Count, (($tables | Measure-Object -Property Rows -Sum).Sum + 0)
        $missingCounts = [ordered]@{}
        foreach ($t in $tables) { foreach ($m in $t.Missing) { if (-not $missingCounts.Contains($m)) { $missingCounts[$m] = 0 }; $missingCounts[$m]++ } }
        if ($missingCounts.Count -gt 0) { $line += '。見出しが無い項目: ' + ((@($missingCounts.Keys | ForEach-Object { '{0}（{1}/{2} 表）' -f $_, $missingCounts[$_], $tables.Count })) -join '・') }
        Write-Host $line
        if ($notFound.Count -gt 0) { Write-Host ('  表が見つからないファイル: {0}' -f ($notFound -join '・')) }
        if ($evidence.Count -gt 0) { Write-Host ('  エビデンスのブックとみなしたファイル（フォルダかファイルの名前がテストID）: {0}' -f ($evidence -join '・')) }
    }
}

function Read-PhaseList {
    #     工程の CSV（工程・別名・摘出すべき工程）を読む。戻り値: @{ Name; Aliases（ConvertTo-Label 済み・大文字）; Expected; Index } の一覧（CSV の順）
    param([string] $FilePath)
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in (Read-CsvFile $FilePath @('工程', '別名', '摘出すべき工程') '工程の CSV')) {
        $name = ([string]$r.'工程').Trim()
        if (-not $name) { continue }
        $aliases = @(@($name) + @(([string]$r.'別名') -split '\|') | ForEach-Object { (ConvertTo-Label $_).ToUpperInvariant() } | Where-Object { $_ } | Sort-Object -Unique)
        $list.Add([pscustomobject]@{ Name = $name; Aliases = $aliases; Expected = ([string]$r.'摘出すべき工程').Trim(); Index = $list.Count })
    }
    if ($list.Count -eq 0) { throw "工程の CSV に工程がありません: $FilePath" }
    return , $list
}

function Resolve-PhaseName {
    #     工程の文字（「詳細設計レビュー」「UT」など）を、Read-PhaseList の工程にする。読めなければ $null
    param($PhaseList, [string] $Text)
    # 名前・別名と同じ文字（「コードレビュー」のように、レビューの付いた別名も）を先に探し、無ければ「レビュー」「工程」などを除いて探す
    $t = (ConvertTo-Label $Text).ToUpperInvariant()
    foreach ($p in $PhaseList) { if ($p.Aliases -contains $t) { return $p } }
    $t = $t -replace '(レビュー|工程|フェーズ|段階)$', ''
    if (-not $t) { return $null }
    foreach ($p in $PhaseList) { if ($p.Aliases -contains $t) { return $p } }
    # 英字だけの短い別名（UT・IT など）は完全一致だけ。日本語の別名は含んでいればよい（長い別名を優先）
    $best = $null; $bestLength = 0
    foreach ($p in $PhaseList) {
        foreach ($a in $p.Aliases) {
            if ($a -match '^[A-Z0-9]+$') { continue }
            if ($t.Contains($a) -and $a.Length -gt $bestLength) { $best = $p; $bestLength = $a.Length }
        }
    }
    return $best
}

function Read-SettingsFile {
    #     設定の CSV（項目・値）を、パラメーター → 値 にする。Path がフォルダなら、その中の FileName を読む。
    #       Keys: 項目 → @(パラメーター, 複数か, パスか)。値の相対パスは設定ファイルのフォルダからのパスとし、複数の値は | で区切る
    #       What: 設定の名前（メッセージ用）。Template: 写して使うひな形（見つからないときのメッセージ用）
    #     戻り値: @{ Settings = パラメーター → 値; BaseDir = 設定ファイルのフォルダ }
    param([string] $Path, [string] $FileName, $Keys, [string] $What, [string] $Template)
    $file = $Path
    if (Test-Path -LiteralPath $Path -PathType Container) { $file = Join-Path $Path $FileName }
    if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { throw "${What}ファイルが見つかりません: $file（$Template を写して書いてください）" }
    $file = (Resolve-Path -LiteralPath $file).ProviderPath
    $base = Split-Path -Path $file -Parent
    $settings = [ordered]@{}
    foreach ($r in (Read-CsvFile $file @('項目', '値') $What)) {
        $key = ([string]$r.'項目').Trim()
        $value = ([string]$r.'値').Trim()
        if (-not $key -or -not $value) { continue }
        if (-not $Keys.Contains($key)) { throw ("{0}に知らない項目があります: {1}（使える項目: {2}）: {3}" -f $What, $key, (@($Keys.Keys) -join '・'), $file) }
        $def = $Keys[$key]
        $values = @($value)
        if ($def[1]) { $values = @($value -split '\|' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
        if ($def[2]) {
            # Windows の区切り（\）で書いた相対パスを、ほかの OS でも読めるようにする
            if ([System.IO.Path]::DirectorySeparatorChar -eq '/') { $values = @($values | ForEach-Object { $_.Replace('\', '/') }) }
            $values = @($values | ForEach-Object { if ([System.IO.Path]::IsPathRooted($_)) { $_ } else { [System.IO.Path]::GetFullPath((Join-Path $base $_)) } })
        }
        if ($def[1]) { $settings[$def[0]] = [string[]]$values } else { $settings[$def[0]] = [string]$values[0] }
    }
    return [pscustomobject]@{ Settings = $settings; BaseDir = $base }
}

function Read-QualityReportConfig {
    #     品質評価の設定の CSV（項目・値）を、New-QualityReport.ps1 のパラメーター → 値 にする。
    #     Path がフォルダなら、その中の「品質評価の設定.csv」を読む。値の相対パスは設定ファイルのフォルダからのパスとし、
    #     | で区切って複数書ける。出力先が無ければ設定ファイルのフォルダの「品質報告」、プロジェクトが無ければそのフォルダの名前
    param([string] $Path)
    # 項目 → パラメーター・複数か・パスか
    $keys = [ordered]@{
        '出力先' = @('OutDir', $false, $true); 'タイトル' = @('Title', $false, $false); 'プロジェクト' = @('Project', $false, $false)
        '設計書' = @('DesignPath', $true, $true); '基本設計書' = @('BasicDesign', $true, $true); '指摘管理表' = @('Findings', $true, $true); 'AIレビュー' = @('AiReview', $true, $true); 'レビュー記録' = @('ReviewLog', $true, $true)
        'ページ数' = @('PageCsv', $false, $true); 'テスト仕様書' = @('TestPath', $true, $true); '障害管理表' = @('BugList', $true, $true)
        '要件一覧' = @('Requirement', $true, $true); '規模' = @('SizeCsv', $false, $true); '機能の対応表' = @('FunctionMap', $false, $true)
        'レビューの基準値' = @('ReviewLimits', $false, $true); 'テストの基準値' = @('TestLimits', $false, $true); '判定基準' = @('Criteria', $false, $true)
        '実績' = @('HistoryCsv', $false, $true)
    }
    $read = Read-SettingsFile $Path '品質評価の設定.csv' $keys '品質評価の設定' 'tools\quality-report\品質評価の設定_ひな形.csv'
    $settings = $read.Settings
    if (-not $settings.Contains('OutDir')) { $settings['OutDir'] = Join-Path $read.BaseDir '品質報告' }
    if (-not $settings.Contains('Project')) { $settings['Project'] = Split-Path -Path $read.BaseDir -Leaf }
    return $settings
}

function ConvertTo-ReportDay {
    #     報告の基準日の書き方を日付にする（読めなければ $null）。2026/10/23・令和8年10月23日などの日付か、曜日（金曜日・金曜・金・(金)）。
    #     曜日は、Today か、その前のいちばん近いその曜日（金曜日なら、金曜日に作れば今日、日曜日・月曜日に作れば前の金曜日）
    param([string] $Text, [datetime] $Today = (Get-Date).Date)
    $t = ([string]$Text).Normalize($script:Nfkc).Trim() -replace '^\((.*)\)$', '$1'
    if (-not $t) { return $null }
    $m = [regex]::Match($t, '^([日月火水木金土])(曜日?)?$')
    if ($m.Success) {
        $back = ([int]$Today.DayOfWeek - '日月火水木金土'.IndexOf($m.Groups[1].Value) + 7) % 7
        return $Today.Date.AddDays(-$back)
    }
    return ConvertTo-DateValue $t $Today
}

function Read-WeeklyReportConfig {
    #     週次報告の設定の CSV（項目・値）を、New-WeeklyReport.ps1 のパラメーター → 値 にする。
    #     Path がフォルダなら、その中の「週次報告の設定.csv」を読む。出力先が無ければ設定ファイルのフォルダの「週次報告」。
    #     基準日（日付か曜日）は日付にする（ConvertTo-ReportDay。曜日は今日か、その前のいちばん近いその曜日）
    param([string] $Path)
    $keys = [ordered]@{
        '出力先' = @('OutDir', $false, $true); 'タイトル' = @('Title', $false, $false); 'WBS' = @('Wbs', $true, $true); '休日' = @('Holidays', $false, $true)
        '指摘管理表' = @('Findings', $true, $true); '障害管理表' = @('BugList', $true, $true); '課題管理表' = @('IssueList', $true, $true); '工数実績' = @('EffortLog', $true, $true)
        '工数の単位' = @('Unit', $false, $false); '1日の時間' = @('HoursPerDay', $false, $false); '実績' = @('HistoryCsv', $false, $true)
        '基準日' = @('AsOf', $false, $false)
    }
    $read = Read-SettingsFile $Path '週次報告の設定.csv' $keys '週次報告の設定' 'tools\weekly-report\週次報告の設定_ひな形.csv'
    $settings = $read.Settings
    if (-not $settings.Contains('OutDir')) { $settings['OutDir'] = Join-Path $read.BaseDir '週次報告' }
    if ($settings.Contains('AsOf')) {
        $day = ConvertTo-ReportDay $settings['AsOf']
        if (-not $day) { throw ("週次報告の設定の基準日が読めません: {0}（2026/10/23 のような日付か、金曜日のような曜日を書いてください）" -f $settings['AsOf']) }
        $settings['AsOf'] = $day
    }
    return $settings
}

# 出力先のフォルダによく付ける名前（プロジェクトの名前にはしない）
$script:OutputFolderNames = @('品質報告', '品質評価', '報告', '出力', '結果', 'out', 'output', 'report', 'reports')

function Test-OutputFolderName {
    #     名前が、出力先のフォルダによく付ける名前（品質報告・出力 など）か
    param([string] $Name)
    $n = (ConvertTo-Label $Name).ToLowerInvariant()
    if (-not $n) { return $false }
    return @($script:OutputFolderNames | Where-Object { (ConvertTo-Label $_).ToLowerInvariant() -eq $n }).Count -gt 0
}

function Get-ProjectName {
    #     出力先のフォルダから、実績の CSV に書くプロジェクトの名前を決める。フォルダの名前。
    #     「品質報告」など出力先によく付ける名前なら、その上のフォルダ（案件のフォルダ）の名前にする
    #     （品質評価の設定ファイルの既定の出力先「<案件>\品質報告」と同じく、案件のフォルダの名前をプロジェクトにする）
    param([string] $Dir)
    $leaf = Split-Path -Path $Dir -Leaf
    if (Test-OutputFolderName $leaf) {
        $parent = Split-Path -Path $Dir -Parent
        if ($parent) {
            $up = Split-Path -Path $parent -Leaf
            if ($up -and $up -notmatch '[\\/:]') { return $up }
        }
    }
    return $leaf
}

function Find-QualityBook {
    #     フォルダの中の品質評価のブック（「品質評価」のシートがある xlsx）のうち、名前の日付（<タイトル>_yyyyMMdd）が一番新しいもの。
    #     日付が同じか、名前に日付が無いときは、更新日時の新しいもの（前の週のブックをあとで直して保存しても、今週のブックを選ぶ）。無ければ $null
    param([string] $Dir)
    $dateOf = { $m = [regex]::Match($_.BaseName, '_(\d{8})$'); if ($m.Success) { $m.Groups[1].Value } else { '' } }
    $files = @(Get-ChildItem -LiteralPath $Dir -Filter '*.xlsx' -File | Where-Object { $_.Name -notlike '~$*' } |
            Sort-Object @{ e = $dateOf; Descending = $true }, @{ e = 'LastWriteTime'; Descending = $true }, Name)
    foreach ($f in $files) {
        $pkg = Open-ZipPackage $f.FullName
        try { $hasSheet = (Get-WorkbookSheetParts $pkg).Sheets.Contains('品質評価') } finally { $pkg.Zip.Dispose() }
        if ($hasSheet) { return $f.FullName }
    }
    return $null
}

function Read-FunctionMap {
    #     機能の対応表の CSV（機能・別名・設計書。別名と設計書は | で区切って複数書ける）を、名前（ConvertTo-NameKey）→ 機能の名前 にする
    #     テスト仕様書・障害管理表・規模・設計書で機能の書き方が違うとき（SCR001 / 受注一覧 / DD02_画面設計書_SCR001_受注一覧 など）にそろえる
    param([string] $FilePath)
    $map = @{}
    if (-not $FilePath) { return $map }
    foreach ($r in (Read-CsvFile $FilePath @('機能') '機能の対応表')) {
        $name = ([string]$r.'機能').Trim()
        if (-not $name) { continue }
        $names = @($name)
        foreach ($col in @('別名', '設計書')) { if ($r.PSObject.Properties[$col]) { $names += @(([string]$r.$col) -split '\|' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) } }
        foreach ($n in $names) {
            $k = ConvertTo-NameKey $n
            if ($map.ContainsKey($k) -and $map[$k] -ne $name) { Write-Warning ("機能の対応表で「{0}」が 2 つの機能（{1}・{2}）にあります。先の行を使います: {3}" -f $n, $map[$k], $name, $FilePath); continue }
            $map[$k] = $name
        }
    }
    return $map
}

function Resolve-FunctionName {
    #     名前を機能の対応表の機能の名前にする（対応表に無ければ $null）
    param([hashtable] $Map, [string] $Name)
    if (-not $Map -or $Map.Count -eq 0 -or -not ([string]$Name).Trim()) { return $null }
    $k = ConvertTo-NameKey $Name
    if ($Map.ContainsKey($k)) { return $Map[$k] }
    # 版数の付いた設計書の名前（DD02_画面設計書_SCR001_受注一覧_v1.1.xlsx）は、版数を除いた名前でも探す
    $k = ConvertTo-DocNameKey $Name
    if ($k -and $Map.ContainsKey($k)) { return $Map[$k] }
    return $null
}

function Get-LeafName {
    #     名前からフォルダを除く（D:\設計書\基本設計書.xlsx・設計書/基本設計書.xlsx は「基本設計書.xlsx」）。
    #     「\」はいつもフォルダの区切り。「/」は、拡張子で終わる名前のときだけ区切りにする（「外部I/F設計書」はそのまま）。
    #     （文字列の .Split(@('\', '/')) は、PowerShell 7 では「\ /」の 1 つの区切りになって分けないので使わない）
    param([string] $Name)
    $n = @(([string]$Name).Trim() -split '\\')[-1]
    if ($n -match '\.[A-Za-z][A-Za-z0-9]{1,4}$') { $n = @($n -split '/')[-1] }
    return $n
}

function ConvertTo-NameKey {
    #     機能・設計書の名前を比べる形（フォルダと拡張子を除き、全角・半角と空白をそろえる）
    param([string] $Name)
    $n = Get-LeafName $Name
    if ($n -match '\.(xlsx|xlsm|xls|xlsb|csv|pdf|docx?)$') { $n = [System.IO.Path]::GetFileNameWithoutExtension($n) }
    return (ConvertTo-Label $n).ToUpperInvariant()
}

function ConvertTo-DocNameKey {
    #     設計書（ファイル）の名前を比べる形。ConvertTo-NameKey と同じく、フォルダと拡張子を除いて全角・半角と空白をそろえ、
    #     さらに版数（_v1.0・Ver1.0・第1.0版 など。Get-VersionlessName と同じ形）も除く。
    #     版を上げてファイル名の版数が変わっても（…_v1.0.xlsx → …_v1.1.xlsx）、指摘・バグ・規模の設計書を対応付けるため。
    #     機能・タスクの名前には使わない（名前の一部を版数として除かないように）
    param([string] $Name)
    $n = Get-LeafName $Name
    if ($n -match '\.(xlsx|xlsm|xls|xlsb|csv|pdf|docx?|docm|pptx?)$') { $n = [System.IO.Path]::GetFileNameWithoutExtension($n) }
    $n = (Get-VersionlessName $n) -replace '[_\-\s]*\{v\}', ''
    return (ConvertTo-Label $n).ToUpperInvariant()
}

function Get-OwnerKey {
    #     担当者の名前を比べる形（全角・半角と英字の大文字・小文字をそろえ、空白を除く。「山田 太郎」「山田　太郎」「山田太郎」は同じ人）。
    #     名前が空なら ''。この形でまとめ、表示には最初に出てきた書き方を使う（Measure-Effort.ps1・New-WeeklyReport.ps1）
    param([string] $Name)
    return (ConvertTo-Label $Name).ToUpperInvariant()
}

function Split-OwnerNames {
    #     担当の欄の名前（「山田、佐藤」「山田さん・佐藤さん」）を 1 人ずつに分け、後ろのさん・様・氏・くんを除く（空の名前は返さない。
    #     「お客様」「皆様」はそのまま）。「・」は、カタカナの名前の中（ジョン・スミス）なら区切りにしない（Export-ActionItems.ps1・New-WeeklyReport.ps1）
    param([string] $Text)
    $honorific = '\s*(さん|様|氏|くん)$'
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($part in ([string]$Text -split '\s*[、,，\uFF64]\s*')) {
        $pieces = @($part)
        if (($part.Trim() -replace $honorific, '') -notmatch '^[\p{IsKatakana}\uFF65-\uFF9F\s]+$') { $pieces = @($part -split '\s*[・\uFF65]\s*') }
        foreach ($p in $pieces) {
            $n = $p.Trim()
            $plain = ($n -replace $honorific, '').Trim()
            if ($plain -notmatch '^(お客|客|皆)$') { $n = $plain }
            if ($n) { $names.Add($n) }
        }
    }
    return $names.ToArray()
}

function ConvertTo-DateValue {
    #     日付の文字（2026/10/1・2026-10-01・2026年10月1日・令和8年10月1日・R8.10.1・10/1）を日付にする（無ければ $null）。
    #     年の無い日付（10/1・10月1日。後ろの曜日 (木)・（木）・(Thu) は読み飛ばす）は、AsOf の前後半年に入る年にする
    #     （AsOf が 1 月なら 12/28 は前の年、12 月なら 1/5 は次の年）
    param([string] $Text, [datetime] $AsOf = (Get-Date))
    # 元号の合字（㋿・㍻・㍼）は、Windows PowerShell 5.1 の NFKC では分けられないことがあるので先に置き換える
    $t = ([string]$Text).Replace('㋿', '令和').Replace('㍻', '平成').Replace('㍼', '昭和').Normalize($script:Nfkc).Trim()
    if (-not $t) { return $null }
    $m = [regex]::Match($t, '(\d{4})\s*[/\-.年]\s*(\d{1,2})\s*[/\-.月]\s*(\d{1,2})')
    try {
        if ($m.Success) { return New-Object DateTime ([int]$m.Groups[1].Value), ([int]$m.Groups[2].Value), ([int]$m.Groups[3].Value) }
        # 和暦（令和・平成・昭和と R・H・S。元年も）
        $m = [regex]::Match($t, '(令和|平成|昭和|(?<![A-Za-z])[RHSrhs])\s*(元|\d{1,2})\s*[/\-.年]\s*(\d{1,2})\s*[/\-.月]\s*(\d{1,2})')
        if ($m.Success) {
            $base = @{ '令' = 2018; 'R' = 2018; '平' = 1988; 'H' = 1988; '昭' = 1925; 'S' = 1925 }[$m.Groups[1].Value.Substring(0, 1).ToUpperInvariant()]
            $year = 1
            if ($m.Groups[2].Value -ne '元') { $year = [int]$m.Groups[2].Value }
            return New-Object DateTime ($base + $year), ([int]$m.Groups[3].Value), ([int]$m.Groups[4].Value)
        }
        $m = [regex]::Match($t, '^(\d{1,2})\s*[/月]\s*(\d{1,2})日?\s*(?:\(\s*(?:[月火水木金土日](?:曜日?)?|(?i:(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*\.?))\s*\))?$')
        if ($m.Success) {
            $month = [int]$m.Groups[1].Value; $day = [int]$m.Groups[2].Value
            $year = $AsOf.Year
            $d = New-Object DateTime $year, $month, $day
            if (($d - $AsOf).TotalDays -gt 183) { $year-- } elseif (($AsOf - $d).TotalDays -gt 183) { $year++ }
            return New-Object DateTime $year, $month, $day
        }
    }
    catch { }
    return $null
}

# 状態の文字のうち、終わっていないことを表すもの（「未完了」「未済」「未解決」「未終了」「完了待ち」「完了予定」「not done」「reopen」「差し戻し」など）。
# 「完了」「済」などを含んでいても、終わったものにしない
$script:OpenStatusPattern = '未(完了|済|クローズ|解決|対応|終了)|(完了|クローズ|解決|終了)(待ち|予定)|(?i:not\s*(done|closed?)|un(done|closed)|re-?open)|再オープン|差し?戻'

function Test-ClosedStatus {
    #     状態の文字（対応状況など）が、終わったもの（ClosedPattern に合い、「未完了」「完了待ち」などの打ち消しでない）か
    param([string] $Status, [string] $ClosedPattern)
    $s = ([string]$Status).Trim()
    if (-not $s -or $s -notmatch $ClosedPattern) { return $false }
    return $s -notmatch $script:OpenStatusPattern
}

# 障害の状態のうち、障害として数えないもの（取下げ・誤指摘・仕様どおり・重複・キャンセルなど）。
# 障害管理表を読むツール（Measure-TestQuality・Measure-DefectRemoval・Find-SimilarDefects・Measure-ReviewEffectiveness・New-WeeklyReport）で
# 同じものを除き、1 つの品質評価の中でバグの数が食い違わないようにする
$script:ExcludedBugStatusPattern = '取下げ|取り下げ|取消|取り消|却下|対象外|重複|仕様どおり|仕様通り|障害ではない|非障害|バグではない|誤指摘|キャンセル|cancel'

function Get-ExcludedBugPattern {
    #     障害として数えない状態の正規表現（状態の文字に -match で使う）
    return $script:ExcludedBugStatusPattern
}

function Write-DuplicateIdWarning {
    #     Read-HeaderRecords で読んだ行のうち、Field（障害ID など）の同じ番号が 2 つ以上のファイルにあれば知らせる。
    #     障害管理表を 2 つ置いた・ツールの結果を同じフォルダに保存したなどで、同じ障害を 2 回読んでいないかを確かめるため
    param($Records, [string] $Field, [string] $What)
    $files = @{}   # 番号 → ファイルのパス → ファイル名
    foreach ($r in $Records) {
        $id = @(ConvertTo-BugIds $r.Values[$Field])[0]
        if (-not $id) { continue }
        if (-not $files.ContainsKey($id)) { $files[$id] = [ordered]@{} }
        if (-not $files[$id].Contains($r.Path)) { $files[$id][$r.Path] = $r.File }
    }
    $ids = [string[]]@($files.Keys | Where-Object { $files[$_].Count -gt 1 })
    if ($ids.Count -eq 0) { return }
    [Array]::Sort($ids, [StringComparer]::Ordinal)
    $shown = @($ids | Select-Object -First 5 | ForEach-Object { '{0}（{1}）' -f $_, (@($files[$_].Values) -join '・') })
    $more = ''
    if ($ids.Count -gt 5) { $more = ' ほか {0} 件' -f ($ids.Count - 5) }
    Write-Warning ('{0}の同じ番号が、2 つ以上のファイルにあります: {1}{2}。同じ障害を 2 回読んでいないか（ツールの結果などを同じフォルダに置いていないか）確かめてください' -f $What, ($shown -join '、'), $more)
}

function Get-TestResultKind {
    #     テストの結果を OK・NG・保留・対象外・未実施にする（読めない値は未実施）
    param([string] $Text)
    $t = ([string]$Text).Normalize($script:Nfkc).Trim().ToUpperInvariant()
    if (-not $t) { return '未実施' }
    if ($t -match '^(OK|○|〇|◯|◎|✓|✔|☑|合格|PASS|良|済|実施済|確認済|完了)') { return 'OK' }
    if ($t -match '^(NG|×|✕|✖|✗|✘|☓|X$|不合格|FAIL|不可)') { return 'NG' }
    if ($t -match '^(対象外|-|―|N/?A|スキップ|SKIP|削除|欠番)') { return '対象外' }
    if ($t -match '保留|中断|ブロック|BLOCK') { return '保留' }
    return '未実施'
}

function ConvertTo-BugIds {
    #     バグ番号のセル（「B-001、B-002」「#12」など）を、比べる形の番号の並びにする
    param([string] $Text)
    return @(([string]$Text).Normalize($script:Nfkc) -split '[、,;/\s↵]+' | ForEach-Object { $_.Trim().TrimStart('#').ToUpperInvariant() } | Where-Object { $_ -and $_ -notmatch '^[-―]$' })
}

function ConvertTo-TestCases {
    #     Read-HeaderRecords で読んだテストケースの行に、機能を付ける。
    #     機能は、機能の列（グループの最初の行だけに書くことがあるので、空なら上の行の値）、
    #     無ければシート名（表のあるシートが複数のブック）かファイル名
    param($Records, [datetime] $AsOf = (Get-Date))
    $cases = New-Object System.Collections.Generic.List[object]
    $lastFunction = @{}
    foreach ($rec in $Records) {
        $v = $rec.Values
        $function = ([string]$v['機能']).Trim()
        $tableKey = $rec.Path + '|' + $rec.Sheet
        if ($rec.Labels['機能']) {
            if ($function) { $lastFunction[$tableKey] = $function }
            elseif ($lastFunction.ContainsKey($tableKey)) { $function = $lastFunction[$tableKey] }
        }
        if (-not $function) {
            if ($rec.SheetCount -gt 1) { $function = $rec.Sheet }
            else { $function = [System.IO.Path]::GetFileNameWithoutExtension($rec.File) }
        }
        $id = ([string]$v['テストID']).Trim()
        if (-not $id) { $id = '{0} 行目' -f $rec.Row }
        $cases.Add([pscustomobject]@{
            Function = $function; Key = (ConvertTo-NameKey $function); Id = $id; Kind = (Get-TestResultKind $v['結果'])
            Planned = (ConvertTo-DateValue $v['予定日'] $AsOf); Done = (ConvertTo-DateValue $v['実施日'] $AsOf); BugIds = @(ConvertTo-BugIds $v['バグ番号'])
            Process = ([string]$v['工程']).Trim(); HasBugColumn = [bool]$rec.Labels['バグ番号']; HasDoneColumn = [bool]$rec.Labels['実施日']
            Values = $v; Place = $rec
        })
    }
    return , $cases
}

function ConvertTo-CircledSuffix {
    #     数字の後ろの丸数字（UT-001①・UT-001 ② など）を「_1」「_2」にする（全角・半角をそろえると前の数字とつながり、UT-0011 になるため）
    param([string] $Text)
    return [regex]::Replace([string]$Text, '(?<=\d)\s*[①-⑳⑴-⒇⒈-⒛]', [System.Text.RegularExpressions.MatchEvaluator] { param($m) '_' + ($m.Value.Normalize($script:Nfkc) -replace '\D', '') })
}

function ConvertTo-CaseKey {
    #     テストID・シート名・ファイル名・目印を比べる形。全角・半角と大文字小文字をそろえ、前に付けた「■」「No.」「ケース」「テストID:」と
    #     空白を除き、数字の前の 0 を除く（UT-001 と UT-1、No.01 と 1 を同じにする）。数字の後ろの丸数字は「_1」「_2」にする
    param([string] $Text)
    $t = (ConvertTo-CircledSuffix $Text).Normalize($script:Nfkc).ToUpperInvariant().Trim()
    $t = $t -replace '^[■□●◆◇▼▽★☆※#【\[(]+\s*', ''
    $t = $t -replace '^(テストケース|テスト|ケース|試験|確認)?(ID|NO\.?|番号)?\s*[:.]?\s*(?=\d)', ''
    $t = $t -replace '^(テストケース|テスト|ケース|試験|確認)?(ID|NO\.?|番号)\s*:\s*', ''
    $t = ($t -replace '[】\])]+$', '') -replace '\s', ''
    $sb = New-Object System.Text.StringBuilder
    $i = 0
    while ($i -lt $t.Length) {
        if (-not [char]::IsDigit($t[$i])) { [void]$sb.Append($t[$i]); $i++; continue }
        $j = $i
        while ($j -lt $t.Length -and [char]::IsDigit($t[$j])) { $j++ }
        $digits = $t.Substring($i, $j - $i).TrimStart('0')
        if (-not $digits) { $digits = '0' }
        [void]$sb.Append($digits)
        $i = $j
    }
    return $sb.ToString()
}

function Get-EvidenceFilePaths {
    #     テスト仕様書の置き場所のファイルのうち、エビデンスの置き場所にあるもの（フォルダかファイルの名前が、ほかのファイルのケースの
    #     テストID のもの。UT-001\エビデンス.xlsx・UT-001.xlsx など）のフルパスの集合。その中の表（確認した項目の一覧など）はテストケースではない。
    #     分けたテスト仕様書（数字の名前のフォルダ・受注一覧_2.xlsx など）を除かないよう、名前はテストID そのもの（後ろの「_2」「(2)」を
    #     除いたものも）だけを見て、数字だけの名前は見ない
    #       Cases: ケース（ConvertTo-TestCases。Values のテストID と Place.Path を見る）。Paths: 確かめるファイル（省くとケースのあるファイル）
    param($Cases, [string[]] $Paths)
    $byKey = @{}   # テストID（ConvertTo-CaseKey）→ そのケースのあるファイルのパスの一覧
    foreach ($c in $Cases) {
        $k = ConvertTo-CaseKey ([string]$c.Values['テストID']).Trim()
        if (-not $k) { continue }
        if (-not $byKey.ContainsKey($k)) { $byKey[$k] = [System.Collections.Generic.List[string]]::new() }
        if (-not $byKey[$k].Contains($c.Place.Path)) { $byKey[$k].Add($c.Place.Path) }
    }
    $find = {
        param([string] $Name)
        if (([string]$Name).Normalize($script:Nfkc).Trim() -match '^\d+$') { return }
        $key = ConvertTo-CaseKey $Name
        foreach ($k in @($key, ($key -replace '[_\-(]\d+\)?$', ''))) { if ($k -and $byKey.ContainsKey($k)) { return $byKey[$k].ToArray() } }
    }
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    if ($byKey.Count -eq 0) { return , $set }
    if (-not $Paths) { $Paths = @($Cases | ForEach-Object { $_.Place.Path } | Select-Object -Unique) }
    foreach ($p in $Paths) {
        # フォルダの名前（ケースごとのフォルダ。UT-001\エビデンス.xlsx）、合わなければファイルの名前（UT-001.xlsx）
        $found = @(& $find ([System.IO.Path]::GetFileName([System.IO.Path]::GetDirectoryName($p))))
        if ($found.Count -eq 0) { $found = @(& $find ([System.IO.Path]::GetFileNameWithoutExtension($p))) }
        if (@($found | Where-Object { $_ -ne $p }).Count -gt 0) { [void]$set.Add($p) }
    }
    return , $set
}

# 読み取り結果の備考（エビデンスのブックとみなし、テスト仕様書として読まなかったファイル。Write-ReadLogSummary で分けて出す）
$script:EvidenceReadLogNote = 'エビデンスのブックとみなし、テスト仕様書として読みません（フォルダかファイルの名前が、ほかのファイルのテストID）'

function Remove-EvidenceCases {
    #     ケース（ConvertTo-TestCases）から、エビデンスの置き場所にあるファイル（Get-EvidenceFilePaths）のケースを除く。
    #     読み取り結果（ReadLog）のそのファイルの行は、エビデンスとみなしたことを書いた行にする（同じ名前のファイルに残すケースがあれば、そのまま）。
    #     戻り値: 残したケースの一覧
    param($Cases, $ReadLog)
    $evidence = Get-EvidenceFilePaths $Cases
    if ($evidence.Count -eq 0) { return , $Cases }
    $kept = [System.Collections.Generic.List[object]]::new()
    $evidenceNames = [System.Collections.Generic.List[string]]::new()
    foreach ($c in $Cases) {
        if (-not $evidence.Contains($c.Place.Path)) { $kept.Add($c) }
        elseif (-not $evidenceNames.Contains($c.Place.File)) { $evidenceNames.Add($c.Place.File) }
    }
    if ($null -ne $ReadLog) {
        $specNames = @($kept | ForEach-Object { $_.Place.File })
        $notes = [ordered]@{}
        foreach ($l in @($ReadLog | Where-Object { $evidenceNames -contains $_.File -and $specNames -notcontains $_.File })) {
            [void]$ReadLog.Remove($l)
            $notes[('{0}|{1}' -f $l.What, $l.File)] = $l
        }
        foreach ($l in $notes.Values) { Add-ReadLog $ReadLog $l.What $l.File '' $null 0 $null @() $script:EvidenceReadLogNote }
    }
    return , $kept
}

# ---------------------------------------------------------------- セルの塗りつぶしを読む（Compare-Excel の -CompareFormat・Measure-Progress のガントチャート）


$script:ThemeColorNames = @('背景1', 'テキスト1', '背景2', 'テキスト2', 'アクセント1', 'アクセント2', 'アクセント3', 'アクセント4', 'アクセント5', 'アクセント6', 'ハイパーリンク', '表示済みのハイパーリンク')
# 既定のカラーパレット（indexed の 0～63。64・65 はシステムの前景色・背景色）
$script:IndexedColors = @(
    '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
    '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
    '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
    '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
    '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
    '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
    '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
    '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333')
# Excel の「標準の色」と黒・白は名前で表す
$script:ColorNames = @{
    'C00000' = '濃い赤'; 'FF0000' = '赤'; 'FFC000' = 'オレンジ'; 'FFFF00' = '黄'; '92D050' = '薄い緑'
    '00B050' = '緑'; '00B0F0' = '薄い青'; '0070C0' = '青'; '002060' = '濃い青'; '7030A0' = '紫'
    '000000' = '黒'; 'FFFFFF' = '白'
}

function Get-IndexedColors {
    #     番号で指定する色（indexed）の既定の並び（RRGGBB）
    return $script:IndexedColors
}

function Get-ColorText {
    #     色の指定（rgb / theme / indexed / auto）を「赤」「#1F4E79」「アクセント1 +40%」のような文字にする。自動は ''
    param([string] $Rgb, [string] $Theme, [string] $Indexed, [string] $Tint, [string] $Auto)

    if ($Auto -eq '1' -or $Auto -eq 'true') { return '' }
    $n = 0
    $hex = $null
    if ($Rgb -and $Rgb.Length -ge 6) { $hex = $Rgb.Substring($Rgb.Length - 6).ToUpperInvariant() }
    elseif ($Indexed -and [int]::TryParse($Indexed, [ref]$n)) {
        if ($n -ge $script:IndexedColors.Count) { return '' }
        $hex = $script:IndexedColors[$n]
    }
    elseif ($Theme -and [int]::TryParse($Theme, [ref]$n)) {
        $name = "テーマの色$n"
        if ($n -lt $script:ThemeColorNames.Count) { $name = $script:ThemeColorNames[$n] }
        $tint = 0.0
        if ($Tint -and [double]::TryParse($Tint, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$tint) -and [math]::Abs($tint) -ge 0.005) {
            # 正は明るく、負は暗くした色
            $sign = ''
            if ($tint -gt 0) { $sign = '+' }
            $name += ' {0}{1}%' -f $sign, [math]::Round($tint * 100)
        }
        return $name
    }
    if (-not $hex) { return '' }
    if ($script:ColorNames.ContainsKey($hex)) { return $script:ColorNames[$hex] }
    return "#$hex"
}

function Get-FillText {
    #     styles.xml の塗りつぶし（fill の要素）を「黄」「#FFC7CE」「アクセント1 +40%」「赤（模様 lightGray）」「グラデーション」の形にする。
    #     塗りつぶし無し（none・gray125）は ''
    param($Fill)
    $pf = $Fill.SelectSingleNode("*[local-name()='patternFill']")
    if ($pf) {
        $type = $pf.GetAttribute('patternType')
        if (-not $type -or $type -eq 'none' -or $type -eq 'gray125') { return '' }
        $text = ''
        $fg = $pf.SelectSingleNode("*[local-name()='fgColor']")
        if ($fg) { $text = Get-ColorText $fg.GetAttribute('rgb') $fg.GetAttribute('theme') $fg.GetAttribute('indexed') $fg.GetAttribute('tint') $fg.GetAttribute('auto') }
        if (-not $text) { $text = '自動' }
        if ($type -ne 'solid') { $text += "（模様 $type）" }
        return $text
    }
    if ($Fill.SelectSingleNode("*[local-name()='gradientFill']")) { return 'グラデーション' }
    return ''
}

function Read-StyleFills {
    #     styles.xml の cellXfs を読み、スタイル番号ごとの塗りつぶし（Get-FillText。無ければ ''）を返す
    param($Package, [string] $PartName)
    $result = New-Object System.Collections.Generic.List[string]
    if (-not $PartName) { return , $result }
    $doc = Read-PartXml -Package $Package -PartName $PartName
    if ($null -eq $doc) { return , $result }
    $fills = New-Object System.Collections.Generic.List[string]
    foreach ($fill in $doc.SelectNodes("//*[local-name()='fills']/*[local-name()='fill']")) { $fills.Add((Get-FillText $fill)) }
    foreach ($xf in $doc.SelectNodes("//*[local-name()='cellXfs']/*[local-name()='xf']")) {
        $fillId = 0
        [void][int]::TryParse($xf.GetAttribute('fillId'), [ref]$fillId)
        if ($fillId -lt $fills.Count) { $result.Add($fills[$fillId]) } else { $result.Add('') }
    }
    return , $result
}

function Read-SheetFills {
    #     ワークシートの Rows の行・FromCol～ToCol の列のセルの塗りつぶし（Read-StyleFills の文字）を読む。
    #     セルの要素が無いところは、行のスタイル（行全体を塗ったとき）か列のスタイル（列全体を塗ったとき）を見る。条件付き書式の色は見ない。
    #     戻り値: 行番号 → @{ 列番号 → 塗りつぶし }（塗りつぶしの無いセルは含めない）
    param($Package, [string] $PartName, $Fills, [int[]] $Rows, [int] $FromCol, [int] $ToCol)

    $want = @{}
    foreach ($r in $Rows) { $want[$r] = $true }
    $cellStyles = @{}; $rowStyles = @{}; $colStyles = @{}
    $reader = New-PartXmlReader -Package $Package -PartName $PartName
    if ($null -ne $reader) {
        try {
            $row = 0; $col = 0; $inRow = $false; $s = 0
            while ($reader.Read()) {
                if ($reader.NodeType -eq [System.Xml.XmlNodeType]::EndElement) {
                    # 行・列のスタイルとセルは sheetData までにある
                    if ($reader.LocalName -eq 'sheetData') { break }
                    continue
                }
                if ($reader.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
                $name = $reader.LocalName
                if ($name -eq 'c') {
                    if (-not $inRow) { continue }
                    $ref = $reader.GetAttribute('r')
                    # r 属性を省略するツールで作られたファイル向けに位置を数える
                    if ($ref) { $col = Get-ColumnIndex $ref } else { $col++ }
                    if ($col -lt $FromCol -or $col -gt $ToCol) { continue }
                    $s = 0
                    [void][int]::TryParse([string]$reader.GetAttribute('s'), [ref]$s)
                    $cellStyles[$row][$col] = $s
                }
                elseif ($name -eq 'row') {
                    $r = $reader.GetAttribute('r')
                    if ($r) { $row = [int]$r } else { $row++ }
                    $col = 0
                    $inRow = $want.ContainsKey($row)
                    if (-not $inRow) { continue }
                    $cellStyles[$row] = @{}
                    $custom = $reader.GetAttribute('customFormat')
                    if (($custom -eq '1' -or $custom -eq 'true') -and [int]::TryParse([string]$reader.GetAttribute('s'), [ref]$s)) { $rowStyles[$row] = $s }
                }
                elseif ($name -eq 'col') {
                    $min = 0; $max = 0
                    if (-not [int]::TryParse([string]$reader.GetAttribute('style'), [ref]$s)) { continue }
                    [void][int]::TryParse([string]$reader.GetAttribute('min'), [ref]$min)
                    [void][int]::TryParse([string]$reader.GetAttribute('max'), [ref]$max)
                    for ($c = [math]::Max($min, $FromCol); $c -le [math]::Min($max, $ToCol); $c++) { $colStyles[$c] = $s }
                }
            }
        }
        finally { $reader.Dispose() }
    }

    $result = @{}
    foreach ($r in $Rows) {
        $line = @{}
        $cells = $cellStyles[$r]
        $styleOf = @{}
        if ($rowStyles.ContainsKey($r)) { for ($c = $FromCol; $c -le $ToCol; $c++) { $styleOf[$c] = $rowStyles[$r] } }
        else { foreach ($c in $colStyles.Keys) { $styleOf[$c] = $colStyles[$c] } }
        if ($cells) { foreach ($c in $cells.Keys) { $styleOf[$c] = $cells[$c] } }
        foreach ($c in $styleOf.Keys) {
            $st = $styleOf[$c]
            if ($st -ge 0 -and $st -lt $Fills.Count -and $Fills[$st]) { $line[$c] = $Fills[$st] }
        }
        $result[$r] = $line
    }
    return $result
}

# ---------------------------------------------------------------- シートの XML のセルを書き換える


function Get-WorkbookSheetParts {
    #     ブックのパーツ名と、シート名 → シートのパーツ名（シートの順）。StylesPart はスタイル（styles.xml）のパーツ名（無ければ $null）。
    #     Doc はブックの XML、Rels はブックのリレーション（もう一度読まなくて済むように返す）
    param($Package)
    $wbPart = @((Get-PartRelationships -Package $Package -PartName '') | Where-Object { $_.Kind -eq 'officeDocument' })[0].Target
    $wb = Read-PartXml -Package $Package -PartName $wbPart
    $rels = Get-PartRelationships -Package $Package -PartName $wbPart
    $sheets = [ordered]@{}
    foreach ($s in $wb.SelectNodes("//*[local-name()='sheet']")) {
        $rid = Get-RelationshipIdAttribute $s
        $t = @($rels | Where-Object { $_.Id -eq $rid })[0]
        if ($t) { $sheets[$s.GetAttribute('name')] = $t.Target }
    }
    $styles = @($rels | Where-Object { $_.Kind -eq 'styles' })[0]
    $stylesPart = $null
    if ($styles) { $stylesPart = $styles.Target }
    return [pscustomobject]@{ WorkbookPart = $wbPart; Sheets = $sheets; StylesPart = $stylesPart; Doc = $wb; Rels = $rels }
}

function Get-XmlChildElements {
    param($Node, [string] $LocalName)
    return @($Node.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element -and $_.LocalName -eq $LocalName })
}

function Get-SheetRowElement {
    #     行の要素（無ければ $null。-Create なら行番号の順の位置に作り、TemplateRow の属性（高さなど）を写す）
    param([System.Xml.XmlDocument] $Doc, [int] $Row, [switch] $Create, $TemplateRow)
    $sheetData = @(Get-XmlChildElements $Doc.DocumentElement 'sheetData')[0]
    $n = 0; $next = $null
    foreach ($el in (Get-XmlChildElements $sheetData 'row')) {
        $r = $el.GetAttribute('r')
        if ($r) { $n = [int]$r } else { $n++; $el.SetAttribute('r', [string]$n) }
        if ($n -eq $Row) { return $el }
        if ($n -gt $Row -and -not $next) { $next = $el }
    }
    if (-not $Create) { return $null }
    $new = $Doc.CreateElement($sheetData.Prefix, 'row', $sheetData.NamespaceURI)
    # 属性は名前空間ごと写す（Excel が書く x14ac:dyDescent の接頭辞を落とすと、Excel が修復を求める）
    if ($TemplateRow) { foreach ($a in @($TemplateRow.Attributes)) { if ($a.Name -ne 'r') { [void]$new.Attributes.Append($a.Clone()) } } }
    $new.SetAttribute('r', [string]$Row)
    if ($next) { [void]$sheetData.InsertBefore($new, $next) } else { [void]$sheetData.AppendChild($new) }
    return $new
}

function Get-SheetCellElement {
    #     セルの要素（無ければ $null。-Create なら列の順の位置に作る）
    param([System.Xml.XmlDocument] $Doc, $RowElement, [int] $Row, [int] $Col, [switch] $Create, [string] $Style)
    $n = 0; $next = $null; $found = $null
    foreach ($c in (Get-XmlChildElements $RowElement 'c')) {
        $ref = $c.GetAttribute('r')
        if ($ref) { $n = Get-ColumnIndex $ref } else { $n++; $c.SetAttribute('r', ('{0}{1}' -f (ConvertTo-ColumnName $n), $Row)) }
        if ($n -eq $Col) { $found = $c }
        elseif ($n -gt $Col -and -not $next) { $next = $c }
    }
    if ($found -or -not $Create) { return $found }
    $new = $Doc.CreateElement($RowElement.Prefix, 'c', $RowElement.NamespaceURI)
    $new.SetAttribute('r', ('{0}{1}' -f (ConvertTo-ColumnName $Col), $Row))
    if ($Style) { $new.SetAttribute('s', $Style) }
    if ($next) { [void]$RowElement.InsertBefore($new, $next) } else { [void]$RowElement.AppendChild($new) }
    return $new
}

function Test-NumericCellElement {
    #     数値のセル（日付のシリアル値など）か
    param($Cell)
    if (-not $Cell) { return $false }
    $t = $Cell.GetAttribute('t')
    return (-not $t -or $t -eq 'n') -and @(Get-XmlChildElements $Cell 'v').Count -gt 0
}

function Set-SheetCellValue {
    #     セルの値を書き換える（文字はセル内の文字列、数は数値、$null は空。書式 s はそのまま。数式は消える）
    param([System.Xml.XmlDocument] $Doc, $Cell, $Value)
    foreach ($child in @($Cell.ChildNodes)) { [void]$Cell.RemoveChild($child) }
    if ($null -eq $Value) { $Cell.RemoveAttribute('t'); return }
    if ($Value -is [double] -or $Value -is [int] -or $Value -is [long] -or $Value -is [decimal]) {
        $Cell.RemoveAttribute('t')
        $v = $Doc.CreateElement($Cell.Prefix, 'v', $Cell.NamespaceURI)
        $v.InnerText = ([double]$Value).ToString('R', $invariant)
        [void]$Cell.AppendChild($v)
        return
    }
    $Cell.SetAttribute('t', 'inlineStr')
    $is = $Doc.CreateElement($Cell.Prefix, 'is', $Cell.NamespaceURI)
    $t = $Doc.CreateElement($Cell.Prefix, 't', $Cell.NamespaceURI)
    [void]$t.SetAttribute('space', 'http://www.w3.org/XML/1998/namespace', 'preserve')
    $t.InnerText = [string]$Value
    [void]$is.AppendChild($t)
    [void]$Cell.AppendChild($is)
}

function Copy-SheetRowMerges {
    #     もとの行の結合（1 行の中だけのもの）を新しい行にも付ける
    param([System.Xml.XmlDocument] $Doc, [int] $FromRow, [int] $ToRow)
    $merges = @(Get-XmlChildElements $Doc.DocumentElement 'mergeCells')[0]
    if (-not $merges) { return }
    $ranges = New-Object System.Collections.Generic.List[object]
    foreach ($mc in (Get-XmlChildElements $merges 'mergeCell')) {
        $m = [regex]::Match($mc.GetAttribute('ref'), '^([A-Z]+)(\d+):([A-Z]+)(\d+)$')
        if ($m.Success) { $ranges.Add([pscustomobject]@{ C1 = (Get-ColumnIndex $m.Groups[1].Value); R1 = [int]$m.Groups[2].Value; C2 = (Get-ColumnIndex $m.Groups[3].Value); R2 = [int]$m.Groups[4].Value }) }
    }
    $added = 0
    foreach ($g in @($ranges | Where-Object { $_.R1 -eq $FromRow -and $_.R2 -eq $FromRow })) {
        $overlap = @($ranges | Where-Object { $_.R1 -le $ToRow -and $_.R2 -ge $ToRow -and $_.C1 -le $g.C2 -and $_.C2 -ge $g.C1 }).Count -gt 0
        if ($overlap) { continue }
        $mc = $Doc.CreateElement($merges.Prefix, 'mergeCell', $merges.NamespaceURI)
        $mc.SetAttribute('ref', ('{0}{2}:{1}{2}' -f (ConvertTo-ColumnName $g.C1), (ConvertTo-ColumnName $g.C2), $ToRow))
        [void]$merges.AppendChild($mc)
        $added++
    }
    if ($added -gt 0 -and $merges.HasAttribute('count')) { $merges.SetAttribute('count', [string]((Get-XmlChildElements $merges 'mergeCell').Count)) }
}

function Update-SheetDimension {
    #     シートの使用範囲（dimension）を、Row 行目まで広げる
    param([System.Xml.XmlDocument] $Doc, [int] $Row)
    $dim = @(Get-XmlChildElements $Doc.DocumentElement 'dimension')[0]
    if (-not $dim) { return }
    $m = [regex]::Match($dim.GetAttribute('ref'), '^([A-Z]+\d+):([A-Z]+)(\d+)$')
    if ($m.Success -and [int]$m.Groups[3].Value -lt $Row) { $dim.SetAttribute('ref', ('{0}:{1}{2}' -f $m.Groups[1].Value, $m.Groups[2].Value, $Row)) }
}

function Get-NameVersion {
    #     ファイル名・フォルダ名の版数（_v1.2・Ver1.2・第1.2版）を比べられる形（System.Version）にする。版数が無ければ $null。
    #     「第2回」「第3章」は版数にしない
    param([string] $Name)
    $m = [regex]::Match($Name.Normalize($script:Nfkc).ToLowerInvariant(), '(?<![a-z])v(?:er)?\.?\s*(\d+(?:\.\d+){0,3})|第\s*(\d+(?:\.\d+){0,3})\s*版')
    if (-not $m.Success) { return $null }
    $text = $m.Groups[1].Value
    if (-not $text) { $text = $m.Groups[2].Value }
    $parts = @($text.Split('.') | ForEach-Object { [int]$_ })
    while ($parts.Count -lt 4) { $parts += 0 }
    return New-Object System.Version($parts[0], $parts[1], $parts[2], $parts[3])
}

function Get-NameVersionText {
    #     ファイル名・フォルダ名の版数の部分（v1.2・Ver1.2・第1.2版）。版数が無ければ名前（拡張子を除く）
    param([string] $Name)
    $m = [regex]::Match($Name, '(?<![A-Za-z])[vVｖＶ](?:[eE][rR])?\.?\s*[\d０-９]+(?:[.．][\d０-９]+){0,3}|第\s*[\d０-９]+(?:[.．][\d０-９]+){0,3}\s*版')
    if ($m.Success) { return $m.Value.Trim() }
    return [System.IO.Path]::GetFileNameWithoutExtension($Name)
}

function Get-VersionlessName {
    #     ファイル名（相対パス）から版数（_v1.0・Ver1.0・第1.0版 など）を除いた形（版数だけが違うファイルどうしを対応付けるため）
    param([string] $Name)
    return [regex]::Replace($Name.Normalize($script:Nfkc).ToLowerInvariant(), '(?<![a-z])v(?:er)?\.?\s*\d+(?:\.\d+)*(?:版)?|第\s*\d+(?:\.\d+)*\s*版', '{v}')
}

function Get-OldNewOrder {
    #     2 つのパス（ファイルどうしか、フォルダどうし）を旧・新の順に並べる（「送る」の差分と、画面の旧・新の欄）。
    #     ファイル: 両方の名前に版数があって違えば版数で（Get-NameVersion）、そうでなければ更新日時で決める。
    #     フォルダ: 名前の版数（納品\v1.0・納品\v1.1）→ 中のファイルの版数（版数だけが違うファイルの組で、新しい版の多い方を新に）→
    #       中でいちばん新しいファイルの更新日時、の順に決める。フォルダそのものの更新日時は使わない（旧のフォルダのファイルを Excel で開くだけで、
    #       「~$」のファイルができて消え、フォルダの更新日時が新しくなるため）。「~$」で始まるファイルは見ない。
    #     戻り値: Old・New（パス）・Swapped（入れ替えたか）・Rule（決め方の説明）・ByTime（更新日時で決めたか）
    param([string] $First, [string] $Second)
    $a = Get-Item -LiteralPath $First
    $b = Get-Item -LiteralPath $Second
    $swap = $false; $rule = ''; $byTime = $false
    $va = Get-NameVersion $a.Name
    $vb = Get-NameVersion $b.Name
    if ($null -ne $va -and $null -ne $vb -and $va -ne $vb) {
        $swap = $va -gt $vb
        $rule = '名前の版数'
    }
    elseif ($a.PSIsContainer -and $b.PSIsContainer) {
        # フォルダの中の Excel・Word のファイル（Compare-Excel.ps1 で比べるもの）
        $extensions = @('.xlsx', '.xlsm', '.xltx', '.xltm', '.xls', '.xlsb', '.docx', '.docm')
        $sides = @(foreach ($item in @($a, $b)) {
                $root = $item.FullName.TrimEnd('\', '/')
                $files = @(Get-ChildItem -LiteralPath $root -File -Recurse -ErrorAction SilentlyContinue | Where-Object { $extensions -contains $_.Extension.ToLowerInvariant() -and -not $_.Name.StartsWith('~$') })
                # 版数を除いた相対パス → いちばん大きい版数
                $versions = @{}
                foreach ($f in $files) {
                    $v = Get-NameVersion $f.Name
                    if ($null -eq $v) { continue }
                    $k = Get-VersionlessName $f.FullName.Substring($root.Length).TrimStart('\', '/')
                    if (-not $versions.ContainsKey($k) -or $versions[$k] -lt $v) { $versions[$k] = $v }
                }
                $latest = $null
                if ($files.Count -gt 0) { $latest = @($files | Sort-Object LastWriteTime)[-1].LastWriteTime }
                [pscustomobject]@{ Versions = $versions; Latest = $latest; Count = $files.Count }
            })
        $newerA = 0; $newerB = 0
        foreach ($k in $sides[0].Versions.Keys) {
            if (-not $sides[1].Versions.ContainsKey($k)) { continue }
            if ($sides[0].Versions[$k] -gt $sides[1].Versions[$k]) { $newerA++ }
            elseif ($sides[0].Versions[$k] -lt $sides[1].Versions[$k]) { $newerB++ }
        }
        if ($newerA -ne $newerB) {
            $swap = $newerA -gt $newerB
            $rule = 'フォルダの中のファイルの版数（版数の違うファイル {0} 組のうち {1} 組）' -f ($newerA + $newerB), [math]::Max($newerA, $newerB)
        }
        else {
            # 中にファイルが無いフォルダは、フォルダの更新日時
            $ta = $sides[0].Latest; if ($null -eq $ta) { $ta = $a.LastWriteTime }
            $tb = $sides[1].Latest; if ($null -eq $tb) { $tb = $b.LastWriteTime }
            $swap = $ta -gt $tb
            $byTime = $true
            $times = @($ta, $tb | ForEach-Object { $_.ToString('yyyy/MM/dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture) })
            if ($swap) { [array]::Reverse($times) }
            $rule = 'フォルダの中でいちばん新しいファイルの更新日時（旧 {0}・新 {1}）' -f $times[0], $times[1]
        }
    }
    else {
        $swap = $a.LastWriteTime -gt $b.LastWriteTime
        $byTime = $true
        $rule = '更新日時'
    }
    $old = $a.FullName; $new = $b.FullName
    if ($swap) { $old = $b.FullName; $new = $a.FullName }
    return [pscustomobject]@{ Old = $old; New = $new; Swapped = [bool]$swap; Rule = $rule; ByTime = $byTime }
}

function ConvertTo-ExcelDate {
    #     日付を Excel のシリアル値にする
    param([datetime] $Date)
    return [double]($Date.Date - [datetime]'1899-12-30').TotalDays
}

function Set-FullCalcOnLoad {
    #     workbook.xml の文字列に、開いたときに再計算させる指定（calcPr fullCalcOnLoad="1"）を付ける
    param([string] $WorkbookXml)
    $px = [regex]::Match($WorkbookXml, '<(\w+:)?workbook\b').Groups[1].Value
    $calc = [regex]::Match($WorkbookXml, ('<{0}calcPr\b[^>]*?/?>' -f $px))
    if ($calc.Success) {
        $tag = $calc.Value
        if ($tag -match '\sfullCalcOnLoad="[^"]*"') { $tag = $tag -replace '\sfullCalcOnLoad="[^"]*"', ' fullCalcOnLoad="1"' }
        elseif ($tag.EndsWith('/>')) { $tag = $tag.Substring(0, $tag.Length - 2).TrimEnd() + ' fullCalcOnLoad="1"/>' }
        else { $tag = $tag.Substring(0, $tag.Length - 1) + ' fullCalcOnLoad="1">' }
        return $WorkbookXml.Substring(0, $calc.Index) + $tag + $WorkbookXml.Substring($calc.Index + $calc.Length)
    }
    # calcPr は definedNames の後、oleSize などの前に置く
    $after = [regex]::Match($WorkbookXml, ('<{0}(?:oleSize|customWorkbookViews|pivotCaches|smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)\b' -f $px))
    $at = $WorkbookXml.LastIndexOf(('</{0}workbook>' -f $px))
    if ($after.Success) { $at = $after.Index }
    return $WorkbookXml.Substring(0, $at) + ('<{0}calcPr fullCalcOnLoad="1"/>' -f $px) + $WorkbookXml.Substring($at)
}

# ---------------------------------------------------------------- 数式・ヘッダー／フッター


# 数式の中のセル参照（A1・$A$1・A:A・1:1）。文字列（"..."）・シート名（'...'）・テーブルの列名（[...]）は飛ばす。
# 関数名（LOG10( など）や、シート名（Sheet1! など）の一部には一致させない
$script:FormulaRefRx = New-Object System.Text.RegularExpressions.Regex(
    '"(?:[^"]|"")*"|''(?:[^'']|'''')*''|\[[^\]]*\]|(?<![A-Za-z0-9_.$])(?:(\$?)([A-Z]{1,3})(\$?)(\d+)|(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})|(\$?)(\d+):(\$?)(\d+))(?![A-Za-z0-9_.(!])')

# 数式を、文字列（t）・エラー値・シート名（q は '…'、s はそのまま、x は外部参照の番号）・テーブルの [ ]・名前（n。z は前に付く [0]!）に分ける
$script:FormulaTokenRx = & {
    $c = '[^\s''"!\[\](){},;:=<>+\-*/^&%#$@~|`]'
    New-Object System.Text.RegularExpressions.Regex((
            '(?<t>"(?:[^"]|"")*")' +
            '|#[A-Z0-9/_]+[!?]?' +
            '|(?<q>''(?:[^'']|'''')+'')!' +
            '|(?<z>\[0\]!)(?<n>' + $c + '+)' +
            '|\[(?<x>\d+)\](?<s>' + $c + '+(?::' + $c + '+)?)?!' +
            '|(?<![$]|' + $c + ')(?<s>' + $c + '+(?::' + $c + '+)?)!' +
            '|\[(?:''.|[^\[\]'']|(?<o>\[)|(?<-o>\]))*(?(o)(?!))\]' +
            '|(?<![$!]|' + $c + ')(?<n>' + $c + '+)'))
}

function Get-FormulaTokenRx {
    #     数式の中のシート名・名前を書き換えるときに使う正規表現（上の FormulaTokenRx）
    return $script:FormulaTokenRx
}

function Move-FormulaReference {
    #     数式の相対参照を RowOffset 行・ColumnOffset 列ずらす（$ の付いた行・列はずらさない）。
    #     共有数式（Excel が数式をコピーしたときの保存形式。先頭のセルにだけ数式があり、写しのセルには数式が無い）の、
    #     写しのセルの数式を求めるのに使う。シートの外に出た参照は #REF! にする
    param([string] $Formula, [int] $RowOffset, [int] $ColumnOffset)

    if ($RowOffset -eq 0 -and $ColumnOffset -eq 0) { return $Formula }
    return $script:FormulaRefRx.Replace($Formula, {
        param($m)
        $g = $m.Groups
        # 列（C）・行（R）の並び。A1 は列と行を区切らずにつなげ、A:B・1:2 は : でつなげる
        $parts = New-Object System.Collections.Generic.List[string]
        if ($g[2].Success) { $parts.Add('C' + $g[1].Value + $g[2].Value); $parts.Add('R' + $g[3].Value + $g[4].Value); $sep = '' }
        elseif ($g[6].Success) { $parts.Add('C' + $g[5].Value + $g[6].Value); $parts.Add('C' + $g[7].Value + $g[8].Value); $sep = ':' }
        elseif ($g[10].Success) { $parts.Add('R' + $g[9].Value + $g[10].Value); $parts.Add('R' + $g[11].Value + $g[12].Value); $sep = ':' }
        else { return $m.Value }
        $out = New-Object System.Text.StringBuilder
        for ($i = 0; $i -lt $parts.Count; $i++) {
            $p = $parts[$i]
            if ($i -gt 0) { [void]$out.Append($sep) }
            if ($p.Substring(1, 1) -eq '$') { [void]$out.Append($p.Substring(1)); continue }
            if ($p[0] -eq 'C') {
                $c = (Get-ColumnIndex $p.Substring(1)) + $ColumnOffset
                if ($c -lt 1 -or $c -gt 16384) { return '#REF!' }
                [void]$out.Append((ConvertTo-ColumnName $c))
            }
            else {
                $r = [long]$p.Substring(1) + $RowOffset
                if ($r -lt 1 -or $r -gt 1048576) { return '#REF!' }
                [void]$out.Append($r)
            }
        }
        return $out.ToString()
    })
}

function Get-TextBodyText {
    #     DrawingML の文字の入れ物（図形の txBody・グラフの c:rich・SmartArt の dgm:t など、a:p を子に持つ要素）の文字。
    #     段落の区切りと、段落の中の改行（<a:br>。Shift+Enter の改行）を改行にする
    param($Body)

    $paragraphs = New-Object System.Collections.Generic.List[string]
    foreach ($p in $Body.SelectNodes("*[local-name()='p']")) {
        $sb = New-Object System.Text.StringBuilder
        foreach ($t in $p.SelectNodes(".//*[local-name()='t' or local-name()='br']")) {
            if ($t.LocalName -eq 'br') { [void]$sb.Append("`n") } else { [void]$sb.Append($t.InnerText) }
        }
        $paragraphs.Add($sb.ToString())
    }
    return ($paragraphs -join "`n").TrimEnd("`n")
}

function Get-GraphicFrameTexts {
    #     グラフ・SmartArt（描画の graphicFrame）の文字を、要素ごとに返す。
    #       グラフ    タイトル・軸ラベル・データラベルなどに書き込んだ文字（セルを参照する文字はセルで見つかるので除く）、
    #                 セルを参照しない系列名、グラフの中に置いたテキストボックス・図形（userShapes）。新しい種類のグラフ（chartEx）も同じ
    #       SmartArt  図形（ノード）ごとの文字
    #     Shown: グラフに表示している系列名・項目名も返す（Word のグラフ。元の表は文書の中に隠れていて、ほかでは見つからない）
    #     Values: グラフの数値も、系列ごとに「120 / 150」のように返す（Word の差分）
    param($Package, $Frame, $DrawingRels, [switch] $Shown, [switch] $Values)

    $texts = New-Object System.Collections.Generic.List[string]
    $data = $Frame.SelectSingleNode(".//*[local-name()='graphicData']")
    if ($null -eq $data) { return ,$texts }
    # 項目名は系列ごとに同じものがあるので、1 回だけ返す
    $add = { param([string] $Text) if (-not [string]::IsNullOrWhiteSpace($Text) -and -not ($Shown -and $texts.Contains($Text))) { $texts.Add($Text) } }

    $chartRef = $data.SelectSingleNode("*[local-name()='chart']")
    if ($null -ne $chartRef) {
        $id = Get-RelationshipIdAttribute $chartRef
        $rel = @($DrawingRels | Where-Object { $_.Id -eq $id })[0]
        if ($null -eq $rel) { return ,$texts }
        $doc = Read-PartXml -Package $Package -PartName $rel.Target -KeepSpace
        if ($null -eq $doc) { return ,$texts }
        # c:rich は書き込んだ文字（c:txPr は書式だけ）。系列名は c:tx の直下の c:v、chartEx は cx:f の無い cx:txData の cx:v が書き込んだ文字
        $xpath = "//*[local-name()='rich'] | //*[local-name()='ser']/*[local-name()='tx']/*[local-name()='v'] | //*[local-name()='txData'][not(*[local-name()='f'])]/*[local-name()='v']"
        if ($Shown) { $xpath += " | //*[local-name()='strCache' or local-name()='multiLvlStrCache']//*[local-name()='v'] | //*[local-name()='txData'][*[local-name()='f']]/*[local-name()='v'] | //*[local-name()='strDim']//*[local-name()='pt']" }
        foreach ($n in $doc.SelectNodes($xpath)) {
            if ($n.LocalName -eq 'rich') { & $add (Get-TextBodyText $n) } else { & $add $n.InnerText }
        }
        if ($Values) {
            foreach ($c in $doc.SelectNodes("//*[local-name()='ser']//*[local-name()='numCache' or local-name()='numLit'] | //*[local-name()='numDim']")) {
                $numbers = foreach ($pt in $c.SelectNodes(".//*[local-name()='pt']")) {
                    # 0.1 が 0.10000000000000001 と保存されていることがあるので、表示の桁にそろえる
                    $v = 0.0
                    if ([double]::TryParse($pt.InnerText, [System.Globalization.NumberStyles]::Float, $invariant, [ref]$v)) { $v.ToString('G15', $invariant) } else { $pt.InnerText }
                }
                $line = @($numbers) -join ' / '
                # 横軸の値（日付など）は系列ごとに同じものがあるので、1 回だけ返す
                if ($c.SelectSingleNode("ancestor::*[local-name()='cat' or local-name()='xVal']")) { & $add $line } elseif ($line) { $texts.Add($line) }
            }
        }
        foreach ($u in @((Get-PartRelationships -Package $Package -PartName $rel.Target) | Where-Object { $_.Kind -eq 'chartUserShapes' })) {
            $userDoc = Read-PartXml -Package $Package -PartName $u.Target -KeepSpace
            if ($null -eq $userDoc) { continue }
            foreach ($body in $userDoc.SelectNodes("//*[local-name()='sp']/*[local-name()='txBody']")) { & $add (Get-TextBodyText $body) }
        }
        return ,$texts
    }

    $relIds = $data.SelectSingleNode("*[local-name()='relIds']")
    if ($null -ne $relIds) {
        $dataId = $null
        foreach ($a in $relIds.Attributes) { if ($a.LocalName -eq 'dm') { $dataId = $a.Value } }
        $rel = @($DrawingRels | Where-Object { $_.Id -eq $dataId })[0]
        if ($null -eq $rel) { return ,$texts }
        $doc = Read-PartXml -Package $Package -PartName $rel.Target -KeepSpace
        if ($null -eq $doc) { return ,$texts }
        foreach ($t in $doc.SelectNodes("//*[local-name()='pt']/*[local-name()='t']")) { & $add (Get-TextBodyText $t) }
    }
    return ,$texts
}

function Split-HeaderFooterText {
    #     ヘッダー・フッターの文字（&L 左 &C 中央 &R 右。&P などはページ番号などの項目、&"フォント" &12 &B などは書式）を区切る。
    #     返り値: 区切りの並び。Section（L / C / R）、Kind（Text: 文字 / Field: ページ番号などの項目 / Format: 書式 / Section: 位置の指定）、
    #     Raw（元の書き方）、InnerText（Text は文字（&& は & に戻す）、Field は Excel の画面と同じ書き方（&[ページ番号] など）、それ以外は空）。
    #     Text の InnerText を書き換えてから Join-HeaderFooterText に渡すと、書式や項目を保ったまま文字を変えられる
    param([string] $Text)

    $fields = @{ P = '&[ページ番号]'; N = '&[総ページ数]'; D = '&[日付]'; T = '&[時刻]'; Z = '&[パス]'; F = '&[ファイル名]'; A = '&[シート名]'; G = '&[図]' }
    $tokens = New-Object System.Collections.Generic.List[object]
    # 位置の指定が無い文字は中央に出る
    $section = 'C'
    foreach ($m in [regex]::Matches([string]$Text, '&&|&[LCR]|&[PNDTZFAG]|&"[^"]*"?|&K(?:[0-9A-Fa-f]{6}|\d\d[+-]\d{3})|&\d+|&.?|[^&]+', 'Singleline')) {
        $raw = $m.Value
        if ($raw -eq '&&' -or -not $raw.StartsWith('&')) {
            $t = $raw
            if ($raw -eq '&&') { $t = '&' }
            # 続いている文字は 1 つにまとめる
            if ($tokens.Count -gt 0 -and $tokens[$tokens.Count - 1].Kind -eq 'Text') {
                $last = $tokens[$tokens.Count - 1]
                $last.Raw += $raw; $last.InnerText += $t
                continue
            }
            $tokens.Add([pscustomobject]@{ Section = $section; Kind = 'Text'; Raw = $raw; InnerText = $t })
        }
        elseif ($raw -cmatch '^&[LCR]$') {
            $section = $raw.Substring(1)
            $tokens.Add([pscustomobject]@{ Section = $section; Kind = 'Section'; Raw = $raw; InnerText = '' })
        }
        elseif ($raw -cmatch '^&[PNDTZFAG]$') {
            $tokens.Add([pscustomobject]@{ Section = $section; Kind = 'Field'; Raw = $raw; InnerText = $fields[$raw.Substring(1)] })
        }
        else {
            $tokens.Add([pscustomobject]@{ Section = $section; Kind = 'Format'; Raw = $raw; InnerText = '' })
        }
    }
    return , $tokens
}

function Join-HeaderFooterText {
    #     Split-HeaderFooterText の区切りをつなげて、ヘッダー・フッターの文字に戻す（文字の & は && にする）
    param($Tokens)
    $sb = New-Object System.Text.StringBuilder
    foreach ($t in $Tokens) {
        if ($t.Kind -eq 'Text') { [void]$sb.Append($t.InnerText.Replace('&', '&&')) }
        else { [void]$sb.Append($t.Raw) }
    }
    return $sb.ToString()
}

function Get-HeaderFooterSections {
    #     ヘッダー・フッターの文字を、位置（左・中央・右）ごとの表示の文字にする。返り値: @(@{ Section = '左'; Text }) （空の位置は除く）
    param($Tokens)
    $names = [ordered]@{ L = '左'; C = '中央'; R = '右' }
    $result = New-Object System.Collections.Generic.List[object]
    foreach ($key in $names.Keys) {
        $text = -join @($Tokens | Where-Object { $_.Section -eq $key -and ($_.Kind -eq 'Text' -or $_.Kind -eq 'Field') } | ForEach-Object { $_.InnerText })
        if ($text) { $result.Add([pscustomobject]@{ Key = $key; Section = $names[$key]; Text = $text }) }
    }
    return , $result
}

# ヘッダー・フッターの要素名 → 表示の名前
$script:HeaderFooterNames = [ordered]@{
    oddHeader = 'ヘッダー'; oddFooter = 'フッター'; evenHeader = '偶数ページのヘッダー'; evenFooter = '偶数ページのフッター'
    firstHeader = '先頭ページのヘッダー'; firstFooter = '先頭ページのフッター'
}

function Get-HeaderFooterName {
    #     ヘッダー・フッターの要素名（oddHeader など）の表示の名前。ヘッダー・フッターの要素でなければ $null
    param([string] $LocalName)
    if ($script:HeaderFooterNames.Contains($LocalName)) { return $script:HeaderFooterNames[$LocalName] }
    return $null
}

function Get-ValidationTexts {
    #     入力規則（dataValidation 要素。拡張部分の x14:dataValidation も）の、検索・置換する文字。
    #     返り値: @(@{ Name; Text; Node; Attribute; IsList }) Name は「リスト」「条件」「入力時メッセージ」など。
    #     リスト（"未着手,完了" のように直接書いたもの）の Text は値の並び。参照・条件の Text は =数式。
    #     Node・Attribute は書き換える場所（Attribute が空なら Node の文字）
    param([System.Xml.XmlElement] $Element)

    $result = New-Object System.Collections.Generic.List[object]
    $type = $Element.GetAttribute('type')
    foreach ($fn in @('formula1', 'formula2')) {
        $f = @(Get-XmlChildElements $Element $fn)[0]
        if (-not $f) { continue }
        # 拡張部分（x14）は <x14:formula1><xm:f>…</xm:f></x14:formula1>
        $inner = @(Get-XmlChildElements $f 'f')[0]
        if ($inner) { $f = $inner }
        $text = $f.InnerText
        if ($type -eq 'list' -and $text -match '^"([\s\S]*)"$') {
            $result.Add([pscustomobject]@{ Name = 'リスト'; Text = $Matches[1].Replace('""', '"'); Node = $f; Attribute = ''; IsList = $true })
        }
        elseif ($text) {
            $name = '条件'
            if ($type -eq 'list') { $name = 'リスト' }
            $result.Add([pscustomobject]@{ Name = $name; Text = '=' + $text; Node = $f; Attribute = ''; IsList = $false })
        }
    }
    foreach ($a in @(@('promptTitle', '入力時メッセージのタイトル'), @('prompt', '入力時メッセージ'), @('errorTitle', 'エラーメッセージのタイトル'), @('error', 'エラーメッセージ'))) {
        $v = $Element.GetAttribute($a[0])
        if ($v) { $result.Add([pscustomobject]@{ Name = $a[1]; Text = $v; Node = $Element; Attribute = $a[0]; IsList = $false }) }
    }
    return , $result
}

function Get-ValidationRange {
    #     入力規則の範囲（sqref 属性。x14 では xm:sqref 要素）
    param([System.Xml.XmlElement] $Element)
    $sqref = $Element.GetAttribute('sqref')
    if (-not $sqref) {
        $node = @(Get-XmlChildElements $Element 'sqref')[0]
        if ($node) { $sqref = $node.InnerText }
    }
    return $sqref.Trim()
}

# ---------------------------------------------------------------- 取り消し線（Export-ExcelToMarkdown・Test-ExcelDeliverable）


function Join-StrikeText {
    #     文字のかたまり（Text・Strike）をつなぐ。取り消し線の部分は ~~ で囲む（前後の空白と改行は外に出す）
    param($Segments)
    $sb = New-Object System.Text.StringBuilder
    $i = 0
    while ($i -lt $Segments.Count) {
        $strike = $Segments[$i].Strike
        $part = New-Object System.Text.StringBuilder
        while ($i -lt $Segments.Count -and $Segments[$i].Strike -eq $strike) { [void]$part.Append($Segments[$i].Text); $i++ }
        $text = $part.ToString()
        if ($strike) { $text = [regex]::Replace($text, '(?s)^(\s*)(\S.*?)(\s*)$', '$1~~$2~~$3') }
        [void]$sb.Append($text)
    }
    return $sb.ToString()
}

function Test-StrikeElement {
    #     書式の要素（Excel の font・rPr、Word の rPr）に取り消し線があるか（二重取り消し線も）
    param($Properties)
    if ($null -eq $Properties) { return $false }
    foreach ($n in $Properties.ChildNodes) {
        if ($n.LocalName -ne 'strike' -and $n.LocalName -ne 'dstrike') { continue }
        $val = @($n.Attributes | Where-Object { $_.LocalName -eq 'val' } | ForEach-Object { $_.Value })
        if ($val.Count -eq 0 -or $val[0] -notin @('0', 'false', 'off')) { return $true }
    }
    return $false
}

function Get-StrikeCells {
    #     取り消し線の付いた文字のあるセル。戻り値: シート名 → (セル番地 → 取り消し線の部分を ~~ で囲んだ文字。セル全体なら $true)。
    #     取り消し線の無いブックは、書式と共有文字列に strike が無いことを確かめるだけ。.xls / .xlsb と読めないブックは空。
    #     Package: 開いてあるブック（Open-ZipPackage）。渡さなければ開いて閉じる
    param([string] $FilePath, $Package)
    $result = @{}
    if (@('.xlsx', '.xlsm', '.xltx', '.xltm') -notcontains [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()) { return $result }
    $pkg = $Package
    try {
        if ($null -eq $pkg) { $pkg = Open-ZipPackage $FilePath }
        $book = Get-WorkbookSheetParts $pkg
        $styles = @{}   # 取り消し線のスタイル番号
        if (Test-PartText $pkg $book.StylesPart 'strike') {
            $doc = Read-PartXml $pkg $book.StylesPart
            $fonts = @(foreach ($f in $doc.SelectNodes("//*[local-name()='fonts']/*[local-name()='font']")) { Test-StrikeElement $f })
            $n = 0; $id = 0
            foreach ($xf in $doc.SelectNodes("//*[local-name()='cellXfs']/*[local-name()='xf']")) {
                if ([int]::TryParse($xf.GetAttribute('fontId'), [ref]$id) -and $id -lt $fonts.Count -and $fonts[$id]) { $styles[$n] = $true }
                $n++
            }
        }
        $runs = @{}     # 文字ごとに書式を分けた共有文字列（番号 → 要素）
        $sst = @($book.Rels | Where-Object { $_.Kind -eq 'sharedStrings' } | ForEach-Object { $_.Target })
        $shared = $sst.Count -gt 0 -and (Test-PartText $pkg $sst[0] 'strike')
        if ($shared -or ($styles.Count -gt 0 -and $sst.Count -gt 0)) {
            $n = 0
            foreach ($si in (Read-PartXml $pkg $sst[0] -KeepSpace).DocumentElement.ChildNodes) {
                if ($si.LocalName -ne 'si') { continue }
                if (@(Get-XmlChildElements $si 'r').Count -gt 0) { $runs[$n] = $si }
                $n++
            }
        }
        # 部分ごとの書式の無い文字は $null。部分の書式（rPr）が無いところは、セルの書式になる
        $mark = {
            param($Node, [bool] $CellStrike)
            $segments = @(foreach ($r in (Get-XmlChildElements $Node 'r')) {
                    $props = @(Get-XmlChildElements $r 'rPr')
                    $strike = $CellStrike
                    if ($props.Count -gt 0) { $strike = Test-StrikeElement $props[0] }
                    [pscustomobject]@{ Text = (@(Get-XmlChildElements $r 't' | ForEach-Object { $_.InnerText }) -join ''); Strike = $strike }
                })
            if (@($segments | Where-Object { $_.Strike }).Count -eq 0) { return '' }
            return (Join-StrikeText $segments)
        }
        foreach ($sheet in $book.Sheets.Keys) {
            $part = $book.Sheets[$sheet]
            if ($styles.Count -eq 0 -and -not $shared -and -not (Test-PartText $pkg $part 'strike')) { continue }
            $reader = New-PartXmlReader -Package $pkg -PartName $part
            if ($null -eq $reader) { continue }
            $cells = @{}
            try {
                $row = 0; $col = 0; $id = 0
                $ref = ''; $type = ''; $struck = $false
                while ($reader.Read()) {
                    if ($reader.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
                    $name = $reader.LocalName
                    if ($name -eq 'row') {
                        $r = $reader.GetAttribute('r')
                        if ($r) { $row = [int]$r } else { $row++ }
                        $col = 0
                    }
                    elseif ($name -eq 'c') {
                        # r 属性を省略するツールで作られたファイル向けに位置を数える
                        $ref = $reader.GetAttribute('r')
                        if ($ref) { $col = Get-ColumnIndex $ref } else { $col++; $ref = (ConvertTo-ColumnName $col) + $row }
                        $type = $reader.GetAttribute('t')
                        $struck = $styles.Count -gt 0 -and [int]::TryParse([string]$reader.GetAttribute('s'), [ref]$id) -and $styles.ContainsKey($id)
                    }
                    elseif ($name -eq 'v' -and -not $reader.IsEmptyElement) {
                        if ($struck) { $cells[$ref] = $true }   # 文字の無いセルは含めない
                        if ($type -ne 's' -or $runs.Count -eq 0) { continue }
                        [void]$reader.Read()
                        if ([int]::TryParse($reader.Value, [ref]$id) -and $runs.ContainsKey($id)) { $cells[$ref] = & $mark $runs[$id] $struck }
                    }
                    elseif ($name -eq 'is' -and -not $reader.IsEmptyElement) {
                        $doc = [System.Xml.XmlDocument]::new()
                        $doc.PreserveWhitespace = $true
                        $sub = $reader.ReadSubtree()
                        try { $doc.Load($sub) } finally { $sub.Dispose() }
                        if ($struck) { $cells[$ref] = $true }
                        if (@(Get-XmlChildElements $doc.DocumentElement 'r').Count -gt 0) { $cells[$ref] = & $mark $doc.DocumentElement $struck }
                    }
                }
            }
            finally { $reader.Dispose() }
            foreach ($k in @($cells.Keys)) { if (-not $cells[$k]) { $cells.Remove($k) } }
            if ($cells.Count -gt 0) { $result[$sheet] = $cells }
        }
    }
    catch { Write-Verbose ('{0}: 取り消し線を読めませんでした: {1}' -f [System.IO.Path]::GetFileName($FilePath), $_.Exception.Message) }
    finally { if ($pkg -and $null -eq $Package) { $pkg.Zip.Dispose() } }
    return $result
}

function Add-StrikeMark {
    #     Search-Excel の結果（1 ブック分）のうち、取り消し線の付いた値に Mark（取り消し線の部分を ~~ で囲んだ文字）を付ける。戻り値: 付けた数
    param($Hits, [string] $FilePath)
    $strike = Get-StrikeCells $FilePath
    $count = 0
    if ($strike.Count -eq 0) { return $count }
    foreach ($h in $Hits) {
        if ($h.Kind -ne '値' -or -not $strike.ContainsKey($h.Sheet)) { continue }
        $m = $strike[$h.Sheet][[string]$h.Cell]
        if (-not $m) { continue }
        if ($m -is [bool]) { $m = Join-StrikeText @([pscustomobject]@{ Text = [string]$h.Text; Strike = $true }) }
        $h | Add-Member -NotePropertyName Mark -NotePropertyValue $m -Force
        $count++
    }
    return $count
}

# ---------------------------------------------------------------- Markdown にする（Export-ExcelToMarkdown・Invoke-DesignReview）


function ConvertTo-MarkdownText {
    #     セルの文字を Markdown の 1 行に収める（改行は <br>、表の中の | はエスケープ）
    param([string] $Text, [switch] $InTable)
    # Search-Excel はセル内の改行を ↵ で表す
    $t = ([string]$Text).Trim() -replace "\r\n|\r|\n|↵", '<br>'
    if ($InTable) { $t = $t.Replace('|', '\|') }
    return $t
}

function Get-MarkdownLeftColumn {
    #     Cols（小さい順）のうち、Col 以下でいちばん右の列。無ければ $null
    param([int[]] $Cols, [int] $Col)
    $found = $null
    foreach ($c in $Cols) { if ($c -le $Col) { $found = $c } else { break } }
    return $found
}

function Join-MarkdownHeaderRows {
    #     2 行の見出し（上の行の「予定」「実績」の下に「開始」「終了」がある）なら、列 → 「予定 開始」のような見出し（SortedDictionary）。
    #     そうでなければ $null。上の行の見出しは結合されていることが多いので、右へ続くものとして下の行の見出しとつなぐ（Measure-Progress と同じ）。
    #       下の行: 2 つ以上の、数値・日付でない値。上の行に見出しの無い列の値は、左の上の見出しの列から続く（その列にも下の行の値がある）。
    #               上の行に見出しのある列の値は、右に続く下の行の値がある（上の見出しの下に 2 つ以上の見出しがある）
    #       Next（その次の行）: 見出しのある列だけに 2 つ以上の値がある
    param($Upper, $Lower, $Next)
    if ($Upper.Count -lt 2 -or $Lower.Count -lt 2) { return $null }
    $up = @{}
    foreach ($c in $Upper) { $up[$c.Col] = $c.Text }
    $low = @{}
    foreach ($c in $Lower) { $low[$c.Col] = $c.Text }
    $upCols = [int[]]@($up.Keys)
    [Array]::Sort($upCols)
    $children = @{}
    foreach ($c in $Lower) {
        $t = $c.Text.Trim()
        if ($t -match '^[\d\s,.:/%+\-]*$' -or $t.StartsWith('■')) { return $null }
        if ($up.ContainsKey($c.Col)) { continue }
        $parent = Get-MarkdownLeftColumn $upCols $c.Col
        if ($null -eq $parent -or -not $low.ContainsKey($parent)) { return $null }
        $children[$parent] = $true
    }
    if ($children.Count -eq 0) { return $null }
    foreach ($c in $Lower) { if ($up.ContainsKey($c.Col) -and -not $children.ContainsKey($c.Col)) { return $null } }
    $n = 0
    foreach ($c in $Next) {
        if (-not ($up.ContainsKey($c.Col) -or $low.ContainsKey($c.Col))) { return $null }
        $n++
    }
    if ($n -lt 2) { return $null }
    $columns = New-Object 'System.Collections.Generic.SortedDictionary[int,string]'
    foreach ($col in @(@($up.Keys) + @($low.Keys))) {
        if ($columns.ContainsKey($col)) { continue }
        if (-not $low.ContainsKey($col)) { $columns[$col] = $up[$col]; continue }
        $parent = Get-MarkdownLeftColumn $upCols $col
        if ($null -eq $parent) { $columns[$col] = $low[$col] }
        else { $columns[$col] = $up[$parent].Trim() + ' ' + $low[$col].Trim() }
    }
    return , $columns
}

function Get-MarkdownTable {
    #     RowNums の Index の行から始まる表。戻り値: Columns（列 → 見出し。SortedDictionary）・HeaderRows（見出しの行数）・Body（表の行の番号）・
    #     Next（表の次の行の Index）。表でなければ $null
    #       見出し: 3 つ以上の値のある行、または 2 行の見出し（Join-MarkdownHeaderRows）
    #       表の行: 見出しの列だけを使う行。見出しの列より右に値（備考など）があっても、見出しの列の値が 2 つ以上でそちらのほうが多ければ
    #               表の行にし、その列を見出しの空いた列として足す（見出しの列の間に値のある行は入れない。帳票の上の欄の 2 行目など）
    #       空の行: 最初の列の番号（No など）が続く行は、2 行までの空の行をはさんでも同じ表にする（表の下の注記や次の表は入れない）
    param($Rows, [int[]] $RowNums, [int] $Index)
    $first = $Rows[$RowNums[$Index]]
    $columns = $null
    $headerRows = 1
    if ($Index + 2 -lt $RowNums.Count -and $RowNums[$Index + 1] -eq $RowNums[$Index] + 1 -and $RowNums[$Index + 2] -eq $RowNums[$Index] + 2) {
        $columns = Join-MarkdownHeaderRows $first $Rows[$RowNums[$Index + 1]] $Rows[$RowNums[$Index + 2]]
        if ($columns) { $headerRows = 2 }
    }
    if (-not $columns) {
        if ($first.Count -lt 3) { return $null }
        $columns = New-Object 'System.Collections.Generic.SortedDictionary[int,string]'
        foreach ($c in $first) { $columns[$c.Col] = $c.Text }
    }
    $firstCol = @($columns.Keys)[0]
    $lastCol = @($columns.Keys)[-1]
    $extra = @{}
    $body = New-Object System.Collections.Generic.List[int]
    $lastNo = $null
    $prev = $RowNums[$Index + $headerRows - 1]
    $k = $Index + $headerRows
    while ($k -lt $RowNums.Count) {
        $rowNum = $RowNums[$k]
        $cells = $Rows[$rowNum]
        if ($cells[0].Text.TrimStart().StartsWith('■')) { break }
        $gap = $rowNum - $prev - 1
        if ($gap -gt 2) { break }
        $in = 0; $out = 0; $no = $null
        foreach ($c in $cells) {
            if ($columns.ContainsKey($c.Col)) { $in++ }
            elseif ($c.Col -gt $lastCol) { $out++ }
            else { $out = [int]::MaxValue; break }
            if ($c.Col -eq $firstCol -and $c.Text.Trim() -match '^[0-9]{1,9}$') { $no = [int]$c.Text.Trim() }
        }
        if ($out -gt 0 -and -not ($in -ge 2 -and $in -gt $out)) { break }
        if ($gap -gt 0 -and ($null -eq $no -or $null -eq $lastNo -or $no -le $lastNo -or $in -lt 2)) { break }
        foreach ($c in $cells) { if (-not $columns.ContainsKey($c.Col)) { $extra[$c.Col] = $true } }
        if ($null -ne $no) { $lastNo = $no }
        $body.Add($rowNum)
        $prev = $rowNum
        $k++
    }
    if ($body.Count -eq 0) { return $null }
    foreach ($col in $extra.Keys) { $columns[$col] = '' }
    return [pscustomobject]@{ Columns = $columns; HeaderRows = $headerRows; Body = $body; Next = $k }
}

function ConvertTo-SheetMarkdown {
    #     1 シートの値（行番号 → 列の順のセル）を Markdown の行にして Lines に足す。Mark のあるセル（取り消し線。Add-StrikeMark）は、Mark を書く。
    #       表（Get-MarkdownTable）は表に、それ以外の行は箇条書きに、「■」で始まる行は小見出しにする。
    #       -CellAddress: 表に行番号、箇条書きにセル番地を付ける。-ColumnLetter: 表の見出しに列を付ける（C:項目名）
    param($Rows, [System.Collections.Generic.List[string]] $Lines, [switch] $CellAddress, [switch] $ColumnLetter)
    $rowNums = [int[]]@($Rows.Keys)
    [Array]::Sort($rowNums)
    $last = ''
    $i = 0
    while ($i -lt $rowNums.Count) {
        $cells = $Rows[$rowNums[$i]]
        if ($cells[0].Text.TrimStart().StartsWith('■')) {
            if ($last) { $Lines.Add('') }
            $Lines.Add('### ' + (ConvertTo-MarkdownText (@($cells | ForEach-Object { if ($_.Mark) { $_.Mark.Trim() } else { $_.Text.Trim() } }) -join ' ')))
            $Lines.Add('')
            $last = ''
            $i++
            continue
        }
        $table = Get-MarkdownTable $Rows $rowNums $i
        if ($table) {
            if ($last) { $Lines.Add('') }
            $cols = @($table.Columns.Keys)
            $headMarks = @{}
            if ($table.HeaderRows -eq 1) { foreach ($c in $cells) { if ($c.Mark) { $headMarks[$c.Col] = $c.Mark } } }
            $head = @($cols | ForEach-Object {
                    $h = $table.Columns[$_]
                    if ($headMarks.ContainsKey($_)) { $h = $headMarks[$_] }
                    $h = ConvertTo-MarkdownText $h -InTable
                    if ($ColumnLetter) { $h = '{0}:{1}' -f (ConvertTo-ColumnName $_), $h }
                    $h
                })
            $sep = @($cols | ForEach-Object { '---' })
            if ($CellAddress) { $head = @('行') + $head; $sep = @('---') + $sep }
            $Lines.Add('| ' + ($head -join ' | ') + ' |')
            $Lines.Add('| ' + ($sep -join ' | ') + ' |')
            foreach ($rowNum in $table.Body) {
                $byCol = @{}
                foreach ($c in $Rows[$rowNum]) { if ($c.Mark) { $byCol[$c.Col] = $c.Mark } else { $byCol[$c.Col] = $c.Text } }
                $vals = @($cols | ForEach-Object { ConvertTo-MarkdownText $byCol[$_] -InTable })
                if ($CellAddress) { $vals = @([string]$rowNum) + $vals }
                $Lines.Add('| ' + ($vals -join ' | ') + ' |')
            }
            $Lines.Add('')
            $last = ''
            $i = $table.Next
            continue
        }
        if ($last -ne 'list' -and $Lines.Count -gt 0 -and $Lines[$Lines.Count - 1] -ne '') { $Lines.Add('') }
        $parts = @($cells | ForEach-Object {
                $text = $_.Text
                if ($_.Mark) { $text = $_.Mark }
                $text = ConvertTo-MarkdownText $text
                if ($CellAddress) { $text = '{0}{1}: {2}' -f (ConvertTo-ColumnName $_.Col), $rowNums[$i], $text }
                $text
            })
        $Lines.Add('- ' + ($parts -join ' | '))
        $last = 'list'
        $i++
    }
}

function Get-PictureMarkdownLines {
    #     画像 1 つ分の Markdown の行。名前・代替テキストと、大きさ・中身の目印（ハッシュ値の先頭）。Link があれば画像へのリンクの行も。
    #     Picture は Name・Text（代替テキスト）・Cell・Width・Height・Hash・Hidden・Link
    param($Picture, [switch] $CellAddress)
    $line = '- ' + $Picture.Name
    if ($CellAddress -and $Picture.Cell) { $line = '- {0}（{1} 付近）' -f $Picture.Name, $Picture.Cell }
    if ($Picture.Text) { $line += ': ' + (ConvertTo-MarkdownText $Picture.Text) }
    $info = @()
    if ($Picture.Width -gt 0 -and $Picture.Height -gt 0) { $info += ('{0}×{1}' -f $Picture.Width, $Picture.Height) }
    if ($Picture.Hash) { $info += $Picture.Hash.Substring(0, [math]::Min(8, $Picture.Hash.Length)) }
    if ($Picture.Hidden) { $info += '非表示' }
    if ($info.Count -gt 0) { $line += '（画像 ' + ($info -join '・') + '）' }
    $line
    if ($Picture.Link) { '  ![{0}](<{1}>)' -f ($Picture.Name -replace '[\[\]]', ''), $Picture.Link }
}

function ConvertTo-SheetMarkdownLines {
    #     Search-Excel の結果（1 ブック分。Target は Value・Comment・Shape・SheetName）を、
    #     シート名 → そのシートの Markdown の行（「## シート名」から）の順序付き辞書にする。
    #     図形・画像・コメントはシートごとに後ろへまとめる。Pictures はシート名 → 画像（Name・Text（代替テキスト）・Cell・Width・Height・
    #     Hash・Hidden・Link（画像のファイルへのリンク。無ければ空））
    param($Hits, [switch] $CellAddress, [switch] $ColumnLetter, [hashtable] $Pictures)
    # シート → 行番号 → セル（列の順）
    $sheets = [ordered]@{}
    foreach ($h in $Hits) {
        if (-not $sheets.Contains($h.Sheet)) { $sheets[$h.Sheet] = [pscustomobject]@{ Rows = @{}; Shapes = (New-Object System.Collections.Generic.List[object]); Comments = (New-Object System.Collections.Generic.List[object]) } }
        $s = $sheets[$h.Sheet]
        switch ($h.Kind) {
            '値' {
                $m = [regex]::Match([string]$h.Cell, '^([A-Z]+)(\d+)$')
                if (-not $m.Success) { break }
                $row = [int]$m.Groups[2].Value
                if (-not $s.Rows.ContainsKey($row)) { $s.Rows[$row] = New-Object System.Collections.Generic.List[object] }
                $s.Rows[$row].Add([pscustomobject]@{ Col = (Get-ColumnIndex $m.Groups[1].Value); Text = [string]$h.Text; Mark = [string]$h.Mark })
            }
            '図形' { $s.Shapes.Add($h) }
            'コメント' { $s.Comments.Add($h) }
        }
    }
    $result = [ordered]@{}
    foreach ($name in $sheets.Keys) {
        $s = $sheets[$name]
        $lines = New-Object System.Collections.Generic.List[string]
        $result[$name] = $lines
        $lines.Add('## ' + $name)
        $lines.Add('')
        $pics = @()
        if ($Pictures -and $Pictures.ContainsKey($name)) { $pics = @($Pictures[$name]) }
        if ($s.Rows.Count -eq 0 -and $s.Shapes.Count -eq 0 -and $s.Comments.Count -eq 0 -and $pics.Count -eq 0) { $lines.Add('（空）'); $lines.Add(''); continue }
        foreach ($row in @($s.Rows.Keys)) {
            $sorted = @($s.Rows[$row] | Sort-Object Col)
            $s.Rows[$row] = $sorted
        }
        ConvertTo-SheetMarkdown $s.Rows $lines -CellAddress:$CellAddress -ColumnLetter:$ColumnLetter
        if ($lines[$lines.Count - 1] -ne '') { $lines.Add('') }
        if ($s.Shapes.Count -gt 0) {
            $lines.Add('### 図形')
            $lines.Add('')
            foreach ($h in $s.Shapes) {
                $label = $h.Name
                if ($CellAddress) { $label = '{0}（{1} 付近）' -f $h.Name, $h.Cell }
                $lines.Add(('- {0}: {1}' -f $label, (ConvertTo-MarkdownText $h.Text)))
            }
            $lines.Add('')
        }
        if ($pics.Count -gt 0) {
            # 画像の中身は、大きさと中身の目印（ハッシュ値の先頭）で表す（差し替えると差分に出る）
            $lines.Add('### 画像')
            $lines.Add('')
            foreach ($p in $pics) { foreach ($l in (Get-PictureMarkdownLines $p -CellAddress:$CellAddress)) { $lines.Add($l) } }
            $lines.Add('')
        }
        if ($s.Comments.Count -gt 0) {
            $lines.Add('### コメント')
            $lines.Add('')
            foreach ($h in $s.Comments) { $lines.Add(('- {0}: {1}' -f $h.Cell, (ConvertTo-MarkdownText $h.Text))) }
            $lines.Add('')
        }
    }
    return $result
}

function Get-HiddenSheets {
    #     非表示のシート（シート名 → $true）。.xls / .xlsb と読めないブックは空
    param([string] $FilePath)
    $result = @{}
    if (@('.xlsx', '.xlsm', '.xltx', '.xltm') -notcontains [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()) { return $result }
    $pkg = $null
    try {
        $pkg = Open-ZipPackage $FilePath
        foreach ($s in (Get-WorkbookSheetParts $pkg).Doc.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
            if (@('hidden', 'veryHidden') -contains $s.GetAttribute('state')) { $result[$s.GetAttribute('name')] = $true }
        }
    }
    catch { Write-Verbose ('{0}: シートの表示・非表示を読めませんでした: {1}' -f [System.IO.Path]::GetFileName($FilePath), $_.Exception.Message) }
    finally { if ($pkg) { $pkg.Zip.Dispose() } }
    return $result
}

function ConvertTo-BookMarkdown {
    #     Search-Excel の結果（1 ブック分）を Markdown の文字列にする（Title があれば「# Title」の見出しを付ける）。
    #     Pictures はシート名 → 画像（ConvertTo-SheetMarkdownLines）。HiddenSheets（Get-HiddenSheets）のシートは、見出しに「（非表示のシート）」を付ける
    param([string] $Title, $Hits, [switch] $CellAddress, [hashtable] $Pictures, [hashtable] $HiddenSheets)
    $lines = New-Object System.Collections.Generic.List[string]
    if ($Title) { $lines.Add('# ' + $Title); $lines.Add('') }
    $sheets = ConvertTo-SheetMarkdownLines $Hits -CellAddress:$CellAddress -Pictures $Pictures
    foreach ($name in $sheets.Keys) {
        if ($HiddenSheets -and $HiddenSheets.ContainsKey($name)) { $sheets[$name][0] += '（非表示のシート）' }
        $lines.AddRange($sheets[$name])
    }
    while ($lines.Count -gt 0 -and $lines[$lines.Count - 1] -eq '') { $lines.RemoveAt($lines.Count - 1) }
    return (($lines -join "`n") + "`n")
}

# ---------------------------------------------------------------- 品質の分析（Measure-ReviewQuality など）


function Read-ZoneTable {
    #     ゾーン分析の表（CSV）を読む。RowAxis・ColumnAxis は 2 つの軸の列名（例: 工数密度・指摘密度）で、
    #     値は「少ない」「基準内」「多い」。戻り値: '行の値|列の値' → @{ Zone; View; Action; NeedsAction }
    param([string] $FilePath, [string] $RowAxis, [string] $ColumnAxis)
    $table = @{}
    foreach ($r in (Read-CsvFile $FilePath @($RowAxis, $ColumnAxis, 'ゾーン') 'ゾーン分析の表')) {
        $get = { param($name) if ($r.PSObject.Properties[$name]) { ([string]$r.$name).Trim() } else { '' } }
        $key = '{0}|{1}' -f (& $get $RowAxis), (& $get $ColumnAxis)
        $table[$key] = [pscustomobject]@{ Zone = (& $get 'ゾーン'); View = (& $get '見方'); Action = (& $get '対応の例'); NeedsAction = ((& $get '要対応') -match '^(○|〇|要|Y|yes|1)$') }
    }
    return $table
}

# ---------------------------------------------------------------- Word（.docx / .docm）の本文（Search-Excel・Test-ExcelDeliverable）


function Test-WordPath {
    #     Word の文書（.docx / .docm）か
    param([string] $FilePath)
    return @('.docx', '.docm') -contains [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
}

function New-WordNamespaceManager {
    #     Word の XML を XPath で読むための名前空間（w・mc）
    param($Doc)
    $nsm = New-Object System.Xml.XmlNamespaceManager($Doc.NameTable)
    $nsm.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
    $nsm.AddNamespace('mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006')
    return , $nsm   # 列挙できる型なので、そのまま返すと名前空間の一覧に展開されてしまう
}

function Get-WordParts {
    #     本文・ヘッダー・フッター・脚注・文末脚注の XML（Name・Part・Doc）。本文が無ければ例外。ForEdit: 書き換えるために、空白も含めてそのまま読む
    param($Package, [switch] $ForEdit)
    $read = 'Read-PartXml'
    if ($ForEdit) { $read = 'Read-PartXmlForEdit' }
    $doc = & $read -Package $Package -PartName 'word/document.xml'
    if ($null -eq $doc) { throw 'Word の文書ではありません（word/document.xml が見つかりません）' }
    # 文字の要素の名前空間が違うので、そのまま読むと「1 つも見つからない」になる
    if ($doc.DocumentElement.NamespaceURI -ne 'http://schemas.openxmlformats.org/wordprocessingml/2006/main') { throw 'Strict Open XML 形式の文書は読めません。Word で、ふつうの .docx に保存し直してください' }
    $parts = New-Object System.Collections.Generic.List[object]
    $parts.Add([pscustomobject]@{ Name = '本文'; Part = 'word/document.xml'; Doc = $doc })
    foreach ($e in @($Package.Entries.Keys | Sort-Object)) {
        $name = $null
        if ($e -match '^word/header\d*\.xml$') { $name = 'ヘッダー' }
        elseif ($e -match '^word/footer\d*\.xml$') { $name = 'フッター' }
        elseif ($e -eq 'word/footnotes.xml') { $name = '脚注' }
        elseif ($e -eq 'word/endnotes.xml') { $name = '文末脚注' }
        if (-not $name) { continue }
        $d = & $read -Package $Package -PartName $e
        if ($d) { $parts.Add([pscustomobject]@{ Name = $name; Part = $e; Doc = $d }) }
    }
    return , $parts
}

function Get-WordTextNodes {
    #     段落（w:p）の文字になる要素（w:t・w:tab・w:br・w:cr）を、並び順に返す。
    #     テキストボックス（w:txbxContent）の中と、互換用の写し（mc:Fallback）・段落の書式（タブ位置）は含めない。
    #     削除した変更履歴の文字（w:delText）と、移動した変更履歴の移動元（w:moveFrom。移動先 w:moveTo に同じ文字がある）、
    #     ルビ（ふりがな。w:rt）の文字は含めない（ルビを振った文字 w:rubyBase は含める）。
    #     Notes: 脚注の印（w:footnoteReference・w:endnoteReference）も返す
    param($Paragraph, $Nsm, [switch] $Notes)
    $names = 'self::w:t or self::w:tab or self::w:br or self::w:cr'
    if ($Notes) { $names += ' or ((self::w:footnoteReference or self::w:endnoteReference) and not(ancestor::w:del))' }
    $where = '(' + $names + ') and not(ancestor::w:pPr) and not(ancestor::w:moveFrom) and not(ancestor::w:rt)'
    # ほとんどの段落は、中にテキストボックスも互換用の写しも無い（段落の数だけ呼ばれるので、数えるのを省く）
    if ($null -ne $Paragraph.SelectSingleNode('.//w:txbxContent | .//mc:Fallback', $Nsm)) {
        $depth = $Paragraph.SelectNodes('ancestor::w:txbxContent', $Nsm).Count
        $fallback = $Paragraph.SelectNodes('ancestor::mc:Fallback', $Nsm).Count
        $where += ' and count(ancestor::w:txbxContent) = {0} and count(ancestor::mc:Fallback) = {1}' -f $depth, $fallback
    }
    return , $Paragraph.SelectNodes(('.//*[' + $where + ']'), $Nsm)
}

function Get-WordParagraphText {
    #     段落（w:p）の文字（どの文字を含めるかは Get-WordTextNodes）。
    #     Notes（「footnoteReference/番号」→ 印）を渡すと、脚注の付いているところに [^印] を入れる。
    #     MarkStrike: 取り消し線の部分を ~~ で囲む（文字に直接付けたものだけ。スタイルで付けたものは見ない）
    param($Paragraph, $Nsm, [hashtable] $Notes, [switch] $MarkStrike)
    if ($MarkStrike) {
        $segments = @(foreach ($n in (Get-WordTextNodes $Paragraph $Nsm -Notes:($null -ne $Notes))) {
                if ($n.LocalName -eq 't') { $text = $n.InnerText }
                elseif ($n.LocalName -eq 'tab') { $text = "`t" }
                elseif ($n.LocalName -like '*Reference') { $text = '[^' + $Notes[('{0}/{1}' -f $n.LocalName, $n.GetAttribute('id', $n.NamespaceURI))] + ']' }
                else { $text = "`n" }
                [pscustomobject]@{ Text = $text; Strike = (Test-StrikeElement $n.ParentNode.SelectSingleNode('w:rPr', $Nsm)) }
            })
        return (Join-StrikeText $segments).Trim()
    }
    $sb = New-Object System.Text.StringBuilder
    foreach ($n in (Get-WordTextNodes $Paragraph $Nsm -Notes:($null -ne $Notes))) {
        if ($n.LocalName -eq 't') { [void]$sb.Append($n.InnerText) }
        elseif ($n.LocalName -eq 'tab') { [void]$sb.Append("`t") }
        elseif ($n.LocalName -like '*Reference') { [void]$sb.Append('[^' + $Notes[('{0}/{1}' -f $n.LocalName, $n.GetAttribute('id', $n.NamespaceURI))] + ']') }
        else { [void]$sb.Append("`n") }
    }
    return $sb.ToString().Trim()
}

function Get-WordBlocks {
    #     本文・ヘッダーなどの段落と表の行を、文書の順に場所付きで返す（内容コントロール w:sdt の中も。脚注は区切り線などを除く）。
    #     表の行は、表の中の内容コントロール（繰り返しセクションなど。入れ子のものも）の中の行も数える。セルの中の表の行は、そのセルの文字として読む。
    #     Cell は「段落 n」（表の外の段落を上から数えた番号。空の段落も数える）と「表 n の m 行目」。どのツールでも同じ場所を指す。
    #     Text は段落の文字、表の行はセルの文字を「 | 」でつないだもの（1 行）。Cells はセルごとの文字（セルの中の段落は改行でつなぐ）、Node は w:p・w:tr、
    #     Paragraphs は Cells と同じ並びの、セルごとの段落（w:p）の配列
    param($Doc, $Nsm)
    $wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $root = $Doc.DocumentElement
    if ($root.LocalName -eq 'document') { $containers = @($root.SelectNodes('w:body', $Nsm)) }
    elseif ($root.LocalName -eq 'footnotes' -or $root.LocalName -eq 'endnotes') { $containers = @($root.SelectNodes("*[not(@w:type) or @w:type='normal']", $Nsm)) }
    else { $containers = @($root) }
    $stack = New-Object System.Collections.Generic.Stack[object]
    for ($q = $containers.Count - 1; $q -ge 0; $q--) {
        $children = @($containers[$q].ChildNodes)
        for ($i = $children.Count - 1; $i -ge 0; $i--) { $stack.Push($children[$i]) }
    }
    $paragraphNo = 0; $tableNo = 0
    while ($stack.Count -gt 0) {
        $node = $stack.Pop()
        if ($node.NamespaceURI -ne $wordNs) { continue }
        if ($node.LocalName -eq 'sdt') {
            $content = $node.SelectSingleNode('w:sdtContent', $Nsm)
            if ($content) { $children = @($content.ChildNodes); for ($i = $children.Count - 1; $i -ge 0; $i--) { $stack.Push($children[$i]) } }
        }
        elseif ($node.LocalName -eq 'p') {
            $paragraphNo++
            $text = Get-WordParagraphText $node $Nsm
            [pscustomobject]@{ Kind = '段落'; Cell = ('段落 {0}' -f $paragraphNo); Text = $text; Cells = @($text); Node = $node; Paragraphs = @(, @($node)) }
        }
        elseif ($node.LocalName -eq 'tbl') {
            $tableNo++; $rowNo = 0
            # 行は w:tbl の直下のほか、表の中の内容コントロール（w:sdt/w:sdtContent）などの中にもある。セルの中の表の行（外側の w:tbl が多い）は除く
            $tableDepth = $node.SelectNodes('ancestor-or-self::w:tbl', $Nsm).Count
            foreach ($tr in $node.SelectNodes(('.//w:tr[count(ancestor::w:tbl) = {0}]' -f $tableDepth), $Nsm)) {
                $rowNo++
                # セルの中のテキストボックスは Get-WordTextBoxes で別に読む
                $paragraphs = @(foreach ($tc in $tr.SelectNodes('w:tc | w:sdt/w:sdtContent/w:tc', $Nsm)) { , @($tc.SelectNodes('.//w:p[not(ancestor::w:txbxContent) and not(ancestor::mc:Fallback)]', $Nsm)) })
                $cells = @(foreach ($list in $paragraphs) { (@(foreach ($p in $list) { Get-WordParagraphText $p $Nsm }) | Where-Object { $_ }) -join "`n" })
                $text = (@($cells | ForEach-Object { $_ -replace '\s*\n\s*', ' ' })) -join ' | '
                [pscustomobject]@{ Kind = '表'; Cell = ('表 {0} の {1} 行目' -f $tableNo, $rowNo); Text = $text; Cells = $cells; Node = $tr; Paragraphs = $paragraphs }
            }
        }
    }
}

function Get-WordTextBoxText {
    #     テキストボックス（w:txbxContent）の中の段落の文字を改行でつなぐ（中にある別のテキストボックスの文字は含めない）
    param($Box, $Nsm)
    return (@(foreach ($p in (Get-WordTextBoxParagraphs $Box $Nsm)) { Get-WordParagraphText $p $Nsm }) | Where-Object { $_ }) -join "`n"
}

function Get-WordTextBoxParagraphs {
    #     テキストボックス（w:txbxContent）の中の段落（中にある別のテキストボックスの段落は含めない）
    param($Box, $Nsm)
    $depth = $Box.SelectNodes('ancestor-or-self::w:txbxContent', $Nsm).Count
    $fallback = $Box.SelectNodes('ancestor::mc:Fallback', $Nsm).Count
    $xpath = './/w:p[count(ancestor::w:txbxContent) = {0} and count(ancestor::mc:Fallback) = {1}]' -f $depth, $fallback
    return , $Box.SelectNodes($xpath, $Nsm)
}

function Get-WordTextBoxes {
    #     テキストボックスの文字（互換用の写し mc:Fallback は除く）。Name は「テキストボックス n」、Node は w:txbxContent
    param($Doc, $Nsm)
    $n = 0
    foreach ($box in $Doc.SelectNodes('//w:txbxContent[not(ancestor::mc:Fallback)]', $Nsm)) {
        $n++
        [pscustomobject]@{ Name = ('テキストボックス {0}' -f $n); Text = (Get-WordTextBoxText $box $Nsm); Node = $box }
    }
}

function Get-WordFields {
    #     文書のフィールド。Code は種類と引数（HYPERLINK "一覧.xlsx" \l "一覧!A1" など）、Nodes は引数を分けて持つ w:instrText、
    #     Attribute は 1 つの要素で書いたフィールド（w:fldSimple）の w:instr、Node はフィールドの始まり
    param($Doc)
    $wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $open = New-Object System.Collections.Generic.List[object]
    foreach ($n in $Doc.SelectNodes("//*[local-name()='fldChar' or local-name()='instrText' or local-name()='fldSimple']")) {
        if ($n.LocalName -eq 'fldSimple') {
            $a = $n.SelectSingleNode("@*[local-name()='instr']")
            if ($a) { [pscustomobject]@{ Code = $a.Value; Nodes = $null; Attribute = $a; Node = $n } }
            continue
        }
        if ($n.LocalName -eq 'instrText') { if ($open.Count -gt 0) { $open[$open.Count - 1].Nodes.Add($n) }; continue }
        $type = $n.GetAttribute('fldCharType', $wordNs)
        if ($type -eq 'begin') { $open.Add([pscustomobject]@{ Code = ''; Nodes = (New-Object System.Collections.Generic.List[object]); Attribute = $null; Node = $n }) }
        elseif ($type -eq 'end' -and $open.Count -gt 0) {
            $field = $open[$open.Count - 1]
            $open.RemoveAt($open.Count - 1)
            $field.Code = -join @($field.Nodes | ForEach-Object { $_.InnerText })
            if ($field.Code) { $field }
        }
    }
}

function Read-WordFieldCode {
    #     フィールドの種類と引数を分ける。Words は言葉の並び（Text・Quoted（" で囲んである）・Escaped（\ を \\ と書いてある）・場所の Index と Length）、Kind は種類、
    #     Book・Item・Anchor は、リンク先のファイル・ファイルの中の場所・\l の値の番号（無ければ -1）
    param([string] $Code)
    # フィールドの中では \ を \\ と書く。空白が無ければ " で囲まないこともある
    $words = @(foreach ($t in [regex]::Matches($Code, '"(?<q>(?:[^"\\]|\\.)*)"|(?<s>[^\s"]+)')) {
            [pscustomobject]@{ Text = ($t.Groups['q'].Value + $t.Groups['s'].Value).Replace('\\', '\'); Quoted = $t.Groups['q'].Success; Escaped = $t.Value.Contains('\\'); Raw = $t.Value; Index = $t.Index; Length = $t.Length }
        })
    $result = [pscustomobject]@{ Kind = ''; Words = $words; Book = -1; Item = -1; Anchor = -1 }
    if ($words.Count -eq 0) { return $result }
    $result.Kind = $words[0].Text.ToUpperInvariant()
    # スイッチ（\l など）でも、その値でもない引数
    $plain = New-Object System.Collections.Generic.List[int]
    for ($i = 1; $i -lt $words.Count; $i++) {
        if ($words[$i].Raw -notmatch '^\\[^\\]') { $plain.Add($i); continue }
        if ($words[$i].Raw -notmatch '^\\[lotcf*#@]$') { continue }
        if ($result.Kind -eq 'HYPERLINK' -and $words[$i].Raw -eq '\l' -and $i + 1 -lt $words.Count) { $result.Anchor = $i + 1 }
        $i++
    }
    if ($result.Kind -eq 'LINK') { $first = 1 } elseif (@('HYPERLINK', 'INCLUDETEXT', 'INCLUDEPICTURE') -contains $result.Kind) { $first = 0 } else { return $result }
    if ($plain.Count -gt $first) { $result.Book = $plain[$first] }
    if ($plain.Count -gt $first + 1 -and $result.Kind -ne 'HYPERLINK' -and $result.Kind -ne 'INCLUDEPICTURE') { $result.Item = $plain[$first + 1] }
    return $result
}

function Get-LinkedFile {
    #     リンク先のファイルのパス。同じ PC・共有フォルダのファイルでなければ空
    param([string] $Target, [string] $Dir)
    $path = ($Target -replace '#.*$', '')
    if (-not $path) { return '' }
    try {
        if ($path -match '^file:') {
            # file:///C:\設計書\一覧.xlsx、file:///\\server\share\一覧.xlsx、file://server/share/一覧.xlsx など
            $path = [uri]::UnescapeDataString($path.Substring(5)).Replace('\', '/').TrimStart('/')
            if ($path -notmatch '^[A-Za-z]:/') { $path = $(if ([System.IO.Path]::DirectorySeparatorChar -eq '\') { '//' } else { '/' }) + $path }
        }
        elseif ($path -match '^[A-Za-z][A-Za-z0-9+.\-]+:') { return '' }   # https: など
        else { $path = [uri]::UnescapeDataString($path) }
        $path = $path.Replace('\', [string][System.IO.Path]::DirectorySeparatorChar).Replace('/', [string][System.IO.Path]::DirectorySeparatorChar)
        # 「\設計書\一覧.xlsx」は、このブックと同じドライブの中
        if ($path -match '^[\\/](?![\\/])' -and [System.IO.Path]::GetPathRoot($Dir).Length -gt 1) { $path = [System.IO.Path]::GetPathRoot($Dir).TrimEnd('\', '/') + $path }
        return [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($Dir, $path))
    }
    catch { return '' }
}

function Get-WordGraphics {
    #     文書の中のグラフと SmartArt（互換用の写し mc:Fallback は除く）。Name は「グラフ n」「SmartArt n」、Node は a:graphic
    param($Doc)
    $count = @{ 'グラフ' = 0; 'SmartArt' = 0 }
    foreach ($data in $Doc.SelectNodes("//*[local-name()='graphicData'][*[local-name()='chart' or local-name()='relIds']][not(ancestor::*[local-name()='Fallback'])]")) {
        $kind = 'グラフ'
        if ($data.SelectSingleNode("*[local-name()='relIds']")) { $kind = 'SmartArt' }
        $count[$kind]++
        [pscustomobject]@{ Name = ('{0} {1}' -f $kind, $count[$kind]); Node = $data.ParentNode }
    }
}

function Read-WordComments {
    #     Word のコメント（comments.xml）の Id・Author・Text（段落は改行でつなぐ）
    param($Package)
    $doc = Read-PartXml -Package $Package -PartName 'word/comments.xml'
    if ($null -eq $doc) { return }
    $nsm = New-WordNamespaceManager $doc
    $wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    foreach ($cm in $doc.SelectNodes('//w:comment', $nsm)) {
        $text = (@(foreach ($p in $cm.SelectNodes('.//w:p', $nsm)) { Get-WordParagraphText $p $nsm }) | Where-Object { $_ }) -join "`n"
        [pscustomobject]@{ Id = $cm.GetAttribute('id', $wordNs); Author = $cm.GetAttribute('author', $wordNs); Text = $text }
    }
}

# ---------------------------------------------------------------- Excel・Word を動かす（Export-ExcelToPdf・Convert-OldFormat）

function Start-OfficeApplication {
    #     Excel か Word を、画面に出さず、警告もマクロも止めて起動する。使う人が開いている Excel・Word とは別に起動する。
    #     戻り値: @{ Kind; App; Pids（自分が起動したプロセス）; OpenMode（Excel のブックの開き方） }。終わったら Stop-OfficeApplication に渡す
    param([ValidateSet('Excel', 'Word')] [string] $Kind, [string] $OpenMode = 'Auto')
    $ErrorActionPreference = 'Stop'
    $process = @{ Excel = 'EXCEL'; Word = 'WINWORD' }[$Kind]
    $before = @(Get-Process -Name $process -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    try { $app = New-Object -ComObject "$Kind.Application" }
    catch { throw "$Kind を起動できません。デスクトップ版 $Kind がインストールされているか確認してください。 詳細: $($_.Exception.Message)" }
    $after = @(Get-Process -Name $process -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $session = [pscustomobject]@{ Kind = $Kind; App = $app; Pids = @($after | Where-Object { $before -notcontains $_ }); OpenMode = 'Full' }

    $app.Visible = $false
    if ($Kind -eq 'Excel') {
        $app.DisplayAlerts    = $false
        $app.AskToUpdateLinks = $false
        $app.EnableEvents     = $false
        $app.ScreenUpdating   = $false
    }
    else { $app.DisplayAlerts = 0 }   # wdAlertsNone
    try { $app.AutomationSecurity = 3 }   # msoAutomationSecurityForceDisable
    catch { Write-Warning ("{0} の AutomationSecurity を設定できませんでした（マクロが無効化されません）: {1}" -f $Kind, $_.Exception.Message) }
    if ($Kind -eq 'Excel') { $session.OpenMode = Get-WorkbookOpenMode $app $OpenMode }
    return $session
}

function Get-WorkbookOpenMode {
    #     Workbooks.Open の呼び出し形式を起動時に決める。
    #     省略可能引数（[Type]::Missing）の扱いは PowerShell と Excel のバージョンで差があり、
    #     環境によっては「Workbooks クラスの Open プロパティを取得できません」で失敗する。
    #     自分で作った空ブックで試すので、パスワード入力ダイアログが出る心配はない。
    param($Excel, [string] $Requested)
    if ($Requested -ne 'Auto') { return $Requested }
    $probe = Join-Path ([System.IO.Path]::GetTempPath()) ('xltools_probe_{0}.xlsx' -f [guid]::NewGuid().ToString('N'))
    $mode = 'Full'
    try {
        $tmp = $Excel.Workbooks.Add()
        try { $null = $tmp.SaveAs($probe, 51) } finally { $null = $tmp.Close($false) }
        try {
            $wb = $Excel.Workbooks.Open($probe, 0, $true, [Type]::Missing, 'x', 'x', $true)
            $null = $wb.Close($false)
        }
        catch {
            Write-Verbose ("省略可能引数つきの Open が使えません: {0}" -f $_.Exception.Message)
            $mode = 'Simple'
        }
    }
    catch { Write-Verbose ("Open 形式を判定できなかったため Full を使います: {0}" -f $_.Exception.Message) }
    finally { if (Test-Path -LiteralPath $probe) { Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue -WhatIf:$false -Confirm:$false } }
    if ($mode -eq 'Simple') { Write-Warning 'この環境では Workbooks.Open の省略可能引数が使えないため、簡易形式で開きます。パスワード保護されたファイルで入力ダイアログが表示される場合があります。' }
    return $mode
}

function Open-OfficeFile {
    #     ブック・文書を読み取り専用で開く。ダミーのパスワードを渡すことで、保護されたファイルは入力待ちにならず例外になる
    param($Session, [string] $FilePath)
    $ErrorActionPreference = 'Stop'
    # Excel はフルパス 218 文字を超えるブックを開けない（OS の 260 文字より手前で失敗する）
    if ($Session.Kind -eq 'Excel' -and $FilePath.Length -gt 218) { throw ("パスが長すぎます（{0} 文字）。Excel はフルパス 218 文字までしか開けません。" -f $FilePath.Length) }
    if (-not (Test-Path -LiteralPath $FilePath)) { throw "ファイルが見つかりません（OneDrive のオンライン専用ファイルの可能性があります）: $FilePath" }
    if ($Session.Kind -eq 'Excel') {
        if ($Session.OpenMode -eq 'Full') { return $Session.App.Workbooks.Open($FilePath, 0, $true, [Type]::Missing, 'x', 'x', $true) }
        return $Session.App.Workbooks.Open($FilePath, 0, $true)
    }
    # 引数: ファイル、変換の確認、読み取り専用、最近使ったファイルに足す、パスワード（文書・テンプレート）、開き直す、書き込みパスワード
    try { $doc = $Session.App.Documents.Open($FilePath, $false, $true, $false, 'x', 'x', $false, 'x') }
    catch {
        # Office の相互運用アセンブリが入った環境では、参照（[ref]）で渡さないと受け取らないことがある
        if ($_.Exception.Message -notmatch 'PSReference') { throw }
        $doc = $Session.App.Documents.Open([ref]$FilePath, [ref]$false, [ref]$true, [ref]$false, [ref]'x', [ref]'x', [ref]$false, [ref]'x')
    }
    if ($null -eq $doc) { throw 'Word で開けませんでした' }
    return $doc
}

function Close-OfficeFile {
    #     ブック・文書を、保存せずに閉じる（戻り値が呼び出し元の結果に混ざらないよう、捨てる）
    param($Session, $File)
    if ($null -eq $File) { return }
    if ($Session.Kind -eq 'Excel') { try { $null = $File.Close($false) } catch { } }
    else { try { $null = $File.Close(0) } catch { try { $null = $File.Close([ref]0) } catch { } } }   # wdDoNotSaveChanges
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($File) } catch { }
}

function Stop-OfficeApplication {
    #     自分が起動した Excel・Word を終わらせる。実行中に使う人が開いたファイルがこの Excel・Word に入っていることがあるので、
    #     そのときは終わらせず、画面に出しておく（終わらせると、書きかけの内容が消える）
    param($Session)
    if ($null -eq $Session -or $null -eq $Session.App) { return }
    $app = $Session.App
    $open = 0
    try { $open = [int]$(if ($Session.Kind -eq 'Excel') { $app.Workbooks.Count } else { $app.Documents.Count }) } catch { }
    if ($open -gt 0) {
        # 止めていた警告・画面の更新も、ふつうに使えるように戻す
        if ($Session.Kind -eq 'Excel') { foreach ($p in 'ScreenUpdating', 'EnableEvents', 'AskToUpdateLinks', 'DisplayAlerts', 'UserControl') { try { $app.$p = $true } catch { } } }
        else { try { $app.DisplayAlerts = -1 } catch { } }
        try { $app.Visible = $true } catch { }
        $Session.Pids = @()
        Write-Warning ('実行中に開かれた {0} のファイルが {1} 件あるので、{0} を閉じずに表示しました。' -f $Session.Kind, $open)
    }
    elseif ($Session.Kind -eq 'Excel') { try { $null = $app.Quit() } catch { } }
    else { try { $null = $app.Quit(0) } catch { try { $null = $app.Quit([ref]0) } catch { } } }
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch { }
    $app = $null
    $Session.App = $null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()

    # Quit しても残ることがあるため、自分が起動したプロセスだけ確実に落とす
    foreach ($id in $Session.Pids) {
        if (-not (Get-Process -Id $id -ErrorAction SilentlyContinue)) { continue }
        Start-Sleep -Seconds 2
        if (-not (Get-Process -Id $id -ErrorAction SilentlyContinue)) { continue }
        Write-Verbose "残存した $($Session.Kind) のプロセスを終了します (PID: $id)"
        Stop-Process -Id $id -Force -ErrorAction SilentlyContinue -WhatIf:$false -Confirm:$false
    }
}

# ---------------------------------------------------------------- ショートカット


function Add-ShellLinkType {
    #     ショートカット（.lnk）を読み書きする型（ExcelTools.ShellLink）を読み込む（Windows だけ。Install-SendTo.ps1・Install-ExcelTools.ps1 が使う）
    # ショートカット（.lnk）の読み書き。WScript.Shell はファイル名を ANSI のコードページで扱うため、
    # 日本語の名前は日本語版以外の Windows で保存できない。Unicode の IShellLinkW を直接使う
    if (-not ('ExcelTools.ShellLink' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;

namespace ExcelTools {
    [ComImport, Guid("000214F9-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IShellLinkW {
        void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszFile, int cch, IntPtr pfd, uint fFlags);
        void GetIDList(out IntPtr ppidl);
        void SetIDList(IntPtr pidl);
        void GetDescription([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszName, int cch);
        void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string pszName);
        void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszDir, int cch);
        void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string pszDir);
        void GetArguments([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszArgs, int cch);
        void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string pszArgs);
        void GetHotkey(out short pwHotkey);
        void SetHotkey(short wHotkey);
        void GetShowCmd(out int piShowCmd);
        void SetShowCmd(int iShowCmd);
        void GetIconLocation([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszIconPath, int cch, out int piIcon);
        void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string pszIconPath, int iIcon);
        void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string pszPathRel, uint dwReserved);
        void Resolve(IntPtr hwnd, uint fFlags);
        void SetPath([MarshalAs(UnmanagedType.LPWStr)] string pszFile);
    }

    [ComImport, Guid("00021401-0000-0000-C000-000000000046")]
    class CShellLink { }

    public class ShellLinkInfo {
        public string TargetPath;
        public string Arguments;
        public string WorkingDirectory;
        public string Description;
    }

    public static class ShellLink {
        public static void Save(string path, string targetPath, string arguments, string workingDirectory, string description) {
            IShellLinkW link = (IShellLinkW)new CShellLink();
            try {
                link.SetPath(targetPath);
                link.SetArguments(arguments);
                link.SetWorkingDirectory(workingDirectory);
                link.SetDescription(description);
                ((IPersistFile)link).Save(path, true);
            }
            finally { Marshal.FinalReleaseComObject(link); }
        }

        public static ShellLinkInfo Read(string path) {
            IShellLinkW link = (IShellLinkW)new CShellLink();
            try {
                ((IPersistFile)link).Load(path, 0);
                ShellLinkInfo info = new ShellLinkInfo();
                StringBuilder sb = new StringBuilder(32768);
                link.GetPath(sb, sb.Capacity, IntPtr.Zero, 0);
                info.TargetPath = sb.ToString();
                sb.Length = 0;
                link.GetArguments(sb, sb.Capacity);
                info.Arguments = sb.ToString();
                sb.Length = 0;
                link.GetWorkingDirectory(sb, sb.Capacity);
                info.WorkingDirectory = sb.ToString();
                sb.Length = 0;
                link.GetDescription(sb, sb.Capacity);
                info.Description = sb.ToString();
                return info;
            }
            finally { Marshal.FinalReleaseComObject(link); }
        }
    }
}
'@
    }
}

# ---------------------------------------------------------------- 検索パターンに必ず入る語（検索を速くするため）
#     ORDER_[A-Z]+ に一致する文字には、必ず ORDER_ が入る。こうした語を取り出し、語の無いセルを先に除く。
#     少しでも判断できない書き方があれば、語なし（空）を返す。語なしなら 1 つずつ見るので、遅くなるだけで結果は変わらない。

$regexGroupOpen  = [regex]::new('\G\(\?(:|=|!|<=|<!)')
$regexClass      = [regex]::new('\G\[\^?\]?(?:[^\]\\\[]|\\.)*\]', [System.Text.RegularExpressions.RegexOptions]::Singleline)
$regexEscape     = [regex]::new('\G\\(?:[dDwWsSbBAzZGtnrfvae]|[pP]\{[^}]*\}|u[0-9A-Fa-f]{4}|x[0-9A-Fa-f]{2})')
$regexQuantifier = [regex]::new('\G(?:[*+?]|\{([0-9]+)(?:,[0-9]*)?\})\??')

function Get-SearchWordLevel {
    #     どのセルを先に除けるか。0: 除けない　1: 数のセル　2: 数のセルと、文字・数式のセル
    param([string[]] $Words)

    if (-not $Words) { return 0 }
    $level = 2
    foreach ($w in $Words) {
        # 数・日付の文字（0-9 . + - E e : / 空白）だけの語は、数のセルにも一致する
        if ($w -notmatch '[^0-9.+\-Ee:/ ]') { return 0 }
        # 改行などの制御文字・数式の先頭に付ける =・前の文字と合わさる記号は、シートの XML の文字と同じ形とは限らない
        if ($w -match '[=\x00-\x1F\p{M}]') { $level = 1 }
    }
    return $level
}

function Get-RegexRequiredWord {
    #     正規表現に一致する文字に、必ずどれか 1 つは入る語。受注(番号|日) → 受注、受注.*|ORDER_[A-Z]+ → 受注, ORDER_。分からなければ空
    param([string] $Pattern)

    $state = @{ Text = $Pattern; At = 0; Ok = $true }
    $words = @(Read-RegexAlternatives $state)
    if (-not $state.Ok -or $state.At -lt $Pattern.Length) { return }
    return $words
}

function Read-RegexAlternatives {
    #     A|B|C を ) か終わりまで読む。どの選択肢にも必ず入る語があるときだけ、それを合わせて返す
    param($State)

    $all = New-Object System.Collections.Generic.List[string]
    $known = $true
    while ($true) {
        $words = @(Read-RegexSequence $State)
        if (-not $State.Ok) { return }
        if ($words.Count -eq 0) { $known = $false }
        foreach ($w in $words) { if (-not $all.Contains($w)) { $all.Add($w) } }
        if ($State.At -ge $State.Text.Length -or $State.Text[$State.At] -ne '|') { break }
        $State.At++
    }
    if ($known) { return $all.ToArray() }
}

function Read-RegexSequence {
    #     | か ) か終わりまでを読み、続けて書かれた文字と、( ) の中の語のうち、いちばん多くのセルを除けるものを返す
    param($State)

    $text = $State.Text
    $sets = New-Object System.Collections.Generic.List[object]
    $run  = New-Object System.Text.StringBuilder

    while ($State.At -lt $text.Length) {
        $c = $text[$State.At]
        if ($c -eq '|' -or $c -eq ')') { break }
        $literal = $null
        $group = @()

        if ($c -eq '(') {
            $look = $false
            if ($State.At + 1 -lt $text.Length -and $text[$State.At + 1] -eq '?') {
                # (?i) などの指定や、名前付きの組は扱わない
                $m = $regexGroupOpen.Match($text, $State.At)
                if (-not $m.Success) { $State.Ok = $false; return }
                $look = $m.Groups[1].Value -ne ':'
                $State.At += $m.Length
            }
            else { $State.At++ }
            $group = @(Read-RegexAlternatives $State)
            if (-not $State.Ok -or $State.At -ge $text.Length) { $State.Ok = $false; return }
            $State.At++
            if ($look) { $group = @() }   # 前後を確かめるだけの組（(?!…) など）の語は、入るとは限らない
        }
        elseif ($c -eq '[') {
            $m = $regexClass.Match($text, $State.At)
            if (-not $m.Success) { $State.Ok = $false; return }
            $State.At += $m.Length
        }
        elseif ($c -eq '\') {
            $m = $regexEscape.Match($text, $State.At)
            if ($m.Success) { $State.At += $m.Length }
            else {
                # \. や \( のような記号だけを、その文字として扱う
                if ($State.At + 1 -ge $text.Length) { $State.Ok = $false; return }
                $literal = $text[$State.At + 1]
                if ([char]::IsLetterOrDigit($literal) -or $literal -eq '_') { $State.Ok = $false; return }
                $State.At += 2
            }
        }
        elseif ($c -eq '.' -or $c -eq '^' -or $c -eq '$') { $State.At++ }
        elseif ($regexQuantifier.Match($text, $State.At).Success) { $State.Ok = $false; return }
        else { $literal = $c; $State.At++ }

        # 後ろの繰り返し（* + ? {n,m}）は、直前の 1 文字か組だけにかかる。0 回でもよいものは、入るとは限らない
        $q = $regexQuantifier.Match($text, $State.At)
        $optional = $false
        if ($q.Success) {
            $State.At += $q.Length
            $first = $q.Value[0]
            $optional = $first -eq '*' -or $first -eq '?' -or ($first -eq '{' -and $q.Groups[1].Value -notmatch '[1-9]')
        }

        if ($null -ne $literal -and -not $optional) { [void]$run.Append($literal) }
        if ($null -eq $literal -or $q.Success) {
            if ($run.Length -gt 0) { $sets.Add(@($run.ToString())); [void]$run.Clear() }
            if ($group.Count -gt 0 -and -not $optional) { $sets.Add($group) }
        }
    }
    if ($run.Length -gt 0) { $sets.Add(@($run.ToString())) }

    # 除けるセルの多いもの → 語の長いもの の順に選ぶ
    $best = $null
    $bestScore = -1
    foreach ($set in $sets) {
        $shortest = ($set | ForEach-Object { $_.Length } | Measure-Object -Minimum).Minimum
        $score = (Get-SearchWordLevel $set) * 100000 + [math]::Min($shortest, 99999)
        if ($score -gt $bestScore) { $best = $set; $bestScore = $score }
    }
    if ($best) { return $best }
}

# ---------------------------------------------------------------- 何ファイルかを同時に処理する
#     ファイルごとに時間のかかるツール（検索・提出前チェック・差分）で使う。少し処理してみて、残りにまだ時間がかかりそうなら、
#     そのツール自身を別の実行空間（runspace）でも動かし、残りを分けて処理する。1 つ分の処理のしかたは変わらない（どちらも Read）。
#     結果は、1 つずつ処理したときと同じ順に受け取る。使う側の形:
#       $read = { param($Item, $Ahead) 1 つ分を処理して、結果を @{ Later = $false; … } で返す }
#       if (Test-ToolWorker $PSCommandPath) { Invoke-ToolWorker $read; return }     # 別の実行空間で動いているとき
#       $work = New-ToolWork $PSCommandPath @{ ツールの引数 } $items
#       try { for (…) { $result = Get-ToolResult $work $i $read } } finally { Stop-ToolWork $work }
#     Items の 1 つ分は @{ Length = ファイルの大きさ; … }。同時に読まれるので、中身は文字と数だけにする。
#     Ahead は、順番より先に処理しているとき $true。Excel を使うもの・読めなかったものは Later を $true にして返すと、順番が来たときに 1 つだけで処理し直す

$script:AheadAfter     = 500    # 1 つずつ処理してみる時間（ミリ秒）
$script:AheadRest      = 1500   # 残りにこれより長くかかりそうなら、同時に処理する（ミリ秒）。始めるのにも 0.5 秒ほどかかるので、短いときは始めない
$script:MaxAheadLength = 2MB    # これより大きいファイルは、同時には処理しない（いくつも開くとメモリを使いすぎる）

function New-ToolWork {
    #     Serial: 同時には処理しない
    param([string] $Tool, [hashtable] $Options, [object[]] $Items, [switch] $Serial)

    $rest = [long]0
    foreach ($item in $Items) { $rest += $item.Length }
    return [pscustomobject]@{
        Tool = $Tool; Options = $Options; Items = $Items; Serial = [bool]$Serial
        Workers = $null; Queue = $null; Results = $null                        # 同時に処理しているとき（Start-ToolWorkers）
        Watch = New-Object System.Diagnostics.Stopwatch; Done = [long]0; Rest = $rest   # 1 つずつ処理した時間と、済んだ・残りの大きさ
    }
}

function Test-ToolWorker {
    #     Tool が、別の実行空間で動いているか（その中から呼んだほかのツールは $false）
    param([string] $Tool)
    return ($global:ExcelToolsWorker -is [hashtable] -and $global:ExcelToolsWorker.Tool -eq $Tool)
}

function Invoke-ToolWorker {
    #     別の実行空間で、まだ処理していないものが無くなるまで処理する
    param([scriptblock] $Read)
    $shared = $global:ExcelToolsWorker
    $next = 0
    while ($shared.Queue.TryDequeue([ref]$next)) { $shared.Results[$next] = Invoke-ToolItem $shared.Items[$next] $Read }
}

function Invoke-ToolItem {
    #     1 つ分を、順番より先に処理する
    param($Item, [scriptblock] $Read)
    if ($Item.Length -gt $script:MaxAheadLength) { return @{ Later = $true } }
    try { return (& $Read $Item $true) }
    catch { return @{ Later = $true } }
}

function Start-ToolWorkers {
    #     From 番目（0 始まり）からを、別の実行空間でも処理し始める。始められなければ、ここだけで処理する
    param($Work, [int] $From)

    $Work.Workers = New-Object System.Collections.Generic.List[object]
    $Work.Queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[int]'                     # まだ誰も処理していないものの番号
    $Work.Results = New-Object 'System.Collections.Concurrent.ConcurrentDictionary[int,object]'       # 番号 → 結果
    for ($i = $From; $i -lt $Work.Items.Count; $i++) { $Work.Queue.Enqueue($i) }
    $shared = @{ Tool = $Work.Tool; Items = $Work.Items; Queue = $Work.Queue; Results = $Work.Results; Culture = [System.Threading.Thread]::CurrentThread.CurrentCulture }
    $code = {
        param($Shared, $Options)
        [System.Threading.Thread]::CurrentThread.CurrentCulture = $Shared.Culture
        $global:ExcelToolsWorker = $Shared
        & $Shared.Tool @Options
    }
    $count = [math]::Min([Environment]::ProcessorCount - 1, 3)   # ここでも処理するので、足すのは 3 つまで
    try {
        for ($i = 0; $i -lt $count; $i++) {
            $ps = [powershell]::Create()
            [void]$ps.AddScript($code.ToString()).AddArgument($shared).AddArgument($Work.Options)
            $Work.Workers.Add([pscustomobject]@{ PowerShell = $ps; Handle = $ps.BeginInvoke() })
        }
    }
    catch { Write-Verbose ("同時に処理できないので、1 つずつ処理します: {0}" -f $_.Exception.Message) }
}

function Receive-ToolResult {
    #     同時に処理しているときの、Index 番目の結果。まだ無ければ、待つあいだに、ここでも残りを処理する。処理できていなければ $null
    param($Work, [int] $Index, [scriptblock] $Read)

    $result = $null
    $next = 0
    while (-not $Work.Results.TryRemove($Index, [ref]$result)) {
        if ($Work.Queue.TryDequeue([ref]$next)) {
            $Work.Results[$next] = Invoke-ToolItem $Work.Items[$next] $Read
            continue
        }
        # 残りは、どれかの実行空間が処理している途中。どれも終わっているのに結果が無ければ（途中で止まったなど）、呼び出し側で処理する
        if (@($Work.Workers | Where-Object { -not $_.Handle.IsCompleted }).Count -eq 0) {
            if (-not $Work.Results.TryRemove($Index, [ref]$result)) { return $null }
            break
        }
        Start-Sleep -Milliseconds 5
    }
    return $result
}

function Get-ToolResult {
    #     Index 番目（0 始まり）の結果。はじめから順に呼ぶ
    param($Work, [int] $Index, [scriptblock] $Read)

    $item = $Work.Items[$Index]
    $result = $null
    if ($Work.Workers) { $result = Receive-ToolResult $Work $Index $Read }
    if ($null -eq $result -or $result.Later) {
        $Work.Watch.Start()
        $result = & $Read $item $false
        $Work.Watch.Stop()
    }
    $Work.Done += $item.Length
    $Work.Rest -= $item.Length
    if (-not $Work.Serial -and $null -eq $Work.Workers -and $Work.Items.Count - $Index -gt 3 -and $Work.Watch.ElapsedMilliseconds -ge $script:AheadAfter -and
        $Work.Watch.ElapsedMilliseconds * $Work.Rest / [math]::Max($Work.Done, 1) -ge $script:AheadRest) { Start-ToolWorkers $Work ($Index + 1) }
    return $result
}

function Stop-ToolWork {
    param($Work)
    if ($null -eq $Work -or $null -eq $Work.Workers) { return }
    $next = 0
    while ($Work.Queue.TryDequeue([ref]$next)) { }   # 途中でやめたときは、残りを処理させない
    foreach ($w in $Work.Workers) {
        try { $w.PowerShell.Stop() } catch { }
        $w.PowerShell.Dispose()
    }
}

Export-ModuleMember -Function *
