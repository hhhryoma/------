[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string[]] $Path = @('.'),

    [string] $OutDir,

    [string] $OutFile,

    [switch] $Force,

    [switch] $CellAddress,

    [switch] $TextConv,

    [switch] $NoRecurse,

    [switch] $NoExcel
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
$searchScript = Join-Path $PSScriptRoot 'Search-Excel.ps1'

if ($OutDir) { $OutDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir) }
if ($OutFile) {
    if ($OutDir) { throw '-OutFile と -OutDir は同時に指定できません' }
    if ($TextConv) { throw '-TextConv と -OutFile は同時に指定できません' }
    $OutFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutFile)
    # 設計書を上書きしないように、文字のファイルの名前だけにする
    if (@('.txt', '.md') -notcontains [System.IO.Path]::GetExtension($OutFile).ToLowerInvariant()) { throw "-OutFile には .txt か .md のファイルを指定してください: $OutFile" }
}
if ($TextConv) {
    # git の textconv から呼ばれるとき: 標準出力には Markdown だけを書く（進捗の表示も出さない）
    if ($OutDir) { throw '-TextConv と -OutDir は同時に指定できません' }
    $ProgressPreference = 'SilentlyContinue'
}

$wordExtensions = @('.docx', '.docm')
$extensions = @('.xlsx', '.xlsm', '.xltx', '.xltm', '.xls', '.xlsb') + $wordExtensions

# ---------------------------------------------------------------- 変換するファイル


$files = New-Object System.Collections.Generic.List[object]
$seen = @{}
$oldWord = @{}   # 古い形式（.doc）のため変換しない文書
$unread = @{}    # 中の文字を読めない文書（PowerPoint・PDF など）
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
            if ($f.Extension -eq '.doc' -and -not $f.Name.StartsWith('~$')) { $oldWord[$f.FullName] = $f.FullName.Substring($root.Length).TrimStart('\', '/') }
            if ($f.Extension -ne '.doc' -and $extensions -notcontains $f.Extension.ToLowerInvariant()) { Add-SkippedFile $unread $f $f.FullName.Substring($root.Length).TrimStart('\', '/') }
            if ($extensions -notcontains $f.Extension.ToLowerInvariant() -or $f.Name.StartsWith('~$') -or $seen.ContainsKey($f.FullName)) { continue }
            $seen[$f.FullName] = $true
            $rel = $f.FullName.Substring($root.Length).TrimStart('\', '/')
            $files.Add([pscustomobject]@{ Info = $f; Relative = $rel; Target = $null })
        }
    }
}
if ($TextConv -and $files.Count -ne 1) { throw '-TextConv には Excel か Word のファイルを 1 つ指定してください' }
Write-OldFormatNotice $oldWord '変換していない' -Word
if (-not $TextConv) { Write-SkippedNotice $unread '中の文字を読めないため、変換していない' }

# -OutDir: 元のフォルダ構成のまま .md を作る。元のファイルより新しい .md があるファイルは変換しない（-Force で変換する）。
# 同じ .md になるファイル（同じフォルダの 設計書.xlsx と 設計書.docx など）は、重ならないよう名前に拡張子も含める（設計書.xlsx.md）
$todo = New-Object System.Collections.Generic.List[object]
$skipped = 0
$sameName = @{}
if ($OutDir) {
    foreach ($f in $files) {
        $relDir = [System.IO.Path]::GetDirectoryName($f.Relative)
        $name = [System.IO.Path]::GetFileNameWithoutExtension($f.Info.Name) + '.md'
        if ($relDir) { $f.Target = Join-Path (Join-Path $OutDir $relDir) $name } else { $f.Target = Join-Path $OutDir $name }
        $key = $f.Target.ToUpperInvariant()
        $sameName[$key] = 1 + [int]$sameName[$key]
    }
}
foreach ($f in $files) {
    if ($OutDir) {
        if ($sameName[$f.Target.ToUpperInvariant()] -gt 1) {
            $f.Target = Join-Path ([System.IO.Path]::GetDirectoryName($f.Target)) ($f.Info.Name + '.md')
        }
        if (-not $Force -and (Test-Path -LiteralPath $f.Target) -and (Get-Item -LiteralPath $f.Target).LastWriteTimeUtc -ge $f.Info.LastWriteTimeUtc) { $skipped++; continue }
    }
    $todo.Add($f)
}

# ---------------------------------------------------------------- 画像


function New-AssetWriter {
    #     画像のファイルの書き出し先（Save-Asset・Remove-OldAssets）。Dir は .assets フォルダ（空なら書き出さない）、Link は .md からの相対パス
    param([string] $Dir, [string] $Link)
    return [pscustomobject]@{ Dir = $Dir; Link = $Link; Saved = @{}; Names = @{} }
}

function Save-Asset {
    #     画像のパーツ（Media）の Hash（中身の目印）と Link。Dir があれば、画像のファイルを書き出す（同じパーツは 1 回だけ）
    param($Assets, $Package, [string] $Media)
    if ($Assets.Saved.ContainsKey($Media)) { return $Assets.Saved[$Media] }
    $asset = [pscustomobject]@{ Hash = ''; Link = '' }
    $Assets.Saved[$Media] = $asset
    $entry = $null
    if ($Media) { $entry = Get-PackageEntry -Package $Package -PartName $Media }
    if ($null -eq $entry) { return $asset }
    $ms = New-Object System.IO.MemoryStream
    $in = $entry.Open()
    try { $in.CopyTo($ms) } finally { $in.Dispose() }
    $bytes = $ms.ToArray()
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { $asset.Hash = [System.BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-', '').Substring(0, 16).ToLowerInvariant() } finally { $sha.Dispose() }
    if ($Assets.Dir) {
        # 名前はパーツの名前（image1.png など）。違うフォルダの同じ名前のパーツは番号を付けて分ける
        $name = [System.IO.Path]::GetFileName($Media)
        if ($Assets.Names.ContainsKey($name.ToUpperInvariant())) { $name = '{0}_{1}' -f ($Assets.Names.Count + 1), $name }
        $Assets.Names[$name.ToUpperInvariant()] = $true
        if (-not (Test-Path -LiteralPath $Assets.Dir)) { New-Item -ItemType Directory -Force -Path $Assets.Dir | Out-Null }
        [System.IO.File]::WriteAllBytes((Join-Path $Assets.Dir $name), $bytes)
        $asset.Link = $Assets.Link + '/' + $name
    }
    return $asset
}

function Remove-OldAssets {
    #     前に書き出した画像のうち、今のファイルに無いものを消す（画像が 1 つも無ければフォルダも消す）
    param($Assets)
    if (-not $Assets.Dir -or -not (Test-Path -LiteralPath $Assets.Dir)) { return }
    foreach ($old in @(Get-ChildItem -LiteralPath $Assets.Dir -File)) { if (-not $Assets.Names.ContainsKey($old.Name.ToUpperInvariant())) { Remove-Item -LiteralPath $old.FullName -Force } }
    if (@(Get-ChildItem -LiteralPath $Assets.Dir -Force).Count -eq 0) { Remove-Item -LiteralPath $Assets.Dir -Force }
}

function Get-BookPictures {
    #     ブックの画像（シート名 → Name・Text（代替テキスト）・Cell・Width・Height・Hash・Hidden・Link）。.xlsx / .xlsm だけ
    #     （.xls などと、読めないブック（パスワード付きなど）は空）。
    #     Assets（New-AssetWriter）に書き出し先があれば、画像のファイルを書き出して Link を付ける
    param([string] $FilePath, $Assets)
    $result = @{}
    $drawings = $null
    try { $drawings = Read-BookDrawings $FilePath } catch { $drawings = $null }
    if ($drawings) {
        $pkg = $null
        try {
            foreach ($sheet in $drawings.Keys) {
                $list = New-Object System.Collections.Generic.List[object]
                foreach ($it in $drawings[$sheet]) {
                    if ($it.Kind -ne 'pic') { continue }
                    $link = ''
                    if ($Assets.Dir -and $it.Media) {
                        if ($null -eq $pkg) { $pkg = Open-ZipPackage $FilePath }
                        $link = (Save-Asset $Assets $pkg $it.Media).Link
                    }
                    $list.Add([pscustomobject]@{ Name = $it.Name; Text = $it.Descr; Cell = $it.Cell; Width = $it.Width; Height = $it.Height; Hash = $it.Hash; Hidden = $it.Hidden; Link = $link })
                }
                # 配列で渡す（New-Object で作った List を @() で囲むと、PowerShell 7.4 では止まることがある）
                if ($list.Count -gt 0) { $result[$sheet] = $list.ToArray() }
            }
        }
        finally { if ($pkg) { $pkg.Zip.Dispose() } }
    }
    return $result
}

# ---------------------------------------------------------------- Word（.docx / .docm）

$wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function Get-WordValue {
    #     XPath の要素の w:val。要素が無ければ $null
    param($Node, [string] $XPath, $Nsm)
    $n = $Node.SelectSingleNode($XPath, $Nsm)
    if ($null -eq $n) { return $null }
    return $n.GetAttribute('val', $wordNs)
}

function Read-WordStyles {
    #     段落のスタイル（styles.xml）: スタイルの ID → Name・Level（見出しの段。0 が見出し 1、9 は本文）・NumId・Ilvl（段落番号）。
    #     元にしたスタイル（basedOn）の設定も引き継ぐ。Default は、段落にスタイルの指定が無いときのスタイルの ID
    param($Package)
    $styles = @{}
    $default = ''
    $doc = Read-PartXml -Package $Package -PartName 'word/styles.xml'
    if ($null -eq $doc) { return [pscustomobject]@{ Styles = $styles; Default = $default } }
    $nsm = New-WordNamespaceManager $doc
    foreach ($s in $doc.SelectNodes("/w:styles/w:style[not(@w:type) or @w:type='paragraph']", $nsm)) {
        $id = $s.GetAttribute('styleId', $wordNs)
        $style = @{ Name = [string](Get-WordValue $s 'w:name' $nsm); BasedOn = (Get-WordValue $s 'w:basedOn' $nsm); Level = (Get-WordValue $s 'w:pPr/w:outlineLvl' $nsm); NumId = (Get-WordValue $s 'w:pPr/w:numPr/w:numId' $nsm); Ilvl = (Get-WordValue $s 'w:pPr/w:numPr/w:ilvl' $nsm) }
        # 組み込みの見出しの名前は、日本語版の Word でも「heading 1」
        if ($null -eq $style.Level -and $style.Name -match '^heading ([1-9])$') { $style.Level = [string]([int]$Matches[1] - 1) }
        $styles[$id] = $style
        if (@('1', 'true', 'on') -contains $s.GetAttribute('default', $wordNs)) { $default = $id }
    }
    foreach ($id in @($styles.Keys)) {
        $base = $styles[$id].BasedOn
        for ($n = 0; $n -lt 20 -and $base -and $styles.ContainsKey($base); $n++) {
            foreach ($k in 'Level', 'NumId', 'Ilvl') { if ($null -eq $styles[$id][$k]) { $styles[$id][$k] = $styles[$base][$k] } }
            $base = $styles[$base].BasedOn
        }
    }
    return [pscustomobject]@{ Styles = $styles; Default = $default }
}

function Read-WordNumbering {
    #     段落番号・箇条書きの定義（numbering.xml）。Nums: 番号の ID → 定義（Abstract）と、始まりの番号の上書き（Starts）。
    #     Levels: 定義 → 段ごとの Start・Format・Text（「%1.%2」など）・Style。Counters は、いまの番号（Get-WordNumberLabel が進める）
    param($Package)
    $result = [pscustomobject]@{ Nums = @{}; Levels = @{}; Counters = @{}; Used = @{} }
    $doc = Read-PartXml -Package $Package -PartName 'word/numbering.xml'
    if ($null -eq $doc) { return $result }
    $nsm = New-WordNamespaceManager $doc
    $linked = @{}   # リストのスタイル → 中身のある定義
    foreach ($a in $doc.SelectNodes('/w:numbering/w:abstractNum', $nsm)) {
        $levels = @{}
        foreach ($l in $a.SelectNodes('w:lvl', $nsm)) {
            $start = 1
            $startText = Get-WordValue $l 'w:start' $nsm
            if ($startText) { $start = [int]$startText }
            $format = Get-WordValue $l 'w:numFmt' $nsm
            # 独自の書式などは mc:AlternateContent に入っている
            if ($null -eq $format) { $format = Get-WordValue $l './/w:numFmt[ancestor::mc:Fallback]' $nsm }
            if (-not $format) { $format = 'decimal' }
            $levels[[int]$l.GetAttribute('ilvl', $wordNs)] = @{ Start = $start; Format = $format; Text = [string](Get-WordValue $l 'w:lvlText' $nsm); Style = (Get-WordValue $l 'w:pStyle' $nsm); Legal = ($null -ne $l.SelectSingleNode('w:isLgl', $nsm)) }
        }
        $id = $a.GetAttribute('abstractNumId', $wordNs)
        $result.Levels[$id] = $levels
        $link = Get-WordValue $a 'w:styleLink' $nsm
        if ($link) { $linked[$link] = $id }
    }
    foreach ($a in $doc.SelectNodes('/w:numbering/w:abstractNum[w:numStyleLink]', $nsm)) {
        $link = Get-WordValue $a 'w:numStyleLink' $nsm
        if ($linked.ContainsKey($link)) { $result.Levels[$a.GetAttribute('abstractNumId', $wordNs)] = $result.Levels[$linked[$link]] }
    }
    foreach ($n in $doc.SelectNodes('/w:numbering/w:num', $nsm)) {
        $starts = @{}
        foreach ($o in $n.SelectNodes('w:lvlOverride', $nsm)) {
            $start = Get-WordValue $o 'w:startOverride' $nsm
            if ($start) { $starts[[int]$o.GetAttribute('ilvl', $wordNs)] = [int]$start }
        }
        $result.Nums[$n.GetAttribute('numId', $wordNs)] = @{ Abstract = (Get-WordValue $n 'w:abstractNumId' $nsm); Starts = $starts }
    }
    return $result
}

function Format-WordNumber {
    #     番号を、段落番号の書式（全角・①・ア・イ・a・i・一 など）の文字にする。知らない書式は 1, 2, 3
    param([int] $Number, [string] $Format)
    $pick = { param([string] $chars) if ($Number -ge 1 -and $Number -le $chars.Length) { return [string]$chars[$Number - 1] }; return [string]$Number }
    switch -Regex ($Format) {
        '^none$' { return '' }
        '^decimalZero$' { return $Number.ToString('00') }
        '^decimalFullWidth2?$' {
            $wide = ''
            foreach ($c in ([string]$Number).ToCharArray()) { $wide += [string][char]([int]$c - 0x30 + 0xFF10) }
            return $wide
        }
        '^decimalEnclosedCircle' { if ($Number -ge 1 -and $Number -le 20) { return [string][char](0x2460 + $Number - 1) }; return [string]$Number }
        '^aiueo(FullWidth)?$' { return & $pick 'アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン' }
        '^iroha(FullWidth)?$' { return & $pick 'イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス' }
        '^(upper|lower)Letter$' {
            if ($Number -lt 1) { return [string]$Number }
            # 27 番目からは AA・BB のように重ねる
            $letter = [string][char](0x41 + ($Number - 1) % 26) * ([int][math]::Floor(($Number - 1) / 26) + 1)
            if ($Format -eq 'lowerLetter') { return $letter.ToLowerInvariant() }
            return $letter
        }
        '^(upper|lower)Roman$' {
            $rest = $Number; $roman = ''
            foreach ($p in @(1000, 'M'), @(900, 'CM'), @(500, 'D'), @(400, 'CD'), @(100, 'C'), @(90, 'XC'), @(50, 'L'), @(40, 'XL'), @(10, 'X'), @(9, 'IX'), @(5, 'V'), @(4, 'IV'), @(1, 'I')) {
                while ($rest -ge $p[0]) { $roman += $p[1]; $rest -= $p[0] }
            }
            if ($Format -eq 'lowerRoman') { return $roman.ToLowerInvariant() }
            return $roman
        }
        '^(japaneseCounting|chineseCounting|chineseCountingThousand|ideographDigital|taiwaneseCountingThousand)$' {
            if ($Number -lt 1 -or $Number -gt 99) { return [string]$Number }
            $digits = ' 一二三四五六七八九'
            $tens = [int][math]::Floor($Number / 10); $ones = $Number % 10
            $kanji = ''
            if ($tens -gt 1) { $kanji += $digits[$tens] }
            if ($tens -gt 0) { $kanji += '十' }
            if ($ones -gt 0) { $kanji += $digits[$ones] }
            return $kanji
        }
    }
    return [string]$Number
}

function Get-WordNumberLabel {
    #     段落番号を 1 つ進めて、その文字（「1.2」「(1)」「①」など）を返す。箇条書きの記号は「・」、番号が無ければ $null
    param($Numbering, [string] $NumId, [int] $Ilvl)
    if ($NumId -eq '0' -or -not $Numbering.Nums.ContainsKey($NumId)) { return $null }
    $num = $Numbering.Nums[$NumId]
    $levels = $Numbering.Levels[[string]$num.Abstract]
    if ($null -eq $levels -or -not $levels.ContainsKey($Ilvl)) { return $null }
    if ($levels[$Ilvl].Format -eq 'bullet') { return '・' }

    # 同じ定義の番号は続けて数える。始まりの番号の上書きがある番号は、初めて使うところで数え直す
    if (-not $Numbering.Counters.ContainsKey([string]$num.Abstract)) { $Numbering.Counters[[string]$num.Abstract] = @{} }
    $counter = $Numbering.Counters[[string]$num.Abstract]
    $first = '{0}/{1}' -f $NumId, $Ilvl
    if ($num.Starts.ContainsKey($Ilvl) -and -not $Numbering.Used.ContainsKey($first)) { $counter[$Ilvl] = $num.Starts[$Ilvl] }
    elseif ($counter.ContainsKey($Ilvl)) { $counter[$Ilvl]++ }
    else { $counter[$Ilvl] = $levels[$Ilvl].Start }
    $Numbering.Used[$first] = $true
    foreach ($k in @($counter.Keys)) { if ($k -gt $Ilvl) { $counter.Remove($k) } }

    $label = $levels[$Ilvl].Text
    foreach ($m in @([regex]::Matches($label, '%([1-9])'))) {
        $k = [int]$m.Groups[1].Value - 1
        if (-not $levels.ContainsKey($k)) { continue }
        $value = $levels[$k].Start
        if ($counter.ContainsKey($k)) { $value = $counter[$k] }
        $format = $levels[$k].Format
        if ($levels[$Ilvl].Legal) { $format = 'decimal' }
        $label = $label.Replace($m.Value, (Format-WordNumber $value $format))
    }
    return $label.Trim()
}

function Get-WordParagraphInfo {
    #     段落（w:p）の Level（見出しの段。本文は $null）・Label（段落番号。箇条書きの記号は「・」）・Indent（箇条書きの段）・Toc（目次の行）・Text
    param($Paragraph, $Nsm, $Styles, $Numbering, [hashtable] $Notes)
    $id = $null; $level = $null; $numId = $null; $ilvl = $null
    $props = $Paragraph.FirstChild   # w:pPr は段落の先頭にある
    if ($props -and $props.LocalName -eq 'pPr') {
        foreach ($n in $props.ChildNodes) {
            switch ($n.LocalName) {
                'pStyle' { $id = $n.GetAttribute('val', $wordNs) }
                'outlineLvl' { $level = $n.GetAttribute('val', $wordNs) }
                'numPr' {
                    $numId = Get-WordValue $n 'w:numId' $Nsm
                    $ilvl = Get-WordValue $n 'w:ilvl' $Nsm
                }
            }
        }
    }
    if (-not $id) { $id = $Styles.Default }
    $style = $null
    if ($id -and $Styles.Styles.ContainsKey($id)) { $style = $Styles.Styles[$id] }

    if ($style) {
        if ($null -eq $level) { $level = $style.Level }
        if ($null -eq $ilvl) { $ilvl = $style.Ilvl }
        if ($null -eq $numId) {
            $numId = $style.NumId
            # 見出しなどのスタイルに結び付いた番号は、定義の側に段が書いてある
            if ($null -eq $ilvl -and $numId -and $Numbering.Nums.ContainsKey($numId)) {
                $levels = $Numbering.Levels[[string]$Numbering.Nums[$numId].Abstract]
                if ($levels) { foreach ($k in $levels.Keys) { if ($levels[$k].Style -eq $id) { $ilvl = $k } } }
            }
        }
    }
    if ($null -ne $level -and [int]$level -ge 9) { $level = $null }
    if ($null -eq $ilvl) { $ilvl = 0 }
    $label = $null
    if ($numId) { $label = Get-WordNumberLabel $Numbering $numId ([int]$ilvl) }
    $indent = [int]$ilvl
    # 組み込みのスタイル「箇条書き 2」「段落番号 2」などは、段の違いを別の定義の 1 段目で表す
    if ($style -and $indent -eq 0 -and $style.Name -match '^List (Bullet|Number) ([2-5])$') { $indent = [int]$Matches[2] - 1 }
    return [pscustomobject]@{
        Level = $level; Indent = $indent
        Label = $label
        Toc = [bool]($style -and $style.Name -match '^toc( |$)')
        Text = (Get-WordLineText $Paragraph $Nsm $Notes)
    }
}

function Get-WordLineText {
    #     段落の文字。取り消し線のある文書（$script:WordStrike）では、取り消し線の部分を ~~ で囲む
    param($Paragraph, $Nsm, [hashtable] $Notes)
    if (-not $script:WordStrike) { return (Get-WordParagraphText $Paragraph $Nsm $Notes) }
    $text = Get-WordParagraphText $Paragraph $Nsm $Notes -MarkStrike
    if (-not [string]::Equals($text, (Get-WordParagraphText $Paragraph $Nsm $Notes), [System.StringComparison]::Ordinal)) { $script:StrikeCount++ }
    return $text
}

function ConvertTo-WordLine {
    #     段落の文字を 1 行にする（タブは空白、段落の中の改行は <br>）
    param([string] $Text, [switch] $InTable)
    return (ConvertTo-MarkdownText $Text.Replace("`t", ' ') -InTable:$InTable)
}

function Join-WordLabel {
    #     段落番号と文字をつなぐ（箇条書きの記号「・」は、空白を入れずに付ける）
    param([string] $Label, [string] $Text)
    if (-not $Label) { return $Text }
    if (-not $Text) { return $(if ($Label -eq '・') { '' } else { $Label }) }
    if ($Label -eq '・') { return $Label + $Text }
    return $Label + ' ' + $Text
}

function Add-WordTable {
    #     表の行（Get-WordBlocks の表のブロック）を Markdown の表にして Lines に足す。1 行目を見出しにする（2 行の見出しは 1 行にまとめる）。
    #     横に結合したセルは左の列に値を書き、残りの列は空にする。1 つのセルだけの表（囲み）は、段落にする
    param($Blocks, $Lines, $Nsm, $Styles, $Numbering, [hashtable] $Notes)
    $rows = New-Object System.Collections.Generic.List[object]
    $width = 0
    $span = $false
    foreach ($b in $Blocks) {
        if ($b.Node.SelectSingleNode('w:trPr/w:del', $Nsm)) { continue }   # 変更履歴で削除した行
        $values = New-Object System.Collections.Generic.List[string]
        $before = Get-WordValue $b.Node 'w:trPr/w:gridBefore' $Nsm
        for ($i = 0; $i -lt [int]$before; $i++) { $values.Add('') }
        # セルの選び方・中の段落の選び方は Get-WordBlocks と同じ
        foreach ($tc in $b.Node.SelectNodes('w:tc | w:sdt/w:sdtContent/w:tc', $Nsm)) {
            $texts = @(foreach ($p in $tc.SelectNodes('.//w:p[not(ancestor::w:txbxContent) and not(ancestor::mc:Fallback)]', $Nsm)) {
                    $info = Get-WordParagraphInfo $p $Nsm $Styles $Numbering $Notes
                    Join-WordLabel $info.Label $info.Text
                })
            $values.Add((@($texts | Where-Object { $_ }) -join "`n"))
            $more = [int](Get-WordValue $tc 'w:tcPr/w:gridSpan' $Nsm) - 1
            for ($i = 0; $i -lt $more; $i++) { $values.Add(''); if ($rows.Count -eq 0) { $span = $true } }
        }
        if ($values.Count -gt $width) { $width = $values.Count }
        $rows.Add([pscustomobject]@{ Values = $values; No = [regex]::Match($b.Cell, '(\d+) 行目$').Groups[1].Value })
    }
    if (@($rows | Where-Object { @($_.Values | Where-Object { $_ }).Count -gt 0 }).Count -eq 0) { return }   # 画像を並べるためだけの表など
    $table = $Blocks[0].Cell -replace ' の .*$', ''
    if ($rows.Count -eq 1 -and $width -eq 1) {
        $text = ConvertTo-WordLine $rows[0].Values[0]
        if ($CellAddress) { $text = '{0}: {1}' -f $table, $text }
        $Lines.Add($text); $Lines.Add('')
        return
    }

    $head = @(for ($c = 0; $c -lt $width; $c++) { if ($c -lt $rows[0].Values.Count) { $rows[0].Values[$c] } else { '' } })
    $first = 1
    if ($span -and $rows.Count -gt 2) {
        # 「予定」の下に「開始」「終了」がある 2 行の見出し（Excel と同じ見分け方）
        $cells = @(foreach ($r in 0..2) { , @(for ($c = 0; $c -lt $rows[$r].Values.Count; $c++) { if ($rows[$r].Values[$c]) { [pscustomobject]@{ Col = $c + 1; Text = $rows[$r].Values[$c] } } }) })
        $columns = Join-MarkdownHeaderRows $cells[0] $cells[1] $cells[2]
        if ($columns) {
            $head = @(for ($c = 1; $c -le $width; $c++) { if ($columns.ContainsKey($c)) { $columns[$c] } else { '' } })
            $first = 2
        }
    }
    if ($CellAddress) { $Lines.Add($table); $Lines.Add('') }
    $head = @($head | ForEach-Object { ConvertTo-WordLine $_ -InTable })
    $sep = @($head | ForEach-Object { '---' })
    if ($CellAddress) { $head = @('行') + $head; $sep = @('---') + $sep }
    $Lines.Add('| ' + ($head -join ' | ') + ' |')
    $Lines.Add('| ' + ($sep -join ' | ') + ' |')
    for ($r = $first; $r -lt $rows.Count; $r++) {
        $vals = @(for ($c = 0; $c -lt $width; $c++) { if ($c -lt $rows[$r].Values.Count) { ConvertTo-WordLine $rows[$r].Values[$c] -InTable } else { '' } })
        if ($CellAddress) { $vals = @($rows[$r].No) + $vals }
        $Lines.Add('| ' + ($vals -join ' | ') + ' |')
    }
    $Lines.Add('')
}

function Get-WordPictures {
    #     段落・表の行にある画像（互換用の写しは除く）の Name・Text（代替テキスト）・Media・Width・Height
    param($Node, $Nsm, [hashtable] $Media)
    $relNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    foreach ($image in $Node.SelectNodes(".//*[(local-name()='blip' or local-name()='imagedata') and not(ancestor::mc:Fallback)]", $Nsm)) {
        $pic = [pscustomobject]@{ Name = '画像'; Text = ''; Cell = ''; Media = ''; Width = 0; Height = 0; Hash = ''; Hidden = $false; Link = '' }
        if ($image.LocalName -eq 'imagedata') {
            # 古い形式（VML）の画像
            $id = $image.GetAttribute('id', $relNs)
            $title = $image.GetAttribute('title', 'urn:schemas-microsoft-com:office:office')
            if ($title) { $pic.Name = $title }
        }
        else {
            $id = $image.GetAttribute('embed', $relNs)
            $own = $image.SelectSingleNode("ancestor::*[local-name()='pic'][1]")
            $frame = $image.SelectSingleNode("ancestor::*[local-name()='inline' or local-name()='anchor'][1]")
            $names = @()
            $size = $null
            # 1 つの枠に 1 つの画像なら枠の名前、まとめた図形の中の画像なら画像の名前を使う
            if ($frame) {
                if ($frame.SelectNodes(".//*[local-name()='blip']").Count -eq 1) { $names += $frame.SelectSingleNode("*[local-name()='docPr']"); $size = $frame.SelectSingleNode("*[local-name()='extent']") }
            }
            if ($own) {
                $names += $own.SelectSingleNode("*[local-name()='nvPicPr']/*[local-name()='cNvPr']")
                if ($null -eq $size) { $size = $own.SelectSingleNode("*[local-name()='spPr']/*[local-name()='xfrm']/*[local-name()='ext']") }
            }
            $names = @($names | Where-Object { $_ })
            foreach ($n in $names) { if ($n.GetAttribute('name')) { $pic.Name = $n.GetAttribute('name'); break } }
            foreach ($n in $names) { if ($n.GetAttribute('descr')) { $pic.Text = $n.GetAttribute('descr'); break } }
            if ($size) { $pic.Width = [int]([double]$size.GetAttribute('cx') / 9525); $pic.Height = [int]([double]$size.GetAttribute('cy') / 9525) }
        }
        if ($id -and $Media.ContainsKey($id)) { $pic.Media = $Media[$id] }
        $pic
    }
}

function ConvertTo-WordMarkdown {
    #     Word の文書の本文を、文書の順に Markdown の文字列にする。
    #       見出しのスタイル → 見出し（見出し 1 が「##」）、段落番号・箇条書き → 箇条書き、表 → 表、「■」で始まる段落 → 1 つ下の段の見出し。
    #       テキストボックス・グラフと SmartArt の文字・画像は、それのある段落・表のすぐ下。脚注・コメントは最後。目次・ヘッダー・フッターは書かない
    param([string] $Title, [string] $FilePath, $Assets)
    $pkg = Open-ZipPackage $FilePath
    try {
        $parts = Get-WordParts $pkg
        $doc = $parts[0].Doc
        $script:WordStrike = $doc.OuterXml.Contains('strike')
        $nsm = New-WordNamespaceManager $doc
        $styles = Read-WordStyles $pkg
        $numbering = Read-WordNumbering $pkg
        $media = @{}
        $docRels = Get-PartRelationships -Package $pkg -PartName 'word/document.xml'
        foreach ($rel in $docRels) { if ($rel.Kind -eq 'image') { $media[$rel.Id] = $rel.Target } }
        $graphics = @(Get-WordGraphics $doc)   # グラフ・SmartArt（名前の番号は、検索の結果と同じ）

        # 脚注の番号（本文に出てくる順。文末脚注は e1・e2…）
        $notes = @{}
        $noteOrder = New-Object System.Collections.Generic.List[object]
        foreach ($k in @('footnoteReference', '', '脚注'), @('endnoteReference', 'e', '文末脚注')) {
            $n = 0
            foreach ($ref in $doc.SelectNodes(('//w:{0}[not(ancestor::mc:Fallback) and not(ancestor::w:del)]' -f $k[0]), $nsm)) {
                $key = '{0}/{1}' -f $k[0], $ref.GetAttribute('id', $wordNs)
                if ($notes.ContainsKey($key)) { continue }
                $n++
                $notes[$key] = '{0}{1}' -f $k[1], $n
                $noteOrder.Add([pscustomobject]@{ Id = $ref.GetAttribute('id', $wordNs); Mark = $notes[$key]; Part = $k[2] })
            }
        }

        $lines = New-Object System.Collections.Generic.List[string]
        if ($Title) { $lines.Add('# ' + $Title); $lines.Add('') }
        $depth = 2      # いまの見出しの段（# の数）
        $inList = $false
        $boxNo = 0
        $commentAt = @{}   # コメントの番号 → 付いている場所
        $blocks = @(Get-WordBlocks $doc $nsm)
        if ($blocks.Count -eq 0) { throw '本文を読めません（Strict Open XML 形式の文書は、ふつうの .docx で保存し直すと読めます）' }
        $i = 0
        while ($i -lt $blocks.Count) {
            $group = @($blocks[$i])
            if ($blocks[$i].Kind -eq '表') {
                # 同じ表の行をまとめる（場所は「表 n の m 行目」）
                $name = $blocks[$i].Cell -replace ' の .*$', ''
                while ($i + $group.Count -lt $blocks.Count -and $blocks[$i + $group.Count].Kind -eq '表' -and ($blocks[$i + $group.Count].Cell -replace ' の .*$', '') -eq $name) { $group += $blocks[$i + $group.Count] }
                if ($inList) { $lines.Add(''); $inList = $false }
                Add-WordTable $group $lines $nsm $styles $numbering $notes
            }
            else {
                $p = Get-WordParagraphInfo $blocks[$i].Node $nsm $styles $numbering $notes
                $at = ''
                if ($CellAddress) { $at = $blocks[$i].Cell }
                $isList = $null -eq $p.Level -and $p.Label
                if ($p.Text -and -not $p.Toc) {
                    if ($inList -and -not $isList) { $lines.Add(''); $inList = $false }
                    $text = ConvertTo-WordLine $p.Text
                    if ($null -ne $p.Level -or (-not $isList -and $text -match '^(~~)?■')) {
                        $marks = [math]::Min($depth + 1, 6)
                        if ($null -ne $p.Level) { $depth = [math]::Min([int]$p.Level + 2, 6); $marks = $depth }
                        $text = Join-WordLabel $p.Label $text.Replace('<br>', ' ')
                        if ($at) { $text += "（$at）" }
                        $lines.Add(('#' * $marks) + ' ' + $text); $lines.Add('')
                    }
                    elseif ($isList) {
                        if ($p.Label -ne '・') { $text = Join-WordLabel $p.Label $text }
                        if ($at) { $text = '{0}: {1}' -f $at, $text }
                        $lines.Add(('  ' * $p.Indent) + '- ' + $text)
                        $inList = $true
                    }
                    else {
                        if ($at) { $text = '{0}: {1}' -f $at, $text }
                        $lines.Add($text); $lines.Add('')
                    }
                }
            }
            # テキストボックス・グラフ・SmartArt・画像
            $extra = New-Object System.Collections.Generic.List[string]
            foreach ($b in $group) {
                foreach ($c in $b.Node.SelectNodes('.//w:commentRangeStart | .//w:commentReference', $nsm)) { $id = $c.GetAttribute('id', $wordNs); if (-not $commentAt.ContainsKey($id)) { $commentAt[$id] = $b.Cell } }
                foreach ($box in $b.Node.SelectNodes('.//w:txbxContent[not(ancestor::mc:Fallback)]', $nsm)) {
                    $boxNo++
                    $text = Get-WordTextBoxText $box $nsm
                    if ($text) { $extra.Add(('- テキストボックス {0}: {1}' -f $boxNo, (ConvertTo-WordLine $text))) }
                }
                if ($graphics.Count -gt 0) {
                    foreach ($node in $b.Node.SelectNodes(".//*[local-name()='graphicData']/..")) {
                        foreach ($g in $graphics) {
                            if (-not [object]::ReferenceEquals($g.Node, $node)) { continue }
                            $texts = Get-GraphicFrameTexts -Package $pkg -Frame $node -DrawingRels $docRels -Shown
                            if ($texts.Count -gt 0) { $extra.Add(('- {0}: {1}' -f $g.Name, (ConvertTo-WordLine ($texts -join "`n")))) }
                        }
                    }
                }
                foreach ($pic in (Get-WordPictures $b.Node $nsm $media)) {
                    $file = Save-Asset $Assets $pkg $pic.Media
                    $pic.Hash = $file.Hash; $pic.Link = $file.Link
                    foreach ($l in (Get-PictureMarkdownLines $pic)) { $extra.Add($l) }
                }
            }
            if ($extra.Count -gt 0) {
                if ($inList) { $lines.Add(''); $inList = $false }
                $lines.AddRange($extra); $lines.Add('')
            }
            $i += $group.Count
        }
        if ($inList) { $lines.Add('') }

        foreach ($partName in '脚注', '文末脚注') {
            $refs = @($noteOrder | Where-Object { $_.Part -eq $partName })
            $part = @($parts | Where-Object { $_.Name -eq $partName })
            if ($refs.Count -eq 0 -or $part.Count -eq 0) { continue }
            $noteNsm = New-WordNamespaceManager $part[0].Doc
            $lines.Add('## ' + $partName); $lines.Add('')
            foreach ($r in $refs) {
                $note = @($part[0].Doc.DocumentElement.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.GetAttribute('id', $wordNs) -eq $r.Id })
                if ($note.Count -eq 0) { continue }
                $text = @($note[0].SelectNodes('.//w:p[not(ancestor::w:txbxContent) and not(ancestor::mc:Fallback)]', $noteNsm) | ForEach-Object { Get-WordParagraphText $_ $noteNsm } | Where-Object { $_ }) -join "`n"
                $lines.Add(('[^{0}]: {1}' -f $r.Mark, (ConvertTo-WordLine $text)))
            }
            $lines.Add('')
        }
        $comments = @(Read-WordComments $pkg | Where-Object { $_.Text })
        if ($comments.Count -gt 0) {
            $lines.Add('## コメント'); $lines.Add('')
            foreach ($c in $comments) { $lines.Add(('- {0}（{1}）: {2}' -f $commentAt[$c.Id], $c.Author, (ConvertTo-WordLine $c.Text))) }
            $lines.Add('')
        }
        while ($lines.Count -gt 0 -and $lines[$lines.Count - 1] -eq '') { $lines.RemoveAt($lines.Count - 1) }
        return (($lines -join "`n") + "`n")
    }
    finally { $pkg.Zip.Dispose() }
}

# ---------------------------------------------------------------- Markdown にする（Excel は ExcelTools.psm1 の ConvertTo-BookMarkdown）


$converted = 0
$books = @($todo | Where-Object { $wordExtensions -notcontains $_.Info.Extension.ToLowerInvariant() })
$byPath = @{}
if ($books.Count -gt 0) {
    $searchArgs = @{
        Pattern = '\S'
        Path = @($books | ForEach-Object { [System.Management.Automation.WildcardPattern]::Escape($_.Info.FullName) })
        Target = @('Value', 'Comment', 'Shape', 'SheetName')
    }
    if ($NoExcel) { $searchArgs['NoExcel'] = $true }
    foreach ($h in @(& $searchScript @searchArgs 6>$null)) {
        if (-not $byPath.ContainsKey($h.Path)) { $byPath[$h.Path] = New-Object System.Collections.Generic.List[object] }
        $byPath[$h.Path].Add($h)
    }
}
$utf8 = New-Object System.Text.UTF8Encoding($false)
$script:StrikeCount = 0    # 取り消し線の付いた文字のあるセル・段落の数（~~ で囲む）
$parts = New-Object System.Collections.Generic.List[string]   # -OutFile: ファイルごとの Markdown
$titles = @{}                                                 # -OutFile: 見出し（ファイル名）の数。別のフォルダの同じ名前のファイルは、見出しをフルパスにして見分ける
if ($OutFile) { foreach ($f in $todo) { $titles[$f.Relative] = 1 + [int]$titles[$f.Relative] } }
foreach ($f in $todo) {
    # -TextConv: 一時ファイルの名前は毎回変わるので、見出しにファイル名を入れない
    $title = ''
    if (-not $TextConv) { $title = $f.Relative.Replace('\', '/') }
    if ($OutFile -and $titles[$f.Relative] -gt 1) { $title = $f.Info.FullName }
    # 画像は一覧にする。-OutDir なら、.md と同じ名前の .assets フォルダ（設計書.assets）に画像のファイルも書き出してリンクする
    $assets = New-AssetWriter
    if ($OutDir) {
        $assetLink = [System.IO.Path]::GetFileNameWithoutExtension($f.Target) + '.assets'
        $assets = New-AssetWriter (Join-Path ([System.IO.Path]::GetDirectoryName($f.Target)) $assetLink) $assetLink
    }
    if ($wordExtensions -contains $f.Info.Extension.ToLowerInvariant()) {
        try { $md = ConvertTo-WordMarkdown $title $f.Info.FullName $assets }
        catch {
            $ex = $_.Exception
            while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
            $msg = $ex.Message
            if ($ex -is [System.IO.InvalidDataException]) { $msg = 'パスワードで保護されているか、ファイルが壊れているため読めません' }
            Write-Warning ('{0}: {1}' -f $f.Relative, $msg)
            continue
        }
    }
    else {
        $bookHits = $byPath[$f.Info.FullName]
        if (-not $bookHits) { continue }   # 読めなかったファイル（Search-Excel が警告済み）
        $script:StrikeCount += Add-StrikeMark $bookHits $f.Info.FullName
        $md = ConvertTo-BookMarkdown $title $bookHits -CellAddress:$CellAddress -Pictures (Get-BookPictures $f.Info.FullName $assets) -HiddenSheets (Get-HiddenSheets $f.Info.FullName)
    }
    Remove-OldAssets $assets
    if ($TextConv) {
        $bytes = $utf8.GetBytes($md)
        $stdout = [Console]::OpenStandardOutput()
        $stdout.Write($bytes, 0, $bytes.Length)
        $stdout.Flush()
        return
    }
    if ($OutDir) {
        $dir = [System.IO.Path]::GetDirectoryName($f.Target)
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        [System.IO.File]::WriteAllText($f.Target, $md, $utf8)
    }
    elseif ($OutFile) { $parts.Add($md) }
    else { $md }
    $converted++
}

if ($OutFile) {
    if ($converted -eq 0) { Write-Warning "まとめる Excel・Word がないため、ファイルを作っていません: $OutFile"; return }
    $body = $parts -join "`n"
    if ($script:StrikeCount -gt 0) { $body = "（~~ で囲んだ文字には、元のファイルで取り消し線が付いています）`n`n" + $body }
    # 確認の番号: 中身から決める（同じ中身なら同じ番号）。AI に聞くと、最後まで読んだかが分かる
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { $hash = $sha.ComputeHash($utf8.GetBytes($body)) } finally { $sha.Dispose() }
    $number = 1000 + ([int]$hash[0] * 256 + $hash[1]) % 9000
    $text = '{0}{1}---{1}{1}（ここで終わりです。全部で {2} ファイル。確認の番号: {3}）{1}' -f $body, "`n", $converted, $number
    $dir = [System.IO.Path]::GetDirectoryName($OutFile)
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    [System.IO.File]::WriteAllText($OutFile, $text.Replace("`r`n", "`n").Replace("`n", "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    Write-Host ''
    Write-Host ('{0} ファイルを 1 つのファイルにまとめました（{1:N0} 文字）: {2}' -f $converted, $text.Length, $OutFile)
    Write-Host ('AI が最後まで読んだかを確かめるときは、「# で始まる見出しを全部」と「最後の行の確認の番号」を聞いてください（{0} ファイル・番号 {1}）' -f $converted, $number)
}

if ($OutDir) {
    Write-Host ''
    Write-Host ('{0} ファイルを Markdown にしました（元のファイルより新しい .md があり変換しなかったもの {1} ファイル）: {2}' -f $converted, $skipped, $OutDir)
}
if ($script:StrikeCount -gt 0 -and ($OutDir -or $OutFile)) { Write-Host ('取り消し線の付いた文字が {0} か所あります。消した仕様と分かるように、~~ で囲みました（~~旧コード~~）' -f $script:StrikeCount) }

# .SYNOPSIS
#     Excel と Word（設計書など）を Markdown のテキストにします（Excel・Word 不要）。Git での差分の表示や、AI への入力、全文検索に使えます。
#
# .DESCRIPTION
#     Excel は、シートごとに、セルの値を次のように Markdown にします。
#
#       表         見出しの行（3 つ以上の値。「予定」の下に「開始」「終了」がある 2 行の見出しも）の下に、見出しの列を使う行が
#                  続くところ（項目定義・カラム定義など）。見出しの列より右の備考などの値は、見出しの空いた列にします。
#                  No などの番号が続く行は、表の途中の空の行（2 行まで）をはさんでも同じ表にします
#       小見出し   「■」で始まる行
#       箇条書き   それ以外の行（1 行を「値 | 値 | …」の 1 行に）
#       図形・画像・コメント  シートの最後にまとめる。画像は名前・代替テキストと、大きさ・中身の目印（差し替えると変わる）
#
#     取り消し線の付いた文字は、~~ で囲みます（~~旧コード~~。Word も。図形・コメントの文字は囲みません）。
#     非表示のシートは、見出しに「（非表示のシート）」と付けます。
#     結合したセルは 1 つの値に、セル内の改行は <br> にします。既定ではセル番地を書かないので、行を挿入しても
#     差分はその行だけになります（-CellAddress で行番号・セル番地を付けられます）。
#
#     Word（.docx / .docm）は、本文を上から順に Markdown にします。見出しのスタイルは見出しに、箇条書き・段落番号は箇条書きに
#     （番号も書く）、表は 1 行目を見出しにした表にします。テキストボックス・グラフと SmartArt の文字・画像はそれのある段落・表の
#     すぐ下に、脚注とコメントは最後に書きます。目次・ヘッダー・フッター・変更履歴で削除した文字は書きません。
#
# .PARAMETER Path
#     Excel・Word のフォルダまたはファイル（複数可・ワイルドカード可）。既定はカレントフォルダ。
#
# .PARAMETER OutDir
#     Markdown（.md）を保存するフォルダ。元のフォルダ構成のまま保存し、元のファイルより新しい .md があるファイルは変換しません。
#     同じフォルダの、拡張子だけが違う同じ名前のファイル（設計書.xlsx と 設計書.docx など）を一緒に変換するときは、
#     名前に拡張子も含めます（設計書.xlsx.md・設計書.docx.md）。
#     画像（.xlsx / .xlsm / .docx / .docm）は、.md と同じ名前の .assets フォルダ（設計書.assets）に書き出し、Markdown からリンクします
#     （変換し直すと、元のファイルから無くなった画像のファイルは消します）。
#     -OutFile も指定しないときは Markdown の文字列を出力します。
#
# .PARAMETER OutFile
#     全部を 1 つにまとめて保存する、文字のファイル（.txt か .md）。AI（Copilot など）に添付できるファイルの数が少ないときに使います。
#     ファイルごとに「# ファイル名」の見出しを付けます（別のフォルダの同じ名前のファイルは、見出しをフルパスにします）。
#     最後の行に、ファイルの数と「確認の番号」を書きます。大きなファイルは、AI が何も言わずに途中までしか読まないことがあるので、
#     番号と見出しを聞いて確かめてください。すでにあるファイルは上書きします。-OutDir とは一緒に使えません。
#
# .PARAMETER Force
#     -OutDir に新しい .md があっても変換し直します。
#
# .PARAMETER CellAddress
#     表に行番号、箇条書きにセル番地、図形・画像に位置を付けます（AI に場所を答えさせたいときなど）。
#     Word では「段落 3」「表 1」と表の行番号を付けます（検索（Search-Excel）の結果と同じ数え方）。
#
# .PARAMETER TextConv
#     git の textconv 用。1 つのファイルの Markdown を UTF-8 で標準出力に書きます（見出しにファイル名を入れません）。
#
# .PARAMETER NoRecurse
#     フォルダを指定したとき、サブフォルダを見ません。
#
# .PARAMETER NoExcel
#     Excel を起動しません（.xls / .xlsb は変換しなくなります）。
#
# .EXAMPLE
#     .\Export-ExcelToMarkdown.ps1 D:\設計書 -OutDir D:\設計書_md
#
# .EXAMPLE
#     # フォルダの Excel と Word を、AI に渡す 1 つのテキストファイルにまとめる
#     .\Export-ExcelToMarkdown.ps1 D:\設計書 -OutFile D:\設計書_まとめ.txt
#
# .EXAMPLE
#     # git diff で Excel の変更を文字の差分で見る（.gitattributes に「*.xlsx diff=excel」を書いておく）
#     git config diff.excel.textconv "powershell -NoProfile -ExecutionPolicy Bypass -File C:/tools/Export-ExcelToMarkdown.ps1 -TextConv"
#
# .NOTES
#     要件: PowerShell 5.1 以降。.xlsx / .xlsm は Excel 不要、.docx / .docm は Word 不要。同じフォルダに ExcelTools.psm1 と Search-Excel.ps1 が必要です。
