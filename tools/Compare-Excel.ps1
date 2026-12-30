[CmdletBinding(DefaultParameterSetName = 'Pair')]
param(
    [Parameter(Mandatory = $true, Position = 0, ParameterSetName = 'Pair')]
    [string] $Old,

    [Parameter(Mandatory = $true, Position = 1, ParameterSetName = 'Pair')]
    [string] $New,

    [Parameter(Mandatory = $true, ParameterSetName = 'Versions')]
    [string[]] $Versions,

    [string[]] $KeyColumn,

    [switch] $NoRowAlign,

    [switch] $NoColumnAlign,

    [switch] $CompareFormat,

    [switch] $CheckHistory,

    [string] $HistorySheet = '改訂履歴|変更履歴|改版履歴|更新履歴|改訂記録',

    [ValidateSet('表記', '版情報', '設定')]
    [string[]] $Ignore,

    [string] $OutHistory,

    [switch] $NoRecurse,

    [switch] $NoExcel,

    [string] $OutXlsx,

    [string] $OutMarkedDir,

    [string] $OutHtml
)

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression
Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking

$toolPath = $PSCommandPath
$searchScript = Join-Path $PSScriptRoot 'Search-Excel.ps1'
$maxAlignCells = 1000000   # 行の対応付けを厳密な LCS で行う「旧の行数 × 新の行数」の上限（超えたら patience diff）
$pairWindow = 50           # 一致しなかった行どうしを「変更された行」として対応付けるとき、行の位置のずれを見る幅（前後の行数）
$maxPairCells = 400000     # 一致しなかった行どうしの似ている度合いを求める組の数の上限（超えたら、目印の行で区切ってから比べる。Find-SimilarRows）
$maxRow = 1048576; $maxColumn = 16384   # シートの最後の行・列（A:A や 1:3 のような範囲の端）
$columnNumbers = @{}        # 列の文字 → 列番号（セルの数だけ引くので、関数を呼ばずに済むように覚えておく）
$ordinal = [System.StringComparison]::Ordinal   # セルの文字の比べ方（ゼロ幅スペースなどの見えない文字や、大文字・小文字の違いも区別する）

if ($OutXlsx) {
    $OutXlsx = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutXlsx)
    if ([System.IO.Path]::GetExtension($OutXlsx) -ne '.xlsx') { throw "-OutXlsx の拡張子は .xlsx にしてください: $OutXlsx" }
}
if ($OutMarkedDir) { $OutMarkedDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutMarkedDir) }
if ($OutHtml) {
    $OutHtml = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutHtml)
    if (@('.html', '.htm') -notcontains [System.IO.Path]::GetExtension($OutHtml).ToLowerInvariant()) { throw "-OutHtml の拡張子は .html にしてください: $OutHtml" }
}
if ($OutHistory) { $OutHistory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutHistory) }

Update-TypeData -TypeName 'CompareExcel.Diff' -DefaultDisplayPropertySet File, Location, Change, Detail -Force -WhatIf:$false

# ---------------------------------------------------------------- ブックの読み取り


function Read-Book {
    #     Search-Excel.ps1 でブックの中身（値・数式・コメント・図形・シート名）を読み、シートごとに整理する。
    #     .xlsx / .xlsm は、図形・画像（位置と画像の中身）も読む（Drawing。Read-BookDrawings）
    #     Rows のキーは行番号の文字列（[ordered] に整数で引くと位置指定になるため）
    param([string] $FilePath)

    if (Test-WordPath $FilePath) { return Read-WordBook $FilePath }
    $searchArgs = @{
        Pattern = '[\s\S]'
        Path    = [System.Management.Automation.WildcardPattern]::Escape($FilePath)
        Target  = @('Value', 'Formula', 'Comment', 'Shape', 'SheetName')
    }
    if ($NoExcel) { $searchArgs['NoExcel'] = $true }
    $w = $null
    $hits = @(& $searchScript @searchArgs -WarningVariable w -WarningAction SilentlyContinue 6>$null)
    if ($w) { throw (@($w | ForEach-Object { $_.Message }) -join ' / ') }

    $book = [ordered]@{}
    foreach ($h in $hits) {
        if (-not $book.Contains($h.Sheet)) {
            $book[$h.Sheet] = New-SheetData
        }
        $s = $book[$h.Sheet]
        $kind = $h.Kind
        if ($kind -eq '値' -or $kind -eq '数式') {
            # セルの数だけ回るので、正規表現を使わずに列と行に分ける
            $cell = $h.Cell
            $i = 0
            while ($i -lt $cell.Length -and [char]::IsLetter($cell[$i])) { $i++ }
            $row = $cell.Substring($i)
            $rowData = $s.Rows[$row]
            if ($null -eq $rowData) { $rowData = @{ V = @{}; F = @{} }; $s.Rows[$row] = $rowData }
            if ($kind -eq '値') { $rowData.V[$cell.Substring(0, $i)] = $h.Text }
            else { $rowData.F[$cell.Substring(0, $i)] = $h.Text }
            continue
        }
        switch ($kind) {
            'コメント' { $s.Comments[$h.Cell] = $h.Text }
            '図形' {
                $key = $h.Name
                if (-not $key) { $key = $h.Cell }
                $s.Shapes[$key] = [pscustomobject]@{ Text = $h.Text; Cell = $h.Cell }
            }
        }
    }
    # シートを 1 つも読めなかったブック（-NoExcel を付けた .xls / .xlsb、Excel のブックでないファイル）は、「同じ」にせず比較できなかったことにする
    if ($book.Count -eq 0) {
        $reason = 'シートを読めませんでした'
        if ($NoExcel) { $reason += '（-NoExcel を付けると .xls / .xlsb は読めません）' }
        throw ('{0}: {1}' -f [System.IO.Path]::GetFileName($FilePath), $reason)
    }

    # 図形・画像の位置と画像の中身（.xlsx / .xlsm）。読めないブック（.xls など）は、図形の名前と文字だけを比べる
    $drawings = $null
    try { $drawings = Read-BookDrawings $FilePath -Figures }
    catch { Write-Verbose ("{0}: 図形・画像を読めませんでした（図形の文字だけを比べます）: {1}" -f [System.IO.Path]::GetFileName($FilePath), $_.Exception.Message) }
    if ($drawings) {
        foreach ($name in $book.Keys) {
            if ($drawings.Contains($name)) { $book[$name].Drawing = $drawings[$name] }
            else { $book[$name].Drawing = New-Object System.Collections.Generic.List[object] }
        }
    }

    # 書式。-CompareFormat を付けないときも、取り消し線（消した仕様の印）だけは比べる
    if ($CompareFormat -or @('.xlsx', '.xlsm') -contains [System.IO.Path]::GetExtension($FilePath)) {
        $formats = $null
        try { $formats = Read-BookFormat $FilePath }
        catch { Write-Warning ("{0}: 書式を読めませんでした: {1}" -f [System.IO.Path]::GetFileName($FilePath), $_.Exception.Message) }
        if ($null -eq $formats) { Write-Warning ("{0}: 書式の比較は .xlsx / .xlsm だけが対象です" -f [System.IO.Path]::GetFileName($FilePath)) }
        else { foreach ($name in $book.Keys) { if ($formats.ContainsKey($name)) { $book[$name].Formats = $formats[$name] } } }
    }
    return $book
}

function New-SheetData {
    #     1 シート分の中身の入れ物。Links はリンク先（Word。Excel のブックの分は Read-BookSettings で読む）
    return [pscustomobject]@{ Rows = @{}; Comments = @{}; Shapes = @{}; Formats = @{}; Drawing = $null; Links = $null }
}

function Read-WordBook {
    #     Word（.docx / .docm）の本文を、段落と表の行を文書の順に並べた 1 つのシート「本文」として読む（読み方は ExcelTools.psm1 の Get-WordBlocks）。
    #     段落は A 列、表の行はセルを A 列から並べる（セルの中の段落は改行でつなぐ）。テキストボックスと、グラフ・SmartArt の文字は、それのある段落・表の行のすぐ下の行。
    #     空の段落は読まない。行の対応付け・文字単位の差分は Excel と同じ方法を使える。
    #     ヘッダー・フッター・脚注・文末脚注は、あればそれぞれ 1 つのシートにする。コメントとリンク先は、付いている段落・表の行に付ける
    param([string] $FilePath)
    $pkg = Open-ZipPackage $FilePath
    try {
        $parts = Get-WordParts $pkg
        $comments = @(Read-WordComments $pkg)
        $rels = Get-PartRelationships -Package $pkg -PartName 'word/document.xml'
        $targets = @{}; $figures = @{}; $pictures = @{}; $images = @{}
        foreach ($p in $parts) {
            $targets[$p.Part] = Read-LinkTargets $pkg $p.Part
            $figures[$p.Part] = Read-WordFigures $pkg $p
            $pictures[$p.Part] = Read-WordPictures $pkg $p $images
        }
    }
    finally { $pkg.Zip.Dispose() }

    $book = [ordered]@{}
    $book['本文'] = New-SheetData
    $rowOf = Add-WordRows $book['本文'] $parts[0].Doc $targets[$parts[0].Part] $figures[$parts[0].Part]
    Add-WordPictures $book['本文'] $pictures[$parts[0].Part] $rowOf
    if ($comments.Count -gt 0) {
        $texts = @{}
        foreach ($c in $comments) { $texts[$c.Id] = $c.Text }
        foreach ($n in $parts[0].Doc.SelectNodes("//*[local-name()='commentRangeStart' or local-name()='commentReference']")) {
            $id = $n.GetAttribute('id', $n.NamespaceURI)
            if (-not $texts.ContainsKey($id)) { continue }
            $cell = 'A' + (Get-WordRowOf $n $rowOf)
            # 同じ段落のコメントは、改行でつなぐ
            if ($book['本文'].Comments.ContainsKey($cell)) { $book['本文'].Comments[$cell] += "`n" + $texts[$id] } else { $book['本文'].Comments[$cell] = $texts[$id] }
            $texts.Remove($id)
        }
    }

    # ヘッダー・フッターは、文書で使っている順に読む（ファイルの番号は、保存し直すと変わることがある）
    $byPart = @{}
    foreach ($p in $parts) { $byPart[$p.Part] = $p }
    $used = New-Object System.Collections.Generic.List[object]
    foreach ($n in $parts[0].Doc.SelectNodes("//*[local-name()='headerReference' or local-name()='footerReference']")) {
        $id = Get-RelationshipIdAttribute $n
        $rel = @($rels | Where-Object { $_.Id -eq $id })[0]
        if ($rel -and $byPart.ContainsKey($rel.Target) -and -not $used.Contains($byPart[$rel.Target])) { $used.Add($byPart[$rel.Target]) }
    }
    foreach ($name in @('ヘッダー', 'フッター')) {
        $sheet = New-SheetData
        foreach ($p in $used) {
            if ($p.Name -ne $name) { continue }
            Hide-WordPageNumber $p.Doc
            Add-WordPictures $sheet $pictures[$p.Part] (Add-WordRows $sheet $p.Doc $targets[$p.Part] $figures[$p.Part] -Unique) -Unique
        }
        if ($sheet.Rows.Count -gt 0 -or $sheet.Drawing) { $book[$name] = $sheet }
    }
    foreach ($p in $parts) {
        if ($p.Name -ne '脚注' -and $p.Name -ne '文末脚注') { continue }
        $sheet = New-SheetData
        Add-WordPictures $sheet $pictures[$p.Part] (Add-WordRows $sheet $p.Doc $targets[$p.Part] $figures[$p.Part])
        if ($sheet.Rows.Count -gt 0 -or $sheet.Drawing) { $book[$p.Name] = $sheet }
    }
    foreach ($sheet in $book.Values) { if ($null -eq $sheet.Drawing) { $sheet.Drawing = New-Object System.Collections.Generic.List[object] } }
    return $book
}

function Read-WordFigures {
    #     文書の 1 つのパーツのグラフと SmartArt の要素 → 比べる文字（「（SmartArt）受付↵審査」のように、何の文字かを頭に付ける）。
    #     グラフは題名・軸の名前・系列名・項目名と数値（元の表は文書の中に隠れていて、ほかでは比べられない）。図の番号は、図を足しただけで後ろの図が違うことにならないよう、付けない
    param($Package, $Part)
    $figures = @{}
    $rels = $null
    foreach ($g in (Get-WordGraphics $Part.Doc)) {
        if ($null -eq $rels) { $rels = Get-PartRelationships -Package $Package -PartName $Part.Part }
        $texts = Get-GraphicFrameTexts -Package $Package -Frame $g.Node -DrawingRels $rels -Shown -Values
        if ($texts.Count -gt 0) { $figures[$g.Node] = '（{0}）{1}' -f ($g.Name -replace ' \d+$', ''), ($texts -join "`n") }
    }
    return $figures
}

function Add-WordRows {
    #     文書の 1 つのパーツの段落・表の行・テキストボックス・グラフと SmartArt（Figures。Read-WordFigures）を、シートの行に足す。
    #     返り値: 段落・表の行の要素 → 行番号。
    #     Unique: 同じ内容の行は 1 回だけ（ヘッダーは、同じものをセクションや先頭ページごとに持つことがある）
    param($Sheet, $Doc, [hashtable] $Targets, [hashtable] $Figures, [switch] $Unique)
    $nsm = New-WordNamespaceManager $Doc
    $rowOf = @{}
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    if ($Unique) { foreach ($r in $Sheet.Rows.Values) { [void]$seen.Add([string]$r.Key) } }
    $addRow = {
        param([string[]] $Cells)
        if (@($Cells | Where-Object { $_ }).Count -eq 0) { return }
        $key = $Cells -join [string][char]0x1F
        if ($Unique -and -not $seen.Add($key)) { return }
        $v = @{}
        for ($i = 0; $i -lt $Cells.Count; $i++) { if ($Cells[$i]) { $v[(ConvertTo-ColumnName ($i + 1))] = $Cells[$i] } }
        $row = @{ V = $v; F = @{} }
        if ($Unique) { $row.Key = $key }
        $Sheet.Rows[[string]($Sheet.Rows.Count + 1)] = $row
    }
    foreach ($b in (Get-WordBlocks $Doc $nsm)) {
        & $addRow $b.Cells
        # 空の段落に付いたコメント・リンクは、すぐ上の行に付ける
        $rowOf[$b.Node] = [math]::Max(1, $Sheet.Rows.Count)
        # テキストボックス（互換用の写しは除く）
        foreach ($box in $b.Node.SelectNodes('.//w:txbxContent[not(ancestor::mc:Fallback)]', $nsm)) { & $addRow @(, (Get-WordTextBoxText $box $nsm)) }
        if ($Figures.Count -gt 0) { foreach ($n in $b.Node.SelectNodes(".//*[local-name()='graphicData']/..")) { if ($Figures.ContainsKey($n)) { & $addRow @(, $Figures[$n]) } } }
        # 透かしなどのワードアート
        if ($Unique) { foreach ($t in $b.Node.SelectNodes(".//*[local-name()='textpath'][@string]")) { & $addRow @(, $t.GetAttribute('string')) } }
    }

    # リンク先。目次・相互参照のように、Word が自動で付ける場所（_Toc… など）へのリンクは除く
    $links = @{}
    $add = {
        param($Node, [string] $Target, [string] $Place)
        if (-not $Target -and (-not $Place -or $Place.StartsWith('_'))) { return }
        $row = Get-WordRowOf $Node $rowOf
        if (-not $links.ContainsKey($row)) { $links[$row] = New-Object System.Collections.Generic.List[object] }
        $links[$row].Add([pscustomobject]@{ Target = $Target; Place = $Place })
    }
    foreach ($h in $Doc.SelectNodes("//*[local-name()='hyperlink' or local-name()='hlinkClick'][not(ancestor::*[local-name()='Fallback'])]")) {
        $id = Get-RelationshipIdAttribute $h
        $target = ''
        if ($id) { $target = [string]$Targets[$id] }
        $place = ''
        if ($h.LocalName -eq 'hyperlink') { $place = $h.GetAttribute('anchor', $h.NamespaceURI); if (-not $place) { $place = $h.GetAttribute('docLocation', $h.NamespaceURI) } }
        & $add $h $target $place
    }
    foreach ($fd in (Get-WordFields $Doc)) {
        $code = Read-WordFieldCode $fd.Code
        if (@('HYPERLINK', 'INCLUDETEXT', 'INCLUDEPICTURE', 'LINK') -notcontains $code.Kind) { continue }
        $target = ''; $place = ''
        if ($code.Book -gt 0) { $target = $code.Words[$code.Book].Text }
        if ($code.Anchor -gt 0) { $place = $code.Words[$code.Anchor].Text } elseif ($code.Item -gt 0) { $place = $code.Words[$code.Item].Text }
        & $add $fd.Node $target $place
    }
    if ($links.Count -gt 0) {
        if ($null -eq $Sheet.Links) { $Sheet.Links = New-Object System.Collections.Generic.List[object] }
        foreach ($row in @($links.Keys | Sort-Object)) { $Sheet.Links.Add([pscustomobject]@{ Ref = "A$row"; Shape = ''; Links = $links[$row] }) }
    }
    return $rowOf
}

function Read-WordPictures {
    #     文書の 1 つのパーツの画像（貼り付けたオブジェクトの見本の絵も。互換用の写し mc:Fallback は除く）を、文書の順に読む。
    #     Name（「図 1」など）・Hash（中身の要約。外のファイルを表示するものはそのパス）・Media（パーツ名）・Width Height（画像の大きさ）・
    #     W H（文書での大きさ。ピクセル）・Node
    param($Package, $Part, [hashtable] $Images)
    $list = New-Object System.Collections.Generic.List[object]
    $rels = $null; $links = $null
    foreach ($n in $Part.Doc.SelectNodes("//*[local-name()='pic'][*[local-name()='blipFill']][not(ancestor::*[local-name()='Fallback'])] | //*[local-name()='imagedata'][not(ancestor::*[local-name()='Fallback'])]")) {
        if ($null -eq $rels) { $rels = Get-PartRelationships -Package $Package -PartName $Part.Part; $links = Read-LinkTargets $Package $Part.Part }
        $name = ''; $w = 0.0; $h = 0.0; $ids = @()
        if ($n.LocalName -eq 'pic') {
            $blip = $n.SelectSingleNode("*[local-name()='blipFill']/*[local-name()='blip']")
            if ($blip) { $ids = @(foreach ($k in 'embed', 'link') { foreach ($at in $blip.Attributes) { if ($at.LocalName -eq $k -and $at.Value) { $at.Value } } }) }
            # 図の名前と大きさは、文書に置いた枠（wp:inline・wp:anchor）のもの。グループの中の画像は、画像ごとのもの
            $size = $n.SelectSingleNode("*[local-name()='spPr']/*[local-name()='xfrm']/*[local-name()='ext']")
            $label = $n.SelectSingleNode("*[local-name()='nvPicPr']/*[local-name()='cNvPr']")
            $data = $n.ParentNode
            if ($data -and $data.LocalName -eq 'graphicData') {
                $frame = $data.ParentNode.ParentNode
                $size = $frame.SelectSingleNode("*[local-name()='extent']")
                $label = $frame.SelectSingleNode("*[local-name()='docPr']")
            }
            if ($label) { $name = $label.GetAttribute('name') }
            if ($size) { $w = [double]$size.GetAttribute('cx') / 9525; $h = [double]$size.GetAttribute('cy') / 9525 }
        }
        else {
            $id = Get-RelationshipIdAttribute $n
            if ($id) { $ids = @($id) }
            $style = ''
            if ($n.ParentNode -is [System.Xml.XmlElement]) { $style = $n.ParentNode.GetAttribute('style') }
            $scale = @{ 'pt' = 4 / 3; 'in' = 96; 'cm' = 96 / 2.54; 'mm' = 96 / 25.4; 'px' = 1; '' = 1 }
            $length = { param($key) $m = [regex]::Match($style, "(?:^|;)\s*$($key):\s*([\d.]+)(pt|in|cm|mm|px|)"); if ($m.Success) { [double]::Parse($m.Groups[1].Value, [System.Globalization.CultureInfo]::InvariantCulture) * $scale[$m.Groups[2].Value] } else { 0.0 } }
            $w = & $length 'width'; $h = & $length 'height'
        }
        $item = [pscustomobject]@{ Name = $name; Hash = ''; Media = ''; Width = 0; Height = 0; W = $w; H = $h; Node = $n }
        foreach ($id in $ids) {
            $rel = @($rels | Where-Object { $_.Id -eq $id })[0]
            if ($rel) {
                $info = Get-MediaInfo $Package $rel.Target $Images
                $item.Hash = $info.Hash; $item.Media = $rel.Target; $item.Width = $info.Width; $item.Height = $info.Height
            }
            elseif ($links[$id]) { $item.Hash = [string]$links[$id] }
            if ($item.Hash) { break }
        }
        if (-not $item.Name) { $item.Name = '画像' }
        if ($item.Hash) { $list.Add($item) }
    }
    return , $list
}

function Add-WordPictures {
    #     画像（Read-WordPictures）を、シートの図形・画像の一覧（Drawing。Read-BookDrawings と同じ形）に足す。場所は、それのある段落・表の行と、表なら列。
    #     文書の流れの中にあるので、位置は前後の段落で比べる（Anchor の Flow。Test-FlowPlace）。Unique: 同じ画像は 1 回だけ（ヘッダー・フッター）
    param($Sheet, $Pictures, [hashtable] $RowOf, [switch] $Unique)
    if ($Pictures.Count -eq 0) { return }
    if ($null -eq $Sheet.Drawing) { $Sheet.Drawing = New-Object System.Collections.Generic.List[object] }
    $names = @{}
    foreach ($x in $Sheet.Drawing) { $names[$x.Name] = $true }
    foreach ($p in $Pictures) {
        if ($Unique -and @($Sheet.Drawing | Where-Object { $_.Hash -eq $p.Hash }).Count -gt 0) { continue }
        $row = Get-WordRowOf $p.Node $RowOf
        # 表の中なら、いちばん外側の表の何番目のセルか
        $col = 1; $cell = $null
        for ($n = $p.Node; $n -and -not $RowOf.ContainsKey($n); $n = $n.ParentNode) { if ($n.LocalName -eq 'tc') { $cell = $n } }
        if ($cell -and $n) {
            $i = 0
            foreach ($tc in $n.SelectNodes("*[local-name()='tc'] | *[local-name()='sdt']/*[local-name()='sdtContent']/*[local-name()='tc']")) { $i++; if ([object]::ReferenceEquals($tc, $cell)) { $col = $i } }
        }
        # コピーした画像は同じ名前のことがあるので、差分の画面で区別できるようにする
        $name = $p.Name
        for ($i = 2; $names.ContainsKey($name); $i++) { $name = '{0}（{1} つ目）' -f $p.Name, $i }
        $names[$name] = $true
        $anchor = [pscustomobject]@{ R1 = [int]$row; C1 = $col; OX = 0; OY = 0; W = [int][math]::Round($p.W); H = [int][math]::Round($p.H); Flow = $true }
        $Sheet.Drawing.Add([pscustomobject]@{
                Name = $name; Kind = 'pic'; Text = ''; Path = $name; Key = "$name#1"; Group = ''; Cell = (ConvertTo-ColumnName $col) + $row; Anchor = $anchor; Box = $null
                Hash = $p.Hash; Media = $p.Media; Width = $p.Width; Height = $p.Height
            })
    }
}

function Get-WordRowOf {
    #     要素のある段落・表の行の、シートでの行番号
    param($Node, [hashtable] $RowOf)
    for ($n = $Node; $n; $n = $n.ParentNode) { if ($RowOf.ContainsKey($n)) { return $RowOf[$n] } }
    return 1
}

function Hide-WordPageNumber {
    #     ヘッダー・フッターのページ番号・日付などの項目は、保存したときの値が入っているだけなので、項目の名前にそろえる（値が違っても差分にしない）
    param($Doc)
    $labels = @{ PAGE = '&[ページ番号]'; NUMPAGES = '&[総ページ数]'; SECTIONPAGES = '&[総ページ数]'; DATE = '&[日付]'; TIME = '&[時刻]' }
    $labelOf = { param([string] $Code) $m = [regex]::Match($Code, '^\s*([A-Za-z]+)'); $labels[$m.Groups[1].Value.ToUpperInvariant()] }
    $open = New-Object System.Collections.Generic.Stack[object]
    foreach ($n in $Doc.SelectNodes("//*[local-name()='fldChar' or local-name()='instrText' or local-name()='t']")) {
        if ($n.LocalName -eq 'fldChar') {
            switch ($n.GetAttribute('fldCharType', $n.NamespaceURI)) {
                'begin' { $open.Push(@{ Code = ''; Result = $false; Label = $null }) }
                'separate' { if ($open.Count -gt 0) { $x = $open.Peek(); $x.Result = $true; $x.Label = & $labelOf $x.Code } }
                'end' { if ($open.Count -gt 0) { [void]$open.Pop() } }
            }
        }
        elseif ($n.LocalName -eq 'instrText') { if ($open.Count -gt 0) { $open.Peek().Code += $n.InnerText } }
        elseif ($open.Count -gt 0 -and $open.Peek().Result -and $null -ne $open.Peek().Label) {
            # 項目の文字が分かれていても、名前は 1 回だけ
            $n.InnerText = $open.Peek().Label
            $open.Peek().Label = ''
        }
    }
    foreach ($s in $Doc.SelectNodes("//*[local-name()='fldSimple']")) {
        $label = & $labelOf $s.GetAttribute('instr', $s.NamespaceURI)
        if (-not $label) { continue }
        foreach ($t in $s.SelectNodes(".//*[local-name()='t']")) { $t.InnerText = $label; $label = '' }
    }
}

# ---------------------------------------------------------------- 設定の読み取り（入力規則・条件付き書式・ヘッダーとフッター・名前の定義・印刷範囲・リンク先・シートや行と列の表示・フィルター・保護・セルの結合）


$script:SettingKinds = @('入力規則', '条件付き書式', 'ヘッダー・フッター', '名前の定義', '印刷範囲', 'リンク先', 'シートの順番', 'シートの表示', '行の表示', '列の表示', 'フィルター', 'シートの保護', 'セルの結合')

function Read-BookSettings {
    #     .xlsx / .xlsm の、セルの中身ではない設定。ほかの形式（.xls など）は $null。
    #       Sheets: シート名 → @{ State（hidden など）; Tail（シートの XML の、セルより後ろ）; HiddenRows・HiddenColumns・HideOthers（Read-SheetXml）;
    #               Targets・ShapeLinks（リンク先）; Tables（絞り込んであるテーブルの XML）; Dxfs（条件付き書式などの書式の XML）; Signature }。
    #               ほとんどのシートは設定が変わらないので、Signature が違うシートだけ、中身を調べる（Get-SheetSettings）
    #       Locked: ブックの構成（シートの追加・名前など）を保護しているか
    #       Names:  名前の定義と印刷範囲・印刷タイトル（@{ Scope（シートに限った名前ならシート名）; Name; Formula }）。Excel が内部で使う非表示の名前は除く
    param([string] $FilePath)
    if (@('.xlsx', '.xlsm', '.xltx', '.xltm') -notcontains [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()) { return $null }
    $sheets = @{}
    $names = New-Object System.Collections.Generic.List[object]
    $pkg = Open-ZipPackage $FilePath
    try {
        $parts = Get-WorkbookSheetParts $pkg
        $dxfs = $null
        $order = @(foreach ($s in $parts.Doc.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
                $name = $s.GetAttribute('name')
                $item = @{ State = $s.GetAttribute('state'); Tail = $null; HiddenRows = @(); HiddenColumns = @(); HideOthers = $false; Targets = @{}; ShapeLinks = @(); Tables = @(); Dxfs = ''; Signature = '' }
                if ($parts.Sheets.Contains($name)) {
                    $part = $parts.Sheets[$name]
                    $xml = Read-SheetXml $pkg $part
                    foreach ($k in $xml.Keys) { $item[$k] = $xml[$k] }
                    $item.Targets = Read-LinkTargets $pkg $part
                    $item.ShapeLinks = @(Read-ShapeLinks $pkg $part)
                    $item.Tables = @(Read-FilteredTables $pkg $part)
                    # 条件付き書式と色での絞り込みの書式は、styles.xml にあり、シートには番号だけがある
                    if ((@($item.Tail) + $item.Tables) -match 'dxfId=') {
                        if ($null -eq $dxfs) { $dxfs = Read-DxfXml $pkg $parts.StylesPart }
                        $item.Dxfs = $dxfs
                    }
                    $item.Signature = @($item.Tail, ($item.HiddenRows -join ' '), ($item.HiddenColumns -join ' '), $item.HideOthers, $item.Dxfs) + $item.Tables +
                        @($item.Targets.Keys | Sort-Object | ForEach-Object { $_ + '=' + $item.Targets[$_] }) + @($item.ShapeLinks | ForEach-Object { $_.Shape + '=' + $_.Links[0].Target }) -join "`n"
                }
                $sheets[$name] = $item
                $name
            })
        foreach ($dn in $parts.Doc.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']")) {
            if (@('1', 'true') -contains $dn.GetAttribute('hidden')) { continue }
            $id = 0; $scope = ''
            if ([int]::TryParse($dn.GetAttribute('localSheetId'), [ref]$id) -and $id -ge 0 -and $id -lt $order.Count) { $scope = $order[$id] }
            $names.Add([pscustomobject]@{ Scope = $scope; Name = $dn.GetAttribute('name'); Formula = $dn.InnerText })
        }
    }
    finally { $pkg.Zip.Dispose() }
    $lock = $parts.Doc.SelectSingleNode("//*[local-name()='workbookProtection']")
    return @{ Sheets = $sheets; Names = $names; Locked = ($null -ne $lock -and @('1', 'true') -contains $lock.GetAttribute('lockStructure')); Dir = [System.IO.Path]::GetDirectoryName($FilePath) }
}

function Get-WordSettings {
    #     Word の文書の、段落・表の行のリンク先（Read-BookSettings と同じ形）
    param($Book, [string] $FilePath)
    $sheets = @{}
    foreach ($name in $Book.Keys) {
        $links = @($Book[$name].Links | Where-Object { $_ })
        $sheets[$name] = @{ State = ''; Links = $links; Signature = @($links | ForEach-Object { $_.Ref + '=' + (Get-LinkText $_) }) -join "`n" }
    }
    return @{ Sheets = $sheets; Names = @(); Dir = [System.IO.Path]::GetDirectoryName($FilePath) }
}

$script:HiddenRowRx = New-Object System.Text.RegularExpressions.Regex('<(?:[\w.\-]+:)?row\b[^>]*?\shidden=["''](?:1|true)["''][^>]*>')
$script:HiddenColumnRx = New-Object System.Text.RegularExpressions.Regex('<(?:[\w.\-]+:)?col\b[^>]*?\shidden=["''](?:1|true)["''][^>]*>')

function Read-SheetXml {
    #     シートの XML のうち、設定の比較に使うところ
    #       Tail           セル（sheetData）より後ろだけを、1 つの XML にした文字。結合・入力規則・ヘッダー・リンクなどは、どれもセルより後ろにある
    #                      （大きな表のシートで、セルまで読み直さないように）。セルの無いシート（グラフシートなど）は全体
    #       HiddenRows・HiddenColumns  非表示の行・列の番号（「5:8」の並び）
    #       HideOthers     値や設定の無い行を、すべて非表示にしているか
    param($Package, [string] $PartName)
    $result = @{ Tail = ''; HiddenRows = @(); HiddenColumns = @(); HideOthers = $false }
    $entry = Get-PackageEntry $Package $PartName
    if ($null -eq $entry) { return $result }
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8, $true)
    try { $xml = $sr.ReadToEnd() } finally { $sr.Dispose() }
    $at = $xml.LastIndexOf('sheetData', $ordinal)
    if ($at -ge 0) { $at = $xml.IndexOf('>', $at) }
    $root = [regex]::Match($xml.Substring(0, [math]::Min(20000, $xml.Length)), '<(?:[\w.\-]+:)?(?:worksheet|macrosheet)\b[^>]*>')
    if ($at -lt 0 -or -not $root.Success) { $result.Tail = (Read-PartXml -Package $Package -PartName $PartName).OuterXml; return $result }
    $result.Tail = $root.Value + $xml.Substring($at + 1)

    $start = $xml.IndexOf('sheetData', $ordinal)
    $head = $xml.Substring(0, $start)
    $result.HideOthers = [regex]::IsMatch($head, '<(?:[\w.\-]+:)?sheetFormatPr\b[^>]*\szeroHeight=["''](?:1|true)["'']')
    $number = { param([string] $Tag, [string] $Name) $m = [regex]::Match($Tag, '\s' + $Name + '=["''](\d+)["'']'); if ($m.Success) { [int]$m.Groups[1].Value } else { 0 } }
    $result.HiddenColumns = @(foreach ($m in $script:HiddenColumnRx.Matches($head)) { $from = & $number $m.Value 'min'; if ($from -gt 0) { '{0}:{1}' -f $from, [math]::Max($from, (& $number $m.Value 'max')) } })
    if ($xml.IndexOf('hidden=', $start, $at - $start, $ordinal) -ge 0) {
        $runs = New-Object System.Collections.Generic.List[string]
        $from = 0; $to = 0
        for ($m = $script:HiddenRowRx.Match($xml, $start); $m.Success -and $m.Index -lt $at; $m = $m.NextMatch()) {
            $r = & $number $m.Value 'r'
            if ($r -le 0) { continue }
            if ($r -eq $to + 1 -and $from) { $to = $r; continue }
            if ($from) { $runs.Add("${from}:$to") }
            $from = $to = $r
        }
        if ($from) { $runs.Add("${from}:$to") }
        $result.HiddenRows = $runs.ToArray()
    }
    return $result
}

function Read-FilteredTables {
    #     シートのテーブルのうち、絞り込んであるものの XML
    param($Package, [string] $SheetPart)
    foreach ($rel in (Get-PartRelationships -Package $Package -PartName $SheetPart)) {
        if ($rel.Kind -ne 'table') { continue }
        $doc = Read-PartXml -Package $Package -PartName $rel.Target
        if ($doc -and $doc.SelectSingleNode("/*/*[local-name()='autoFilter']/*[local-name()='filterColumn']")) { $doc.OuterXml }
    }
}

function Read-DxfXml {
    #     styles.xml の、条件付き書式などの書式（dxfs）だけの XML。無ければ ''
    param($Package, [string] $PartName)
    if (-not $PartName) { return '' }
    $doc = Read-PartXml -Package $Package -PartName $PartName
    if (-not $doc) { return '' }
    $node = $doc.SelectSingleNode("/*/*[local-name()='dxfs']")
    if ($node) { return $node.OuterXml }
    return ''
}

function Read-LinkTargets {
    #     パーツのハイパーリンク・ほかのファイルへのリンクの Id → リンク先
    param($Package, [string] $PartName)
    $slash = $PartName.LastIndexOf('/')
    $relsName = $PartName.Substring(0, $slash + 1) + '_rels/' + $PartName.Substring($slash + 1) + '.rels'
    $result = @{}
    if (-not $Package.Entries.ContainsKey($relsName.ToLowerInvariant())) { return $result }
    foreach ($r in (Read-PartXml -Package $Package -PartName $relsName).SelectNodes("//*[local-name()='Relationship']")) {
        if ($r.GetAttribute('Type').EndsWith('/hyperlink') -or $r.GetAttribute('TargetMode') -eq 'External') { $result[$r.GetAttribute('Id')] = $r.GetAttribute('Target') }
    }
    return $result
}

function Read-ShapeLinks {
    #     シートの図形・画像に付けたリンク（Ref は図形の左上のセル）
    param($Package, [string] $SheetPart)
    $sheetRels = Get-PartRelationships -Package $Package -PartName $SheetPart
    foreach ($rel in @($sheetRels | Where-Object { $_.Kind -eq 'drawing' })) {
        $targets = Read-LinkTargets $Package $rel.Target
        if ($targets.Count -eq 0) { continue }
        $drawing = Read-PartXml -Package $Package -PartName $rel.Target
        if ($null -eq $drawing) { continue }
        foreach ($h in $drawing.SelectNodes("//*[local-name()='cNvPr']/*[local-name()='hlinkClick'][not(ancestor::*[local-name()='Fallback'])]")) {
            $target = [string]$targets[(Get-RelationshipIdAttribute $h)]
            if (-not $target) { continue }
            $cell = ''
            $from = $h.SelectSingleNode("ancestor::*[local-name()='twoCellAnchor' or local-name()='oneCellAnchor']/*[local-name()='from']")
            if ($from) { $cell = (ConvertTo-ColumnName (1 + [int]$from.SelectSingleNode("*[local-name()='col']").InnerText)) + (1 + [int]$from.SelectSingleNode("*[local-name()='row']").InnerText) }
            # ブックの中へのリンクは「#一覧!A1」
            $place = ''
            if ($target.StartsWith('#')) { $place = [uri]::UnescapeDataString($target.Substring(1)); $target = '' }
            [pscustomobject]@{ Ref = $cell; Shape = $h.ParentNode.GetAttribute('name'); Links = @([pscustomobject]@{ Target = $target; Place = $place }) }
        }
    }
}

function Get-SheetSettings {
    #     シートの設定。Merges（結合の範囲）・Rules（入力規則）・Formats（条件付き書式。どちらも New-RangeRule の並び）・HeaderFooter（「ヘッダー（左）」など → 文字）・Links・
    #     Protection（保護の内容。無ければ「なし」）・Filters（名前（シートのフィルターは ''） → Get-FilterSetting）
    param($Sheet)
    $result = @{ Merges = @(); Rules = @(); Formats = @(); HeaderFooter = [ordered]@{}; Protection = 'なし'; Filters = [ordered]@{}; Links = @(@($Sheet.Links) + @($Sheet.ShapeLinks) | Where-Object { $_ }) }
    if (-not $Sheet.Tail) { return $result }
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $doc.LoadXml($Sheet.Tail)
    $root = $doc.DocumentElement
    $result.Merges = @(foreach ($m in $root.SelectNodes("*[local-name()='mergeCells']/*[local-name()='mergeCell']")) { $m.GetAttribute('ref') })
    # 入力規則は、拡張部分（ほかのシートの範囲を選ぶリストなど。x14:dataValidation）にもある
    $result.Rules = @(foreach ($v in $root.SelectNodes("*[local-name()='dataValidations']/*[local-name()='dataValidation'] | *[local-name()='extLst']//*[local-name()='dataValidation']")) {
            New-RangeRule (Get-ValidationRange $v) (Get-RuleText $v)
        })
    $dxfs = @(Get-DxfTexts $Sheet.Dxfs)
    $twins = @{}   # データバーなどは、Excel 2010 からの細かい指定が拡張部分にもある（元の条件の写しなので、条件としては数えない）
    foreach ($id in $root.SelectNodes("*[local-name()='conditionalFormatting']/*[local-name()='cfRule']/*[local-name()='extLst']//*[local-name()='id']")) { $twins[$id.InnerText.Trim()] = $true }
    $result.Formats = @(foreach ($c in $root.SelectNodes("*[local-name()='conditionalFormatting'] | *[local-name()='extLst']//*[local-name()='conditionalFormatting']")) {
            foreach ($rule in @(Get-XmlChildElements $c 'cfRule')) {
                if ($rule.HasAttribute('id') -and $twins.ContainsKey($rule.GetAttribute('id'))) { continue }
                New-RangeRule (Get-ValidationRange $c) (Get-ConditionText $rule $dxfs)
            }
        })
    $lock = $root.SelectSingleNode("*[local-name()='sheetProtection']")
    if ($lock) { $result.Protection = Get-ProtectionText $lock }
    $filter = $root.SelectSingleNode("*[local-name()='autoFilter']")
    if ($filter) { $result.Filters[''] = Get-FilterSetting $filter $dxfs }
    foreach ($xml in $Sheet.Tables) {
        $table = New-Object System.Xml.XmlDocument
        $table.XmlResolver = $null
        $table.LoadXml($xml)
        $result.Filters[$table.DocumentElement.GetAttribute('displayName')] = Get-FilterSetting $table.DocumentElement.SelectSingleNode("*[local-name()='autoFilter']") $dxfs
    }
    $hf = $root.SelectSingleNode("*[local-name()='headerFooter']")
    if ($hf) {
        $on = { param([string] $Name) @('1', 'true') -contains $hf.GetAttribute($Name) }
        foreach ($c in @($hf.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })) {
            # 偶数ページ・先頭ページだけのものは、使う設定になっているときだけ
            if ($c.LocalName -like 'even*' -and -not (& $on 'differentOddEven')) { continue }
            if ($c.LocalName -like 'first*' -and -not (& $on 'differentFirst')) { continue }
            foreach ($sec in (Get-HeaderFooterSections (Split-HeaderFooterText $c.InnerText))) { $result.HeaderFooter[('{0}（{1}）' -f (Get-HeaderFooterName $c.LocalName), $sec.Section)] = $sec.Text.Trim() }
        }
    }
    $result.Links += @(foreach ($h in $root.SelectNodes("*[local-name()='hyperlinks']/*[local-name()='hyperlink']")) {
            $id = Get-RelationshipIdAttribute $h
            $target = ''
            if ($id) { $target = [string]$Sheet.Targets[$id] }
            [pscustomobject]@{ Ref = $h.GetAttribute('ref'); Shape = ''; Links = @([pscustomobject]@{ Target = $target; Place = $h.GetAttribute('location') }) }
        })
    return $result
}

function Get-RuleText {
    #     入力規則を 1 行の文にする（「リスト: 未着手,完了」「整数（次の値の間）: 1 ～ 100 / エラーメッセージ: …」など）。数式には印（$formulaStart・$formulaEnd）を付ける
    param([System.Xml.XmlElement] $Rule)
    $types = @{ list = 'リスト'; whole = '整数'; decimal = '小数点数'; date = '日付'; time = '時刻'; textLength = '文字列（長さ指定）'; custom = 'ユーザー設定' }
    $operators = @{ between = '次の値の間'; notBetween = '次の値の間以外'; equal = '次の値に等しい'; notEqual = '次の値に等しくない'; greaterThan = '次の値より大きい'; lessThan = '次の値より小さい'; greaterThanOrEqual = '次の値以上'; lessThanOrEqual = '次の値以下' }
    $on = { param([string] $Name) @('1', 'true') -contains $Rule.GetAttribute($Name) }
    $type = $Rule.GetAttribute('type')
    $texts = Get-ValidationTexts $Rule
    $head = [string]$types[$type]
    if (-not $head) { $head = 'すべての値' }
    if (@('whole', 'decimal', 'date', 'time', 'textLength') -contains $type) {
        $op = $Rule.GetAttribute('operator')
        if (-not $op) { $op = 'between' }
        $head += '（{0}）' -f $operators[$op]
    }
    $values = @($texts | Where-Object { $_.Name -eq 'リスト' -or $_.Name -eq '条件' } | ForEach-Object { if ($_.Text -match '^=(-?[\d.]+)$') { $Matches[1] } elseif ($_.Text.StartsWith('=')) { $formulaStart + $_.Text + $formulaEnd } else { $_.Text } })
    # 2 つ目の値は、「次の値の間」だけで使う（LibreOffice は、使わないときも 0 を書く）
    if ($values.Count -gt 1 -and $head -notmatch '次の値の間') { $values = @($values[0]) }
    if ($values.Count -gt 0) { $head += ': ' + ($values -join ' ～ ') }
    $parts = @($head)
    $parts += @($texts | Where-Object { ($_.Name -like '入力時*' -and (& $on 'showInputMessage')) -or ($_.Name -like 'エラー*' -and (& $on 'showErrorMessage')) } | ForEach-Object { '{0}: {1}' -f $_.Name, ($_.Text -replace '\s*\n\s*', ' ') })
    if ($type) {
        if (-not (& $on 'showErrorMessage')) { $parts += '違う値でもエラーを出さない' }
        elseif ($Rule.GetAttribute('errorStyle') -eq 'warning') { $parts += '違う値は注意だけ' }
        elseif ($Rule.GetAttribute('errorStyle') -eq 'information') { $parts += '違う値は知らせるだけ' }
    }
    return $parts -join ' / '
}

$formulaStart = [string][char]1; $formulaEnd = [string][char]2   # 条件の文の中の、数式の前後に付ける印（New-RangeRule で取る）
$script:FormulaPartRx = New-Object System.Text.RegularExpressions.Regex('\x01([^\x02]*)\x02')

function ConvertTo-RelativeFormula {
    #     数式の相対参照を、左上のセルからの位置にする（A2 からの $A2 → $AR[0]）
    param([string] $Formula, [int] $Row, [int] $Column)
    $at = 0
    $sb = New-Object System.Text.StringBuilder
    foreach ($m in $script:SettingRefRx.Matches($Formula)) {
        if (-not $m.Groups['r'].Success) { continue }
        [void]$sb.Append($Formula, $at, $m.Index - $at).Append($m.Groups['s'].Value)
        foreach ($p in [regex]::Matches($m.Groups['r'].Value, '(\$?)([A-Za-z]+)|(\$?)(\d+)|:')) {
            if ($p.Value -eq ':' -or $p.Groups[1].Value -or $p.Groups[3].Value) { [void]$sb.Append($p.Value) }
            elseif ($p.Groups[2].Success) { [void]$sb.Append('C[').Append((Get-ColumnIndex $p.Value.ToUpperInvariant()) - $Column).Append(']') }
            else { [void]$sb.Append('R[').Append([int]$p.Value - $Row).Append(']') }
        }
        $at = $m.Index + $m.Length
    }
    return $sb.Append($Formula, $at, $Formula.Length - $at).ToString()
}

function New-RangeRule {
    #     範囲に付いた 1 つの条件（入力規則・条件付き書式）。Text は表示する文、Key は同じ条件かを見る文字
    #     （数式の相対参照を、範囲の左上からの位置にしたもの。コピー・貼り付けで範囲が分かれると、同じ条件でも $A2・$A7 と書き方が変わるため）、Refs は範囲の並び。
    #     Marked は、数式に印を付けた文
    param([string] $Sqref, [string] $Marked)
    $refs = @($Sqref -split '\s+' | Where-Object { $_ })
    if ($refs.Count -eq 0) { return }
    $row = $maxRow; $col = $maxColumn
    foreach ($ref in $refs) { $box = ConvertTo-RangeBox $ref; if ($box) { $row = [math]::Min($row, $box.R1); $col = [math]::Min($col, $box.C1) } }
    $key = New-Object System.Text.StringBuilder
    $at = 0
    foreach ($m in $script:FormulaPartRx.Matches($Marked)) {
        [void]$key.Append($Marked, $at, $m.Index - $at).Append((ConvertTo-RelativeFormula $m.Groups[1].Value $row $col))
        $at = $m.Index + $m.Length
    }
    [void]$key.Append($Marked, $at, $Marked.Length - $at)
    [pscustomobject]@{ Text = $Marked.Replace($formulaStart, '').Replace($formulaEnd, ''); Key = $key.ToString(); Refs = $refs }
}

function Get-XmlColorText {
    #     色の要素（color・bgColor など）を「赤」「#FFC7CE」の形にする。無ければ ''
    param($Element)
    if (-not $Element) { return '' }
    return Get-ColorText $Element.GetAttribute('rgb') $Element.GetAttribute('theme') $Element.GetAttribute('indexed') $Element.GetAttribute('tint') $Element.GetAttribute('auto')
}

function Get-DxfText {
    #     条件付き書式などの書式（dxf）を「塗りつぶし 黄・文字色 赤・太字」の形にする
    param($Dxf)
    $parts = @()
    $font = @(Get-XmlChildElements $Dxf 'font')[0]; $fill = @(Get-XmlChildElements $Dxf 'fill')[0]
    if ($fill) {
        # 条件付き書式の塗りつぶしは、色が bgColor にある
        $pattern = @(Get-XmlChildElements $fill 'patternFill')[0]
        $color = ''
        if ($pattern) {
            $type = $pattern.GetAttribute('patternType')
            if ($type -ne 'none') { $color = Get-XmlColorText @(Get-XmlChildElements $pattern 'bgColor')[0]; if (-not $color) { $color = Get-XmlColorText @(Get-XmlChildElements $pattern 'fgColor')[0] } }
            if ($type -and @('solid', 'none') -notcontains $type) { $color += "（模様 $type）" }
        }
        else { $color = 'グラデーション' }
        if (-not $color) { $color = 'なし' }
        $parts += "塗りつぶし $color"
    }
    if ($font) {
        $color = Get-XmlColorText @(Get-XmlChildElements $font 'color')[0]
        if ($color) { $parts += "文字色 $color" }
        foreach ($p in @(@('b', '太字'), @('i', '斜体'), @('strike', '取り消し線'), @('u', '下線'))) {
            $e = @(Get-XmlChildElements $font $p[0])[0]
            if (-not $e) { continue }
            if (@('0', 'false', 'none') -contains $e.GetAttribute('val')) { $parts += ($p[1] + 'なし') } else { $parts += $p[1] }
        }
    }
    $border = @(Get-XmlChildElements $Dxf 'border')[0]
    if ($border) {
        $sides = @(foreach ($s in @(@('left', '左'), @('right', '右'), @('top', '上'), @('bottom', '下'))) {
                $e = @(Get-XmlChildElements $border $s[0])[0]
                if ($e -and $e.GetAttribute('style')) { ($s[1] + ' ' + (Get-XmlColorText @(Get-XmlChildElements $e 'color')[0])).Trim() }
            })
        if ($sides.Count -gt 0) { $parts += '罫線 ' + ($sides -join ' ') }
    }
    $number = @(Get-XmlChildElements $Dxf 'numFmt')[0]
    if ($number) { $parts += '表示形式 ' + $number.GetAttribute('formatCode') }
    return $parts -join '・'
}

function Get-DxfTexts {
    #     Read-DxfXml の書式ごとの文字（番号の順）
    param([string] $Xml)
    if (-not $Xml) { return }
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $doc.LoadXml($Xml)
    foreach ($d in @(Get-XmlChildElements $doc.DocumentElement 'dxf')) { Get-DxfText $d }
}

$script:CompareSigns = @{ equal = '='; notEqual = '≠'; greaterThan = '>'; lessThan = '<'; greaterThanOrEqual = '≧'; lessThanOrEqual = '≦' }

function Get-ConditionText {
    #     条件付き書式の 1 つのルールの文（「セルの値 = "未"（塗りつぶし 黄）」など）。数式には印を付ける（New-RangeRule）
    param([System.Xml.XmlElement] $Rule, [string[]] $Dxfs)
    $on = { param([string] $Name) @('1', 'true') -contains $Rule.GetAttribute($Name) }
    $formulas = @(@(Get-XmlChildElements $Rule 'formula') + @(Get-XmlChildElements $Rule 'f') | ForEach-Object { $formulaStart + $_.InnerText + $formulaEnd })
    $type = $Rule.GetAttribute('type')
    $word = $Rule.GetAttribute('text')
    $value = {   # カラースケールなどの境目の値
        param($Item)
        $v = $Item.GetAttribute('val')
        if (-not $v) { $v = $Item.InnerText }
        switch ($Item.GetAttribute('type')) {
            { @('min', 'autoMin') -contains $_ } { '最小値' }
            { @('max', 'autoMax') -contains $_ } { '最大値' }
            'percent' { "$v%" }
            'percentile' { "$v 百分位" }
            'formula' { '=' + $formulaStart + $v + $formulaEnd }
            default { $v }
        }
    }
    switch ($type) {
        'cellIs' {
            $op = $Rule.GetAttribute('operator')
            if ($op -eq 'between') { $text = 'セルの値が {0} ～ {1}' -f $formulas[0], $formulas[1] }
            elseif ($op -eq 'notBetween') { $text = 'セルの値が {0} ～ {1} 以外' -f $formulas[0], $formulas[1] }
            else { $text = 'セルの値 {0} {1}' -f $script:CompareSigns[$op], $formulas[0] }
        }
        'expression' { $text = '数式 =' + $formulas[0] }
        'containsText' { $text = '「{0}」を含む' -f $word }
        'notContainsText' { $text = '「{0}」を含まない' -f $word }
        'beginsWith' { $text = '「{0}」で始まる' -f $word }
        'endsWith' { $text = '「{0}」で終わる' -f $word }
        'containsBlanks' { $text = '空白のセル' }
        'notContainsBlanks' { $text = '空白でないセル' }
        'containsErrors' { $text = 'エラーのセル' }
        'notContainsErrors' { $text = 'エラーでないセル' }
        'duplicateValues' { $text = '重複する値' }
        'uniqueValues' { $text = '重複しない値' }
        'timePeriod' {
            $names = @{ today = '今日'; yesterday = '昨日'; tomorrow = '明日'; last7Days = '過去 7 日間'; thisWeek = '今週'; lastWeek = '先週'; nextWeek = '来週'; thisMonth = '今月'; lastMonth = '先月'; nextMonth = '来月' }
            $text = '日付が ' + $names[$Rule.GetAttribute('timePeriod')]
        }
        'top10' {
            $text = '上位 '
            if (& $on 'bottom') { $text = '下位 ' }
            $text += $Rule.GetAttribute('rank')
            if (& $on 'percent') { $text += '%' } else { $text += ' 個' }
        }
        'aboveAverage' {
            $side = @('より上', '以上')
            if (@('0', 'false') -contains $Rule.GetAttribute('aboveAverage')) { $side = @('より下', '以下') }
            $text = '平均' + $side[[int](& $on 'equalAverage')]
            if ($Rule.GetAttribute('stdDev')) { $text += '（標準偏差 {0}）' -f $Rule.GetAttribute('stdDev') }
        }
        'colorScale' {
            $e = @(Get-XmlChildElements $Rule 'colorScale')[0]
            $points = @(Get-XmlChildElements $e 'cfvo'); $colors = @(Get-XmlChildElements $e 'color')
            $text = 'カラースケール: ' + (@(for ($i = 0; $i -lt $points.Count; $i++) { '{0} {1}' -f (& $value $points[$i]), (Get-XmlColorText $colors[$i]) }) -join ' ～ ')
        }
        'dataBar' {
            $e = @(Get-XmlChildElements $Rule 'dataBar')[0]
            $color = @(@(Get-XmlChildElements $e 'color') + @(Get-XmlChildElements $e 'fillColor'))[0]
            $text = 'データバー: {0} {1}' -f (@(Get-XmlChildElements $e 'cfvo' | ForEach-Object { & $value $_ }) -join ' ～ '), (Get-XmlColorText $color)
            if (@('0', 'false') -contains $e.GetAttribute('showValue')) { $text += '、値は出さない' }
        }
        'iconSet' {
            $e = @(Get-XmlChildElements $Rule 'iconSet')[0]
            $set = $e.GetAttribute('iconSet')
            if (-not $set) { $set = '3TrafficLights1' }
            $text = 'アイコン {0}: {1}' -f $set, (@(Get-XmlChildElements $e 'cfvo' | ForEach-Object { (& $value $_) + $(if (@('0', 'false') -contains $_.GetAttribute('gte')) { ' より上' }) }) -join ' / ')
            foreach ($icon in @(Get-XmlChildElements $e 'cfIcon')) { $text += ' {0}-{1}' -f $icon.GetAttribute('iconSet'), $icon.GetAttribute('iconId') }
            if (@('1', 'true') -contains $e.GetAttribute('reverse')) { $text += '、逆の順' }
            if (@('0', 'false') -contains $e.GetAttribute('showValue')) { $text += '、値は出さない' }
        }
        default { $text = ($type + ' ' + ($formulas -join ' ')).Trim() }
    }
    if (@('containsText', 'notContainsText', 'beginsWith', 'endsWith') -contains $type -and -not $word) { $text = '数式 =' + $formulas[0] }
    if (@('colorScale', 'dataBar', 'iconSet') -notcontains $type) {
        $format = ''
        $id = 0
        $own = @(Get-XmlChildElements $Rule 'dxf')[0]
        if ($own) { $format = Get-DxfText $own }
        elseif ([int]::TryParse($Rule.GetAttribute('dxfId'), [ref]$id) -and $id -lt $Dxfs.Count) { $format = $Dxfs[$id] }
        if (-not $format) { $format = '書式なし' }
        $text += "（$format）"
    }
    if (& $on 'stopIfTrue') { $text += '、条件を満たせば停止' }
    return $text
}

function Get-ProtectionText {
    #     シートの保護の内容（「あり（パスワードあり。できること: 並べ替え、フィルターの使用）」など）。保護していなければ「なし」
    param([System.Xml.XmlElement] $Element)
    $on = { param([string] $Name, [string] $Default = '0') $v = $Element.GetAttribute($Name); if (-not $v) { $v = $Default }; @('1', 'true') -contains $v }
    if (-not (& $on 'sheet') -and -not (& $on 'content')) { return 'なし' }
    $parts = @()
    if ($Element.GetAttribute('password') -or $Element.GetAttribute('hashValue')) { $parts += 'パスワードあり' }
    if (& $on 'sheet') {
        # 書式・挿入などの操作は、属性が無ければできない
        $can = @(foreach ($p in @(@('formatCells', 'セルの書式'), @('formatColumns', '列の書式'), @('formatRows', '行の書式'), @('insertColumns', '列の挿入'), @('insertRows', '行の挿入'), @('insertHyperlinks', 'リンクの挿入'),
                    @('deleteColumns', '列の削除'), @('deleteRows', '行の削除'), @('sort', '並べ替え'), @('autoFilter', 'フィルターの使用'), @('pivotTables', 'ピボットテーブルの使用'))) { if (-not (& $on $p[0] '1')) { $p[1] } })
        if (-not (& $on 'objects')) { $can += '図形の編集' }
        if (-not (& $on 'scenarios')) { $can += 'シナリオの編集' }
        if ($can.Count -gt 0) { $parts += 'できること: ' + ($can -join '、') }
        if (& $on 'selectUnlockedCells') { $parts += 'セルを選べない' } elseif (& $on 'selectLockedCells') { $parts += 'ロックしたセルを選べない' }
    }
    if ($parts.Count -eq 0) { return 'あり' }
    return 'あり（{0}）' -f ($parts -join '。')
}

function Get-FilterSetting {
    #     フィルターの範囲（Ref・Box）と、列の番号 → 絞り込みの条件（Columns。条件のある列だけ）
    param([System.Xml.XmlElement] $Element, [string[]] $Dxfs)
    $result = @{ Ref = $Element.GetAttribute('ref'); Box = (ConvertTo-RangeBox $Element.GetAttribute('ref')); Columns = [ordered]@{} }
    if (-not $result.Box) { return $result }
    foreach ($c in @(Get-XmlChildElements $Element 'filterColumn')) {
        $texts = @(foreach ($f in @($c.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })) {
                $on = { param([string] $Name, [string] $Default = '0') $v = $f.GetAttribute($Name); if (-not $v) { $v = $Default }; @('1', 'true') -contains $v }
                switch ($f.LocalName) {
                    'filters' {
                        $values = @(Get-XmlChildElements $f 'filter' | ForEach-Object { '「{0}」' -f $_.GetAttribute('val') })
                        $values += @(Get-XmlChildElements $f 'dateGroupItem' | ForEach-Object { $d = $_; @('year', 'month', 'day', 'hour', 'minute', 'second' | ForEach-Object { $d.GetAttribute($_) } | Where-Object { $_ }) -join '/' })
                        $values = @($values | Sort-Object)
                        if (& $on 'blank') { $values += '（空白）' }
                        $values -join ''
                    }
                    'customFilters' {
                        $join = ' または '
                        if (& $on 'and') { $join = ' かつ ' }
                        @(Get-XmlChildElements $f 'customFilter' | ForEach-Object { $op = $_.GetAttribute('operator'); if (-not $op) { $op = 'equal' }; '{0}「{1}」' -f $script:CompareSigns[$op], $_.GetAttribute('val') }) -join $join
                    }
                    'top10' {
                        $t = '上位 '
                        if (-not (& $on 'top' '1')) { $t = '下位 ' }
                        $t += $f.GetAttribute('val')
                        if (& $on 'percent') { $t + '%' } else { $t + ' 個' }
                    }
                    'dynamicFilter' {
                        $names = @{ aboveAverage = '平均より上'; belowAverage = '平均より下'; today = '今日'; yesterday = '昨日'; tomorrow = '明日'; thisWeek = '今週'; lastWeek = '先週'; nextWeek = '来週'; thisMonth = '今月'; lastMonth = '先月'; nextMonth = '来月'; thisYear = '今年'; lastYear = '昨年'; nextYear = '来年' }
                        $t = $f.GetAttribute('type')
                        if ($names.ContainsKey($t)) { $names[$t] } else { $t }
                    }
                    'colorFilter' { $id = 0; $t = '色'; if ([int]::TryParse($f.GetAttribute('dxfId'), [ref]$id) -and $id -lt $Dxfs.Count) { $t = $Dxfs[$id] }; if (-not (& $on 'cellColor' '1')) { $t = $t.Replace('塗りつぶし', '文字色') }; $t }
                    'iconFilter' { 'アイコン {0}-{1}' -f $f.GetAttribute('iconSet'), $f.GetAttribute('iconId') }
                    default { $f.LocalName }
                }
            })
        if ($texts.Count -gt 0) { $result.Columns[[string]($result.Box.C1 + [int]$c.GetAttribute('colId'))] = $texts -join ' ' }
    }
    return $result
}

function Get-WordLayout {
    #     Word の本文のシートの、列幅（段落の A 列は読める幅）と、折り返した文字の行数から見積もった行の高さ（-OutHtml）
    param($Book)
    $layout = @{}
    foreach ($name in $Book.Keys) {
        $sheet = $Book[$name]
        # 左右に並べても表の列まで見えるよう、段落の A 列は 480、表の列は 160 ピクセルにする
        $widths = @{ 1 = 480 }
        $maxCol = 1
        foreach ($row in $sheet.Rows.Values) { foreach ($k in $row.V.Keys) { $c = Get-ColumnIndex $k; if ($c -gt $maxCol) { $maxCol = $c } } }
        for ($c = 2; $c -le $maxCol; $c++) { $widths[$c] = 160 }
        $heights = @{}
        foreach ($rk in $sheet.Rows.Keys) {
            $lines = 1
            $row = $sheet.Rows[$rk]
            foreach ($k in $row.V.Keys) {
                $n = Get-WrappedLines $row.V[$k] ($widths[(Get-ColumnIndex $k)] - 6)
                if ($n -gt $lines) { $lines = $n }
            }
            if ($lines -gt 1) { $heights[[int]$rk] = 4 + 18 * $lines }
        }
        # 画像は、それのある行の文字の下に、列の幅に収まる大きさで縦に並べる（その分、行を高くする）
        $shapes = New-Object System.Collections.Generic.List[object]
        $bottoms = @{}
        foreach ($d in $sheet.Drawing) {
            $r = $d.Anchor.R1; $c = $d.Anchor.C1
            if (-not $widths.ContainsKey($c)) { $widths[$c] = 160 }
            $w = $d.Anchor.W; $h = $d.Anchor.H
            if ($w -le 0 -or $h -le 0) { $w = $d.Width; $h = $d.Height }
            if ($w -le 0 -or $h -le 0) { $w = 100; $h = 60 }
            $fit = [math]::Min(1.0, ($widths[$c] - 12) / $w)
            $textHeight = 20
            if ($heights.ContainsKey($r)) { $textHeight = $heights[$r] }
            if (-not $bottoms.ContainsKey($r)) { $bottoms[$r] = @{ Text = $textHeight; Cols = @{} } }
            $y = $bottoms[$r].Text
            if ($bottoms[$r].Cols.ContainsKey($c)) { $y = $bottoms[$r].Cols[$c] }
            $height = [int][math]::Max(14.0, [math]::Round($h * $fit))
            $shapes.Add([pscustomobject]@{ Name = $d.Name; Kind = 'pic'; Text = ''; R1 = $r; C1 = $c; OX = 5; OY = $y + 2; W = [int][math]::Round($w * $fit); H = $height; Img = $d.Hash; Media = $d.Media; Children = @() })
            $bottoms[$r].Cols[$c] = $y + $height + 6
        }
        foreach ($r in $bottoms.Keys) { $heights[$r] = [int]($bottoms[$r].Cols.Values | Measure-Object -Maximum).Maximum }
        $layout[$name] = [pscustomobject]@{ Default = 64; Widths = $widths; Merges = @(); RowDefault = 20; Heights = $heights; Shapes = $shapes; Wrap = $true }
    }
    return $layout
}

function Get-WrappedLines {
    #     12px の文字で Width ピクセルに折り返したときの行数の見積もり（全角は 12.5、半角は 7 ピクセル）
    param([string] $Text, [int] $Width)
    $lines = 0
    foreach ($part in ([string]$Text -split "`n")) {
        $px = 0.0
        foreach ($ch in $part.ToCharArray()) { if ([int]$ch -lt 0x2E80) { $px += 7 } else { $px += 12.5 } }
        $lines += [math]::Max(1, [int][math]::Ceiling($px / [math]::Max(1, $Width)))
    }
    return $lines
}

# ---------------------------------------------------------------- 書式の読み取り（-CompareFormat。付けないときは取り消し線だけ）


$script:FormatSep = [string][char]0x1F
$script:FormatOrder = @('太字', '斜体', '下線', '取り消し線', '文字色', '塗りつぶし', '部分書式')
if (-not $CompareFormat) { $script:FormatOrder = @('取り消し線', '部分書式') }   # 比べる書式。部分書式も、取り消し線の部分だけ（Format-FontText）
# 色の名前（Get-ColorText）と塗りつぶし（Get-FillText）は ExcelTools.psm1

function Set-FontAttribute {
    #     フォントの子要素（b / i / u / strike / color）1 つを、書式の辞書に反映する
    param([hashtable] $Format, [string] $Name, [string] $Val, [string] $Rgb, [string] $Theme, [string] $Indexed, [string] $Tint, [string] $Auto)

    $on = -not ($Val -eq '0' -or $Val -eq 'false')
    switch ($Name) {
        'b' { if ($on) { $Format['太字'] = 'あり' } }
        'i' { if ($on) { $Format['斜体'] = 'あり' } }
        'strike' { if ($on) { $Format['取り消し線'] = 'あり' } }
        'u' {
            if ($Val -eq 'double' -or $Val -eq 'doubleAccounting') { $Format['下線'] = '二重' }
            elseif ($Val -ne 'none') { $Format['下線'] = 'あり' }
        }
        'color' {
            $c = Get-ColorText -Rgb $Rgb -Theme $Theme -Indexed $Indexed -Tint $Tint -Auto $Auto
            # 自動・黒・テキスト1 は見た目が同じなので、指定なしと同じに扱う
            if ($c -and $c -ne '黒' -and $c -ne 'テキスト1') { $Format['文字色'] = $c }
        }
    }
}

function ConvertTo-FormatKey {
    #     書式の辞書を、比較に使う 1 つの文字列にする（標準の書式は ''）
    param([hashtable] $Format)
    $parts = @()
    foreach ($k in $script:FormatOrder) { if ($Format.ContainsKey($k)) { $parts += ('{0}={1}' -f $k, $Format[$k]) } }
    return ($parts -join $script:FormatSep)
}

function ConvertFrom-FormatKey {
    param([string] $Key)
    $f = @{}
    if (-not $Key) { return $f }
    foreach ($part in $Key.Split($script:FormatSep)) {
        $i = $part.IndexOf('=')
        $f[$part.Substring(0, $i)] = $part.Substring($i + 1)
    }
    return $f
}

function Format-FontText {
    #     文字の書式を「太字・赤」の形にする（部分書式の表示用）
    param([hashtable] $Format)
    $parts = @()
    foreach ($k in @('太字', '斜体', '下線', '取り消し線')) {
        if (-not $Format.ContainsKey($k) -or $script:FormatOrder -notcontains $k) { continue }
        if ($k -eq '下線' -and $Format[$k] -eq '二重') { $parts += '二重下線' } else { $parts += $k }
    }
    if ($Format.ContainsKey('文字色') -and $script:FormatOrder -contains '文字色') { $parts += $Format['文字色'] }
    return ($parts -join '・')
}

function Format-FormatText {
    #     セルの書式を「太字、文字色 赤、塗りつぶし 黄」の形にする（標準なら「標準」）
    param([hashtable] $Format)
    $parts = @()
    foreach ($k in $script:FormatOrder) {
        if (-not $Format.ContainsKey($k)) { continue }
        switch ($k) {
            '下線' { if ($Format[$k] -eq '二重') { $parts += '二重下線' } else { $parts += '下線' } }
            { @('太字', '斜体', '取り消し線') -contains $_ } { $parts += $k }
            default { $parts += ('{0} {1}' -f $k, $Format[$k]) }
        }
    }
    if ($parts.Count -eq 0) { return '標準' }
    return ($parts -join '、')
}

function Get-FormatValueText {
    #     書式の 1 項目の値を表示用にする（指定なしは「なし」、文字色だけ「自動」）
    param([string] $Name, [string] $Value)
    if ($Value) { return $Value }
    if ($Name -eq '文字色') { return '自動' }
    return 'なし'
}

function Read-StyleFormats {
    #     styles.xml の cellXfs を読み、スタイル番号ごとの書式のキー（ConvertTo-FormatKey）を返す
    param($Package, [string] $PartName)

    $result = New-Object System.Collections.Generic.List[string]
    if (-not $PartName) { return , $result }
    $doc = Read-PartXml -Package $Package -PartName $PartName
    if ($null -eq $doc) { return , $result }

    $fonts = New-Object System.Collections.Generic.List[object]
    foreach ($font in $doc.SelectNodes("//*[local-name()='fonts']/*[local-name()='font']")) {
        $f = @{}
        foreach ($ch in $font.ChildNodes) {
            if ($ch.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
            Set-FontAttribute $f $ch.LocalName $ch.GetAttribute('val') $ch.GetAttribute('rgb') $ch.GetAttribute('theme') $ch.GetAttribute('indexed') $ch.GetAttribute('tint') $ch.GetAttribute('auto')
        }
        $fonts.Add($f)
    }
    $fills = New-Object System.Collections.Generic.List[string]
    foreach ($fill in $doc.SelectNodes("//*[local-name()='fills']/*[local-name()='fill']")) { $fills.Add((Get-FillText $fill)) }
    foreach ($xf in $doc.SelectNodes("//*[local-name()='cellXfs']/*[local-name()='xf']")) {
        $fontId = 0; $fillId = 0
        [void][int]::TryParse($xf.GetAttribute('fontId'), [ref]$fontId)
        [void][int]::TryParse($xf.GetAttribute('fillId'), [ref]$fillId)
        $f = @{}
        if ($fontId -lt $fonts.Count) { foreach ($k in $fonts[$fontId].Keys) { $f[$k] = $fonts[$fontId][$k] } }
        if ($fillId -lt $fills.Count -and $fills[$fillId]) { $f['塗りつぶし'] = $fills[$fillId] }
        $result.Add((ConvertTo-FormatKey $f))
    }
    return , $result
}

function Read-RunFormats {
    #     XmlReader が <si> / <is> の開始位置にあるとき、文字列の一部だけに付いた書式を「「正式名称」赤 / …」の形で返す（無ければ ''）。
    #     書式が同じ隣どうしの部分はつなげる。終了時、リーダーは終了タグの上にある
    param([System.Xml.XmlReader] $Reader)

    if ($Reader.IsEmptyElement) { return '' }
    $depth = $Reader.Depth
    $runs = New-Object System.Collections.Generic.List[object]   # @(書式の表示, 文字列)
    $fmt = $null; $text = $null
    $inRun = $false; $inPr = $false; $inPhonetic = $false
    $advance = $true
    while ($true) {
        if ($advance -and -not $Reader.Read()) { break }
        $advance = $true
        if ($Reader.NodeType -eq [System.Xml.XmlNodeType]::Element) {
            $name = $Reader.LocalName
            if ($name -eq 'r') {
                if ($Reader.IsEmptyElement) { continue }
                $inRun = $true; $fmt = @{}; $text = New-Object System.Text.StringBuilder
            }
            elseif ($name -eq 'rPr') { $inPr = -not $Reader.IsEmptyElement }
            elseif ($name -eq 'rPh') { $inPhonetic = -not $Reader.IsEmptyElement }
            elseif ($name -eq 't') {
                $t = $Reader.ReadElementContentAsString()
                $advance = $false
                if ($inRun -and -not $inPhonetic) { [void]$text.Append($t) }
            }
            elseif ($inPr) {
                Set-FontAttribute $fmt $name $Reader.GetAttribute('val') $Reader.GetAttribute('rgb') $Reader.GetAttribute('theme') $Reader.GetAttribute('indexed') $Reader.GetAttribute('tint') $Reader.GetAttribute('auto')
            }
        }
        elseif ($Reader.NodeType -eq [System.Xml.XmlNodeType]::EndElement) {
            if ($Reader.Depth -eq $depth) { break }
            $name = $Reader.LocalName
            if ($name -eq 'rPr') { $inPr = $false }
            elseif ($name -eq 'rPh') { $inPhonetic = $false }
            elseif ($name -eq 'r' -and $inRun) {
                $inRun = $false
                $desc = Format-FontText $fmt
                if ($runs.Count -gt 0 -and $runs[$runs.Count - 1][0] -ceq $desc) { $runs[$runs.Count - 1][1] += $text.ToString() }
                else { $runs.Add(@($desc, $text.ToString())) }
            }
        }
    }
    $parts = @()
    foreach ($r in $runs) { if ($r[0]) { $parts += ('「{0}」{1}' -f (Get-Short $r[1] 20), $r[0]) } }
    return ($parts -join ' / ')
}

function Read-SharedRunFormats {
    #     共有文字列テーブルの文字列ごとに、部分書式（Read-RunFormats）を返す
    param($Package, [string] $PartName)

    $result = New-Object System.Collections.Generic.List[string]
    if (-not $PartName) { return , $result }
    $reader = New-PartXmlReader -Package $Package -PartName $PartName
    if ($null -eq $reader) { return , $result }
    try {
        while ($reader.Read()) {
            if ($reader.NodeType -eq [System.Xml.XmlNodeType]::Element -and $reader.LocalName -eq 'si') { $result.Add((Read-RunFormats $reader)) }
        }
    }
    finally { $reader.Dispose() }
    return , $result
}

function Read-SheetFormats {
    #     ワークシートのセルの書式を読む。返り値: 行番号の文字列 → (列 → 書式のキー)。標準の書式のセルは含めない
    param($Package, [string] $PartName, $Styles, $SharedRuns)

    $result = @{}
    $reader = New-PartXmlReader -Package $Package -PartName $PartName
    if ($null -eq $reader) { return $result }
    $sep = $script:FormatSep
    $idx = 0
    $save = {
        $key = ''
        if ($style -lt $Styles.Count) { $key = $Styles[$style] }
        if ($runs) {
            if ($key) { $key += $sep }
            $key += '部分書式=' + $runs
        }
        if ($key) {
            $m = [regex]::Match($ref, '^([A-Z]+)(\d+)$')
            if ($m.Success) {
                $r = $m.Groups[2].Value
                if (-not $result.ContainsKey($r)) { $result[$r] = @{} }
                $result[$r][$m.Groups[1].Value] = $key
            }
        }
    }
    try {
        $row = 0; $col = 0
        $lastRef = $null
        $advance = $true
        $inCell = $false
        $ref = $null; $type = $null; $style = 0; $runs = ''
        while ($true) {
            if ($advance -and -not $reader.Read()) { break }
            $advance = $true

            $nodeType = $reader.NodeType
            if ($nodeType -eq [System.Xml.XmlNodeType]::Element) {
                $name = $reader.LocalName
                if ($name -eq 'c') {
                    $ref = $reader.GetAttribute('r')
                    if ($ref) { $lastRef = $ref }
                    else {
                        # r 属性を省略するツールで作られたファイル向けに位置を数える
                        if ($lastRef) { $col = Get-ColumnIndex $lastRef; $lastRef = $null }
                        $col++
                        $ref = (ConvertTo-ColumnName $col) + $row
                    }
                    $type = $reader.GetAttribute('t')
                    $s = $reader.GetAttribute('s')
                    $style = 0
                    if ($s) { [void][int]::TryParse($s, [ref]$style) }
                    $runs = ''
                    if ($reader.IsEmptyElement) { . $save; continue }
                    $inCell = $true
                }
                elseif ($name -eq 'row') {
                    $r = $reader.GetAttribute('r')
                    if ($r) { $row = [int]$r } else { $row++ }
                    $col = 0; $lastRef = $null
                }
                elseif ($inCell -and $name -eq 'v' -and $type -eq 's') {
                    $v = $reader.ReadElementContentAsString()
                    $advance = $false
                    if ([int]::TryParse($v, [ref]$idx) -and $idx -ge 0 -and $idx -lt $SharedRuns.Count) { $runs = $SharedRuns[$idx] }
                }
                elseif ($inCell -and $name -eq 'is') { $runs = Read-RunFormats $reader }
            }
            elseif ($nodeType -eq [System.Xml.XmlNodeType]::EndElement -and $inCell -and $reader.LocalName -eq 'c') {
                $inCell = $false
                . $save
            }
        }
    }
    finally { $reader.Dispose() }
    return $result
}

function Read-BookFormat {
    #     xlsx / xlsm の各シートのセルの書式を読む。返り値: シート名 → Read-SheetFormats の結果。
    #     .xls / .xlsb など OpenXML でないブックは $null
    param([string] $FilePath)

    if (@('.xlsx', '.xlsm') -notcontains [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()) { return $null }
    $pkg = Open-ZipPackage -FilePath $FilePath
    try {
        $wbPart = 'xl/workbook.xml'
        foreach ($rel in (Get-PartRelationships -Package $pkg -PartName '')) {
            if ($rel.Kind -eq 'officeDocument') { $wbPart = $rel.Target; break }
        }
        $wbDoc = Read-PartXml -Package $pkg -PartName $wbPart
        if ($null -eq $wbDoc) { return $null }
        $relById = @{}
        $sstPart = $null; $stylesPart = $null
        foreach ($rel in (Get-PartRelationships -Package $pkg -PartName $wbPart)) {
            $relById[$rel.Id] = $rel
            if ($rel.Kind -eq 'sharedStrings') { $sstPart = $rel.Target }
            elseif ($rel.Kind -eq 'styles') { $stylesPart = $rel.Target }
        }
        # 取り消し線だけを比べるときは、取り消し線のあるパーツだけを読む（書式を使っていないブックで遅くならないように）
        $needed = { param([string] $Part) $CompareFormat -or (Test-PartText $pkg $Part 'strike') }
        $styles = New-Object System.Collections.Generic.List[string]
        $sharedRuns = New-Object System.Collections.Generic.List[string]
        if (& $needed $stylesPart) { $styles = Read-StyleFormats -Package $pkg -PartName $stylesPart }
        if (& $needed $sstPart) { $sharedRuns = Read-SharedRunFormats -Package $pkg -PartName $sstPart }
        $used = $CompareFormat -or @($styles | Where-Object { $_ }).Count -gt 0 -or @($sharedRuns | Where-Object { $_ }).Count -gt 0

        $result = @{}
        foreach ($sheet in $wbDoc.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
            $rel = $relById[(Get-RelationshipIdAttribute $sheet)]
            if ($null -eq $rel -or ($rel.Kind -ne 'worksheet' -and $rel.Kind -notmatch 'macrosheet')) { continue }
            if (-not $used -and -not (& $needed $rel.Target)) { continue }
            $result[$sheet.GetAttribute('name')] = Read-SheetFormats -Package $pkg -PartName $rel.Target -Styles $styles -SharedRuns $sharedRuns
        }
        return $result
    }
    finally { $pkg.Zip.Dispose() }
}

# 数式の中のセル参照（A1・$A$1・A:A・1:1）。ExcelTools.psm1 の Move-FormulaReference と同じ書き方（文字列・シート名・テーブルの列名は飛ばす）
$script:FormulaRefPattern = New-Object System.Text.RegularExpressions.Regex(
    '"(?:[^"]|"")*"|''(?:[^'']|'''')*''|\[[^\]]*\]|(?<![A-Za-z0-9_.$])(?:(\$?)([A-Z]{1,3})(\$?)([0-9]{1,7})|(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})|(\$?)([0-9]{1,7}):(\$?)([0-9]{1,7}))(?![A-Za-z0-9_.(!])')

function Get-RelativeFormula {
    #     数式を、セルの位置によらない形にする。相対参照の行をセルの行（Row）からの隔たり（R[-1] など）で表し、Col（列番号）を指定すれば列も（C[-2] など）。
    #     行の挿入でずれただけの =B3*C3（3 行目）と =B4*C4（4 行目）は同じ形になる（行・列の挿入でセルと一緒にずれた数式は、Move-FormulaReference でずらした数式と同じ）。
    #     Move-FormulaReference は数式ごとに時間がかかるので、行の多いシートでも速いよう、参照を 1 つずつ読み替える
    param([string] $Formula, [int] $Row, [int] $Col = 0)
    $ms = $script:FormulaRefPattern.Matches($Formula)
    if ($ms.Count -eq 0) { return $Formula }
    $sb = New-Object System.Text.StringBuilder
    $last = 0
    foreach ($m in $ms) {
        $g = $m.Groups
        if ($g[2].Success) { $parts = @(@('C', $g[1].Value, $g[2].Value), @('R', $g[3].Value, $g[4].Value)); $sep = '' }
        elseif ($g[6].Success) { $parts = @(@('C', $g[5].Value, $g[6].Value), @('C', $g[7].Value, $g[8].Value)); $sep = ':' }
        elseif ($g[10].Success) { $parts = @(@('R', $g[9].Value, $g[10].Value), @('R', $g[11].Value, $g[12].Value)); $sep = ':' }
        else { continue }   # 文字列・シート名・テーブルの列名
        [void]$sb.Append($Formula, $last, $m.Index - $last)
        for ($k = 0; $k -lt 2; $k++) {
            $p = $parts[$k]
            if ($k -gt 0) { [void]$sb.Append($sep) }
            if ($p[1]) { [void]$sb.Append('$').Append($p[2]) }   # 絶対参照はそのまま
            elseif ($p[0] -eq 'R') { [void]$sb.Append('R[').Append([int]$p[2] - $Row).Append(']') }
            elseif ($Col -gt 0) { [void]$sb.Append('C[').Append((Get-ColumnIndex $p[2]) - $Col).Append(']') }
            else { [void]$sb.Append($p[2]) }
        }
        $last = $m.Index + $m.Length
    }
    [void]$sb.Append($Formula, $last, $Formula.Length - $last)
    return $sb.ToString()
}

function Get-RowCells {
    #     行のセルを列の順に並べ、列ごとの内容（値と、行の位置によらない形にした数式）にする（行の対応付けに使う）。
    #     返り値: Cols（列番号。小さい順）、Cells（Cols の列ごとの内容）、Signature（行の内容を 1 つにした文字列。同じ内容の行は同じ文字列になる）
    param($Row, [int] $Number)
    $names = @{}
    foreach ($data in $Row.V, $Row.F) {
        foreach ($c in $data.Keys) {
            $i = $columnNumbers[$c]
            if ($null -eq $i) { $i = Get-ColumnIndex $c; $columnNumbers[$c] = $i }
            $names[$i] = $c
        }
    }
    $cols = [int[]]@($names.Keys)
    [Array]::Sort($cols)
    $cells = New-Object string[] $cols.Length
    $parts = New-Object string[] $cols.Length
    for ($k = 0; $k -lt $cols.Length; $k++) {
        $c = $names[$cols[$k]]
        $f = $Row.F[$c]
        if ($null -ne $f) { $f = Get-RelativeFormula $f $Number }
        $cells[$k] = [string]$Row.V[$c] + [char]0x1F + $f
        $parts[$k] = $c + "`t" + $cells[$k]
    }
    return [pscustomobject]@{ Cols = $cols; Cells = $cells; Signature = ($parts -join "`n") }
}

function Get-RowSignature {
    #     行の内容を 1 つの文字列にする（同じ内容の行は同じ文字列になる。Get-RowCells）
    param($Row, [int] $Number)
    return (Get-RowCells $Row $Number).Signature
}

# ---------------------------------------------------------------- 行の対応付け


function Get-RowMapping {
    #     旧と新の行を対応付ける。返り値は Pairs（旧行, 新行）、Removed（旧だけの行）、Added（新だけの行）。
    #     1) 先頭と末尾の同じ行を対応付け  2) 残りを LCS（同じ内容の行の最長共通部分列）で対応付け
    #     3) 間に残った行は、似ている行どうしを、順序を保って「変更された行」として対応付ける（Find-SimilarRows）
    #     行の内容は、数式を行の位置によらない形にして比べる（行の挿入で =B3*C3 が =B4*C4 になった行も同じ内容）
    param([string[]] $OldRows, [string[]] $NewRows, $OldBook, $NewBook)

    $pairs = New-Object System.Collections.Generic.List[object]
    $removed = New-Object System.Collections.Generic.List[string]
    $added = New-Object System.Collections.Generic.List[string]

    if ($NoRowAlign) {
        # 行番号どうしで比べる
        $all = @{}
        foreach ($r in $OldRows) { $all[$r] = $true }
        foreach ($r in $NewRows) { $all[$r] = $true }
        foreach ($r in $all.Keys) {
            $inOld = $OldBook.Rows.ContainsKey($r); $inNew = $NewBook.Rows.ContainsKey($r)
            if ($inOld -and $inNew) { $pairs.Add(@($r, $r)) } elseif ($inOld) { $removed.Add($r) } else { $added.Add($r) }
        }
        return [pscustomobject]@{ Pairs = $pairs; Removed = $removed; Added = $added }
    }

    # 行の内容を番号にする（同じ内容の行は同じ番号。文字は序数で比べ、見えない文字や大文字・小文字の違いも区別する）
    $oldCells = @(for ($i = 0; $i -lt $OldRows.Count; $i++) { Get-RowCells $OldBook.Rows[$OldRows[$i]] ([int]$OldRows[$i]) })
    $newCells = @(for ($j = 0; $j -lt $NewRows.Count; $j++) { Get-RowCells $NewBook.Rows[$NewRows[$j]] ([int]$NewRows[$j]) })
    $n = $oldCells.Count; $m = $newCells.Count
    $ids = New-Object 'System.Collections.Generic.Dictionary[string,int]'
    $a = New-Object int[] $n
    $b = New-Object int[] $m
    for ($i = 0; $i -lt $n; $i++) { $s = $oldCells[$i].Signature; if (-not $ids.ContainsKey($s)) { $ids.Add($s, $ids.Count) }; $a[$i] = $ids[$s] }
    for ($j = 0; $j -lt $m; $j++) { $s = $newCells[$j].Signature; if (-not $ids.ContainsKey($s)) { $ids.Add($s, $ids.Count) }; $b[$j] = $ids[$s] }

    $head = 0
    while ($head -lt $n -and $head -lt $m -and $a[$head] -eq $b[$head]) { $pairs.Add(@($OldRows[$head], $NewRows[$head])); $head++ }
    $tail = 0
    while ($tail -lt ($n - $head) -and $tail -lt ($m - $head) -and $a[$n - 1 - $tail] -eq $b[$m - 1 - $tail]) { $tail++ }

    $oi = $head; $oEnd = $n - $tail
    $ni = $head; $nEnd = $m - $tail
    $matches = New-Object System.Collections.Generic.List[object]
    $on = $oEnd - $oi; $nn = $nEnd - $ni
    if ($on -gt 0 -and $nn -gt 0) {
        if ($on * $nn -le $maxAlignCells) {
            # LCS の表を作り、後ろからたどって一致する行を拾う
            $dp = New-Object 'int[,]' ($on + 1), ($nn + 1)
            for ($i = $on - 1; $i -ge 0; $i--) {
                for ($j = $nn - 1; $j -ge 0; $j--) {
                    if ($a[$oi + $i] -eq $b[$ni + $j]) { $dp[$i, $j] = $dp[($i + 1), ($j + 1)] + 1 }
                    elseif ($dp[($i + 1), $j] -ge $dp[$i, ($j + 1)]) { $dp[$i, $j] = $dp[($i + 1), $j] }
                    else { $dp[$i, $j] = $dp[$i, ($j + 1)] }
                }
            }
            $i = 0; $j = 0
            while ($i -lt $on -and $j -lt $nn) {
                if ($a[$oi + $i] -eq $b[$ni + $j]) { $matches.Add(@(($oi + $i), ($ni + $j))); $i++; $j++ }
                elseif ($dp[($i + 1), $j] -ge $dp[$i, ($j + 1)]) { $i++ }
                else { $j++ }
            }
        }
        else {
            # 行数が多いときは patience diff: 旧と新のどちらでも 1 回しか出てこない行を目印にし、
            # 順序が保たれる最長の組（最長増加部分列）を一致とする
            $countA = New-Object int[] $ids.Count; $countB = New-Object int[] $ids.Count; $posB = New-Object int[] $ids.Count
            for ($i = $oi; $i -lt $oEnd; $i++) { $countA[$a[$i]]++ }
            for ($j = $ni; $j -lt $nEnd; $j++) { $countB[$b[$j]]++; $posB[$b[$j]] = $j }
            $cand = New-Object System.Collections.Generic.List[object]
            for ($i = $oi; $i -lt $oEnd; $i++) {
                if ($countA[$a[$i]] -eq 1 -and $countB[$a[$i]] -eq 1) { $cand.Add(@($i, $posB[$a[$i]])) }
            }
            # 最長増加部分列（新側の位置が増えていく最長の並び）
            $tails = New-Object System.Collections.Generic.List[int]
            $prev = New-Object int[] $cand.Count
            for ($k = 0; $k -lt $cand.Count; $k++) {
                $lo = 0; $hi = $tails.Count
                while ($lo -lt $hi) { $mid = [int][math]::Floor(($lo + $hi) / 2); if ($cand[$tails[$mid]][1] -lt $cand[$k][1]) { $lo = $mid + 1 } else { $hi = $mid } }
                if ($lo -gt 0) { $prev[$k] = $tails[$lo - 1] } else { $prev[$k] = -1 }
                if ($lo -eq $tails.Count) { $tails.Add($k) } else { $tails[$lo] = $k }
            }
            $chain = New-Object System.Collections.Generic.List[object]
            if ($tails.Count -gt 0) { $k = $tails[$tails.Count - 1]; while ($k -ge 0) { $chain.Insert(0, $cand[$k]); $k = $prev[$k] } }
            foreach ($c in $chain) { $matches.Add($c) }
            Write-Verbose ("行数が多いため patience diff で対応付けました（{0} 行 × {1} 行、目印 {2} 行）" -f $on, $nn, $chain.Count)
        }
    }
    # 番兵として末尾を一致扱いにし、一致と一致の間（ギャップ）を処理する
    $matches.Add(@($oEnd, $nEnd))

    $po = $oi; $pn = $ni
    foreach ($mt in $matches) {
        if ($mt[0] -gt $po -or $mt[1] -gt $pn) {
            $gapOld = @(for ($x = $po; $x -lt $mt[0]; $x++) { $oldCells[$x] })
            $gapNew = @(for ($y = $pn; $y -lt $mt[1]; $y++) { $newCells[$y] })
            $found = Find-SimilarRows $gapOld $gapNew
            foreach ($p in $found.Pairs) { $pairs.Add(@($OldRows[$po + $p[0]], $NewRows[$pn + $p[1]])) }
            foreach ($x in $found.Removed) { $removed.Add($OldRows[$po + $x]) }
            foreach ($y in $found.Added) { $added.Add($NewRows[$pn + $y]) }
        }
        if ($mt[0] -lt $oEnd) { $pairs.Add(@($OldRows[$mt[0]], $NewRows[$mt[1]])) }
        $po = $mt[0] + 1; $pn = $mt[1] + 1
    }
    for ($t = 0; $t -lt $tail; $t++) { $pairs.Add(@($OldRows[$oEnd + $t], $NewRows[$nEnd + $t])) }

    return [pscustomobject]@{ Pairs = $pairs; Removed = $removed; Added = $added }
}

function Find-SimilarRows {
    #     一致した行の間に残った旧の行（Old）と新の行（New）を、似ている行どうしの組にする（Get-RowMapping の 3）。
    #     似ている度合い（同じ列で同じ内容なら 1 点、同じ列に何か入っているだけなら 0.5 点を足し、どちらかに入っている列の数で割る）が
    #     0.5 以上の組だけを使い、（似ている度合い - 0.49）の合計が最大になる、順序を保った組を求める（Get-ColumnMapping と同じ考え方）。
    #     先に出会った似た行と組にしないので、行を削除して No を振り直した表でも、すぐ下の似た行と取り違えない。
    #     比べるのは、旧の i 番目と新の j 番目のずれ（j - i）が、0 から行数の差までの前後 $pairWindow 行の組だけ（大きな表でも遅くならないように）。
    #     その組の数が $maxPairCells を超えるときは、目印の組（Find-RowAnchors）で区切った範囲ごとに比べ、目印も無ければ、
    #     行数の比で引いた斜めの線の前後 $pairWindow 行の組だけを比べる。
    #     Old・New: Get-RowCells の結果。返り値: Pairs（Old と New の位置の組）、Removed（組にならなかった Old の位置）、Added（同じく New の位置）
    param($Old, $New)

    $Old = @($Old); $New = @($New)
    $ga = $Old.Count; $gb = $New.Count
    $pairs = New-Object System.Collections.Generic.List[object]
    $removed = New-Object System.Collections.Generic.List[int]
    $added = New-Object System.Collections.Generic.List[int]
    if ($ga -gt 0 -and $gb -gt 0) {
        # 列ごとの内容を番号 + 1 にする（0 は空）。旧の行は列の位置と番号の並び、新の行は列の位置 → 番号の表
        $colAt = @{}
        $ids = New-Object 'System.Collections.Generic.Dictionary[string,int]'
        foreach ($r in ($Old + $New)) { foreach ($c in $r.Cols) { if (-not $colAt.ContainsKey($c)) { $colAt[$c] = $colAt.Count } } }
        $oCols = New-Object 'object[]' $ga; $oIds = New-Object 'object[]' $ga
        for ($i = 0; $i -lt $ga; $i++) {
            $r = $Old[$i]
            $cs = New-Object int[] $r.Cols.Length; $vs = New-Object int[] $r.Cols.Length
            for ($t = 0; $t -lt $cs.Length; $t++) {
                $s = $r.Cells[$t]
                if (-not $ids.ContainsKey($s)) { $ids.Add($s, $ids.Count + 1) }
                $cs[$t] = $colAt[$r.Cols[$t]]; $vs[$t] = $ids[$s]
            }
            $oCols[$i] = $cs; $oIds[$i] = $vs
        }
        $nVals = New-Object 'object[]' $gb; $nCount = New-Object int[] $gb
        for ($j = 0; $j -lt $gb; $j++) {
            $r = $New[$j]
            $vs = New-Object int[] $colAt.Count
            for ($t = 0; $t -lt $r.Cols.Length; $t++) {
                $s = $r.Cells[$t]
                if (-not $ids.ContainsKey($s)) { $ids.Add($s, $ids.Count + 1) }
                $vs[$colAt[$r.Cols[$t]]] = $ids[$s]
            }
            $nVals[$j] = $vs; $nCount[$j] = $r.Cols.Length
        }

        # 比べる組の範囲（旧の i 番目について、新の Lo[i] 番目から Hi[i] 番目まで）
        $diff = $gb - $ga
        $lo = New-Object int[] ($ga + 1); $hi = New-Object int[] ($ga + 1)
        $cells = 0
        for ($i = 0; $i -le $ga; $i++) {
            $lo[$i] = [math]::Max(0, $i + [math]::Min(0, $diff) - $pairWindow)
            $hi[$i] = [math]::Min($gb, $i + [math]::Max(0, $diff) + $pairWindow)
            $cells += $hi[$i] - $lo[$i] + 1
        }
        if ($cells -gt $maxPairCells) {
            $anchors = Find-RowAnchors $oCols $oIds $nVals $nCount $ids.Count
            if ($anchors.Count -gt 0) {
                $anchors.Add(@($ga, $gb))   # 番兵
                $po = 0; $pn = 0
                foreach ($an in $anchors) {
                    if ($an[0] -gt $po -or $an[1] -gt $pn) {
                        $subOld = @(); if ($an[0] -gt $po) { $subOld = @($Old[$po..($an[0] - 1)]) }
                        $subNew = @(); if ($an[1] -gt $pn) { $subNew = @($New[$pn..($an[1] - 1)]) }
                        $sub = Find-SimilarRows $subOld $subNew
                        foreach ($p in $sub.Pairs) { $pairs.Add(@(($po + $p[0]), ($pn + $p[1]))) }
                        foreach ($x in $sub.Removed) { $removed.Add($po + $x) }
                        foreach ($y in $sub.Added) { $added.Add($pn + $y) }
                    }
                    if ($an[0] -lt $ga) { $pairs.Add(@($an[0], $an[1])) }
                    $po = $an[0] + 1; $pn = $an[1] + 1
                }
                return [pscustomobject]@{ Pairs = $pairs; Removed = $removed; Added = $added }
            }
            $cells = 0
            for ($i = 0; $i -le $ga; $i++) {
                $lo[$i] = [math]::Max(0, [int][math]::Floor($i * $gb / $ga) - $pairWindow)
                $hi[$i] = [math]::Min($gb, [int][math]::Ceiling(($i + 1) * $gb / $ga) + $pairWindow)
                $cells += $hi[$i] - $lo[$i] + 1
            }
            Write-Verbose ("行数が多いため、似ている行は行数の比の位置の前後 {0} 行から探します（{1} 行 × {2} 行）" -f $pairWindow, $ga, $gb)
        }

        # 後ろから、(i, j) から先の最大の合計（Score）と、そこでの選択（Step。1: 旧の行を削除、2: 新の行を追加、3: 組にする）を求める。
        # 旧か新の行が尽きたところは 0 点（残りはすべて削除・追加）
        $at = New-Object int[] ($ga + 1)
        $total = 0
        for ($i = 0; $i -le $ga; $i++) { $at[$i] = $total - $lo[$i]; $total += $hi[$i] - $lo[$i] + 1 }
        $score = New-Object double[] $total
        $step = New-Object byte[] $total
        for ($i = $ga - 1; $i -ge 0; $i--) {
            $j0 = $lo[$i]; $j1 = $hi[$i]; $a0 = $at[$i]
            $k0 = $lo[$i + 1]; $k1 = $hi[$i + 1]; $a1 = $at[$i + 1]
            $ca = $oCols[$i]; $va = $oIds[$i]; $na = $ca.Length
            for ($j = [math]::Min($j1, $gb - 1); $j -ge $j0; $j--) {
                $best = -1.0e9; $choice = 0
                if ($j -ge $k0 -and $j -le $k1) { $best = $score[$a1 + $j]; $choice = 1 }
                if ($j -lt $j1) { $v = $score[$a0 + $j + 1]; if ($v -gt $best) { $best = $v; $choice = 2 } }
                if ($j + 1 -ge $k0 -and $j + 1 -le $k1) {
                    $vb = $nVals[$j]; $both = 0; $same = 0
                    for ($t = 0; $t -lt $na; $t++) { $x = $vb[$ca[$t]]; if ($x -ne 0) { $both++; if ($x -eq $va[$t]) { $same++ } } }
                    $sim = ($same + $both) / (2.0 * ($na + $nCount[$j] - $both))
                    if ($sim -ge 0.5) { $v = $score[$a1 + $j + 1] + $sim - 0.49; if ($v -ge $best) { $best = $v; $choice = 3 } }
                }
                $score[$a0 + $j] = $best; $step[$a0 + $j] = $choice
            }
        }
        $i = 0; $j = 0
        while ($i -lt $ga -and $j -lt $gb) {
            $choice = $step[$at[$i] + $j]
            if ($choice -eq 3) { $pairs.Add(@($i, $j)); $i++; $j++ }
            elseif ($choice -eq 1) { $removed.Add($i); $i++ }
            elseif ($choice -eq 2) { $added.Add($j); $j++ }
            else { break }
        }
    }
    else { $i = 0; $j = 0 }
    for (; $i -lt $ga; $i++) { $removed.Add($i) }
    for (; $j -lt $gb; $j++) { $added.Add($j) }
    return [pscustomobject]@{ Pairs = $pairs; Removed = $removed; Added = $added }
}

function Find-RowAnchors {
    #     大きな範囲を区切る目印の組を探す（Find-SimilarRows）。同じ列で同じ内容のセルが、旧の範囲にも新の範囲にも 1 回しか出てこなければ、
    #     その旧の行と新の行を組の候補にし、旧の行ごとに、そのようなセルがいちばん多い新の行（似ている度合いが 0.5 以上のもの）を選ぶ。
    #     候補のうち、順序が保たれる最長の並び（Get-LisIndexes）を目印とする（No を振り直した大きな表に、まとめて行を挿入したときなど）。
    #     OldCols・OldIds: 旧の行の列の位置と内容の番号、NewVals: 新の行の列の位置 → 内容の番号、NewCount: 新の行のセルの数、IdCount: 内容の番号の数。
    #     返り値: 目印の組（旧・新の位置。旧の順）の一覧
    param($OldCols, $OldIds, $NewVals, $NewCount, [int] $IdCount)
    $width = [long]$IdCount + 1
    $oldSeen = @{}; $newSeen = @{}; $newAt = @{}
    for ($i = 0; $i -lt $OldCols.Count; $i++) {
        $ca = $OldCols[$i]; $va = $OldIds[$i]
        for ($t = 0; $t -lt $ca.Length; $t++) { $k = $ca[$t] * $width + $va[$t]; $oldSeen[$k] = 1 + [int]$oldSeen[$k] }
    }
    for ($j = 0; $j -lt $NewVals.Count; $j++) {
        $vb = $NewVals[$j]
        for ($c = 0; $c -lt $vb.Length; $c++) { if ($vb[$c] -ne 0) { $k = $c * $width + $vb[$c]; $newSeen[$k] = 1 + [int]$newSeen[$k]; $newAt[$k] = $j } }
    }
    $cand = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $OldCols.Count; $i++) {
        $ca = $OldCols[$i]; $va = $OldIds[$i]
        $votes = @{}
        for ($t = 0; $t -lt $ca.Length; $t++) {
            $k = $ca[$t] * $width + $va[$t]
            if ($oldSeen[$k] -eq 1 -and $newSeen[$k] -eq 1) { $votes[$newAt[$k]] = 1 + [int]$votes[$newAt[$k]] }
        }
        # いちばん多い新の行（同じ数の行が複数あれば選ばない）
        $best = -1; $most = 0; $tie = $false
        foreach ($j in $votes.Keys) {
            if ($votes[$j] -gt $most) { $best = $j; $most = $votes[$j]; $tie = $false }
            elseif ($votes[$j] -eq $most) { $tie = $true }
        }
        if ($best -lt 0 -or $tie) { continue }
        $vb = $NewVals[$best]; $both = 0; $same = 0
        for ($t = 0; $t -lt $ca.Length; $t++) { $x = $vb[$ca[$t]]; if ($x -ne 0) { $both++; if ($x -eq $va[$t]) { $same++ } } }
        if (($same + $both) / (2.0 * ($ca.Length + $NewCount[$best] - $both)) -ge 0.5) { $cand.Add(@($i, $best)) }
    }
    $lis = Get-LisIndexes ([int[]]@($cand | ForEach-Object { $_[1] }))
    $anchors = New-Object System.Collections.Generic.List[object]
    for ($k = 0; $k -lt $cand.Count; $k++) { if ($lis.ContainsKey($k)) { $anchors.Add($cand[$k]) } }
    return , $anchors
}

function Find-SimilarMoves {
    #     削除と追加に残った行（Removed・Added。同じ内容の行の移動を除いたあと）から、移動した行の組を探す（Compare-Sheet）。
    #     似ている行どうしの対応付け（Find-SimilarRows）は順序を保つので、ほかの行を追い越して移動した行は組にならない。
    #     移動と同時に No などの番号を振り直したり、セルを 1 つ変えたりした行は、同じ内容の行でもないので、削除と追加になってしまう。
    #     そこで、次のどちらも満たす行どうしを移動とする。
    #       1) 同じ列に同じ語（項目名・項目 ID など。Test-HistoryTerm）があり、その語がその列に、旧・新のシートのどちらでも 1 回しか出てこない。
    #          そのような語でつながる相手が、互いに 1 つだけ（番号だけの行や、「○」「テキスト」などありふれた値だけが同じ行は組にしない）
    #       2) 振り直した番号のセルを除いて、違うセルが無いか、1 つだけ。1 つだけのときは、同じセルが 2 つ以上あり、
    #          違うセルが行を見分ける語（その列に旧・新のどちらでも 1 回しか出てこない語。項目名など）どうしでない（変えたのが項目名なら別の行とみなす）
    #     振り直した番号のセルは、対応付けた行（Pairs）で整数が別の整数に変わった列の、旧・新とも整数で、上か下の行と 1 違いのセル。
    #     返り値: Pairs（旧行, 新行）、Numbers（組にした行の、振り直した番号のセル。@(列, 新行)。列は OldView・NewView の列番地）
    param($OldView, $NewView, $Removed, $Added, $Pairs)

    $moves = New-Object System.Collections.Generic.List[object]
    $numbers = New-Object System.Collections.Generic.List[object]
    $result = [pscustomobject]@{ Pairs = $moves; Numbers = $numbers }
    $Removed = @($Removed); $Added = @($Added)
    if ($Removed.Count -eq 0 -or $Added.Count -eq 0) { return $result }

    # 行ごとの「列と語」（文字は序数で比べる）と、削除と追加に残った行のどちらにもあるもの
    $oldKeys = @{}; $newKeys = @{}
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    $inOld = New-Object 'System.Collections.Generic.HashSet[string]'
    $shared = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($r in $Removed) {
        $v = $OldView.Rows[$r].V; $list = New-Object System.Collections.Generic.List[string]
        foreach ($c in $v.Keys) { if (Test-HistoryTerm $v[$c]) { $k = $c + "`t" + $v[$c]; $list.Add($k); [void]$inOld.Add($k); [void]$seen.Add($k) } }
        $oldKeys[$r] = $list
    }
    foreach ($t in $Added) {
        $v = $NewView.Rows[$t].V; $list = New-Object System.Collections.Generic.List[string]
        foreach ($c in $v.Keys) { if (Test-HistoryTerm $v[$c]) { $k = $c + "`t" + $v[$c]; $list.Add($k); [void]$seen.Add($k); if ($inOld.Contains($k)) { [void]$shared.Add($k) } } }
        $newKeys[$t] = $list
    }
    if ($shared.Count -eq 0) { return $result }

    # その「列と語」が、旧・新のシートのそれぞれで何回出てくるか。両方で 1 回だけの語は、その語のある行どうしをつなぐ
    $countIn = {
        param($Sheet)
        $n = New-Object 'System.Collections.Generic.Dictionary[string,int]'
        foreach ($row in $Sheet.Rows.Values) {
            foreach ($c in $row.V.Keys) {
                $k = $c + "`t" + $row.V[$c]
                if ($seen.Contains($k)) { if ($n.ContainsKey($k)) { $n[$k] = $n[$k] + 1 } else { $n.Add($k, 1) } }
            }
        }
        return , $n
    }
    $oldCount = & $countIn $OldView; $newCount = & $countIn $NewView
    # 行を見分ける語か（その列に 1 回しか出てこない語）
    $isLabel = { param($Count, [string] $Col, [string] $Text) (Test-HistoryTerm $Text) -and $Count.ContainsKey($Col + "`t" + $Text) -and $Count[$Col + "`t" + $Text] -eq 1 }
    $oldAt = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    $newAt = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    foreach ($r in $Removed) { foreach ($k in $oldKeys[$r]) { if ($shared.Contains($k) -and $oldCount[$k] -eq 1 -and $newCount[$k] -eq 1) { $oldAt[$k] = $r } } }
    foreach ($t in $Added) { foreach ($k in $newKeys[$t]) { if ($shared.Contains($k) -and $oldCount[$k] -eq 1 -and $newCount[$k] -eq 1) { $newAt[$k] = $t } } }
    # 語でつながる相手（語によって違う相手につながる行は、相手を決めない）
    $partner = {
        param($Keys, $At)
        $to = $null
        foreach ($k in $Keys) {
            if (-not $At.ContainsKey($k)) { continue }
            if ($null -eq $to) { $to = $At[$k] } elseif ($to -ne $At[$k]) { return $null }
        }
        return $to
    }
    $cand = New-Object System.Collections.Generic.List[object]
    foreach ($r in $Removed) {
        $t = & $partner $oldKeys[$r] $newAt
        if ($null -ne $t -and (& $partner $newKeys[$t] $oldAt) -eq $r) { $cand.Add(@($r, $t)) }
    }
    if ($cand.Count -eq 0) { return $result }

    # 振り直した番号の列: 組の候補で旧・新とも整数で違う列のうち、対応付けた行でも整数が別の整数に変わった列
    $numPattern = '^-?[0-9]{1,18}$'
    $check = @{}
    foreach ($p in $cand) {
        $a = $OldView.Rows[$p[0]].V; $b = $NewView.Rows[$p[1]].V
        foreach ($c in $a.Keys) { if ([string]$a[$c] -match $numPattern -and [string]$b[$c] -match $numPattern -and $a[$c] -ne $b[$c]) { $check[$c] = $true } }
    }
    $numCols = @{}
    if ($check.Count -gt 0) {
        foreach ($p in $Pairs) {
            $a = $OldView.Rows[$p[0]].V; $b = $NewView.Rows[$p[1]].V
            foreach ($c in $check.Keys) { if ([string]$a[$c] -match $numPattern -and [string]$b[$c] -match $numPattern -and $a[$c] -ne $b[$c]) { $numCols[$c] = $true } }
            if ($numCols.Count -eq $check.Count) { break }
        }
    }
    # 番号のセルか（整数で、上か下の行の同じ列が 1 違いの整数）
    $isNumber = {
        param($Sheet, [string] $Row, [string] $Col)
        $x = [string]$Sheet.Rows[$Row].V[$Col]
        if ($x -notmatch $numPattern) { return $false }
        foreach ($d in @(-1, 1)) {
            $near = $Sheet.Rows[[string]([int]$Row + $d)]
            if ($near -and [string]$near.V[$Col] -match $numPattern -and [long]$near.V[$Col] -eq [long]$x + $d) { return $true }
        }
        return $false
    }

    # 振り直した番号のセルを除いて、違うセルが無いか、1 つだけ（同じセルが 2 つ以上で、項目名などを変えたのではない）の組を移動とする
    foreach ($p in $cand) {
        $r = $p[0]; $t = $p[1]
        $o = $OldView.Rows[$r]; $n = $NewView.Rows[$t]
        $cols = @{}
        foreach ($c in @($o.V.Keys) + @($o.F.Keys) + @($n.V.Keys) + @($n.F.Keys)) { $cols[$c] = $true }
        $same = 0; $diff = 0; $changed = $null
        $nums = New-Object System.Collections.Generic.List[string]
        foreach ($c in $cols.Keys) {
            $of = $o.F[$c]; $nf = $n.F[$c]
            if ($null -ne $of) { $of = Get-RelativeFormula $of ([int]$r) }
            if ($null -ne $nf) { $nf = Get-RelativeFormula $nf ([int]$t) }
            if (-not [string]::Equals($of, $nf, $ordinal)) { $diff++; $changed = $c }
            elseif ([string]::Equals($o.V[$c], $n.V[$c], $ordinal)) { $same++ }
            elseif ($numCols.ContainsKey($c) -and (& $isNumber $OldView $r $c) -and (& $isNumber $NewView $t $c)) { $nums.Add($c) }
            else { $diff++; $changed = $c }
        }
        if ($diff -gt 1 -or ($diff -eq 1 -and $same -lt 2)) { continue }
        if ($diff -eq 1 -and (& $isLabel $oldCount $changed $o.V[$changed]) -and (& $isLabel $newCount $changed $n.V[$changed])) { continue }
        $moves.Add(@($r, $t))
        foreach ($c in $nums) { $numbers.Add(@($c, $t)) }
    }
    return $result
}

# ---------------------------------------------------------------- 差分の出力


$script:Diffs = New-Object System.Collections.Generic.List[object]
$script:IgnoredCounts = @{ '表記' = 0; '版情報' = 0; '設定' = 0 }

function Add-Diff {
    #     DetailText を指定すると、Detail をその文字にする（書式の差分など）。
    #     Shape は図形・画像の差分の、旧・新の名前と画像の中身の要約（OldName・NewName・OldImage・NewImage。差分の画面で使う）
    #     Label は何の設定か（「ヘッダー（左）」や、名前の定義の名前など）。種類（Kind）の代わりに Detail に書き、変更前・変更後の頭にも付ける
    param([string] $Sheet, [string] $NewCell, [string] $OldCell, [string] $Kind, [string] $Change, [string] $OldText, [string] $NewText, [string] $DetailText, [hashtable] $Shape, [string] $Label)

    $cell = $NewCell
    if (-not $cell) { $cell = $OldCell }
    $location = $Sheet
    if ($cell) { $location = '{0}!{1}' -f $Sheet, $cell }
    # シート名を変更した場合、旧の場所は旧のシート名で表す
    $oldSheet = $script:OldSheetName
    if (-not $oldSheet) { $oldSheet = $Sheet }
    $oldLocation = ''
    if ($OldCell -and ($OldCell -ne $NewCell -or $oldSheet -ne $Sheet)) { $oldLocation = '{0}!{1}' -f $oldSheet, $OldCell }

    $what = $Kind
    if ($Label) { $what = $Label }
    switch ($Change) {
        '変更' { $detail = '{0}: {1} → {2}' -f $what, (Get-Short $OldText), (Get-Short $NewText) }
        '追加' { $detail = '{0}を追加: {1}' -f $what, (Get-Short $NewText) }
        '削除' { $detail = '{0}を削除: {1}' -f $what, (Get-Short $OldText) }
        '移動' { $detail = '{0}を移動: {1}' -f $what, (Get-Short $NewText) }
        '名前変更' { $detail = 'シート名を変更: {0} → {1}' -f $OldText, $NewText }
    }
    # 長い文字列の変更は、変わった部分だけを示す（[-削除-]{+追加+}）。ほとんど書き換わっている場合は全体を示す
    $segments = $null
    if ($Change -eq '変更' -and @('値', '数式', 'コメント', '図形', '入力規則', '条件付き書式', 'ヘッダー・フッター', '名前の定義', 'リンク先', 'フィルター') -contains $Kind -and [math]::Max($OldText.Length, $NewText.Length) -gt 20) {
        $td = Get-TextDiff $OldText $NewText
        if ($td.Similarity -ge 0.3) {
            $segments = $td.Segments
            $detail = '{0}: {1}' -f $what, (Format-InlineDiff $segments)
            if ($Label) { $segments = @([pscustomobject]@{ Op = '='; Text = $Label + ': ' }) + @($segments) }
        }
    }
    if ($DetailText) { $detail = $DetailText }
    if ($Label) {
        if ($OldText) { $OldText = $Label + ': ' + $OldText }
        if ($NewText) { $NewText = $Label + ': ' + $NewText }
    }
    # 結合・入力規則の範囲の変更は、旧の範囲が文の中にある
    if ($oldLocation -and $NewCell -and -not ($script:SettingKinds -contains $Kind -and $detail.Contains($OldCell))) { $detail += "（旧 $OldCell）" }

    $d = [pscustomobject]@{
        File        = $script:CurrentFile
        Location    = $location
        Sheet       = $Sheet
        Cell        = $cell
        OldLocation = $oldLocation
        OldSheet    = $oldSheet
        Kind        = $Kind
        Change      = $Change
        Old         = $OldText
        New         = $NewText
        Detail      = $detail
        Path        = $script:CurrentNewPath
        OldPath     = $script:CurrentOldPath
        Segments    = $segments
        NewCell     = $NewCell
        OldCell     = $OldCell
        Tag         = ''
        Shape       = $Shape
        Cells       = $null   # 表の列の追加・削除（1 件にまとめたもの）の、セルごとの差分
    }
    $d.PSObject.TypeNames.Insert(0, 'CompareExcel.Diff')
    $script:Diffs.Add($d)
}

function Get-Short {
    param([string] $Text, [int] $Max = 60)
    if ($null -eq $Text) { return '' }
    if ($Text.Length -gt $Max) { return $Text.Substring(0, $Max) + '…' }
    return $Text
}

# ---------------------------------------------------------------- 文字単位の差分


# 英数字の並びは 1 語、それ以外（日本語など）は 1 文字ずつを単位にする
$script:TokenPattern = New-Object System.Text.RegularExpressions.Regex('[A-Za-z0-9_]+|\s+|[\uD800-\uDBFF][\uDC00-\uDFFF]|[\s\S]')
$maxTextDiffCells = 250000   # 文字単位の差分を LCS で求める「旧の語数 × 新の語数」の上限（超えたら全体の置き換えとみなす）

function Get-TextDiff {
    #     2 つの文字列の違いを、一致（=）・削除（-）・追加（+）の区間の並びで返す。
    #     返り値: Segments（Op と Text を持つオブジェクトの配列）と Similarity（長い方の文字数に対する、一致した文字数の割合）
    param([string] $A, [string] $B)

    $ta = @($script:TokenPattern.Matches($A) | ForEach-Object { $_.Value })
    $tb = @($script:TokenPattern.Matches($B) | ForEach-Object { $_.Value })
    $n = $ta.Count; $m = $tb.Count
    # 語を番号にして比べる（同じ語は同じ番号。序数で比べ、ゼロ幅スペースなどの見えない文字も区別する）
    $ids = New-Object 'System.Collections.Generic.Dictionary[string,int]'
    $ka = New-Object int[] $n
    $kb = New-Object int[] $m
    for ($i = 0; $i -lt $n; $i++) { if (-not $ids.ContainsKey($ta[$i])) { $ids.Add($ta[$i], $ids.Count) }; $ka[$i] = $ids[$ta[$i]] }
    for ($j = 0; $j -lt $m; $j++) { if (-not $ids.ContainsKey($tb[$j])) { $ids.Add($tb[$j], $ids.Count) }; $kb[$j] = $ids[$tb[$j]] }

    # 先頭と末尾の一致を除いた残りを LCS で比べる
    $pre = 0
    while ($pre -lt $n -and $pre -lt $m -and $ka[$pre] -eq $kb[$pre]) { $pre++ }
    $suf = 0
    while ($suf -lt ($n - $pre) -and $suf -lt ($m - $pre) -and $ka[$n - 1 - $suf] -eq $kb[$m - 1 - $suf]) { $suf++ }

    $ops = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $pre; $i++) { $ops.Add(@('=', $ta[$i])) }
    $na = $n - $pre - $suf; $nb = $m - $pre - $suf
    if ($na -gt 0 -and $nb -gt 0 -and $na * $nb -le $maxTextDiffCells) {
        $w = $nb + 1
        $dp = New-Object 'int[]' (($na + 1) * $w)
        for ($i = $na - 1; $i -ge 0; $i--) {
            $x = $ka[$pre + $i]
            for ($j = $nb - 1; $j -ge 0; $j--) {
                if ($x -eq $kb[$pre + $j]) { $dp[$i * $w + $j] = $dp[($i + 1) * $w + $j + 1] + 1 }
                else {
                    $down = $dp[($i + 1) * $w + $j]; $right = $dp[$i * $w + $j + 1]
                    if ($down -ge $right) { $dp[$i * $w + $j] = $down } else { $dp[$i * $w + $j] = $right }
                }
            }
        }
        $i = 0; $j = 0
        while ($i -lt $na -and $j -lt $nb) {
            if ($ka[$pre + $i] -eq $kb[$pre + $j]) { $ops.Add(@('=', $ta[$pre + $i])); $i++; $j++ }
            elseif ($dp[($i + 1) * $w + $j] -ge $dp[$i * $w + $j + 1]) { $ops.Add(@('-', $ta[$pre + $i])); $i++ }
            else { $ops.Add(@('+', $tb[$pre + $j])); $j++ }
        }
        for (; $i -lt $na; $i++) { $ops.Add(@('-', $ta[$pre + $i])) }
        for (; $j -lt $nb; $j++) { $ops.Add(@('+', $tb[$pre + $j])) }
    }
    else {
        for ($i = 0; $i -lt $na; $i++) { $ops.Add(@('-', $ta[$pre + $i])) }
        for ($j = 0; $j -lt $nb; $j++) { $ops.Add(@('+', $tb[$pre + $j])) }
    }
    for ($i = $n - $suf; $i -lt $n; $i++) { $ops.Add(@('=', $ta[$i])) }

    # 同じ種類の続きをつなげる
    $segs = New-Object System.Collections.Generic.List[object]
    foreach ($o in $ops) {
        if ($segs.Count -gt 0 -and $segs[$segs.Count - 1].Op -eq $o[0]) { [void]$segs[$segs.Count - 1].Text.Append($o[1]) }
        else { $segs.Add([pscustomobject]@{ Op = $o[0]; Text = (New-Object System.Text.StringBuilder($o[1])) }) }
    }
    # 変更に挟まれた短い一致（2 文字以下）は変更に含める（細切れの差分は読みにくいため）
    for ($k = 1; $k -lt $segs.Count - 1; $k++) {
        if ($segs[$k].Op -eq '=' -and $segs[$k].Text.Length -le 2 -and $segs[$k - 1].Op -ne '=' -and $segs[$k + 1].Op -ne '=') { $segs[$k].Op = '~' }
    }
    # 一致の間の変更を「削除 → 追加」の順にまとめる
    $result = New-Object System.Collections.Generic.List[object]
    $addSame = {
        param([string] $Text)
        if (-not $Text) { return }
        if ($result.Count -gt 0 -and $result[$result.Count - 1].Op -eq '=') { $result[$result.Count - 1].Text += $Text }
        else { $result.Add([pscustomobject]@{ Op = '='; Text = $Text }) }
    }
    $del = New-Object System.Text.StringBuilder
    $ins = New-Object System.Text.StringBuilder
    $segs.Add([pscustomobject]@{ Op = '='; Text = $null })   # 最後の変更を出力させるための番兵
    foreach ($s in $segs) {
        $t = [string]$s.Text
        switch ($s.Op) {
            '-' { [void]$del.Append($t) }
            '+' { [void]$ins.Append($t) }
            '~' { [void]$del.Append($t); [void]$ins.Append($t) }
            '=' {
                $dt = $del.ToString(); $it = $ins.ToString()
                [void]$del.Clear(); [void]$ins.Clear()
                if ($dt -and $it) {
                    # 削除と追加の先頭・末尾に共通の語があれば一致に戻す（[- -]{+, X +} → {+, X+} ）
                    $da = @($script:TokenPattern.Matches($dt) | ForEach-Object { $_.Value })
                    $ia = @($script:TokenPattern.Matches($it) | ForEach-Object { $_.Value })
                    $p = 0
                    while ($p -lt $da.Count -and $p -lt $ia.Count -and [string]::Equals($da[$p], $ia[$p], $ordinal)) { $p++ }
                    $q = 0
                    while ($q -lt $da.Count - $p -and $q -lt $ia.Count - $p -and [string]::Equals($da[$da.Count - 1 - $q], $ia[$ia.Count - 1 - $q], $ordinal)) { $q++ }
                    if ($p -gt 0 -or $q -gt 0) {
                        & $addSame (Join-Tokens $da 0 $p)
                        $t = (Join-Tokens $da ($da.Count - $q) $q) + $t
                        $dt = Join-Tokens $da $p ($da.Count - $p - $q)
                        $it = Join-Tokens $ia $p ($ia.Count - $p - $q)
                    }
                }
                if ($dt) { $result.Add([pscustomobject]@{ Op = '-'; Text = $dt }) }
                if ($it) { $result.Add([pscustomobject]@{ Op = '+'; Text = $it }) }
                & $addSame $t
            }
        }
    }
    $same = 0
    foreach ($s in $result) { if ($s.Op -eq '=') { $same += $s.Text.Length } }
    $longer = [math]::Max($A.Length, $B.Length)
    $similarity = 1.0
    if ($longer -gt 0) { $similarity = $same / $longer }
    return [pscustomobject]@{ Segments = $result.ToArray(); Similarity = $similarity }
}

function Join-Tokens {
    #     語の配列の Start 番目から Count 個をつなげる（Count が 0 以下なら ''）
    param($Tokens, [int] $Start, [int] $Count)
    if ($Count -le 0) { return '' }
    return (-join $Tokens[$Start..($Start + $Count - 1)])
}

function Format-InlineDiff {
    #     差分の区間の並びを「…受注を[-登録-]{+更新+}する…」の形の 1 行にする。一致した部分は変更の前後の数文字だけ残す
    param($Segments, [int] $Context = 10, [int] $Max = 160)

    $sb = New-Object System.Text.StringBuilder
    $last = $Segments.Count - 1
    for ($k = 0; $k -le $last; $k++) {
        $t = $Segments[$k].Text
        switch ($Segments[$k].Op) {
            '=' {
                if ($k -eq 0) { if ($t.Length -gt $Context) { $t = '…' + $t.Substring($t.Length - $Context) } }
                elseif ($k -eq $last) { if ($t.Length -gt $Context) { $t = $t.Substring(0, $Context) + '…' } }
                elseif ($t.Length -gt 2 * $Context + 1) { $t = $t.Substring(0, $Context) + '…' + $t.Substring($t.Length - $Context) }
                [void]$sb.Append($t)
            }
            '-' { [void]$sb.Append('[-').Append((Get-Short $t 40)).Append('-]') }
            '+' { [void]$sb.Append('{+').Append((Get-Short $t 40)).Append('+}') }
        }
    }
    return (Get-Short $sb.ToString() $Max)
}

function Format-RowContent {
    param($Row)
    $parts = @()
    foreach ($c in ($Row.V.Keys | Sort-Object { (Get-ColumnIndex $_) })) { $parts += ('{0}:{1}' -f $c, $Row.V[$c]) }
    foreach ($c in ($Row.F.Keys | Sort-Object { (Get-ColumnIndex $_) })) { if (-not $Row.V.ContainsKey($c)) { $parts += ('{0}:{1}' -f $c, $Row.F[$c]) } }
    return ($parts -join ' | ')
}

function Get-ColumnProfile {
    #     列ごとの「値の出現回数」（Bag）と、値のあるセルの数（Total）を数える（列の対応付けに使う）。数式は値と区別するため先頭に = を付ける
    param($Sheet)
    $prof = @{}
    foreach ($r in $Sheet.Rows.Values) {
        foreach ($kind in @(@('v', $r.V), @('f', $r.F))) {
            $data = $kind[1]
            foreach ($c in $data.Keys) {
                $p = $prof[$c]
                if ($null -eq $p) { $p = @{ Bag = @{}; Total = 0 }; $prof[$c] = $p }
                $k = $kind[0] + $data[$c]
                $p.Bag[$k] = 1 + $p.Bag[$k]
                $p.Total++
            }
        }
    }
    return $prof
}

function Get-ColumnSimilarity {
    #     2 つの列（Get-ColumnProfile）の似ている度合い（Get-BagSimilarity と同じ値）。Least より小さいことが数だけでわかれば 0
    param($A, $B, [double] $Least = 0)
    $sum = $A.Total + $B.Total
    if ($sum -eq 0) { return 1.0 }
    if ($Least -gt 0 -and [math]::Min($A.Total, $B.Total) / [math]::Max($A.Total, $B.Total) -lt $Least) { return 0.0 }
    $small = $A.Bag; $large = $B.Bag
    if ($small.Count -gt $large.Count) { $small = $B.Bag; $large = $A.Bag }
    $inter = 0
    foreach ($k in $small.Keys) {
        $x = $large[$k]
        if ($null -eq $x) { continue }
        $y = $small[$k]
        if ($x -lt $y) { $inter += $x } else { $inter += $y }
    }
    return $inter / ($sum - $inter)
}

function Get-BagSimilarity {
    #     2 つの「値 → 出現回数」の似ている度合い（重複を数える Jaccard 係数、0〜1）
    param($A, $B)
    $inter = 0; $union = 0
    foreach ($k in $A.Keys) {
        # 変数名は大文字小文字を区別しないため、引数の $A / $B と別の名前にする
        $countA = $A[$k]; $countB = [int]$B[$k]
        $inter += [math]::Min($countA, $countB); $union += [math]::Max($countA, $countB)
    }
    foreach ($k in $B.Keys) { if (-not $A.ContainsKey($k)) { $union += $B[$k] } }
    if ($union -eq 0) { return 1.0 }
    return $inter / $union
}

function Get-ColumnMapping {
    #     列の挿入・削除を見つける。列ごとの値の集まりが似ている列どうしを、順序を保って対応付ける。
    #     同じ列番地どうしの対応より明らかに良い（類似度の合計が 0.5 以上高い）場合だけ採用し、$null なら対応付けなし
    param($OldSheet, $NewSheet)

    $po = Get-ColumnProfile $OldSheet
    $pn = Get-ColumnProfile $NewSheet
    $oc = @($po.Keys | Sort-Object { Get-ColumnIndex $_ })
    $nc = @($pn.Keys | Sort-Object { Get-ColumnIndex $_ })
    if ($oc.Count -eq 0 -or $nc.Count -eq 0) { return $null }

    # 同じ列番地どうしの類似度。列の並びが同じで、どの列もよく似ていれば対応付けは不要
    $identity = 0.0
    $allSimilar = ($oc.Count -eq $nc.Count)
    foreach ($c in $oc) {
        if ($pn.ContainsKey($c)) {
            $sim = Get-ColumnSimilarity $po[$c] $pn[$c]
            $identity += $sim
            if ($sim -lt 0.8) { $allSimilar = $false }
        }
        else { $allSimilar = $false }
    }
    if ($allSimilar) { return $null }

    $n = $oc.Count; $m = $nc.Count
    # 類似度の合計は、列の数（少ない方）より大きくならない。それでも同じ列番地どうしより明らかに良くならなければ、調べなくてよい
    if ([math]::Min($n, $m) -le $identity + 0.5) { return $null }
    $sim = New-Object 'double[,]' $n, $m
    for ($i = 0; $i -lt $n; $i++) { for ($j = 0; $j -lt $m; $j++) { $sim[$i, $j] = Get-ColumnSimilarity $po[$oc[$i]] $pn[$nc[$j]] 0.5 } }
    # 類似度 0.5 以上の組だけを一致とみなし、合計が最大になる順序どおりの対応付けを求める
    $dp = New-Object 'double[,]' ($n + 1), ($m + 1)
    for ($i = $n - 1; $i -ge 0; $i--) {
        for ($j = $m - 1; $j -ge 0; $j--) {
            # Windows PowerShell 5.1 はメソッドの引数の中の 2 次元の添字（$a[$i, $j]）を解釈できないため、いったん変数に入れる
            $down = $dp[($i + 1), $j]; $right = $dp[$i, ($j + 1)]
            $best = [math]::Max($down, $right)
            if ($sim[$i, $j] -ge 0.5) {
                $match = $dp[($i + 1), ($j + 1)] + $sim[$i, $j]
                $best = [math]::Max($best, $match)
            }
            $dp[$i, $j] = $best
        }
    }
    if ($dp[0, 0] -le $identity + 0.5) { return $null }

    $newToOld = @{}
    $i = 0; $j = 0
    while ($i -lt $n -and $j -lt $m) {
        if ($sim[$i, $j] -ge 0.5 -and $dp[$i, $j] -eq $dp[($i + 1), ($j + 1)] + $sim[$i, $j]) { $newToOld[$nc[$j]] = $oc[$i]; $i++; $j++ }
        elseif ($dp[$i, $j] -eq $dp[($i + 1), $j]) { $i++ }
        else { $j++ }
    }
    $identityMap = $true
    foreach ($k in $newToOld.Keys) { if ($k -ne $newToOld[$k]) { $identityMap = $false } }
    if ($identityMap) { return $null }

    $mappedOld = @{}
    foreach ($v in $newToOld.Values) { $mappedOld[$v] = $true }
    return [pscustomobject]@{
        NewToOld    = $newToOld
        AddedCols   = @($nc | Where-Object { -not $newToOld.ContainsKey($_) })
        RemovedCols = @($oc | Where-Object { -not $mappedOld.ContainsKey($_) })
    }
}

function Convert-SheetColumns {
    #     シートの列番地を読み替えた写しを作る。Map に無い列は取り除く
    param($Sheet, $Map)
    $rows = @{}
    foreach ($r in $Sheet.Rows.Keys) {
        $v = @{}; $f = @{}
        foreach ($c in $Sheet.Rows[$r].V.Keys) { if ($Map.ContainsKey($c)) { $v[$Map[$c]] = $Sheet.Rows[$r].V[$c] } }
        foreach ($c in $Sheet.Rows[$r].F.Keys) { if ($Map.ContainsKey($c)) { $f[$Map[$c]] = $Sheet.Rows[$r].F[$c] } }
        if ($v.Count -gt 0 -or $f.Count -gt 0) { $rows[$r] = @{ V = $v; F = $f } }
    }
    return [pscustomobject]@{ Rows = $rows; Comments = $Sheet.Comments; Shapes = $Sheet.Shapes }
}

function Get-TableColumnParts {
    #     表に足した列（消した列）の範囲。旧（From）の空いていたところに、表の見出しの行から下へ続けて値の入った列を探す（消した列は、旧と新を入れ替えて探す）。
    #     Partner は To の行 → From の行（対応の付いた行）、Counts は列 → 新しく値の入ったセルの数。
    #     見出しが前からある列に値を書き足したものと、値が少ない・まばらなものは、列の追加とはみなさない（値を 1 つずつ見せる）。
    #     返り値: @{ Col; First; Last; Rows（値のある行）; Whole（From では、その列がシート全体で空） } の並び
    param($From, $To, [hashtable] $Partner, [hashtable] $Counts)

    $columns = @($Counts.Keys | Where-Object { $Counts[$_] -ge 3 } | Sort-Object { Get-ColumnIndex $_ })
    if ($columns.Count -eq 0) { return }
    # 空の行で区切った、続いている行のまとまり
    $areas = New-Object System.Collections.Generic.List[object]
    $area = $null; $last = -1
    foreach ($r in @($To.Rows.Keys | Sort-Object { [int]$_ })) {
        if ($null -eq $area -or [int]$r -ne $last + 1) { $area = New-Object System.Collections.Generic.List[string]; $areas.Add($area) }
        $area.Add($r); $last = [int]$r
    }
    $has = { param($Row, [string] $Column) $Row.V.ContainsKey($Column) -or $Row.F.ContainsKey($Column) }
    $size = { param($Row) $n = $Row.V.Count; foreach ($c in $Row.F.Keys) { if (-not $Row.V.ContainsKey($c)) { $n++ } }; $n }
    foreach ($column in $columns) {
        $whole = $null
        foreach ($rows in $areas) {
            $filled = New-Object System.Collections.Generic.List[string]
            $above = 0; $heading = 0; $span = 0; $blocked = $false
            foreach ($r in $rows) {
                $other = $null
                if ($Partner.ContainsKey($r)) { $other = $From.Rows[$Partner[$r]] }
                $before = $other -and (& $has $other $column)
                if ($filled.Count -eq 0) {
                    # 足した列の見出しは、上の行（表の題名など）よりも、値の並んだ行にある
                    if ($other -and -not $before -and (& $has $To.Rows[$r] $column)) { $heading = & $size $other; $filled.Add($r); $span = 1; continue }
                    $basis = $other
                    if (-not $basis) { $basis = $To.Rows[$r] }
                    $above = [math]::Max($above, (& $size $basis))
                    continue
                }
                if ($before) { $blocked = $true; break }
                if (-not $other) { continue }   # 一緒に足した行（行の追加として出す）
                $span++
                if (& $has $To.Rows[$r] $column) { $filled.Add($r); $dense = $filled.Count * 2 -ge $span }
            }
            if ($blocked -or $filled.Count -lt 3 -or -not $dense -or $heading -lt 2 -or $above -ge $heading) { continue }
            if ($null -eq $whole) { $whole = @($From.Rows.Values | Where-Object { & $has $_ $column }).Count -eq 0 }
            [pscustomobject]@{ Col = $column; First = [int]$filled[0]; Last = [int]$filled[$filled.Count - 1]; Rows = $filled; Whole = $whole }
        }
    }
}

function Get-KeyRegions {
    #     キー列の見出し（-KeyColumn の文字と一致するセル）を探し、その下の「キー列に値がある行」を表の範囲とする。
    #     返り値: 見出しの文字と出現順ごとの範囲（行の一覧と、行 → キーの値）
    param($Sheet, [string[]] $Keys)

    $regions = New-Object System.Collections.Generic.List[object]
    $rows = @($Sheet.Rows.Keys | Sort-Object { [int]$_ })
    $seenCount = @{}
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $r = $Sheet.Rows[$rows[$i]]
        foreach ($c in ($r.V.Keys | Sort-Object { Get-ColumnIndex $_ })) {
            $text = ([string]$r.V[$c]).Trim()
            if ($Keys -notcontains $text) { continue }
            $seenCount[$text] = 1 + [int]$seenCount[$text]
            $region = [pscustomobject]@{ Name = '{0}#{1}' -f $text, $seenCount[$text]; Rows = New-Object System.Collections.Generic.List[string]; KeyOf = @{}; Duplicate = $false }
            $values = @{}
            # 見出しの次の行から、キー列が空の行（または空行）が出るまで
            for ($k = $i + 1; $k -lt $rows.Count; $k++) {
                if ([int]$rows[$k] -ne [int]$rows[$k - 1] + 1) { break }
                $key = ([string]$Sheet.Rows[$rows[$k]].V[$c]).Trim()
                if (-not $key) { break }
                if ($values.ContainsKey($key)) { $region.Duplicate = $true }
                $values[$key] = $true
                $region.Rows.Add($rows[$k])
                $region.KeyOf[$rows[$k]] = $key
            }
            if ($region.Rows.Count -gt 0) { $regions.Add($region) }
        }
    }
    return $regions
}

function Get-LisIndexes {
    #     数列の最長増加部分列に含まれる要素の位置（0 始まり）を返す
    param([int[]] $Values)
    $tails = New-Object System.Collections.Generic.List[int]
    $prev = New-Object int[] $Values.Count
    for ($k = 0; $k -lt $Values.Count; $k++) {
        $lo = 0; $hi = $tails.Count
        while ($lo -lt $hi) { $mid = [int][math]::Floor(($lo + $hi) / 2); if ($Values[$tails[$mid]] -lt $Values[$k]) { $lo = $mid + 1 } else { $hi = $mid } }
        if ($lo -gt 0) { $prev[$k] = $tails[$lo - 1] } else { $prev[$k] = -1 }
        if ($lo -eq $tails.Count) { $tails.Add($k) } else { $tails[$lo] = $k }
    }
    $result = @{}
    if ($tails.Count -gt 0) { $k = $tails[$tails.Count - 1]; while ($k -ge 0) { $result[$k] = $true; $k = $prev[$k] } }
    return $result
}

function Get-SheetSimilarity {
    #     2 つのシートの中身がどれだけ似ているか（行の内容の集まりの Jaccard 係数）。シート名の変更の判定に使う
    param($A, $B)
    $ba = @{}; $bb = @{}
    foreach ($r in $A.Rows.Keys) { $s = Get-RowSignature $A.Rows[$r] ([int]$r); $ba[$s] = 1 + [int]$ba[$s] }
    foreach ($r in $B.Rows.Keys) { $s = Get-RowSignature $B.Rows[$r] ([int]$r); $bb[$s] = 1 + [int]$bb[$s] }
    if ($ba.Count -eq 0 -and $bb.Count -eq 0) { return 0.0 }
    return Get-BagSimilarity $ba $bb
}

function Test-SameCells {
    #     2 つのシートのセル（値・数式）が、番地も含めてすべて同じか
    param($A, $B)
    if ($A.Rows.Count -ne $B.Rows.Count) { return $false }
    foreach ($r in $A.Rows.Keys) {
        $x = $A.Rows[$r]; $y = $B.Rows[$r]
        if ($null -eq $y -or $x.V.Count -ne $y.V.Count -or $x.F.Count -ne $y.F.Count) { return $false }
        foreach ($c in $x.V.Keys) { if (-not [string]::Equals($x.V[$c], $y.V[$c], $ordinal)) { return $false } }
        foreach ($c in $x.F.Keys) { if (-not [string]::Equals($x.F[$c], $y.F[$c], $ordinal)) { return $false } }
    }
    return $true
}

function Compare-Sheet {
    param([string] $Sheet, $OldSheet, $NewSheet, [string] $OldName)

    $script:OldSheetName = $OldName
    if (-not $script:OldSheetName) { $script:OldSheetName = $Sheet }
    $firstDiff = $script:Diffs.Count

    # ---- 列の挿入・削除: 新の列を旧の列番地に読み替えて比べ、出力は新の列番地に戻す
    $toNew = @{}
    $oldView = $OldSheet; $newView = $NewSheet
    $cm = $null
    # セルがすべて同じシート（版を上げても変えないシートが多い）は、行・列の対応を調べず、同じ番地どうしを対応付ける
    $sameCells = -not $KeyColumn -and (Test-SameCells $OldSheet $NewSheet)
    if (-not $sameCells -and -not $NoColumnAlign -and -not $NoRowAlign) { $cm = Get-ColumnMapping $OldSheet $NewSheet }
    if ($cm) {
        foreach ($k in $cm.NewToOld.Keys) { $toNew[$cm.NewToOld[$k]] = $k }
        $keepOld = @{}
        foreach ($v in $cm.NewToOld.Values) { $keepOld[$v] = $v }
        $newView = Convert-SheetColumns $NewSheet $cm.NewToOld
        $oldView = Convert-SheetColumns $OldSheet $keepOld
        foreach ($c in $cm.AddedCols) {
            $cells = @($NewSheet.Rows.Keys | Where-Object { $NewSheet.Rows[$_].V.ContainsKey($c) -or $NewSheet.Rows[$_].F.ContainsKey($c) } | Sort-Object { [int]$_ })
            $sample = @($cells | Select-Object -First 3 | ForEach-Object { $NewSheet.Rows[$_].V[$c] }) -join ', '
            Add-Diff $Sheet "$c$($cells[0])" $null '列' '追加' $null ("{0} 列（{1} 個: {2}）" -f $c, $cells.Count, $sample)
        }
        foreach ($c in $cm.RemovedCols) {
            $cells = @($OldSheet.Rows.Keys | Where-Object { $OldSheet.Rows[$_].V.ContainsKey($c) -or $OldSheet.Rows[$_].F.ContainsKey($c) } | Sort-Object { [int]$_ })
            $sample = @($cells | Select-Object -First 3 | ForEach-Object { $OldSheet.Rows[$_].V[$c] }) -join ', '
            Add-Diff $Sheet $null "$c$($cells[0])" '列' '削除' ("{0} 列（{1} 個: {2}）" -f $c, $cells.Count, $sample) $null
        }
    }
    $L = { param($c) if ($toNew.ContainsKey($c)) { $toNew[$c] } else { $c } }

    $oldRows = @($oldView.Rows.Keys | Sort-Object { [int]$_ })
    $newRows = @($newView.Rows.Keys | Sort-Object { [int]$_ })

    # ---- キー列のある表は、キーの値で行を対応付ける
    $pairs = New-Object System.Collections.Generic.List[object]
    $added = New-Object System.Collections.Generic.List[string]
    $removed = New-Object System.Collections.Generic.List[string]
    $moved = New-Object System.Collections.Generic.List[object]
    $keyedOld = @{}; $keyedNew = @{}
    if ($KeyColumn -and -not $NoRowAlign) {
        $ro = Get-KeyRegions $oldView $KeyColumn
        $rn = Get-KeyRegions $newView $KeyColumn
        foreach ($regionNew in $rn) {
            $regionOld = @($ro | Where-Object { $_.Name -eq $regionNew.Name })[0]
            if (-not $regionOld) { continue }
            if ($regionOld.Duplicate -or $regionNew.Duplicate) {
                Write-Warning ("{0}: キー列「{1}」の値が重複しているため、この表はキーで対応付けません" -f $Sheet, $regionNew.Name.Split('#')[0])
                continue
            }
            $byKeyOld = @{}
            foreach ($r in $regionOld.Rows) { $byKeyOld[$regionOld.KeyOf[$r]] = $r; $keyedOld[$r] = $true }
            $seq = New-Object System.Collections.Generic.List[object]
            foreach ($r in $regionNew.Rows) {
                $keyedNew[$r] = $true
                $key = $regionNew.KeyOf[$r]
                if ($byKeyOld.ContainsKey($key)) { $seq.Add(@($byKeyOld[$key], $r)); $byKeyOld.Remove($key) }
                else { $added.Add($r) }
            }
            foreach ($k in $byKeyOld.Keys) { $removed.Add($byKeyOld[$k]) }
            # 順番が入れ替わった行（旧の順に並べたとき、新の位置の最長増加部分列に入らない行）
            $ordered = @($seq | Sort-Object { [int]$_[0] })
            $lis = Get-LisIndexes ([int[]]@($ordered | ForEach-Object { [int]$_[1] }))
            for ($k = 0; $k -lt $ordered.Count; $k++) {
                $pairs.Add($ordered[$k])
                if (-not $lis.ContainsKey($k)) { $moved.Add($ordered[$k]) }
            }
        }
    }

    # ---- 残りの行は内容で対応付ける
    $restOld = @($oldRows | Where-Object { -not $keyedOld.ContainsKey($_) })
    $restNew = @($newRows | Where-Object { -not $keyedNew.ContainsKey($_) })
    if ($sameCells) { $map = [pscustomobject]@{ Pairs = @($oldRows | ForEach-Object { , @($_, $_) }); Removed = @(); Added = @() } }
    else { $map = Get-RowMapping -OldRows $restOld -NewRows $restNew -OldBook $oldView -NewBook $newView }
    foreach ($p in $map.Pairs) { $pairs.Add($p) }

    # 削除と追加に同じ内容の行があれば、行の移動とみなす（内容は序数で比べる。大文字・小文字だけが違う行は移動にしない）
    $addedBySig = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    foreach ($r in $map.Added) {
        $sig = Get-RowSignature $newView.Rows[$r] ([int]$r)
        if (-not $addedBySig.ContainsKey($sig)) { $addedBySig[$sig] = New-Object System.Collections.Generic.List[string] }
        $addedBySig[$sig].Add($r)
    }
    $movedNew = @{}
    $restRemoved = New-Object System.Collections.Generic.List[string]
    foreach ($r in $map.Removed) {
        $sig = Get-RowSignature $oldView.Rows[$r] ([int]$r)
        if ($addedBySig.ContainsKey($sig) -and $addedBySig[$sig].Count -gt 0) {
            $to = $addedBySig[$sig][0]; $addedBySig[$sig].RemoveAt(0)
            $moved.Add(@($r, $to)); $movedNew[$to] = $true
            $pairs.Add(@($r, $to))
        }
        else { $restRemoved.Add($r) }
    }
    # 移動と同時に No などの番号を振り直した行や、セルを 1 つ変えた行も、ほかの行と取り違えるおそれがなければ移動とする（Find-SimilarMoves）。
    # その行の振り直した番号のセルは、ほかの行の番号と同じく「連番の振り直し」にする（Merge-Renumbering）
    $movedOld = @{}; $movedNumbers = @{}
    if (-not $NoRowAlign) {
        $sm = Find-SimilarMoves -OldView $oldView -NewView $newView -Removed $restRemoved -Added @($map.Added | Where-Object { -not $movedNew.ContainsKey($_) }) -Pairs $pairs
        foreach ($mv in $sm.Pairs) { $moved.Add($mv); $pairs.Add($mv); $movedOld[$mv[0]] = $true; $movedNew[$mv[1]] = $true }
        foreach ($x in $sm.Numbers) { $movedNumbers[(& $L $x[0]) + $x[1]] = $true }
    }
    foreach ($r in $restRemoved) { if (-not $movedOld.ContainsKey($r)) { $removed.Add($r) } }
    foreach ($r in $map.Added) { if (-not $movedNew.ContainsKey($r)) { $added.Add($r) } }

    # 移動した行は、その行のセルの差分より前に出す（同じ行の差分は、移動・番号・セルの変更の順に並ぶ）。
    # @() で囲む（移動した行が 1 つだけのとき、旧・新の行の組がほどけないように）
    foreach ($mv in @($moved | Sort-Object { [int]$_[1] })) {
        Add-Diff $Sheet "A$($mv[1])" "A$($mv[0])" '行' '移動' (Format-RowContent $oldView.Rows[$mv[0]]) (Format-RowContent $newView.Rows[$mv[1]])
    }

    # ---- 対応付けた行のセルを比べる
    $rowMap = @{}
    $kinds = @(@('V', '値'), @('F', '数式'))
    # 空いていたセルに入れた・空にしたセルは、列ごとに集めておき、表の列の追加・削除にまとめられないものだけを、あとで 1 つずつ出す
    $fills = @{ '追加' = @{}; '削除' = @{} }
    $groupColumns = -not $NoColumnAlign -and -not $NoRowAlign
    $parts = @{ '追加' = @(); '削除' = @() }
    foreach ($p in $pairs) {
        $rowMap[$p[0]] = $p[1]
        if ($sameCells) { continue }
        $o = $oldView.Rows[$p[0]]; $n = $newView.Rows[$p[1]]
        foreach ($kind in $kinds) {
            $ovs = $o[$kind[0]]; $nvs = $n[$kind[0]]
            # 違うセルの列だけを、列の順に並べる。序数で比べる（ゼロ幅スペースなどの見えない文字だけの変更も見落とさない）
            $cols = @(
                foreach ($c in $ovs.Keys) { if (-not [string]::Equals($ovs[$c], $nvs[$c], $ordinal)) { $c } }
                foreach ($c in $nvs.Keys) { if (-not $ovs.ContainsKey($c) -and -not [string]::Equals($null, $nvs[$c], $ordinal)) { $c } })
            if ($cols.Count -gt 1) { $cols = @($cols | Sort-Object { Get-ColumnIndex $_ }) }
            foreach ($c in $cols) {
                $ov = $ovs[$c]; $nv = $nvs[$c]
                $newCell = (& $L $c) + $p[1]; $oldCell = "$c$($p[0])"
                # 行・列の挿入・削除でセルと一緒にずれただけの相対参照の数式（=B3*C3 → =B4*C4）は、変更にしない
                if ($kind[0] -eq 'F' -and $null -ne $ov -and $null -ne $nv -and
                    [string]::Equals((Get-RelativeFormula $ov ([int]$p[0]) (Get-ColumnIndex $c)), (Get-RelativeFormula $nv ([int]$p[1]) (Get-ColumnIndex $newCell)), $ordinal)) { continue }
                if ($null -ne $ov -and $null -ne $nv) { Add-Diff $Sheet $newCell $oldCell $kind[1] '変更' $ov $nv; continue }
                $change = '追加'; $empty = $o
                if ($null -eq $nv) { $change = '削除'; $empty = $n }
                if (-not $groupColumns -or $empty.V.ContainsKey($c) -or $empty.F.ContainsKey($c)) { Add-Diff $Sheet $newCell $oldCell $kind[1] $change $ov $nv; continue }
                if (-not $fills[$change].ContainsKey($c)) { $fills[$change][$c] = New-Object System.Collections.Generic.List[object] }
                $fills[$change][$c].Add([pscustomobject]@{ NewCell = $newCell; OldCell = $oldCell; Kind = $kind[1]; Old = $ov; New = $nv; OldRow = $p[0]; NewRow = $p[1] })
            }
        }
    }
    foreach ($change in @('追加', '削除')) {
        if ($fills[$change].Count -eq 0) { continue }
        $from = $oldView; $to = $newView; $fromAt = 0; $toAt = 1; $rowName = 'NewRow'
        if ($change -eq '削除') { $from = $newView; $to = $oldView; $fromAt = 1; $toAt = 0; $rowName = 'OldRow' }
        $partner = @{}; $counts = @{}
        foreach ($p in $pairs) { $partner[$p[$toAt]] = $p[$fromAt] }
        foreach ($c in $fills[$change].Keys) { $counts[$c] = @($fills[$change][$c] | ForEach-Object { $_.$rowName } | Sort-Object -Unique).Count }
        # 作成者・更新日・版数などの欄に書いたものは、列ではない（1 つずつ出して、版情報に分ける）
        $book = $NewSheet; $cellName = 'NewCell'
        if ($change -eq '削除') { $book = $OldSheet; $cellName = 'OldCell' }
        $parts[$change] = @(Get-TableColumnParts -From $from -To $to -Partner $partner -Counts $counts | Where-Object {
                $x = $_
                @($fills[$change][$x.Col] | Where-Object { $x.Rows.Contains($_.$rowName) -and (Test-BookkeepingCell $book $_.$cellName) }).Count -eq 0
            })
        foreach ($x in $parts[$change]) {
            $inside = @{}
            foreach ($r in $x.Rows) { $inside[$r] = $true }
            $at = $script:Diffs.Count
            foreach ($y in $fills[$change][$x.Col]) { if ($inside.ContainsKey($y.$rowName)) { Add-Diff $Sheet $y.NewCell $y.OldCell $y.Kind $change $y.Old $y.New } }
            $cells = $script:Diffs.GetRange($at, $script:Diffs.Count - $at).ToArray()
            $script:Diffs.RemoveRange($at, $cells.Count)
            $fills[$change][$x.Col] = @($fills[$change][$x.Col] | Where-Object { -not $inside.ContainsKey($_.$rowName) })
            $texts = @($x.Rows | ForEach-Object { $r = $_; $v = $to.Rows[$r].V[$x.Col]; if ($null -eq $v) { $v = $to.Rows[$r].F[$x.Col] }; $v })
            $count = $texts.Count
            if ($count -gt 5) { $texts = $texts[0..2] }
            if ($change -eq '追加') { $x.Col = & $L $x.Col }
            $ref = '{0}{1}:{0}{2}' -f $x.Col, $x.First, $x.Last
            $text = '{0}（{1} 個: {2}）' -f $ref, $count, ($texts -join ', ')
            if ($change -eq '追加') { Add-Diff $Sheet $ref $null '列' '追加' $null $text } else { Add-Diff $Sheet $null $ref '列' '削除' $text $null }
            $script:Diffs[$script:Diffs.Count - 1].Cells = $cells
        }
        foreach ($list in $fills[$change].Values) { foreach ($x in $list) { Add-Diff $Sheet $x.NewCell $x.OldCell $x.Kind $change $x.Old $x.New } }
    }
    foreach ($r in ($added | Sort-Object { [int]$_ })) {
        Add-Diff $Sheet "A$r" $null '行' '追加' $null (Format-RowContent $NewSheet.Rows[$r])
    }
    foreach ($r in ($removed | Sort-Object { [int]$_ })) {
        Add-Diff $Sheet $null "A$r" '行' '削除' (Format-RowContent $OldSheet.Rows[$r]) $null
    }

    # グラフィカルな差分（-OutHtml）の「左右に並べる」で、旧と新の行・列をそろえるのに使う（移動した行は除く）
    if ($OutHtml) {
        $movedPair = @{}
        foreach ($mv in $moved) { $movedPair['{0},{1}' -f $mv[0], $mv[1]] = $true }
        $rowPairs = @($pairs | Where-Object { -not $movedPair.ContainsKey(('{0},{1}' -f $_[0], $_[1])) } | ForEach-Object { , @([int]$_[0], [int]$_[1]) })
        $colPairs = $null
        if ($cm) { $colPairs = @($cm.NewToOld.Keys | ForEach-Object { , @((Get-ColumnIndex $cm.NewToOld[$_]), (Get-ColumnIndex $_)) }) }
        $script:HtmlAlign[$Sheet] = [pscustomobject]@{ Rows = $rowPairs; Cols = $colPairs }
    }

    if ($OldSheet.Formats.Count + $NewSheet.Formats.Count -gt 0) { Compare-SheetFormat -Sheet $Sheet -Pairs $pairs -OldSheet $OldSheet -NewSheet $NewSheet -OldView $oldView -NewView $newView -ColumnMap $cm -ToNew $toNew }

    # ---- コメント: 旧の位置を行・列の対応で新の位置に読み替えて比べる。削除した行・列のコメントは削除とする。
    #      対応の付いた行のコメントから順に読み替え、読み替えた位置が重なったもの（対応の無い行のコメント）は、上書きせずに削除とする
    $goneRows = @{}
    foreach ($r in $removed) { $goneRows[$r] = $true }
    $goneCols = @{}
    if ($cm) { foreach ($c in $cm.RemovedCols) { $goneCols[$c] = $true } }
    $commentCells = @(foreach ($cell in $OldSheet.Comments.Keys) {
            $m = [regex]::Match($cell, '^([A-Z]+)(\d+)$')
            [pscustomobject]@{ Cell = $cell; Col = $m.Groups[1].Value; Row = $m.Groups[2].Value; Unaligned = -not $rowMap.ContainsKey($m.Groups[2].Value); R = [int]$m.Groups[2].Value; C = (Get-ColumnIndex $cell) }
        })
    $oldComments = @{}
    foreach ($x in @($commentCells | Sort-Object Unaligned, R, C)) {
        $at = $null
        if (-not $goneRows.ContainsKey($x.Row) -and -not $goneCols.ContainsKey($x.Col)) {
            $row = $x.Row
            if ($rowMap.ContainsKey($row)) { $row = $rowMap[$row] }
            $at = (& $L $x.Col) + $row
        }
        if (-not $at -or $oldComments.ContainsKey($at)) { Add-Diff $Sheet $null $x.Cell 'コメント' '削除' $OldSheet.Comments[$x.Cell] $null; continue }
        $oldComments[$at] = @($x.Cell, $OldSheet.Comments[$x.Cell])
    }
    foreach ($cell in $NewSheet.Comments.Keys) {
        if ($oldComments.ContainsKey($cell)) {
            if (-not [string]::Equals($oldComments[$cell][1], $NewSheet.Comments[$cell], $ordinal)) { Add-Diff $Sheet $cell $oldComments[$cell][0] 'コメント' '変更' $oldComments[$cell][1] $NewSheet.Comments[$cell] }
            $oldComments.Remove($cell)
        }
        else { Add-Diff $Sheet $cell $null 'コメント' '追加' $null $NewSheet.Comments[$cell] }
    }
    foreach ($k in $oldComments.Keys) { Add-Diff $Sheet $null $oldComments[$k][0] 'コメント' '削除' $oldComments[$k][1] $null }

    # ---- 図形・画像: .xlsx / .xlsm は描画パーツから、位置・大きさと画像の中身も比べる（行・列の対応付けで、セルと一緒に動いただけのものは除く）。
    #      描画パーツを読めないブック（.xls など）は、図形を名前で対応付けて文字を比べる
    if ($null -ne $OldSheet.Drawing -and $null -ne $NewSheet.Drawing) {
        $movedRows = @{}
        foreach ($mv in $moved) { $movedRows['{0},{1}' -f $mv[0], $mv[1]] = $true }
        $drawRows = New-Object System.Collections.Generic.List[object]
        foreach ($p in $pairs) { if (-not $movedRows.ContainsKey(('{0},{1}' -f $p[0], $p[1]))) { $drawRows.Add([pscustomobject]@{ O = [int]$p[0]; N = [int]$p[1] }) } }
        $drawCols = New-Object System.Collections.Generic.List[object]
        if ($cm) { foreach ($k in $cm.NewToOld.Keys) { $drawCols.Add([pscustomobject]@{ O = (Get-ColumnIndex $cm.NewToOld[$k]); N = (Get-ColumnIndex $k) }) } }
        Compare-SheetDrawing -Sheet $Sheet -OldItems $OldSheet.Drawing -NewItems $NewSheet.Drawing -RowPairs $drawRows -ColPairs $drawCols
    }
    else {
        foreach ($name in $NewSheet.Shapes.Keys) {
            $ns = $NewSheet.Shapes[$name]
            if ($OldSheet.Shapes.ContainsKey($name)) {
                $os = $OldSheet.Shapes[$name]
                if (-not [string]::Equals($os.Text, $ns.Text, $ordinal)) { Add-Diff $Sheet $ns.Cell $os.Cell '図形' '変更' $os.Text $ns.Text }
            }
            else { Add-Diff $Sheet $ns.Cell $null '図形' '追加' $null $ns.Text }
        }
        foreach ($name in $OldSheet.Shapes.Keys) {
            if (-not $NewSheet.Shapes.ContainsKey($name)) { Add-Diff $Sheet $null $OldSheet.Shapes[$name].Cell '図形' '削除' $OldSheet.Shapes[$name].Text $null }
        }
    }
    Merge-Renumbering -From $firstDiff -Numbers $movedNumbers
    Sort-SheetDiff -From $firstDiff
    # 設定（結合・入力規則など）の範囲が、行・列の挿入・削除で動いただけかを調べるのに使う（Get-SheetMap）
    $script:SheetAligns[$Sheet] = @{ OldName = $script:OldSheetName; Same = $sameCells; Pairs = $pairs; Moved = $moved; Columns = $cm; Added = $added; Removed = $removed; AddedParts = $parts['追加']; RemovedParts = $parts['削除']; Map = $null }
    $script:OldSheetName = $null
}

function Test-ShiftExplained {
    #     旧の Old 番目（行・列）が新で New 番目になったのが、行・列の挿入・削除でセルと一緒に動いただけか。
    #     Pairs は対応付けた旧と新の番号の組（O・N。O の順）。その番号の組があればその組と、無ければすぐ上・すぐ下（左右）の組と同じだけずれたか。組が無ければ番号が同じか
    param($Pairs, [int] $Old, [int] $New)
    # すぐ上・すぐ下の組を二分探索で探す（大きな表のシートで図形が多くても遅くならないように）
    $below = $null; $above = $null
    $lo = 0; $hi = $Pairs.Count - 1
    while ($lo -le $hi) {
        $mid = [int][math]::Floor(($lo + $hi) / 2)
        $p = $Pairs[$mid]
        if ($p.O -eq $Old) { return ($p.N -eq $New) }
        if ($p.O -lt $Old) { $below = $p; $lo = $mid + 1 } else { $above = $p; $hi = $mid - 1 }
    }
    if (-not $below -and -not $above) { return ($Old -eq $New) }
    foreach ($p in @($below, $above)) { if ($p -and ($p.N - $p.O) -eq ($New - $Old)) { return $true } }
    return $false
}

function Get-DrawingMove {
    #     対応付けた図形・画像の位置・大きさの変化。戻り値: ''（変わらない）・'位置'・'大きさ'。
    #     シートに置いたものはセルの位置（行・列の挿入・削除でセルと一緒に動いただけなら変わらない）、グループの中のものはグループの中での位置で比べる
    param($Old, $New, $Rows, $Cols)
    $tol = 2
    if ($Old.Group -or $New.Group) {
        if ($Old.Group -ne $New.Group -or -not $Old.Box -or -not $New.Box) { return '' }
        $t = 0.005
        if ([math]::Abs($Old.Box.X - $New.Box.X) -gt $t -or [math]::Abs($Old.Box.Y - $New.Box.Y) -gt $t) { return '位置' }
        if ([math]::Abs($Old.Box.W - $New.Box.W) -gt $t -or [math]::Abs($Old.Box.H - $New.Box.H) -gt $t) { return '大きさ' }
        return ''
    }
    $a = $Old.Anchor; $b = $New.Anchor
    if ($a.PSObject.Properties['Flow'] -and $b.PSObject.Properties['Flow']) {
        # Word の画像。縦横の大きさは、差が 2 ピクセルまでなら同じとみなす
        if (-not (Test-FlowPlace $Old $New $Rows)) { return '位置' }
        if ([math]::Abs($a.W - $b.W) -gt $tol -or [math]::Abs($a.H - $b.H) -gt $tol) { return '大きさ' }
        return ''
    }
    if (-not ((Test-ShiftExplained $Rows $a.R1 $b.R1) -and (Test-ShiftExplained $Cols $a.C1 $b.C1) -and [math]::Abs($a.OX - $b.OX) -le $tol -and [math]::Abs($a.OY - $b.OY) -le $tol)) { return '位置' }
    $twoA = $null -ne $a.PSObject.Properties['R2']
    $twoB = $null -ne $b.PSObject.Properties['R2']
    if ($twoA -and $twoB) {
        if (-not ((Test-ShiftExplained $Rows $a.R2 $b.R2) -and (Test-ShiftExplained $Cols $a.C2 $b.C2) -and [math]::Abs($a.EX - $b.EX) -le $tol -and [math]::Abs($a.EY - $b.EY) -le $tol)) { return '大きさ' }
    }
    elseif (-not $twoA -and -not $twoB) {
        if ([math]::Abs($a.W - $b.W) -gt $tol -or [math]::Abs($a.H - $b.H) -gt $tol) { return '大きさ' }
    }
    return ''
}

function Test-FlowPlace {
    #     Word の画像の、文書の流れの中での場所が同じか（前にある段落・表の行と、後ろにある段落・表の行が、対応付けた旧と新で変わらない。
    #     手前に段落を足した・消しただけなら同じ）。Rows は対応付けた旧と新の行の組（O・N。O の順）
    param($Old, $New, $Rows)
    if (($Old.Anchor.C1 -gt 1) -ne ($New.Anchor.C1 -gt 1)) { return $false }
    $lo = 0; $hi = $Rows.Count
    while ($lo -lt $hi) { $mid = [int][math]::Floor(($lo + $hi) / 2); if ($Rows[$mid].O -le $Old.Anchor.R1) { $lo = $mid + 1 } else { $hi = $mid } }
    if ($lo -gt 0 -and $Rows[$lo - 1].N -gt $New.Anchor.R1) { return $false }
    if ($lo -lt $Rows.Count -and $Rows[$lo].N -le $New.Anchor.R1) { return $false }
    return $true
}

function Test-DrawingOverlap {
    #     2 つの図形・画像の場所が重なるか（貼り替えた画像の対応付け用。グループの中のものは、グループの中での位置で）
    param($A, $B)
    if ($A.Group -or $B.Group) {
        if ($A.Group -ne $B.Group -or -not $A.Box -or -not $B.Box) { return $false }
        return ($A.Box.X -lt $B.Box.X + $B.Box.W) -and ($B.Box.X -lt $A.Box.X + $A.Box.W) -and ($A.Box.Y -lt $B.Box.Y + $B.Box.H) -and ($B.Box.Y -lt $A.Box.Y + $A.Box.H)
    }
    $range = { param($x) if ($null -ne $x.PSObject.Properties['R2']) { , @($x.R1, $x.C1, $x.R2, $x.C2) } else { , @($x.R1, $x.C1, $x.R1, $x.C1) } }
    $ra = & $range $A.Anchor
    $rb = & $range $B.Anchor
    return ($ra[0] -le $rb[2]) -and ($rb[0] -le $ra[2]) -and ($ra[1] -le $rb[3]) -and ($rb[1] -le $ra[3])
}

function Get-DrawingLabel {
    #     差分に出す図形・画像の名前（文字のある図形は文字と名前、画像は名前と大きさ。グループの中なら、そのグループも）
    param($Item)
    $label = $Item.Name
    if ($Item.Text) { $label = '{0}（{1}）' -f (Get-Short ($Item.Text -replace '\s*\n\s*', ' ') 30), $Item.Name }
    elseif ($Item.Kind -eq 'pic' -and $Item.Width -gt 0) { $label = '{0}（{1}×{2}）' -f $Item.Name, $Item.Width, $Item.Height }
    if ($Item.Group) { $label += '（グループ「{0}」の中）' -f $Item.Group }
    return $label
}

function Get-DrawingPairs {
    #     旧と新の図形・画像を対応付ける。Keys の順に、同じ値（空は使わない。大文字・小文字は区別する）を返すものどうしを文書の順に組にし、
    #     最後に、残りどうしで Test が真になるものを組にする。戻り値: Pairs（旧・新の組）・Old・New（対応の無いもの）
    param($OldList, $NewList, [scriptblock[]] $Keys, [scriptblock] $Test)
    $usedO = @{}; $usedN = @{}
    $pairs = New-Object System.Collections.Generic.List[object]
    foreach ($key in $Keys) {
        $byKey = [System.Collections.Generic.Dictionary[string, object]]::new()
        for ($j = 0; $j -lt $NewList.Count; $j++) {
            if ($usedN.ContainsKey($j)) { continue }
            $k = [string](& $key $NewList[$j])
            if (-not $k) { continue }
            if (-not $byKey.ContainsKey($k)) { $byKey[$k] = New-Object System.Collections.Generic.Queue[int] }
            $byKey[$k].Enqueue($j)
        }
        for ($i = 0; $i -lt $OldList.Count; $i++) {
            if ($usedO.ContainsKey($i)) { continue }
            $k = [string](& $key $OldList[$i])
            if (-not $k -or -not $byKey.ContainsKey($k) -or $byKey[$k].Count -eq 0) { continue }
            $j = $byKey[$k].Dequeue()
            $pairs.Add(@($OldList[$i], $NewList[$j])); $usedO[$i] = $true; $usedN[$j] = $true
        }
    }
    if ($Test) {
        for ($j = 0; $j -lt $NewList.Count; $j++) {
            if ($usedN.ContainsKey($j)) { continue }
            for ($i = 0; $i -lt $OldList.Count; $i++) {
                if ($usedO.ContainsKey($i)) { continue }
                if (& $Test $OldList[$i] $NewList[$j]) { $pairs.Add(@($OldList[$i], $NewList[$j])); $usedO[$i] = $true; $usedN[$j] = $true; break }
            }
        }
    }
    $restO = @(for ($i = 0; $i -lt $OldList.Count; $i++) { if (-not $usedO.ContainsKey($i)) { $OldList[$i] } })
    $restN = @(for ($j = 0; $j -lt $NewList.Count; $j++) { if (-not $usedN.ContainsKey($j)) { $NewList[$j] } })
    return [pscustomobject]@{ Pairs = $pairs; Old = $restO; New = $restN }
}

function Compare-SheetDrawing {
    #     図形・画像を比べる（.xlsx / .xlsm）。
    #       画像: 名前と中身が同じもの → 中身が同じもの → 名前が同じもの → 重なる場所のもの（残りが 1 つずつならそれ）の順に対応付け、中身・位置・大きさの変化を出す
    #       図形: 名前が同じもの → 文字が同じもの の順に対応付け、文字・位置・大きさの変化と、追加・削除を出す（文字の無い枠や矢印も）
    #     グループごと足した・消したものはグループで 1 件にする。行・列の挿入・削除でセルと一緒に動いただけの違いは移動にしない
    #     （RowPairs・ColPairs: 対応付けた旧と新の行・列の番号の組（O・N））
    param([string] $Sheet, $OldItems, $NewItems, $RowPairs, $ColPairs)
    $rows = @($RowPairs | Sort-Object O)
    $cols = @($ColPairs | Sort-Object O)
    $shapeOf = { param($o, $n) @{ OldName = $(if ($o) { $o.Name } else { $null }); NewName = $(if ($n) { $n.Name } else { $null }); OldImage = $(if ($o) { $o.Hash } else { $null }); NewImage = $(if ($n) { $n.Hash } else { $null }) } }

    # ---- 対応付け（画像と、そのほかの図形に分けて）
    $oldPics = @($OldItems | Where-Object Kind -eq 'pic'); $newPics = @($NewItems | Where-Object Kind -eq 'pic')
    if (@($oldPics + $newPics | Where-Object { $_.Anchor.PSObject.Properties['Flow'] }).Count -gt 0) {
        # Word: 画像の名前は番号だけのことが多いので、場所を先に見る（場所と中身が同じもの → 中身が同じもの → 場所が同じもの）
        $same = Get-DrawingPairs $oldPics $newPics @() { param($o, $n) $o.Hash -eq $n.Hash -and (Test-FlowPlace $o $n $rows) }
        $pics = Get-DrawingPairs @($same.Old) @($same.New) @({ param($x) '{0}|{1}' -f $x.Key, $x.Hash }, { param($x) $x.Hash }) { param($o, $n) Test-FlowPlace $o $n $rows }
        foreach ($p in $same.Pairs) { $pics.Pairs.Add($p) }
    }
    else {
        $pics = Get-DrawingPairs $oldPics $newPics @(
            { param($x) '{0}|{1}' -f $x.Key, $x.Hash },
            { param($x) $x.Hash },
            { param($x) $x.Key }) { param($o, $n) Test-DrawingOverlap $o $n }
    }
    if ($pics.Old.Count -eq 1 -and $pics.New.Count -eq 1 -and $pics.Old[0].Group -eq $pics.New[0].Group) {
        # 残りが 1 つずつなら、貼り替えたものとみなす（画面のスクリーンショットを撮り直して貼ったときなど）
        $pics.Pairs.Add(@($pics.Old[0], $pics.New[0])); $pics.Old = @(); $pics.New = @()
    }
    $shapes = Get-DrawingPairs @($OldItems | Where-Object Kind -ne 'pic') @($NewItems | Where-Object Kind -ne 'pic') @(
        { param($x) '{0}|{1}' -f $x.Key, $x.Kind },
        { param($x) if ($x.Text) { '{0}|{1}|{2}' -f $x.Text, $x.Kind, $x.Group } })

    # グループごと足した・消したものは、中の図形・画像を出さない
    $addedGroups = @($shapes.New | Where-Object { $_.Kind -eq 'grpSp' } | ForEach-Object { $_.Path + '/' })
    $removedGroups = @($shapes.Old | Where-Object { $_.Kind -eq 'grpSp' } | ForEach-Object { $_.Path + '/' })
    $inside = { param($item, $groups) foreach ($g in $groups) { if ($item.Path.StartsWith($g)) { return $true } }; return $false }
    $groupText = {
        param($group, $items)
        $kids = @($items | Where-Object { $_.Path.StartsWith($group.Path + '/') -and $_.Kind -ne 'grpSp' })
        $n = @($kids | Where-Object Kind -eq 'pic').Count
        $parts = @()
        if ($n -gt 0) { $parts += '画像 {0}' -f $n }
        if ($kids.Count - $n -gt 0) { $parts += '図形 {0}' -f ($kids.Count - $n) }
        $texts = @($kids | Where-Object Text | ForEach-Object { $_.Text -replace '\s*\n\s*', ' ' })
        $s = '（グループ「{0}」: {1}）' -f $group.Name, ($parts -join '・')
        if ($texts.Count -gt 0) { $s += ' ' + ($texts -join ' / ') }
        return $s
    }

    # ---- 画像
    foreach ($p in $pics.Pairs) {
        $o = $p[0]; $n = $p[1]
        $move = Get-DrawingMove $o $n $rows $cols
        if ($o.Hash -ne $n.Hash) {
            $what = Get-DrawingLabel $n
            if ($o.Name -ne $n.Name) { $what = '{0} → {1}' -f (Get-DrawingLabel $o), $what }
            if ($move) { $what += '（{0}も変更）' -f $move }
            Add-Diff $Sheet $n.Cell $o.Cell '画像' '変更' (Get-DrawingLabel $o) (Get-DrawingLabel $n) -DetailText ('画像を変更: ' + $what) -Shape (& $shapeOf $o $n)
        }
        elseif ($move) {
            $verb = '画像を移動'
            if ($move -eq '大きさ') { $verb = '画像の大きさを変更' }
            Add-Diff $Sheet $n.Cell $o.Cell '画像' '移動' (Get-DrawingLabel $o) (Get-DrawingLabel $n) -DetailText ('{0}: {1}' -f $verb, (Get-DrawingLabel $n)) -Shape (& $shapeOf $o $n)
        }
    }
    foreach ($n in $pics.New) {
        if (& $inside $n $addedGroups) { continue }
        Add-Diff $Sheet $n.Cell $null '画像' '追加' $null (Get-DrawingLabel $n) -DetailText ('画像を追加: ' + (Get-DrawingLabel $n)) -Shape (& $shapeOf $null $n)
    }
    foreach ($o in $pics.Old) {
        if (& $inside $o $removedGroups) { continue }
        Add-Diff $Sheet $null $o.Cell '画像' '削除' (Get-DrawingLabel $o) $null -DetailText ('画像を削除: ' + (Get-DrawingLabel $o)) -Shape (& $shapeOf $o $null)
    }

    # ---- 図形（文字の変化は、これまでどおり文字で出す）
    foreach ($p in $shapes.Pairs) {
        $o = $p[0]; $n = $p[1]
        if ($o.Kind -ne 'grpSp' -and -not [string]::Equals($o.Text, $n.Text, $ordinal)) { Add-Diff $Sheet $n.Cell $o.Cell '図形' '変更' $o.Text $n.Text -Shape (& $shapeOf $o $n) }
        $move = Get-DrawingMove $o $n $rows $cols
        if ($move) {
            $verb = '図形を移動'
            if ($move -eq '大きさ') { $verb = '図形の大きさを変更' }
            Add-Diff $Sheet $n.Cell $o.Cell '図形' '移動' (Get-DrawingLabel $o) (Get-DrawingLabel $n) -DetailText ('{0}: {1}' -f $verb, (Get-DrawingLabel $n)) -Shape (& $shapeOf $o $n)
        }
    }
    foreach ($n in $shapes.New) {
        if (& $inside $n $addedGroups) { continue }
        $text = $n.Text
        if ($n.Kind -eq 'grpSp') { $text = & $groupText $n $NewItems }
        elseif ($n.Kind -eq 'graphicFrame' -and $text) { $text = '（{0}）{1}' -f $n.Name, $text }
        elseif (-not $text) { $text = '（{0}）' -f (Get-DrawingLabel $n) }
        Add-Diff $Sheet $n.Cell $null '図形' '追加' $null $text -Shape (& $shapeOf $null $n)
    }
    foreach ($o in $shapes.Old) {
        if (& $inside $o $removedGroups) { continue }
        $text = $o.Text
        if ($o.Kind -eq 'grpSp') { $text = & $groupText $o $OldItems }
        elseif ($o.Kind -eq 'graphicFrame' -and $text) { $text = '（{0}）{1}' -f $o.Name, $text }
        elseif (-not $text) { $text = '（{0}）' -f (Get-DrawingLabel $o) }
        Add-Diff $Sheet $null $o.Cell '図形' '削除' $text $null -Shape (& $shapeOf $o $null)
    }
}

function Compare-SheetFormat {
    #     対応付けた行・列のセルの書式を比べる（-CompareFormat。付けないときは取り消し線だけ）。
    #     同じ変更が隣り合うセルは、範囲（A5:F5 など）にまとめて 1 件にする
    param([string] $Sheet, $Pairs, $OldSheet, $NewSheet, $OldView, $NewView, $ColumnMap, [hashtable] $ToNew)

    $found = New-Object System.Collections.Generic.List[object]
    foreach ($p in $Pairs) {
        $oldRow = [string]$p[0]; $newRow = [string]$p[1]
        $of = $OldSheet.Formats[$oldRow]; $nf = $NewSheet.Formats[$newRow]
        if (-not $of -and -not $nf) { continue }
        # 比べる列（旧の列番地 → 新の列番地）。列を対応付けた場合は、対応の付いた列だけ
        $cols = @{}
        if ($of) {
            foreach ($c in $of.Keys) {
                if (-not $ColumnMap) { $cols[$c] = $c }
                elseif ($ToNew.ContainsKey($c)) { $cols[$c] = $ToNew[$c] }
            }
        }
        if ($nf) {
            foreach ($c in $nf.Keys) {
                if (-not $ColumnMap) { $cols[$c] = $c }
                elseif ($ColumnMap.NewToOld.ContainsKey($c)) { $cols[$ColumnMap.NewToOld[$c]] = $c }
            }
        }
        # 取り消し線だけを比べるときは、行の中の文字のあるセルの範囲だけを見る（空のセルの取り消し線は見えないため。間の空のセルは、範囲を分けないように残す）
        $texts = @()
        if (-not $CompareFormat) {
            $oldCells = $OldView.Rows[$oldRow]; $newCells = $NewView.Rows[$newRow]
            $texts = @(foreach ($oc in $cols.Keys) {
                    if (($oldCells -and ($oldCells.V[$oc] -or $oldCells.F[$oc])) -or ($newCells -and ($newCells.V[$cols[$oc]] -or $newCells.F[$cols[$oc]]))) { Get-ColumnIndex $cols[$oc] }
                }) | Sort-Object
            if ($texts.Count -eq 0) { continue }
        }
        foreach ($oc in $cols.Keys) {
            $nc = $cols[$oc]
            if (-not $CompareFormat) { $i = Get-ColumnIndex $nc; if ($i -lt $texts[0] -or $i -gt $texts[$texts.Count - 1]) { continue } }
            $ok = ''; $nk = ''
            if ($of -and $of.ContainsKey($oc)) { $ok = $of[$oc] }
            if ($nf -and $nf.ContainsKey($nc)) { $nk = $nf[$nc] }
            if ([string]::Equals($ok, $nk, $ordinal)) { continue }
            $o = ConvertFrom-FormatKey $ok
            $n = ConvertFrom-FormatKey $nk
            # 文字列そのものが変わったセルの部分書式は比べない（変更は値の差分でわかる）
            if ($o.ContainsKey('部分書式') -or $n.ContainsKey('部分書式')) {
                $ov = $null; $nv = $null
                if ($OldView.Rows.ContainsKey($oldRow)) { $ov = $OldView.Rows[$oldRow].V[$oc] }
                if ($NewView.Rows.ContainsKey($newRow)) { $nv = $NewView.Rows[$newRow].V[$oc] }
                if (-not [string]::Equals($ov, $nv, $ordinal)) { $o.Remove('部分書式'); $n.Remove('部分書式') }
            }
            $changes = @()
            foreach ($k in $script:FormatOrder) {
                if (-not [string]::Equals($o[$k], $n[$k], $ordinal)) { $changes += ('{0} {1} → {2}' -f $k, (Get-FormatValueText $k $o[$k]), (Get-FormatValueText $k $n[$k])) }
            }
            if ($changes.Count -eq 0) { continue }
            $found.Add([pscustomobject]@{
                NewRow = [int]$newRow; NewCol = (Get-ColumnIndex $nc); OldRow = [int]$oldRow; OldCol = (Get-ColumnIndex $oc)
                Old = (Format-FormatText $o); New = (Format-FormatText $n); Detail = '書式: ' + ($changes -join '、')
            })
        }
    }
    if ($found.Count -eq 0) { return }

    $groups = [ordered]@{}
    foreach ($f in $found) {
        $k = $f.Old + $script:FormatSep + $f.New + $script:FormatSep + $f.Detail
        if (-not $groups.Contains($k)) { $groups[$k] = New-Object System.Collections.Generic.List[object] }
        $groups[$k].Add($f)
    }
    foreach ($g in $groups.Values) {
        # 横に並んだセル（旧でも並んでいるもの）をまとめる
        $spans = New-Object System.Collections.Generic.List[object]
        foreach ($f in ($g | Sort-Object NewRow, NewCol)) {
            $last = $null
            if ($spans.Count -gt 0) { $last = $spans[$spans.Count - 1] }
            if ($last -and $last.R1 -eq $f.NewRow -and $last.C1 + 1 -eq $f.NewCol -and $last.OR1 -eq $f.OldRow -and $last.OC1 + 1 -eq $f.OldCol) {
                $last.C1 = $f.NewCol; $last.OC1 = $f.OldCol
            }
            else {
                $spans.Add([pscustomobject]@{ R0 = $f.NewRow; R1 = $f.NewRow; C0 = $f.NewCol; C1 = $f.NewCol; OR0 = $f.OldRow; OR1 = $f.OldRow; OC0 = $f.OldCol; OC1 = $f.OldCol; F = $f })
            }
        }
        # 縦に並んだ、同じ列の範囲をまとめる
        $rects = New-Object System.Collections.Generic.List[object]
        foreach ($s in ($spans | Sort-Object C0, C1, R0)) {
            $last = $null
            if ($rects.Count -gt 0) { $last = $rects[$rects.Count - 1] }
            if ($last -and $last.C0 -eq $s.C0 -and $last.C1 -eq $s.C1 -and $last.OC0 -eq $s.OC0 -and $last.OC1 -eq $s.OC1 -and $last.R1 + 1 -eq $s.R0 -and $last.OR1 + 1 -eq $s.OR0) {
                $last.R1 = $s.R0; $last.OR1 = $s.OR0
            }
            else { $rects.Add($s) }
        }
        foreach ($r in $rects) {
            $newRef = (ConvertTo-ColumnName $r.C0) + $r.R0
            if ($r.C1 -ne $r.C0 -or $r.R1 -ne $r.R0) { $newRef += ':' + (ConvertTo-ColumnName $r.C1) + $r.R1 }
            $oldRef = (ConvertTo-ColumnName $r.OC0) + $r.OR0
            if ($r.OC1 -ne $r.OC0 -or $r.OR1 -ne $r.OR0) { $oldRef += ':' + (ConvertTo-ColumnName $r.OC1) + $r.OR1 }
            Add-Diff $Sheet $newRef $oldRef '書式' '変更' $r.F.Old $r.F.New -DetailText $r.F.Detail
        }
    }
}

function Merge-Renumbering {
    #     行の挿入・削除で No などの連番が振り直されると、番号のセルが 1 つずつ「変更」になってしまう。
    #     同じ列で、新の行が連続し、旧の番号も連続していて、どれも同じだけずれた整数のセルの変更（2 個以上）を 1 件にまとめる。
    #     Numbers（新のセル番地 → $true）は、移動した行の振り直した番号のセル（Find-SimilarMoves）。1 個だけでも「連番の振り直し」にする
    param([int] $From, [hashtable] $Numbers = @{})

    $items = $script:Diffs.GetRange($From, $script:Diffs.Count - $From).ToArray()
    # 番号は半角の数字で 18 桁まで（全角の数字や、long に収まらない桁の多い数字で止まらないように）
    $isNum = { param($d) $d.Kind -eq '値' -and $d.Change -eq '変更' -and $d.Old -match '^-?[0-9]{1,18}$' -and $d.New -match '^-?[0-9]{1,18}$' }
    $runs = New-Object System.Collections.Generic.List[object]
    $byCol = @{}
    for ($i = 0; $i -lt $items.Count; $i++) {
        $d = $items[$i]
        if (-not (& $isNum $d)) { continue }
        $m = [regex]::Match($d.Cell, '^([A-Z]+)(\d+)$')
        $col = $m.Groups[1].Value
        if (-not $byCol.ContainsKey($col)) { $byCol[$col] = New-Object System.Collections.Generic.List[object] }
        $byCol[$col].Add([pscustomobject]@{ Index = $i; Diff = $d; Row = [int]$m.Groups[2].Value; OldNumber = [long]$d.Old; Delta = [long]$d.New - [long]$d.Old; Moved = $Numbers.ContainsKey($d.Cell) })
    }
    foreach ($col in $byCol.Keys) {
        $cur = New-Object System.Collections.Generic.List[object]
        foreach ($x in ($byCol[$col] | Sort-Object Row)) {
            # 行も番号も 1 ずつ増え、ずれ幅が同じあいだを 1 つの連番とみなす（金額などがたまたま同じだけ増えたものはまとめない）
            $prev = if ($cur.Count -gt 0) { $cur[$cur.Count - 1] } else { $null }
            if ($prev -and ($x.Row -ne $prev.Row + 1 -or $x.Delta -ne $prev.Delta -or $x.OldNumber -ne $prev.OldNumber + 1)) {
                if ($cur.Count -ge 2 -or $cur[0].Moved) { $runs.Add($cur) }
                $cur = New-Object System.Collections.Generic.List[object]
            }
            $cur.Add($x)
        }
        if ($cur.Count -ge 2 -or $cur[0].Moved) { $runs.Add($cur) }
    }
    if ($runs.Count -eq 0) { return }

    $drop = @{}        # まとめて消す差分の位置
    $summaryAt = @{}   # まとめた 1 件を置く位置（まとめた中で最初の差分の位置）
    foreach ($run in $runs) {
        $first = $run[0].Diff; $last = $run[$run.Count - 1].Diff
        foreach ($x in $run) { $drop[$x.Index] = $true }
        # 場所は範囲（A20:A26）で表す（移動した行の番号 1 個だけなら、そのセル）。旧の場所は、行がずれている場合だけ
        $range = '{0}:{1}' -f $first.Cell, $last.Cell
        $oldCell = { param($d) if ($d.OldLocation) { $d.OldLocation.Substring($d.OldLocation.LastIndexOf('!') + 1) } else { $d.Cell } }
        $oldRange = '{0}:{1}' -f (& $oldCell $first), (& $oldCell $last)
        $oldText = '{0}～{1}' -f $first.Old, $last.Old; $newText = '{0}～{1}' -f $first.New, $last.New
        if ($run.Count -eq 1) { $range = $first.Cell; $oldRange = & $oldCell $first; $oldText = $first.Old; $newText = $first.New }
        $oldLocation = ''
        if ($oldRange -ne $range -or $first.OldSheet -ne $first.Sheet) { $oldLocation = '{0}!{1}' -f $first.OldSheet, $oldRange }
        $summary = [pscustomobject]@{
            File = $first.File; Location = ('{0}!{1}' -f $first.Sheet, $range); Sheet = $first.Sheet; Cell = $range
            OldLocation = $oldLocation; OldSheet = $first.OldSheet; Kind = '連番'; Change = '変更'
            Old = $oldText; New = $newText
            Detail = '連番の振り直し: {0} → {1}（{2} 個）' -f $oldText, $newText, $run.Count
            Path = $first.Path; OldPath = $first.OldPath; Segments = $null; NewCell = $range; OldCell = $oldRange
            # ほかの差分と同じく分類（Set-DiffTags が付ける。改訂履歴のシートなら版情報）と図形の欄を持つ
            Tag = ''; Shape = $null
        }
        $summary.PSObject.TypeNames.Insert(0, 'CompareExcel.Diff')
        $summaryAt[(@($run | Sort-Object Index)[0].Index)] = $summary
    }
    $kept = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $items.Count; $i++) {
        if ($summaryAt.ContainsKey($i)) { $kept.Add($summaryAt[$i]) }
        elseif (-not $drop.ContainsKey($i)) { $kept.Add($items[$i]) }
    }
    $script:Diffs.RemoveRange($From, $script:Diffs.Count - $From)
    foreach ($d in $kept) { $script:Diffs.Add($d) }
}

# ---------------------------------------------------------------- 設定の比較


$script:SheetAligns = @{}   # いま比べている組の、新のシート名 → 行・列の対応付け（Compare-Sheet）

function Get-SheetMap {
    #     旧のシートの行・列が、新のどこに動いたか。OldName（旧のシート名）、Row・Col（対応の付いた旧と新の番号。@{ Old; New; At }）、
    #     AddedRows・RemovedRows・AddedCols・RemovedCols（足した・消した行と列の番号）、AddedParts・RemovedParts（足した・消した表の列）。設定の違うシートでだけ、1 回だけ作る。対応付けの無いシートは $null
    param([string] $Sheet)
    $a = $script:SheetAligns[$Sheet]
    if (-not $a) { return $null }
    if ($a.Map) { return $a.Map }
    $axis = {
        param($Pairs, [hashtable] $Skip)
        $at = @{}
        $o = New-Object System.Collections.Generic.List[int]; $n = New-Object System.Collections.Generic.List[int]
        foreach ($p in $Pairs) {
            $at[$p[0]] = $p[1]
            if (-not $Skip.ContainsKey($p[0])) { $o.Add($p[0]); $n.Add($p[1]) }
        }
        $oldNumbers = $o.ToArray(); $newNumbers = $n.ToArray()
        [array]::Sort($oldNumbers, $newNumbers)
        @{ Old = $oldNumbers; New = $newNumbers; At = $at }
    }
    $numbers = { param($Items) $h = @{}; foreach ($x in $Items) { $h[$x] = $true }; $h }
    $movedRows = @{}
    foreach ($m in $a.Moved) { $movedRows[[int]$m[0]] = $true }
    $rowPairs = @(); $colPairs = @(); $addedCols = @(); $removedCols = @()
    # セルがすべて同じシートは、行も列も動いていない
    if (-not $a.Same) { $rowPairs = @($a.Pairs | ForEach-Object { , @([int]$_[0], [int]$_[1]) }) }
    if ($a.Columns) {
        $colPairs = @($a.Columns.NewToOld.Keys | ForEach-Object { , @((Get-ColumnIndex $a.Columns.NewToOld[$_]), (Get-ColumnIndex $_)) })
        $addedCols = @($a.Columns.AddedCols | ForEach-Object { Get-ColumnIndex $_ })
        $removedCols = @($a.Columns.RemovedCols | ForEach-Object { Get-ColumnIndex $_ })
    }
    # 表の列（Get-TableColumnParts）。シート全体で空だった列は、列全体を足した（消した）ものとして扱う
    $areas = { param($Items) foreach ($x in $Items) { $p = @{ C = (Get-ColumnIndex $x.Col); R1 = $x.First; R2 = $x.Last }; if ($x.Whole) { $p.R1 = 1; $p.R2 = $maxRow }; $p } }
    $a.Map = @{
        OldName = $a.OldName
        AddedParts = @(& $areas $a.AddedParts); RemovedParts = @(& $areas $a.RemovedParts)
        Row = & $axis $rowPairs $movedRows; Col = & $axis $colPairs @{}
        AddedRows = & $numbers @($a.Added | ForEach-Object { [int]$_ }); RemovedRows = & $numbers @($a.Removed | ForEach-Object { [int]$_ })
        AddedCols = & $numbers $addedCols; RemovedCols = & $numbers $removedCols
        Still = $false   # 行も列も動いていない
    }
    $a.Map.Still = $a.Added.Count + $a.Removed.Count + $addedCols.Count + $removedCols.Count + $a.Map.AddedParts.Count + $a.Map.RemovedParts.Count -eq 0 -and
        @($rowPairs | Where-Object { $_[0] -ne $_[1] }).Count -eq 0 -and @($colPairs | Where-Object { $_[0] -ne $_[1] }).Count -eq 0
    return $a.Map
}

function Get-MovedNumber {
    #     旧の行（列）の番号が、新で何番目になるか。値の無い行は、すぐ上・すぐ下の行と同じだけ動いたとみなす（どちらとも言えなければ両方）
    param($Axis, [int] $Old, [int] $Max)
    if ($Old -ge $Max -or $Axis.Old.Length -eq 0) { return $Old }
    if ($Axis.At.ContainsKey($Old)) { return $Axis.At[$Old] }
    $i = [array]::BinarySearch($Axis.Old, $Old)
    if ($i -lt 0) { $i = -bnot $i }
    $first = $null
    if ($i -gt 0) { $first = $Old + $Axis.New[$i - 1] - $Axis.Old[$i - 1]; $first }
    if ($i -lt $Axis.Old.Length) { $second = $Old + $Axis.New[$i] - $Axis.Old[$i]; if ($second -ne $first) { $second } }
}

function ConvertTo-RangeBox {
    #     「B5:D5」「$A:$B」「3:5」などの範囲を、左の列・上の行・右の列・下の行の番号にする。範囲でなければ $null。
    #     Rows・Cols（足した・消した行と列）・Parts（足した・消した表の列）を渡すと、端のその行・列を除く。すべてその中なら Inside を $true にする
    param([string] $Ref, [hashtable] $Rows, [hashtable] $Cols, [object[]] $Parts)
    $m = [regex]::Match($Ref.Replace('$', ''), '^([A-Za-z]{1,3})?(\d{1,7})?(?::([A-Za-z]{1,3})?(\d{1,7})?)?$')
    if (-not $m.Success -or $m.Length -eq 0) { return $null }
    $c1 = 1; $r1 = 1; $c2 = $maxColumn; $r2 = $maxRow
    if ($m.Groups[1].Success) { $c1 = $c2 = Get-ColumnIndex $m.Groups[1].Value.ToUpperInvariant() }
    if ($m.Groups[2].Success) { $r1 = $r2 = [int]$m.Groups[2].Value }
    if ($m.Groups[3].Success) { $c2 = Get-ColumnIndex $m.Groups[3].Value.ToUpperInvariant() }
    if ($m.Groups[4].Success) { $r2 = [int]$m.Groups[4].Value }
    if ($Rows) {
        while ($r1 -le $r2 -and $Rows.ContainsKey($r1)) { $r1++ }
        while ($r2 -gt $r1 -and $Rows.ContainsKey($r2)) { $r2-- }
        $gone = { param([int] $Column) if ($Cols.ContainsKey($Column)) { return $true }; foreach ($p in $Parts) { if ($p.C -eq $Column -and $r1 -ge $p.R1 -and $r1 -le $p.R2) { return $true } }; $false }
        while ($c1 -le $c2 -and (& $gone $c1)) { $c1++ }
        while ($c2 -gt $c1 -and (& $gone $c2)) { $c2-- }
    }
    return [pscustomobject]@{ C1 = $c1; R1 = $r1; C2 = $c2; R2 = $r2; Inside = ($r1 -gt $r2 -or $c1 -gt $c2) }
}

function Get-MovedKeys {
    #     旧の範囲（消した行・列を除いたもの）が、新で動いた先の候補（「列,行,列,行」）
    param($Box, $Map)
    foreach ($r1 in @(Get-MovedNumber $Map.Row $Box.R1 $maxRow)) { foreach ($r2 in @(Get-MovedNumber $Map.Row $Box.R2 $maxRow)) {
            foreach ($c1 in @(Get-MovedNumber $Map.Col $Box.C1 $maxColumn)) { foreach ($c2 in @(Get-MovedNumber $Map.Col $Box.C2 $maxColumn)) {
                    if ($r1 -le $r2 -and $c1 -le $c2) { '{0},{1},{2},{3}' -f $c1, $r1, $c2, $r2 }
                } }
        } }
}

function Compare-RangeSet {
    #     旧と新の範囲の並びから、行・列の挿入・削除でセルと一緒に動いただけのもの（足した・消した行や列の中のものも）を除いた残り。@{ Old; New }
    param([object[]] $OldItems, [object[]] $NewItems, $Map)
    $empty = @{ Old = @(); New = @() }
    if ($OldItems.Count + $NewItems.Count -eq 0) { return $empty }
    # ほとんどのシートは、範囲が 1 つも変わっていないか、行も列も動いていない。番地を比べるだけで済ませる
    $oldRefs = @{}; $newRefs = @{}
    foreach ($x in $OldItems) { $oldRefs[$x.Ref] = $x }
    foreach ($x in $NewItems) { $newRefs[$x.Ref] = $x }
    $oldRest = @(foreach ($x in $OldItems) { if (-not $newRefs.ContainsKey($x.Ref)) { $x } })
    $newRest = @(foreach ($x in $NewItems) { if (-not $oldRefs.ContainsKey($x.Ref)) { $x } })
    if ($oldRest.Count + $newRest.Count -eq 0) { return $empty }
    if ($Map.Still) { return @{ Old = $oldRest; New = $newRest } }
    $free = @{}
    $insideNew = @{}; $insideOld = @{}   # 足した・消した行や列の中のもの
    foreach ($x in $NewItems) {
        $box = ConvertTo-RangeBox $x.Ref $Map.AddedRows $Map.AddedCols $Map.AddedParts
        if ($box -and $box.Inside) { $insideNew[$x.Ref] = $true; continue }
        $key = $x.Ref
        if ($box) { $key = '{0},{1},{2},{3}' -f $box.C1, $box.R1, $box.C2, $box.R2 }
        if (-not $free.ContainsKey($key)) { $free[$key] = New-Object System.Collections.Generic.List[object] }
        $free[$key].Add($x)
    }
    $used = New-Object 'System.Collections.Generic.HashSet[object]'
    $left = New-Object System.Collections.Generic.List[object]
    foreach ($x in $OldItems) {
        $box = ConvertTo-RangeBox $x.Ref $Map.RemovedRows $Map.RemovedCols $Map.RemovedParts
        if ($box -and $box.Inside) { $insideOld[$x.Ref] = $true; continue }
        $keys = @($x.Ref)
        if ($box) { $keys = @(Get-MovedKeys $box $Map) }
        $hit = $null
        foreach ($k in $keys) { if ($free.ContainsKey($k) -and $free[$k].Count -gt 0) { $hit = $k; break } }
        if ($null -eq $hit) { $left.Add($x); continue }
        [void]$used.Add($free[$hit][0]); $free[$hit].RemoveAt(0)
    }
    # 番地が同じままのもの（行を挿入せずに、値だけを下の行に写したときなど）
    $rest = New-Object System.Collections.Generic.List[object]
    foreach ($k in $free.Keys) { foreach ($x in $free[$k]) { $rest.Add($x) } }
    $byRef = @{}
    foreach ($x in $rest) { $byRef[$x.Ref] = $x }
    $oldRest = @(foreach ($x in $left) { if ($byRef.ContainsKey($x.Ref)) { [void]$used.Add($byRef[$x.Ref]); $byRef.Remove($x.Ref) } elseif (-not $insideNew.ContainsKey($x.Ref)) { $x } })
    $newRest = @(foreach ($x in $NewItems) { if ($byRef.ContainsKey($x.Ref) -and -not $used.Contains($x) -and -not $insideOld.ContainsKey($x.Ref)) { $x } })
    return @{ Old = $oldRest; New = $newRest }
}

# 数式の中の、文字列とセルの範囲（s はシート名、r は範囲）
$settingRange = '(?<r>\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})(?![\w.(!])'
$script:SettingRefRx = New-Object System.Text.RegularExpressions.Regex(
    '"(?:[^"]|"")*"|(?<![\]\w])(?<s>''(?:[^'']|'''')+''!|[^\s''"!\[\](){},;:=<>+\-*/^&%#$@~|`]+!)' + $settingRange + '|(?<![\w.$!])' + $settingRange)

function Test-SameReference {
    #     2 つの数式（名前の定義の参照範囲・入力規則の条件・リンクの場所）が同じか。行・列の挿入・削除とシート名の変更で、参照先と一緒に変わっただけなら同じとみなす。
    #     Sheet はその数式のある（新の）シート
    param([string] $Old, [string] $New, [string] $Sheet)
    if ([string]::Equals($Old, $New, $ordinal)) { return $true }
    $a = $script:SettingRefRx.Matches($Old); $b = $script:SettingRefRx.Matches($New)
    if ($a.Count -eq 0 -or $a.Count -ne $b.Count) { return $false }
    $atA = 0; $atB = 0
    $sheetOf = { param($Match) $s = $Match.Groups['s'].Value; if (-not $s) { return '' }; $s = $s.Substring(0, $s.Length - 1); if ($s.StartsWith("'")) { $s = $s.Substring(1, $s.Length - 2).Replace("''", "'") }; $s }
    for ($i = 0; $i -lt $a.Count; $i++) {
        $x = $a[$i]; $y = $b[$i]
        if (-not [string]::Equals($Old.Substring($atA, $x.Index - $atA), $New.Substring($atB, $y.Index - $atB), $ordinal)) { return $false }
        $atA = $x.Index + $x.Length; $atB = $y.Index + $y.Length
        $ra = $x.Groups['r'].Value; $rb = $y.Groups['r'].Value
        if (-not $ra -or -not $rb) { if ([string]::Equals($x.Value, $y.Value, $ordinal)) { continue }; return $false }
        $sa = & $sheetOf $x; $sb = & $sheetOf $y
        if ((-not $sa) -ne (-not $sb)) { return $false }
        $target = $sb
        if (-not $target) { $target = $Sheet }
        $map = Get-SheetMap $target
        $oldName = $target
        if ($map) { $oldName = $map.OldName }
        if ($sa -and $sa -ne $oldName) { return $false }
        if ($ra -eq $rb) { continue }
        # $ と : の付け方は同じで、範囲が一緒に動いただけか
        if (-not $map -or ($ra -replace '[A-Za-z]+', 'A' -replace '\d+', '1') -ne ($rb -replace '[A-Za-z]+', 'A' -replace '\d+', '1')) { return $false }
        $boxA = ConvertTo-RangeBox $ra $map.RemovedRows $map.RemovedCols $map.RemovedParts; $boxB = ConvertTo-RangeBox $rb $map.AddedRows $map.AddedCols $map.AddedParts
        if (-not $boxA -or -not $boxB) { return $false }
        if ($boxA.Inside -and $boxB.Inside) { continue }
        if ($boxA.Inside -or $boxB.Inside -or @(Get-MovedKeys $boxA $map) -notcontains ('{0},{1},{2},{3}' -f $boxB.C1, $boxB.R1, $boxB.C2, $boxB.R2)) { return $false }
    }
    return [string]::Equals($Old.Substring($atA), $New.Substring($atB), $ordinal)
}

function Get-LinkText {
    #     リンク先の表示（「一覧.xlsx#受注一覧!A1」など。同じ段落に 2 つ以上あれば「 / 」でつなぐ）
    param($Item)
    return @(foreach ($l in $Item.Links) {
            $text = $l.Target
            try { $text = [uri]::UnescapeDataString($l.Target) } catch { Write-Verbose "リンク先の文字を戻せませんでした: $($l.Target)" }
            if ($l.Place) { if ($text) { $text += '#' }; $text += $l.Place }
            $text
        }) -join ' / '
}

function Test-SameLink {
    #     リンク先が同じか。書き方が違っても、同じファイルを指していれば同じとみなす（版のフォルダを分けて保存すると、Excel が相対パスを書き直すため）
    param($Old, $New, [string] $Sheet, [string] $OldDir, [string] $NewDir)
    if ($Old.Links.Count -ne $New.Links.Count) { return $false }
    for ($i = 0; $i -lt $Old.Links.Count; $i++) {
        $o = $Old.Links[$i]; $n = $New.Links[$i]
        if (-not [string]::Equals($o.Target, $n.Target, $ordinal)) {
            $path = Get-LinkedFile $o.Target $OldDir
            if (-not $path -or $path -ne (Get-LinkedFile $n.Target $NewDir)) { return $false }
        }
        if ($o.Target) { if (-not [string]::Equals($o.Place, $n.Place, $ordinal)) { return $false } }
        elseif (-not (Test-SameReference $o.Place $n.Place $Sheet)) { return $false }
    }
    return $true
}

function Join-RangeItems {
    #     縦に続く同じ列・同じ高さの範囲（B5:C5・B6:C6・B7:C7 など）を 1 つにまとめる。返り値: @{ Ref（全体の範囲）; Text（場所の書き方） } の並び
    param([object[]] $Items)
    $groups = New-Object System.Collections.Generic.List[object]
    $open = @{}
    foreach ($b in @($Items | ForEach-Object { $box = ConvertTo-RangeBox $_.Ref; if ($box) { $box | Add-Member -NotePropertyName Ref -NotePropertyValue $_.Ref -PassThru } else { [pscustomobject]@{ R1 = 0; C1 = 0; C2 = 0; R2 = 0; Ref = $_.Ref } } } | Sort-Object R1, C1)) {
        $key = '{0},{1},{2}' -f $b.C1, $b.C2, ($b.R2 - $b.R1)
        $g = $open[$key]
        if ($g -and $g.Last.R2 + 1 -eq $b.R1) { $g.Last = $b; $g.Count++; continue }
        $g = @{ First = $b; Last = $b; Count = 1 }
        $open[$key] = $g
        $groups.Add($g)
    }
    foreach ($g in $groups) {
        if ($g.Count -eq 1) { [pscustomobject]@{ Ref = $g.First.Ref; Text = $g.First.Ref }; continue }
        $from = (ConvertTo-ColumnName $g.First.C1) + $g.First.R1
        [pscustomobject]@{ Ref = ('{0}:{1}{2}' -f $from, (ConvertTo-ColumnName $g.Last.C2), $g.Last.R2); Text = ('{0} ～ {1}（{2} か所）' -f $g.First.Ref, $g.Last.Ref, $g.Count) }
    }
}

function ConvertTo-RangeText {
    #     範囲（ConvertTo-RangeBox）の書き方（A5・A5:C8・列全体は A:C・行全体は 5:8）
    param($Box)
    if ($Box.R1 -eq 1 -and $Box.R2 -eq $maxRow) { return (ConvertTo-ColumnName $Box.C1) + ':' + (ConvertTo-ColumnName $Box.C2) }
    if ($Box.C1 -eq 1 -and $Box.C2 -eq $maxColumn) { return '{0}:{1}' -f $Box.R1, $Box.R2 }
    $from = (ConvertTo-ColumnName $Box.C1) + $Box.R1
    if ($Box.C1 -eq $Box.C2 -and $Box.R1 -eq $Box.R2) { return $from }
    return $from + ':' + (ConvertTo-ColumnName $Box.C2) + $Box.R2
}

function Merge-RangeRefs {
    #     範囲の並びを、同じセルの集まりなら同じ並びになるようにまとめ直す（Excel が、コピー・貼り付けのたびに範囲を細かく分けたり、つなげたりするため）。
    #     行ごとに、続いている列をまとめ、上下で同じ列のものをつなげる
    param([string[]] $Refs)
    $others = @(); $boxes = New-Object System.Collections.Generic.List[object]
    foreach ($ref in $Refs) { $box = ConvertTo-RangeBox $ref; if ($box) { $boxes.Add($box) } else { $others += $ref } }
    if ($boxes.Count -eq 1) { return @(ConvertTo-RangeText $boxes[0]) + $others }
    $sorted = @($boxes | Sort-Object R1, C1)
    $cuts = @(@($sorted | ForEach-Object { $_.R1; $_.R2 + 1 }) | Sort-Object -Unique)
    $result = New-Object System.Collections.Generic.List[object]
    $active = @(); $open = @{}; $next = 0
    foreach ($y in $cuts) {
        $active = @($active | Where-Object { $_.R2 -ge $y })
        while ($next -lt $sorted.Count -and $sorted[$next].R1 -eq $y) { $active += $sorted[$next]; $next++ }
        $now = @{}
        $from = 0; $to = 0
        foreach ($x in @($active | Sort-Object C1)) {
            if ($from -and $x.C1 -le $to + 1) { $to = [math]::Max($to, $x.C2); continue }
            if ($from) { $now["$from,$to"] = @($from, $to, $y) }
            $from = $x.C1; $to = $x.C2
        }
        if ($from) { $now["$from,$to"] = @($from, $to, $y) }
        foreach ($k in $open.Keys) {
            if ($now.ContainsKey($k)) { $now[$k] = $open[$k] }
            else { $o = $open[$k]; $result.Add([pscustomobject]@{ C1 = $o[0]; R1 = $o[2]; C2 = $o[1]; R2 = $y - 1 }) }
        }
        $open = $now
    }
    return @($result | Sort-Object R1, C1 | ForEach-Object { ConvertTo-RangeText $_ }) + $others
}

function Compare-RangeRules {
    #     範囲に付いた条件（New-RangeRule の並び）を比べる。同じ条件どうしで範囲を比べ、残りは、セルの重なるものを「変更」にする。
    #     Layered: 同じセルに 2 つ以上の条件を付けられるもの（条件付き書式）。「変更」にするのは、文の似ているものどうしを 1 つずつにする
    param([string] $Sheet, [string] $Kind, [object[]] $OldRules, [object[]] $NewRules, $Map, [switch] $Layered)
    if ($OldRules.Count + $NewRules.Count -eq 0) { return }

    # ---- 同じ条件の範囲を集める
    $groups = New-Object System.Collections.Generic.List[object]
    $byKey = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)
    $byText = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)
    $add = { $g = @{ OldText = $null; NewText = $null; OldRefs = New-Object System.Collections.Generic.List[string]; NewRefs = New-Object System.Collections.Generic.List[string]; OldLeft = @(); NewLeft = @() }; $groups.Add($g); $g }
    foreach ($x in $NewRules) {
        $g = $null
        if (-not $byKey.TryGetValue($x.Key, [ref]$g)) { $g = & $add; $g.NewText = $x.Text; $byKey[$x.Key] = $g; if (-not $byText.ContainsKey($x.Text)) { $byText[$x.Text] = $g } }
        $g.NewRefs.AddRange([string[]]$x.Refs)
    }
    $newGroups = $groups.ToArray()
    $oldKeys = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)
    foreach ($x in $OldRules) {
        $g = $null
        if (-not $oldKeys.TryGetValue($x.Key, [ref]$g)) {
            if (-not $byKey.TryGetValue($x.Key, [ref]$g) -and -not $byText.TryGetValue($x.Text, [ref]$g)) {
                # 参照する範囲が、行・列の挿入などで動いただけの条件
                foreach ($n in $newGroups) { if (Test-SameReference $x.Text $n.NewText $Sheet) { $g = $n; break } }
            }
            if (-not $g) { $g = & $add }
            if ($null -eq $g.OldText) { $g.OldText = $x.Text }
            $oldKeys[$x.Key] = $g
        }
        $g.OldRefs.AddRange([string[]]$x.Refs)
    }

    # ---- 範囲を比べる。旧の範囲は、新で動いた先（To）と比べる
    $box = { param([string] $Ref) $b = ConvertTo-RangeBox $Ref; if (-not $b) { $b = [pscustomobject]@{ C1 = 0; R1 = 0; C2 = 0; R2 = 0 } }; $b }
    $hits = { param($To, $Box) $To.R1 -le $Box.R2 -and $To.R2 -ge $Box.R1 -and $To.C1 -le $Box.C2 -and $To.C2 -ge $Box.C1 }
    $list = {   # 範囲の並びの書き方（多ければ、はじめの 5 つ）
        param([string[]] $Refs)
        $t = @($Refs | Select-Object -First 5) -join ', '
        if ($Refs.Count -gt 5) { $t += ' ほか {0} か所' -f ($Refs.Count - 5) }
        $t
    }
    foreach ($g in $groups) {
        $o = @(); $n = @()
        if ($g.OldRefs.Count -gt 0) { $o = @(Merge-RangeRefs $g.OldRefs.ToArray() | ForEach-Object { [pscustomobject]@{ Ref = $_ } }) }
        if ($g.NewRefs.Count -gt 0) { $n = @(Merge-RangeRefs $g.NewRefs.ToArray() | ForEach-Object { [pscustomobject]@{ Ref = $_ } }) }
        $r = Compare-RangeSet $o $n $Map
        $g.OldLeft = @($r.Old | ForEach-Object {
                $b = & $box $_.Ref
                $to = [pscustomobject]@{ R1 = @(Get-MovedNumber $Map.Row $b.R1 $maxRow)[0]; R2 = @(Get-MovedNumber $Map.Row $b.R2 $maxRow)[-1]; C1 = @(Get-MovedNumber $Map.Col $b.C1 $maxColumn)[0]; C2 = @(Get-MovedNumber $Map.Col $b.C2 $maxColumn)[-1] }
                [pscustomobject]@{ Ref = $_.Ref; To = $to; Used = $false; Group = $g }
            })
        $g.NewLeft = @($r.New | ForEach-Object { [pscustomobject]@{ Ref = $_.Ref; Box = (& $box $_.Ref); Used = $false; Group = $g } })
        if (@($g.NewLeft | Where-Object { $n = $_; @($g.OldLeft | Where-Object { & $hits $_.To $n.Box }).Count -gt 0 }).Count -eq 0) { continue }
        # 同じ条件で、範囲だけが違う
        $from = & $list @($g.OldLeft | ForEach-Object { $_.Ref }); $to = & $list @($g.NewLeft | ForEach-Object { $_.Ref })
        Add-Diff $Sheet $g.NewLeft[0].Ref $g.OldLeft[0].Ref $Kind '変更' ('{0}（{1}）' -f $g.OldText, $from) ('{0}（{1}）' -f $g.NewText, $to) -DetailText ('{0}の範囲: {1} → {2}（{3}）' -f $Kind, $from, $to, (Get-Short $g.NewText))
        $g.OldLeft = @(); $g.NewLeft = @()
    }

    # ---- 違う条件で、セルの重なるもの
    $oldItems = @($groups | ForEach-Object { $_.OldLeft }); $newItems = @($groups | ForEach-Object { $_.NewLeft })
    $pairs = @(foreach ($n in $newItems) { foreach ($o in $oldItems) { if (& $hits $o.To $n.Box) { [pscustomobject]@{ New = $n; Old = $o; Score = 0.0 } } } })
    if ($Layered -and $pairs.Count -gt 0) {
        $scores = @{}
        foreach ($p in $pairs) {
            $k = '{0},{1}' -f $groups.IndexOf($p.New.Group), $groups.IndexOf($p.Old.Group)
            if (-not $scores.ContainsKey($k)) { $scores[$k] = (Get-TextDiff $p.Old.Group.OldText $p.New.Group.NewText).Similarity }
            $p.Score = $scores[$k]
        }
        $partner = @{}   # 組にした条件の番号（新は n、旧は o を付ける）
        $pairs = @(foreach ($p in @($pairs | Sort-Object Score -Descending)) {
                if ($p.Score -lt 0.4) { continue }
                $i = 'n' + $groups.IndexOf($p.New.Group); $j = 'o' + $groups.IndexOf($p.Old.Group)
                if (-not $partner.ContainsKey($i) -and -not $partner.ContainsKey($j)) { $partner[$i] = $j; $partner[$j] = $i }
                if ($partner[$i] -eq $j) { $p }
            })
    }
    $changes = [ordered]@{}
    $put = {
        param([string] $Change, $New, $Old)
        $k = '{0}|{1}|{2}' -f $Change, $(if ($New) { $groups.IndexOf($New.Group) }), $(if ($Old) { $groups.IndexOf($Old.Group) })
        if (-not $changes.Contains($k)) { $changes[$k] = @{ Change = $Change; New = New-Object System.Collections.Generic.List[object]; Old = New-Object System.Collections.Generic.List[object] } }
        if ($New) { $changes[$k].New.Add($New) }
        if ($Old) { $changes[$k].Old.Add($Old) }
    }
    foreach ($p in $pairs) {
        $p.Old.Used = $true
        if ($p.New.Used) { continue }
        $p.New.Used = $true
        & $put '変更' $p.New $p.Old
    }
    foreach ($n in $newItems) { if (-not $n.Used) { & $put '追加' $n $null } }
    foreach ($o in $oldItems) { if (-not $o.Used) { & $put '削除' $null $o } }
    foreach ($c in $changes.Values) {
        $count = [math]::Max($c.New.Count, $c.Old.Count)
        $oldText = $null; $newText = $null
        if ($c.Old.Count -gt 0) { $oldText = $c.Old[0].Group.OldText }
        if ($c.New.Count -gt 0) { $newText = $c.New[0].Group.NewText }
        if ($count -le 3 -and (-not $Layered -or $count -eq 1)) {
            for ($i = 0; $i -lt $count; $i++) {
                $newRef = $null; $oldRef = $null
                if ($c.New.Count -gt 0) { $newRef = $c.New[$i].Ref }
                if ($c.Old.Count -gt 0) { $oldRef = $c.Old[$i].Ref }
                Add-Diff $Sheet $newRef $oldRef $Kind $c.Change $oldText $newText
            }
            continue
        }
        # 範囲の多い条件は、まとめて 1 件にする
        $side = @($c.New); $newRef = $null; $oldRef = $null
        if ($side.Count -eq 0) { $side = @($c.Old) }
        if ($c.New.Count -gt 0) { $newRef = $c.New[0].Ref }
        if ($c.Old.Count -gt 0) { $oldRef = $c.Old[0].Ref }
        $where = '（{0}）' -f (& $list @($side | ForEach-Object { $_.Ref }))
        if ($newText) { $newText += $where } else { $oldText += $where }
        Add-Diff $Sheet $newRef $oldRef $Kind $c.Change $oldText $newText
    }
}

function Compare-Hidden {
    #     非表示の行（列）を比べる。範囲は「5:8」の並び。Old・New の Skip は、フィルターで隠れている行の範囲（絞り込みの差分として出すので、行の差分にはしない）
    param([string] $Sheet, [switch] $Column, $Old, $New, $Map)
    if ($Map.Still -and [string]::Equals(($Old.Runs -join ' '), ($New.Runs -join ' '), $ordinal)) { return }
    $edges = $null
    if ($Column) {
        $axis = $Map.Col; $max = $maxColumn; $added = $Map.AddedCols.Clone(); $removed = $Map.RemovedCols.Clone()
        # 右端の列を足した・消したとき、その右の列は、ずれた（列の挿入・削除）ことも、ずれていない（空いた列に書いた・値だけを消した）こともある。どちらかで合えばよい
        $edges = @{ Added = @($Map.AddedParts | Where-Object { $_.R2 -eq $maxRow } | ForEach-Object { $_.C } | Sort-Object); Removed = @($Map.RemovedParts | Where-Object { $_.R2 -eq $maxRow } | ForEach-Object { $_.C }) }
        foreach ($c in $edges.Added) { $added[$c] = $true }
        foreach ($c in $edges.Removed) { $removed[$c] = $true }
    }
    else { $axis = $Map.Row; $max = $maxRow; $added = $Map.AddedRows; $removed = $Map.RemovedRows }
    $expand = { param([string[]] $Runs) $set = New-Object 'System.Collections.Generic.HashSet[int]'; foreach ($r in $Runs) { $p = $r -split ':'; for ($i = [int]$p[0]; $i -le [math]::Min([int]$p[1], $max); $i++) { [void]$set.Add($i) } }; , $set }
    $in = { param([object[]] $Boxes, [int] $Number) foreach ($b in $Boxes) { if ($Number -gt $b.R1 -and $Number -le $b.R2) { return $true } }; $false }
    $oldSet = & $expand $Old.Runs; $newSet = & $expand $New.Runs
    # 右端（下端）まで隠しているときは、挿入・削除で端の番号がずれるので、端の分は見ない
    $limit = $max
    if ($oldSet.Contains($max) -and $newSet.Contains($max)) { $limit = $max - $added.Count - $removed.Count - 1 }
    $rest = New-Object 'System.Collections.Generic.HashSet[int]' (, $newSet)
    $shown = New-Object System.Collections.Generic.List[int]
    foreach ($i in $oldSet) {
        if ($removed.ContainsKey($i)) { continue }
        $to = @($i)
        if (-not $Map.Still) { $to = @(Get-MovedNumber $axis $i $max) }
        if ($edges -and $edges.Added.Count + $edges.Removed.Count -gt 0) {
            $shifted = $to[0] - @($edges.Removed | Where-Object { $_ -lt $i }).Count
            foreach ($c in $edges.Added) { if ($c -le $shifted) { $shifted++ } }
            if ($shifted -ne $to[0]) { $to += $shifted }
        }
        $hit = $false
        foreach ($n in $to) { if ($newSet.Contains($n)) { [void]$rest.Remove($n); $hit = $true } }
        if (-not $hit -and $to[0] -le $limit -and -not (& $in $Old.Skip $i)) { $shown.Add($to[0]) }
    }
    $hidden = New-Object System.Collections.Generic.List[int]; $fresh = New-Object System.Collections.Generic.List[int]
    foreach ($i in $rest) { if ($i -gt $limit -or (& $in $New.Skip $i)) { continue }; if ($added.ContainsKey($i)) { $fresh.Add($i) } else { $hidden.Add($i) } }

    foreach ($part in @(@($hidden, '変更', '表示', '非表示'), @($shown, '変更', '非表示', '表示'), @($fresh, '追加', $null, '非表示'))) {
        $numbers = $part[0].ToArray()
        [array]::Sort($numbers)
        for ($i = 0; $i -lt $numbers.Length; $i++) {
            $from = $numbers[$i]
            while ($i + 1 -lt $numbers.Length -and $numbers[$i + 1] -eq $numbers[$i] + 1) { $i++ }
            $to = $numbers[$i]
            if ($Column) { $kind = '列の表示'; $a = ConvertTo-ColumnName $from; $b = ConvertTo-ColumnName $to; $ref = "${a}1"; $label = "$a 列"; if ($to -ne $from) { $ref = "${a}1:${b}1"; $label = "$a ～ $b 列" } }
            else { $kind = '行の表示'; $ref = "A$from"; $label = "$from 行目"; if ($to -ne $from) { $ref = "A${from}:A$to"; $label = "$from ～ $to 行目" } }
            $oldRef = $null
            if ($Map.Still) { $oldRef = $ref }
            $detail = ''
            if (-not $part[2]) { $detail = '{0}: 非表示（追加したもの）' -f $label }
            Add-Diff $Sheet $ref $oldRef $kind $part[1] $part[2] $part[3] -Label $label -DetailText $detail
        }
    }
}

function Compare-Filter {
    #     フィルター（Get-FilterSetting。無ければ $null）を比べる。範囲は、見出しの行と左右の列だけを見る（下の行は、データを足すと Excel が広げるため）。
    #     Name はテーブルの名前（シートのフィルターは ''）。テーブルは、絞り込みの条件だけを比べる
    param([string] $Sheet, [string] $Name, $Old, $New, $Map)
    $what = ''
    if ($Name) { $what = 'テーブル「{0}」の ' -f $Name }
    $header = { param($Item) if ($Item.Box) { ConvertTo-RangeText ([pscustomobject]@{ C1 = $Item.Box.C1; R1 = $Item.Box.R1; C2 = $Item.Box.C2; R2 = $Item.Box.R1 }) } }
    if (-not $Name) {
        $full = { param($Item) $c = @($Item.Columns.Keys | ForEach-Object { '{0} 列 {1}' -f (ConvertTo-ColumnName ([int]$_)), $Item.Columns[$_] }); if ($c.Count -gt 0) { '{0}（{1}）' -f $Item.Ref, ($c -join '、') } else { $Item.Ref } }
        if (-not $Old) { Add-Diff $Sheet (& $header $New) $null 'フィルター' '追加' $null (& $full $New); return }
        if (-not $New) { Add-Diff $Sheet $null (& $header $Old) 'フィルター' '削除' (& $full $Old) $null; return }
        $a = ConvertTo-RangeBox $Old.Ref $Map.RemovedRows $Map.RemovedCols $Map.RemovedParts; $b = ConvertTo-RangeBox $New.Ref $Map.AddedRows $Map.AddedCols $Map.AddedParts
        if ($a -and $b -and -not $a.Inside -and -not $b.Inside) {
            $same = @(Get-MovedNumber $Map.Row $a.R1 $maxRow) -contains $b.R1 -and @(Get-MovedNumber $Map.Col $a.C1 $maxColumn) -contains $b.C1 -and @(Get-MovedNumber $Map.Col $a.C2 $maxColumn) -contains $b.C2
            if (-not $same) { Add-Diff $Sheet (& $header $New) (& $header $Old) 'フィルター' '変更' $Old.Ref $New.Ref }
        }
    }
    $left = [ordered]@{}
    if ($New) { foreach ($k in $New.Columns.Keys) { $left[$k] = $New.Columns[$k] } }
    $report = {
        param($Column, [string] $OldText, [string] $NewText, $OldRef)
        $change = '変更'
        if (-not $OldText) { $change = '追加' } elseif (-not $NewText) { $change = '削除' }
        $ref = $null
        if ($New -and $New.Box) { $ref = (ConvertTo-ColumnName ([int]$Column)) + $New.Box.R1 }
        Add-Diff $Sheet $ref $OldRef 'フィルター' $change $OldText $NewText -Label ('{0}{1} 列の絞り込み' -f $what, (ConvertTo-ColumnName ([int]$Column)))
    }
    if ($Old) {
        foreach ($k in $Old.Columns.Keys) {
            if ($Map.RemovedCols.ContainsKey([int]$k)) { continue }
            $to = [string]@(Get-MovedNumber $Map.Col ([int]$k) $maxColumn)[0]
            $text = [string]$left[$to]
            $left.Remove($to)
            if (-not [string]::Equals($Old.Columns[$k], $text, $ordinal)) { & $report $to $Old.Columns[$k] $text ((ConvertTo-ColumnName ([int]$k)) + $Old.Box.R1) }
        }
    }
    foreach ($k in $left.Keys) { & $report $k '' $left[$k] $null }
}

function Compare-SheetSettings {
    #     対応するシートの、結合・入力規則・条件付き書式・保護・フィルター・ヘッダーとフッター・リンク先を比べる（Get-SheetSettings の形）
    param([string] $Sheet, $Old, $New, [string] $OldDir, [string] $NewDir)
    $map = Get-SheetMap $Sheet
    if (-not $map) { return }

    # ---- セルの結合。左上のセルが同じものは「変更」
    $rest = Compare-RangeSet @($Old.Merges | ForEach-Object { [pscustomobject]@{ Ref = $_ } }) @($New.Merges | ForEach-Object { [pscustomobject]@{ Ref = $_ } }) $map
    $byCorner = @{}
    foreach ($x in $rest.New) { $byCorner[($x.Ref -split ':')[0]] = $x }
    $gone = New-Object System.Collections.Generic.List[object]
    foreach ($x in $rest.Old) {
        $box = ConvertTo-RangeBox $x.Ref
        $to = $null
        if ($box) {
            $corner = @(Get-MovedKeys ([pscustomobject]@{ C1 = $box.C1; R1 = $box.R1; C2 = $box.C1; R2 = $box.R1 }) $map)
            foreach ($k in $corner) { $n = $k -split ','; $cell = (ConvertTo-ColumnName ([int]$n[0])) + $n[1]; if ($byCorner.ContainsKey($cell)) { $to = $byCorner[$cell]; $byCorner.Remove($cell); break } }
        }
        if ($to) { Add-Diff $Sheet $to.Ref $x.Ref 'セルの結合' '変更' $x.Ref $to.Ref } else { $gone.Add($x) }
    }
    foreach ($g in (Join-RangeItems $gone.ToArray())) { Add-Diff $Sheet $null $g.Ref 'セルの結合' '削除' $g.Text $null }
    foreach ($g in (Join-RangeItems @($rest.New | Where-Object { $byCorner.ContainsKey(($_.Ref -split ':')[0]) }))) { Add-Diff $Sheet $g.Ref $null 'セルの結合' '追加' $null $g.Text }

    # ---- 入力規則・条件付き書式
    Compare-RangeRules $Sheet '入力規則' $Old.Rules $New.Rules $map
    Compare-RangeRules $Sheet '条件付き書式' $Old.Formats $New.Formats $map -Layered

    # ---- 保護・フィルター
    if (-not [string]::Equals($Old.Protection, $New.Protection, $ordinal)) { Add-Diff $Sheet $null $null 'シートの保護' '変更' $Old.Protection $New.Protection }
    foreach ($name in @(@($Old.Filters.Keys) + @($New.Filters.Keys) | Select-Object -Unique)) { Compare-Filter $Sheet $name $Old.Filters[$name] $New.Filters[$name] $map }

    # ---- ヘッダー・フッター
    foreach ($name in @(@($Old.HeaderFooter.Keys) + @($New.HeaderFooter.Keys) | Select-Object -Unique)) {
        $o = [string]$Old.HeaderFooter[$name]; $n = [string]$New.HeaderFooter[$name]
        if ([string]::Equals($o, $n, $ordinal)) { continue }
        $change = '変更'
        if (-not $o) { $change = '追加' } elseif (-not $n) { $change = '削除' }
        Add-Diff $Sheet $null $null 'ヘッダー・フッター' $change $o $n -Label $name
    }

    # ---- リンク先。セルのリンクは動いた先のセルと、図形のリンクは同じ名前の図形と比べる
    $cells = @{}; $shapes = @{}
    foreach ($x in $New.Links) { if ($x.Shape) { $shapes[$x.Shape] = $x } else { $cells[$x.Ref] = $x } }
    foreach ($x in $Old.Links) {
        $to = $null
        if ($x.Shape) { if ($shapes.ContainsKey($x.Shape)) { $to = $shapes[$x.Shape]; $shapes.Remove($x.Shape) } }
        else {
            $box = ConvertTo-RangeBox $x.Ref $map.RemovedRows $map.RemovedCols $map.RemovedParts
            if ($box -and $box.Inside) { continue }
            $refs = @()
            if ($box) { $refs = @(Get-MovedKeys $box $map | ForEach-Object { $n = $_ -split ','; $s = (ConvertTo-ColumnName ([int]$n[0])) + $n[1]; $e = (ConvertTo-ColumnName ([int]$n[2])) + $n[3]; if ($s -eq $e) { $s } else { "${s}:$e" } }) }
            foreach ($r in $refs + @($x.Ref)) { if ($cells.ContainsKey($r)) { $to = $cells[$r]; $cells.Remove($r); break } }
        }
        $label = ''
        if ($x.Shape) { $label = '図形「{0}」のリンク先' -f $x.Shape }
        if (-not $to) { Add-Diff $Sheet $null $x.Ref 'リンク先' '削除' (Get-LinkText $x) $null -Label $label }
        elseif (-not (Test-SameLink $x $to $Sheet $OldDir $NewDir)) { Add-Diff $Sheet $to.Ref $x.Ref 'リンク先' '変更' (Get-LinkText $x) (Get-LinkText $to) -Label $label }
    }
    foreach ($x in $New.Links) {
        if ($x.Shape) { if ($shapes[$x.Shape] -eq $x) { Add-Diff $Sheet $x.Ref $null 'リンク先' '追加' $null (Get-LinkText $x) -Label ('図形「{0}」のリンク先' -f $x.Shape) }; continue }
        if ($cells[$x.Ref] -ne $x) { continue }
        $box = ConvertTo-RangeBox $x.Ref $map.AddedRows $map.AddedCols $map.AddedParts
        if (-not ($box -and $box.Inside)) { Add-Diff $Sheet $x.Ref $null 'リンク先' '追加' $null (Get-LinkText $x) }
    }
}

function Compare-DefinedNames {
    #     名前の定義と、印刷範囲・印刷タイトルを比べる。シートに限った名前はそのシート、ブック全体の名前は参照しているシート（分からなければ最初のシート）の差分にする
    param($OldNames, $NewNames, $OldBook, $NewBook, [hashtable] $NewNameOf)
    $key = { param([string] $Scope, [string] $Name) $Scope + '!' + $Name }
    $old = @{}
    foreach ($x in $OldNames) { if (-not $x.Scope -or $NewNameOf.ContainsKey($x.Scope)) { $old[(& $key $(if ($x.Scope) { $NewNameOf[$x.Scope] } else { '' }) $x.Name)] = $x } }
    $firstSheet = @($NewBook.Keys)[0]
    $add = {
        param($O, $N)
        $x = $N
        if (-not $x) { $x = $O }
        $kind = '名前の定義'; $label = '名前「{0}」' -f $x.Name; $sheet = ''
        if ($N) { $sheet = $N.Scope } elseif ($O.Scope) { $sheet = $NewNameOf[$O.Scope] }
        $show = { param($Item) if ($Item) { '=' + $Item.Formula } else { $null } }
        if ($x.Name -like '_xlnm.Print_*') {
            $kind = '印刷範囲'; $label = '印刷範囲'
            if ($x.Name -like '*Titles') { $label = '印刷タイトル' }
            # 範囲は、そのシートの中なので、シート名と $ を除いて書く
            $show = { param($Item) if ($Item) { ([regex]::Replace($Item.Formula, '(?:''(?:[^'']|'''')+''|[^\s'',!]+)!', '') -replace '\$', '') } else { $null } }
        }
        elseif ($x.Name -like '_xlnm.*') { $label = '名前「{0}」' -f $x.Name.Substring(6) }
        if (-not $sheet) {
            foreach ($m in $script:SettingRefRx.Matches($x.Formula)) {
                $s = $m.Groups['s'].Value
                if (-not $s) { continue }
                $s = $s.Substring(0, $s.Length - 1).Trim("'").Replace("''", "'")
                if (-not $N -and $NewNameOf.ContainsKey($s)) { $s = $NewNameOf[$s] }
                if ($NewBook.Contains($s)) { $sheet = @($NewBook.Keys | Where-Object { $_ -eq $s })[0]; break }
            }
            if (-not $sheet) { $sheet = $firstSheet }
        }
        $script:OldSheetName = $sheet
        foreach ($k in $NewNameOf.Keys) { if ($NewNameOf[$k] -eq $sheet) { $script:OldSheetName = $k } }
        $change = '変更'
        if (-not $O) { $change = '追加' } elseif (-not $N) { $change = '削除' }
        Add-Diff $sheet $null $null $kind $change (& $show $O) (& $show $N) -Label $label
        $script:OldSheetName = $null
    }
    $kept = @($NewNameOf.Values)
    foreach ($x in $NewNames) {
        # 足したシートの名前は、シートの追加に含まれる
        if ($x.Scope -and $kept -notcontains $x.Scope) { continue }
        $k = & $key $x.Scope $x.Name
        $o = $old[$k]
        $old.Remove($k)
        if (-not $o -or -not (Test-SameReference $o.Formula $x.Formula $x.Scope)) { & $add $o $x }
    }
    foreach ($x in $OldNames) { if ($old.ContainsValue($x)) { & $add $x $null } }
}

function Compare-BookSettings {
    #     セルの中身ではない設定（Read-BookSettings）を比べ、差分をシートの順に入れる。シートの中身を比べたあとに呼ぶ（行・列の対応付けを使う）
    param($Old, $New, $OldBook, $NewBook, [hashtable] $NewNameOf, [int] $First)
    $from = $script:Diffs.Count
    foreach ($oldName in $OldBook.Keys) {
        if (-not $NewNameOf.ContainsKey($oldName)) { continue }
        $sheet = $NewNameOf[$oldName]
        $a = $Old.Sheets[$oldName]; $b = $New.Sheets[$sheet]
        if (-not $a -or -not $b) { continue }
        $script:OldSheetName = $oldName
        $states = @(foreach ($x in $a, $b) { switch ($x.State) { 'hidden' { '非表示' } 'veryHidden' { '非表示（「再表示」に出ない）' } default { '表示' } } })
        if ($states[0] -ne $states[1]) { Add-Diff $sheet $null $null 'シートの表示' '変更' $states[0] $states[1] }
        $map = $null
        # 非表示の行・列は、書き方が同じでも、行・列の挿入や削除で別の行を指すことがある
        if (-not [string]::Equals($a.Signature, $b.Signature, $ordinal) -or $a.HiddenRows -or $a.HiddenColumns) { $map = Get-SheetMap $sheet }
        if ($map -and (-not [string]::Equals($a.Signature, $b.Signature, $ordinal) -or -not $map.Still)) {
            $before = Get-SheetSettings $a; $after = Get-SheetSettings $b
            if ($a.HideOthers -ne $b.HideOthers) { $t = @('表示', '非表示'); Add-Diff $sheet $null $null '行の表示' '変更' $t[[int]$a.HideOthers] $t[[int]$b.HideOthers] -Label '値や設定の無い行' }
            $skip = { param($Settings) , @($Settings.Filters.Values | Where-Object { $_.Columns.Count -gt 0 -and $_.Box } | ForEach-Object { $_.Box }) }
            Compare-Hidden $sheet @{ Runs = $a.HiddenRows; Skip = (& $skip $before) } @{ Runs = $b.HiddenRows; Skip = (& $skip $after) } $map
            Compare-Hidden $sheet @{ Runs = $a.HiddenColumns; Skip = @() } @{ Runs = $b.HiddenColumns; Skip = @() } $map -Column
            if (-not [string]::Equals($a.Signature, $b.Signature, $ordinal)) { Compare-SheetSettings $sheet $before $after $Old.Dir $New.Dir }
        }
        $script:OldSheetName = $null
    }
    if ([bool]$Old.Locked -ne [bool]$New.Locked) {
        $t = @('なし', 'あり')
        $sheet = @($NewBook.Keys)[0]
        foreach ($k in $NewNameOf.Keys) { if ($NewNameOf[$k] -eq $sheet) { $script:OldSheetName = $k } }
        Add-Diff $sheet $null $null 'シートの保護' '変更' $t[[int][bool]$Old.Locked] $t[[int][bool]$New.Locked] -Label 'ブックの構成（シートの追加・名前など）の保護'
        $script:OldSheetName = $null
    }
    Compare-DefinedNames $Old.Names $New.Names $OldBook $NewBook $NewNameOf
    if ($script:Diffs.Count -eq $from) { return }

    # 足した差分を、そのシートの差分の中の、セルの順の位置に入れる
    $orderOf = @{}
    foreach ($s in @($NewBook.Keys) + @($OldBook.Keys)) { if (-not $orderOf.ContainsKey($s)) { $orderOf[$s] = $orderOf.Count } }
    $all = $script:Diffs.GetRange($First, $script:Diffs.Count - $First)
    $script:Diffs.RemoveRange($First, $script:Diffs.Count - $First)
    $groups = @{}
    foreach ($d in $all) { $k = [int]$orderOf[$d.Sheet]; if (-not $groups.ContainsKey($k)) { $groups[$k] = New-Object System.Collections.Generic.List[object] }; $groups[$k].Add($d) }
    foreach ($k in @($groups.Keys | Sort-Object)) {
        $at = $script:Diffs.Count
        $script:Diffs.AddRange($groups[$k])
        Sort-SheetDiff -From $at
    }
}

function Sort-SheetDiff {
    #     シートの中の差分を、上の行から順（同じ行なら左の列から）に並べ替える。
    #     削除した行・セルは旧の行番号の位置に置く。同じ位置どうしは見つけた順のまま
    param([int] $From)

    $count = $script:Diffs.Count - $From
    if ($count -lt 2) { return }
    $keyed = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $count; $i++) {
        $d = $script:Diffs[$From + $i]
        $row = 0; $col = 0
        $m = [regex]::Match([string]$d.Cell, '^([A-Z]+)(\d+)')
        if ($m.Success) { $row = [int]$m.Groups[2].Value; $col = Get-ColumnIndex $m.Groups[1].Value }
        $keyed.Add([pscustomobject]@{ Row = $row; Col = $col; Order = $i; Diff = $d })
    }
    $sorted = @($keyed | Sort-Object Row, Col, Order)
    for ($i = 0; $i -lt $count; $i++) { $script:Diffs[$From + $i] = $sorted[$i].Diff }
}

function Get-FileDigest {
    #     ファイルの中身を表す短い文字列（SHA256）。読めなければ $null。Excel で開いている最中のファイルも読めるよう、共有モードで開く
    param([string] $Path)
    $fs = $null
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $fs = New-Object System.IO.FileStream($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
        return [Convert]::ToBase64String($sha.ComputeHash($fs))
    }
    catch { return $null }
    finally { if ($fs) { $fs.Dispose() }; $sha.Dispose() }
}

function Test-SameContent {
    #     2 つのファイル（Path・Length）が、1 バイトも違わないか。読めなければ $false
    param($A, $B)
    if ($A.Length -ne $B.Length) { return $false }
    $digest = Get-FileDigest $A.Path
    return $digest -and $digest -ceq (Get-FileDigest $B.Path)
}

function Test-SameFile {
    #     2 つの Excel ブック・Word 文書の中身が、1 バイトも違わないか（違わなければ、読まなくても差分は無い）。
    #     開けないもの（壊れている・パスワードで保護されている・.xls など）は $false にして、いつもどおり読んで確かめる
    param([string] $OldPath, [string] $NewPath)
    if ([System.IO.FileInfo]::new($OldPath).Length -ne [System.IO.FileInfo]::new($NewPath).Length) { return $false }
    try {
        $pkg = Open-ZipPackage $NewPath
        try { if (-not ($pkg.Entries.ContainsKey('xl/workbook.xml') -or $pkg.Entries.ContainsKey('word/document.xml'))) { return $false } }
        finally { $pkg.Zip.Dispose() }
        $digest = Get-FileDigest $OldPath
        return $digest -and $digest -ceq (Get-FileDigest $NewPath)
    }
    catch { return $false }
}

function Find-MovedSheet {
    #     順番が変わったシート。順番を保っているシートをできるだけ多く残し、動かしたシートだけを返す（追加・削除でずれただけのものは返さない）。
    #     NewNameOf: 旧のシート名 → 対応する新のシート名。返り値: 新のシート名 → @{ Old; New }（「3 番目（「一覧」の次）」のような場所）
    param([string[]] $OldNames, [string[]] $NewNames, [hashtable] $NewNameOf)
    $at = @{}
    for ($i = 0; $i -lt $OldNames.Count; $i++) { if ($NewNameOf.ContainsKey($OldNames[$i])) { $at[$NewNameOf[$OldNames[$i]]] = $i } }
    $kept = @($NewNames | Where-Object { $at.ContainsKey($_) })
    $moved = @{}
    if ($kept.Count -lt 2) { return $moved }
    $still = Get-LisIndexes ([int[]]@($kept | ForEach-Object { $at[$_] }))
    $place = { param([string[]] $Names, [int] $Index) if ($Index -eq 0) { '1 番目（先頭）' } else { '{0} 番目（「{1}」の次）' -f ($Index + 1), $Names[$Index - 1] } }
    for ($k = 0; $k -lt $kept.Count; $k++) {
        if ($still.ContainsKey($k)) { continue }
        $moved[$kept[$k]] = @{ Old = (& $place $OldNames $at[$kept[$k]]); New = (& $place $NewNames ([array]::IndexOf($NewNames, $kept[$k]))) }
    }
    return $moved
}

function Compare-Book {
    param([string] $OldPath, [string] $NewPath)

    # -KeyColumn は、キーの重複を知らせるため、同じ中身でも読む
    if (-not $KeyColumn -and (Test-SameFile $OldPath $NewPath)) { return }
    $oldBook = Read-Book $OldPath
    $newBook = Read-Book $NewPath
    $firstDiff = $script:Diffs.Count
    $script:SheetAligns = @{}
    # セルの中身ではない設定。Word の文書は、リンク先だけ
    $oldSettings = $null; $newSettings = $null
    if ((Test-WordPath $OldPath) -and (Test-WordPath $NewPath)) {
        # ヘッダーや脚注を足した・無くしたときも、シートではなく行の追加・削除にする
        $empty = { $sheet = New-SheetData; $sheet.Drawing = New-Object System.Collections.Generic.List[object]; $sheet }
        foreach ($s in @($oldBook.Keys)) { if (-not $newBook.Contains($s)) { $newBook[$s] = & $empty } }
        foreach ($s in @($newBook.Keys)) { if (-not $oldBook.Contains($s)) { $oldBook[$s] = & $empty } }
        $oldSettings = Get-WordSettings $oldBook $OldPath; $newSettings = Get-WordSettings $newBook $NewPath
    }
    else {
        try { $oldSettings = Read-BookSettings $OldPath; $newSettings = Read-BookSettings $NewPath }
        catch { $oldSettings = $null; Write-Warning ('{0}: 入力規則・条件付き書式・ヘッダー・リンク先などを読めませんでした（セルと図形だけを比べます）: {1}' -f [System.IO.Path]::GetFileName($NewPath), $_.Exception.Message) }
    }
    # グラフィカルな差分（-OutHtml）は、シートの中身も使う（ConvertTo-BookHtmlPart）
    if ($OutHtml) { $script:HtmlBooks = @{ Old = $oldBook; New = $newBook } }

    # 片方にしか無いシートどうしで中身がよく似ていれば、シート名の変更とみなす
    $renamed = @{}   # 新のシート名 → 旧のシート名
    $onlyOld = @($oldBook.Keys | Where-Object { -not $newBook.Contains($_) })
    $onlyNew = @($newBook.Keys | Where-Object { -not $oldBook.Contains($_) })
    if ($onlyOld.Count -gt 0 -and $onlyNew.Count -gt 0) {
        $cands = New-Object System.Collections.Generic.List[object]
        foreach ($o in $onlyOld) { foreach ($n in $onlyNew) {
            $sim = Get-SheetSimilarity $oldBook[$o] $newBook[$n]
            if ($sim -ge 0.5) { $cands.Add([pscustomobject]@{ Old = $o; New = $n; Sim = $sim }) }
        } }
        $usedOld = @{}
        foreach ($c in ($cands | Sort-Object Sim -Descending)) {
            if ($usedOld.ContainsKey($c.Old) -or $renamed.ContainsKey($c.New)) { continue }
            $usedOld[$c.Old] = $true; $renamed[$c.New] = $c.Old
        }
    }

    $newNameOf = @{}   # 旧のシート名 → 対応する新のシート名
    foreach ($s in $newBook.Keys) { if ($oldBook.Contains($s)) { $newNameOf[$s] = $s } elseif ($renamed.ContainsKey($s)) { $newNameOf[$renamed[$s]] = $s } }
    $moved = @{}
    if (-not (Test-WordPath $NewPath)) { $moved = Find-MovedSheet @($oldBook.Keys) @($newBook.Keys) $newNameOf }

    foreach ($sheet in $newBook.Keys) {
        if ($renamed.ContainsKey($sheet)) { $script:OldSheetName = $renamed[$sheet]; Add-Diff $sheet $null $null 'シート' '名前変更' $renamed[$sheet] $sheet }
        if ($moved.ContainsKey($sheet)) { Add-Diff $sheet $null $null 'シートの順番' '変更' $moved[$sheet].Old $moved[$sheet].New }
        $script:OldSheetName = $null
        if ($oldBook.Contains($sheet)) { Compare-Sheet -Sheet $sheet -OldSheet $oldBook[$sheet] -NewSheet $newBook[$sheet] }
        elseif ($renamed.ContainsKey($sheet)) {
            $oldName = $renamed[$sheet]
            Compare-Sheet -Sheet $sheet -OldSheet $oldBook[$oldName] -NewSheet $newBook[$sheet] -OldName $oldName
        }
        else { Add-Diff $sheet $null $null 'シート' '追加' $null ("{0} 行" -f $newBook[$sheet].Rows.Count) }
    }
    $renamedOld = @{}
    foreach ($v in $renamed.Values) { $renamedOld[$v] = $true }
    foreach ($sheet in $oldBook.Keys) {
        if (-not $newBook.Contains($sheet) -and -not $renamedOld.ContainsKey($sheet)) { Add-Diff $sheet $null $null 'シート' '削除' ("{0} 行" -f $oldBook[$sheet].Rows.Count) $null }
    }
    if ($oldSettings -and $newSettings) { Compare-BookSettings $oldSettings $newSettings $oldBook $newBook $newNameOf $firstDiff }
    Set-DiffTags -OldBook $oldBook -NewBook $newBook -First $firstDiff
    # 改訂履歴との突き合わせには、改訂履歴のシートの変更（版情報）も要る。外す表記だけの変更は、記載漏れとして扱わない
    $diffs = @($script:Diffs.GetRange($firstDiff, $script:Diffs.Count - $firstDiff).ToArray() | Where-Object { -not ($_.Tag -eq '表記' -and $Ignore -contains '表記') })
    $groups = $null
    if ($OutHistory -or $CheckHistory) { $groups = Get-ChangeGroups -OldBook $oldBook -NewBook $newBook -Diffs $diffs }
    if ($OutHistory) {
        foreach ($g in $groups.Values) {
            $text = $g.Texts -join '、'
            if ($g.Label) { $text = '{0}: {1}' -f $g.Label, $text }
            $location = $g.Sheet
            $cell = $g.NewCell
            if (-not $cell) { $cell = $g.OldCell }
            if ($cell) { $location = '{0}!{1}' -f $g.Sheet, $cell }
            $script:HistoryDrafts.Add([pscustomobject]@{ File = $script:CurrentFile; Section = $g.Sheet; Description = $text; Location = $location })
        }
    }
    if ($CheckHistory) { Test-HistoryCoverage -NewBook $newBook -Diffs $diffs -Groups $groups }
    Remove-IgnoredDiffs -First $firstDiff
}

# ---------------------------------------------------------------- 差分の分類（表記だけの変更・版情報）


function ConvertTo-NotationKey {
    #     表記の違い（全角・半角、空白・改行（Search-Excel がセルの中の改行を表す ↵ も）、英字の大文字・小文字）をそろえた文字
    param([string] $Text)
    return (([string]$Text).Normalize([System.Text.NormalizationForm]::FormKC) -replace '[\s↵]', '').ToUpperInvariant()
}

function Set-DiffTags {
    #     First 番目からの差分に分類（Tag）を付ける
    #       表記    値・数式・コメント・図形・ヘッダーなどの変更のうち、全角・半角、空白・改行、英字の大文字・小文字だけが違うもの
    #       版情報  改訂履歴のシートの変更と、版数・更新日・更新者などの欄（左隣の見出しで判断。表の中の行は除く）の値の変更、
    #               ヘッダー・フッターの版数・日付だけの変更
    param($OldBook, $NewBook, [int] $First)
    for ($i = $First; $i -lt $script:Diffs.Count; $i++) {
        $d = $script:Diffs[$i]
        $tag = ''
        if ($d.Kind -ne 'シート' -and $d.Sheet -match $HistorySheet) { $tag = '版情報' }
        elseif (@('値', '数式') -contains $d.Kind -and (($d.NewCell -and $NewBook.Contains($d.Sheet) -and (Test-BookkeepingCell $NewBook[$d.Sheet] $d.NewCell)) -or
                ($d.OldCell -and $OldBook.Contains($d.OldSheet) -and (Test-BookkeepingCell $OldBook[$d.OldSheet] $d.OldCell)))) { $tag = '版情報' }
        elseif ($d.Change -eq '変更' -and ($d.Kind -eq 'ヘッダー・フッター' -or ($d.Kind -eq '値' -and @('ヘッダー', 'フッター') -contains $d.Sheet -and (Test-WordPath $d.Path))) -and (Test-VersionTextOnly $d.Old $d.New)) { $tag = '版情報' }
        elseif ($d.Change -eq '変更' -and @('値', '数式', 'コメント', '図形', 'ヘッダー・フッター', '入力規則') -contains $d.Kind -and -not [string]::Equals($d.Old, $d.New, $ordinal) -and
                [string]::Equals((ConvertTo-NotationKey $d.Old), (ConvertTo-NotationKey $d.New), $ordinal)) { $tag = '表記' }
        if (-not $tag) { continue }
        $d.Tag = $tag
        foreach ($c in $d.Cells) { $c.Tag = $tag }
        if ($tag -eq '表記') { $d.Detail += '（表記のみ）' } else { $d.Detail += '（版情報）' }
    }
}

function Test-VersionTextOnly {
    #     2 つの文字が、版数（第1.0版・Ver.1.0・版数 1.0 など）と日付のほかは同じか
    param([string] $Old, [string] $New)
    $bare = { param([string] $Text) [regex]::Replace($Text.Normalize([System.Text.NormalizationForm]::FormKC), '\d{4}\s*[/\-.年]\s*\d{1,2}\s*[/\-.月]\s*\d{1,2}\s*日?|(?:第\s*)?\d+(?:\.\d+)*\s*版|版数?\s*:?\s*\d+(?:\.\d+)*|(?<![A-Za-z])(?:Version|Ver|Rev|V)[.:\s]*\d+(?:\.\d+)*', '#', 'IgnoreCase') }
    return [string]::Equals((& $bare $Old), (& $bare $New), $ordinal)
}

function Remove-IgnoredDiffs {
    #     First 番目からの差分のうち、-Ignore の分類のもの（「設定」は、入力規則・ヘッダー・フッターなどの種類のもの）を外す
    param([int] $First)
    if (-not $Ignore) { return }
    for ($i = $script:Diffs.Count - 1; $i -ge $First; $i--) {
        $tag = ''
        if ($Ignore -contains $script:Diffs[$i].Tag) { $tag = $script:Diffs[$i].Tag }
        elseif ($Ignore -contains '設定' -and $script:SettingKinds -contains $script:Diffs[$i].Kind) { $tag = '設定' }
        if (-not $tag) { continue }
        $script:IgnoredCounts[$tag]++
        $script:Diffs.RemoveAt($i)
    }
}

# ---------------------------------------------------------------- 改訂履歴の記載漏れ（-CheckHistory）


function Test-HistoryTerm {
    #     改訂履歴と突き合わせる語として使えるか（1 文字のもの、数字・日付・記号だけのものは使わない）
    param([string] $Text)
    if (-not $Text) { return $false }
    $t = $Text.Trim()
    if ($t.Length -lt 2) { return $false }
    if ($t -match '^[\d\s.,:/+%年月日()（）-]+$') { return $false }
    if ($t -match '^[\p{P}\p{S}\s○◯●×✓]+$') { return $false }
    return $true
}

function Get-RowLabelTerms {
    #     行を表す語として、左から 2 つの語を返す（例: 合計金額 / TOTAL_AMOUNT）
    param($Row)
    $terms = New-Object System.Collections.Generic.List[string]
    if (-not $Row) { return , $terms }
    foreach ($c in ($Row.V.Keys | Sort-Object { Get-ColumnIndex $_ })) {
        if (Test-HistoryTerm $Row.V[$c]) {
            $terms.Add($Row.V[$c].Trim())
            if ($terms.Count -ge 2) { break }
        }
    }
    return , $terms
}

function Get-ColumnHeaderText {
    #     セルの列の見出しを返す。上の行へたどり、数値のセルが無く文字のセルが 2 つ以上ある最初の行を見出しの行とみなす
    param($Sheet, [string] $Col, [int] $Row)
    for ($r = $Row - 1; $r -ge 1; $r--) {
        $data = $Sheet.Rows["$r"]
        if (-not $data -or $data.V.Count -lt 2) { continue }
        if (@($data.V.Values | Where-Object { $_ -match '^\s*-?[\d.,]+\s*$|^\s*\d{4}[/-]\d{1,2}[/-]\d{1,2}' }).Count -gt 0) { continue }
        if ($data.V.ContainsKey($Col) -and $data.V[$Col].Trim()) { return $data.V[$Col].Trim() }
        return $null
    }
    return $null
}

# 版を上げるたびに変わる欄（表紙やシートの上部の版数・更新日・更新者など）の見出し。改訂内容としては扱わない
$script:BookkeepingLabel = '^(版数|版|改訂版数|バージョン|Version|Ver\.?|Rev\.?|改版番号|作成日|更新日|最終更新日|改訂日|改版日|発行日|作成者|更新者|最終更新者|改訂者|承認者|承認日)$'
$script:HistoryDrafts = New-Object System.Collections.Generic.List[object]

function Test-BookkeepingCell {
    #     版数・更新日・更新者などの欄のセルか（同じ行で左にある、いちばん近い値を見出しとみなす）。
    #     表の中の行（テーブル定義書の「更新者」のカラムの行など。Test-TableRow）は、版を上げるたびに変わる欄ではないので除く
    param($Sheet, [string] $Cell)
    $m = [regex]::Match([string]$Cell, '^([A-Z]+)(\d+)$')
    if (-not $m.Success -or -not $Sheet) { return $false }
    $row = $Sheet.Rows[$m.Groups[2].Value]
    if (-not $row) { return $false }
    $col = Get-ColumnIndex $m.Groups[1].Value
    $left = $null; $leftAt = 0   # 左にある、いちばん近い値の列
    foreach ($c in $row.V.Keys) {
        $i = $columnNumbers[$c]
        if ($null -eq $i) { $i = Get-ColumnIndex $c; $columnNumbers[$c] = $i }
        if ($i -lt $col -and $i -gt $leftAt) { $left = $c; $leftAt = $i }
    }
    if (-not $left) { return $false }
    if ((ConvertTo-Label $row.V[$left]) -notmatch $script:BookkeepingLabel) { return $false }
    # 表紙やシートの上部の欄は、「作成者 | 山田 | 作成日 | 2026/10/01」のように 1 行に見出しが 2 つ以上並ぶことが多い。見出しが 1 つの行だけ、表の中の行かを調べる
    if (@($row.V.Values | Where-Object { (ConvertTo-Label $_) -match $script:BookkeepingLabel }).Count -ge 2) { return $true }
    return -not (Test-TableRow $Sheet $left ([int]$m.Groups[2].Value))
}

function Test-TableRow {
    #     Col 列・Row 行の見出しのセルが、表の中の行にあるか。上の行へたどり、その列に値があって、
    #     数値・日付でないセルが 3 つ以上ある行（表の見出しの行や、表の中の行）があれば、表の中とみなす。
    #     その列の値が版数・更新日などの見出しの行（表紙やシートの上部で「作成者」「更新者」と縦に並ぶ欄）は飛ばす
    param($Sheet, [string] $Col, [int] $Row)
    for ($r = $Row - 1; $r -ge 1; $r--) {
        $data = $Sheet.Rows["$r"]
        if (-not $data) { continue }
        $text = $data.V[$Col]
        if (-not $text -or (ConvertTo-Label $text) -match $script:BookkeepingLabel) { continue }
        if (@($data.V.Values | Where-Object { $_ -notmatch '^\s*-?[\d.,]+\s*$|^\s*\d{4}[/-]\d{1,2}[/-]\d{1,2}' }).Count -ge 3) { return $true }
    }
    return $false
}

function Get-ChangeGroups {
    #     改訂履歴のシート以外の変更（値・数式・行・列・シートと、図形・画像・入力規則・ヘッダーなど）を、行（列・シートの変更はそれぞれ 1 件、図形・画像・入力規則などはシートごとに 1 件）ごとにまとめ、
    #     行を表す語（改訂履歴と突き合わせる語）と、改訂履歴に書く文をつくる。版数・更新日などの欄の変更は除く。
    #     返り値: [ordered] キー → @{ Sheet; OldSheet; NewCell; OldCell; Terms; Label; Texts }
    param($OldBook, $NewBook, $Diffs)

    $hist = @($NewBook.Keys | Where-Object { $_ -match $HistorySheet })[0]
    $groups = [ordered]@{}
    foreach ($d in $Diffs) {
        if ($d.Sheet -eq $hist -or $d.Tag -eq '版情報' -or @('値', '数式', '行', '列', 'シート', '画像', '図形', '入力規則', 'ヘッダー・フッター', 'リンク先', 'シートの表示') -notcontains $d.Kind) { continue }
        $useOld = $d.Change -eq '削除' -and $d.Kind -ne '値' -and $d.Kind -ne '数式'
        $sheetName = $d.Sheet
        $book = $NewBook
        if ($useOld) { $sheetName = $d.OldSheet; $book = $OldBook }
        $sheet = $book[$sheetName]
        if (($d.Kind -eq '値' -or $d.Kind -eq '数式') -and (Test-BookkeepingCell $sheet $d.Cell)) { continue }
        $m = [regex]::Match([string]$d.Cell, '^([A-Z]+)(\d+)')
        $col = $m.Groups[1].Value; $row = $m.Groups[2].Value
        $show = { param($t) if ($t) { Get-Short $t 30 } else { '（空）' } }
        switch ($d.Kind) {
            'シート' {
                $key = 'S|' + $sheetName
                $terms = @($d.Sheet)
                if ($d.Change -eq '名前変更') { $terms += $d.Old; $text = 'シート名を {0} → {1} に変更' -f $d.Old, $d.New }
                else { $text = 'シートを{0}' -f $d.Change }
                $label = ''
            }
            { @('画像', '図形', '入力規則', 'ヘッダー・フッター', 'リンク先', 'シートの表示') -contains $_ } {
                # 画面レイアウトのスクリーンショットの貼り替えなど。シート名を、改訂履歴と突き合わせる語にする
                $key = 'D|{0}|{1}' -f $useOld, $sheetName
                $terms = @($sheetName | Where-Object { Test-HistoryTerm $_ })
                $label = ''
                $text = '{0}を{1}' -f $d.Kind, $d.Change
                if ($d.Kind -eq 'シートの表示') { $text = 'シートを{0}に変更' -f ($d.New -replace '（.*$', '') }
            }
            '列' {
                $key = 'C|{0}|{1}|{2}|{3}' -f $useOld, $sheetName, $col, $row
                $first = @($sheet.Rows.Keys | Where-Object { [int]$_ -ge [int]$row -and $sheet.Rows[$_].V.ContainsKey($col) } | Sort-Object { [int]$_ })[0]
                $header = $null
                if ($first) { $header = $sheet.Rows[$first].V[$col] }
                $terms = @($header | Where-Object { Test-HistoryTerm $_ })
                $label = $header
                $text = '列を{0}' -f $d.Change
            }
            default {
                $key = 'R|{0}|{1}|{2}' -f $useOld, $sheetName, $row
                $data = $sheet.Rows[$row]
                # 行を表す語から、変わった値そのものは除く
                $rowTerms = Get-RowLabelTerms $data
                $terms = @($rowTerms | Where-Object { -not [string]::Equals($_, ([string]$d.New).Trim(), $ordinal) -and -not [string]::Equals($_, ([string]$d.Old).Trim(), $ordinal) })
                $header = $null
                # 見出しと値だけの行（表紙の「システム名 | 受注管理」など）は、左の見出しを項目名にする
                if ($d.Kind -ne '行' -and $data -and $data.V.Count -le 2) {
                    $left = @($data.V.Keys | Where-Object { (Get-ColumnIndex $_) -lt (Get-ColumnIndex $col) } | Sort-Object { Get-ColumnIndex $_ })
                    if ($left.Count -gt 0 -and (Test-HistoryTerm $data.V[$left[-1]])) { $header = $data.V[$left[-1]].Trim(); $terms = @($header) }
                }
                $label = ''
                if (-not $header) {
                    if ($terms.Count -gt 0) { $label = $terms[0] }
                    if ($terms.Count -gt 1) { $label += '（{0}）' -f $terms[1] }
                }
                if ($d.Kind -eq '行') { $text = '行を{0}' -f $d.Change }
                else {
                    if (-not $header) { $header = Get-ColumnHeaderText $sheet $col ([int]$row) }
                    if (-not $header) { $header = "$col 列" }
                    switch ($d.Change) {
                        '変更' {
                            if ($d.Kind -eq '数式') { $text = '{0}の数式を変更' -f $header }
                            else { $text = '{0}を {1} → {2} に変更' -f $header, (& $show $d.Old), (& $show $d.New) }
                        }
                        '追加' { $text = '{0}に「{1}」を追加' -f $header, (& $show $d.New) }
                        '削除' { $text = '{0}の「{1}」を削除' -f $header, (& $show $d.Old) }
                    }
                }
            }
        }
        if (-not $groups.Contains($key)) {
            $newCell = $d.Cell; $oldCell = $null
            if ($useOld) { $newCell = $null; $oldCell = $d.Cell }
            $groups[$key] = [pscustomobject]@{ Sheet = $d.Sheet; OldSheet = $d.OldSheet; NewCell = $newCell; OldCell = $oldCell; Terms = $terms; Label = $label; Texts = New-Object System.Collections.Generic.List[string] }
        }
        if ($text -and -not $groups[$key].Texts.Contains($text)) { $groups[$key].Texts.Add($text) }
    }
    return $groups
}

function Test-HistoryCoverage {
    #     改訂履歴のシートに追記・変更した行に、ほかのシートの変更が書かれているかを確かめる。
    #     書かれていない変更は、行（シート・列）ごとに「改訂履歴 / 記載なし」として、改訂履歴に書く文の下書きとともに出力する
    param($NewBook, $Diffs, $Groups)

    if ($Groups.Count -eq 0) { return }
    $hist = @($NewBook.Keys | Where-Object { $_ -match $HistorySheet })[0]
    if (-not $hist) {
        Add-Diff '' $null $null '改訂履歴' '記載なし' $null $null -DetailText ('改訂履歴のシートが見つかりません（-HistorySheet の「{0}」に一致する名前のシート）' -f $HistorySheet)
        return
    }
    # 改訂履歴の表に足した列は、省いた値も含めて、セルごとに見る
    $written = @($Diffs | ForEach-Object { if ($_.Cells) { $_.Cells } else { $_ } } | Where-Object { $_.Sheet -eq $hist -and ($_.Change -eq '追加' -or $_.Change -eq '変更') -and $_.New } | ForEach-Object { $_.New })
    if ($written.Count -eq 0) {
        $count = @($Groups.Values | ForEach-Object { $_.Texts.Count } | Measure-Object -Sum).Sum
        Add-Diff $hist $null $null '改訂履歴' '記載なし' $null $null -DetailText ('改訂履歴に追記がありません（ほかのシートの変更: {0} 件）' -f $count)
        return
    }
    $nfkc = [System.Text.NormalizationForm]::FormKC
    $historyText = ($written -join "`n").Normalize($nfkc).ToLowerInvariant()

    foreach ($g in $Groups.Values) {
        # 行を表す語が無い（数値だけの行など）変更は判定できないので出さない
        if ($g.Terms.Count -eq 0) { continue }
        $mentioned = $false
        foreach ($t in $g.Terms) { if ($historyText.Contains($t.Normalize($nfkc).ToLowerInvariant())) { $mentioned = $true; break } }
        if ($mentioned) { continue }
        $subject = $g.Sheet
        if ($g.Label) { $subject = '{0} {1}' -f $g.Sheet, $g.Label }
        $draft = '{0}: {1}' -f $subject, ($g.Texts -join '、')
        $script:OldSheetName = $g.OldSheet
        Add-Diff $g.Sheet $g.NewCell $g.OldCell '改訂履歴' '記載なし' $null $draft -DetailText ('改訂履歴に記載が見当たりません: ' + $draft)
        $script:OldSheetName = $null
    }
}

# ---------------------------------------------------------------- 比べるファイルの組み合わせ


# ---------------------------------------------------------------- グラフィカルな差分（-OutHtml）


$script:HtmlBooks = $null   # いま比べている組の、旧と新のシート（@{ Old; New }）
$script:HtmlAlign = @{}     # いま比べている組の、新のシート名 → 対応付けた旧と新の行・列の組
$script:HtmlParts = @{}     # ファイル名 → 差分の画面に入れるシートの中身（ConvertTo-BookHtmlPart）

function Read-SheetShapes {
    #     シートの図形・画像・グラフの位置（左上のセルと、右下のセルまたは大きさ。ピクセル）と文字。線（コネクター）は除く。
    #     画像は中身の要約（Img）とパーツ名（Media）、グループは中の図形・画像（Children: Name・Kind・Text・Img・Media・Box（グループの中での位置の割合））も
    param($Package, [string] $SheetPart, [hashtable] $Images = @{})
    $shapes = New-Object System.Collections.Generic.List[object]
    $items = Read-SheetDrawingItems $Package $SheetPart $Images -Figures
    foreach ($it in $items) {
        if ($it.Group -or $it.Kind -eq 'cxnSp') { continue }
        $shape = [ordered]@{ Name = $it.Name; Kind = $it.Kind; Text = $it.Text }
        foreach ($p in $it.Anchor.PSObject.Properties) { $shape[$p.Name] = $p.Value }
        $shape.Img = $it.Hash
        $shape.Media = $it.Media
        $shape.Children = @()
        if ($it.Kind -eq 'grpSp') {
            $kids = @($items | Where-Object { $_.Path.StartsWith($it.Path + '/') -and $_.Box -and $_.Kind -ne 'grpSp' -and $_.Kind -ne 'cxnSp' })
            $shape.Children = @($kids | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Kind = $_.Kind; Text = $_.Text; Img = $_.Hash; Media = $_.Media; Box = $_.Box } })
            # 中の位置がわからないときは、中の文字をグループの文字にする
            if ($kids.Count -eq 0) { $shape.Text = (@($items | Where-Object { $_.Path.StartsWith($it.Path + '/') -and $_.Text } | ForEach-Object { $_.Text })) -join "`n" }
        }
        $shapes.Add([pscustomobject]$shape)
    }
    return , $shapes
}

function Read-SheetLayout {
    #     xlsx のシートごとの列幅（ピクセル。非表示は 0）・行の高さ（ピクセル。非表示は 0）・結合セル・図形。読めないブック（.xls など）は空
    param([string] $FilePath)
    $layout = @{}
    if (-not $FilePath -or @('.xlsx', '.xlsm') -notcontains [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()) { return $layout }
    try {
        $pkg = Open-ZipPackage $FilePath
        try {
            $parts = Get-WorkbookSheetParts $pkg
            $images = @{}
            foreach ($name in $parts.Sheets.Keys) {
                $doc = Read-PartXml -Package $pkg -PartName $parts.Sheets[$name]
                if (-not $doc) { continue }
                $default = 8.43
                $fmt = $doc.SelectSingleNode("/*/*[local-name()='sheetFormatPr']")
                if ($fmt -and $fmt.GetAttribute('defaultColWidth')) { $v = 0.0; if ([double]::TryParse($fmt.GetAttribute('defaultColWidth'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { $default = $v } }
                $widths = @{}
                foreach ($c in $doc.SelectNodes("/*/*[local-name()='cols']/*[local-name()='col']")) {
                    $w = $default
                    $v = 0.0
                    if ([double]::TryParse($c.GetAttribute('width'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { $w = $v }
                    $px = [int][math]::Round($w * 7 + 5)
                    if ($c.GetAttribute('hidden') -eq '1' -or $c.GetAttribute('hidden') -eq 'true') { $px = 0 }
                    # 最後の列までまとめて指定した <col max="16384"> などは、使う範囲だけにする
                    $max = [math]::Min([int]$c.GetAttribute('max'), 1024)
                    for ($i = [int]$c.GetAttribute('min'); $i -le $max; $i++) { $widths[$i] = $px }
                }
                $merges = @($doc.SelectNodes("/*/*[local-name()='mergeCells']/*[local-name()='mergeCell']") | ForEach-Object { $_.GetAttribute('ref') })
                # 行の高さ（ポイント → ピクセル）。既定と同じ高さの行は入れない
                $rowPt = 15.0
                if ($fmt -and $fmt.GetAttribute('defaultRowHeight')) { $v = 0.0; if ([double]::TryParse($fmt.GetAttribute('defaultRowHeight'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { $rowPt = $v } }
                $rowPx = [int][math]::Round($rowPt * 4 / 3)
                $heights = @{}
                foreach ($row in $doc.SelectNodes("/*/*[local-name()='sheetData']/*[local-name()='row'][@ht or @hidden]")) {
                    $r = 0
                    if (-not [int]::TryParse($row.GetAttribute('r'), [ref]$r)) { continue }
                    $hidden = $row.GetAttribute('hidden')
                    if ($hidden -eq '1' -or $hidden -eq 'true') { $heights[$r] = 0; continue }
                    $v = 0.0
                    if ([double]::TryParse($row.GetAttribute('ht'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) {
                        $h = [int][math]::Round($v * 4 / 3)
                        if ($h -ne $rowPx) { $heights[$r] = $h }
                    }
                }
                $shapes = Read-SheetShapes $pkg $parts.Sheets[$name] $images
                $layout[$name] = [pscustomobject]@{ Default = [int][math]::Round($default * 7 + 5); Widths = $widths; Merges = $merges; RowDefault = $rowPx; Heights = $heights; Shapes = $shapes }
            }
        }
        finally { $pkg.Zip.Dispose() }
    }
    catch { Write-Verbose ("{0}: 列幅・結合セルを読めませんでした: {1}" -f [System.IO.Path]::GetFileName($FilePath), $_.Exception.Message) }
    return $layout
}

function Add-JsonText {
    #     文字を JSON の文字列として足す（HTML の中に置くので < > & も逃がす）
    param([System.Text.StringBuilder] $Builder, $Text)
    if ($null -eq $Text) { [void]$Builder.Append('null'); return }
    if (-not $script:JsonEscape.IsMatch([string]$Text)) { [void]$Builder.Append('"').Append([string]$Text).Append('"'); return }
    $escaped = $script:JsonEscape.Replace([string]$Text, [System.Text.RegularExpressions.MatchEvaluator]{ param($m) '\u{0:x4}' -f [int][char]$m.Value })
    [void]$Builder.Append('"').Append($escaped).Append('"')
}
# JSON の文字列で逃がす文字（" と \ も \u の形にする）
$script:JsonEscape = New-Object System.Text.RegularExpressions.Regex('[\x00-\x1f"\\<>&\u2028\u2029]')

function Add-SheetJson {
    #     シートの値（行・列 → 文字）と列幅・結合セル
    param([System.Text.StringBuilder] $Builder, $Sheet, $Layout)
    if ($null -eq $Sheet) { [void]$Builder.Append('null'); return }
    $maxRow = 0; $maxCol = 0
    [void]$Builder.Append('{"c":{')
    # セルの数が多いので、関数の呼び出しを減らす（列番号は列ごとに 1 回だけ求め、逃がす文字が無ければそのまま足す）
    $colIndex = @{}
    $first = $true
    foreach ($rowKey in $Sheet.Rows.Keys) {
        $r = [int]$rowKey
        $row = $Sheet.Rows[$rowKey]
        $cols = New-Object System.Collections.Generic.List[string]
        foreach ($k in $row.V.Keys) { $cols.Add($k) }
        foreach ($k in $row.F.Keys) { if (-not $row.V.ContainsKey($k)) { $cols.Add($k) } }
        if ($cols.Count -gt 0 -and $r -gt $maxRow) { $maxRow = $r }
        foreach ($colKey in $cols) {
            $c = $colIndex[$colKey]
            if ($null -eq $c) { $c = Get-ColumnIndex $colKey; $colIndex[$colKey] = $c; if ($c -gt $maxCol) { $maxCol = $c } }
            $text = $row.V[$colKey]
            if ($null -eq $text) { $text = $row.F[$colKey]; if (-not $text.StartsWith('=')) { $text = '=' + $text } }
            if (-not $first) { [void]$Builder.Append(',') }
            $first = $false
            [void]$Builder.Append('"').Append($r).Append(',').Append($c).Append('":')
            if ($script:JsonEscape.IsMatch($text)) { Add-JsonText $Builder $text }
            else { [void]$Builder.Append('"').Append($text).Append('"') }
        }
    }
    [void]$Builder.Append('},"w":{')
    if ($Layout) {
        [void]$Builder.Append((@($Layout.Widths.Keys | Sort-Object | ForEach-Object { '"{0}":{1}' -f $_, $Layout.Widths[$_] }) -join ','))
    }
    [void]$Builder.Append('},"m":[')
    if ($Layout) { [void]$Builder.Append((@($Layout.Merges | ForEach-Object { '"{0}"' -f $_ }) -join ',')) }
    $default = 64
    if ($Layout) { $default = $Layout.Default }
    [void]$Builder.Append(('],"rows":{0},"cols":{1},"def":{2}' -f $maxRow, $maxCol, $default))
    # Word の本文などは、セルの中で文字を折り返して表示する
    if ($Layout -and $Layout.PSObject.Properties['Wrap'] -and $Layout.Wrap) { [void]$Builder.Append(',"wrap":1') }
    # 行の高さ（既定と違う行・非表示は 0）と図形
    $rowDefault = 20
    if ($Layout -and $Layout.RowDefault) { $rowDefault = $Layout.RowDefault }
    [void]$Builder.Append((',"dh":{0},"h":{{' -f $rowDefault))
    if ($Layout -and $Layout.Heights) { [void]$Builder.Append((@($Layout.Heights.Keys | Sort-Object | ForEach-Object { '"{0}":{1}' -f $_, $Layout.Heights[$_] }) -join ',')) }
    [void]$Builder.Append('},"sh":[')
    if ($Layout -and $Layout.Shapes) {
        $firstShape = $true
        foreach ($sh in $Layout.Shapes) {
            if (-not $firstShape) { [void]$Builder.Append(',') }
            $firstShape = $false
            [void]$Builder.Append('{"n":'); Add-JsonText $Builder $sh.Name
            [void]$Builder.Append(',"k":'); Add-JsonText $Builder $sh.Kind
            [void]$Builder.Append(',"t":'); Add-JsonText $Builder $sh.Text
            foreach ($p in @('R1', 'C1', 'OX', 'OY', 'R2', 'C2', 'EX', 'EY', 'W', 'H')) {
                if ($sh.PSObject.Properties[$p]) { [void]$Builder.Append((',"{0}":{1}' -f $p.ToLowerInvariant(), [int]$sh.$p)) }
            }
            # 画像の中身の要約（差分の画面に画像を入れたシートは、その画像を表示する）と、グループの中の図形・画像（グループの中での位置の割合）
            if ($sh.PSObject.Properties['Img'] -and $sh.Img) { [void]$Builder.Append(',"img":'); Add-JsonText $Builder $sh.Img }
            if ($sh.PSObject.Properties['Children'] -and @($sh.Children).Count -gt 0) {
                $inv = [System.Globalization.CultureInfo]::InvariantCulture
                [void]$Builder.Append(',"ch":[')
                [void]$Builder.Append((@($sh.Children | ForEach-Object {
                                $kid = New-Object System.Text.StringBuilder
                                [void]$kid.Append('{"n":'); Add-JsonText $kid $_.Name
                                [void]$kid.Append(',"k":'); Add-JsonText $kid $_.Kind
                                [void]$kid.Append(',"t":'); Add-JsonText $kid $_.Text
                                if ($_.Img) { [void]$kid.Append(',"img":'); Add-JsonText $kid $_.Img }
                                foreach ($p in @(@('fx', $_.Box.X), @('fy', $_.Box.Y), @('fw', $_.Box.W), @('fh', $_.Box.H))) { [void]$kid.Append((',"{0}":' -f $p[0])).Append(([double]$p[1]).ToString('0.####', $inv)) }
                                [void]$kid.Append('}')
                                $kid.ToString()
                            }) -join ','))
                [void]$Builder.Append(']')
            }
            [void]$Builder.Append('}')
        }
    }
    [void]$Builder.Append(']}')
}

function Add-ImageNeeds {
    #     差分の画面に入れる画像（ブックのパス・パーツ名・中身の要約）を足す（シートの図形とグループの中の画像）
    param($Needs, [string] $Path, $Shapes)
    # New-Object で作った一覧に @() を使うと PowerShell 7.4 で例外になるため、foreach で回す
    foreach ($sh in $Shapes) {
        if ($sh.Img -and $sh.Media) { $Needs.Add([pscustomobject]@{ Path = $Path; Media = $sh.Media; Hash = $sh.Img }) }
        foreach ($x in $sh.Children) { if ($x.Img -and $x.Media) { $Needs.Add([pscustomobject]@{ Path = $Path; Media = $x.Media; Hash = $x.Img }) } }
    }
}

function Add-ImageJson {
    #     差分の画面に入れる画像（中身の要約 → data: の URL）を JSON のオブジェクトの中身として足す。同じ画像は 1 つだけ入れ、
    #     合わせて MaxBytes を超える分と、ブラウザーで表示できない形式（EMF など）は入れない。戻り値: 入れなかった画像の数
    param([System.Text.StringBuilder] $Builder, $Needs, [long] $MaxBytes = 40MB)
    $types = @{ '.png' = 'image/png'; '.jpg' = 'image/jpeg'; '.jpeg' = 'image/jpeg'; '.gif' = 'image/gif'; '.bmp' = 'image/bmp'; '.svg' = 'image/svg+xml'; '.webp' = 'image/webp' }
    $done = @{}; $total = 0L; $skipped = 0; $first = $true
    foreach ($group in @($Needs | Group-Object Path)) {
        $pkg = $null
        try { $pkg = Open-ZipPackage $group.Name }
        catch { $skipped += @($group.Group | Where-Object { -not $done.ContainsKey($_.Hash) } | ForEach-Object Hash | Sort-Object -Unique).Count; continue }
        try {
            foreach ($need in $group.Group) {
                if ($done.ContainsKey($need.Hash)) { continue }
                $done[$need.Hash] = $true
                $type = $types[[System.IO.Path]::GetExtension($need.Media).ToLowerInvariant()]
                $entry = Get-PackageEntry -Package $pkg -PartName $need.Media
                if (-not $type -or -not $entry -or $total + $entry.Length -gt $MaxBytes) { $skipped++; continue }
                $ms = New-Object System.IO.MemoryStream
                $st = $entry.Open()
                try { $st.CopyTo($ms) } finally { $st.Dispose() }
                $total += $entry.Length
                if (-not $first) { [void]$Builder.Append(',') }
                $first = $false
                [void]$Builder.Append('"').Append($need.Hash).Append('":"data:').Append($type).Append(';base64,').Append([Convert]::ToBase64String($ms.ToArray())).Append('"')
            }
        }
        finally { $pkg.Zip.Dispose() }
    }
    return $skipped
}

function ConvertTo-BookHtmlPart {
    #     1 組のブックの、差分の画面に入れるシートの中身（JSON の配列の中身）と、画像（Add-ImageNeeds）。比べた直後に組ごとに作る
    #     Books: 旧と新のシート（@{ Old; New }）。Diffs: その組の差分。行・列の対応付けは $script:HtmlAlign（新のシート名 → 行・列の組）
    param($Books, $Diffs, [string] $OldPath, [string] $NewPath)
    $json = New-Object System.Text.StringBuilder
    $needs = New-Object System.Collections.Generic.List[object]
    if (Test-WordPath $NewPath) { $oldLayout = Get-WordLayout $Books.Old; $newLayout = Get-WordLayout $Books.New }
    else { $oldLayout = Read-SheetLayout $OldPath; $newLayout = Read-SheetLayout $NewPath }
    # 名前を変えたシート（新の名前 → 旧の名前）
    $renamed = @{}
    foreach ($d in @($Diffs | Where-Object { $_.Kind -eq 'シート' -and $_.Change -eq '名前変更' })) { $renamed[$d.New] = $d.Old }
    $sheets = New-Object System.Collections.Generic.List[object]
    foreach ($name in $Books.New.Keys) {
        $oldName = $null
        if ($Books.Old.Contains($name)) { $oldName = $name } elseif ($renamed.ContainsKey($name)) { $oldName = $renamed[$name] }
        $sheets.Add([pscustomobject]@{ New = $name; Old = $oldName })
    }
    $usedOld = @{}
    foreach ($x in $sheets) { if ($x.Old) { $usedOld[$x.Old] = $true } }
    foreach ($name in $Books.Old.Keys) { if (-not $usedOld.ContainsKey($name)) { $sheets.Add([pscustomobject]@{ New = $null; Old = $name }) } }
    # 図形・画像の差分のあるシートは、画像も入れる（ほかのシートの画像は場所だけを示す。HTML を大きくしないため）
    $layoutNew = @{}; $layoutOld = @{}
    foreach ($d in $Diffs) {
        if ($d.Kind -ne '画像' -and $d.Kind -ne '図形') { continue }
        if ($d.Sheet) { $layoutNew[$d.Sheet] = $true }
        if ($d.OldSheet) { $layoutOld[$d.OldSheet] = $true }
    }
    foreach ($x in $sheets) {
        if ($x.New -and $layoutNew.ContainsKey($x.New) -and $newLayout[$x.New]) { Add-ImageNeeds $needs $NewPath $newLayout[$x.New].Shapes }
        if ($x.Old -and $layoutOld.ContainsKey($x.Old) -and $oldLayout[$x.Old]) { Add-ImageNeeds $needs $OldPath $oldLayout[$x.Old].Shapes }
    }
    $firstSheet = $true
    foreach ($x in $sheets) {
        if (-not $firstSheet) { [void]$json.Append(',') }
        $firstSheet = $false
        [void]$json.Append('{"name":'); Add-JsonText $json $x.New
        [void]$json.Append(',"oldName":'); Add-JsonText $json $x.Old
        [void]$json.Append(',"new":'); Add-SheetJson $json $(if ($x.New) { $Books.New[$x.New] } else { $null }) $(if ($x.New) { $newLayout[$x.New] } else { $null })
        [void]$json.Append(',"oldSheet":'); Add-SheetJson $json $(if ($x.Old) { $Books.Old[$x.Old] } else { $null }) $(if ($x.Old) { $oldLayout[$x.Old] } else { $null })
        $align = $null
        if ($x.New -and $x.Old) { $align = $script:HtmlAlign[$x.New] }
        if ($align) {
            [void]$json.Append(',"rp":[' + ((@($align.Rows | ForEach-Object { '[{0},{1}]' -f $_[0], $_[1] })) -join ',') + ']')
            if ($null -ne $align.Cols) { [void]$json.Append(',"cp":[' + ((@($align.Cols | ForEach-Object { '[{0},{1}]' -f $_[0], $_[1] })) -join ',') + ']') }
        }
        [void]$json.Append('}')
    }
    return @{ Sheets = $json.ToString(); Needs = $needs }
}

function Export-DiffHtml {
    #     差分をシートの方眼のまま色付けして見る HTML（1 ファイル。外部のファイル・通信を使わない）
    param([string] $OutPath, $Summary)
    $template = Join-Path $PSScriptRoot 'compare-excel/viewer.html'
    if (-not (Test-Path -LiteralPath $template)) { throw "差分を見る HTML のひな形がありません（tools フォルダはまとめて配置してください）: $template" }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('{"old":'); Add-JsonText $sb $oldItem.FullName
    [void]$sb.Append(',"new":'); Add-JsonText $sb $newItem.FullName
    [void]$sb.Append(',"created":'); Add-JsonText $sb (Get-Date).ToString('yyyy/MM/dd HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
    [void]$sb.Append(',"files":[')
    $imageNeeds = New-Object System.Collections.Generic.List[object]
    $diffsByFile = @{}
    foreach ($d in $script:Diffs) {
        if (-not $diffsByFile.ContainsKey($d.File)) { $diffsByFile[$d.File] = New-Object System.Collections.Generic.List[object] }
        $diffsByFile[$d.File].Add($d)
    }
    $firstFile = $true
    foreach ($s in $Summary) {
        if (-not $firstFile) { [void]$sb.Append(',') }
        $firstFile = $false
        [void]$sb.Append('{"name":'); Add-JsonText $sb $s.File
        [void]$sb.Append(',"state":'); Add-JsonText $sb $s.State
        [void]$sb.Append(',"count":' + $s.Count)
        $fileDiffs = @()
        if ($diffsByFile.ContainsKey($s.File)) { $fileDiffs = $diffsByFile[$s.File].ToArray() }
        [void]$sb.Append(',"diffs":[')
        $firstDiff = $true
        foreach ($d in $fileDiffs) {
            if (-not $firstDiff) { [void]$sb.Append(',') }
            $firstDiff = $false
            [void]$sb.Append('{"s":'); Add-JsonText $sb $d.Sheet
            [void]$sb.Append(',"os":'); Add-JsonText $sb $d.OldSheet
            [void]$sb.Append(',"k":'); Add-JsonText $sb $d.Kind
            [void]$sb.Append(',"ch":'); Add-JsonText $sb $d.Change
            [void]$sb.Append(',"nc":'); Add-JsonText $sb $(if ($d.NewCell) { $d.NewCell } else { $null })
            [void]$sb.Append(',"oc":'); Add-JsonText $sb $(if ($d.OldCell) { $d.OldCell } else { $null })
            [void]$sb.Append(',"a":'); Add-JsonText $sb $d.Old
            [void]$sb.Append(',"b":'); Add-JsonText $sb $d.New
            [void]$sb.Append(',"d":'); Add-JsonText $sb $d.Detail
            if ($d.Tag) { [void]$sb.Append(',"t":'); Add-JsonText $sb $d.Tag }
            # 図形・画像の差分は、旧・新の図形の名前と画像の中身の要約（差分の画面で図形に印を付け、画像を比べる）
            if ($d.PSObject.Properties['Shape'] -and $d.Shape) {
                foreach ($f in @(@('sn', 'NewName'), @('so', 'OldName'), @('hb', 'NewImage'), @('ha', 'OldImage'))) {
                    if ($d.Shape[$f[1]]) { [void]$sb.Append((',"{0}":' -f $f[0])); Add-JsonText $sb $d.Shape[$f[1]] }
                }
            }
            [void]$sb.Append('}')
        }
        [void]$sb.Append('],"sheets":[')
        $part = $script:HtmlParts[$s.File]
        if ($part -and $s.State -eq '差分あり') {
            [void]$sb.Append($part.Sheets)
            $imageNeeds.AddRange($part.Needs)
        }
        [void]$sb.Append(']}')
    }
    [void]$sb.Append('],"img":{')
    $skipped = Add-ImageJson $sb $imageNeeds
    [void]$sb.Append(('}},"imgSkipped":{0}}}' -f $skipped))
    $html = [System.IO.File]::ReadAllText($template, (New-Object System.Text.UTF8Encoding($false)))
    # データを入れるのは script の中の 1 か所だけ（説明の文などにある同じ文字は置き換えない）
    $marker = 'var DATA = /*DIFF_DATA*/null;'
    $at = $html.IndexOf($marker)
    if ($at -lt 0) { throw "差分を見る HTML のひな形に、データを入れる場所（$marker）がありません: $template" }
    $html = $html.Substring(0, $at) + 'var DATA = ' + $sb.ToString() + ';' + $html.Substring($at + $marker.Length)
    $dir = Split-Path -Path $OutPath -Parent
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    [System.IO.File]::WriteAllText($OutPath, $html, (New-Object System.Text.UTF8Encoding($false)))
}

# ---------------------------------------------------------------- 差分の印を付けた写し（-OutMarkedDir）


# 印の塗りつぶしの色（Excel のセルのスタイル「どちらでもない」「良い」「悪い」と同じ色）と、入力時メッセージの見出し
$script:MarkKinds = [ordered]@{
    Changed = @{ Color = 'FFFFEB9C'; Title = '変更' }
    Added   = @{ Color = 'FFC6EFCE'; Title = '追加' }
    Deleted = @{ Color = 'FFFFC7CE'; Title = '削除' }
    Moved   = @{ Color = 'FFDDEBF7'; Title = '移動' }
}
# ワークシートの子要素のうち、dataValidations より後ろに置くもの（スキーマで順序が決まっている）
$script:AfterDataValidations = 'hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst'

function Get-DiffMarks {
    #     差分から、新のブックのシートごとに印を付けるセル・行・列と、セルを選んだときに出すメッセージを決める。
    #     返り値: シート名 → @{ Cells = 番地 →印; Rows = 行番号 → 印; Cols = 列 → 印 }（印: @{ Kind; Lines }）
    param($Diffs)

    $marks = @{}
    # 表から消した列は、消した値のセルごとに印を付ける
    foreach ($d in @($Diffs | ForEach-Object { if ($_.Cells -and $_.Change -eq '削除') { $_.Cells } else { $_ } })) {
        if (-not $d.Sheet -or -not $d.Cell) { continue }
        if (-not $marks.ContainsKey($d.Sheet)) { $marks[$d.Sheet] = @{ Cells = @{}; Rows = @{}; Cols = @{} } }
        $m = $marks[$d.Sheet]
        $table = $null; $keys = @(); $kind = $null; $line = $null
        switch ($d.Kind) {
            { $_ -eq '値' -or $_ -eq '数式' } {
                $table = $m.Cells; $keys = @($d.Cell)
                switch ($d.Change) {
                    '変更' { $kind = 'Changed'; $line = '変更前の{0}: {1}' -f $d.Kind, $d.Old }
                    '追加' { $kind = 'Added'; $line = '{0}を追加' -f $d.Kind }
                    '削除' { $kind = 'Deleted'; $line = '削除した{0}: {1}' -f $d.Kind, $d.Old }
                }
            }
            '行' {
                $table = $m.Rows; $keys = @([regex]::Match($d.Cell, '\d+').Value)
                if ($d.Change -eq '追加') { $kind = 'Added'; $line = '追加した行' }
                elseif ($d.Change -eq '移動') { $kind = 'Moved'; $line = '移動した行（旧 {0} 行目）' -f [regex]::Match($d.OldLocation, '\d+$').Value }
            }
            '列' {
                $table = $m.Cols; $keys = @([regex]::Match($d.Cell, '^[A-Z]+').Value)
                if ($d.Change -eq '追加') { $kind = 'Added'; $line = '追加した列' }
                # 表の列（AZ5:AZ20）は、その範囲のセルだけ
                $mm = [regex]::Match($d.Cell, '^([A-Z]+)(\d+):[A-Z]+(\d+)$')
                if ($mm.Success) { $table = $m.Cells; $keys = @([int]$mm.Groups[2].Value..[int]$mm.Groups[3].Value | ForEach-Object { $mm.Groups[1].Value + $_ }) }
            }
            '連番' {
                # 範囲（A20:A26）か、移動した行の番号のセル 1 つ（A5）
                $mm = [regex]::Match($d.Cell, '^([A-Z]+)(\d+)(?::[A-Z]+(\d+))?$')
                if ($mm.Success) {
                    $table = $m.Cells; $kind = 'Changed'; $line = $d.Detail
                    $end = $mm.Groups[2].Value
                    if ($mm.Groups[3].Success) { $end = $mm.Groups[3].Value }
                    $keys = @([int]$mm.Groups[2].Value..[int]$end | ForEach-Object { $mm.Groups[1].Value + $_ })
                }
            }
        }
        if (-not $kind) { continue }
        foreach ($k in $keys) {
            if (-not $table.ContainsKey($k)) { $table[$k] = @{ Kind = $kind; Lines = New-Object System.Collections.Generic.List[string] } }
            elseif ($table[$k].Kind -ne $kind) { $table[$k].Kind = 'Changed' }   # 追加と削除が重なったセルなどは「変更」
            $table[$k].Lines.Add($line)
        }
    }
    return $marks
}

function Set-TagAttribute {
    #     要素の開始タグ（文字列の先頭のタグ）の属性を設定する。無ければ足す
    param([string] $Element, [string] $Name, [string] $Value)
    $end = $Element.IndexOf('>')
    $tag = $Element.Substring(0, $end + 1)
    $rest = $Element.Substring($end + 1)
    $rx = New-Object System.Text.RegularExpressions.Regex(('\s{0}="[^"]*"' -f [regex]::Escape($Name)))
    if ($rx.IsMatch($tag)) { $tag = $rx.Replace($tag, (' {0}="{1}"' -f $Name, $Value), 1) }
    elseif ($tag.EndsWith('/>')) { $tag = $tag.Substring(0, $tag.Length - 2) + (' {0}="{1}"/>' -f $Name, $Value) }
    else { $tag = $tag.Substring(0, $tag.Length - 1) + (' {0}="{1}">' -f $Name, $Value) }
    return $tag + $rest
}

function Get-TagAttribute {
    param([string] $Element, [string] $Name)
    $end = $Element.IndexOf('>')
    $m = [regex]::Match($Element.Substring(0, $end + 1), ('\s{0}="([^"]*)"' -f [regex]::Escape($Name)))
    if ($m.Success) { return $m.Groups[1].Value }
    return $null
}

function Add-CountedChildren {
    #     <fills count="2">…</fills> のような要素の末尾に子要素を足し、count を直す。返り値: @(新しい XML, 足す前の子要素の数)
    param([string] $Xml, [string] $Prefix, [string] $Name, [string] $Child, [string[]] $NewItems)

    $rx = New-Object System.Text.RegularExpressions.Regex(('<{0}{1}\b[^>]*?(?:/>|>(.*?)</{0}{1}>)' -f $Prefix, $Name), [System.Text.RegularExpressions.RegexOptions]::Singleline)
    $m = $rx.Match($Xml)
    if (-not $m.Success) { throw "styles.xml に $Name がありません" }
    $count = ([regex]::Matches($m.Groups[1].Value, ('<{0}{1}\b' -f $Prefix, $Child))).Count
    $element = $m.Value
    if ($element.EndsWith('/>') -and $m.Groups[1].Length -eq 0 -and -not $element.Contains('</')) {
        $element = $element.Substring(0, $element.Length - 2) + ('></{0}{1}>' -f $Prefix, $Name)
    }
    $close = '</{0}{1}>' -f $Prefix, $Name
    $element = $element.Substring(0, $element.Length - $close.Length) + ($NewItems -join '') + $close
    $element = Set-TagAttribute $element 'count' ($count + $NewItems.Count)
    return @(($Xml.Substring(0, $m.Index) + $element + $Xml.Substring($m.Index + $m.Length)), $count)
}

function ConvertTo-Sqref {
    #     セルの番地の一覧を、同じ行で隣り合うものを範囲にまとめた sqref（"A5:F5 H5"）にする
    param($Refs)
    $cells = @($Refs | ForEach-Object {
        $m = [regex]::Match($_, '^([A-Z]+)(\d+)$')
        [pscustomobject]@{ Row = [int]$m.Groups[2].Value; Col = (Get-ColumnIndex $m.Groups[1].Value) }
    } | Sort-Object Row, Col)
    $parts = @()
    $i = 0
    while ($i -lt $cells.Count) {
        $j = $i
        while ($j + 1 -lt $cells.Count -and $cells[$j + 1].Row -eq $cells[$i].Row -and $cells[$j + 1].Col -eq $cells[$j].Col + 1) { $j++ }
        $ref = (ConvertTo-ColumnName $cells[$i].Col) + $cells[$i].Row
        if ($j -gt $i) { $ref += ':' + (ConvertTo-ColumnName $cells[$j].Col) + $cells[$j].Row }
        $parts += $ref
        $i = $j + 1
    }
    return ($parts -join ' ')
}

function Get-SqrefAreas {
    #     sqref（"A1:B5 D7"）を、行・列の範囲の一覧にする
    param([string] $Sqref)
    $areas = @()
    foreach ($part in ($Sqref -split '\s+')) {
        $m = [regex]::Match($part, '^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$')
        if (-not $m.Success) { continue }
        $c0 = Get-ColumnIndex $m.Groups[1].Value; $r0 = [int]$m.Groups[2].Value
        $c1 = $c0; $r1 = $r0
        if ($m.Groups[3].Success) { $c1 = Get-ColumnIndex $m.Groups[3].Value; $r1 = [int]$m.Groups[4].Value }
        $areas += , @([math]::Min($r0, $r1), [math]::Max($r0, $r1), [math]::Min($c0, $c1), [math]::Max($c0, $c1))
    }
    return , $areas
}

function Get-MarkStyle {
    #     元のスタイル番号と印の種類から、印を付けたスタイルの番号を返す（無ければ割り当てる）
    param($State, [int] $Style, [string] $Kind)
    $key = '{0}|{1}' -f $Style, $Kind
    if (-not $State.Map.ContainsKey($key)) {
        $State.Map[$key] = $State.Next
        $State.Order.Add(@($Style, $Kind))
        $State.Next++
    }
    return $State.Map[$key]
}

function Get-WorksheetInsertIndex {
    #     sheetData より後ろの、ワークシート直下の要素のうち、名前が Before（正規表現）に一致する最初の要素の位置を返す（無ければ </worksheet> の位置）。
    #     要素の中にある同じ名前の要素（データバーの cfRule の中の extLst、ユーザー設定のビューの中の pageMargins など）は見ない
    param([string] $Xml, [string] $Prefix, [string] $Before)
    $close = '</{0}sheetData>' -f $Prefix
    $start = $Xml.IndexOf($close, [System.StringComparison]::Ordinal) + $close.Length
    $tagRx = New-Object System.Text.RegularExpressions.Regex('<(/?)(?:[\w.-]+:)?([\w.-]+)(?:"[^"]*"|''[^'']*''|[^''">])*?(/?)>|<!--.*?-->|<\?.*?\?>', [System.Text.RegularExpressions.RegexOptions]::Singleline)
    $nameRx = New-Object System.Text.RegularExpressions.Regex(('^(?:{0})$' -f $Before))
    $depth = 0
    foreach ($m in $tagRx.Matches($Xml, $start)) {
        if (-not $m.Groups[2].Success) { continue }   # コメントなど
        if ($m.Groups[1].Value) {
            $depth--
            if ($depth -lt 0) { return $m.Index }     # </worksheet>
            continue
        }
        if ($depth -eq 0 -and $nameRx.IsMatch($m.Groups[2].Value)) { return $m.Index }
        if (-not $m.Groups[3].Value) { $depth++ }
    }
    return $Xml.LastIndexOf(('</{0}worksheet>' -f $Prefix), [System.StringComparison]::Ordinal)
}

function Add-SheetMarks {
    #     シートの XML のセルに印のスタイルを付け、印のメッセージを入力時メッセージ（データの入力規則）として足す。
    #     印を付けるセルが XML に無ければ、空のセルとして作る（値を削除したセルなど）
    param([string] $Xml, $Marks, $State)

    $px = [regex]::Match($Xml, '<(\w+:)?worksheet\b').Groups[1].Value
    $sd = [regex]::Match($Xml, ('<{0}sheetData\b[^>]*?(?:/>|>(.*?)</{0}sheetData>)' -f $px), [System.Text.RegularExpressions.RegexOptions]::Singleline)
    if (-not $sd.Success) { return $Xml }

    $cellsByRow = @{}
    foreach ($ref in $Marks.Cells.Keys) {
        $row = [regex]::Match($ref, '\d+$').Value
        if (-not $cellsByRow.ContainsKey($row)) { $cellsByRow[$row] = New-Object System.Collections.Generic.List[string] }
        $cellsByRow[$row].Add($ref)
    }
    $messages = @{}         # 番地 → 印（メッセージを出すセル）
    $seenRows = @{}
    $cellRx = New-Object System.Text.RegularExpressions.Regex(('<{0}c\b[^>]*?(?:/>|>.*?</{0}c>)' -f $px), [System.Text.RegularExpressions.RegexOptions]::Singleline)
    $rowRx = New-Object System.Text.RegularExpressions.Regex(('<{0}row\b[^>]*?(?:/>|>.*?</{0}row>)' -f $px), [System.Text.RegularExpressions.RegexOptions]::Singleline)

    $markCell = {
        param([string] $Cell, [string] $Ref, $Mark)
        $s = 0
        [void][int]::TryParse((Get-TagAttribute $Cell 's'), [ref]$s)
        $messages[$Ref] = $Mark
        return (Set-TagAttribute $Cell 's' (Get-MarkStyle $State $s $Mark.Kind))
    }
    $newCell = {
        param([string] $Ref, $Mark)
        $messages[$Ref] = $Mark
        return ('<{0}c r="{1}" s="{2}"/>' -f $px, $Ref, (Get-MarkStyle $State 0 $Mark.Kind))
    }

    $inner = $sd.Groups[1].Value
    $rowsXml = New-Object System.Collections.Generic.List[object]
    $allRows = $Marks.Cols.Count -gt 0
    foreach ($rm in $rowRx.Matches($inner)) {
        $rowXml = $rm.Value
        $r = Get-TagAttribute $rowXml 'r'
        if (-not $r) { return $Xml }   # 行番号を省略したシートは、位置が確かでないので印を付けない
        $seenRows[$r] = $true
        $rowMark = $Marks.Rows[$r]
        if (-not $allRows -and -not $rowMark -and -not $cellsByRow.ContainsKey($r)) {
            # 印を付けない行はそのまま（作る行を正しい位置に入れるため、位置だけ覚えておく）
            $rowsXml.Add([pscustomobject]@{ Row = [int]$r; Xml = $rowXml; Index = $rm.Index; Length = $rm.Length })
            continue
        }
        $found = @{}
        $endTag = $rowXml.IndexOf('>')
        if (-not $rowXml.Substring(0, $endTag + 1).EndsWith('/>')) {
            $rowXml = $cellRx.Replace($rowXml, {
                param($cm)
                $ref = Get-TagAttribute $cm.Value 'r'
                if (-not $ref) { return $cm.Value }
                $found[$ref] = $true
                $mark = $Marks.Cells[$ref]
                if (-not $mark) { $mark = $rowMark }
                if (-not $mark) { $mark = $Marks.Cols[[regex]::Match($ref, '^[A-Z]+').Value] }
                if (-not $mark) { return $cm.Value }
                return (& $markCell $cm.Value $ref $mark)
            })
        }
        # 印を付けるセルが無ければ作り、列の順に入れる
        $missing = @()
        if ($cellsByRow.ContainsKey($r)) { $missing = @($cellsByRow[$r] | Where-Object { -not $found.ContainsKey($_) }) }
        if ($missing.Count -gt 0) {
            $rowXml = [regex]::Replace($rowXml, '\sspans="[^"]*"', '')
            $tagEnd = $rowXml.IndexOf('>')
            if ($rowXml.Substring(0, $tagEnd + 1).EndsWith('/>')) {
                $rowXml = $rowXml.Substring(0, $tagEnd - 1) + ('></{0}row>' -f $px)
                $tagEnd = $rowXml.IndexOf('>')
            }
            $startTag = $rowXml.Substring(0, $tagEnd + 1)
            $close = '</{0}row>' -f $px
            $cells = New-Object System.Collections.Generic.List[object]
            foreach ($cm in $cellRx.Matches($rowXml)) { $cells.Add([pscustomobject]@{ Col = (Get-ColumnIndex (Get-TagAttribute $cm.Value 'r')); Xml = $cm.Value }) }
            foreach ($ref in $missing) { $cells.Add([pscustomobject]@{ Col = (Get-ColumnIndex $ref); Xml = (& $newCell $ref $Marks.Cells[$ref]) }) }
            $rowXml = $startTag + (($cells | Sort-Object Col | ForEach-Object { $_.Xml }) -join '') + $close
        }
        $rowsXml.Add([pscustomobject]@{ Row = [int]$r; Xml = $rowXml; Index = $rm.Index; Length = $rm.Length })
    }

    # 行そのものが無ければ作る
    $newRows = New-Object System.Collections.Generic.List[object]
    foreach ($r in $cellsByRow.Keys) {
        if ($seenRows.ContainsKey($r)) { continue }
        $cells = @($cellsByRow[$r] | Sort-Object { Get-ColumnIndex $_ } | ForEach-Object { & $newCell $_ $Marks.Cells[$_] })
        $newRows.Add([pscustomobject]@{ Row = [int]$r; Xml = ('<{0}row r="{1}">{2}</{0}row>' -f $px, $r, ($cells -join '')) })
    }
    # 書き換えた行を戻し、作った行を行番号の順に入れる（行と行の間の文字はそのまま残す）
    $sb = New-Object System.Text.StringBuilder
    $pos = 0
    $pending = @($newRows | Sort-Object Row)
    $p = 0
    foreach ($row in $rowsXml) {
        [void]$sb.Append($inner.Substring($pos, $row.Index - $pos))
        while ($p -lt $pending.Count -and $pending[$p].Row -lt $row.Row) { [void]$sb.Append($pending[$p].Xml); $p++ }
        [void]$sb.Append($row.Xml)
        $pos = $row.Index + $row.Length
    }
    [void]$sb.Append($inner.Substring($pos))
    while ($p -lt $pending.Count) { [void]$sb.Append($pending[$p].Xml); $p++ }
    $sheetData = '<{0}sheetData>{1}</{0}sheetData>' -f $px, $sb.ToString()
    $xmlOut = $Xml.Substring(0, $sd.Index) + $sheetData + $Xml.Substring($sd.Index + $sd.Length)

    # ---- 入力時メッセージ。既に入力規則のあるセルには付けない（重なると Excel が修復を求めるため）
    if ($messages.Count -eq 0) { return $xmlOut }
    $taken = @()
    foreach ($m in [regex]::Matches($xmlOut, '<(?:\w+:)?dataValidation\b[^>]*\ssqref="([^"]*)"')) { $taken += Get-SqrefAreas $m.Groups[1].Value }
    foreach ($m in [regex]::Matches($xmlOut, '<(?:\w+:)?sqref>([^<]*)</(?:\w+:)?sqref>')) { $taken += Get-SqrefAreas $m.Groups[1].Value }
    $groups = [ordered]@{}   # 見出しとメッセージ → 番地の一覧
    foreach ($ref in $messages.Keys) {
        $cm = [regex]::Match($ref, '^([A-Z]+)(\d+)$')
        $row = [int]$cm.Groups[2].Value; $col = Get-ColumnIndex $cm.Groups[1].Value
        $covered = $false
        foreach ($a in $taken) { if ($row -ge $a[0] -and $row -le $a[1] -and $col -ge $a[2] -and $col -le $a[3]) { $covered = $true; break } }
        if ($covered) { continue }
        $mark = $messages[$ref]
        $title = $script:MarkKinds[$mark.Kind].Title
        $prompt = (@($mark.Lines | Select-Object -Unique) -join "`n")
        if ($prompt.Length -gt 255) { $prompt = $prompt.Substring(0, 254) + '…' }
        $key = $title + "`t" + $prompt
        if (-not $groups.Contains($key)) { $groups[$key] = New-Object System.Collections.Generic.List[string] }
        $groups[$key].Add($ref)
    }
    if ($groups.Count -eq 0) { return $xmlOut }
    $items = @()
    foreach ($key in $groups.Keys) {
        $title, $prompt = $key -split "`t", 2
        $items += ('<{0}dataValidation allowBlank="1" showInputMessage="1" promptTitle="{1}" prompt="{2}" sqref="{3}"/>' -f $px, (ConvertTo-XmlText $title), ((ConvertTo-XmlText $prompt).Replace("`n", '&#10;')), (ConvertTo-Sqref $groups[$key]))
    }
    $dv = [regex]::Match($xmlOut, ('<{0}dataValidations\b[^>]*>.*?</{0}dataValidations>' -f $px), [System.Text.RegularExpressions.RegexOptions]::Singleline)
    if ($dv.Success) {
        $count = ([regex]::Matches($dv.Value, ('<{0}dataValidation\b' -f $px))).Count
        $close = '</{0}dataValidations>' -f $px
        $element = $dv.Value.Substring(0, $dv.Value.Length - $close.Length) + ($items -join '') + $close
        $element = Set-TagAttribute $element 'count' ($count + $items.Count)
        return $xmlOut.Substring(0, $dv.Index) + $element + $xmlOut.Substring($dv.Index + $dv.Length)
    }
    $element = '<{0}dataValidations count="{1}">{2}</{0}dataValidations>' -f $px, $items.Count, ($items -join '')
    $at = Get-WorksheetInsertIndex $xmlOut $px $script:AfterDataValidations
    return $xmlOut.Substring(0, $at) + $element + $xmlOut.Substring($at)
}

function New-DiffListSheetXml {
    #     差分一覧のシートの XML を作る。場所のセルは、この写しの中の該当セルへのリンクにする
    param($Diffs, [string] $Namespace, [int] $HeaderStyle, [int] $BodyStyle, [int] $LinkStyle)

    $columns = @(@('場所', 24), @('種類', 9), @('変更', 8), @('内容', 50), @('変更前', 40), @('変更後', 40), @('旧の場所', 18))
    $sb = New-Object System.Text.StringBuilder
    $links = New-Object System.Text.StringBuilder
    [void]$sb.Append(('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{0}">' -f $Namespace))
    [void]$sb.Append(('<dimension ref="A1:G{0}"/>' -f ($Diffs.Count + 1)))
    [void]$sb.Append('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>')
    [void]$sb.Append('<sheetFormatPr defaultRowHeight="18"/><cols>')
    for ($i = 0; $i -lt $columns.Count; $i++) { [void]$sb.Append(('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($i + 1), $columns[$i][1])) }
    [void]$sb.Append('</cols><sheetData><row r="1">')
    for ($i = 0; $i -lt $columns.Count; $i++) {
        [void]$sb.Append(('<c r="{0}1" s="{1}" t="inlineStr"><is><t>{2}</t></is></c>' -f (ConvertTo-ColumnName ($i + 1)), $HeaderStyle, $columns[$i][0]))
    }
    [void]$sb.Append('</row>')
    $r = 1
    foreach ($d in $Diffs) {
        $r++
        $oldValue = $d.Old; $newValue = $d.New
        if ($d.Segments) {
            $oldValue = @{ Runs = @($d.Segments | Where-Object { $_.Op -ne '+' } | ForEach-Object { @{ Text = $_.Text; Style = $(if ($_.Op -eq '-') { 'Deleted' } else { '' }) } }) }
            $newValue = @{ Runs = @($d.Segments | Where-Object { $_.Op -ne '-' } | ForEach-Object { @{ Text = $_.Text; Style = $(if ($_.Op -eq '+') { 'Inserted' } else { '' }) } }) }
        }
        # この写しにある場所だけリンクにする（削除した行・列・シート・コメント・図形は旧のブックにしかない）
        $hasNew = $d.Change -ne '削除' -or $d.Kind -eq '値' -or $d.Kind -eq '数式'
        $location = $d.Location
        if (-not $hasNew) { $location = '旧: ' + $location }
        $values = @($location, $d.Kind, $d.Change, $d.Detail, $oldValue, $newValue, $d.OldLocation)
        $target = ''
        if ($hasNew -and $d.Sheet) {
            $cell = $d.Cell
            if (-not $cell) { $cell = 'A1' }
            $target = "'{0}'!{1}" -f $d.Sheet.Replace("'", "''"), $cell
        }
        [void]$sb.Append(('<row r="{0}">' -f $r))
        for ($i = 0; $i -lt $values.Count; $i++) {
            $content = ConvertTo-InlineStringXml $values[$i]
            if (-not $content) { continue }
            $style = $BodyStyle
            if ($i -eq 0 -and $target) { $style = $LinkStyle }
            [void]$sb.Append(('<c r="{0}{1}" s="{2}" t="inlineStr">{3}</c>' -f (ConvertTo-ColumnName ($i + 1)), $r, $style, $content))
        }
        [void]$sb.Append('</row>')
        if ($target) { [void]$links.Append(('<hyperlink ref="A{0}" location="{1}" display="{2}"/>' -f $r, (ConvertTo-XmlText $target), (ConvertTo-XmlText $location))) }
    }
    [void]$sb.Append('</sheetData>')
    [void]$sb.Append(('<autoFilter ref="A1:G{0}"/>' -f $r))
    if ($links.Length -gt 0) { [void]$sb.Append('<hyperlinks>').Append($links.ToString()).Append('</hyperlinks>') }
    [void]$sb.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/></worksheet>')
    return $sb.ToString()
}

function Export-MarkedCopy {
    #     新のブックの写しを作り、差分のあったセルに色と入力時メッセージ（変更前の値など）を付け、末尾に差分一覧のシートを足す。
    #     元のブックのパーツは、印を付けるシート・styles.xml・ブックの構成を表すパーツ以外は 1 バイトも変えない
    param([string] $SourcePath, [string] $OutPath, $Diffs)

    $marks = Get-DiffMarks $Diffs
    $changes = @{}       # パーツ名（小文字）→ 新しい内容
    $newParts = [ordered]@{}
    $pkg = Open-ZipPackage -FilePath $SourcePath
    try {
        $read = {
            param([string] $Part)
            $e = Get-PackageEntry -Package $pkg -PartName $Part
            if ($null -eq $e) { return $null }
            $sr = New-Object System.IO.StreamReader($e.Open(), (New-Object System.Text.UTF8Encoding($false)), $true)
            try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
        }
        $wbPart = 'xl/workbook.xml'
        foreach ($rel in (Get-PartRelationships -Package $pkg -PartName '')) { if ($rel.Kind -eq 'officeDocument') { $wbPart = $rel.Target; break } }
        $wbDoc = Read-PartXml -Package $pkg -PartName $wbPart
        $relById = @{}
        $stylesPart = $null
        foreach ($rel in (Get-PartRelationships -Package $pkg -PartName $wbPart)) {
            $relById[$rel.Id] = $rel
            if ($rel.Kind -eq 'styles') { $stylesPart = $rel.Target }
        }
        if (-not $stylesPart) { throw 'styles.xml がありません' }
        $sheetPart = @{}
        $sheetNames = @()
        foreach ($s in $wbDoc.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
            $sheetNames += $s.GetAttribute('name')
            $rel = $relById[(Get-RelationshipIdAttribute $s)]
            if ($rel -and $rel.Kind -eq 'worksheet') { $sheetPart[$s.GetAttribute('name')] = $rel.Target }
        }

        # ---- styles.xml の現在のスタイル数を数え、シートに印を付けながら必要なスタイルを割り当てる
        $styles = & $read $stylesPart
        $spx = [regex]::Match($styles, '<(\w+:)?styleSheet\b').Groups[1].Value
        $xfsMatch = [regex]::Match($styles, ('<{0}cellXfs\b[^>]*>(.*?)</{0}cellXfs>' -f $spx), [System.Text.RegularExpressions.RegexOptions]::Singleline)
        if (-not $xfsMatch.Success) { throw 'styles.xml に cellXfs がありません' }
        $xfs = @([regex]::Matches($xfsMatch.Groups[1].Value, ('<{0}xf\b[^>]*?(?:/>|>.*?</{0}xf>)' -f $spx), [System.Text.RegularExpressions.RegexOptions]::Singleline) | ForEach-Object { $_.Value })
        $state = @{ Map = @{}; Order = New-Object System.Collections.Generic.List[object]; Next = $xfs.Count }

        foreach ($sheet in $marks.Keys) {
            if (-not $sheetPart.ContainsKey($sheet)) { continue }
            $xml = & $read $sheetPart[$sheet]
            if ($null -eq $xml) { continue }
            $new = Add-SheetMarks -Xml $xml -Marks $marks[$sheet] -State $state
            if ($new -cne $xml) { $changes[$sheetPart[$sheet].ToLowerInvariant()] = $new }
        }

        # ---- 塗りつぶし・フォント・スタイルを足す
        $fillXml = @($script:MarkKinds.Keys | ForEach-Object { '<{0}fill><{0}patternFill patternType="solid"><{0}fgColor rgb="{1}"/><{0}bgColor indexed="64"/></{0}patternFill></{0}fill>' -f $spx, $script:MarkKinds[$_].Color })
        $fillXml += '<{0}fill><{0}patternFill patternType="solid"><{0}fgColor rgb="FFD9E1F2"/><{0}bgColor indexed="64"/></{0}patternFill></{0}fill>' -f $spx
        $res = Add-CountedChildren $styles $spx 'fills' 'fill' $fillXml
        $styles = $res[0]; $fillBase = $res[1]
        $fillOf = @{}
        $k = 0
        foreach ($kind in $script:MarkKinds.Keys) { $fillOf[$kind] = $fillBase + $k; $k++ }
        $headerFill = $fillBase + $k

        $fontXml = @(
            '<{0}font><{0}b/><{0}sz val="10"/><{0}name val="游ゴシック"/><{0}family val="3"/><{0}charset val="128"/></{0}font>' -f $spx,
            '<{0}font><{0}sz val="10"/><{0}name val="游ゴシック"/><{0}family val="3"/><{0}charset val="128"/></{0}font>' -f $spx,
            '<{0}font><{0}u/><{0}sz val="10"/><{0}color rgb="FF0563C1"/><{0}name val="游ゴシック"/><{0}family val="3"/><{0}charset val="128"/></{0}font>' -f $spx)
        $res = Add-CountedChildren $styles $spx 'fonts' 'font' $fontXml
        $styles = $res[0]; $fontBase = $res[1]

        $newXfs = @()
        foreach ($o in $state.Order) {
            $x = $xfs[0]
            if ($o[0] -lt $xfs.Count) { $x = $xfs[$o[0]] }
            $x = Set-TagAttribute $x 'fillId' $fillOf[$o[1]]
            $newXfs += Set-TagAttribute $x 'applyFill' '1'
        }
        $listBase = $state.Next
        $newXfs += '<{0}xf numFmtId="0" fontId="{1}" fillId="{2}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><{0}alignment vertical="center" wrapText="1"/></{0}xf>' -f $spx, $fontBase, $headerFill
        $newXfs += '<{0}xf numFmtId="0" fontId="{1}" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><{0}alignment vertical="top" wrapText="1"/></{0}xf>' -f $spx, ($fontBase + 1)
        $newXfs += '<{0}xf numFmtId="0" fontId="{1}" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><{0}alignment vertical="top" wrapText="1"/></{0}xf>' -f $spx, ($fontBase + 2)
        $res = Add-CountedChildren $styles $spx 'cellXfs' 'xf' $newXfs
        $changes[$stylesPart.ToLowerInvariant()] = $res[0]

        # ---- 差分一覧のシートを末尾に足す（シート名・パーツ名・リレーション ID は既存と重ならないようにする）
        $listName = '差分一覧'
        $n = 2
        while (@($sheetNames | Where-Object { $_ -ieq $listName }).Count -gt 0) { $listName = '差分一覧 ({0})' -f $n; $n++ }
        $wbDir = ''
        if ($wbPart.Contains('/')) { $wbDir = $wbPart.Substring(0, $wbPart.LastIndexOf('/') + 1) }
        $n = 1
        while ($pkg.Entries.ContainsKey(('{0}worksheets/sheet{1}.xml' -f $wbDir, $n).ToLowerInvariant())) { $n++ }
        $listPart = '{0}worksheets/sheet{1}.xml' -f $wbDir, $n

        $wbXml = & $read $wbPart
        $mainNs = [regex]::Match($wbXml, '<(?:\w+:)?workbook\b[^>]*\sxmlns(?::\w+)?="([^"]*spreadsheetml[^"]*)"').Groups[1].Value
        if (-not $mainNs) { $mainNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main' }
        $newParts[$listPart] = New-DiffListSheetXml -Diffs $Diffs -Namespace $mainNs -HeaderStyle $listBase -BodyStyle ($listBase + 1) -LinkStyle ($listBase + 2)

        $relsPart = '{0}_rels/{1}.rels' -f $wbDir, $wbPart.Substring($wbDir.Length)
        $relsXml = & $read $relsPart
        $ids = @{}
        foreach ($m in [regex]::Matches($relsXml, '\sId="([^"]*)"')) { $ids[$m.Groups[1].Value] = $true }
        $n = $ids.Count + 1
        while ($ids.ContainsKey("rId$n")) { $n++ }
        $rid = "rId$n"
        $wsType = [regex]::Match($relsXml, 'Type="([^"]*/worksheet)"').Groups[1].Value
        if (-not $wsType) { $wsType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' }
        $at = $relsXml.LastIndexOf('</Relationships>')
        $changes[$relsPart.ToLowerInvariant()] = $relsXml.Substring(0, $at) + ('<Relationship Id="{0}" Type="{1}" Target="{2}"/>' -f $rid, $wsType, $listPart.Substring($wbDir.Length)) + $relsXml.Substring($at)

        $wpx = [regex]::Match($wbXml, '<(\w+:)?workbook\b').Groups[1].Value
        # r:id の接頭辞は、ルート要素で宣言されているものだけ使う（無ければ sheet 要素で宣言する）
        $rootTag = [regex]::Match($wbXml, '<(?:\w+:)?workbook\b[^>]*>').Value
        $rPrefix = [regex]::Match($rootTag, 'xmlns:(\w+)="[^"]*/relationships"').Groups[1].Value
        $maxId = 0
        foreach ($m in [regex]::Matches($wbXml, '\ssheetId="(\d+)"')) { $maxId = [math]::Max($maxId, [int]$m.Groups[1].Value) }
        if ($rPrefix) { $sheetEl = '<{0}sheet name="{1}" sheetId="{2}" {3}:id="{4}"/>' -f $wpx, (ConvertTo-XmlText $listName), ($maxId + 1), $rPrefix, $rid }
        else { $sheetEl = '<{0}sheet name="{1}" sheetId="{2}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{3}"/>' -f $wpx, (ConvertTo-XmlText $listName), ($maxId + 1), $rid }
        $at = $wbXml.IndexOf(('</{0}sheets>' -f $wpx))
        $changes[$wbPart.ToLowerInvariant()] = $wbXml.Substring(0, $at) + $sheetEl + $wbXml.Substring($at)

        $ct = & $read '[Content_Types].xml'
        $at = $ct.LastIndexOf('</Types>')
        $changes['[content_types].xml'] = $ct.Substring(0, $at) + ('<Override PartName="/{0}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' -f $listPart) + $ct.Substring($at)
    }
    finally { $pkg.Zip.Dispose() }

    # ---- 書き出す。変更しないパーツは同じ名前・日時・中身で書き直す
    $dir = [System.IO.Path]::GetDirectoryName($OutPath)
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { $null = New-Item -ItemType Directory -Path $dir -Force }
    Save-ZipPackage -FilePath $SourcePath -Changes $changes -NewParts $newParts -OutPath $OutPath
}

function Test-CompareOutputBook {
    #     このツールが前に保存したブックか: 印を付けた写し（-OutMarkedDir。最後のシートが「差分一覧」）と、差分の一覧（-OutXlsx。差分一覧・ファイル別のシート）。
    #     比べるフォルダの中に保存した前の結果を、設計書として比べないため（.xlsx / .xlsm だけ見る。読めないブックは比べる側に回す）
    param([string] $FilePath)
    if (@('.xlsx', '.xlsm') -notcontains [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()) { return $false }
    try {
        $pkg = Open-ZipPackage $FilePath
        try { $names = @((Get-WorkbookSheetParts $pkg).Sheets.Keys) }
        finally { $pkg.Zip.Dispose() }
    }
    catch { return $false }
    if ($names.Count -eq 0) { return $false }
    if ($names[$names.Count - 1] -match '^差分一覧( \(\d+\))?$') { return $true }
    return ($names -contains '差分一覧' -and $names -contains 'ファイル別')
}

$script:SkippedOutputs = New-Object System.Collections.Generic.List[string]
$script:OldWord = @{}   # 古い形式（.doc）のため比べない文書（旧と新で同じ名前なら 1 つ）
function Get-ExcelFiles {
    param([string] $Dir)
    $map = [ordered]@{}
    $root = (Resolve-Path -LiteralPath $Dir).ProviderPath.TrimEnd('\', '/')
    foreach ($f in (Get-FolderFile $root -NoRecurse:$NoRecurse | Sort-Object FullName)) {
        if ($f.Extension -eq '.doc' -and -not $f.Name.StartsWith('~$')) { $script:OldWord[$f.FullName.Substring($root.Length).TrimStart('\', '/')] = $f.FullName.Substring($root.Length).TrimStart('\', '/') }
        if (@('.xlsx', '.xlsm', '.xltx', '.xltm', '.xls', '.xlsb', '.docx', '.docm') -notcontains $f.Extension.ToLowerInvariant()) { continue }
        if ($f.Name.StartsWith('~$')) { continue }
        if ($OutXlsx -and [string]::Equals($f.FullName, $OutXlsx, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        $rel = $f.FullName.Substring($root.Length).TrimStart('\', '/')
        # 前に比べるフォルダの中へ保存した結果（-OutMarkedDir の写し・-OutXlsx）は比べない（同じ名前の写しを、追加したファイルや同じ文書と見ないように）
        if (Test-CompareOutputBook $f.FullName) { $script:SkippedOutputs.Add($rel); continue }
        $map[$rel.ToLowerInvariant()] = [pscustomobject]@{ Relative = $rel; Path = $f.FullName }
    }
    return $map
}

function Get-UnreadPair {
    #     フォルダどうしで、中身を読めない文書（PowerPoint・PDF など）のうち、旧と新で違うもの（バイト単位）と片方にしかないもの。同じものは知らせなくてよい。
    #     片方にしかないものどうしが 1 バイトも違わなければ、名前か場所だけが変わったものとする（OldName）
    param([string] $OldDir, [string] $NewDir)
    $sides = @(foreach ($dir in @($OldDir, $NewDir)) {
            $map = @{}
            $root = (Resolve-Path -LiteralPath $dir).ProviderPath.TrimEnd('\', '/')
            foreach ($f in (Get-FolderFile $root -NoRecurse:$NoRecurse)) {
                if (-not (Get-OtherFileKind $f) -or $f.Name.StartsWith('~$')) { continue }
                # 前回の結果（-OutHtml）が比べるフォルダの中にあっても、知らせない
                if ($OutHtml -and $f.FullName -eq $OutHtml) { continue }
                $rel = $f.FullName.Substring($root.Length).TrimStart('\', '/')
                $map[$rel.ToLowerInvariant()] = [pscustomobject]@{ Relative = $rel; Path = $f.FullName; Length = $f.Length }
            }
            $map
        })
    $renamed = @{}
    $onlyNew = @($sides[1].Keys | Where-Object { -not $sides[0].ContainsKey($_) } | Sort-Object)
    foreach ($k in @($sides[0].Keys | Where-Object { -not $sides[1].ContainsKey($_) } | Sort-Object)) {
        $o = $sides[0][$k]
        foreach ($x in $onlyNew) {
            $n = $sides[1][$x]
            if ($renamed.ContainsKey($x) -or [System.IO.Path]::GetExtension($k) -ne [System.IO.Path]::GetExtension($x) -or -not (Test-SameContent $o $n)) { continue }
            $renamed[$x] = $k
            [pscustomobject]@{ Relative = $n.Relative; Old = $o.Path; New = $n.Path; Change = ''; OldName = $o.Relative }
            break
        }
    }
    foreach ($k in @(@($sides[0].Keys) + @($sides[1].Keys) | Sort-Object -Unique)) {
        if ($renamed.ContainsKey($k) -or $renamed.ContainsValue($k)) { continue }
        $o = $sides[0][$k]; $n = $sides[1][$k]
        if ($o -and $n) {
            if (Test-SameContent $o $n) { continue }
            [pscustomobject]@{ Relative = $n.Relative; Old = $o.Path; New = $n.Path; Change = '変更' }
        }
        elseif ($n) { [pscustomobject]@{ Relative = $n.Relative; Old = $null; New = $n.Path; Change = '追加' } }
        else { [pscustomobject]@{ Relative = $o.Relative; Old = $o.Path; New = $null; Change = '削除' } }
    }
}

function Get-TextGrams {
    #     文字を Size 文字ずつに区切った集まり（「受注一覧」の 3 文字ずつは「受注一」「注一覧」）。似ている度合いを、文字の一部が変わっても測れるように
    param([string[]] $Texts, [int] $Size)
    $set = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($t in $Texts) {
        if ($t.Length -le $Size) { if ($t) { [void]$set.Add($t) }; continue }
        for ($i = $t.Length - $Size; $i -ge 0; $i--) { [void]$set.Add($t.Substring($i, $Size)) }
    }
    return , $set
}

function Get-GramSimilarity {
    #     2 つの集まり（Get-TextGrams）の似ている度合い（0〜1）
    param($A, $B)
    if ($A.Count + $B.Count -eq 0) { return 0.0 }
    $common = New-Object 'System.Collections.Generic.HashSet[string]' (, $A)
    $common.IntersectWith($B)
    return 2.0 * $common.Count / ($A.Count + $B.Count)
}

function Get-FileGrams {
    #     ブックのセルの文字・Word の本文の文字の集まり（Get-TextGrams）。読めないもの（.xls・パスワード付きなど）と、文字の少ないものは $null
    param([string] $Path)
    $isWord = Test-WordPath $Path
    if (-not $isWord -and $Path -notmatch '\.xl[st][xm]$') { return $null }
    $texts = New-Object System.Collections.Generic.List[string]
    try {
        $pkg = Open-ZipPackage $Path
        try {
            $parts = @('xl/sharedStrings.xml')
            if ($isWord) { $parts = @('word/document.xml') }
            # 文字をシートの中に直接書いたブック
            elseif (-not (Get-PackageEntry -Package $pkg -PartName $parts[0])) { $parts = @($pkg.Entries.Keys | Where-Object { $_ -like 'xl/worksheets/*.xml' } | Sort-Object) }
            # 大きいファイルは、初めのほうの文字で見分ける
            $left = 60000; $steps = 300000
            foreach ($part in $parts) {
                $reader = New-PartXmlReader -Package $pkg -PartName $part
                if ($null -eq $reader) { continue }
                try {
                    $text = ''
                    $advance = $true
                    while ($left -gt 0 -and $steps -gt 0) {
                        $steps--
                        if ($advance -and -not $reader.Read()) { break }
                        $advance = $true
                        $name = $reader.LocalName
                        if ($reader.NodeType -eq [System.Xml.XmlNodeType]::Element) {
                            if ($name -ceq 't') { $text += $reader.ReadElementContentAsString(); $advance = $false }
                            elseif ($name -ceq 'rPh') { $reader.Skip(); $advance = $false }   # ふりがな
                        }
                        elseif ($reader.NodeType -eq [System.Xml.XmlNodeType]::EndElement -and ($name -ceq 'si' -or $name -ceq 'is' -or $name -ceq 'p')) {
                            $text = $text.Trim()
                            # 番号や日付だけの文字は、どの文書にもあるので数えない
                            if ($text.Length -gt 1 -and $text -notmatch '^[\d./:,\- ]+$') { $texts.Add($text); $left -= $text.Length }
                            $text = ''
                        }
                    }
                }
                finally { $reader.Dispose() }
            }
        }
        finally { $pkg.Zip.Dispose() }
    }
    catch { return $null }
    $grams = Get-TextGrams $texts.ToArray() 3
    if ($grams.Count -lt 30) { return $null }
    return , $grams
}

function Find-RenamedFile {
    #     片方にしかないファイルどうしで、中身がよく似ているものを、名前か場所が変わった同じファイルとみなす。返り値: @{ Old; New }（Entry）の並び。
    #     同じひな形から作っただけの別の設計書は、似ている度合いが 0.75 に届かない（詳細設計サンプルの画面設計書どうしで 0.65 まで）。
    #     名前の中の ID（SCR001 など）が違えば別の設計書のことが多いので、ほとんど同じ（0.9 以上）ものだけにする。
    #     中身を読めないファイルと文字の少ないファイル（画像だけのブックなど）は、1 バイトも違わないものだけ
    param([object[]] $OldEntries, [object[]] $NewEntries)
    if ($OldEntries.Count -eq 0 -or $NewEntries.Count -eq 0) { return }
    $done = 0
    $files = foreach ($e in $OldEntries + $NewEntries) {
        Write-Progress -Activity '名前の変わったファイルを探しています' -Status $e.Relative -PercentComplete ([int](100 * $done++ / ($OldEntries.Count + $NewEntries.Count)))
        $name = [System.IO.Path]::GetFileNameWithoutExtension($e.Relative).ToLowerInvariant()
        [pscustomobject]@{
            Entry = $e; Path = $e.Path; Length = [System.IO.FileInfo]::new($e.Path).Length; IsWord = (Test-WordPath $e.Path); Grams = (Get-FileGrams $e.Path)
            FileName = [System.IO.Path]::GetFileName($e.Relative).ToLowerInvariant(); Name = (Get-TextGrams $name 2); Folder = (Get-TextGrams ([System.IO.Path]::GetDirectoryName($e.Relative)) 2)
            Ids = @([regex]::Matches($name, '[a-z]{2,}[-_]?\d{2,}') | ForEach-Object { $_.Value }) -join ' '
        }
    }
    $files = @($files)
    $used = @{}
    # 同じ名前のもの（フォルダだけが変わったもの）を先に組にし、残ったものを総当たりで比べる
    foreach ($sameName in $true, $false) {
        $news = @{}   # ファイル名（$sameName でなければ '*'）→ 新のファイル
        for ($j = $OldEntries.Count; $j -lt $files.Count; $j++) {
            if ($used.ContainsKey($j)) { continue }
            $key = $(if ($sameName) { $files[$j].FileName } else { '*' })
            if (-not $news.ContainsKey($key)) { $news[$key] = New-Object System.Collections.Generic.List[int] }
            $news[$key].Add($j)
        }
        $found = New-Object System.Collections.Generic.List[object]
        for ($i = 0; $i -lt $OldEntries.Count; $i++) {
            $o = $files[$i]
            $key = $(if ($sameName) { $o.FileName } else { '*' })
            if ($used.ContainsKey($i) -or -not $news.ContainsKey($key)) { continue }
            if (-not $sameName) { Write-Progress -Activity '名前の変わったファイルを探しています' -Status $o.Entry.Relative -PercentComplete ([int](100 * $i / $OldEntries.Count)) }
            foreach ($j in $news[$key]) {
                $n = $files[$j]
                if ($o.IsWord -ne $n.IsWord) { continue }
                $similarity = 0.0
                $least = $(if ($o.Ids -and $n.Ids -and $o.Ids -ne $n.Ids) { 0.9 } else { 0.75 })
                if ($null -ne $o.Grams -and $null -ne $n.Grams) {
                    # 大きさが違いすぎるものは、重なりを数えなくても届かない
                    if (2.0 * [math]::Min($o.Grams.Count, $n.Grams.Count) / ($o.Grams.Count + $n.Grams.Count) -lt $least) { continue }
                    $similarity = Get-GramSimilarity $o.Grams $n.Grams
                }
                elseif (Test-SameContent $o $n) { $similarity = 1.0 }
                if ($similarity -lt $least) { continue }
                # 中身がほとんど同じもの（ひな形のままのファイルなど）がいくつもあれば、名前、フォルダの順に近いほうを選ぶ
                $score = $similarity + 0.1 * (Get-GramSimilarity $o.Name $n.Name) + 0.01 * (Get-GramSimilarity $o.Folder $n.Folder)
                $found.Add([pscustomobject]@{ Old = $o.Entry; New = $n.Entry; Score = $score; OldNo = $i; NewNo = $j })
            }
        }
        foreach ($c in ($found | Sort-Object @{ e = 'Score'; Descending = $true }, OldNo, NewNo)) {
            if ($used.ContainsKey($c.OldNo) -or $used.ContainsKey($c.NewNo)) { continue }
            $used[$c.OldNo] = $true; $used[$c.NewNo] = $true
            $c
        }
    }
    Write-Progress -Activity '名前の変わったファイルを探しています' -Completed
}

function Get-PathChange {
    #     相対パスの違い: ファイルの名前が違えば「名前変更」、フォルダだけが違えば「移動」
    param([string] $OldName, [string] $NewName)
    if ([string]::Equals([System.IO.Path]::GetFileName($OldName), [System.IO.Path]::GetFileName($NewName), [System.StringComparison]::OrdinalIgnoreCase)) { return '移動' }
    return '名前変更'
}

function Remove-OldVersions {
    #     フォルダのファイル（Get-ExcelFiles の結果）から、同じフォルダに同じ文書の版（版数だけが違う名前）が複数あるものの古い版を取り除き、
    #     取り除いたもの（相対パスの小文字 → @{ Entry; Latest（いちばん新しい版の相対パス） }）を返す。
    #     版を上げたあとの作業中のフォルダ（前の版のファイルが残っている）を、ほかのフォルダと比べるときに、いちばん新しい版と比べるため。
    #     いちばん大きい版数のファイルが複数あるときは、それらを残す
    param($Files)
    $groups = @{}
    foreach ($k in @($Files.Keys)) {
        $name = [System.IO.Path]::GetFileName($Files[$k].Relative)
        $v = Get-NameVersion $name
        if ($null -eq $v) { continue }
        $gk = '{0}|{1}' -f [System.IO.Path]::GetDirectoryName($k), (Get-VersionlessName $name)
        if (-not $groups.ContainsKey($gk)) { $groups[$gk] = New-Object System.Collections.Generic.List[object] }
        $groups[$gk].Add([pscustomobject]@{ Key = $k; Version = $v })
    }
    $removed = [ordered]@{}
    foreach ($g in $groups.Values) {
        if ($g.Count -lt 2) { continue }
        $latest = @($g | Sort-Object Version)[-1]
        foreach ($x in $g) {
            if ($x.Version -ge $latest.Version) { continue }
            $removed[$x.Key] = [pscustomobject]@{ Entry = $Files[$x.Key]; Latest = $Files[$latest.Key].Relative }
        }
    }
    foreach ($k in $removed.Keys) { $Files.Remove($k) }
    return $removed
}

function Get-PairResult {
    #     1 組（Item の Old・New のファイル）を比べ、差分と、そのほかの結果（改訂履歴の下書き・差分の画面に入れるシートの中身など）をまとめて返す（Add-PairResult で足す）。
    #     Ahead: 順番より先に比べるとき。Excel で読むもの（.xls・.xlsb）と比べられなかったものは、順番が来たときに 1 つだけで比べる
    param($Item, [bool] $Ahead)
    if ($Ahead -and @(@($Item.Old, $Item.New) | Where-Object { [System.IO.Path]::GetExtension($_) -match '^\.xlsb?$' }).Count -gt 0) { return @{ Later = $true } }
    $kept = @($script:Diffs, $script:IgnoredCounts, $script:HistoryDrafts)
    $result = @{
        File = $Item.File; Diffs = New-Object System.Collections.Generic.List[object]; Ignored = @{ '表記' = 0; '版情報' = 0; '設定' = 0 }; Drafts = New-Object System.Collections.Generic.List[object]
        HtmlPart = $null; Warnings = New-Object System.Collections.Generic.List[string]; Error = $null; Later = $false
    }
    $script:Diffs = $result.Diffs; $script:IgnoredCounts = $result.Ignored; $script:HistoryDrafts = $result.Drafts; $script:HtmlBooks = $null; $script:HtmlAlign = @{}
    $script:CurrentFile = $Item.File; $script:CurrentOldPath = $Item.Old; $script:CurrentNewPath = $Item.New
    try { Compare-Book -OldPath $Item.Old -NewPath $Item.New 3>&1 | ForEach-Object { if ($_ -is [System.Management.Automation.WarningRecord]) { $result.Warnings.Add($_.Message) } } }
    catch { $result.Error = $_.Exception.Message; $result.Later = $Ahead }
    finally {
        $script:Diffs = $kept[0]; $script:IgnoredCounts = $kept[1]; $script:HistoryDrafts = $kept[2]
        $script:OldSheetName = $null
    }
    # 差分の画面に入れるシートの中身も、組ごとに作っておく（シートの中身は大きいので、返さずにここで捨てる）
    if ($script:HtmlBooks -and -not $result.Error -and $result.Diffs.Count -gt 0) { $result.HtmlPart = ConvertTo-BookHtmlPart $script:HtmlBooks $result.Diffs $Item.Old $Item.New }
    $script:HtmlBooks = $null; $script:HtmlAlign = @{}
    return $result
}

function Add-PairResult {
    param($Result)
    $script:Diffs.AddRange($Result.Diffs)
    $script:HistoryDrafts.AddRange($Result.Drafts)
    foreach ($k in $Result.Ignored.Keys) { $script:IgnoredCounts[$k] += $Result.Ignored[$k] }
    if ($Result.HtmlPart) { $script:HtmlParts[$Result.File] = $Result.HtmlPart }
    foreach ($w in $Result.Warnings) { Write-Warning $w }
}

# 組が多いときは、残りを分けて同時に比べる（Get-ToolResult）。別の実行空間で動いているときは、渡された組を比べて終わる
$readPair = { param($Item, $Ahead) Get-PairResult $Item $Ahead }
if (Test-ToolWorker $toolPath) { Invoke-ToolWorker $readPair; return }

$pairs = New-Object System.Collections.Generic.List[object]
function Add-ComparePairs {
    #     比べる組（旧・新のファイル）を $pairs に足す。フォルダどうしなら、同じ相対パスと、版数だけが違う名前のファイルを組にする。
    #     残ったファイルで中身がよく似ているもの（名前か場所が変わったもの）も組にする（OldName に旧の相対パス）。
    #     Label を指定すると、ファイル名の後ろに「（v1.0 → v1.1）」のように付ける（-Versions）。Name は付ける前の名前（印を付けた写しの名前に使う）
    param([string] $OldPath, [string] $NewPath, [string] $Label)
    if (-not (Test-Path -LiteralPath $OldPath)) { throw "見つかりません: $OldPath" }
    if (-not (Test-Path -LiteralPath $NewPath)) { throw "見つかりません: $NewPath" }
    $oldItem = Get-Item -LiteralPath $OldPath
    $newItem = Get-Item -LiteralPath $NewPath
    if ($oldItem.PSIsContainer -ne $newItem.PSIsContainer) { throw '-Old と -New は、両方ともファイルか、両方ともフォルダにしてください。' }
    $suffix = ''
    if ($Label) { $suffix = '（{0}）' -f $Label }
    if ($oldItem.PSIsContainer) {
        $oldFiles = Get-ExcelFiles $oldItem.FullName
        $newFiles = Get-ExcelFiles $newItem.FullName
        # 同じフォルダに同じ文書の版が複数あれば（版を上げたあとに前の版のファイルが残った作業中のフォルダなど）、いちばん新しい版を比べ、
        # 古い版は比べずに「古い版」と知らせる（前の版と同じ名前のファイルどうしを比べて、新しい版を追加したファイルにしないように）
        $staleOld = Remove-OldVersions $oldFiles
        $staleNew = Remove-OldVersions $newFiles
        foreach ($stale in @(@('旧', $staleOld), @('新', $staleNew))) {
            if ($stale[1].Count -eq 0) { continue }
            $names = @($stale[1].Values | Select-Object -First 5 | ForEach-Object { '{0}（新しい版: {1}）' -f $_.Entry.Relative, [System.IO.Path]::GetFileName($_.Latest) })
            if ($stale[1].Count -gt 5) { $names += 'ほか {0} 件' -f ($stale[1].Count - 5) }
            Write-Warning ('{0}のフォルダに、同じ文書の版が複数あります。いちばん新しい版を比べ、古い版 {1} 件は比べません（前の版のファイルが残っていませんか）: {2}' -f $stale[0], $stale[1].Count, ($names -join '・'))
        }
        # 同じ相対パスが無いファイルは、版数（_v1.0 など）を除いた名前が 1 つずつ一致すれば対応付ける
        $byVersionless = @{}
        foreach ($side in @('Old', 'New')) {
            $files = $oldFiles; $other = $newFiles
            if ($side -eq 'New') { $files = $newFiles; $other = $oldFiles }
            foreach ($k in $files.Keys) {
                if ($other.Contains($k)) { continue }
                $vk = Get-VersionlessName $k
                if (-not $byVersionless.ContainsKey($vk)) { $byVersionless[$vk] = @{ Old = @(); New = @() } }
                $byVersionless[$vk][$side] += $k
            }
        }
        $renamedOld = @{}   # 旧の相対パス → 新の相対パス
        $renamedNew = @{}
        foreach ($v in $byVersionless.Values) {
            if ($v.Old.Count -eq 1 -and $v.New.Count -eq 1) { $renamedOld[$v.Old[0]] = $v.New[0]; $renamedNew[$v.New[0]] = $v.Old[0] }
        }
        # まだ残っているファイルは、中身がよく似ていれば、名前か場所が変わったものとして対応付ける
        $oldNames = @{}
        $restOld = @($oldFiles.Keys | Where-Object { -not $newFiles.Contains($_) -and -not $renamedOld.ContainsKey($_) } | ForEach-Object { $oldFiles[$_] })
        $restNew = @($newFiles.Keys | Where-Object { -not $oldFiles.Contains($_) -and -not $renamedNew.ContainsKey($_) } | ForEach-Object { $newFiles[$_] })
        foreach ($m in @(Find-RenamedFile $restOld $restNew)) {
            $o = $m.Old.Relative.ToLowerInvariant(); $n = $m.New.Relative.ToLowerInvariant()
            $renamedOld[$o] = $n; $renamedNew[$n] = $o; $oldNames[$n] = $m.Old.Relative
        }
        foreach ($k in $newFiles.Keys) {
            $o = $null
            if ($oldFiles.Contains($k)) { $o = $oldFiles[$k].Path }
            elseif ($renamedNew.ContainsKey($k)) { $o = $oldFiles[$renamedNew[$k]].Path }
            $pairs.Add([pscustomobject]@{ Relative = $newFiles[$k].Relative + $suffix; Name = $newFiles[$k].Relative; Label = $Label; Old = $o; New = $newFiles[$k].Path; OldName = $oldNames[$k] })
        }
        foreach ($k in $oldFiles.Keys) {
            if (-not $newFiles.Contains($k) -and -not $renamedOld.ContainsKey($k)) { $pairs.Add([pscustomobject]@{ Relative = $oldFiles[$k].Relative + $suffix; Name = $oldFiles[$k].Relative; Label = $Label; Old = $oldFiles[$k].Path; New = $null }) }
        }
        # 古い版（比べない。両方のフォルダに同じ名前の古い版があれば 1 行にする）
        foreach ($k in $staleNew.Keys) {
            $o = $null
            if ($staleOld.Contains($k)) { $o = $staleOld[$k].Entry.Path }
            $pairs.Add([pscustomobject]@{ Relative = $staleNew[$k].Entry.Relative + $suffix; Name = $staleNew[$k].Entry.Relative; Label = $Label; Old = $o; New = $staleNew[$k].Entry.Path; Stale = $true })
        }
        foreach ($k in $staleOld.Keys) {
            if (-not $staleNew.Contains($k)) { $pairs.Add([pscustomobject]@{ Relative = $staleOld[$k].Entry.Relative + $suffix; Name = $staleOld[$k].Entry.Relative; Label = $Label; Old = $staleOld[$k].Entry.Path; New = $null; Stale = $true }) }
        }
        # 中身を読めない文書（PowerPoint・PDF など）は、違いのあるものだけを「未比較」として出す（「差分 0 件」を「変わっていない」と読まれないように）
        foreach ($u in (Get-UnreadPair $oldItem.FullName $newItem.FullName)) {
            $pairs.Add([pscustomobject]@{ Relative = $u.Relative + $suffix; Name = $u.Relative; Label = $Label; Old = $u.Old; New = $u.New; Unread = $u.Change; OldName = $u.OldName })
        }
    }
    else {
        $pairs.Add([pscustomobject]@{ Relative = $newItem.Name + $suffix; Name = $newItem.Name; Label = $Label; Old = $oldItem.FullName; New = $newItem.FullName })
    }
    return [pscustomobject]@{ Old = $oldItem; New = $newItem }
}

if ($PSCmdlet.ParameterSetName -eq 'Versions') {
    # 版を続けて比べる（v1.0 → v1.1 → v1.2）。フォルダ 1 つなら、版数だけが違う名前のファイルを版数の順に並べる
    $items = @($Versions | ForEach-Object {
            if (-not (Test-Path -LiteralPath $_)) { throw "見つかりません: $_" }
            Get-Item -LiteralPath $_
        })
    $steps = New-Object System.Collections.Generic.List[object]
    if ($items.Count -eq 1 -and $items[0].PSIsContainer) {
        $groups = [ordered]@{}
        foreach ($f in (Get-ExcelFiles $items[0].FullName).Values) {
            if ($null -eq (Get-NameVersion ([System.IO.Path]::GetFileName($f.Relative)))) { continue }
            $key = Get-VersionlessName $f.Relative
            if (-not $groups.Contains($key)) { $groups[$key] = New-Object System.Collections.Generic.List[object] }
            $groups[$key].Add((Get-Item -LiteralPath $f.Path))
        }
        foreach ($key in $groups.Keys) {
            $list = @($groups[$key] | Sort-Object @{ e = { Get-NameVersion $_.Name } }, LastWriteTime)
            for ($i = 1; $i -lt $list.Count; $i++) { $steps.Add(@($list[$i - 1], $list[$i])) }
        }
        if ($steps.Count -eq 0) { throw ('版数（_v1.0・第1.0版 など）だけが違う名前のファイルが 2 つ以上ありません: {0}' -f $items[0].FullName) }
    }
    else {
        if ($items.Count -lt 2) { throw '-Versions には、版を 2 つ以上（ファイルかフォルダ）か、版数の付いたファイルを置いたフォルダを 1 つ指定してください' }
        if (@($items | Where-Object { $_.PSIsContainer }).Count -notin @(0, $items.Count)) { throw '-Versions は、すべてファイルか、すべてフォルダにしてください' }
        # すべてに版数があれば版数の順、そうでなければ指定した順
        if (@($items | Where-Object { $null -eq (Get-NameVersion $_.Name) }).Count -eq 0) { $items = @($items | Sort-Object @{ e = { Get-NameVersion $_.Name } }, LastWriteTime) }
        for ($i = 1; $i -lt $items.Count; $i++) { $steps.Add(@($items[$i - 1], $items[$i])) }
    }
    foreach ($st in $steps) {
        $r = Add-ComparePairs $st[0].FullName $st[1].FullName ('{0} → {1}' -f (Get-NameVersionText $st[0].Name), (Get-NameVersionText $st[1].Name))
        if (-not $oldItem) { $oldItem = $r.Old }
        $newItem = $r.New
    }
    $compared = $items   # 比べたもの（「条件」のシートに書く）
}
else {
    $r = Add-ComparePairs $Old $New
    $oldItem = $r.Old
    $newItem = $r.New
    $compared = @($oldItem, $newItem)
}

Write-OldFormatNotice $script:OldWord '比べていない' -Word
if ($script:SkippedOutputs.Count -gt 0) {
    $skipped = @($script:SkippedOutputs | Select-Object -Unique)
    $names = @($skipped | Select-Object -First 5)
    if ($skipped.Count -gt 5) { $names += 'ほか {0} 件' -f ($skipped.Count - 5) }
    Write-Warning ('このツールが前に保存した結果（印を付けた写し・差分の一覧）{0} 件は比べません: {1}' -f $skipped.Count, ($names -join '・'))
}

$unread = @($pairs | Where-Object { $_.Unread })
if ($unread.Count -gt 0) {
    Write-Warning ('中身を比べられないファイル（PowerPoint・PDF・CSV など）に、旧と新で違うものが {0} 件あります。開いて確かめてください: {1}' -f $unread.Count, (Join-FileName @($unread | ForEach-Object { '{0}（{1}）' -f $_.Relative, $_.Unread })))
}

$summary = New-Object System.Collections.Generic.List[object]
$index = 0
$markedCount = 0
$overwritten = New-Object System.Collections.Generic.List[string]   # 版情報のほかに違いの無い版の組（-Versions）
# 中身を読めない文書で、名前か場所だけが変わったもの（1 バイトも違わない）は、比べる組に入れない
$items = @($pairs | Where-Object { -not $_.Stale -and $null -eq $_.Unread -and $_.Old -and $_.New } | ForEach-Object {
        @{ File = $_.Relative; Old = $_.Old; New = $_.New; Length = [math]::Max([System.IO.FileInfo]::new($_.Old).Length, [System.IO.FileInfo]::new($_.New).Length) }
    })
$workOptions = @{ Old = '-'; New = '-'; NoExcel = $true }
foreach ($name in 'KeyColumn', 'NoRowAlign', 'NoColumnAlign', 'CompareFormat', 'CheckHistory', 'HistorySheet', 'Ignore', 'OutHistory', 'OutHtml') {
    if ($PSBoundParameters.ContainsKey($name)) { $workOptions[$name] = $PSBoundParameters[$name] }
}
$work = New-ToolWork $toolPath $workOptions $items -Serial:($VerbosePreference -ne 'SilentlyContinue')   # 詳しい表示（-Verbose）は、別の実行空間からは出せない
$itemIndex = 0
try {
foreach ($p in $pairs) {
    $index++
    Write-Progress -Activity 'Excel を比較中' -Status ("{0}/{1}  {2}" -f $index, $pairs.Count, $p.Relative) -PercentComplete ([int](100 * $index / $pairs.Count))
    $script:CurrentFile = $p.Relative
    $script:CurrentNewPath = $p.New
    $script:CurrentOldPath = $p.Old
    $before = $script:Diffs.Count
    $state = ''
    $named = 0   # 名前か場所が変わったことの差分の数
    try {
        if ($p.OldName) {
            $state = Get-PathChange $p.OldName $p.Name
            $word = $(if ($state -eq '移動') { 'ファイルの場所を変更' } else { 'ファイル名を変更' })
            Add-Diff '' $null $null 'ファイル' $state $p.OldName $p.Name -DetailText ('{0}: {1} → {2}' -f $word, $p.OldName, $p.Name)
            $named = 1
            if ($OutHistory) { $script:HistoryDrafts.Add([pscustomobject]@{ File = $p.Relative; Section = '全体'; Description = ('{0}（旧: {1}）' -f $word, $p.OldName); Location = '' }) }
        }
        # 同じフォルダに新しい版のある古い版は比べない（Remove-OldVersions）
        if ($p.Stale) { $state = '古い版' }
        elseif ($p.Unread) { $state = '未比較' }
        elseif ($null -ne $p.Unread) { }   # 中身を読めない文書で、名前か場所だけが変わったもの
        elseif (-not $p.Old) {
            Add-Diff '' $null $null 'ファイル' '追加' $null $p.Relative; $state = '追加'
            if ($OutHistory) { $script:HistoryDrafts.Add([pscustomobject]@{ File = $p.Relative; Section = '全体'; Description = '新規作成'; Location = '' }) }
        }
        elseif (-not $p.New) { Add-Diff '' $null $null 'ファイル' '削除' $p.Relative $null; $state = '削除' }
        else {
            $ignoredBefore = $script:IgnoredCounts.Clone()
            $result = Get-ToolResult $work $itemIndex $readPair
            $itemIndex++
            Add-PairResult $result
            if ($result.Error) { throw $result.Error }
            if ($script:Diffs.Count -gt $before + $named) { $state = '差分あり' }
            elseif (-not $named) { $state = '同じ' }
            # 版を続けて比べたとき（-Versions）、版数の違う 2 つの版が、版情報（表紙の版数・改訂履歴など。-Ignore で外したものも）のほかに違わなければ、
            # 前の版のファイルを直してから版を上げた（前の版が新しい内容で上書きされた）疑いがある
            $oldVersion = Get-NameVersion ([System.IO.Path]::GetFileName($p.Old))
            $newVersion = Get-NameVersion ([System.IO.Path]::GetFileName($p.New))
            if ($p.Label -and $null -ne $oldVersion -and $null -ne $newVersion -and $oldVersion -ne $newVersion) {
                $added = @($script:Diffs.GetRange($before, $script:Diffs.Count - $before).ToArray())
                $versionInfo = @($added | Where-Object { $_.Tag -eq '版情報' }).Count + $script:IgnoredCounts['版情報'] - $ignoredBefore['版情報']
                $others = @($added | Where-Object { $_.Tag -ne '版情報' }).Count + $script:IgnoredCounts['表記'] - $ignoredBefore['表記'] + $script:IgnoredCounts['設定'] - $ignoredBefore['設定']
                if ($versionInfo -gt 0 -and $others -eq 0) { $overwritten.Add(('{0} → {1}' -f [System.IO.Path]::GetFileName($p.Old), [System.IO.Path]::GetFileName($p.New))) }
            }
        }
    }
    catch {
        $state = '失敗'
        Write-Warning ("{0}: 比較できませんでした: {1}" -f $p.Relative, $_.Exception.Message)
    }
    if ($OutMarkedDir -and $state -eq '差分あり') {
        # 写しは比べたファイルと同じ名前にする。版を続けて比べたとき（-Versions）は、拡張子の前に版の組を付ける（画面設計書_v1.1（v1.0 → v1.1）.xlsx）
        $markedName = $p.Name
        if ($p.Label) { $markedName = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($p.Name), ('{0}（{1}）{2}' -f [System.IO.Path]::GetFileNameWithoutExtension($p.Name), $p.Label, [System.IO.Path]::GetExtension($p.Name))) }
        $markedPath = [System.IO.Path]::GetFullPath((Join-Path $OutMarkedDir $markedName))
        if (@('.xlsx', '.xlsm') -notcontains [System.IO.Path]::GetExtension($p.New).ToLowerInvariant()) {
            Write-Warning ("{0}: 印を付けた写しは .xlsx / .xlsm だけ作れます" -f $p.Relative)
        }
        elseif ($markedPath -ieq [System.IO.Path]::GetFullPath($p.New) -or $markedPath -ieq [System.IO.Path]::GetFullPath($p.Old)) {
            Write-Warning ("{0}: 印を付けた写しの保存先が比べたファイルと同じため、作りません: {1}" -f $p.Relative, $markedPath)
        }
        else {
            try {
                Export-MarkedCopy -SourcePath $p.New -OutPath $markedPath -Diffs $script:Diffs.GetRange($before, $script:Diffs.Count - $before).ToArray()
                $markedCount++
            }
            catch { Write-Warning ("{0}: 印を付けた写しを作れませんでした（同名のファイルを Excel で開いていませんか）: {1}" -f $p.Relative, $_.Exception.Message) }
        }
    }
    $summary.Add([pscustomobject]@{ File = $p.Relative; State = $state; Count = $script:Diffs.Count - $before; Old = $p.Old; New = $p.New })
}
}
finally { Stop-ToolWork $work }
Write-Progress -Activity 'Excel を比較中' -Completed
if ($overwritten.Count -gt 0) {
    Write-Warning ('版情報（表紙の版数・改訂履歴など）のほかに違いの無い版があります。前の版のファイルが新しい内容で上書きされていませんか（前の版のファイルを直してから版を上げた など。変更は、前に納品した版などと比べて確かめてください）: {0}' -f ($overwritten -join '・'))
}

$script:Diffs

$states = $summary | Group-InOrder State | ForEach-Object { '{0} {1}' -f $_.Name, $_.Count }
$line = "{0} ファイル: {1} / 差分 {2} 件" -f $summary.Count, ($states -join ' / '), $script:Diffs.Count
$tagged = @(@('表記', '表記のみ'), @('版情報', '版情報') | ForEach-Object { $n = @($script:Diffs | Where-Object Tag -eq $_[0]).Count; if ($n -gt 0) { '{0} {1} 件' -f $_[1], $n } })
if ($tagged.Count -gt 0) { $line += '（うち ' + ($tagged -join '・') + '）' }
$dropped = @(@('表記', '表記のみ'), @('版情報', '版情報'), @('設定', '設定') | ForEach-Object { if ($script:IgnoredCounts[$_[0]] -gt 0) { '{0} {1} 件' -f $_[1], $script:IgnoredCounts[$_[0]] } })
if ($dropped.Count -gt 0) { $line += ' / 除いた差分: ' + ($dropped -join '・') }

if ($OutXlsx) {
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($d in $script:Diffs) {
        $oldValue = $d.Old; $newValue = $d.New
        if ($d.Segments) {
            # 変わった部分に色を付ける（削除は赤の取り消し線、追加は赤の太字）
            $oldValue = @{ Runs = @($d.Segments | Where-Object { $_.Op -ne '+' } | ForEach-Object { @{ Text = $_.Text; Style = $(if ($_.Op -eq '-') { 'Deleted' } else { '' }) } }) }
            $newValue = @{ Runs = @($d.Segments | Where-Object { $_.Op -ne '-' } | ForEach-Object { @{ Text = $_.Text; Style = $(if ($_.Op -eq '+') { 'Inserted' } else { '' }) } }) }
        }
        # 変更前・変更後の無い差分（改訂履歴のシートが無い・改訂履歴に追記が無い）は、変更後の欄に内容を書く
        elseif (-not $oldValue -and -not $newValue) { $newValue = $d.Detail }
        $row = @{ Values = @($d.File, $d.Sheet, $d.Location, $d.OldLocation, $d.Kind, $d.Change, $oldValue, $newValue, $d.Tag) }
        # 削除は旧のファイル、それ以外は新のファイルの該当セルを開く
        $target = $d.Path; $cell = $d.Cell
        if ($d.Change -eq '削除') {
            $target = $d.OldPath
            if ($d.OldLocation) { $cell = $d.OldLocation.Substring($d.OldLocation.LastIndexOf('!') + 1) }
        }
        if ($target) {
            $loc = ''
            $linkSheet = $d.Sheet
            if ($d.Change -eq '削除') { $linkSheet = $d.OldSheet }
            if ($linkSheet -and $d.Kind -ne 'シート' -and $cell) { $loc = "'{0}'!{1}" -f $linkSheet.Replace("'", "''"), $cell }
            $row.Link = @{ Column = 2; Path = $target; Location = $loc }
        }
        $rows.Add($row)
    }
    $fileRows = New-Object System.Collections.Generic.List[object]
    foreach ($s in $summary) {
        $row = @{ Values = @($s.File, $s.State, $s.Count, $s.Old, $s.New) }
        $t = $s.New; if (-not $t) { $t = $s.Old }
        if ($t) { $row.Link = @{ Column = 0; Path = $t; Location = '' } }
        $fileRows.Add($row)
    }
    $isPair = $PSCmdlet.ParameterSetName -eq 'Pair'
    $conditions = [ordered]@{
        '旧（変更前）' = $(if ($isPair) { $oldItem.FullName })
        '新（変更後）' = $(if ($isPair) { $newItem.FullName })
        '比べた版' = $(if (-not $isPair) { @($compared | ForEach-Object { $_.FullName }) })
        '結果' = $line
        '中のフォルダ' = $(if (@($compared | Where-Object { $_.PSIsContainer }).Count -gt 0) { if ($NoRecurse) { '比べていない' } else { '比べた' } })
        '比べ方' = $(if ($NoRowAlign) { '同じ番地のセルどうしを比べた' } else { '行や列の追加・削除でずれた分を合わせて比べた' })
        '列のずれ' = $(if ($NoColumnAlign -and -not $NoRowAlign) { '合わせていない' })
        '行を見分ける列' = $(if (-not $NoRowAlign) { @($KeyColumn | Where-Object { $_ }) -join '、' })
        'セルの書式' = $(if ($CompareFormat) { '比べた' } else { '比べていない' })
        '改訂履歴の書き忘れ' = $(if ($CheckHistory) { '確かめた' } else { '確かめていない' })
        '結果から除いた違い' = @($Ignore | Where-Object { $_ }) -join '、'
        '改訂履歴のシートの名前' = $(if ($PSBoundParameters.ContainsKey('HistorySheet')) { $HistorySheet })
    }
    try {
        Export-Workbook -FilePath $OutXlsx -Sheets @(
            @{
                Name = '差分一覧'
                Columns = @(@{ Header = 'ファイル'; Width = 36 }, @{ Header = 'シート'; Width = 16 }, @{ Header = '場所'; Width = 20 }, @{ Header = '旧の場所'; Width = 16 },
                    @{ Header = '種類'; Width = 9 }, @{ Header = '変更'; Width = 7 }, @{ Header = '変更前'; Width = 45 }, @{ Header = '変更後'; Width = 45 }, @{ Header = '分類'; Width = 8 })
                Rows = $rows
            },
            @{
                Name = 'ファイル別'
                Columns = @(@{ Header = 'ファイル'; Width = 45 }, @{ Header = '結果'; Width = 10 }, @{ Header = '差分'; Width = 8 }, @{ Header = '旧'; Width = 60 }, @{ Header = '新'; Width = 60 })
                Rows = $fileRows
            }, (New-ConditionSheet $conditions))
    }
    catch {
        Write-Warning ("結果を保存できませんでした（同名のファイルを Excel で開いていませんか）: {0} : {1}" -f $OutXlsx, $_.Exception.Message)
        $OutXlsx = $null
    }
}

if ($OutHtml) {
    try { Export-DiffHtml -OutPath $OutHtml -Summary $summary }
    catch {
        Write-Warning ("差分を見る HTML を保存できませんでした: {0} : {1}" -f $OutHtml, $_.Exception.Message)
        $OutHtml = $null
    }
}

if ($OutHistory) {
    # 改訂履歴の下書き（New-DesignDocument.ps1 -Bump -CompareWith もこれを使う）
    $encoding = 'UTF8'
    if ($PSVersionTable.PSVersion.Major -ge 6) { $encoding = 'utf8BOM' }
    try {
        $script:HistoryDrafts | Select-Object @{ n = 'ファイル'; e = { $_.File } }, @{ n = '改訂箇所'; e = { $_.Section } }, @{ n = '改訂内容'; e = { $_.Description } }, @{ n = '場所'; e = { $_.Location } } |
            Export-Csv -LiteralPath $OutHistory -NoTypeInformation -Encoding $encoding
    }
    catch {
        Write-Warning ("改訂履歴の下書きを保存できませんでした: {0} : {1}" -f $OutHistory, $_.Exception.Message)
        $OutHistory = $null
    }
}

Write-Host ''
Write-Host $line
$moved = @($pairs | Where-Object { $_.OldName })
if ($moved.Count -gt 0) { Write-Host ('名前か場所が変わったとみなして、前のファイルと比べました（{0} 件）: {1}' -f $moved.Count, (Join-FileName @($moved | ForEach-Object { '{0} → {1}' -f $_.OldName, $_.Name }))) }
if ($OutXlsx) { Write-Host "結果を保存しました: $OutXlsx" }
if ($OutHtml) { Write-Host "差分を見る HTML を保存しました（ブラウザーで開きます）: $OutHtml" }
if ($markedCount -gt 0) { Write-Host ("差分の印を付けた写しを保存しました: {0}（{1} ファイル）" -f $OutMarkedDir, $markedCount) }
if ($OutHistory) {
    Write-Host ("改訂履歴の下書きを保存しました: {0}（{1} 件）" -f $OutHistory, $script:HistoryDrafts.Count)
    foreach ($h in $script:HistoryDrafts) { Write-Host ('  {0}  {1}  {2}' -f $h.File, $h.Section, $h.Description) }
}

# .SYNOPSIS
#     2 つの Excel ファイル（またはフォルダ）を比べ、セル単位の差分を一覧にします（Excel 不要）。Word（.docx / .docm）も段落・表の行で比べます。
#
# .DESCRIPTION
#     値・数式・コメント・図形・画像・シートの追加削除を比べます。
#     図形・画像（.xlsx / .xlsm）は、文字の変更と追加・削除に加えて、位置・大きさの変化（行・列の挿入でセルと一緒に動いただけのものは除く）と、
#     画像の中身の変化（画面のスクリーンショットの貼り替えなど）も出します。画像は中身（データ）で比べるので、同じ画面を撮り直しただけでも「変更」になります。
#     グラフ・SmartArt は図形として、中の文字も比べます（グラフの値と項目名は、元の表のセルの差分に出ます）。
#     行や列を挿入・削除した場合でも、それより下（右）のセルがすべて「変更」にならないよう、
#     同じ内容の行・列どうしを対応付けてから比べます（-NoRowAlign で無効にできます）。対応の付かない行は、似ている行どうしを、順序を保って
#     似ている度合いの合計が最大になるよう組にします（行を削除して No を振り直した表でも、すぐ下の似た行と取り違えません）。
#     行・列の挿入・削除でセルと一緒にずれただけの相対参照の数式（=B3*C3 → =B4*C4）は、変更にしません。
#     場所が変わった行は「移動」、中身がよく似たシートの名前が変わった場合は「名前変更」として出力します。
#     移動と同時に No などの番号を振り直した行や、セルを 1 つ変えた行も、項目名などその列に 1 回しか出てこない語が同じなら「移動」とします（変えたセルは「変更」）。
#     行の挿入・削除・移動で No などの連番が振り直された場合は、番号のセルの変更を「連番の振り直し」1 件にまとめます。
#     長い文字列の変更は、変わった部分だけを「…受注を[-登録-]{+更新+}する…」の形で示します。
#     取り消し線（消した仕様の印）の違いは、いつも比べます（.xlsx / .xlsm のみ）。
#     -CompareFormat を付けると、文字の書式（太字・斜体・下線・取り消し線・文字色）と塗りつぶし、文字列の一部だけの書式も比べます。
#     全角・半角などの表記だけの変更と、版数・更新日・改訂履歴の変更には分類（表記・版情報）を付け、-Ignore で外せます。
#
#     入力規則・条件付き書式・ヘッダーとフッター・リンク先・セルの結合・シートの順番・シートや行と列の表示/非表示・フィルター・シートの保護・印刷範囲・名前の定義の変更も出します
#     （.xlsx / .xlsm。-Ignore 設定 で外せます）。
#     Word（.docx / .docm）は、本文の段落と表の行を文書の順に 1 つのシート「本文」の行として読み、同じ方法で比べます。
#     ヘッダー・フッター・脚注は別のシートとして比べ、コメントとリンク先の変更も出します。
#     テキストボックス・グラフ・SmartArt の文字とグラフの数値、画像の貼り替え・追加・削除・移動も比べます（書式は比べません）。
#
#     フォルダどうしを指定すると、同じ相対パスのファイルを比べ、片方にしかないファイルは追加・削除として出力します。
#     片方にしかないファイルどうしで中身がよく似ていれば、名前か場所が変わった同じファイルとみなして中身を比べ、「名前変更」「移動」も出力します。
#     中身を読めない文書（PowerPoint・PDF など）は比べず、旧と新で違うもの・片方にしかないものがあれば「未比較」として知らせます。
#     版数だけが違う名前のファイル（_v1.0 と _v1.1、第1.0版 と 第1.1版 など）は、1 対 1 なら同じファイルとして比べます。
#     結果は 1 差分 1 行のオブジェクトで出力し、-OutXlsx で該当セルへのリンク付きの一覧に保存できます。
#     -OutMarkedDir を付けると、新のブックの写しに差分の印（セルの色と、選んだときに出る変更前の値）を付けて保存します。
#     -OutHtml を付けると、差分をシートの方眼のまま色付けして見る HTML（ブラウザーで開く）を保存します。
#     -CheckHistory を付けると、改訂履歴に書かれていない変更を、改訂履歴に書く文の下書きとともに知らせます。
#     -OutHistory を付けると、すべての変更の改訂履歴の下書きを CSV に保存します。
#
# .PARAMETER Old
#     比較元（変更前）のファイルまたはフォルダ。
#
# .PARAMETER New
#     比較先（変更後）のファイルまたはフォルダ。
#     フォルダどうしでは、同じ相対パスのファイルと、版数（_v1.0・第1.0版 など）だけが違う名前のファイルを比べます。
#     名前や場所の変わったファイルは、中身がよく似ていれば前のファイルと比べます。
#     同じフォルダに同じ文書の版が複数あれば（版を上げたあとに前の版が残った作業中のフォルダなど）、いちばん新しい版を比べ、
#     古い版は比べずに「古い版」とします。前に比べるフォルダの中へ保存したこのツールの結果（印を付けた写し・差分の一覧）は比べません。
#
# .PARAMETER Versions
#     版を続けて比べます（-Old / -New の代わり）。版のファイル・フォルダを 3 つ以上並べると v1.0 → v1.1 → v1.2 のように隣どうしを比べ、
#     結果を 1 つの一覧・HTML にまとめます（どれも版数が付いていれば版数の順、そうでなければ指定した順）。
#     フォルダを 1 つだけ指定すると、その中の版数（_v1.0・第1.0版 など）だけが違う名前のファイルを版数の順に比べます。
#     版数の違う 2 つの版が版情報（表紙の版数・改訂履歴など）のほかに違わなければ、前の版のファイルが新しい内容で
#     上書きされていないか、警告で知らせます。
#
# .PARAMETER KeyColumn
#     行をキーの値で対応付ける表の、キー列の見出し（複数指定可）。例: -KeyColumn '物理名', '項目ID'
#     見出しと同じ文字のセルを探し、その下でキー列に値がある行を 1 つの表として、キーが同じ行どうしを比べます。
#     並べ替えや途中への挿入があっても正しく対応付けられ、順番が変わった行は「移動」として出力します。
#     キーの値が表の中で重複している場合は、その表は通常の方法（内容）で対応付けます。
#
# .PARAMETER NoRowAlign
#     行・列の対応付けを行わず、同じセル番地どうしを比べます。
#
# .PARAMETER NoColumnAlign
#     列の挿入・削除の対応付けを行いません。
#
# .PARAMETER CompareFormat
#     セルの書式も比べます（.xlsx / .xlsm のみ）。対象は太字・斜体・下線・取り消し線・文字色・塗りつぶしと、
#     文字列の一部だけに付けた書式です（フォントの種類・大きさ・罫線・表示形式は比べません）。
#     同じ変更が隣り合うセルは「A5:F5」のように範囲にまとめます。
#
# .PARAMETER CheckHistory
#     新のブックの改訂履歴のシートに追記・変更した行に、ほかのシートの変更が書かれているかを確かめます。
#     変更した行を表す語（左から 2 つ。例: 論理名と物理名）が改訂履歴に無い変更を、行ごとに「改訂履歴 / 記載なし」として、
#     「T_ORDER 合計金額（TOTAL_AMOUNT）: 桁数を 9 → 11 に変更」のような下書きとともに出力します（全角・半角は区別しません）。
#     改訂履歴に追記が無い場合や、改訂履歴のシートが無い場合も知らせます。
#     図形・画像の変更は、シートごとに 1 件にまとめ、シート名が改訂履歴に書かれているかで確かめます。
#
# .PARAMETER HistorySheet
#     -CheckHistory・-OutHistory で使う、改訂履歴のシート名の正規表現。既定は「改訂履歴|変更履歴|改版履歴|更新履歴|改訂記録」。
#     差分の分類「版情報」（改訂履歴のシートの変更）にも使います。
#
# .PARAMETER Ignore
#     結果から外す差分の分類（複数可）。
#       表記    全角・半角、空白・改行、英字の大文字・小文字だけが違う変更（表記ゆれを直したときなど）
#       版情報  改訂履歴のシートの変更と、版数・更新日・更新者などの欄の変更（版を上げるたびに変わるもの。表の中の行は除く）と、
#               ヘッダー・フッターの版数・日付だけの変更
#       設定    入力規則・条件付き書式・ヘッダーとフッター・リンク先・セルの結合・シートの順番・シートや行と列の表示・
#               フィルター・シートの保護・印刷範囲・名前の定義の変更
#     指定しなくても、表記・版情報の差分は分類（Tag。一覧の「分類」の列）を付けて出力し、HTML では絞り込みで隠せます。
#
# .PARAMETER OutHistory
#     改訂履歴に書く文の下書きを CSV（ファイル・改訂箇所・改訂内容・場所。UTF-8 BOM 付き）に保存します。
#     変更した行（列・シート）ごとに「合計金額（TOTAL_AMOUNT）: 桁数を 9 → 11 に変更」のような文にします。
#     改訂履歴のシートの変更と、版数・更新日・更新者などの欄（左隣の見出しで判断）の変更は含めません。
#     フォルダどうしを比べたとき、新しく足したファイルは「全体 / 新規作成」にします。
#     New-DesignDocument.ps1 -Bump -CompareWith は、この下書きを改訂履歴に書き込みます。
#
# .PARAMETER NoRecurse
#     フォルダを比べるとき、サブフォルダを見ません。
#
# .PARAMETER NoExcel
#     Excel を起動しません（.xls / .xlsb は比較できず、結果は「失敗」になります）。
#
# .PARAMETER OutXlsx
#     結果を xlsx に保存します（差分一覧・ファイル別・条件。場所をクリックすると該当セルが開きます）。
#     「条件」のシートに、日時・比べたファイル・比べ方などを残します。
#     長い文字列の変更は、変更前の削除した部分を赤の取り消し線、変更後の追加した部分を赤の太字で示します。
#
# .PARAMETER OutHtml
#     差分をシートの方眼のまま色付けして見る HTML を保存します（1 ファイル。ブラウザーで開きます。外部のファイル・通信は使いません）。
#     列幅・結合セルを Excel に近い形で表示し、変更・追加・削除・移動したセルや行に色を付けます。
#     マウスを重ねたセルの変更前・変更後（変わった文字に色）、新・旧・左右に並べる表示の切り替え、差分の一覧からのジャンプ、前後の差分への移動ができます。
#     左右に並べると、対応する行・列をそろえて表示します。「変わった行だけ」で、差分のある行の前後だけを表示できます。
#     図形・画像の差分のあるシートは画像も入れ、旧と新の画像を並べて、絵として違うところを枠で囲んで見られます（撮り直しただけなら「見た目は同じ」）。
#
# .PARAMETER OutMarkedDir
#     差分のあった新のブック（.xlsx / .xlsm）の写しを、このフォルダーに同じ名前（フォルダーどうしなら同じ相対パス）で保存し、
#     差分の印を付けます（-Versions では、名前の拡張子の前に「（v1.0 → v1.1）」のように版の組を付けます）。
#     変更したセルは黄、追加したセル・行・列は緑、値を消したセルは赤、移動した行は青で塗り、
#     セルを選ぶと変更前の値などが出るようにします（データの入力規則の入力時メッセージ。既に入力規則のあるセルには付けません）。
#     末尾に、各セルへのリンク付きの「差分一覧」シートを足します。元のブックは変更しません。
#
# .EXAMPLE
#     # 版の履歴をまとめて見る（v1.0 → v1.1 → v1.2 の変更を 1 つの画面に）
#     .\Compare-Excel.ps1 -Versions D:\設計書\履歴 -OutHtml D:\版の履歴.html
#
# .EXAMPLE
#     .\Compare-Excel.ps1 .\v1.0\テーブル定義書.xlsx .\v1.1\テーブル定義書.xlsx
#
# .EXAMPLE
#     # 版のフォルダどうしを比べて保存する
#     .\Compare-Excel.ps1 D:\納品\v1.0 D:\納品\v1.1 -OutXlsx D:\差分_v1.0-v1.1.xlsx
#
# .EXAMPLE
#     # カラム定義を物理名で、インデックス定義をインデックス名で対応付ける
#     .\Compare-Excel.ps1 .\v1.0\テーブル定義書.xlsx .\v1.1\テーブル定義書.xlsx -KeyColumn '物理名', 'インデックス名'
#
# .EXAMPLE
#     # 書式（赤字・取り消し線・塗りつぶしなど）の変更も比べる
#     .\Compare-Excel.ps1 .\v1.0\画面設計書.xlsx .\v1.1\画面設計書.xlsx -CompareFormat
#
# .EXAMPLE
#     # 改訂履歴の記載漏れを確かめる
#     .\Compare-Excel.ps1 D:\納品\v1.0 D:\納品\v1.1 -CheckHistory -KeyColumn '物理名'
#
# .EXAMPLE
#     # 改訂履歴の下書きを作る
#     .\Compare-Excel.ps1 D:\納品\v1.0 D:\納品\v1.1 -OutHistory D:\改訂履歴_下書き.csv
#
# .EXAMPLE
#     # 差分をシートの方眼のまま色付けして、ブラウザーで見る
#     .\Compare-Excel.ps1 D:\納品\v1.0 D:\納品\v1.1 -OutHtml D:\差分_v1.0-v1.1.html
#
# .EXAMPLE
#     # 新の版の写しに差分の印を付けて、レビュー用に保存する
#     .\Compare-Excel.ps1 D:\納品\v1.0 D:\納品\v1.1 -OutMarkedDir D:\差分レビュー
#
# .NOTES
#     要件: PowerShell 5.1 以降。.xlsx / .xlsm は Excel 不要。同じフォルダに ExcelTools.psm1 と Search-Excel.ps1 が必要です。
#     列幅と行の高さ・条件付き書式の優先順位・保護のパスワードの違い・セルのロック・マクロは比べません。
#     列の挿入・削除は、列ごとの値の集まりが似ている列どうしを対応付けて見つけます（値の少ない列は見つけにくい）。
