[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $Path,

    [ValidateSet('View', 'Hidden', 'Comment', 'Revision', 'Word', 'Property', 'Link', 'Error', 'Macro', 'Print', 'Version', 'Picture')]
    [string[]] $Check = @('View', 'Hidden', 'Comment', 'Revision', 'Word', 'Property', 'Link', 'Error', 'Macro', 'Print', 'Version', 'Picture'),

    [string] $Words = ('TODO|TBD|FIXME|ＴＯＤＯ|ＴＢＤ|要確認|要検討|要調整|未定|検討中|調整中|仮置き|[（(]仮称?[)）]|ここに(?:記入|記載|入力)|XXX|ＸＸＸ|(?<![一二三四五六七八九○〇◯●])[○〇◯●]{2}|××|△△|？？' +
        # あとで書く・後日記載（「後で記入できる」のような、画面の動きの説明は除く）
        '|(?:あとで|後で|後日)、?(?:書(?:く|きます)|(?:記入|記載|記述|追記|検討)(?!でき|可|する(?:こと|場合|と))|(?:決め|埋め|考え)(?:る|ます)(?!こと|場合|と))|(?:追記|記載|記入)予定' +
        # 仮の番号・日付: DTO-01-xx・2026/xx/xx・xx月（CSS の xx-large と、Java の -XX: は除く）、E0xx（HTTP の 4xx・5xx は除く）、20xx年
        '|(?<![A-Za-z0-9])(?:[A-Za-z0-9]{1,12}[\-_/])*[xｘ]{2}(?![A-Za-z0-9xｘ]|-(?:large|small)|:[+\-A-Za-z])(?:[\-_/][A-Za-z0-9]{1,12})*|(?<![A-Za-z0-9])(?!(?:HTTPS?|status|code)?[_\-]?[1-5]xx)[A-Za-z][A-Za-z0-9_\-]*[0-9]xx(?![A-Za-z0-9])|(?<![A-Za-z0-9])20xx(?![A-Za-z0-9])'),

    [string] $AllowedNames,

    [ValidateRange(10, 400)]
    [int] $Zoom = 100,

    [string] $FileNamePattern,

    [switch] $RequirePageNumber,

    [string] $HeaderFooterText,

    [string] $HistorySheet = '改訂履歴|変更履歴|改版履歴|更新履歴|改訂記録',

    [switch] $NoRecurse,

    [switch] $Fix,

    [string] $BackupDir,

    [string] $OutXlsx
)

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression
Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking

$searchScript = Join-Path $PSScriptRoot 'Search-Excel.ps1'
$resetScript = Join-Path $PSScriptRoot 'Reset-ExcelView.ps1'
if ($BackupDir) { $BackupDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($BackupDir) }

$toolPath = $PSCommandPath
foreach ($p in @($Words, $AllowedNames, $FileNamePattern, $HeaderFooterText, $HistorySheet)) {
    if ($p) {
        try { [void][regex]::new($p) }
        catch { throw "正規表現が不正です: $p 詳細: $($_.Exception.InnerException.Message)" }
    }
}
if ($OutXlsx) {
    $OutXlsx = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutXlsx)
    if ([System.IO.Path]::GetExtension($OutXlsx) -ne '.xlsx') { throw "-OutXlsx の拡張子は .xlsx にしてください: $OutXlsx" }
}

Update-TypeData -TypeName 'ExcelDeliverable.Issue' -DefaultDisplayPropertySet File, Location, Level, Detail -Force -WhatIf:$false

$checkSet = @{}
foreach ($c in $Check) { $checkSet[$c] = $true }

$errorValues = @('#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#SPILL!', '#CALC!', '#FIELD!', '#BLOCKED!', '#CONNECT!', '#BUSY!', '#UNKNOWN!')
$maxPerSheet = 20   # エラー値などを 1 シートで個別に挙げる上限（超えた分はまとめて 1 件にする）

# 用紙の幅と高さ（インチ）。pageSetup の paperSize の番号ごと。無い場合は Letter（Excel の既定）
$paperSizes = @{
    1 = @('レター', 8.5, 11); 5 = @('リーガル', 8.5, 14); 8 = @('A3', 11.69, 16.54); 9 = @('A4', 8.27, 11.69); 11 = @('A5', 5.83, 8.27)
    12 = @('B4', 10.12, 14.33); 13 = @('B5', 7.17, 10.12)
}

# ---------------------------------------------------------------- 指摘の記録


$script:Issues = New-Object System.Collections.Generic.List[object]

function Add-Issue {
    param(
        [ValidateSet('エラー', '警告', '情報')] [string] $Level,
        [string] $Category,
        [string] $Item,
        [string] $Detail,
        [string] $Sheet = '',
        [string] $Cell = ''
    )
    $location = $Sheet
    if ($Sheet -and $Cell) { $location = '{0}!{1}' -f $Sheet, $Cell }
    $issue = [pscustomobject]@{
        File     = $script:CurrentFile
        Location = $location
        Level    = $Level
        Category = $Category
        Item     = $Item
        Detail   = $Detail
        Sheet    = $Sheet
        Cell     = $Cell
        Path     = $script:CurrentPath
    }
    $issue.PSObject.TypeNames.Insert(0, 'ExcelDeliverable.Issue')
    $script:Issues.Add($issue)
}

function Get-WordExcerpt {
    #     残っている文言（Match）のある文を、指摘に出す長さ（40 文字）にする。後ろのほうにある文言は、その前後を出す
    param([string] $Text, $Match)
    $max = 40
    if ($Text.Length -le $max) { return $Text }
    if ($Match.Index + $Match.Length -le $max) { return $Text.Substring(0, $max) + '…' }
    $from = [math]::Max(0, [math]::Min($Match.Index - 15, $Text.Length - $max))
    if ([char]::IsLowSurrogate($Text[$from])) { $from-- }
    $length = [math]::Min([math]::Max($max, $Match.Index + $Match.Length - $from), $Text.Length - $from)
    $excerpt = '…' + $Text.Substring($from, $length)
    if ($from + $length -lt $Text.Length) { $excerpt += '…' }
    return $excerpt
}

function Add-WordMark {
    #     「残っている文言」の指摘の、文の中の消し忘れの言葉に、強調の印を付ける（結果の Excel で赤い太字になる）
    param([string] $Detail)
    $label = 'が残っています: '
    $from = $Detail.IndexOf($label, [System.StringComparison]::Ordinal)
    if ($from -lt 0) { return $Detail }
    $from += $label.Length
    return Add-HitMark $Detail @([regex]::Matches($Detail.Substring($from), $Words, 'IgnoreCase') | ForEach-Object { , @(($from + $_.Index), $_.Length) })
}

# ファイルのプロパティのうち、個人名・会社名が残りやすいもの（要素名 → 表示の名前）
$propertyLabels = [ordered]@{ 'creator' = '作成者'; 'lastModifiedBy' = '最終更新者'; 'Company' = '会社名'; 'Manager' = '管理者' }

function Test-AllowedName {
    param([string] $Value)
    return ($AllowedNames -and $Value -match $AllowedNames)
}

# ---------------------------------------------------------------- シートの読み取り


function Read-SheetFacts {
    #     シートの XML を 1 回だけ先頭から読み、チェックに必要な情報を集める。
    #     表示（sheetView / pane / selection）、非表示の行・列、エラー値のセル、ハイパーリンクと HYPERLINK の数式
    #     印刷の設定（pageSetup / pageMargins / headerFooter / 列の幅）と、値のあるセルの範囲・印刷範囲の外のセル
    param($Package, [string] $PartName, $PrintAreas)

    $facts = [pscustomobject]@{
        HasView = $false; TabSelected = $false; Zoom = 100; ZoomToFit = $false; TopLeft = 'A1'; ViewMode = 'normal'
        Pane = $null; Selections = New-Object System.Collections.Generic.List[object]
        HiddenRows = 0; HiddenCols = 0
        Errors = New-Object System.Collections.Generic.List[object]
        Links = New-Object System.Collections.Generic.List[object]
        LinkFormulas = New-Object System.Collections.Generic.List[object]
        PageSetup = @{}; FitToPage = $false; MarginLeft = 0.7; MarginRight = 0.7
        HeaderFooter = @{}; HasColBreaks = $false
        Cols = New-Object System.Collections.Generic.List[object]; DefaultColWidth = 0.0; BaseColWidth = 8
        ValueCells = 0; MaxValueCol = 0; Outside = 0; OutsideRefs = New-Object System.Collections.Generic.List[string]
    }

    $reader = New-PartXmlReader -Package $Package -PartName $PartName
    if ($null -eq $reader) { return $facts }
    try {
        $inFirstView = $false
        $viewDone = $false
        $errorCell = $null
        $cellRef = $null
        $counted = $false
        $advance = $true
        $element = [System.Xml.XmlNodeType]::Element
        $endElement = [System.Xml.XmlNodeType]::EndElement
        $digits = '0123456789'.ToCharArray()
        $columnNumbers = [System.Collections.Hashtable]::new([System.StringComparer]::Ordinal)   # 列の文字 → 列番号
        $hasAreas = $PrintAreas -and $PrintAreas.Count -gt 0
        $wantLinks = $checkSet['Link']
        while ($true) {
            if ($advance -and -not $reader.Read()) { break }
            $advance = $true
            $type = $reader.NodeType
            if ($type -eq $endElement) {
                if ($inFirstView -and $reader.LocalName -eq 'sheetView') { $inFirstView = $false; $viewDone = $true }
                continue
            }
            if ($type -ne $element) { continue }
            $name = $reader.LocalName

            # セルの数だけ回るので、よく出る要素は switch に入る前に済ませる
            if ($name -ceq 'c') {
                $errorCell = $null
                $cellRef = $null
                $counted = $false
                if (-not $reader.IsEmptyElement) {
                    $cellRef = $reader.GetAttribute('r')
                    if ($reader.GetAttribute('t') -eq 'e') { $errorCell = $cellRef }
                }
                continue
            }
            if ($name -ceq 'v' -or $name -ceq 'is') {
                if ($cellRef -and -not $counted) {
                    $counted = $true
                    $letters = $cellRef.TrimEnd($digits)
                    $col = $columnNumbers[$letters]
                    if ($null -eq $col) {
                        $col = 0
                        if ($letters -cmatch '^[A-Z]+$') { $col = Get-ColumnIndex $letters }
                        $columnNumbers[$letters] = $col
                    }
                    if ($col -gt 0 -and $letters.Length -lt $cellRef.Length) {
                        $facts.ValueCells++
                        if ($col -gt $facts.MaxValueCol) { $facts.MaxValueCol = $col }
                        if ($hasAreas -and -not (Test-InPrintArea $PrintAreas ([int]$cellRef.Substring($letters.Length)) $col)) {
                            $facts.Outside++
                            if ($facts.OutsideRefs.Count -lt 5) { $facts.OutsideRefs.Add($cellRef) }
                        }
                    }
                }
                if ($errorCell -and $name -ceq 'v') {
                    $facts.Errors.Add([pscustomobject]@{ Cell = $errorCell; Value = $reader.ReadElementContentAsString() })
                    $errorCell = $null
                    $advance = $false
                }
                continue
            }
            if ($name -ceq 'row') {
                if (@('1', 'true') -contains $reader.GetAttribute('hidden')) { $facts.HiddenRows++ }
                continue
            }
            if ($name -ceq 'f') {
                if ($wantLinks) {
                    $formula = $reader.ReadElementContentAsString()
                    $advance = $false
                    if ($formula.IndexOf('HYPERLINK(', [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { $facts.LinkFormulas.Add([pscustomobject]@{ Ref = $cellRef; Formula = $formula }) }
                }
                continue
            }
            if ($name -ceq 't' -or $name -ceq 'r') { continue }

            switch ($name) {
                'sheetView' {
                    # ブックの表示（workbookViewId）が複数あっても、最初のものだけを見る
                    if (-not $viewDone -and -not $facts.HasView) {
                        $facts.HasView = $true
                        $facts.TabSelected = @('1', 'true') -contains $reader.GetAttribute('tabSelected')
                        $z = $reader.GetAttribute('zoomScale')
                        if ($z) { $facts.Zoom = [int]$z }
                        # グラフシートの「ウィンドウに合わせる」（zoomToFit）は、倍率が保存したときの画面の大きさで決まる
                        $facts.ZoomToFit = @('1', 'true') -contains $reader.GetAttribute('zoomToFit')
                        $t = $reader.GetAttribute('topLeftCell')
                        if ($t) { $facts.TopLeft = $t.ToUpperInvariant() }
                        $v = $reader.GetAttribute('view')
                        if ($v) { $facts.ViewMode = $v }
                        $inFirstView = -not $reader.IsEmptyElement
                        if (-not $inFirstView) { $viewDone = $true }
                    }
                }
                'pane' {
                    if ($inFirstView) {
                        $facts.Pane = [pscustomobject]@{
                            XSplit = [double]('0' + $reader.GetAttribute('xSplit'))
                            YSplit = [double]('0' + $reader.GetAttribute('ySplit'))
                            TopLeft = ([string]$reader.GetAttribute('topLeftCell')).ToUpperInvariant()
                            ActivePane = [string]$reader.GetAttribute('activePane')
                            State = [string]$reader.GetAttribute('state')
                        }
                    }
                }
                'selection' {
                    if ($inFirstView) {
                        $ac = $reader.GetAttribute('activeCell')
                        if (-not $ac) { $ac = 'A1' }
                        $facts.Selections.Add([pscustomobject]@{ Pane = [string]$reader.GetAttribute('pane'); ActiveCell = $ac.ToUpperInvariant(); Sqref = ([string]$reader.GetAttribute('sqref')).ToUpperInvariant() })
                    }
                }
                'col' {
                    if (@('1', 'true') -contains $reader.GetAttribute('hidden')) {
                        $facts.HiddenCols += [int]$reader.GetAttribute('max') - [int]$reader.GetAttribute('min') + 1
                    }
                    $w = 0.0
                    [void][double]::TryParse([string]$reader.GetAttribute('width'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$w)
                    $facts.Cols.Add([pscustomobject]@{ Min = [int]$reader.GetAttribute('min'); Max = [int]$reader.GetAttribute('max'); Width = $w; Hidden = (@('1', 'true') -contains $reader.GetAttribute('hidden')) })
                }
                'sheetFormatPr' {
                    $w = 0.0
                    if ([double]::TryParse([string]$reader.GetAttribute('defaultColWidth'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$w)) { $facts.DefaultColWidth = $w }
                    $b = $reader.GetAttribute('baseColWidth')
                    if ($b) { $facts.BaseColWidth = [int]$b }
                }
                'pageSetUpPr' { $facts.FitToPage = @('1', 'true') -contains $reader.GetAttribute('fitToPage') }
                'pageMargins' {
                    $l = 0.0; $r = 0.0
                    if ([double]::TryParse([string]$reader.GetAttribute('left'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$l)) { $facts.MarginLeft = $l }
                    if ([double]::TryParse([string]$reader.GetAttribute('right'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$r)) { $facts.MarginRight = $r }
                }
                'pageSetup' {
                    foreach ($a in @('orientation', 'paperSize', 'scale', 'fitToWidth', 'fitToHeight')) { $facts.PageSetup[$a] = $reader.GetAttribute($a) }
                }
                { @('oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter') -contains $_ } {
                    $facts.HeaderFooter[$reader.LocalName] = $reader.ReadElementContentAsString()
                    $advance = $false
                }
                'colBreaks' { $facts.HasColBreaks = $true }
                'hyperlink' {
                    $facts.Links.Add([pscustomobject]@{
                        Ref = $reader.GetAttribute('ref')
                        RelId = $reader.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
                        Location = $reader.GetAttribute('location')
                    })
                }
            }
        }
    }
    finally { $reader.Dispose() }
    return $facts
}

function Test-InPrintArea {
    param($PrintAreas, [int] $Row, [int] $Col)
    foreach ($a in $PrintAreas) { if ($Row -ge $a.R0 -and $Row -le $a.R1 -and $Col -ge $a.C0 -and $Col -le $a.C1) { return $true } }
    return $false
}

function Test-PrintSetup {
    #     印刷の設定をチェックする（表示されているワークシートで、値のあるセルがあるものだけ）
    param($Sheets, [int] $Mdw)

    $printable = @($Sheets | Where-Object { $_.Facts -and $_.State -eq 'visible' -and $_.IsWorksheet -and $_.Facts.ValueCells -gt 0 })
    foreach ($s in $printable) {
        $f = $s.Facts
        # 印刷範囲の外に残ったデータ
        if ($s.PrintAreas.Count -gt 0 -and $f.Outside -gt 0) {
            $more = ''
            if ($f.Outside -gt $f.OutsideRefs.Count) { $more = ' など' }
            Add-Issue '警告' '印刷' '印刷範囲の外' ("印刷範囲の外に値のあるセルが {0} 個あります（{1}{2}）。印刷されません" -f $f.Outside, ($f.OutsideRefs -join '、'), $more) -Sheet $s.Name -Cell $f.OutsideRefs[0]
        }

        # 横が 1 ページに収まるか（「次のページ数に合わせて印刷」や改ページを設定していれば意図どおりとみなす）
        if (-not $f.FitToPage -and -not $f.HasColBreaks) {
            $c0 = 1; $c1 = $f.MaxValueCol
            if ($s.PrintAreas.Count -gt 0) {
                $c0 = ($s.PrintAreas | Measure-Object C0 -Minimum).Minimum
                # 行全体の印刷範囲（$1:$40）は、値のある最後の列までが印刷される
                $c1 = (@($s.PrintAreas | ForEach-Object { if ($_.C1 -ge 16384) { $f.MaxValueCol } else { $_.C1 } }) | Measure-Object -Maximum).Maximum
            }
            $default = $f.DefaultColWidth
            if ($default -le 0) { $default = $f.BaseColWidth + 0.71 }
            $px = 0.0
            for ($c = $c0; $c -le $c1; $c++) {
                $w = $default
                foreach ($col in $f.Cols) { if ($c -ge $col.Min -and $c -le $col.Max) { $w = $col.Width; if ($col.Hidden) { $w = 0 }; break } }
                $px += $w * $Mdw
            }
            $scale = 100
            if ($f.PageSetup['scale']) { $scale = [int]$f.PageSetup['scale'] }
            $paperNo = 1
            if ($f.PageSetup['paperSize']) { $paperNo = [int]$f.PageSetup['paperSize'] }
            $paper = $paperSizes[$paperNo]
            if ($paper) {
                $paperWidth = $paper[1]
                if ($f.PageSetup['orientation'] -eq 'landscape') { $paperWidth = $paper[2] }
                $printableInch = $paperWidth - $f.MarginLeft - $f.MarginRight
                $contentInch = $px * 0.75 / 72 * $scale / 100
                # 列の幅の見積もりには誤差があるので、1 割はみ出すまでは 1 ページとみなす
                if ($printableInch -gt 0 -and $contentInch -gt $printableInch * 1.1) {
                    $pages = [math]::Ceiling($contentInch / $printableInch)
                    $orient = '縦'
                    if ($f.PageSetup['orientation'] -eq 'landscape') { $orient = '横' }
                    Add-Issue '警告' '印刷' '横のはみ出し' ("印刷すると横が約 {0} ページに分かれます（{1}・{2}向き・{3}%）。「ページ設定」の「次のページ数に合わせて印刷」で横 1 ページにしてください" -f $pages, $paper[0], $orient, $scale) -Sheet $s.Name
                }
            }
        }

        # ヘッダー／フッター
        $hf = (@($f.HeaderFooter.Values) -join "`n")
        # 文字の & は && と書くので、&&Z（文字の「&Z」）はファイルの場所ではない（-Fix の Repair-HeaderFooterPath と同じ見方）
        if ($hf -match '(?<!&)(?:&&)*&[Zz]') { Add-Issue '警告' '情報漏れ' 'ヘッダー／フッター' 'ヘッダー／フッターにファイルの場所（&Z）が印刷されます' -Sheet $s.Name }
        if ($checkSet['Word'] -and $Words) {
            $plain = [regex]::Replace($hf, '&(?:"[^"]*"|\d+|[A-Za-z&])', ' ')
            $m = [regex]::Match($plain, $Words, 'IgnoreCase')
            if ($m.Success) { Add-Issue '警告' '消し忘れ' '残っている文言' ("ヘッダー／フッターに「{0}」が残っています" -f $m.Value) -Sheet $s.Name }
        }
        if ($RequirePageNumber -and $hf -notmatch '&[Pp]') { Add-Issue '警告' '印刷' 'ページ番号' 'ヘッダー／フッターにページ番号がありません' -Sheet $s.Name }
        if ($HeaderFooterText -and $hf -notmatch $HeaderFooterText) { Add-Issue '警告' '印刷' 'ヘッダー／フッター' ("ヘッダー／フッターに「{0}」がありません" -f $HeaderFooterText) -Sheet $s.Name }
    }

    # 用紙のサイズ・向きがシートごとにばらばら
    if ($printable.Count -gt 1) {
        foreach ($kind in @(@('paperSize', '用紙サイズ'), @('orientation', '用紙の向き'))) {
            $groups = [ordered]@{}
            foreach ($s in $printable) {
                $v = $s.Facts.PageSetup[$kind[0]]
                if ($kind[0] -eq 'paperSize') {
                    if (-not $v) { $v = '1' }
                    $name = $paperSizes[[int]$v]
                    if ($name) { $v = $name[0] } else { $v = "番号 $v" }
                }
                elseif ($v -eq 'landscape') { $v = '横' } else { $v = '縦' }
                if (-not $groups.Contains($v)) { $groups[$v] = New-Object System.Collections.Generic.List[string] }
                $groups[$v].Add($s.Name)
            }
            if ($groups.Count -gt 1) {
                $parts = @($groups.Keys | ForEach-Object { '{0}: {1}' -f $_, ($groups[$_] -join '、') })
                Add-Issue '情報' '印刷' $kind[1] ("{0}がシートによって違います（{1}）" -f $kind[1], ($parts -join ' / '))
            }
        }
    }
}

# ---------------------------------------------------------------- 画像（スクリーンショット）の見た目


function Test-Pictures {
    #     表示されているワークシートの画像（スクリーンショット）の縦横比・拡大・印刷範囲からのはみ出しと、
    #     シートによる縮尺の違いを確かめる
    param($Package, $Sheets, [int] $Mdw)
    $images = @{}
    $scales = New-Object System.Collections.Generic.List[object]
    foreach ($s in $Sheets) {
        if ($null -eq $s.Rel -or -not $s.IsWorksheet -or $s.State -ne 'visible') { continue }
        $items = Read-SheetDrawingItems $Package $s.Rel.Target $images
        # 非表示の画像と、非表示のグループの中の画像は印刷されないので見ない
        $hiddenGroups = @($items | Where-Object { $_.Hidden -and $_.Kind -eq 'grpSp' } | ForEach-Object { $_.Path + '/' })
        $pictures = @($items | Where-Object { $it = $_; $it.Kind -eq 'pic' -and -not $it.Hidden -and @($hiddenGroups | Where-Object { $it.Path.StartsWith($_) }).Count -eq 0 })
        if ($pictures.Count -eq 0) { continue }
        $geometry = $null
        if ($s.PrintAreas.Count -gt 0) {
            $doc = Read-PartXml -Package $Package -PartName $s.Rel.Target
            if ($doc) { $geometry = Get-SheetGeometry $doc $Mdw; Set-DrawingBounds $pictures $geometry }
        }
        foreach ($p in $pictures) {
            $label = '画像「{0}」' -f $p.Name
            # 元の画像の大きさ（トリミングした分を除く）と、貼った大きさ（ピクセル）
            $srcW = [double]$p.Width; $srcH = [double]$p.Height
            if ($p.Crop) { $srcW *= 1 - $p.Crop.L - $p.Crop.R; $srcH *= 1 - $p.Crop.T - $p.Crop.B }
            if ($srcW -ge 1 -and $srcH -ge 1 -and $p.Size) {
                $w = $p.Size.W / 9525; $h = $p.Size.H / 9525
                $ratio = ($w / $h) / ($srcW / $srcH)
                if ([math]::Abs($ratio - 1) -gt 0.03) {
                    if ($ratio -gt 1) { $how = '横に {0:0}% 伸びています' -f (($ratio - 1) * 100) } else { $how = '縦に {0:0}% 伸びています' -f ((1 / $ratio - 1) * 100) }
                    Add-Issue '警告' '画像' '縦横比' ('{0}の縦横比が、元の画像と違います（{1}）。縦横比を元に戻してください' -f $label, $how) -Sheet $s.Name -Cell $p.Cell
                }
                $scale = [math]::Max($w / $srcW, $h / $srcH)
                if ($scale -ge 1.5) {
                    Add-Issue '警告' '画像' '拡大' ('{0}を元の大きさの {1:0}% に拡大して貼っています。印刷・PDF で文字が粗くなるので、元の大きさ（100%）以下にしてください' -f $label, ($scale * 100)) -Sheet $s.Name -Cell $p.Cell
                }
                # 小さい画像（ロゴ・アイコンなど）は、スクリーンショットの縮尺の比べ方から外す
                if ($srcW -ge 200 -and $srcH -ge 150) { $scales.Add([pscustomobject]@{ Sheet = $s.Name; Scale = $w / $srcW }) }
            }
            if ($geometry) { Test-PictureInPrintArea $p $s $geometry $label }
        }
    }
    # 縮尺がシートによって違う（5% 刻みでまとめ、いちばん大きいものと小さいものが 15% より離れているとき）
    if ($scales.Count -ge 2) {
        $max = ($scales | Measure-Object Scale -Maximum).Maximum
        $min = ($scales | Measure-Object Scale -Minimum).Minimum
        if ($min -gt 0 -and $max / $min -gt 1.15) {
            $parts = @($scales | Group-Object { [int]([math]::Round($_.Scale * 20) * 5) } | Sort-Object { [int]$_.Name } -Descending | ForEach-Object {
                    '{0}%: {1}' -f $_.Name, (@($_.Group | ForEach-Object { $_.Sheet } | Select-Object -Unique) -join '・') })
            Add-Issue '情報' '画像' '縮尺' ('スクリーンショットの縮尺がシートによって違います（{0}）。並べたときに文字の大きさがそろいません（撮った画面の拡大率が違うときは、そのままでかまいません）' -f ($parts -join ' / '))
        }
    }
}

function Test-PictureInPrintArea {
    #     画像が印刷範囲（どれか 1 つ）に収まっているか。セルに合わせて置いた画像はセルの番地で、それ以外は位置（ピクセル）で比べる
    param($Picture, $Sheet, $Geometry, [string] $Label)
    $a = $Picture.Anchor
    $cellBased = -not $Picture.Group -and $a.PSObject.Properties['R2']
    $b = $Picture.Bounds
    $overlap = $false
    foreach ($area in $Sheet.PrintAreas) {
        if ($cellBased) {
            $inside = $a.C1 -ge $area.C0 -and $a.R1 -ge $area.R0 -and
                ($a.C2 -le $area.C1 -or ($a.C2 -eq $area.C1 + 1 -and $a.EX -eq 0)) -and ($a.R2 -le $area.R1 -or ($a.R2 -eq $area.R1 + 1 -and $a.EY -eq 0))
        }
        $p0 = Get-SheetPoint $Geometry $area.C0 $area.R0
        $p1 = Get-SheetPoint $Geometry ($area.C1 + 1) ($area.R1 + 1)
        if (-not $cellBased) {
            # 列の幅は目安なので、少しのはみ出しは収まっているとみなす
            $tol = 4
            $inside = $b.X -ge $p0[0] - $tol -and $b.Y -ge $p0[1] - $tol -and $b.X + $b.W -le $p1[0] + $tol -and $b.Y + $b.H -le $p1[1] + $tol
        }
        if ($inside) { return }
        if ($b.X -lt $p1[0] -and $b.X + $b.W -gt $p0[0] -and $b.Y -lt $p1[1] -and $b.Y + $b.H -gt $p0[1]) { $overlap = $true }
    }
    # 列全体・行全体の印刷範囲は、Excel と同じ A:H・1:40 の形で示す
    $range = @($Sheet.PrintAreas | ForEach-Object { ConvertTo-PrintAreaText $_ }) -join '、'
    if ($overlap) { $detail = '{0}の一部が、印刷範囲（{1}）からはみ出しています。はみ出した部分は印刷されません' -f $Label, $range }
    else { $detail = '{0}が印刷範囲（{1}）の外にあり、印刷されません' -f $Label, $range }
    Add-Issue '警告' '画像' '印刷範囲の外' $detail -Sheet $Sheet.Name -Cell $Picture.Cell
}

function ConvertTo-VersionText {
    #     版数の文字（「第1.1版」「Ver.1.10」「v1.1」など）を比較用の「1.1」の形にする（無ければ $null）
    param([string] $Text)
    if (-not $Text) { return $null }
    $t = $Text.Normalize([System.Text.NormalizationForm]::FormKC)
    $m = [regex]::Match($t, '(\d+(?:\.\d+)*)')
    if (-not $m.Success) { return $null }
    return (@($m.Groups[1].Value.Split('.') | ForEach-Object { [string][int64]$_ }) -join '.')
}

function ConvertTo-DateText {
    #     日付の文字（2026/10/1・2026-10-01・2026年10月1日・令和8年10月1日・R8.10.1 など。ExcelTools.psm1 の ConvertTo-DateValue で読む）を
    #     「2026/10/01」の形にする（無ければ $null）。年の無い日付（10/1）は、AsOf（ファイルの更新日時）の前後半年に入る年にする
    param([string] $Text, [datetime] $AsOf)
    $d = ConvertTo-DateValue $Text $AsOf
    if ($null -eq $d) { return $null }
    return $d.ToString('yyyy/MM/dd', [System.Globalization.CultureInfo]::InvariantCulture)
}

function Compare-VersionText {
    #     版数どうしを数として比べる（-1 / 0 / 1）
    param([string] $A, [string] $B)
    $x = @($A.Split('.') | ForEach-Object { [int64]$_ }); $y = @($B.Split('.') | ForEach-Object { [int64]$_ })
    for ($i = 0; $i -lt [math]::Max($x.Count, $y.Count); $i++) {
        $p = 0; $q = 0
        if ($i -lt $x.Count) { $p = $x[$i] }
        if ($i -lt $y.Count) { $q = $y[$i] }
        if ($p -lt $q) { return -1 }
        if ($p -gt $q) { return 1 }
    }
    return 0
}

function Test-VersionConsistency {
    #     表紙の版数・更新日と、改訂履歴の最後の行と、ファイル名の版数が合っているかをチェックする
    param([string] $FilePath, $Sheets, [string] $FileName)

    $visible = @($Sheets | Where-Object { $_.State -eq 'visible' -and $_.IsWorksheet })
    $cover = @($visible | Where-Object { $_.Name -match '^\s*表紙\s*$' })[0]
    if (-not $cover) { $cover = $visible[0] }
    $hist = @($Sheets | Where-Object { $_.IsWorksheet -and $_.Name -match $HistorySheet })[0]
    $names = @(@($cover, $hist) | Where-Object { $_ } | ForEach-Object { [regex]::Escape($_.Name) } | Select-Object -Unique)
    if ($names.Count -eq 0) { return }

    # 表紙と改訂履歴のセルの値（日付は yyyy/m/d の文字）を Search-Excel で読む
    $cells = @{}
    $hits = @(& $searchScript -Pattern '\S' -Path ([System.Management.Automation.WildcardPattern]::Escape($FilePath)) -Target Value -NoExcel `
        -SheetNamePattern ('^(?:{0})$' -f ($names -join '|')) -WarningAction SilentlyContinue 6>$null)
    foreach ($h in $hits) {
        $m = [regex]::Match($h.Cell, '^([A-Z]+)(\d+)$')
        if (-not $cells.ContainsKey($h.Sheet)) { $cells[$h.Sheet] = @{} }
        $row = [int]$m.Groups[2].Value
        if (-not $cells[$h.Sheet].ContainsKey($row)) { $cells[$h.Sheet][$row] = New-Object System.Collections.Generic.List[object] }
        $cells[$h.Sheet][$row].Add([pscustomobject]@{ Col = (Get-ColumnIndex $m.Groups[1].Value); Cell = $h.Cell; Text = $h.Text.Trim() })
    }
    $norm = { param($t) $t.Normalize([System.Text.NormalizationForm]::FormKC) -replace '\s', '' }
    $asOf = [System.IO.File]::GetLastWriteTime($FilePath)
    $versionLabel = '^(版数|版|改訂版数|バージョン|Version|Ver\.?|Rev\.?|改版番号)$'
    $dateLabel = '^(最終更新日|更新日|改訂日|改版日|最終改訂日)$'

    # ---- 表紙: 見出し（「版数」など）の右の値、または「第1.1版」「Ver.1.1」の形の文字
    $coverVersion = $null; $coverVersionCell = $null; $coverDate = $null; $coverDateCell = $null
    if ($cover -and $cells.ContainsKey($cover.Name)) {
        foreach ($row in ($cells[$cover.Name].Keys | Sort-Object)) {
            $list = @($cells[$cover.Name][$row] | Sort-Object Col)
            for ($i = 0; $i -lt $list.Count; $i++) {
                $label = & $norm $list[$i].Text
                if (-not $coverVersion -and $label -match $versionLabel -and $i + 1 -lt $list.Count) {
                    $coverVersion = ConvertTo-VersionText $list[$i + 1].Text; $coverVersionCell = $list[$i + 1].Cell
                }
                elseif (-not $coverDate -and $label -match $dateLabel -and $i + 1 -lt $list.Count) {
                    $coverDate = ConvertTo-DateText $list[$i + 1].Text $asOf; $coverDateCell = $list[$i + 1].Cell
                }
                elseif (-not $coverVersion -and $label -match '^(第\d+(\.\d+)*版|(Ver|Version|Rev)\.?\d+(\.\d+)*)$') {
                    $coverVersion = ConvertTo-VersionText $label; $coverVersionCell = $list[$i].Cell
                }
            }
        }
    }

    # ---- 改訂履歴: 「版数」と「改訂日」などの見出しがある行の下で、版数のある最後の行。
    #      シートの上部（帳票のヘッダ）にも「版数」「更新日」が並ぶことがあるので、下に版数の行がいちばん多い見出しの行を使う
    $histVersion = $null; $histDate = $null
    if ($hist -and $cells.ContainsKey($hist.Name)) {
        $rows = @($cells[$hist.Name].Keys | Sort-Object)
        $best = $null
        foreach ($row in $rows) {
            $vCol = 0; $dCol = 0
            foreach ($c in $cells[$hist.Name][$row]) {
                $label = & $norm $c.Text
                if ($label -match $versionLabel) { $vCol = $c.Col }
                elseif ($label -match '^(日付|改訂日|改版日|更新日|年月日|変更日)$') { $dCol = $c.Col }
            }
            if (-not $vCol -or -not $dCol) { continue }
            $entries = New-Object System.Collections.Generic.List[object]
            foreach ($r in @($rows | Where-Object { $_ -gt $row })) {
                $vc = @($cells[$hist.Name][$r] | Where-Object { $_.Col -eq $vCol })[0]
                if (-not $vc) { continue }
                $v = ConvertTo-VersionText $vc.Text
                if (-not $v) { continue }
                $dc = @($cells[$hist.Name][$r] | Where-Object { $_.Col -eq $dCol })[0]
                $d = $null
                if ($dc) { $d = ConvertTo-DateText $dc.Text $asOf }
                $entries.Add([pscustomobject]@{ Version = $v; Text = $vc.Text; Cell = $vc.Cell; Date = $d })
            }
            if (-not $best -or $entries.Count -gt $best.Count) { $best = $entries }
        }
        if ($best -and $best.Count -gt 0) {
            # 版数の逆戻り（変更点ごとに 1 行ずつ書くと、同じ版数の行が続くことがある）
            for ($i = 1; $i -lt $best.Count; $i++) {
                if ((Compare-VersionText $best[$i].Version $best[$i - 1].Version) -lt 0) {
                    Add-Issue '警告' '版数' '改訂履歴の版数' ("改訂履歴の版数（{0}）が前の行（{1}）より小さくなっています" -f $best[$i].Text, $best[$i - 1].Text) -Sheet $hist.Name -Cell $best[$i].Cell
                }
            }
            $histVersion = $best[$best.Count - 1].Version
            $histDate = $best[$best.Count - 1].Date
        }
    }

    # ---- 突き合わせ
    if ($coverVersion -and $histVersion -and (Compare-VersionText $coverVersion $histVersion) -ne 0) {
        Add-Issue '警告' '版数' '表紙の版数' ("表紙の版数（{0}）と、改訂履歴の最後の版数（{1}）が違います" -f $coverVersion, $histVersion) -Sheet $cover.Name -Cell $coverVersionCell
    }
    if ($coverDate -and $histDate -and $coverDate -ne $histDate) {
        Add-Issue '警告' '版数' '表紙の更新日' ("表紙の更新日（{0}）と、改訂履歴の最後の改訂日（{1}）が違います" -f $coverDate, $histDate) -Sheet $cover.Name -Cell $coverDateCell
    }
    $latest = $histVersion
    if (-not $latest) { $latest = $coverVersion }
    # ファイル名の版数（_v1.0・第1.0版 など。「第2期」「第3章」は版数にしない）。版数が 2 つあれば後ろのもの
    $fms = [regex]::Matches([System.IO.Path]::GetFileNameWithoutExtension($FileName).Normalize([System.Text.NormalizationForm]::FormKC), '(?i)(?<![a-z])v(?:er)?\.?\s*(\d+(?:\.\d+)*)|第\s*(\d+(?:\.\d+)*)\s*版')
    if ($latest -and $fms.Count -gt 0) {
        $fm = $fms[$fms.Count - 1]
        $g = $fm.Groups[1]
        if (-not $g.Success) { $g = $fm.Groups[2] }
        $fileVersion = ConvertTo-VersionText $g.Value
        if ((Compare-VersionText $fileVersion $latest) -ne 0) {
            $where = '改訂履歴の最後の版数'
            if (-not $histVersion) { $where = '表紙の版数' }
            Add-Issue '警告' '版数' 'ファイル名の版数' ("ファイル名の版数（{0}）と、{1}（{2}）が違います" -f $fileVersion, $where, $latest)
        }
    }
}

function Get-FrozenView {
    #     見出しを固定（ウィンドウ枠の固定）しているシートの、固定した部分の左上（Origin。列番号 Col・行番号 Row）と、
    #     スクロール領域の左上（Home。Ctrl+Home で移動するセル）。固定していなければ $null。
    #     固定した部分は sheetView の topLeftCell（スクロールした状態で固定すると A1 でない）から xSplit 列・ySplit 行。
    #     固定していない向き（行だけを固定したときの列など）の topLeftCell はスクロールの位置なので、A 列・1 行目からとする
    param($Facts)
    $pane = $Facts.Pane
    if (-not $pane -or ($pane.State -ne 'frozen' -and $pane.State -ne 'frozenSplit')) { return $null }
    $x = [int]$pane.XSplit; $y = [int]$pane.YSplit
    $col = 1; $row = 1
    $m = [regex]::Match($Facts.TopLeft, '^([A-Z]{1,3})(\d{1,7})$')
    if ($m.Success -and $x -gt 0) { $col = Get-ColumnIndex $m.Groups[1].Value }
    if ($m.Success -and $y -gt 0) { $row = [int]$m.Groups[2].Value }
    # スクロール領域の左上がシートの外になるとき（壊れたファイル）は、Reset-ExcelView.ps1 と同じく A1 から固定したものとする
    if ($col + $x -gt 16384 -or $row + $y -gt 1048576) { $col = 1; $row = 1 }
    return [pscustomobject]@{
        Col = $col; Row = $row; XSplit = $x; YSplit = $y
        Origin = (ConvertTo-ColumnName $col) + $row
        Home = (ConvertTo-ColumnName ($col + $x)) + ($row + $y)
    }
}

# ---------------------------------------------------------------- 1 ファイルのチェック


function Test-Workbook {
    param([string] $FilePath)

    $pkg = Open-ZipPackage -FilePath $FilePath
    try {
        $wbPart = 'xl/workbook.xml'
        foreach ($rel in (Get-PartRelationships -Package $pkg -PartName '')) {
            if ($rel.Kind -eq 'officeDocument') { $wbPart = $rel.Target; break }
        }
        $wbDoc = Read-PartXml -Package $pkg -PartName $wbPart
        if ($null -eq $wbDoc) { throw 'Excel ブックではありません（workbook.xml が見つかりません）' }

        $wbRels = Get-PartRelationships -Package $pkg -PartName $wbPart
        $relById = @{}
        foreach ($rel in $wbRels) { $relById[$rel.Id] = $rel }

        # 印刷範囲（シートの番号 → 範囲）
        $printAreas = @{}
        foreach ($dn in $wbDoc.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']")) {
            if ($dn.GetAttribute('name') -ne '_xlnm.Print_Area' -or -not $dn.GetAttribute('localSheetId')) { continue }
            $printAreas[[int]$dn.GetAttribute('localSheetId')] = Get-PrintAreas $dn.InnerText
        }
        $sheets = New-Object System.Collections.Generic.List[object]
        $index = 0
        foreach ($s in $wbDoc.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
            $rel = $relById[(Get-RelationshipIdAttribute $s)]
            $state = $s.GetAttribute('state')
            if (-not $state) { $state = 'visible' }
            $areas = $printAreas[$index]
            if (-not $areas) { $areas = New-Object System.Collections.Generic.List[object] }
            # マクロシート（Excel 4.0 マクロ）のリレーションの種類は xlMacrosheet・xlIntlMacrosheet
            $isWorksheet = $rel -and ($rel.Kind -eq 'worksheet' -or $rel.Kind -match 'macrosheet')
            $sheets.Add([pscustomobject]@{ Name = $s.GetAttribute('name'); State = $state; Rel = $rel; Facts = $null; PrintAreas = $areas; IsWorksheet = $isWorksheet })
            $index++
        }

        # ---- 非表示シート
        if ($checkSet['Hidden']) {
            foreach ($s in $sheets) {
                if ($s.State -eq 'hidden') { Add-Issue '警告' '消し忘れ' '非表示シート' "非表示のシート「$($s.Name)」があります" -Sheet $s.Name }
                elseif ($s.State -eq 'veryHidden') { Add-Issue '警告' '消し忘れ' '非表示シート' "VBA でしか再表示できない非表示のシート「$($s.Name)」があります（veryHidden）" -Sheet $s.Name }
            }
        }

        $linkBook = $null
        if ($checkSet['Link']) { $linkBook = [pscustomobject]@{ Path = $FilePath; Dir = (Get-LinkBase $pkg $FilePath); Places = (Get-BookPlaces $pkg $wbDoc) } }

        # ---- シートごとに読む
        $strike = @{}
        if ($checkSet['Comment']) { $strike = Get-StrikeCells $FilePath -Package $pkg }
        $needFacts = $checkSet['View'] -or $checkSet['Hidden'] -or $checkSet['Error'] -or $checkSet['Link'] -or $checkSet['Print']
        foreach ($s in $sheets) {
            if ($null -eq $s.Rel) { continue }
            $sheetRels = Get-PartRelationships -Package $pkg -PartName $s.Rel.Target
            if ($needFacts) { $s.Facts = Read-SheetFacts -Package $pkg -PartName $s.Rel.Target -PrintAreas $s.PrintAreas }
            $f = $s.Facts
            $isWorksheet = $s.IsWorksheet
            $frozen = $null
            if ($f -and $isWorksheet) { $frozen = Get-FrozenView $f }

            if ($checkSet['Hidden'] -and $f -and $s.State -eq 'visible') {
                if ($f.HiddenRows -gt 0) { Add-Issue '情報' '消し忘れ' '非表示の行・列' "非表示の行が $($f.HiddenRows) 行あります" -Sheet $s.Name }
                if ($f.HiddenCols -gt 0) { Add-Issue '情報' '消し忘れ' '非表示の行・列' "非表示の列が $($f.HiddenCols) 列あります" -Sheet $s.Name }
                # スクロールした状態でウィンドウ枠を固定すると、固定した行・列より上・左の行・列は、固定を解除しないと表示されない
                $span = { param($From, $To, $Unit) if ($From -eq $To) { '{0} {1}' -f $From, $Unit } else { '{0}〜{1} {2}' -f $From, $To, $Unit } }
                if ($frozen -and $frozen.Row -gt 1) {
                    Add-Issue '情報' '消し忘れ' '非表示の行・列' ('固定した行（{0}）より上の {1}は、ウィンドウ枠の固定を解除しないと表示されません' -f (& $span $frozen.Row ($frozen.Row + $frozen.YSplit - 1) '行目'), (& $span 1 ($frozen.Row - 1) '行目')) -Sheet $s.Name
                }
                if ($frozen -and $frozen.Col -gt 1) {
                    Add-Issue '情報' '消し忘れ' '非表示の行・列' ('固定した列（{0}）より左の {1}は、ウィンドウ枠の固定を解除しないと表示されません' -f (& $span (ConvertTo-ColumnName $frozen.Col) (ConvertTo-ColumnName ($frozen.Col + $frozen.XSplit - 1)) '列'), (& $span 'A' (ConvertTo-ColumnName ($frozen.Col - 1)) '列')) -Sheet $s.Name
                }
            }

            if ($checkSet['Error'] -and $f -and $f.Errors.Count -gt 0) {
                $n = 0
                foreach ($e in $f.Errors) {
                    $n++
                    if ($n -le $maxPerSheet) { Add-Issue 'エラー' '壊れ' 'エラー値' "セルがエラー値（$($e.Value)）です" -Sheet $s.Name -Cell $e.Cell }
                }
                if ($f.Errors.Count -gt $maxPerSheet) {
                    Add-Issue 'エラー' '壊れ' 'エラー値' ("ほかにもエラー値のセルが {0} 個あります" -f ($f.Errors.Count - $maxPerSheet)) -Sheet $s.Name
                }
            }

            if ($checkSet['Link'] -and $f) {
                $linkRels = @{}
                foreach ($r in @($sheetRels | Where-Object { $_.Kind -eq 'hyperlink' })) { $linkRels[$r.Id] = $r }
                foreach ($l in $f.Links) {
                    if (-not $l.RelId) { continue }
                    # 外部リンクの Target は Resolve-PartName を通さない生の値が必要なので、rels を直接読む
                    $target = Get-ExternalTarget -Package $pkg -SourcePart $s.Rel.Target -RelId $l.RelId
                    if (Test-InternalLink $target) {
                        Add-Issue '警告' '情報漏れ' 'ファイルへのリンク' ("社内のファイルやフォルダへのリンクがあります（{0}）" -f [System.Uri]::UnescapeDataString($target)) -Sheet $s.Name -Cell $l.Ref
                    }
                }
            }

            if ($checkSet['Link']) { Test-SheetLinks -Package $pkg -Sheet $s -SheetRels $sheetRels -Book $linkBook }

            if ($checkSet['Comment']) {
                # スレッド形式のコメントにも互換用のメモ（comments）が必ず付くので、メモだけを数える
                foreach ($rel in @($sheetRels | Where-Object { $_.Kind -eq 'comments' })) {
                    $doc = Read-PartXml -Package $pkg -PartName $rel.Target
                    if ($null -eq $doc) { continue }
                    foreach ($c in $doc.SelectNodes("//*[local-name()='comment']")) {
                        $text = $c.InnerText
                        if ($text.Length -gt 40) { $text = $text.Substring(0, 40) + '…' }
                        Add-Issue '警告' '消し忘れ' 'コメント' "コメント（メモ）が残っています: $text" -Sheet $s.Name -Cell $c.GetAttribute('ref')
                    }
                }
                # 取り消し線だけで消した仕様は、ほかのツールが今の仕様として読む。場所はいちばん上のセル
                if ($s.State -eq 'visible' -and $strike.ContainsKey($s.Name)) {
                    $first = @($strike[$s.Name].Keys | Sort-Object { [int]($_ -replace '^[A-Z]+', '') }, { Get-ColumnIndex $_ })[0]
                    Add-Issue '情報' '消し忘れ' '取り消し線' ("取り消し線の付いた文字が {0} セルにあります（消した仕様なら、セルや行ごと消してください。ほかのツールは、今の仕様として読みます）" -f $strike[$s.Name].Count) -Sheet $s.Name -Cell $first
                }
            }

            # ---- 表示の状態（表示されているシートだけ）
            if ($checkSet['View'] -and $f -and $f.HasView -and $s.State -eq 'visible') {
                if ($f.Zoom -ne $Zoom -and -not $f.ZoomToFit) { Add-Issue '警告' '体裁' '倍率' "倍率が $($f.Zoom)% です（$Zoom% にしてください）" -Sheet $s.Name }
                if ($f.ViewMode -ne 'normal') {
                    $modeName = @{ pageBreakPreview = '改ページプレビュー'; pageLayout = 'ページレイアウト' }[$f.ViewMode]
                    if (-not $modeName) { $modeName = $f.ViewMode }
                    Add-Issue '情報' '体裁' '表示モード' "表示が「$modeName」です" -Sheet $s.Name
                }

                if ($isWorksheet) {
                    # 選択セル: 見出しを固定しているシートは、スクロール領域の左上（Ctrl+Home で移動するセル）でもよい。
                    #           スクロールした状態で固定したシートは、A1 が固定した行・列より上・左にあって表示されないので、スクロール領域の左上だけ
                    $okCells = @('A1')
                    $expect = 'A1'
                    if ($frozen) {
                        $okCells = @($frozen.Home)
                        if ($frozen.Origin -eq 'A1') { $okCells += 'A1' } else { $expect = $frozen.Home }
                    }
                    $active = 'A1'
                    $sqref = ''
                    $activePane = ''
                    if ($f.Pane) { $activePane = $f.Pane.ActivePane }
                    $sel = @($f.Selections | Where-Object { $_.Pane -eq $activePane })
                    if ($sel.Count -eq 0) { $sel = $f.Selections.ToArray() }
                    if ($sel.Count -gt 0) { $active = $sel[0].ActiveCell; $sqref = $sel[0].Sqref }
                    # シート全体・列全体・行全体を選択したまま（A1:XFD1048576・A1:A1048576・A1:XFD1 など。結合したセルの選択は除く）
                    $whole = @($sqref.Split(' ') | Where-Object { $_ -match '^([A-Z]+1:[A-Z]+1048576|A\d+:XFD\d+)$' }).Count -gt 0
                    if ($okCells -notcontains $active) {
                        Add-Issue '警告' '体裁' '選択セル' "選択セルが $active です（$expect にしてください）" -Sheet $s.Name -Cell $active
                    }
                    elseif ($whole) {
                        Add-Issue '警告' '体裁' '選択セル' "選択範囲が $sqref です（$expect だけを選択してください）" -Sheet $s.Name -Cell $active
                    }
                    # 表示位置: 左上が A1。見出しを固定している場合は、固定した部分の左上がそのままで、スクロール領域が固定位置の直後
                    $scrolled = $f.TopLeft -ne 'A1'
                    if ($frozen) { $scrolled = $f.TopLeft -ne $frozen.Origin -or ($f.Pane.TopLeft -and $f.Pane.TopLeft -ne $frozen.Home) }
                    if ($scrolled) { Add-Issue '警告' '体裁' '表示位置' 'スクロールした状態で保存されています（左上を表示してください）' -Sheet $s.Name }
                }
            }
        }

        if ($checkSet['View']) {
            # 先頭シート: 最初の「表示されている」シートが開いた状態か
            $bv = $wbDoc.SelectSingleNode("//*[local-name()='bookViews']/*[local-name()='workbookView']")
            $activeTab = 0
            if ($null -ne $bv -and $bv.GetAttribute('activeTab')) { $activeTab = [int]$bv.GetAttribute('activeTab') }
            $firstVisible = -1
            for ($i = 0; $i -lt $sheets.Count; $i++) { if ($sheets[$i].State -eq 'visible') { $firstVisible = $i; break } }
            if ($firstVisible -ge 0 -and $activeTab -ne $firstVisible -and $activeTab -lt $sheets.Count) {
                Add-Issue '警告' '体裁' '先頭シート' ("開いたときに先頭ではないシート「{0}」が表示されます（「{1}」を表示してください）" -f $sheets[$activeTab].Name, $sheets[$firstVisible].Name) -Sheet $sheets[$activeTab].Name
            }
            # 作業グループ: 複数のシートが選択されたまま保存すると、開いた人の編集が全シートに及ぶ
            $grouped = @($sheets | Where-Object { $_.Facts -and $_.Facts.TabSelected })
            if ($grouped.Count -gt 1) {
                Add-Issue '警告' '体裁' '作業グループ' ("複数のシートが選択されたままです（作業グループ）: {0}" -f (($grouped | ForEach-Object { $_.Name }) -join '、'))
            }
        }

        $stylesPart = @($wbRels | Where-Object { $_.Kind -eq 'styles' } | ForEach-Object { $_.Target })[0]
        if ($checkSet['Print']) { Test-PrintSetup -Sheets $sheets -Mdw (Get-MaxDigitWidth $pkg $stylesPart) }
        if ($checkSet['Picture']) { Test-Pictures -Package $pkg -Sheets $sheets -Mdw (Get-MaxDigitWidth $pkg $stylesPart) }

        # ---- ブック全体
        if ($checkSet['Link']) {
            foreach ($rel in @($wbRels | Where-Object { $_.Kind -eq 'externalLink' })) {
                $target = Get-ExternalTarget -Package $pkg -SourcePart $rel.Target -Kind 'externalLinkPath'
                if (-not $target) { $target = '（参照先不明）' }
                Add-Issue '警告' '情報漏れ' '外部リンク' "他のブックを参照しています（$target）"
                Test-ExternalBook -Package $pkg -PartName $rel.Target -Dir ([System.IO.Path]::GetDirectoryName($FilePath))
            }
            foreach ($dn in $wbDoc.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']")) {
                $name = $dn.GetAttribute('name')
                if ($name -like '_xlnm.*') { continue }   # 印刷範囲などの組み込みの名前
                if ($dn.InnerText -match '#REF!') { Add-Issue 'エラー' '壊れ' '名前の定義' "名前「$name」の参照先が壊れています（#REF!）" }
                elseif ($dn.InnerText -match '\[\d+\]') { Add-Issue '警告' '情報漏れ' '名前の定義' "名前「$name」が他のブックを参照しています" }
            }
        }

        if ($checkSet['Property']) { Test-PackageProperties $pkg }

        if ($checkSet['Macro'] -and (Get-PackageEntry -Package $pkg -PartName 'xl/vbaProject.bin')) {
            Add-Issue '情報' 'マクロ' 'マクロ' 'マクロ（VBA）が含まれています'
        }
    }
    finally {
        $pkg.Zip.Dispose()
    }
    if ($checkSet['Version']) { Test-VersionConsistency -FilePath $FilePath -Sheets $sheets -FileName ([System.IO.Path]::GetFileName($FilePath)) }
}

function Test-PackageProperties {
    #     ファイルのプロパティ（docProps）に残っている個人名・会社名（Excel・Word 共通）
    param($Package)
    foreach ($part in @('docProps/core.xml', 'docProps/app.xml')) {
        $doc = Read-PartXml -Package $Package -PartName $part
        if ($null -eq $doc) { continue }
        foreach ($key in $propertyLabels.Keys) {
            $node = $doc.SelectSingleNode("//*[local-name()='$key']")
            if ($null -eq $node) { continue }
            $value = $node.InnerText.Trim()
            if (-not $value -or (Test-AllowedName $value)) { continue }
            Add-Issue '警告' '情報漏れ' 'プロパティ' ("ファイルのプロパティに{0}「{1}」が残っています" -f $propertyLabels[$key], $value)
        }
    }
}

# ---------------------------------------------------------------- Word（.docx / .docm）


function Get-WordText {
    #     段落・ラン（w:p・w:r）の文字（w:t。削除した文字 w:delText は含めない）
    param($Node, $Nsm)
    return ((@($Node.SelectNodes('.//w:t', $Nsm) | ForEach-Object { $_.InnerText })) -join '').Trim()
}

function Test-WordDocument {
    #     Word の提出前チェック: 変更履歴・コメント・隠し文字・蛍光ペン・取り消し線・残っている文言・社内のファイルへのリンク・テンプレートの場所・プロパティ・マクロ
    param([string] $FilePath)
    $ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $pkg = Open-ZipPackage $FilePath
    try {
        # 本文・ヘッダー・フッター・脚注・文末脚注
        $parts = Get-WordParts $pkg
        $nsm = New-WordNamespaceManager $parts[0].Doc
        $count = { param([string] $XPath) $n = 0; foreach ($p in $parts) { $n += $p.Doc.SelectNodes($XPath, $nsm).Count }; $n }

        if ($checkSet['Revision']) {
            $kinds = [ordered]@{ '挿入' = (& $count '//w:ins'); '削除' = (& $count '//w:del'); '移動' = (& $count '//w:moveFrom')
                '書式の変更' = (& $count '//w:rPrChange | //w:pPrChange | //w:tblPrChange | //w:trPrChange | //w:tcPrChange | //w:sectPrChange') }
            $found = @($kinds.Keys | Where-Object { $kinds[$_] -gt 0 } | ForEach-Object { '{0} {1}' -f $_, $kinds[$_] })
            if ($found.Count -gt 0) { Add-Issue '警告' '消し忘れ' '変更履歴' ("変更履歴が残っています（{0}）。すべて承諾するか元に戻してから提出してください" -f ($found -join '・')) }
            $settings = Read-PartXml -Package $pkg -PartName 'word/settings.xml'
            if ($settings -and $settings.SelectSingleNode('//*[local-name()="trackRevisions"]')) { Add-Issue '情報' '消し忘れ' '変更履歴' '変更履歴の記録がオンのまま保存されています' }
        }

        if ($checkSet['Comment']) {
            $comments = Read-PartXml -Package $pkg -PartName 'word/comments.xml'
            if ($comments) {
                $list = @($comments.SelectNodes('//*[local-name()="comment"]'))
                $n = 0
                foreach ($c in $list) {
                    $n++
                    if ($n -gt $maxPerSheet) { break }
                    $text = ((@($c.SelectNodes('.//*[local-name()="t"]') | ForEach-Object { $_.InnerText })) -join '').Trim()
                    if ($text.Length -gt 40) { $text = $text.Substring(0, 40) + '…' }
                    $author = $c.GetAttribute('author', $ns)
                    Add-Issue '警告' '消し忘れ' 'コメント' ("コメントが残っています（{0}）: {1}" -f $author, $text)
                }
                if ($list.Count -gt $maxPerSheet) { Add-Issue '警告' '消し忘れ' 'コメント' ("ほかにもコメントが {0} 件あります" -f ($list.Count - $maxPerSheet)) }
            }
            # 蛍光ペン（レビューの印のまま残りやすい）
            $marks = 0
            foreach ($p in $parts) { foreach ($h in $p.Doc.SelectNodes('//w:rPr/w:highlight', $nsm)) { if ($h.GetAttribute('val', $ns) -ne 'none') { $marks++ } } }
            if ($marks -gt 0) { Add-Issue '情報' '消し忘れ' '蛍光ペン' ("蛍光ペンの色が {0} か所に残っています（レビューの印なら消してください）" -f $marks) }
            # 取り消し線だけで消した仕様
            $marks = 0
            foreach ($p in $parts) { foreach ($r in $p.Doc.SelectNodes('//w:r[w:rPr/w:strike or w:rPr/w:dstrike]', $nsm)) { if ((Test-StrikeElement $r.SelectSingleNode('w:rPr', $nsm)) -and (Get-WordText $r $nsm)) { $marks++ } } }
            if ($marks -gt 0) { Add-Issue '情報' '消し忘れ' '取り消し線' ("取り消し線の付いた文字が {0} か所にあります（消した仕様なら、文字ごと消してください。ほかのツールは、今の仕様として読みます）" -f $marks) }
        }

        if ($checkSet['Hidden']) {
            foreach ($p in $parts) {
                $runs = @($p.Doc.SelectNodes('//w:r[w:rPr/w:vanish]', $nsm) | Where-Object {
                        $v = $_.SelectSingleNode('w:rPr/w:vanish', $nsm).GetAttribute('val', $ns)
                        $v -notin @('0', 'false', 'off') -and (Get-WordText $_ $nsm)
                    })
                if ($runs.Count -eq 0) { continue }
                $text = (@($runs | Select-Object -First 3 | ForEach-Object { Get-WordText $_ $nsm }) -join ' / ')
                if ($text.Length -gt 40) { $text = $text.Substring(0, 40) + '…' }
                Add-Issue '警告' '消し忘れ' '隠し文字' ("隠し文字が {0} か所あります: {1}" -f $runs.Count, $text) -Sheet $p.Name
            }
        }

        if ($checkSet['Word'] -and $Words) {
            foreach ($p in $parts) {
                $n = 0
                # 場所は検索（Search-Excel -IncludeWord）と同じ「段落 n」「表 n の m 行目」「テキストボックス n」
                $blocks = @(Get-WordBlocks $p.Doc $nsm) + @(Get-WordTextBoxes $p.Doc $nsm | ForEach-Object { [pscustomobject]@{ Cell = $_.Name; Text = $_.Text } })
                foreach ($b in $blocks) {
                    $text = $b.Text
                    if (-not $text) { continue }
                    $m = [regex]::Match($text, $Words, 'IgnoreCase')
                    if (-not $m.Success) { continue }
                    $n++
                    if ($n -gt $maxPerSheet) { continue }
                    Add-Issue '警告' '消し忘れ' '残っている文言' ("「{0}」が残っています: {1}" -f $m.Value, (Get-WordExcerpt $text $m)) -Sheet $p.Name -Cell $b.Cell
                }
                if ($n -gt $maxPerSheet) { Add-Issue '警告' '消し忘れ' '残っている文言' ("ほかにも消し忘れの文言のある段落・表の行が {0} 個あります" -f ($n - $maxPerSheet)) -Sheet $p.Name }
            }
        }

        if ($checkSet['Link']) {
            foreach ($p in $parts) {
                $slash = $p.Part.LastIndexOf('/')
                $rels = Read-PartXml -Package $pkg -PartName ($p.Part.Substring(0, $slash) + '/_rels/' + $p.Part.Substring($slash + 1) + '.rels')
                if (-not $rels) { continue }
                foreach ($r in $rels.SelectNodes('//*[local-name()="Relationship"]')) {
                    $target = $r.GetAttribute('Target')
                    if ($r.GetAttribute('TargetMode') -eq 'External' -and (Test-InternalLink $target)) {
                        Add-Issue '警告' '情報漏れ' 'ファイルへのリンク' ("社内のファイルやフォルダへのリンクがあります（{0}）" -f [System.Uri]::UnescapeDataString($target)) -Sheet $p.Name
                    }
                }
            }
            Test-WordLinks -Package $pkg -Parts $parts -Nsm $nsm -FilePath $FilePath
            # 文書のテンプレートの場所（ユーザー名やサーバー名が入りやすい）
            $settingsRels = Read-PartXml -Package $pkg -PartName 'word/_rels/settings.xml.rels'
            if ($settingsRels) {
                foreach ($r in $settingsRels.SelectNodes('//*[local-name()="Relationship"]')) {
                    $target = $r.GetAttribute('Target')
                    if ($r.GetAttribute('Type') -like '*/attachedTemplate' -and $target -match '^(file:|\\\\|[A-Za-z]:\\)') {
                        Add-Issue '情報' '情報漏れ' 'テンプレートの場所' "文書のテンプレートの場所が残っています（$target）"
                    }
                }
            }
        }

        if ($checkSet['Property']) { Test-PackageProperties $pkg }
        if ($checkSet['Macro'] -and (Get-PackageEntry -Package $pkg -PartName 'word/vbaProject.bin')) { Add-Issue '情報' 'マクロ' 'マクロ' 'マクロ（VBA）が含まれています' }
    }
    finally { $pkg.Zip.Dispose() }
}

function Get-ExternalTarget {
    #     リレーションの Target をそのまま返す（外部のパスや URL はパーツ名として解決しない）。
    #     RelId を指定するとその Id の Target、Kind を指定すると種類が一致する最初の Target。
    param($Package, [string] $SourcePart, [string] $RelId, [string] $Kind)

    $slash = $SourcePart.LastIndexOf('/')
    $relsName = $SourcePart.Substring(0, $slash) + '/_rels/' + $SourcePart.Substring($slash + 1) + '.rels'
    $doc = Read-PartXml -Package $Package -PartName $relsName
    if ($null -eq $doc) { return $null }
    foreach ($r in $doc.SelectNodes("//*[local-name()='Relationship']")) {
        $type = $r.GetAttribute('Type')
        if ($RelId -and $r.GetAttribute('Id') -eq $RelId) { return $r.GetAttribute('Target') }
        if ($Kind -and $type.EndsWith('/' + $Kind)) { return $r.GetAttribute('Target') }
    }
    return $null
}

function Test-InternalLink {
    #     リンク先（リレーションの Target）が社内のファイルやフォルダか。file:・UNC（\\サーバー\共有）・ドライブ（C:\）のほか、
    #     チェックするフォルダの外を指す相対パス（Excel・Word は、同じドライブ・共有フォルダのファイルへのリンクを ../../社内/見積根拠.xlsx のように
    #     ファイルの場所からの相対パスで保存する）。http: や mailto: などの URL と、チェックするフォルダの中のファイル（一緒に提出するもの）へのリンクは除く
    param([string] $Target)
    if (-not $Target -or $Target.StartsWith('#')) { return $false }
    if ($Target -match '^(file:|[\\/]|[A-Za-z]:)') { return $true }
    if ($Target -match '^[A-Za-z][A-Za-z0-9+.\-]*:') { return $false }
    # チェックするフォルダ（-Path）からファイルのあるフォルダまでの深さから、.. でたどって外へ出るか
    $depth = @($script:CurrentFile -split '[\\/]').Count - 1
    foreach ($seg in ([System.Uri]::UnescapeDataString($Target) -split '[\\/]')) {
        if ($seg -eq '..') { $depth--; if ($depth -lt 0) { return $true } }
        elseif ($seg -and $seg -ne '.') { $depth++ }
    }
    return $false
}

# ---------------------------------------------------------------- リンク切れ


$script:PathStates = @{}    # リンク先のパス・その場所（\\サーバー\共有、ドライブ） → 調べた結果
$script:LinkedPlaces = @{}  # リンク先のブック・文書のパス → 中の場所（Get-BookPlaces など。読めなければ $null）
$script:UnseenLinks = New-Object 'System.Collections.Generic.Dictionary[string,int]'    # 開けない場所 → そこを指すリンクの数（1 ファイル分）

function Test-FolderReady {
    #     サーバーの共有フォルダやドライブを開けるか。今は無いサーバーは答えが返るまで長くかかることがあるので、5 秒で「開けない」とみなす
    param([string] $Root)
    if ([string]::Equals($Root, [System.IO.Path]::GetPathRoot($script:CurrentPath), [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    $server = [regex]::Match($Root, '^[\\/]{2}[^\\/]+').Value
    if ($server -and $script:PathStates[$server] -eq 'Unknown') { return $false }
    $ps = [powershell]::Create()
    [void]$ps.AddScript('param($Folder) [System.IO.Directory]::Exists($Folder)').AddArgument($Root)
    $wait = $ps.BeginInvoke()
    if (-not $wait.AsyncWaitHandle.WaitOne(5000)) {
        [void]$ps.BeginStop($null, $null)
        if ($server) { $script:PathStates[$server] = 'Unknown' }   # 同じサーバーのほかの共有フォルダでは待たない
        return $false
    }
    try { return [bool](@($ps.EndInvoke($wait))[0]) } catch { return $false } finally { $ps.Dispose() }
}

function Get-PathState {
    #     リンク先のファイル: File・Folder・None（無い）・Unknown（サーバーやドライブにつながらず、あるか分からない）
    param([string] $Path)
    $root = [System.IO.Path]::GetPathRoot($Path)
    # つながらないサーバーは 1 回調べるのにも時間がかかるので、先に場所ごとに 1 回だけ調べる
    if (-not $script:PathStates.ContainsKey($root)) { $script:PathStates[$root] = $(if (Test-FolderReady $root) { 'Folder' } else { 'Unknown' }) }
    if ($script:PathStates[$root] -eq 'Unknown') { return 'Unknown' }
    if (-not $script:PathStates.ContainsKey($Path)) {
        $state = 'None'
        if ([System.IO.File]::Exists($Path)) { $state = 'File' }
        elseif ([System.IO.Directory]::Exists($Path)) { $state = 'Folder' }
        elseif ($Path.Length -ge 248) { $state = 'Unknown' }    # 長いパスは、あっても無いと答えることがある
        $script:PathStates[$Path] = $state
    }
    return $script:PathStates[$Path]
}

function Get-BookPlaces {
    #     ブックの中の、リンクで指せる場所の名前: Sheets（シート）・Names（名前の定義とテーブル）
    param($Package, $Workbook)
    $places = [pscustomobject]@{ Sheets = (New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)); Names = (New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)); IsWord = $false }
    foreach ($s in $Workbook.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) { [void]$places.Sheets.Add((ConvertTo-PlaceName $s.GetAttribute('name'))) }
    foreach ($n in $Workbook.SelectNodes("//*[local-name()='definedNames']/*[local-name()='definedName']")) { [void]$places.Names.Add((ConvertTo-PlaceName ($n.GetAttribute('name') -replace '^_xlnm\.', ''))) }   # 印刷範囲（Print_Area）など
    foreach ($key in @($Package.Entries.Keys)) {
        if ($key -notlike 'xl/tables/*.xml') { continue }
        $table = Read-PartXml -Package $Package -PartName $key
        if ($table) { [void]$places.Names.Add((ConvertTo-PlaceName $table.DocumentElement.GetAttribute('displayName'))) }
    }
    return $places
}

function Get-WordPlaces {
    #     文書の中の、リンクで指せる場所の名前（しおり。先頭を表す _top と、フィールドで付けたしおりも）
    param($Docs)
    $places = [pscustomobject]@{ Sheets = $null; Names = (New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)); IsWord = $true }
    [void]$places.Names.Add('_top')
    foreach ($doc in $Docs) {
        foreach ($a in $doc.SelectNodes("//*[local-name()='bookmarkStart']/@*[local-name()='name']")) { [void]$places.Names.Add((ConvertTo-PlaceName $a.Value)) }
        foreach ($f in @(Get-WordFields $doc)) { if ($f.Code -match '^\s*(?:SET|ASK)\s+"?([^\s"]+)') { [void]$places.Names.Add((ConvertTo-PlaceName $Matches[1])) } }
    }
    return $places
}

function ConvertTo-PlaceName {
    #     全角と半角の違いは同じ名前とみなす（Excel が同じとみなすことがあるので、切れているとは言い切れない）
    param([string] $Name)
    return $Name.Normalize([System.Text.NormalizationForm]::FormKC)
}

function Get-LinkedPlaces {
    #     リンク先のブック・文書の中の場所の名前。読めなければ（古い形式・パスワード付きなど）$null
    param([string] $Path)
    if (-not $script:LinkedPlaces.ContainsKey($Path)) {
        $script:LinkedPlaces[$Path] = $null
        if ($Path -match '\.(?:xl[st][xm]|doc[xm])$') {
            try {
                $package = Open-ZipPackage -FilePath $Path
                try {
                    if ($Path -match '\.doc[xm]$') { $script:LinkedPlaces[$Path] = Get-WordPlaces @((Get-WordParts $package) | ForEach-Object { $_.Doc }) }
                    else {
                        $part = 'xl/workbook.xml'
                        foreach ($rel in (Get-PartRelationships -Package $package -PartName '')) { if ($rel.Kind -eq 'officeDocument') { $part = $rel.Target; break } }
                        $doc = Read-PartXml -Package $package -PartName $part
                        if ($doc) { $script:LinkedPlaces[$Path] = Get-BookPlaces $package $doc }
                    }
                }
                finally { $package.Zip.Dispose() }
            }
            catch { $script:LinkedPlaces[$Path] = $null }
        }
    }
    return $script:LinkedPlaces[$Path]
}

function Get-LinkBase {
    #     相対パスのリンクの起点のフォルダ。ファイルのプロパティに「ハイパーリンクの基点」があればそこ（URL なら空＝調べない）
    param($Package, [string] $FilePath)
    $dir = [System.IO.Path]::GetDirectoryName($FilePath)
    $app = Read-PartXml -Package $Package -PartName 'docProps/app.xml'
    if ($app) {
        $base = $app.SelectSingleNode("//*[local-name()='HyperlinkBase']")
        if ($base -and $base.InnerText.Trim()) { return (Get-LinkedFile ($base.InnerText.Trim().TrimEnd('\', '/') + '/') $dir) }
    }
    return $dir
}

function Get-PlaceProblem {
    #     ブック・文書の中の場所（「一覧!A1」「'一覧 2'!A1」・名前の定義・テーブル・しおり）が無ければ、その説明（あれば空）
    param([string] $Place, $Places)
    if ($Place -match '#REF!') { return '参照先が壊れています（#REF!）' }
    $Place = $Place.TrimStart('#').Trim()
    if (-not $Place) { return '' }
    if ($Places.IsWord) {
        if ($Places.Names.Contains((ConvertTo-PlaceName $Place))) { return '' }
        return "しおり「$Place」がありません"
    }
    $m = [regex]::Match($Place, "^(?:'((?:[^']|'')+)'|([^'!]+))!")
    $rest = $Place
    if ($m.Success) {
        $sheet = $m.Groups[1].Value.Replace("''", "'") + $m.Groups[2].Value
        if ($sheet -match '[\[\]]') { return '' }
        if (-not $Places.Sheets.Contains((ConvertTo-PlaceName $sheet))) { return "シート「$sheet」がありません" }
        $rest = $Place.Substring($m.Length)
    }
    # セルの番地（A1・A1:B5・A:C・1:5・R1C1。, で並べたものも）でなければ名前。テーブルは「売上[金額]」のように書ける
    if ($rest -match '^[\s$,:]*(?:(?:[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\d+:\$?\d+|[Rr]\d*[Cc]\d*)[\s$,:]*)*$') { return '' }
    $name = $rest -replace '\[.*$', ''
    if (-not $name -or $name -match '[!()]' -or $Places.Names.Contains((ConvertTo-PlaceName $name))) { return '' }
    return "名前「$name」がありません"
}

function Get-LinkProblem {
    #     リンクが切れていれば、その説明（切れていない・URL なので調べないときは空）。
    #     Target はリンク先（ファイルの中だけのリンクなら空）、Place はファイルの中の場所、Dir は相対パスの起点、Path と Own はこのファイルと、その中の場所の名前
    param([string] $Target, [string] $Place, [string] $Dir, [string] $Path, $Own)
    if ($Target.StartsWith('#')) { if (-not $Place) { $Place = [System.Uri]::UnescapeDataString($Target.Substring(1)) }; $Target = '' }
    if (-not $Target) {
        $problem = Get-PlaceProblem $Place $Own
        if ($problem) { return "リンク先の$problem" }
        return ''
    }
    if ($Target -match '^(?!file:)[A-Za-z][A-Za-z0-9+.\-]+:') { return '' }
    # 「一覧.xlsx#一覧!A1」と、Word に貼った表の「一覧.xlsx!一覧!R1C1:R5C3」
    $m = [regex]::Match($Target, '^(?<file>.*?\.xl[st][xm])!(?<place>.+)$', 'IgnoreCase, Singleline')
    if ($m.Success) { $Target = $m.Groups['file'].Value; if (-not $Place) { $Place = [System.Uri]::UnescapeDataString($m.Groups['place'].Value) } }
    $hash = $Target.IndexOf('#')
    if ($hash -ge 0) { if (-not $Place) { $Place = [System.Uri]::UnescapeDataString($Target.Substring($hash + 1)) }; $Target = $Target.Substring(0, $hash) }

    $relative = $Target -notmatch '^(?:file:|[\\/]|[A-Za-z]:)'
    if ($relative -and -not $Dir) { return '' }
    if (-not $Dir) { $Dir = [System.IO.Path]::GetDirectoryName($Path) }
    $file = Get-LinkedFile $Target $Dir
    if (-not $file) { return '' }
    $shown = [System.Uri]::UnescapeDataString($Target)
    $state = Get-PathState $file
    # Windows のほかでは、ドライブと \\サーバー は見られない
    if ([System.IO.Path]::DirectorySeparatorChar -eq '/' -and $shown -match '^(?:file:/*)?(?:[A-Za-z]:|\\\\)|^file://[^/]') { $state = 'Unknown'; $file = $shown }
    if ($state -eq 'Unknown') {
        $where = [System.IO.Path]::GetPathRoot($file)
        if (-not $where -or $file.Length -ge 248 -or $where -eq '/') { $where = $shown }
        $script:UnseenLinks[$where] = 1 + $(if ($script:UnseenLinks.ContainsKey($where)) { $script:UnseenLinks[$where] } else { 0 })
        return ''
    }
    if ($state -eq 'None') { return "リンク先のファイルがありません（$shown）" }
    if ($state -ne 'File' -or -not $Place) { return '' }
    $places = $Own
    if (-not [string]::Equals($file, $Path, [System.StringComparison]::OrdinalIgnoreCase)) { $places = Get-LinkedPlaces $file }
    if ($null -eq $places) { return '' }
    # Word に貼ったグラフの場所は「一覧![一覧.xlsx]一覧 グラフ 1」
    $problem = Get-PlaceProblem ($Place -replace '!\[.*$', '!A1') $places
    if ($problem) { return "リンク先のファイル（$shown）に、$problem" }
    return ''
}

function Add-LinkIssue {
    #     切れているリンクを知らせる。1 シート（Word では本文など）で $maxPerSheet 件まで。Count は数の控え
    param([string] $Problem, [string] $Sheet, [string] $Cell, [string] $Prefix, $Count)
    if (-not $Problem) { return }
    $Count[0]++
    if ($Count[0] -le $maxPerSheet) { Add-Issue 'エラー' '壊れ' 'リンク切れ' ($Prefix + $Problem) -Sheet $Sheet -Cell $Cell }
}

function Test-SheetLinks {
    #     シートのハイパーリンク・HYPERLINK の数式・図形のリンク・リンクしている画像が切れていないか
    param($Package, $Sheet, $SheetRels, $Book)
    $count = @(0)
    $check = { param([string] $Target, [string] $Place) Get-LinkProblem $Target $Place $Book.Dir $Book.Path $Book.Places }
    if ($Sheet.Facts) {
        foreach ($l in $Sheet.Facts.Links) {
            $target = ''
            if ($l.RelId) { $target = Get-ExternalTarget -Package $Package -SourcePart $Sheet.Rel.Target -RelId $l.RelId; if (-not $target) { continue } }
            Add-LinkIssue (& $check $target $l.Location) $Sheet.Name (($l.Ref -split ':')[0]) '' $count
        }
        foreach ($l in $Sheet.Facts.LinkFormulas) {
            # リンク先を文字でそのまま書いたもの（セルの値や & で組み立てるものは、計算しないと分からないので調べない）
            foreach ($m in [regex]::Matches($l.Formula, '(?<![\w.])HYPERLINK\(\s*"((?:[^"]|"")*)"\s*[,)]', 'IgnoreCase')) {
                $text = $m.Groups[1].Value.Replace('""', '"')
                if (-not $text) { continue }
                $b = [regex]::Match($text, '^\[([^\]]+)\](.*)$')
                if ($b.Success) { $problem = & $check $b.Groups[1].Value $b.Groups[2].Value } else { $problem = & $check $text '' }
                Add-LinkIssue $problem $Sheet.Name $l.Ref 'HYPERLINK の' $count
            }
        }
    }
    foreach ($rel in $SheetRels) {
        if ($rel.Kind -ne 'drawing') { continue }
        $slash = $rel.Target.LastIndexOf('/')
        $rels = Read-PartXml -Package $Package -PartName ($rel.Target.Substring(0, $slash) + '/_rels/' + $rel.Target.Substring($slash + 1) + '.rels')
        if ($null -eq $rels) { continue }
        $targets = @{}
        foreach ($r in $rels.SelectNodes("//*[local-name()='Relationship']")) { if ($r.GetAttribute('Type') -like '*/hyperlink' -or $r.GetAttribute('TargetMode') -eq 'External') { $targets[$r.GetAttribute('Id')] = $r.GetAttribute('Target') } }
        if ($targets.Count -eq 0) { continue }
        $drawing = Read-PartXml -Package $Package -PartName $rel.Target
        if ($null -eq $drawing) { continue }
        foreach ($a in $drawing.SelectNodes("//*[local-name()='hlinkClick']/@*[local-name()='id'] | //*[local-name()='blip']/@*[local-name()='link']")) {
            if (-not $a.Value -or -not $targets.ContainsKey($a.Value)) { continue }
            $problem = & $check $targets[$a.Value] ''
            if (-not $problem) { continue }
            $cell = ''
            $from = $a.OwnerElement.SelectSingleNode("ancestor::*[local-name()='twoCellAnchor' or local-name()='oneCellAnchor']/*[local-name()='from']")
            if ($from) { $cell = (ConvertTo-ColumnName (1 + [int]$from.SelectSingleNode("*[local-name()='col']").InnerText)) + (1 + [int]$from.SelectSingleNode("*[local-name()='row']").InnerText) }
            $prefix = '画像の'
            if ($a.LocalName -eq 'id') { $prefix = '図形「{0}」の' -f $a.OwnerElement.ParentNode.GetAttribute('name') }
            Add-LinkIssue $problem $Sheet.Name $cell $prefix $count
        }
    }
    if ($count[0] -gt $maxPerSheet) { Add-Issue 'エラー' '壊れ' 'リンク切れ' ('ほかにも切れているリンクが {0} 個あります' -f ($count[0] - $maxPerSheet)) -Sheet $Sheet.Name }
}

function Test-ExternalBook {
    #     数式で参照しているほかのブックと、その中のシートがあるか
    param($Package, [string] $PartName, [string] $Dir)
    $slash = $PartName.LastIndexOf('/')
    $rels = Read-PartXml -Package $Package -PartName ($PartName.Substring(0, $slash) + '/_rels/' + $PartName.Substring($slash + 1) + '.rels')
    if ($null -eq $rels) { return }
    # Excel 2019 以降は、同じブックを相対パス・フルパス・URL で持つことがある。どれかで見つかればよい
    $found = ''; $missing = ''
    foreach ($r in $rels.SelectNodes("//*[local-name()='Relationship'][@TargetMode='External']")) {
        $target = $r.GetAttribute('Target')
        if ($r.GetAttribute('Type') -notmatch 'externalLinkPath|xlPathMissing' -or $target -match '^(?!file:)[A-Za-z][A-Za-z0-9+.\-]+:') { $found = 'URL'; break }
        $before = $script:UnseenLinks.Count
        $problem = Get-LinkProblem $target '' $Dir $script:CurrentPath $null
        if (-not $problem) { $found = Get-LinkedFile $target $Dir; if ($script:UnseenLinks.Count -gt $before) { $found = 'Unknown' }; break }
        $missing = [System.Uri]::UnescapeDataString($target)
    }
    if (-not $found) { if ($missing) { Add-Issue 'エラー' '壊れ' 'リンク切れ' "数式で参照しているブックがありません（$missing）" }; return }
    if ($found -eq 'URL' -or $found -eq 'Unknown') { return }
    $places = Get-LinkedPlaces $found
    $doc = Read-PartXml -Package $Package -PartName $PartName
    if ($null -eq $places -or $null -eq $doc) { return }
    foreach ($s in $doc.SelectNodes("//*[local-name()='sheetNames']/*[local-name()='sheetName']")) {
        $name = $s.GetAttribute('val')
        if ($name -and -not $places.Sheets.Contains((ConvertTo-PlaceName $name))) { Add-Issue 'エラー' '壊れ' 'リンク切れ' ('数式で参照しているブック（{0}）に、シート「{1}」がありません' -f [System.IO.Path]::GetFileName($found), $name) }
    }
}

function Test-WordLinks {
    #     Word のリンク（文字のリンク・目次・相互参照・貼り付けた表・リンクしている画像）が切れていないか
    param($Package, $Parts, $Nsm, [string] $FilePath)
    $dir = Get-LinkBase $Package $FilePath
    $places = Get-WordPlaces @($Parts | ForEach-Object { $_.Doc })
    foreach ($p in $Parts) {
        $targets = @{}
        $others = New-Object System.Collections.Generic.List[string]
        $slash = $p.Part.LastIndexOf('/')
        $rels = Read-PartXml -Package $Package -PartName ($p.Part.Substring(0, $slash) + '/_rels/' + $p.Part.Substring($slash + 1) + '.rels')
        if ($rels) {
            foreach ($r in $rels.SelectNodes("//*[local-name()='Relationship'][@TargetMode='External']")) {
                $targets[$r.GetAttribute('Id')] = $r.GetAttribute('Target')
                if ($r.GetAttribute('Type') -match '/(?:image|oleObject)$') { $others.Add($r.GetAttribute('Target')) }
            }
        }
        # 本文のグラフのデータ（ほかのブックにリンクしているもの）
        if ($p.Part -eq 'word/document.xml') {
            foreach ($key in @($Package.Entries.Keys | Where-Object { $_ -like 'word/charts/_rels/*.rels' } | Sort-Object)) {
                foreach ($r in (Read-PartXml -Package $Package -PartName $key).SelectNodes("//*[local-name()='Relationship'][@TargetMode='External']")) { $others.Add($r.GetAttribute('Target')) }
            }
        }
        $links = @($p.Doc.SelectNodes('//w:hyperlink', $Nsm))
        $fields = @(Get-WordFields $p.Doc)
        if ($links.Count + $fields.Count + $others.Count + $targets.Count -eq 0) { continue }

        # リンクのある段落・表の行の場所
        $cellOf = @{}
        foreach ($b in @(Get-WordBlocks $p.Doc $Nsm)) { $cellOf[$b.Node] = $b.Cell }
        $where = { param($Node) while ($Node) { if ($cellOf.ContainsKey($Node)) { return $cellOf[$Node] }; $Node = $Node.ParentNode }; '' }
        $count = @(0)
        $seen = @{}   # 同じ段落の同じリンク先は 1 回だけ（目次の行には、見出しへのリンクとページ番号の 2 つがある）
        $report = {
            param($Node, [string] $Problem, [string] $Key, [string] $Text)
            if (-not $Problem) { return }
            $cell = & $where $Node
            if ($seen.ContainsKey("$cell`t$Key")) { return }
            $seen["$cell`t$Key"] = $true
            if ($Key -match '^_Toc') {
                # 目次の行の文字。右端のページ番号は除く
                $line = $Node.SelectSingleNode('ancestor-or-self::w:p[1]', $Nsm)
                if ($line) { $Text = (((Get-WordParagraphText $line $Nsm) -replace '\t\s*[\dA-Za-z\-]+\s*$', '') -replace '\s+', ' ').Trim() }
            }
            if ($Text.Length -gt 30) { $Text = $Text.Substring(0, 30) + '…' }
            $prefix = ''
            if ($Key -match '^_Toc') { $Problem = 'の見出しがありません。目次を更新してください'; $prefix = "目次の「$Text」" }
            elseif ($Text) { $prefix = "「$Text」の" }
            Add-LinkIssue $Problem $p.Name $cell $prefix $count
        }
        foreach ($h in $links) {
            $id = Get-RelationshipIdAttribute $h
            $target = ''
            if ($id) { $target = [string]$targets[$id]; if (-not $target) { continue } }
            $anchor = $h.GetAttribute('anchor', $Nsm.LookupNamespace('w'))
            if (-not $anchor) { $anchor = $h.GetAttribute('docLocation', $Nsm.LookupNamespace('w')) }
            if (-not $target -and -not $anchor) { continue }
            & $report $h (Get-LinkProblem $target $anchor $dir $FilePath $places) $(if ($target) { "$target#$anchor" } else { $anchor }) (Get-WordText $h $Nsm)
        }
        # 図形・画像に付けたリンク
        foreach ($a in $p.Doc.SelectNodes("//*[local-name()='hlinkClick']/@*[local-name()='id']")) {
            if ($a.Value -and $targets.ContainsKey($a.Value)) { & $report $a.OwnerElement (Get-LinkProblem $targets[$a.Value] '' $dir $FilePath $places) $targets[$a.Value] '' }
        }
        foreach ($f in $fields) {
            $field = Read-WordFieldCode $f.Code
            $target = ''; $place = ''
            if (@('REF', 'PAGEREF', 'NOTEREF') -contains $field.Kind) { if ($field.Words.Count -gt 1 -and $field.Words[1].Raw -notmatch '^\\') { $place = $field.Words[1].Text } }
            else {
                if ($field.Book -gt 0) { $target = $field.Words[$field.Book].Text }
                if ($field.Anchor -gt 0) { $place = $field.Words[$field.Anchor].Text }
                if ($field.Item -gt 0) { $place = $field.Words[$field.Item].Text }
            }
            if (-not $target -and -not $place) { continue }
            & $report $f.Node (Get-LinkProblem $target $place $dir $FilePath $places) $(if ($target) { "$target#$place" } else { $place }) ''
        }
        foreach ($target in $others) {
            $problem = Get-LinkProblem $target '' ([System.IO.Path]::GetDirectoryName($FilePath)) $FilePath $places
            if ($problem -and -not $seen.ContainsKey("`t$target")) { $seen["`t$target"] = $true; Add-LinkIssue $problem $p.Name '' '貼り付けた画像・表・グラフの' $count }
        }
        if ($count[0] -gt $maxPerSheet) { Add-Issue 'エラー' '壊れ' 'リンク切れ' ('ほかにも切れているリンクが {0} 個あります' -f ($count[0] - $maxPerSheet)) -Sheet $p.Name }
    }
}

function Add-UnseenLinkIssue {
    #     つながらないサーバーやドライブを指していて、切れているか分からないリンクを知らせる（1 ファイルに 1 件）
    if ($script:UnseenLinks.Count -eq 0) { return }
    $total = 0
    foreach ($n in $script:UnseenLinks.Values) { $total += $n }
    $list = @($script:UnseenLinks.Keys | Select-Object -First 3)
    Add-Issue '情報' '壊れ' 'リンク切れ' ('この PC から開けない場所へのリンクが {0} 個あり、切れているか確かめていません（{1}{2}）' -f $total, ($list -join '、'), $(if ($script:UnseenLinks.Count -gt 3) { ' など' }))
}

function Get-FileKind {
    # 先頭 4 バイトで実体を判定する
    param([string] $FilePath)
    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    $fs = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
    try {
        $buf = New-Object byte[] 4
        if ($fs.Read($buf, 0, 4) -lt 4) { return 'Unknown' }
        if ($buf[0] -eq 0x50 -and $buf[1] -eq 0x4B) { return 'Zip' }
        if ($buf[0] -eq 0xD0 -and $buf[1] -eq 0xCF -and $buf[2] -eq 0x11 -and $buf[3] -eq 0xE0) { return 'Ole' }
        return 'Unknown'
    }
    finally { $fs.Dispose() }
}

# ---------------------------------------------------------------- 1 ファイルのチェック


function Invoke-FileChecks {
    #     1 ファイルをチェックし、指摘を $script:Issues に足す
    param($Entry)
    $script:CurrentFile = $Entry.Relative
    $script:CurrentPath = $Entry.Info.FullName
    $script:UnseenLinks.Clear()

    if ($FileNamePattern -and $Entry.Info.Name -notmatch $FileNamePattern) {
        Add-Issue '警告' 'ファイル' 'ファイル名' "ファイル名が命名規則（$FileNamePattern）に合っていません"
    }

    $ext = $Entry.Info.Extension.ToLowerInvariant()
    try {
        $kind = Get-FileKind -FilePath $Entry.Info.FullName
        if (@('.docx', '.docm') -contains $ext) {
            if ($kind -eq 'Ole') { Add-Issue '情報' 'ファイル' 'パスワード' 'パスワードで保護（暗号化）されているためチェックしていません'; return }
            if ($kind -ne 'Zip') { Add-Issue '情報' 'ファイル' '形式' 'docx / docm 形式ではないためチェックしていません'; return }
            Test-WordDocument -FilePath $Entry.Info.FullName
            Add-UnseenLinkIssue
            return
        }
        if ($ext -eq '.xlsb' -or ($kind -eq 'Ole' -and $ext -eq '.xls') -or $kind -eq 'Unknown') {
            $hint = 'xlsx に保存し直すとチェックできます'
            if (@('.xls', '.xlsb') -contains $ext) { $hint = Get-OldFormatHint '.xlsx' 'チェックできます' }
            Add-Issue '情報' 'ファイル' '形式' "xlsx / xlsm 形式ではないためチェックしていません（$hint）"
            return
        }
        if ($kind -eq 'Ole') {
            Add-Issue '情報' 'ファイル' 'パスワード' 'パスワードで保護（暗号化）されているためチェックしていません'
            return
        }

        Test-Workbook -FilePath $Entry.Info.FullName
        Add-UnseenLinkIssue

        if ($checkSet['Word'] -and $Words) {
            $hits = @(& $searchScript -Pattern $Words -Path ([System.Management.Automation.WildcardPattern]::Escape($Entry.Info.FullName)) -Target Value, Shape -NoExcel -WarningAction SilentlyContinue 6>$null)
            foreach ($h in $hits) {
                $m = [regex]::Match($h.Text, $Words, 'IgnoreCase')
                Add-Issue '警告' '消し忘れ' '残っている文言' ("「{0}」が残っています: {1}" -f $m.Value, (Get-WordExcerpt $h.Text $m)) -Sheet $h.Sheet -Cell $h.Cell
            }
        }
    }
    catch {
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        $msg = $ex.Message
        if ($ex -is [System.IO.InvalidDataException]) { $msg = "ファイルが壊れているか Excel 形式ではありません（$msg）" }
        Add-Issue 'エラー' 'ファイル' '読み取り' "読み取れませんでした: $msg"
    }
}

# ---------------------------------------------------------------- 機械で直せる指摘を直す（-Fix）


function Repair-Properties {
    #     ファイルのプロパティの作成者・最終更新者・会社名・管理者（-AllowedNames に一致しないもの）を消す。返り値: 消した項目の名前
    param($Package, [hashtable] $Changes)
    $cleared = New-Object System.Collections.Generic.List[string]
    foreach ($part in @('docProps/core.xml', 'docProps/app.xml')) {
        $doc = Read-PartXmlForEdit -Package $Package -PartName $part
        if ($null -eq $doc) { continue }
        $edited = $false
        foreach ($key in $propertyLabels.Keys) {
            $node = $doc.SelectSingleNode("//*[local-name()='$key']")
            if ($null -eq $node) { continue }
            $value = $node.InnerText.Trim()
            if (-not $value -or (Test-AllowedName $value)) { continue }
            $node.InnerText = ''
            $cleared.Add($propertyLabels[$key])
            $edited = $true
        }
        if ($edited) { $Changes[$part.ToLowerInvariant()] = ConvertTo-XmlString $doc }
    }
    return , $cleared
}

function Repair-HeaderFooterPath {
    #     ヘッダー・フッターから、ファイルの場所（&Z）を消す（文字の &&Z はそのまま）。返り値: 直したシートの数
    param($Package, [hashtable] $Changes)
    $count = 0
    foreach ($part in (Get-WorkbookSheetParts $Package).Sheets.Values) {
        $doc = Read-PartXmlForEdit -Package $Package -PartName $part
        if ($null -eq $doc) { continue }
        $edited = $false
        foreach ($hf in @($doc.SelectNodes("//*[local-name()='headerFooter']/*"))) {
            $new = [regex]::Replace($hf.InnerText, '(?<!&)((?:&&)*)&[Zz]', '$1')
            if ($new -cne $hf.InnerText) { $hf.InnerText = $new; $edited = $true }
        }
        if ($edited) { $Changes[$part.ToLowerInvariant()] = ConvertTo-XmlString $doc; $count++ }
    }
    return $count
}

function Repair-Deliverable {
    #     機械で直せる指摘を直す。返り値: 直したことの説明
    param($Entry, $Issues)
    $done = New-Object System.Collections.Generic.List[string]
    $path = $Entry.Info.FullName
    $changes = @{}
    $pkg = Open-ZipPackage -FilePath $path
    try {
        if (@($Issues | Where-Object Item -eq 'プロパティ').Count -gt 0) {
            $cleared = Repair-Properties $pkg $changes
            if ($cleared.Count -gt 0) { $done.Add(('プロパティの{0}を消去' -f ($cleared -join '・'))) }
        }
        if (@($Issues | Where-Object { $_.Item -eq 'ヘッダー／フッター' -and $_.Detail -like '*&Z*' }).Count -gt 0) {
            if ((Repair-HeaderFooterPath $pkg $changes) -gt 0) { $done.Add('ヘッダー／フッターのファイルの場所（&Z）を削除') }
        }
    }
    finally { $pkg.Zip.Dispose() }
    if ($changes.Count -gt 0) { Save-ZipPackage -FilePath $path -Changes $changes }
    # 表示の状態（倍率・選択セル・先頭シートなど）は Reset-ExcelView.ps1 で直す
    if (@($Issues | Where-Object { $_.Category -eq '体裁' -and $_.Item -ne '表示モード' }).Count -gt 0) {
        $r = @(& $resetScript -Path ([System.Management.Automation.WildcardPattern]::Escape($path)) -Zoom $Zoom -Confirm:$false -WarningAction SilentlyContinue 6>$null)
        if (@($r | Where-Object Result -eq '修正').Count -gt 0) { $done.Add('表示の状態（倍率・選択セル・先頭シートなど）を直した') }
    }
    return , $done
}

# ---------------------------------------------------------------- 対象ファイルの列挙と実行


# 1 ファイル分の指摘を返す。ファイルが多いときは、残りを分けて同時にチェックする（Get-ToolResult）
$checkItem = {
    param($Item, $Ahead)
    $kept = $script:Issues
    $script:Issues = New-Object System.Collections.Generic.List[object]
    try {
        Invoke-FileChecks ([pscustomobject]@{ Info = [System.IO.FileInfo]::new($Item.Path); Relative = $Item.Relative })
        return @{ Issues = $script:Issues; Later = ($Ahead -and @($script:Issues | Where-Object { $_.Item -eq '読み取り' }).Count -gt 0) }
    }
    finally { $script:Issues = $kept }
}
if (Test-ToolWorker $toolPath) { Invoke-ToolWorker $checkItem; return }

$files = New-Object System.Collections.Generic.List[object]
$seen = @{}
$oldWord = @{}   # 古い形式（.doc）のためチェックしない文書
$unread = @{}    # 中身を確かめられない文書（PowerPoint・PDF など）
# -BackupDir の中（前に残したファイル）はチェックしない。名前の先頭が同じだけのフォルダ（「旧版」に対する「旧版_資料」など）はチェックする
$backupPrefix = $null
if ($BackupDir) { $backupPrefix = $BackupDir.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar }
$markerOf = @{}
$targetPlace = Get-ConditionPlace $Path   # チェックする場所（「条件」のシートに書く）
foreach ($p in $Path) {
    $items = @(Get-PathItem $p)
    if ($items.Count -eq 0) { Write-Warning "見つかりません: $p"; continue }
    foreach ($item in $items) {
        if ($item.PSIsContainer) {
            $root  = $item.FullName.TrimEnd('\', '/')
            $found = Get-FolderFile $item.FullName -NoRecurse:$NoRecurse
        }
        else {
            $root  = [System.IO.Path]::GetDirectoryName($item.FullName)
            $found = @($item)
        }
        foreach ($f in $found) {
            if (@('.xlsx', '.xlsm', '.xltx', '.xltm', '.xls', '.xlsb', '.docx', '.docm', '.doc') -notcontains $f.Extension.ToLowerInvariant()) { Add-SkippedFile $unread $f $f.FullName.Substring($root.Length).TrimStart('\', '/'); continue }
            if ($f.Name.StartsWith('~$')) { continue }
            if ($backupPrefix -and $f.FullName.StartsWith($backupPrefix, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($OutXlsx -and [string]::Equals($f.FullName, $OutXlsx, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($f.Extension -eq '.doc') { $oldWord[$f.FullName] = $f.FullName.Substring($root.Length).TrimStart('\', '/'); continue }
            if ($seen.ContainsKey($f.FullName)) { continue }
            $seen[$f.FullName] = $true
            # 前に書き換える前のファイルを残したフォルダの中は、チェックはするが直さない
            $kept = $null
            if ($item.PSIsContainer) { $kept = Get-BackupFolderOf $f.FullName $root $markerOf }
            $files.Add([pscustomobject]@{ Info = $f; Root = $root; Relative = $f.FullName.Substring($root.Length).TrimStart('\', '/'); Kept = $kept })
        }
    }
}
Write-OldFormatNotice $oldWord 'チェックしていない' -Word
# 同じフォルダに元の Excel・Word がある PDF は、元のファイルを確かめるので知らせない
$sources = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($f in $files) { [void]$sources.Add([System.IO.Path]::ChangeExtension($f.Info.FullName, '.pdf')) }
foreach ($k in @($unread.Keys | Where-Object { $sources.Contains($_) })) { $unread.Remove($k) }
$unreadHint = '開いて確かめてください'
if ($files.Count -eq 0) { Write-Warning 'チェックする Excel・Word ファイルがありません。'; Write-SkippedNotice $unread '中身を読めないため、チェックしていない' $unreadHint; return }
$backupFolders = Get-BackupFolderNames $files.ToArray()
$renamed = New-Object System.Collections.Generic.List[string]   # 前に残したファイルと名前が同じため、番号を付けて残したもの

$script:Fixes = New-Object System.Collections.Generic.List[object]
if (-not $Fix) {
    $workOptions = @{
        Path = $Path; Check = $Check; Words = $Words; AllowedNames = $AllowedNames; Zoom = $Zoom; FileNamePattern = $FileNamePattern
        RequirePageNumber = $RequirePageNumber; HeaderFooterText = $HeaderFooterText; HistorySheet = $HistorySheet
    }
    $work = New-ToolWork $toolPath $workOptions @($files | ForEach-Object { @{ Path = $_.Info.FullName; Relative = $_.Relative; Length = $_.Info.Length } })
    try {
        for ($index = 0; $index -lt $files.Count; $index++) {
            Write-Progress -Activity '提出前チェック' -Status ("{0}/{1}  {2}" -f ($index + 1), $files.Count, $files[$index].Relative) -PercentComplete ([int](100 * ($index + 1) / $files.Count))
            foreach ($i in (Get-ToolResult $work $index $checkItem).Issues) { $script:Issues.Add($i) }
        }
    }
    finally { Stop-ToolWork $work }
}
$index = 0
foreach ($entry in $files) {
    if (-not $Fix) { break }
    $index++
    Write-Progress -Activity '提出前チェック' -Status ("{0}/{1}  {2}" -f $index, $files.Count, $entry.Relative) -PercentComplete ([int](100 * $index / $files.Count))
    Invoke-FileChecks $entry

    # 機械で直せる指摘: プロパティの個人名・会社名、ヘッダー／フッターのファイルの場所、表示の状態
    $path = $entry.Info.FullName
    $fixable = @($script:Issues | Where-Object { $_.Path -eq $path -and ($_.Item -eq 'プロパティ' -or ($_.Item -eq 'ヘッダー／フッター' -and $_.Detail -like '*&Z*') -or ($_.Category -eq '体裁' -and $_.Item -ne '表示モード')) })
    if ($fixable.Count -eq 0) { continue }
    $what = @($fixable | ForEach-Object { $_.Item } | Sort-Object -Unique) -join '・'
    if ($entry.Info.IsReadOnly) {
        $script:Fixes.Add([pscustomobject]@{ File = $entry.Relative; Result = 'スキップ'; Detail = '読み取り専用のファイルです' })
        continue
    }
    if ($entry.Kept) {
        $script:Fixes.Add([pscustomobject]@{ File = $entry.Relative; Result = 'スキップ'; Detail = '前に残した「書き換える前のファイル」です' })
        continue
    }
    if (-not $PSCmdlet.ShouldProcess($entry.Relative, "指摘を直す（$what）")) {
        $script:Fixes.Add([pscustomobject]@{ File = $entry.Relative; Result = '修正予定'; Detail = $what })
        continue
    }
    try {
        if (Test-FileLocked $path) { throw 'ファイルを開いているため書き換えられません（Excel で閉じてから実行してください）' }
        if ($BackupDir) {
            $numbered = Save-BackupFile $entry $BackupDir $backupFolders 'Test-ExcelDeliverable.ps1'
            if ($numbered) { $renamed.Add($numbered) }
        }
        $done = Repair-Deliverable $entry $fixable
        if ($BackupDir) { Complete-BackupRecord $BackupDir $path }
        # 直したあとの状態でチェックし直す（出力するのは残っている指摘）
        $keep = @($script:Issues | Where-Object { $_.Path -ne $path })
        $script:Issues.Clear()
        foreach ($k in $keep) { $script:Issues.Add($k) }
        Invoke-FileChecks $entry
        $script:Fixes.Add([pscustomobject]@{ File = $entry.Relative; Result = '修正'; Detail = ($done -join '・') })
    }
    catch {
        $script:Fixes.Add([pscustomobject]@{ File = $entry.Relative; Result = '失敗'; Detail = $_.Exception.Message })
        Write-Warning ("{0}: 直せませんでした: {1}" -f $entry.Relative, $_.Exception.Message)
    }
}
Write-Progress -Activity '提出前チェック' -Completed

# ---------------------------------------------------------------- 結果


$levelOrder = @{ 'エラー' = 0; '警告' = 1; '情報' = 2 }
$categoryOrder = @{ 'ファイル' = 0; '壊れ' = 1; '情報漏れ' = 2; '版数' = 3; '消し忘れ' = 4; '体裁' = 5; '印刷' = 6; 'マクロ' = 7 }
# 同じシートの同じ分類の指摘は、見つけた順（上のセルから）に並べる
$number = 0
$sorted = @($script:Issues | ForEach-Object { [pscustomobject]@{ Issue = $_; No = ($number++) } } |
    Sort-Object @{ e = { $_.Issue.File } }, @{ e = { $levelOrder[$_.Issue.Level] } }, @{ e = { $categoryOrder[$_.Issue.Category] } }, @{ e = { $_.Issue.Sheet } }, @{ e = { $_.No } } |
    ForEach-Object { $_.Issue })
$sorted

$byFile = @{}
foreach ($i in $script:Issues) {
    if (-not $byFile.ContainsKey($i.Path)) { $byFile[$i.Path] = @{ 'エラー' = 0; '警告' = 0; '情報' = 0 } }
    $byFile[$i.Path][$i.Level]++
}
$ngFiles = @($byFile.Keys | Where-Object { $byFile[$_]['エラー'] + $byFile[$_]['警告'] -gt 0 }).Count
$total = ("{0} ファイル中 {1} ファイルが要対応（エラー {2} 件 / 警告 {3} 件 / 情報 {4} 件）" -f $files.Count, $ngFiles,
    @($script:Issues | Where-Object Level -eq 'エラー').Count, @($script:Issues | Where-Object Level -eq '警告').Count, @($script:Issues | Where-Object Level -eq '情報').Count)

if ($OutXlsx) {
    $issueRows = New-Object System.Collections.Generic.List[object]
    foreach ($i in $sorted) {
        $detail = $i.Detail
        if ($Words -and $i.Item -eq '残っている文言') { $detail = @{ Marked = (Add-WordMark $detail) } }
        $row = @{ Values = @($i.File, $i.Level, $i.Category, $i.Item, $i.Location, $detail, $i.Path) }
        # 場所が無い指摘（ブック全体）もファイルが開けるよう、先頭シートの A1 にリンクする
        $sheet = $i.Sheet
        $cell = $i.Cell
        if (-not $cell) { $cell = 'A1' }
        if ($sheet -and $i.Path -notmatch '\.doc[xm]$') { $row.Link = @{ Column = 4; Path = $i.Path; Location = ("'{0}'!{1}" -f $sheet.Replace("'", "''"), $cell) } }
        else { $row.Link = @{ Column = 0; Path = $i.Path; Location = '' } }
        $issueRows.Add($row)
    }
    $fileRows = New-Object System.Collections.Generic.List[object]
    foreach ($entry in $files) {
        $c = $byFile[$entry.Info.FullName]
        if (-not $c) { $c = @{ 'エラー' = 0; '警告' = 0; '情報' = 0 } }
        $result = 'OK'
        if ($c['エラー'] + $c['警告'] -gt 0) { $result = '要対応' }
        $fileRows.Add(@{ Values = @($entry.Relative, $result, $c['エラー'], $c['警告'], $c['情報'], $entry.Info.FullName); Link = @{ Column = 0; Path = $entry.Info.FullName; Location = '' } })
    }
    $checkNames = [ordered]@{ View = '体裁'; Hidden = '隠れた内容'; Comment = 'コメント'; Revision = 'Word の変更履歴'; Word = '消し忘れの言葉'; Property = 'プロパティ（作成者など）'; Link = '外部リンクとリンク切れ'; Error = 'エラー値'; Macro = 'マクロ'; Print = '印刷'; Version = '版数'; Picture = '画像' }
    $fixedFiles = @($script:Fixes | Where-Object Result -eq '修正').Count
    $conditions = [ordered]@{
        '結果' = $total
        'チェックした場所' = $targetPlace.Places
        '中のフォルダ' = $(if ($targetPlace.HasFolder) { if ($NoRecurse) { 'チェックしていない' } else { 'チェックした' } })
        '確かめた項目' = @($checkNames.Keys | Where-Object { $checkSet.ContainsKey($_) } | ForEach-Object { $checkNames[$_] }) -join '、'
        '確かめていない項目' = @($checkNames.Keys | Where-Object { -not $checkSet.ContainsKey($_) } | ForEach-Object { $checkNames[$_] }) -join '、'
        '消し忘れとして探した言葉' = $(if ($checkSet.ContainsKey('Word') -and $PSBoundParameters.ContainsKey('Words')) { $Words })
        '残っていてもよい名前' = $AllowedNames
        '表示倍率' = $(if ($checkSet.ContainsKey('View')) { '{0}%' -f $Zoom })
        'ファイル名の決まり' = $FileNamePattern
        'ページ番号' = $(if ($RequirePageNumber) { '無いシートを知らせた' })
        'ヘッダー・フッターに要る文字' = $HeaderFooterText
        '改訂履歴のシートの名前' = $(if ($PSBoundParameters.ContainsKey('HistorySheet')) { $HistorySheet })
        '機械で直せる指摘' = $(if ($Fix) { '直した（{0} ファイル。結果は、直した後のもの）' -f $fixedFiles } else { '直していない' })
        '書き換える前のファイル' = $(if ($fixedFiles -gt 0) { $BackupDir })
    }
    try {
        Export-Workbook -FilePath $OutXlsx -Sheets @(
            @{
                Name = '指摘一覧'
                Columns = @(@{ Header = 'ファイル'; Width = 40 }, @{ Header = '区分'; Width = 7 }, @{ Header = '分類'; Width = 10 }, @{ Header = '項目'; Width = 16 },
                    @{ Header = '場所'; Width = 22 }, @{ Header = '内容'; Width = 70 }, @{ Header = 'フルパス'; Width = 60 })
                Rows = $issueRows
            },
            @{
                Name = 'ファイル別'
                Columns = @(@{ Header = 'ファイル'; Width = 50 }, @{ Header = '結果'; Width = 9 }, @{ Header = 'エラー'; Width = 8 }, @{ Header = '警告'; Width = 8 },
                    @{ Header = '情報'; Width = 8 }, @{ Header = 'フルパス'; Width = 60 })
                Rows = $fileRows
            }, (New-ConditionSheet $conditions))
    }
    catch {
        Write-Warning ("結果を保存できませんでした（同名のファイルを Excel で開いていませんか）: {0} : {1}" -f $OutXlsx, $_.Exception.Message)
        $OutXlsx = $null
    }
}

Write-Host ''
Write-Host $total
Write-SkippedNotice $unread '中身を読めないため、チェックしていない' $unreadHint
if ($OutXlsx) { Write-Host "結果を保存しました: $OutXlsx" }
if ($Fix) {
    $fixed = @($script:Fixes | Where-Object Result -eq '修正')
    if ($script:Fixes.Count -eq 0) { Write-Host '機械で直せる指摘はありませんでした' }
    foreach ($x in $script:Fixes) { Write-Host ('  {0}  {1}: {2}' -f $x.Result, $x.File, $x.Detail) }
    if ($fixed.Count -gt 0) {
        Write-Host ('{0} ファイルを直しました（上の件数は直したあとに残っている指摘です）' -f $fixed.Count)
        if ($BackupDir) { Write-Host "直す前のファイル: $BackupDir" }
        if ($renamed.Count -gt 0) { Write-Host ('  前に残したファイルと名前が同じため、上書きせずに番号を付けて残したもの: {0}' -f ($renamed -join '、')) }
    }
}

# .SYNOPSIS
#     Excel・Word ファイルを社外へ提出する前に、体裁の崩れ・消し忘れ・情報漏れ・壊れた箇所がないかをまとめて確認します。
#
# .DESCRIPTION
#     フォルダ配下の xlsx / xlsm を Excel を使わずに読み、次の項目をチェックします。ファイルは変更しません。
#
#       体裁       選択セルが A1 でない（シート全体などを選択したままも）、倍率が既定と違う、スクロールしたまま、
#                  先頭シートが表示されない、複数シートの選択（作業グループ）のまま、改ページプレビュー表示（情報）。
#                  ウィンドウ枠を固定したシートは、固定した行・列の直後（Ctrl+Home で移動するセル）を左上とみなす
#       消し忘れ   非表示シート、コメント（メモ）、TODO などの文言・仮の番号（E0xx・2026/xx/xx）、非表示の行・列とウィンドウ枠の固定で隠れた行・列（情報）
#       情報漏れ   作成者・最終更新者・会社名などのプロパティ、他ブックへの外部リンク、社内パスへのハイパーリンク
#                  （相対パスでチェックするフォルダの外を指すものも）
#       壊れ       エラー値（#REF! など）のセル、参照先が壊れた名前の定義、リンク切れ（リンク先のファイル・シート・名前の定義が無い
#                  セルや図形のリンク・HYPERLINK の数式・数式で参照しているほかのブック）
#       版数       表紙の版数・更新日と、改訂履歴の最後の行・ファイル名の版数の食い違い、改訂履歴の版数の逆戻り
#       印刷       印刷すると横がはみ出す、印刷範囲の外のデータ、ヘッダー／フッターのファイルの場所（&Z）や TODO、
#                  用紙のサイズ・向きがシートによって違う（情報）
#       画像       画像（スクリーンショット）の縦横比の崩れ、元の大きさの 150% 以上への拡大（印刷で粗くなる）、
#                  印刷範囲からのはみ出し、スクリーンショットの縮尺がシートによって違う（情報）
#       マクロ     VBA を含むブック（情報）
#
#     Word（.docx / .docm）は、Word を使わずに次の項目をチェックします（場所は「本文!段落 12」「本文!表 1 の 2 行目」のように示します）。
#
#       消し忘れ   変更履歴（挿入・削除・移動・書式の変更）と、変更履歴の記録がオンのまま（情報）、コメント、隠し文字、
#                  TODO などの文言（本文・ヘッダー・フッター・脚注）、蛍光ペン・取り消し線（情報）
#       情報漏れ   作成者・最終更新者・会社名などのプロパティ、社内パスへのハイパーリンク（相対パスも）、テンプレートの場所（情報）
#       壊れ       リンク切れ（リンク先のファイル・シート・しおりが無いリンク・目次・相互参照・貼り付けた画像や表）
#       マクロ     VBA を含む文書（情報）
#
#     結果は 1 指摘 1 行のオブジェクトで出力し、-OutXlsx で該当セルへのリンク付きの一覧に保存できます。
#     リンク切れは、URL（https: など）と、この PC から開けないサーバーやドライブを指すリンクは確かめません（開けない場所を指すリンクがあれば、情報として知らせます）。
#
#     区分は エラー（必ず直す）／警告（原則直す）／情報（意図どおりか確認する）の 3 つです。
#
#     -Fix を付けると、機械で直せる指摘（プロパティの個人名・会社名、ヘッダー／フッターのファイルの場所、
#     表示の状態。Word はプロパティだけ）を直してから、直したあとの状態で残っている指摘を出力します（このときだけファイルを書き換えます）。
#
# .PARAMETER Path
#     チェックするフォルダまたはファイル（複数指定可、ワイルドカード可）。
#
# .PARAMETER Check
#     チェックする項目。View（体裁）/ Hidden（非表示・隠し文字）/ Comment（コメント・蛍光ペン・取り消し線）/ Revision（Word の変更履歴）/
#     Word（残っている文言）/ Property（プロパティ）/ Link（外部リンク・リンク切れ・名前の定義・テンプレートの場所）/ Error（エラー値）/
#     Macro（マクロ）/ Print（印刷）/ Version（表紙と改訂履歴の版数）/ Picture（画像）。既定はすべて。
#
# .PARAMETER Words
#     消し忘れとして探す文言の正規表現（大文字小文字は区別しません）。
#     既定は TODO / TBD / FIXME / 要確認 / 要検討 / 要調整 / 未定 / 検討中 / 調整中 / 仮置き / （仮）/ （仮称）/ ここに記入 / あとで書く / 記載予定 /
#     XXX / ○○ / ●● / ×× / △△ / ？？ と、仮の番号や日付（E0xx / DTO-01-xx / 2026/xx/xx / 20xx年）。HTTP の 4xx・5xx は除きます
#
# .PARAMETER AllowedNames
#     プロパティに残っていてもよい名前の正規表現（例: 自社名や部署名）。一致するものは指摘しません。
#
# .PARAMETER Zoom
#     期待する表示倍率（%）。既定は 100。
#
# .PARAMETER FileNamePattern
#     ファイル名の命名規則の正規表現。一致しないファイルを警告します（例: '^[A-Z]{2}-\d{2}-\d{2}-\d{4}_.+\.xlsx$'）。
#
# .PARAMETER RequirePageNumber
#     ヘッダー／フッターにページ番号（&P）が無いシートを警告します。
#
# .PARAMETER HeaderFooterText
#     ヘッダー／フッターに必ず入れる文字の正規表現（例: '社外秘|Confidential'）。無いシートを警告します。
#
# .PARAMETER HistorySheet
#     版数のチェックで使う、改訂履歴のシート名の正規表現。既定は「改訂履歴|変更履歴|改版履歴|更新履歴|改訂記録」。
#     表紙は「表紙」という名前のシート、無ければ最初に表示されているシートです。
#
# .PARAMETER NoRecurse
#     サブフォルダをチェックしません。
#
# .PARAMETER Fix
#     機械で直せる指摘を直します。
#       プロパティ          作成者・最終更新者・会社名・管理者を消す（-AllowedNames に一致するものは残す）
#       ヘッダー／フッター  ファイルの場所（&Z）を消す（ファイル名 &F などはそのまま）
#       体裁                倍率・選択セル・表示位置・先頭シート・作業グループを直す（Reset-ExcelView.ps1 と同じ）
#     コメント・非表示シート・外部リンク・残っている文言など、内容が消える・変わるものは直しません。
#     読み取り専用のファイルは書き換えません。-WhatIf で直すファイルと項目を確かめられます。
#
# .PARAMETER BackupDir
#     -Fix で書き換える前のファイルを、このフォルダに同じ相対パスで残します（このフォルダの中のファイルはチェックしません）。
#     -Path に別々のフォルダ（ファイルならそのフォルダ）を指定したときは、そのフォルダの名前のフォルダ（同じ名前があれば「第1回 (2)」）に分けます。
#     前に残したファイルと名前が同じときは上書きせず、「見積書 (2).xlsx」のように番号を付けて残します。
#     このフォルダには印のファイル「書き換える前のファイル.txt」を置きます（設計書を読むツールは、印のあるフォルダを読みません）。
#
# .PARAMETER OutXlsx
#     結果を xlsx に保存します（指摘一覧・ファイル別・条件。場所をクリックすると該当セルが開きます）。
#     「条件」のシートに、日時・チェックした場所・確かめた項目などを残します。
#
# .EXAMPLE
#     .\Test-ExcelDeliverable.ps1 D:\提出物
#
# .EXAMPLE
#     # 自社名はプロパティに残っていてよいとし、結果を保存する
#     .\Test-ExcelDeliverable.ps1 D:\提出物 -AllowedNames '株式会社サンプル' -OutXlsx D:\提出前チェック.xlsx
#
# .EXAMPLE
#     # 体裁だけを確認する
#     .\Test-ExcelDeliverable.ps1 D:\提出物 -Check View
#
# .EXAMPLE
#     # 印刷と版数だけを、ページ番号と「社外秘」の表示も含めて確認する
#     .\Test-ExcelDeliverable.ps1 D:\提出物 -Check Print, Version -RequirePageNumber -HeaderFooterText '社外秘'
#
# .EXAMPLE
#     # 機械で直せる指摘を直す（直す前のファイルを残す）。まず -WhatIf で確かめる
#     .\Test-ExcelDeliverable.ps1 D:\提出物 -Fix -AllowedNames '株式会社サンプル' -BackupDir D:\直す前 -WhatIf
#
# .NOTES
#     要件: PowerShell 5.1 以降。Excel は不要です。同じフォルダに ExcelTools.psm1 と Search-Excel.ps1 が必要です。
