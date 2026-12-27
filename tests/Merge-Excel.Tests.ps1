#     Merge-Excel.ps1 のテスト。ブックは tests\fixtures\merge（シート名・テーブル名・名前の定義が同じ 2 つのブック）と docs\design-sample

$MergeTool = Join-Path $script:ToolsDir 'Merge-Excel.ps1'
$mergeA = Join-Path $script:Fixtures 'merge/A.xlsx'
$mergeB = Join-Path $script:Fixtures 'merge/B.xlsx'
$designDir = Join-Path $script:RepoRoot 'docs/design-sample'

function Invoke-Merge {
    #     まとめて、まとめたシートの一覧（Items）と保存先（Out）、警告（Warnings）を返す
    param([hashtable] $Options)
    if (-not $Options.OutXlsx) { $Options.OutXlsx = Join-Path (New-TestDir) 'まとめ.xlsx' }
    $warnings = $null
    $items = @(& $MergeTool @Options -WarningVariable warnings 6>$null 3>$null)
    return [pscustomobject]@{ Items = $items; Out = $Options.OutXlsx; Warnings = (@($warnings | ForEach-Object { "$_" }) -join "`n") }
}

function Read-MergedBook {
    #     まとめたブックの全パーツ（パーツ名 → XmlDocument か文字列）と、シート名 → パーツ名。あわせて、ZIP の構成が正しいかを確かめる
    param([string] $Path)
    $parts = @{}
    $names = New-Object System.Collections.Generic.List[string]
    $fs = [System.IO.File]::OpenRead($Path)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
        foreach ($e in $zip.Entries) {
            $names.Add($e.FullName)
            if ($e.FullName -notmatch '\.(xml|rels|vml)$') { $parts[$e.FullName] = ''; continue }
            $sr = New-Object System.IO.StreamReader($e.Open())
            try { $text = $sr.ReadToEnd() } finally { $sr.Dispose() }
            if ($e.FullName -like '*.vml') { $parts[$e.FullName] = $text; continue }
            $doc = New-Object System.Xml.XmlDocument
            $doc.PreserveWhitespace = $true
            $doc.LoadXml($text)
            $parts[$e.FullName] = $doc
        }
    }
    finally { $fs.Dispose() }

    Assert-Equal $names.Count @($names | Sort-Object -Unique).Count 'パーツ名の重複'
    $types = $parts['[Content_Types].xml'].DocumentElement.ChildNodes
    $defaults = @($types | Where-Object { $_.LocalName -eq 'Default' } | ForEach-Object { $_.GetAttribute('Extension') })
    $overrides = @($types | Where-Object { $_.LocalName -eq 'Override' } | ForEach-Object { $_.GetAttribute('PartName').TrimStart('/') })
    Assert-Equal $overrides.Count @($overrides | Sort-Object -Unique).Count '種類の宣言の重複'
    Assert-Equal @() @($overrides | Where-Object { -not $parts.ContainsKey($_) }) '宣言だけあって無いパーツ'
    Assert-Equal @() @($names | Where-Object { $_ -ne '[Content_Types].xml' -and $overrides -notcontains $_ -and ($_ -like '*.xml' -or $defaults -notcontains ($_ -replace '^.*\.', '')) }) '種類の宣言が無いパーツ'
    $ids = @{}
    foreach ($n in @($names | Where-Object { $_ -like '*.rels' })) {
        $source = $n -replace '_rels/([^/]+)\.rels$', '$1'
        $ids[$source] = @{}
        foreach ($r in $parts[$n].DocumentElement.ChildNodes) {
            $target = $r.GetAttribute('Target')
            $ids[$source][$r.GetAttribute('Id')] = $target
            if ($r.GetAttribute('TargetMode') -eq 'External' -or $target.StartsWith('#')) { continue }
            Assert-True ($parts.ContainsKey($target.TrimStart('/'))) "$n のリンク先が無い: $target"
        }
    }
    # r:id などの指す先があるか
    foreach ($n in @($names | Where-Object { $_ -like 'xl/*.xml' })) {
        foreach ($a in $parts[$n].SelectNodes("//@*[namespace-uri()='http://schemas.openxmlformats.org/officeDocument/2006/relationships']")) {
            if ($a.Value) { Assert-True ($ids.ContainsKey($n) -and $ids[$n].ContainsKey($a.Value)) "$n の $($a.Name)=$($a.Value) の指す先が無い" }
        }
    }
    $sheets = [ordered]@{}
    foreach ($s in $parts['xl/workbook.xml'].GetElementsByTagName('sheet')) { $sheets[$s.GetAttribute('name')] = $ids['xl/workbook.xml'][$s.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')].TrimStart('/') }
    return [pscustomobject]@{ Parts = $parts; Sheets = $sheets; Rels = $ids }
}

function Get-MergedCell {
    #     シートのセル（c の要素）
    param($Book, [string] $Sheet, [string] $Cell)
    return $Book.Parts[$Book.Sheets[$Sheet]].SelectSingleNode("//*[local-name()='c'][@r='$Cell']")
}

function Get-MergedFormula {
    param($Book, [string] $Sheet, [string] $Cell)
    $f = (Get-MergedCell $Book $Sheet $Cell).SelectSingleNode("*[local-name()='f']")
    if ($f) { return $f.InnerText }
    return $null
}

function Get-MergedNodes {
    #     シートの要素の文字か属性の一覧
    param($Doc, [string] $Name, [string] $Attribute)
    return @($Doc.SelectNodes("//*[local-name()='$Name']") | ForEach-Object { if ($Attribute) { $_.GetAttribute($Attribute) } else { $_.InnerText } })
}

function Get-MergedStyle {
    #     セルの書式: フォント名・塗りつぶしの色・表示形式
    param($Book, [string] $Sheet, [string] $Cell)
    $styles = $Book.Parts['xl/styles.xml']
    $s = (Get-MergedCell $Book $Sheet $Cell).GetAttribute('s')
    if (-not $s) { $s = '0' }
    $at = { param([string] $Kind, [string] $Index) $styles.SelectNodes("/*/*[local-name()='$Kind']/*")[[int]$Index] }
    $xf = & $at 'cellXfs' $s
    $fill = (& $at 'fills' $xf.GetAttribute('fillId')).SelectSingleNode(".//*[local-name()='fgColor']")
    $format = $styles.SelectSingleNode("//*[local-name()='numFmt'][@numFmtId='$($xf.GetAttribute('numFmtId'))']")
    return [pscustomobject]@{
        Font = (& $at 'fonts' $xf.GetAttribute('fontId')).SelectSingleNode("*[local-name()='name']").GetAttribute('val')
        Fill = $(if ($fill) { $fill.GetAttribute('rgb') + $fill.GetAttribute('theme') } else { '' })
        Format = $(if ($format) { $format.GetAttribute('formatCode') } else { '' })
    }
}

Test-Case 'Merge-Excel: フォルダの設計書を 1 つにまとめ、目次に元のファイルとシートを残す' {
    $r = Invoke-Merge @{ Path = $designDir }
    Assert-Equal 39 $r.Items.Count 'まとめたシート'
    Assert-Equal '' $r.Warnings
    $book = Read-MergedBook $r.Out
    $names = @($book.Sheets.Keys)
    Assert-Equal @('目次', '1_表紙', '1_改訂履歴', '1_画面一覧', '1_画面遷移', '2_表紙') @($names[0..5])
    Assert-Equal @($r.Items | ForEach-Object { $_.Sheet }) @($names | Select-Object -Skip 1) 'シートの並びは、返した一覧と同じ'

    $index = $book.Parts[$book.Sheets['目次']]
    $cell = { param([string] $c) (Get-MergedCell $book '目次' $c).InnerText }
    Assert-Equal @('No', 'まとめたシート', '元のファイル', '元のシート', '状態', '元のファイルの更新日時', '元のファイルの場所', '引き継がなかったもの・変えたもの') @('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H' | ForEach-Object { & $cell "$($_)1" })
    Assert-Equal @('2', '2_表紙', 'DD02_画面設計書_SCR001_受注一覧.xlsx', '表紙', '表示') @('A6', 'B6', 'C6', 'D6', 'E6' | ForEach-Object { & $cell $_ })
    $source = Get-Item -LiteralPath (Join-Path $designDir 'DD02_画面設計書_SCR001_受注一覧.xlsx')
    Assert-Equal $source.FullName (& $cell 'G6') 'フルパス'
    $serial = [double]::Parse((& $cell 'F6'), [System.Globalization.CultureInfo]::InvariantCulture)
    Assert-True ([math]::Abs(([datetime]'1899-12-30').AddDays($serial).Subtract($source.LastWriteTime).TotalSeconds) -lt 2) '更新日時'
    $link = $index.SelectSingleNode("//*[local-name()='hyperlink'][@ref='B6']")
    Assert-Equal "'2_表紙'!A1" $link.GetAttribute('location') '目次からシートを開くリンク'

    # 元のブックと同じ文字が、同じセルにあるか
    $search = Join-Path $script:ToolsDir 'Search-Excel.ps1'
    $expected = @(& $search -Pattern '\S' -Path $source.FullName -Target Value 6>$null | ForEach-Object { '2_{0}/{1}/{2}' -f $_.Sheet, $_.Cell, $_.Text })
    $actual = @(& $search -Pattern '\S' -Path $r.Out -Target Value -SheetNamePattern '^2_' 6>$null | ForEach-Object { '{0}/{1}/{2}' -f $_.Sheet, $_.Cell, $_.Text })
    Assert-True ($expected.Count -gt 100) '元のセルを読めていない'
    Assert-Equal $expected $actual 'セルの文字'
}

Test-Case 'Merge-Excel: 数式・名前・テーブル・入力規則・グラフ・リンクを、新しいシート名に直す' {
    $r = Invoke-Merge @{ Path = @($mergeA, $mergeB) }
    Assert-Equal @('1_表紙', '1_一覧 表', "1_it's", '1_マスタ', '1_グラフ', '2_表紙', '2_一覧 表', "2_it's", '2_マスタ', '2_グラフ') @($r.Items | ForEach-Object { $_.Sheet })
    Assert-Equal @('表示', '表示', '表示', '非表示', '表示・グラフシート') @($r.Items | Select-Object -First 5 | ForEach-Object { $_.State })
    $book = Read-MergedBook $r.Out
    $f = { param([string] $c) Get-MergedFormula $book '2_表紙' $c }
    Assert-Equal "'2_一覧 表'!B2*2" (& $f 'C1')
    Assert-Equal "SUM('2_表紙:2_it''s'!B2)" (& $f 'C2') '複数のシートにまたがる範囲'
    Assert-Equal "'2_it''s'!A1&`"表紙!A1`"" (& $f 'C3') '文字列の中は変えない'
    Assert-Equal '税率_2*100' (& $f 'C4') 'ほかのブックと重なる名前'
    Assert-Match (& $f 'C5') '^SUM\(売上_2\[' 'ほかのブックと重なるテーブル'
    Assert-Equal "INDIRECT(`"'2_マスタ'!A1`")" (& $f 'C6') 'INDIRECT に書いたシート名'
    Assert-Equal "HYPERLINK(`"#'2_表紙'!A1`",`"先頭へ`")" (& $f 'C8')
    Assert-Equal "_xlfn.UNIQUE('2_マスタ'!A1:A3)" (& $f 'E1')
    Assert-Equal '1' (Get-MergedCell $book '2_表紙' 'E1').GetAttribute('cm') '動的配列数式の印'
    Assert-Equal '税率*100' (Get-MergedFormula $book '1_表紙' 'C4') '最初のブックの名前は変わらない'

    # シート名を文字で組み立てる数式・シート名を表示する数式は、値にする
    foreach ($c in @(@('C7', 'X'), @('C9', '[x]表紙'))) {
        Assert-Equal $null (& $f $c[0]) "$($c[0]) は値"
        Assert-Equal $c[1] (Get-MergedCell $book '2_表紙' $c[0]).InnerText
    }
    Assert-Match @($r.Items | Where-Object Sheet -eq '2_表紙')[0].Note '数式を値にした（シート名・ファイル名を文字で扱う数式、ピボットテーブルを読む数式）（2 か所）'
    Assert-Match @($r.Items | Where-Object Sheet -eq '2_表紙')[0].Note '名前の定義を変えた: 税率 → 税率_2'
    Assert-Match @($r.Items | Where-Object Sheet -eq '2_一覧 表')[0].Note 'テーブルの名前を変えた: 売上 → 売上_2'

    $names = @{}
    foreach ($n in $book.Parts['xl/workbook.xml'].GetElementsByTagName('definedName')) { $names[$n.GetAttribute('name') + '/' + $n.GetAttribute('localSheetId')] = $n.InnerText }
    Assert-Equal @("'1_マスタ'!`$A`$1:`$A`$3", "'2_マスタ'!`$A`$1:`$A`$3", '0.1', '0.2', '100') @($names['地域/'], $names['地域_2/'], $names['税率/'], $names['税率_2/'], $names['共通/'])
    Assert-True (-not $names.ContainsKey('共通_2/')) '中身が同じ定数の名前は、1 つにする'
    Assert-Equal "'2_表紙'!`$A`$1:`$H`$30" $names['_xlnm.Print_Area/6'] '印刷範囲（シートの番号も直す）'

    $table = $book.Parts[$book.Sheets['2_一覧 表']]
    Assert-Equal @("'2_マスタ'!`$A`$1:`$A`$3", '地域_2') (Get-MergedNodes $table 'formula1')
    Assert-True ((Get-MergedNodes $table 'formula') -contains "'2_マスタ'!`$B`$1") '条件付き書式'
    Assert-True (@($table.SelectNodes("//*[local-name()='sparkline']/*[local-name()='f']") | ForEach-Object { $_.InnerText }) -contains "'2_一覧 表'!B2:C2") 'スパークライン'
    $tables = @($book.Parts.Keys | Where-Object { $_ -like 'xl/tables/*' } | Sort-Object | ForEach-Object { $book.Parts[$_].DocumentElement })
    Assert-Equal @('1/売上', '2/売上_2') @($tables | ForEach-Object { '{0}/{1}' -f $_.GetAttribute('id'), $_.GetAttribute('displayName') })
    Assert-Match $tables[1].OuterXml "'2_マスタ'!\`$B\`$1" 'テーブルの計算列'
    $charts = @($book.Parts.Keys | Where-Object { $_ -like 'xl/charts/chart*.xml' } | Sort-Object)
    Assert-Equal @("'2_一覧 表'!`$B`$1", "'2_一覧 表'!`$A`$2:`$A`$4", "'2_一覧 表'!`$B`$2:`$B`$4") (Get-MergedNodes $book.Parts[$charts[2]] 'f')

    $cover = $book.Parts[$book.Sheets['2_表紙']]
    Assert-Equal "'2_一覧 表'!B2" $cover.SelectSingleNode("//*[local-name()='hyperlink'][@ref='A7']").GetAttribute('location')
    $drawing = $book.Rels[$book.Sheets['2_表紙']].Values | Where-Object { $_ -like '/xl/drawings/drawing*' }
    Assert-True ((Get-MergedNodes $book.Parts[$drawing.TrimStart('/')] 'sp' 'textlink') -contains "'2_一覧 表'!`$A`$2") '図形とセルのつながり'
    Assert-True (@($book.Rels[$drawing.TrimStart('/')].Values) -contains "#'2_マスタ'!A1") '図形のリンク'
}

Test-Case 'Merge-Excel: Excel 2007 の書き方のグラフは、省略されている設定を書き足して、元の見た目のまま写す' {
    # 省略した設定の意味は、ブックを作った Excel の版（docProps/app.xml の AppVersion）で変わる。まとめたブックは 2007 のものではない
    $root = New-TestDir
    $book = Join-Path $root '元/A.xlsx'
    New-Item -ItemType Directory -Path (Split-Path $book) | Out-Null
    Copy-Item -LiteralPath $mergeA -Destination $book
    $edit = {
        param($t)
        # 棒グラフの系列にデータラベル（値だけ。1 つは消してある）と近似曲線、折れ線と円のグラフを足す
        $labels = '<c:dLbls><c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl><c:dLbl><c:idx val="2"/><c:showCatName val="1"/></c:dLbl><c:showVal val="1"/></c:dLbls><c:trendline><c:trendlineType val="linear"/></c:trendline>'
        $ser = '<c:ser><c:idx val="{0}"/><c:order val="{0}"/>{1}<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser>'
        $more = '<c:lineChart><c:grouping val="standard"/>' + ($ser -f 1, '') + '<c:marker val="1"/><c:axId val="50010001"/><c:axId val="50010002"/></c:lineChart>' +
            '<c:pieChart>' + ($ser -f 2, '<c:dLbls><c:showPercent val="1"/></c:dLbls>') + '<c:firstSliceAng val="0"/></c:pieChart>'
        $t.Replace('</c:tx><c:cat>', '</c:tx>' + $labels + '<c:cat>').Replace('</c:barChart>', '</c:barChart>' + $more)
    }
    Edit-ZipText $book 'xl/charts/chart1.xml' $edit
    $chart = {
        $m = Read-MergedBook (Invoke-Merge @{ Path = $book }).Out
        $m.Parts['xl/charts/chart1.xml']
    }
    $chartNs = New-Object System.Xml.XmlNamespaceManager((New-Object System.Xml.NameTable))
    $chartNs.AddNamespace('c', 'http://schemas.openxmlformats.org/drawingml/2006/chart')
    $show = { param($Doc, $XPath) (@($Doc.SelectSingleNode($XPath, $chartNs).ChildNodes | ForEach-Object { $v = $_.GetAttribute('val'); $_.LocalName + $(if ($v) { '=' + $v } else { '' }) }) -join ' ') }

    $doc = & $chart
    $flags = 'showLegendKey=0 showVal={0} showCatName={1} showSerName=0 showPercent={2} showBubbleSize=0'
    Assert-Equal 'date1904=0 lang=en-US roundedCorners=0 chart printSettings' (& $show $doc '/c:chartSpace')
    Assert-Equal 'autoTitleDeleted=0 plotArea legend plotVisOnly=1 dispBlanksAs=gap showDLblsOverMax=0' (& $show $doc '//c:chart') '空のセルは、0 の点にせずに途切れさせる'
    Assert-Equal 'barDir=col grouping=clustered varyColors=0 ser axId=50010001 axId=50010002' (& $show $doc '//c:barChart')
    Assert-Equal 'idx=0 order=0 tx invertIfNegative=0 dLbls trendline cat val' (& $show $doc '//c:barChart/c:ser')
    Assert-Equal ('dLbl dLbl ' + ($flags -f 1, 0, 0)) (& $show $doc '//c:barChart//c:dLbls') 'ラベルは値だけ'
    Assert-Equal 'idx=1 delete=1' (& $show $doc '//c:dLbl[1]') '消したラベルには足さない'
    Assert-Equal ('idx=2 ' + ($flags -f 0, 1, 0)) (& $show $doc '//c:dLbl[2]')
    Assert-Equal 'trendlineType=linear dispRSqr=0 dispEq=0' (& $show $doc '//c:trendline')
    Assert-Equal 'grouping=standard varyColors=0 ser marker=1 smooth=0 axId=50010001 axId=50010002' (& $show $doc '//c:lineChart')
    Assert-Equal 'idx=1 order=1 val smooth=0' (& $show $doc '//c:lineChart/c:ser')
    Assert-Equal 'varyColors=0 ser firstSliceAng=0' (& $show $doc '//c:pieChart')
    Assert-Equal (($flags -f 0, 0, 1) + ' showLeaderLines=0') (& $show $doc '//c:pieChart//c:dLbls')
    Assert-Equal 'axId=50010001 scaling delete=0 axPos=b majorTickMark=out minorTickMark=none tickLblPos=nextTo crossAx=50010002 crosses=autoZero auto=1 lblAlgn=ctr lblOffset=100 noMultiLvlLbl=0' (& $show $doc '//c:catAx')
    Assert-Equal 'legendPos=r layout overlay=0' (& $show $doc '//c:legend')

    # あとの版の Excel やほかのソフトのブックは、書いてあるとおりに写す（どちらでも、足さなければ元と同じ意味になる）
    foreach ($version in @('<AppVersion>16.0300</AppVersion>', '<AppVersion>3.1</AppVersion>', '')) {
        Edit-ZipText $book 'docProps/app.xml' { param($t) ($t -replace '<AppVersion>[^<]*</AppVersion>', '').Replace('</Properties>', $version + '</Properties>') }
        $doc = & $chart
        Assert-Equal 'plotArea legend plotVisOnly=1' (& $show $doc '//c:chart') $version
        Assert-Equal 'dLbl dLbl showVal=1' (& $show $doc '//c:barChart//c:dLbls') $version
    }
}

Test-Case 'Merge-Excel: 書式・色・ヘッダー・コメントは元の見た目のまま写す' {
    $r = Invoke-Merge @{ Path = @($mergeA, $mergeB) }
    $book = Read-MergedBook $r.Out
    $a = Get-MergedStyle $book '1_表紙' 'A1'; $b = Get-MergedStyle $book '2_表紙' 'A1'
    Assert-Equal @('游ゴシック', 'FFFF0000') @($a.Font, $a.Fill)
    Assert-Equal @('Calibri', 'FF156082') @($b.Font, $b.Fill) 'テーマの色が違うブックの色は、固定の色にする'
    Assert-Equal @('"¥"#,##0;[Red]-#,##0', '#,##0.000"個"') @((Get-MergedStyle $book '1_表紙' 'B2').Format, (Get-MergedStyle $book '2_表紙' 'B2').Format) '同じ番号の表示形式'
    Assert-Equal 'Calibri' (Get-MergedStyle $book "2_it's" 'B2').Font '書式の指定が無いセルも、元の標準のフォントのまま'
    $strings = @($book.Parts['xl/sharedStrings.xml'].DocumentElement.ChildNodes)
    Assert-Equal 'ブック2の表紙' $strings[[int](Get-MergedCell $book '2_表紙' 'A1').InnerText].InnerText
    Assert-Equal '通常赤文字終わり' $strings[[int](Get-MergedCell $book '2_表紙' 'A5').InnerText].InnerText

    $rels = $book.Rels[$book.Sheets['2_表紙']]
    $drawing = $book.Parts[($rels.Values | Where-Object { $_ -like '/xl/drawings/drawing*' }).TrimStart('/')]
    Assert-True ((Get-MergedNodes $drawing 'srgbClr' 'val') -contains '156082') '図形のテーマの色'
    Assert-Equal @() @((Get-MergedNodes $drawing 'sp' 'macro') | Where-Object { $_ }) '図形のマクロ'
    Assert-Match $book.Parts[($rels.Values | Where-Object { $_ -like '/xl/comments*' }).TrimStart('/')].OuterXml 'コメント2'
    # コメントの枠・ボタンの番号は、シートどうしで重ならない
    $shapes = @($book.Parts.Keys | Where-Object { $_ -like '*.vml' } | ForEach-Object { [regex]::Matches($book.Parts[$_], '<v:shape id="(_x0000_s\d+)"') | ForEach-Object { $_.Groups[1].Value } })
    Assert-True ($shapes.Count -ge 6)
    Assert-Equal $shapes.Count @($shapes | Sort-Object -Unique).Count
    Assert-NotMatch ($book.Parts[@($book.Parts.Keys | Where-Object { $_ -like '*.vml' })[0]]) 'FmlaMacro'
    Assert-True ($book.Parts.ContainsKey('xl/featurePropertyBag/featurePropertyBag.xml')) 'セルのチェックボックス'

    Assert-Equal @('&LB.xlsx&C&12表紙&R&D') (Get-MergedNodes $book.Parts[$book.Sheets['2_表紙']] 'oddHeader') 'ファイル名とシート名は、元の名前の文字にする'
    Assert-Equal @('目次') @($book.Sheets.Keys | Where-Object { (Get-MergedNodes $book.Parts[$book.Sheets[$_]] 'sheetView' 'tabSelected') -contains '1' }) '選んだシートは目次だけ'
}

function New-MergeBook {
    #     スタイル・テーマ・シートの XML を指定して、シートが 2 枚（一覧・コード）のブックを作る
    param([string] $Path, [string] $Accent = 'FF0000', [string] $Minor = 'Minor A', [string] $Fonts, [string] $Colors = '', [string] $Sheet)
    New-SheetsBook $Path ([ordered]@{ '一覧' = @(, @('a')); 'コード' = @(, @('b')) })
    $main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    $scheme = @('dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink' | ForEach-Object { '<a:{0}><a:srgbClr val="{1}"/></a:{0}>' -f $_, $(if ($_ -eq 'accent1') { $Accent } else { '010203' }) }) -join ''
    Edit-ZipText $Path '[Content_Types].xml' { param($x) $x -replace '</Types>', '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>' }
    Edit-ZipText $Path 'xl/_rels/workbook.xml.rels' { param($x) $x -replace '</Relationships>', '<Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>' }
    Set-TestZipParts $Path @{
        'xl/theme/theme1.xml' = "<a:theme xmlns:a=`"http://schemas.openxmlformats.org/drawingml/2006/main`"><a:themeElements><a:clrScheme name=`"x`">$scheme</a:clrScheme><a:fontScheme name=`"x`"><a:majorFont><a:latin typeface=`"Major`"/></a:majorFont><a:minorFont><a:latin typeface=`"$Minor`"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"
        'xl/styles.xml' = "<styleSheet $main><fonts>$Fonts</fonts>" +
            '<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor theme="4"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor indexed="10"/></patternFill></fill></fills>' +
            '<borders><border/></borders><cellStyleXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
            '<cellXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0"/><xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0"/></cellXfs>' +
            "<cellStyles><cellStyle name=`"標準`" xfId=`"0`" builtinId=`"0`"/></cellStyles><dxfs><dxf><font><b/></font></dxf><dxf><fill><patternFill><bgColor rgb=`"FF$Accent`"/></patternFill></fill></dxf></dxfs>$Colors</styleSheet>"
        'xl/worksheets/sheet1.xml' = "<worksheet $main xmlns:x14=`"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main`" xmlns:xm=`"http://schemas.microsoft.com/office/excel/2006/main`">$Sheet</worksheet>"
    }
}

Test-Case 'Merge-Excel: 同じ書き方の書式でも、テーマ・色の並び・標準のフォント・番号の中身が違えば、別の書式にする' {
    $dir = New-TestDir
    $fonts = '<font><sz val="11"/><name val="F0"/></font><font><sz val="11"/><color theme="4"/><name val="F1"/></font><font><sz val="11"/><name val="F2"/><scheme val="minor"/></font>'
    $cells = '<sheetData><row r="1"><c r="A1" s="1"/><c r="B1" s="2"/></row></sheetData>'
    $palette = '<colors><indexedColors>' + ('<rgbColor rgb="00123456"/>' * 64) + '</indexedColors></colors>'
    New-MergeBook "$dir/1.xlsx" -Fonts $fonts -Sheet $cells
    New-MergeBook "$dir/2.xlsx" -Fonts $fonts -Sheet $cells
    New-MergeBook "$dir/3.xlsx" -Fonts $fonts -Sheet $cells -Accent '00FF00'
    New-MergeBook "$dir/4.xlsx" -Fonts $fonts -Sheet $cells -Colors $palette
    New-MergeBook "$dir/5.xlsx" -Fonts $fonts -Sheet $cells -Minor 'Minor B'
    New-MergeBook "$dir/6.xlsx" -Fonts ($fonts -replace 'F1', 'G1' -replace 'F2', 'G2') -Sheet $cells
    $r = Invoke-Merge @{ Path = @(1..6 | ForEach-Object { "$dir/$_.xlsx" }) }
    Assert-Equal '' $r.Warnings
    $book = Read-MergedBook $r.Out
    $styles = $book.Parts['xl/styles.xml']
    $look = {
        #     セルのフォント（名前・色・scheme）と塗りつぶしの色
        param([int] $No, [string] $Cell)
        $xf = $styles.SelectNodes("/*/*[local-name()='cellXfs']/*")[[int](Get-MergedCell $book "${No}_一覧" $Cell).GetAttribute('s')]
        $font = $styles.SelectNodes("/*/*[local-name()='fonts']/*")[[int]$xf.GetAttribute('fontId')]
        $fill = $styles.SelectNodes("/*/*[local-name()='fills']/*")[[int]$xf.GetAttribute('fillId')]
        $list = @($font.SelectSingleNode("*[local-name()='name']").GetAttribute('val'))
        foreach ($n in $font.SelectNodes("*[local-name()='color']")) { $list += @($n.Attributes | ForEach-Object { $_.Name + '=' + $_.Value }) }
        if ($font.SelectSingleNode("*[local-name()='scheme']")) { $list += 'scheme' }
        foreach ($n in $fill.SelectNodes(".//*[local-name()='fgColor']")) { $list += @($n.Attributes | ForEach-Object { $_.Name + '=' + $_.Value }) }
        return $list -join ' / '
    }
    foreach ($no in 1, 2) { Assert-Equal @('F1 / theme=4 / theme=4', 'F2 / scheme / indexed=10') @((& $look $no 'A1'), (& $look $no 'B1')) "$no" }
    Assert-Equal @('F1 / rgb=FF00FF00 / rgb=FF00FF00', 'F2 / scheme / indexed=10') @((& $look 3 'A1'), (& $look 3 'B1')) 'テーマの色が違うブック'
    Assert-Equal @('F1 / theme=4 / theme=4', 'F2 / scheme / rgb=FF123456') @((& $look 4 'A1'), (& $look 4 'B1')) '色の並びが違うブック'
    Assert-Equal @('F1 / theme=4 / theme=4', 'F2 / indexed=10') @((& $look 5 'A1'), (& $look 5 'B1')) '標準のフォントが違うブック'
    Assert-Equal @('G1 / theme=4 / theme=4', 'G2 / scheme / indexed=10') @((& $look 6 'A1'), (& $look 6 'B1')) 'xf の番号は同じで、指すフォントが違うブック'
}

Test-Case 'Merge-Excel: セルのチェックボックスは、その設定があるブックのセルだけに引き継ぐ' {
    $dir = New-TestDir
    $bag = 'xl/featurePropertyBag/featurePropertyBag.xml'
    Copy-Item -LiteralPath $mergeA, $mergeB -Destination $dir
    Copy-Item -LiteralPath $mergeB -Destination "$dir/C.xlsx"
    # C は、書式の書き方は B と同じで、チェックボックスの設定が無い
    Edit-ZipText "$dir/C.xlsx" 'xl/_rels/workbook.xml.rels' { param($x) $x -replace '<Relationship [^>]*FeaturePropertyBag[^>]*/>', '' }
    $r = Invoke-Merge @{ Path = @("$dir/A.xlsx", "$dir/B.xlsx", "$dir/C.xlsx") }
    $book = Read-MergedBook $r.Out
    Assert-True $book.Parts.ContainsKey($bag)
    $xfs = $book.Parts['xl/styles.xml'].SelectNodes("/*/*[local-name()='cellXfs']/*")
    $count = { param([int] $No) $n = 0; foreach ($name in @($book.Sheets.Keys)) { if ($name -like "${No}_*") { foreach ($c in $book.Parts[$book.Sheets[$name]].SelectNodes("//*[local-name()='c'][@s]")) { if ($xfs[[int]$c.GetAttribute('s')].OuterXml -match 'xfComplement') { $n++ } } } }; $n }
    Assert-True ((& $count 2) -gt 0) 'B のチェックボックス'
    Assert-Equal 0 (& $count 3) 'C のチェックボックス'
}

Test-Case 'Merge-Excel: シートの設定（書式の番号・コントロール・拡張の入力規則など）を、2 つ目のブックでも書き換える' {
    $dir = New-TestDir
    $sheet = '<sheetPr codeName="Sheet1"/><sheetViews><sheetView workbookViewId="0"><pivotSelection pivot="1"/></sheetView></sheetViews><cols><col min="1" max="1" width="10" style="1"/></cols>' +
        '<sheetData><row r="1" s="2"><c r="A1" t="inlineStr"><is><t>a</t><phoneticPr fontId="1"/></is></c></row></sheetData><phoneticPr fontId="1"/>' +
        '<conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="1" priority="1"><formula>コード!$A$1=1</formula></cfRule></conditionalFormatting>' +
        '<controls><control shapeId="1025" name="b"><controlPr macro="[0]!x" linkedCell="コード!$A$1"/></control></controls>' +
        '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>コード!$A$1:$A$2</xm:f></x14:formula1><xm:sqref>A1</xm:sqref></x14:dataValidation></x14:dataValidations></ext><ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"><x14:slicerList/></ext></extLst>'
    New-MergeBook "$dir/1.xlsx" -Fonts '<font><sz val="11"/><name val="F0"/></font><font><sz val="6"/><name val="R1"/></font><font/>' -Sheet $sheet
    New-MergeBook "$dir/2.xlsx" -Fonts '<font><sz val="11"/><name val="F0"/></font><font><sz val="6"/><name val="R2"/></font><font/>' -Sheet $sheet -Accent '00FF00'
    $book = Read-MergedBook (Invoke-Merge @{ Path = @("$dir/1.xlsx", "$dir/2.xlsx") }).Out
    $styles = $book.Parts['xl/styles.xml']
    $ids = @()
    foreach ($no in 1, 2) {
        $doc = $book.Parts[$book.Sheets["${no}_一覧"]]
        Assert-Equal 0 $doc.SelectNodes('//@codeName | //@pivot | //@macro').Count "$no のマクロの名前・ピボットの印"
        Assert-Equal @("'${no}_コード'!`$A`$1:`$A`$2") (Get-MergedNodes $doc 'f') "$no の拡張の入力規則"
        Assert-Equal @("'${no}_コード'!`$A`$1=1") (Get-MergedNodes $doc 'formula') "$no の条件付き書式"
        Assert-Equal @("'${no}_コード'!`$A`$1") (Get-MergedNodes $doc 'controlPr' 'linkedCell') "$no のコントロール"
        Assert-Equal 1 @(Get-MergedNodes $doc 'ext').Count "$no のスライサーの拡張"
        $ids += [int]@(Get-MergedNodes $doc 'control' 'shapeId')[0]
        $dxf = $styles.SelectNodes("/*/*[local-name()='dxfs']/*")[[int]@(Get-MergedNodes $doc 'cfRule' 'dxfId')[0]]
        Assert-Match $dxf.OuterXml @('', 'FFFF0000', 'FF00FF00')[$no] "$no の条件付き書式の書式"
        foreach ($i in (Get-MergedNodes $doc 'phoneticPr' 'fontId')) { Assert-Match $styles.SelectNodes("/*/*[local-name()='fonts']/*")[[int]$i].OuterXml "R$no" "$no のふりがなのフォント" }
        Assert-Equal 2 @(Get-MergedNodes $doc 'phoneticPr').Count
        $column = $styles.SelectNodes("/*/*[local-name()='cellXfs']/*")[[int]@(Get-MergedNodes $doc 'col' 'style')[0]]
        Assert-Match $styles.SelectNodes("/*/*[local-name()='fonts']/*")[[int]$column.GetAttribute('fontId')].OuterXml "R$no" "$no の列の書式"
    }
    Assert-Equal 2 @($ids | Sort-Object -Unique).Count 'コントロールの番号は、ブックどうしで重ならない'
}

Test-Case 'Merge-Excel: 外部参照とスレッド形式のコメントは引き継ぎ、ピボットテーブルは値だけにする' {
    $out = Join-Path (New-TestDir) 'まとめ.xlsx'
    $r = Invoke-Merge @{ Path = @($mergeA, $mergeB); OutXlsx = $out }
    $book = Read-MergedBook $out
    Assert-Equal "[1]Data!`$A`$1+'[1]My Sheet'!B2" (Get-MergedFormula $book "2_it's" 'A5')
    $target = @($book.Rels['xl/externalLinks/externalLink1.xml'].Values)[0]
    Assert-Match $target '^(file:///|\.\./).*fixtures/merge/other%20book\.xlsx$|^file:///.*fixtures\\merge\\other%20book\.xlsx$' '元のブックのフォルダからの相対パスを直す'
    Assert-Equal $null (Get-MergedFormula $book "2_it's" 'B5') 'GETPIVOTDATA は値'
    Assert-Equal '9' (Get-MergedCell $book "2_it's" 'B5').InnerText
    Assert-Equal '' (Get-MergedCell $book "2_it's" 'D5').GetAttribute('vm')
    Assert-Equal @() @($book.Parts.Keys | Where-Object { $_ -like '*pivot*' })
    Assert-Match $book.Parts['xl/persons/person.xml'].OuterXml '山田'
    Assert-Equal 1 @($book.Parts.Keys | Where-Object { $_ -like 'xl/threadedComments/*' }).Count
    $note = @($r.Items | Where-Object Sheet -eq "2_it's")[0].Note
    Assert-Match $note 'ピボットテーブルは、値だけの表にした'
    Assert-Match $note 'セルの中に配置した画像を引き継げない'
    $row = 2 + [array]::IndexOf(@($r.Items | ForEach-Object { $_.Sheet }), "2_it's")
    Assert-Match (Get-MergedCell $book '目次' "H$row").InnerText 'ピボットテーブルは、値だけの表にした' '目次にも書く'
}

Test-Case 'Merge-Excel: まとめていないシートを参照する数式・グラフ・設定は、値にするか除く' {
    $r = Invoke-Merge @{ Path = @($mergeA, $mergeB); SheetNameExclude = '^(マスタ|一覧 表)$' }
    Assert-Equal @('1_表紙', "1_it's", '1_グラフ', '2_表紙', "2_it's", '2_グラフ') @($r.Items | ForEach-Object { $_.Sheet })
    $book = Read-MergedBook $r.Out
    foreach ($sheet in @('1_表紙', '2_表紙')) {
        foreach ($c in @('C1', 'C2', 'C5', 'C6', 'E1')) { Assert-Equal $null (Get-MergedFormula $book $sheet $c) "$sheet $c" }
    }
    Assert-Equal @('20', '60', '40', '120') @((Get-MergedCell $book '1_表紙' 'C1').InnerText, (Get-MergedCell $book '1_表紙' 'C5').InnerText, (Get-MergedCell $book '2_表紙' 'C1').InnerText, (Get-MergedCell $book '2_表紙' 'C5').InnerText) '値は残る'
    Assert-Equal '税率_2*100' (Get-MergedFormula $book '2_表紙' 'C4') 'まとめたものだけで計算できる数式は残る'
    Assert-Equal @() @($book.Parts['xl/workbook.xml'].GetElementsByTagName('definedName') | Where-Object { $_.GetAttribute('name') -like '地域*' }) '無いシートを指す名前'
    $chart = $book.Parts['xl/charts/chart1.xml']
    Assert-Equal @() (Get-MergedNodes $chart 'f')
    Assert-Equal @('5', '6', '7') @($chart.SelectNodes("//*[local-name()='val']/*[local-name()='numLit']/*[local-name()='pt']") | ForEach-Object { $_.InnerText }) 'グラフの値'
    Assert-Equal '東京' $chart.SelectSingleNode("//*[local-name()='ser']/*[local-name()='tx']/*[local-name()='v']").InnerText '系列名'
    Assert-Equal $null $book.Parts[$book.Sheets['1_表紙']].SelectSingleNode("//*[local-name()='hyperlink'][@ref='A7']") '無いシートへのリンク'
    $note = @($r.Items)[0].Note
    Assert-Match $note '数式を値にした（まとめていないシートを参照）（5 か所）'
    Assert-Match $note 'リンクを除いた'

    # 一覧だけをまとめると、入力規則・条件付き書式は除き、テーブルは残る
    $r = Invoke-Merge @{ Path = $mergeB; SheetNamePattern = '^一覧' }
    $book = Read-MergedBook $r.Out
    $doc = $book.Parts[$book.Sheets['1_一覧 表']]
    Assert-Equal 0 @(Get-MergedNodes $doc 'dataValidations').Count '入力規則の入れ物も残さない'
    Assert-Equal @('dataBar') @($doc.SelectNodes("/*/*[local-name()='conditionalFormatting']/*") | ForEach-Object { $_.GetAttribute('type') })
    Assert-Match $r.Items[0].Note '入力規則を除いた（まとめていないシートを参照）（2 か所）'
    Assert-Match $r.Items[0].Note '条件付き書式を除いた'
}

Test-Case 'Merge-Excel: 長いシート名は 31 文字に切り、同じ名前にならないようにする。-SkipHiddenSheets・番号の付け方' {
    $dir = New-TestDir
    $long = 'あ' * 31
    New-SheetsBook (Join-Path $dir 'b.xlsx') ([ordered]@{ $long = @(@('a'), @('1')); (('あ' * 30) + 'い') = @(@('b'), @('2')); 'x' = @(@('c'), @('3')) })
    $r = Invoke-Merge @{ Path = (Join-Path $dir 'b.xlsx') }
    Assert-Equal @(('1_' + 'あ' * 29), ('1_' + 'あ' * 27 + '~2'), '1_x') @($r.Items | ForEach-Object { $_.Sheet })
    Assert-Equal $long $r.Items[0].SourceSheet '元の名前は切らない'
    [void](Read-MergedBook $r.Out)

    $r = Invoke-Merge @{ Path = @($mergeB, $mergeA); SkipHiddenSheets = $true }
    Assert-Equal @('B.xlsx', 'A.xlsx') @($r.Items | ForEach-Object { $_.SourceFile } | Select-Object -Unique) '指定した順'
    Assert-Equal @() @($r.Items | Where-Object { $_.SourceSheet -eq 'マスタ' })
}

Test-Case 'Merge-Excel: 読めないファイル・前にまとめたブックは除き、ほかをまとめる' {
    $dir = New-TestDir
    $sub = Join-Path $dir 'sub'
    New-Item -ItemType Directory -Path $sub | Out-Null
    Copy-Item -LiteralPath $mergeA -Destination (Join-Path $dir 'A.xlsx')
    Copy-Item -LiteralPath $mergeB -Destination (Join-Path $sub 'C.xlsx')
    Copy-Item -LiteralPath $mergeB -Destination (Join-Path $dir 'B壊れたシート.xlsx')
    Edit-ZipText (Join-Path $dir 'B壊れたシート.xlsx') 'xl/worksheets/sheet3.xml' { param($t) $t.Replace('</sheetData>', '</sheetDat>') }
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'deliverable/encrypted.xlsx') -Destination (Join-Path $dir 'パスワード.xlsx')
    Copy-Item -LiteralPath $mergeA -Destination (Join-Path $dir '~$A.xlsx')
    [System.IO.File]::WriteAllText((Join-Path $dir 'old.xls'), 'x')
    [System.IO.File]::WriteAllText((Join-Path $dir 'memo.txt'), 'x')
    $out = Join-Path $dir 'まとめ.xlsx'
    $first = Invoke-Merge @{ Path = $dir; OutXlsx = $out; NoExcel = $true }
    Assert-Equal @('A.xlsx', 'sub/C.xlsx') @($first.Items | ForEach-Object { ConvertTo-Slash $_.SourceFile } | Select-Object -Unique)
    Assert-Equal @(1, 2) @($first.Items | ForEach-Object { $_.No } | Select-Object -Unique) '番号は、まとめたブックで続ける'
    Assert-Equal 10 $first.Items.Count
    Assert-Match $first.Warnings '読めないところがあるので、まとめません: .*B壊れたシート\.xlsx'
    Assert-Match $first.Warnings '開けないので、まとめません（壊れているか、パスワードが付いています）: .*パスワード\.xlsx(\n|$)'
    Assert-Match $first.Warnings '\.xls は Excel が無いと読めないので'
    $book = Read-MergedBook $out
    Assert-Equal 11 $book.Sheets.Count '壊れたブックの書きかけのシートを残さない'
    # まとめなかったファイルは、目次の終わりに理由と一緒に書く
    $skipped = @(12..15 | ForEach-Object { $r = $_; @('B', 'C', 'H' | ForEach-Object { (Get-MergedCell $book '目次' "$_$r").InnerText }) -join '|' })
    Assert-Match $skipped[0] '^（まとめていません）\|old\.xls\|\.xls は Excel が無いと読めないので'
    Assert-Match $skipped[1] '^（まとめていません）\|パスワード\.xlsx\|開けないので、まとめません（壊れているか'
    Assert-Match $skipped[2] '^（まとめていません）\|B壊れたシート\.xlsx\|読めないところがあるので'
    Assert-Equal '||' $skipped[3]
    Assert-Equal (Get-MergedCell $book '目次' 'F2').GetAttribute('s') (Get-MergedCell $book '目次' 'F12').GetAttribute('s') '更新日時の書式'
    Assert-Equal @() @(Get-ChildItem -LiteralPath $dir -Filter '*~tmp*') '途中のファイル'

    # もう一度: 保存先のブックは入れない。別の名前で残っている、前にまとめたブックも入れない
    Copy-Item -LiteralPath $out -Destination (Join-Path $dir 'まとめ_前回.xlsx')
    $second = Invoke-Merge @{ Path = $dir; OutXlsx = $out; NoExcel = $true; NoRecurse = $true }
    Assert-Equal @('A.xlsx') @($second.Items | ForEach-Object { $_.SourceFile } | Select-Object -Unique)
    Assert-Match $second.Warnings '前にまとめたブックなので、まとめません: .*まとめ_前回\.xlsx'
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -Force -DisableNameChecking
    Assert-Equal 'Merge-Excel.ps1 の出力' (Get-ToolOutputKind $out) '設計書を読むツールが読まない印'
}

Test-Case 'Merge-Excel: 保存先・入力の誤りはエラーにし、元のファイルを変えない' {
    $dir = New-TestDir
    $a = Join-Path $dir 'A[1].xlsx'
    Copy-Item -LiteralPath $mergeA -Destination $a
    $before = [System.BitConverter]::ToString([System.IO.File]::ReadAllBytes($a))
    Assert-Throws { & $MergeTool -Path $a -OutXlsx $a 6>$null } '保存先と同じファイル'
    Assert-Throws { & $MergeTool -Path $a -OutXlsx (Join-Path $dir 'x.xlsm') 6>$null } '\.xlsx のファイル'
    Assert-Throws { & $MergeTool -Path (Join-Path $dir '無い.xlsx') -OutXlsx (Join-Path $dir 'x.xlsx') 6>$null 3>$null } 'まとめる Excel のファイルがありません'
    Assert-Throws { & $MergeTool -Path $a -OutXlsx (Join-Path $dir 'x.xlsx') -SheetNamePattern '無いシート' 6>$null 3>$null } 'まとめられる Excel のファイルがありませんでした'
    Assert-Equal @('A[1].xlsx') @(Get-ChildItem -LiteralPath $dir | ForEach-Object { $_.Name }) '失敗したときは、保存先のファイルを作らない'
    $r = Invoke-Merge @{ Path = $a; OutXlsx = (Join-Path (Join-Path $dir '新しいフォルダ') 'まとめ.xlsx') }
    Assert-Equal 5 $r.Items.Count '[ ] を含む名前・無いフォルダへの保存'
    Assert-Equal $before ([System.BitConverter]::ToString([System.IO.File]::ReadAllBytes($a)))
}

Test-Case 'Merge-Excel: Get-Help でヘルプが表示される' {
    $h = Get-Help $MergeTool
    Assert-Match $h.Synopsis '1 つのブックにまとめます'
    Assert-True (@($h.parameters.parameter).Count -ge 7)
}
