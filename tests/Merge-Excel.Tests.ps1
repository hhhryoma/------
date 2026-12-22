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
