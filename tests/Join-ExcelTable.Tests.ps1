#     Join-ExcelTable.ps1 のテスト（同じ形の一覧の行を 1 つの表につなげる）

$JoinTool = Join-Path $script:ToolsDir 'Join-ExcelTable.ps1'

function Invoke-Join {
    #     つなげて、行（Rows）・行の値を | でつないだ文字列（Lines）・画面の表示と警告（Text）を返す
    param([hashtable] $Options)
    $output = @(& $JoinTool @Options 6>&1 3>&1)
    $rows = @($output | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] -and $_ -isnot [System.Management.Automation.WarningRecord] })
    return [pscustomobject]@{
        Rows = $rows
        Lines = @($rows | ForEach-Object { @($_.PSObject.Properties | ForEach-Object { "$($_.Value)" }) -join '|' })
        Text = (@($output | Where-Object { $_ -is [System.Management.Automation.InformationRecord] -or $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { "$_" }) -join "`n")
    }
}

function New-ListBook {
    #     行の配列をそのままの位置に書いたブック。Sheets: @{ シート名 = @(行の配列, ...) }。Merges: シートの番号 → 結合する範囲
    param([string] $Path, $Sheets, [hashtable] $Merges = @{})
    New-SheetsBook $Path $Sheets
    foreach ($n in $Merges.Keys) {
        $xml = '<mergeCells>' + (@($Merges[$n] | ForEach-Object { '<mergeCell ref="{0}"/>' -f $_ }) -join '') + '</mergeCells>'
        Edit-ZipText $Path "xl/worksheets/sheet$n.xml" { param($t) $t -replace '(<autoFilter[^>]*/>)', ('$1' + $xml) }
    }
}

Test-Case 'Join-ExcelTable: 列の順番・表記・足した列が違っても、見出しでそろえて 1 つの表にし、元のファイル・シート・行を付ける' {
    $dir = New-TestDir
    New-ListBook (Join-Path $dir 'a_田中.xlsx') ([ordered]@{ '課題一覧' = @(
                @('課題管理表', '', '', '', '', ''), @('担当', '田中', '更新日', [datetime]'2026-12-01', '', ''), @('', '', '', '', '', ''),
                @('No', '件名', '状態', '期限', '工数(h)', '備考'),
                @(1.0, 'ログインできない', '対応中', [datetime]'2026-12-05', 3.5, '001'), @(2.0, '帳票がずれる', '完了', [datetime]'2026-12-08', 1200.0, "2 行の`n備考"), @(3.0, '', '', '', '', '')) })
    New-ListBook (Join-Path $dir 'b_鈴木.xlsx') ([ordered]@{
            '表紙' = @(@('文書名', '課題'), @('作成者', '鈴木'))
            '課題 (12月)' = @(@('Ｎｏ．', '件 名', '優先度', '期限', '状態', "工数`n（ｈ）"), @(1.0, '検索が遅い', '高', [datetime]'2026-12-20', '未着手', 8.0)) })
    New-ListBook (Join-Path $dir 'c_無関係.xlsx') ([ordered]@{ 'メモ' = @(@('メモ', ''), @('ここには一覧がない', '')) })
    $out = Join-Path $dir '結果/まとめ.xlsx'
    $r = Invoke-Join @{ Path = $dir; OutXlsx = $out }
    Assert-Equal @('元ファイル', '元シート', '元の行', 'No', '件名', '優先度', '状態', '期限', '工数(h)', '備考') @($r.Rows[0].PSObject.Properties | ForEach-Object { $_.Name }) '足した列は、左にある列の右に入る'
    Assert-Equal @(
        'a_田中.xlsx|課題一覧|5|1|ログインできない||対応中|2026/12/05|3.5|001',
        "a_田中.xlsx|課題一覧|6|2|帳票がずれる||完了|2026/12/08|1200|2 行の`n備考",
        'b_鈴木.xlsx|課題 (12月)|2|1|検索が遅い|高|未着手|2026/12/20|8|') $r.Lines
    Assert-Match $r.Text '2 ファイル・2 個の表の 3 行を、1 つの表につなげました'
    Assert-Match $r.Text '表をつなげなかったファイルが 1 件あります: c_無関係\.xlsx'

    $sheet = Read-XlsxSheet $out
    Assert-Equal @('まとめた表', '読み取り結果') $sheet.Sheets
    Assert-Equal @('元ファイル', '元シート', '元の行', 'No') @('A', 'B', 'C', 'D' | ForEach-Object { $sheet.Rows[1][$_] })
    Assert-Equal '46361' $sheet.Rows[2]['H'] '日付は日付のセル（シリアル値）'
    Assert-Equal @("'課題一覧'!A5", "'課題一覧'!A6", "'課題 (12月)'!A2") @($sheet.Links | ForEach-Object { $_.Location }) '元のファイルの行へのリンク'
    $log = Read-XlsxSheet $out 2
    Assert-Equal @('a_田中.xlsx', '課題一覧', '4', '2', '優先度', '備考', '番号だけの行を 1 行除いた') @('A', 'B', 'C', 'D', 'E', 'F', 'G' | ForEach-Object { $log.Rows[2][$_] })
    Assert-Equal @('b_鈴木.xlsx', '備考', '優先度') @('A', 'E', 'F' | ForEach-Object { $log.Rows[3][$_] })
    Assert-Equal @('c_無関係.xlsx', '0', 'つなげる形の表がありません') @('A', 'D', 'G' | ForEach-Object { $log.Rows[4][$_] })
    Assert-Equal (Join-Path $dir 'a_田中.xlsx') $log.Rows[2]['I'] '元のファイルの場所'

    # 前につなげた結果・Merge-Excel でまとめたブックは、フォルダの中にあっても読まない
    Copy-Item -LiteralPath $out -Destination (Join-Path $dir 'd_前回.xlsx')
    $null = & (Join-Path $script:ToolsDir 'Merge-Excel.ps1') -Path (Join-Path $dir 'a_田中.xlsx') -OutXlsx (Join-Path $dir 'e_まとめ.xlsx') 6>$null
    $again = Invoke-Join @{ Path = $dir; OutXlsx = $out }
    Assert-Equal $r.Lines $again.Lines
    Assert-Match $again.Text '前にまとめたブックなので、まとめません: .*d_前回\.xlsx'
    Assert-Match $again.Text '前にまとめたブックなので、まとめません: .*e_まとめ\.xlsx'
}

Test-Case 'Join-ExcelTable: 月ごとのシートの 2 行の見出し・「■」のグループ・空の行・合計・縦の結合を読む' {
    $path = Join-Path (New-TestDir) '進捗.xlsx'
    $rows = @(
        @('No', '作業', '予定', '', '実績', '', '備考', '備考'), @('', '', '開始', '終了', '開始', '終了', '', ''),
        @('■設計', '', '', '', '', '', '', ''),
        @(1.0, '画面設計', [datetime]'2026-10-01', [datetime]'2026-10-05', [datetime]'2026-10-01', '', 'x', 'y'), @('', '', [datetime]'2026-10-06', [datetime]'2026-10-07', '', '', 'レビュー', ''),
        @('■製造', '', '', '', '', '', '', ''),
        @(1.0, '画面製造', [datetime]'2026-10-12', [datetime]'2026-10-20', '', '', '', ''), @('', '', '', '', '', '', '', ''),
        @(2.0, '帳票製造', '未定', '', '', '', '', ''), @('', '合　計', 3.0, '', '', '', '', ''), @('※ 予定は仮', '', '', '', '', '', '', ''), @('', '', '', '', '', '', '', ''),
        @('区分', '意味', '説明', '', '', '', '', ''), @('A', '必ず', 'ある', '', '', '', '', ''))
    $merges = @('A1:A2', 'B1:B2', 'C1:D1', 'E1:F1', 'G1:G2', 'H1:H2', 'A4:A5', 'B4:B5')
    New-ListBook $path ([ordered]@{ '10月' = $rows; '11月' = $rows }) @{ 1 = $merges; 2 = $merges }
    $out = Join-Path (New-TestDir) 'まとめ.xlsx'
    $r = Invoke-Join @{ Path = $path; OutXlsx = $out }
    Assert-Equal @('No', '作業', '予定 開始', '予定 終了', '実績 開始', '実績 終了', '備考', '備考_2') @($r.Rows[0].PSObject.Properties | Select-Object -Skip 3 | ForEach-Object { $_.Name })
    $expected = @('4|1|画面設計|2026/10/01|2026/10/05|2026/10/01||x|y', '5|1|画面設計|2026/10/06|2026/10/07|||レビュー|', '7|1|画面製造|2026/10/12|2026/10/20||||', '9|2|帳票製造|未定|||||')
    Assert-Equal @(@($expected | ForEach-Object { "進捗.xlsx|10月|$_" }) + @($expected | ForEach-Object { "進捗.xlsx|11月|$_" })) $r.Lines '下にある別の表は入れない'
    Assert-Match $r.Text "ほかの形の表: 2 個・2 行（見出し: 区分・意味・説明 …）。つなげるなら -Header '区分', '意味', '説明'"
    Assert-NotMatch $r.Text '続きか分からず' '下の別の表は、読まなかった行として知らせない'
    Assert-Equal '合計の行を 1 行除いた、注記の行を 1 行除いた' (Read-XlsxSheet $out 2).Rows[2]['G']

    $r = Invoke-Join @{ Path = $path; Header = @('区分', '意味'); SheetNamePattern = '10月' }
    Assert-Equal @('進捗.xlsx|10月|14|A|必ず|ある') $r.Lines '-Header と -SheetNamePattern'
    $r = Invoke-Join @{ Path = $path; Header = @('予定 開始', '作業'); SheetNameExclude = '10月' }
    Assert-Equal @($expected | ForEach-Object { "進捗.xlsx|11月|$_" }) $r.Lines '2 行の見出しを -Header で指定する'
}

Test-Case 'Join-ExcelTable: くり返した見出しは飛ばし、見出しの無い列も入れ、続きか分からない行は読まずに知らせる' {
    $dir = New-TestDir
    New-ListBook (Join-Path $dir 'a.xlsx') ([ordered]@{ 'S' = @(
                @('ID', '作業', '状態', ''), @('A-01', '設計', '完了', ''), @('A-02', '製造', '対応中', '右のメモ'), @('ID', '作業', '状態', ''), @('A-03', 'テスト', '未着手', ''),
                @('A-04', '', '', ''), @('', '', '', ''), @('A-05', '移行', '未着手', '')) })
    New-ListBook (Join-Path $dir 'b.xlsx') ([ordered]@{ 'S' = @(@('ID', '作業', '状態'), @('B-1', '教育', '完了'), @('', '', ''), @('', '番号の無い行', '未着手')) })
    $r = Invoke-Join @{ Path = $dir }
    Assert-Equal @('a.xlsx|S|2|A-01|設計|完了|', 'a.xlsx|S|3|A-02|製造|対応中|右のメモ', 'a.xlsx|S|5|A-03|テスト|未着手|', 'a.xlsx|S|8|A-05|移行|未着手|', 'b.xlsx|S|2|B-1|教育|完了|') $r.Lines
    Assert-Equal '（見出しなし）' @($r.Rows[0].PSObject.Properties)[-1].Name
    Assert-Match $r.Text '表の続きか分からず、読まなかった行のある表が 1 個あります'
    $out = Join-Path $dir 'まとめ.xlsx'
    $null = Invoke-Join @{ Path = $dir; OutXlsx = $out }
    Assert-Equal '4 行目から下は、表の続きか分からないので読んでいない' (Read-XlsxSheet $out 2).Rows[3]['G']
}

Test-Case 'Join-ExcelTable: 数・「■」のある行は見出しにせず、見出しの少ない同じ形の表もつなげ、リンクは表の左の列を指す' {
    $dir = New-TestDir
    New-ListBook (Join-Path $dir 'a.xlsx') ([ordered]@{ 'S' = @(
                @('課題', '', '', '', ''), @('', 2026.0, '年度', '計画', ''), @('', 'No', '件名', '状態', '担当'), @('', 1.0, '設計', '完了', '田中'), @('', 2.0, '製造', '対応中', '鈴木')) })
    New-ListBook (Join-Path $dir 'b.xlsx') ([ordered]@{ 'S' = @(
                @('■一覧', '分類', '補足', ''), @('No', '件名', '状態', '担当'), @(1.0, '移行', '未着手', '佐藤')) })
    New-ListBook (Join-Path $dir 'c.xlsx') ([ordered]@{ 'S' = @(@('件名', '担当'), @('教育', '高橋')) })
    $out = Join-Path $dir 'まとめ.xlsx'
    $r = Invoke-Join @{ Path = $dir; OutXlsx = $out }
    Assert-Equal @('a.xlsx|S|4|1|設計|完了|田中', 'a.xlsx|S|5|2|製造|対応中|鈴木', 'b.xlsx|S|3|1|移行|未着手|佐藤', 'c.xlsx|S|2||教育||高橋') $r.Lines
    Assert-Equal @("'S'!B4", "'S'!B5", "'S'!A3", "'S'!A2") @((Read-XlsxSheet $out).Links | ForEach-Object { $_.Location })
}

Test-Case 'Join-ExcelTable: 列の幅は、半角を 1・全角を 2 と数えて、いちばん長い値に合わせる' {
    $dir = New-TestDir
    New-ListBook (Join-Path $dir 'a.xlsx') ([ordered]@{ 'S' = @(
                @('No', '半角', '全角', '改行'), @(1.0, 'abcdefghij', '全角の文字', "短い`nabcdefghijklmn"), @(2.0, 'abcdefghijkl', '全角の文字を', 'abcdefg'), @(3.0, '全角の五字', 'abcdefghijk', '')) })
    $out = Join-Path $dir 'まとめ.xlsx'
    $null = Invoke-Join @{ Path = (Join-Path $dir 'a.xlsx'); OutXlsx = $out }
    $script:joinSheetXml = ''
    Edit-ZipText $out 'xl/worksheets/sheet1.xml' { param($t) $script:joinSheetXml = $t; $t }
    $widths = @([regex]::Matches($script:joinSheetXml, '<col [^>]*width="([0-9.]+)"') | ForEach-Object { $_.Groups[1].Value })
    Assert-Equal @('6', '13', '13', '15') @($widths[3..6])
}

Test-Case 'Join-ExcelTable: 設計書のフォルダでは、画面項目定義のような、多くのシートにある行の多い表を選ぶ' {
    $r = Invoke-Join @{ Path = (Join-Path $script:RepoRoot 'docs/design-sample') }
    Assert-Equal @(4, 69) @(@($r.Rows | ForEach-Object { $_.'元ファイル' } | Select-Object -Unique).Count, $r.Rows.Count)
    Assert-Equal 'DD02_画面設計書_SCR001_受注一覧.xlsx|画面項目定義|6|1|受注番号|orderNo' (($r.Lines[0] -split '\|')[0..5] -join '|')
    Assert-Match $r.Text "-Header '版数', '改訂日', '改訂箇所'"
    $r = Invoke-Join @{ Path = (Join-Path $script:RepoRoot 'docs/design-sample'); Header = @('版数', '改訂日') }
    Assert-Equal 8 @($r.Rows | ForEach-Object { $_.'元ファイル' } | Select-Object -Unique).Count '改訂履歴'
}

Test-Case 'Join-ExcelTable: 非表示のシートの表・取り消し線の付いた行をつなげたことと、CSV を読まないことを知らせる' {
    $dir = New-TestDir
    $list = @(@('No', '件名', '状態'), @(1.0, '残す行', '対応中'), @(2.0, '消した行', '対応中'), @(3.0, '一部を消した行', '完了'))
    New-ListBook (Join-Path $dir 'a.xlsx') ([ordered]@{ '一覧' = $list; '旧一覧' = $list })
    New-ListBook (Join-Path $dir 'b.xlsx') ([ordered]@{ '一覧' = $list })
    Set-Content -LiteralPath (Join-Path $dir 'c.csv') -Value 'No,件名,状態' -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $dir '説明.txt') -Value 'メモ' -Encoding UTF8
    Edit-ZipText (Join-Path $dir 'a.xlsx') 'xl/workbook.xml' { param($x) $x -replace '(<sheet name="旧一覧")', '$1 state="hidden"' }
    # 3 行目の件名は文字の全部、4 行目は一部が取り消し線
    Edit-ZipText (Join-Path $dir 'b.xlsx') 'xl/worksheets/sheet1.xml' { param($x)
        $rich = '<c r="B{0}" t="inlineStr"><is><r><rPr><strike/></rPr><t>消した</t></r><r><t>行</t></r></is></c>'
        [regex]::Replace([regex]::Replace($x, '<c r="B3".*?</c>', ($rich -f 3)), '<c r="B4".*?</c>', ($rich -f 4)) }

    $out = Join-Path $dir 'まとめ.xlsx'
    $r = Invoke-Join @{ Path = $dir; OutXlsx = $out }
    Assert-Equal 9 $r.Rows.Count '知らせるだけで、行は除かない'
    Assert-Match $r.Text '非表示のシートの表もつなげました（1 個）: a\.xlsx の「旧一覧」。'
    Assert-Match $r.Text '取り消し線の付いた行も、普通の行としてつなげました（2 行）: b\.xlsx の「一覧」。行の番号は「読み取り結果」'
    Assert-Match $r.Text 'まとめていないファイル 1 件（CSV 1 件）: c\.csv'
    $log = Read-XlsxSheet $out 2
    Assert-Equal @('一覧||', '旧一覧|非表示のシート|', '一覧|取り消し線のある行が 2 行ある（3・4 行目）|') @(2, 3, 4 | ForEach-Object { '{0}|{1}|' -f $log.Rows[$_]['B'], $log.Rows[$_]['G'] })

    $r = Invoke-Join @{ Path = @((Join-Path $dir 'a.xlsx')); SkipHiddenSheets = $true }
    Assert-Equal 3 $r.Rows.Count
    Assert-NotMatch $r.Text '非表示|取り消し線|まとめていない'
}

Test-Case 'Join-ExcelTable: 読めないファイルは除いて知らせ、入力の誤りはエラーにする' {
    $dir = New-TestDir
    New-ListBook (Join-Path $dir 'a[1].xlsx') ([ordered]@{ "it's" = @(@('No', '件名', '元ファイル'), @(1.0, 'x', 'y')) })
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'deliverable/encrypted.xlsx') -Destination (Join-Path $dir 'b.xlsx')
    $out = Join-Path $dir '結果.xlsx'
    $r = Invoke-Join @{ Path = $dir; OutXlsx = $out }
    Assert-Equal 'y' $r.Rows[0].'元ファイル_2' '元の表に「元ファイル」の列があっても重ならない'
    Assert-Match $r.Text '読めませんでした: .*b\.xlsx'
    $log = Read-XlsxSheet $out 2
    Assert-Match $log.Rows[3]['G'] '値を読めませんでした'
    Assert-Equal "'it''s'!A2" (Read-XlsxSheet $out).Links[0].Location
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -Force -DisableNameChecking
    Assert-Equal 'Join-ExcelTable.ps1 の出力' (Get-ToolOutputKind $out) '設計書を読むツールが読まない印'

    $a = Join-Path $dir 'a[1].xlsx'
    Assert-Throws { & $JoinTool -Path $a -OutXlsx $a 6>$null } '保存先と同じファイル'
    Assert-Throws { & $JoinTool -Path $a -OutXlsx (Join-Path $dir 'x.csv') 6>$null } '\.xlsx のファイル'
    Assert-Throws { & $JoinTool -Path (Join-Path $dir '無い.xlsx') 6>$null 3>$null } 'まとめる Excel のファイルがありません'
    Assert-Throws { & $JoinTool -Path $a -Header 'No', '無い見出し' 6>$null } '見出し「No」「無い見出し」がそろった行のある表が見つかりませんでした'
    New-ListBook (Join-Path $dir 'c.xlsx') ([ordered]@{ 'S' = @(@('用語', '意味'), @('受注', '注文を受けること')) })
    Assert-Throws { & $JoinTool -Path (Join-Path $dir 'c.xlsx') 6>$null } '表が見つかりませんでした'
    Assert-Equal @('c.xlsx|S|2|受注|注文を受けること') (Invoke-Join @{ Path = (Join-Path $dir 'c.xlsx'); Header = @('用語') }).Lines '見出しが 2 つの表は -Header で読む'
}

Test-Case 'Join-ExcelTable: Get-Help でヘルプが表示される' {
    $h = Get-Help $JoinTool
    Assert-Match $h.Synopsis '1 つの表につなげます'
    Assert-True (@($h.parameters.parameter).Count -ge 8)
}
