#     Search-Excel.ps1 のテスト。フィクスチャは tests\fixtures\grep（make_fixtures.py で生成）

$SearchExcel = Join-Path $script:ToolsDir 'Search-Excel.ps1'
$grep = Join-Path $script:Fixtures 'grep'

function Invoke-Search {
    # 画面出力と警告を抑えて結果だけ受け取る。警告は $script:LastWarnings に入れる
    param([Parameter(ValueFromRemainingArguments = $true)] $Rest)

    # 「-名前 値」「-スイッチ」の並びをハッシュテーブルにして渡す（配列のままだと名前が値として渡る）
    $named = @{}
    for ($i = 0; $i -lt $Rest.Count; $i++) {
        $name = ([string]$Rest[$i]).TrimStart('-')
        if ($i + 1 -lt $Rest.Count -and -not ([string]$Rest[$i + 1]).StartsWith('-')) { $named[$name] = $Rest[$i + 1]; $i++ }
        else { $named[$name] = $true }
    }
    $w = $null
    $hits = @(& $SearchExcel @named -WarningVariable w -WarningAction SilentlyContinue 6>$null)
    $script:LastWarnings = @($w | ForEach-Object { $_.Message })
    return , $hits
}

function Get-HitKeys {
    param($Hits)
    return @($Hits | ForEach-Object { '{0}|{1}|{2}' -f (ConvertTo-Slash $_.File), $_.Location, $_.Kind } | Sort-Object)
}

Test-Case 'Search-Excel: フォルダを再帰検索し、値・図形・非表示シートがヒットする' {
    $hits = Invoke-Search -Pattern 'TODO' -Path $grep -NoExcel
    $expected = @(
        'sample.xlsx|Sheet3!A2000|値',
        'sample.xlsx|作業用!A1|値',
        'sample.xlsx|顧客一覧!B10|図形',
        'sample.xlsx|顧客一覧!B4|値',
        'sample.xlsx|顧客一覧!G3|図形',
        'sub/disguised.xls|Sheet3!A2000|値',
        'sub/disguised.xls|作業用!A1|値',
        'sub/disguised.xls|顧客一覧!B10|図形',
        'sub/disguised.xls|顧客一覧!B4|値',
        'sub/disguised.xls|顧客一覧!G3|図形',
        'sub/inline.xlsx|inline!A1|値',
        'sub/inline.xlsx|inline!B2|値',
        "sub/quote.xlsx|O'Brien 表 1!C5|値"
    ) | Sort-Object
    Assert-Equal $expected (Get-HitKeys $hits)
}

Test-Case 'Search-Excel: $global:ExcelToolsSearchCache があれば、同じファイル・同じ条件の検索は前の結果を使う（更新したファイルは読み直す）' {
    $dir = Copy-Fixture 'grep'
    $global:ExcelToolsSearchCache = @{ '__Reused' = 0 }
    try {
        $first = Invoke-Search -Pattern 'TODO' -Path $dir -NoExcel
        Assert-Equal 0 $global:ExcelToolsSearchCache['__Reused']
        $first[0].Text = '書き換えた'   # 呼び出し側が結果を書き換えても、次の呼び出しには響かない
        # 別のフォルダから検索しても、ファイルの名前（File）はその検索の場所からのものになる
        $sub = Invoke-Search -Pattern 'TODO' -Path (Join-Path $dir 'sub') -NoExcel
        Assert-True ($global:ExcelToolsSearchCache['__Reused'] -ge 3) ([string]$global:ExcelToolsSearchCache['__Reused'])
        Assert-Equal @($first | Where-Object { $_.File -like 'sub*' } | ForEach-Object { '{0}|{1}' -f (ConvertTo-Slash $_.File).Substring(4), $_.Location } | Sort-Object) @($sub | ForEach-Object { '{0}|{1}' -f (ConvertTo-Slash $_.File), $_.Location } | Sort-Object)
        $again = Invoke-Search -Pattern 'TODO' -Path $dir -NoExcel
        Assert-Equal (Get-HitKeys $first) (Get-HitKeys $again)
        Assert-True (@($again | Where-Object { $_.Text -eq '書き換えた' }).Count -eq 0) '前の呼び出しの書き換えが残っている'
        # 条件が違えば読み直す。更新したファイルも読み直す
        $before = $global:ExcelToolsSearchCache['__Reused']
        $null = Invoke-Search -Pattern 'TODO' -Path (Join-Path $dir 'sample.xlsx') -NoExcel -CaseSensitive
        (Get-Item -LiteralPath (Join-Path $dir 'sample.xlsx')).LastWriteTime = (Get-Date).AddMinutes(-5)
        $null = Invoke-Search -Pattern 'TODO' -Path (Join-Path $dir 'sample.xlsx') -NoExcel
        Assert-Equal $before $global:ExcelToolsSearchCache['__Reused']
    }
    finally { Remove-Variable -Name ExcelToolsSearchCache -Scope Global -ErrorAction SilentlyContinue }
}

Test-Case 'Search-Excel: 暗号化・破損ファイルは警告して処理を続ける' {
    $null = Invoke-Search -Pattern 'TODO' -Path $grep -NoExcel
    $w = $script:LastWarnings -join "`n"
    Assert-Match $w 'encrypted\.xlsx.*パスワード'
    Assert-Match $w 'broken\.xlsx.*壊れている'
    Assert-Equal 2 $script:LastWarnings.Count '警告の数'
}

Test-Case 'Search-Excel: 開けない .xlsx は、-NoExcel でも名前と原因を知らせる（.xls が読めないという文にしない）' {
    $dir = New-TestDir
    [System.IO.File]::WriteAllBytes((Join-Path $dir '空.xlsx'), (New-Object byte[] 0))
    [System.IO.File]::WriteAllText((Join-Path $dir '中身が違う.xlsx'), '<html>x</html>')
    [System.IO.File]::WriteAllText((Join-Path $dir '中身が違う.docx'), '<html>x</html>')
    New-SheetsBook (Join-Path $dir '正しい.xlsx') ([ordered]@{ 'A' = @(, @('受注')) })
    $r = @(Invoke-Search -Pattern '受注' -Path $dir -NoExcel -IncludeWord)
    Assert-Equal @('正しい.xlsx') @($r | ForEach-Object { $_.File })
    $w = $script:LastWarnings -join "`n"
    Assert-Equal 3 $script:LastWarnings.Count '警告の数'
    Assert-Match $w '空\.xlsx : 中身が空のファイル（0 バイト）です'
    Assert-Match $w '中身が違う\.xlsx : ファイルが壊れているか、Excel 形式ではありません(\n|$)'
    Assert-Match $w '中身が違う\.docx : ファイルが壊れているか、Excel・Word の形式ではありません'
}

Test-Case 'Search-Excel: Excel の一時ファイル（~$）は検索しない' {
    $hits = Invoke-Search -Pattern 'TODO' -Path $grep -NoExcel
    Assert-True (-not @($hits | Where-Object { $_.File -like '*~$*' }).Count) '一時ファイルがヒットしています'
}

Test-Case 'Search-Excel: 本物の .xls は Excel で読む（Excel が無ければ理由を表示）' {
    $hits = Invoke-Search -Pattern '旧形式TODO' -Path (Join-Path $grep 'sub/legacy.xls')
    if ($hits.Count -eq 1) {
        Assert-Equal '値' $hits[0].Kind   # Excel がある環境
    }
    else {
        Assert-Match ($script:LastWarnings -join "`n") 'legacy\.xls.*Excel を起動できない'
    }
}

Test-Case 'Search-Excel: -NoExcel では .xls をスキップし、失敗にしない' {
    $null = Invoke-Search -Pattern 'x' -Path (Join-Path $grep 'sub/legacy.xls') -NoExcel
    Assert-Equal 0 $script:LastWarnings.Count
}

Test-Case 'Search-Excel: 値は表示に近い形（日付・時刻・数値・論理値）で検索される' {
    $hits = Invoke-Search -Pattern '.' -Path (Join-Path $grep 'sample.xlsx') -Target Value -SheetNamePattern '^顧客一覧$'
    $byCell = @{}
    foreach ($h in $hits) { $byCell[$h.Cell] = $h.Text }
    Assert-Equal '2026/10/16' $byCell['C2'] '日付'
    Assert-Equal '13:00:00' $byCell['D2'] '時刻'
    Assert-Equal '2026/01/02 09:30:00' $byCell['C3'] '和暦表示の日時'
    Assert-Equal '0.3' $byCell['E2'] '0.1+0.2'
    Assert-Equal '1.3' $byCell['E3'] '数式の結果'
    Assert-Equal '12345678901' $byCell['F1'] '大きな整数'
    Assert-Equal 'TRUE' $byCell['B5'] '論理値'
    Assert-Equal '複数行↵の文字列 TODO' $byCell['B4'] 'セル内改行'
}

Test-Case 'Search-Excel: ふりがなは検索対象にしない' {
    Assert-Equal 0 (Invoke-Search -Pattern 'カイシャ' -Path (Join-Path $grep 'sample.xlsx')).Count
    $hits = Invoke-Search -Pattern '^会社名$' -Path (Join-Path $grep 'sample.xlsx') -Target Value
    Assert-Equal '顧客一覧!B1' $hits[0].Location
}

Test-Case 'Search-Excel: -SimpleMatch で記号を含む文字列をそのまま探せる' {
    $hits = Invoke-Search -Pattern '(株)' -Path (Join-Path $grep 'sample.xlsx') -SimpleMatch -Target Value
    Assert-Equal @('顧客一覧!B2', '顧客一覧!E5') @($hits | ForEach-Object { $_.Location } | Sort-Object)
}

Test-Case 'Search-Excel: 結果は File・Location・Kind・Text を表示し、写し（PSObject.Copy）は元と別のものになる' {
    $hits = Invoke-Search -Pattern '(株)' -Path (Join-Path $grep 'sample.xlsx') -SimpleMatch -Target Value
    $shown = ($hits[0] | Format-Table | Out-String)
    Assert-Match $shown 'File\s+Location\s+Kind\s+Text'
    Assert-True (-not $shown.Contains('Path')) "表示する列: $shown"
    Assert-Equal 'sample.xlsx|顧客一覧|B2|値' ('{0}|{1}|{2}|{3}' -f $hits[0].File, $hits[0].Sheet, $hits[0].Cell, $hits[0].Kind)
    $copy = $hits[0].PSObject.Copy()
    $copy.Text = '書き換え'
    Assert-True ($hits[0].Text -ne '書き換え') '読み取り結果の使い回しは写しを渡す'
}

Test-Case 'Search-Excel: -IgnoreWidth で全角半角を区別しない' {
    Assert-Equal 0 (Invoke-Search -Pattern 'abc' -Path (Join-Path $grep 'sample.xlsx') -SimpleMatch).Count
    $hits = Invoke-Search -Pattern 'abc' -Path (Join-Path $grep 'sample.xlsx') -SimpleMatch -IgnoreWidth
    Assert-Equal '顧客一覧!B3' $hits[0].Location
}

Test-Case 'Search-Excel: 既定は大文字小文字を区別せず、-CaseSensitive で区別する' {
    Assert-True ((Invoke-Search -Pattern 'todo' -Path (Join-Path $grep 'sample.xlsx')).Count -gt 0)
    Assert-Equal 0 (Invoke-Search -Pattern 'todo' -Path (Join-Path $grep 'sample.xlsx') -CaseSensitive).Count
}

Test-Case 'Search-Excel: 数式を検索できる' {
    $hits = Invoke-Search -Pattern 'VLOOKUP' -Path (Join-Path $grep 'sample.xlsx') -Target Formula
    Assert-Equal 1 $hits.Count
    Assert-Equal '数式' $hits[0].Kind
    Assert-Match $hits[0].Text '^=VLOOKUP\(A2,'
}

Test-Case 'Search-Excel: 共有数式（コピーした数式）は、写しのセルも位置をずらした数式で検索される' {
    $hits = Invoke-Search -Pattern '.' -Path (Join-Path $script:Fixtures 'formula/明細.xlsx') -Target Formula
    $byCell = @{}
    foreach ($h in $hits) { $byCell[$h.Cell] = $h.Text }
    Assert-Equal 19 $hits.Count
    Assert-Equal '=ROUND(A4*B4*(1+税率),0)' $byCell['C4'] '縦にコピー'
    Assert-Equal '=SUM($C$2:C5)' $byCell['D5'] '$ の付いた参照はずらさない'
    Assert-Equal '=IF(A6>3,"A2以上",''集計 A1''!$B$1)' $byCell['E6'] '文字列やシート名の中の A2・A1 はずらさない'
    Assert-Equal '=COUNTA(C:C)' $byCell['C8'] '横にコピーした列の参照'
    Assert-Equal '=SUM(3:3)' $byCell['A11'] '行の参照'
    $hits = Invoke-Search -Pattern 'A5\*B5' -Path (Join-Path $script:Fixtures 'formula/明細.xlsx')
    Assert-Equal '明細!C5|数式' ('{0}|{1}' -f $hits[0].Location, $hits[0].Kind) '写しのセルだけにある文字も見つかる'
}

Test-Case 'Search-Excel: ヘッダー・フッター、名前の定義、入力規則を検索できる' {
    $file = Join-Path $script:Fixtures 'formula/明細.xlsx'
    $hits = Invoke-Search -Pattern 'システム|ページ|A&B' -Path $file
    Assert-Equal @('明細|ヘッダー・フッター|ヘッダー（左）|受注管理システム', '明細|ヘッダー・フッター|フッター（中央）|&[ページ番号] / &[総ページ数]', '明細|ヘッダー・フッター|フッター（右）|株式会社A&B') `
        @($hits | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Name, $_.Text }) '書式（フォント）で分かれた文字もつなげて探す'
    $hits = Invoke-Search -Pattern '明細|税率' -Path $file -Target DefinedName
    Assert-Equal @('税率|=明細!$J$1', '明細!対象|=明細!$A$2:$A$6', '明細!Print_Area|=明細!$A$1:$G$11') @($hits | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Text }) 'Excel が内部で使う非表示の名前は除く'
    $hits = Invoke-Search -Pattern '対応中|集計|リストから' -Path $file -Target Validation
    Assert-Equal @('明細!F2|リスト（F2:F6）|未着手,対応中,完了', '明細!F2|入力時メッセージ（F2:F6）|未着手・対応中・完了から選んでください', '明細!F2|エラーメッセージ（F2:F6）|リストから選んでください', "明細!G2|リスト（G2:G6）|='集計 A1'!`$A`$1:`$A`$3") `
        @($hits | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Name, $_.Text })
    $out = Join-Path (New-TestDir) 'hits.xlsx'
    $null = Invoke-Search -Pattern '税率' -Path $file -Target DefinedName -OutXlsx $out
    Assert-Equal 0 @((Read-XlsxSheet -Path $out).Links | Where-Object { $_.Location }).Count 'ブック全体の名前はファイルを開くだけのリンク'
}

Test-Case 'Search-Excel: コメントとシート名を検索できる' {
    $c = Invoke-Search -Pattern '住所' -Path (Join-Path $grep 'sample.xlsx') -Target Comment
    Assert-Equal 'コメント' $c[0].Kind
    Assert-Equal 'A2' $c[0].Cell
    $s = Invoke-Search -Pattern '作業' -Path (Join-Path $grep 'sample.xlsx') -Target SheetName
    Assert-Equal '作業用' $s[0].Location
}

Test-Case 'Search-Excel: 図形は互換用の重複（mc:Fallback）を数えない' {
    $hits = Invoke-Search -Pattern 'TODO実行' -Path (Join-Path $grep 'sample.xlsx') -Target Shape
    Assert-Equal 1 $hits.Count
    Assert-Equal 'Button 1' $hits[0].Name
    Assert-Equal 'B10' $hits[0].Cell
}

Test-Case 'Search-Excel: -SkipHiddenSheets と -SheetNameExclude でシートを除外できる' {
    $hits = Invoke-Search -Pattern 'TODO' -Path (Join-Path $grep 'sample.xlsx') -SkipHiddenSheets -SheetNameExclude 'Sheet3'
    Assert-Equal @('顧客一覧!B10', '顧客一覧!B4', '顧客一覧!G3') @($hits | ForEach-Object { $_.Location } | Sort-Object)
}

Test-Case 'Search-Excel: -Path にワイルドカードを使える。[ ] を含む名前は、その名前のファイルがあればそのまま探す' {
    $hits = Invoke-Search -Pattern 'TODO' -Path (Join-Path $grep 'sub/*.xlsx')
    Assert-Equal 3 $hits.Count

    $book = Join-Path (New-TestDir) '設計書[旧].xlsx'
    Copy-Item -LiteralPath (Join-Path $grep 'sample.xlsx') -Destination $book
    $hits = Invoke-Search -Pattern 'TODO' -Path $book -NoExcel
    Assert-Equal 5 $hits.Count ($script:LastWarnings -join ' / ')
    $escaped = [System.Management.Automation.WildcardPattern]::Escape($book)
    Assert-Equal 5 (Invoke-Search -Pattern 'TODO' -Path $escaped -NoExcel).Count 'ワイルドカードの記号を逃がしたパス（画面から）でも探す'
}

Test-Case 'Search-Excel: -OutCsv は BOM 付き UTF-8 で日本語の列名' {
    $csv = Join-Path (New-TestDir) 'out.csv'
    $hits = Invoke-Search -Pattern 'TODO' -Path $grep -NoExcel -OutCsv $csv
    $bytes = [System.IO.File]::ReadAllBytes($csv)
    Assert-Equal '239 187 191' (($bytes[0..2] | ForEach-Object { [int]$_ }) -join ' ') 'BOM'
    $rows = @(Import-Csv -LiteralPath $csv -Encoding UTF8)
    Assert-Equal $hits.Count $rows.Count '行数'
    Assert-Equal 'ファイル,シート,セル,種類,内容,名前,フルパス' (@($rows[0].PSObject.Properties | ForEach-Object { $_.Name }) -join ',')
}

Test-Case 'Search-Excel: -OutXlsx は該当セルへのリンク付きで、出力自体は次回の検索対象外' {
    $dir = Copy-Fixture 'grep'
    $xlsx = Join-Path $dir 'result.xlsx'
    $hits = Invoke-Search -Pattern 'TODO' -Path $dir -NoExcel -OutXlsx $xlsx
    $sheet = Read-XlsxSheet -Path $xlsx
    Assert-Equal $hits.Count $sheet.Links.Count 'リンクの数'
    Assert-True (@($sheet.Links | Where-Object { $_.Location -eq "'O''Brien 表 1'!C5" }).Count -eq 1) "' を含むシート名のリンク"
    Assert-True (@($sheet.Links | Where-Object { $_.Target -like 'file:///*sample.xlsx' }).Count -gt 0) 'リンク先'
    Assert-Equal 'ファイル' $sheet.Rows[1]['A'] '見出し'
    # 制御文字は取り除かれて、XML として読める
    Assert-True (@($sheet.Rows.Values | Where-Object { $_['F'] -like 'TODO <&> "quote"*ctrl' }).Count -eq 1) '特殊文字のセル'

    $again = Invoke-Search -Pattern 'TODO' -Path $dir -NoExcel -OutXlsx $xlsx
    Assert-Equal $hits.Count $again.Count '再実行で出力ファイルがヒットしない'
}

Test-Case 'Search-Excel: -OutXlsx の「内容」は、見つかった文字だけを赤い太字にする（改行・全角と半角・図形・Word の表も）' {
    $dir = New-TestDir
    $out = Join-Path (New-TestDir) 'result.xlsx'
    New-SheetsBook (Join-Path $dir 'a.xlsx') ([ordered]@{ '受注一覧' = @(@('受注番号と受注日'), @("受注`n一覧<&>"), @('発注と受注の差'), @('ｶﾞｲﾄﾞ と ガイド、ＡＢＣ'), @('SCR001SCR002 へ'), @('受注')) })
    New-WordDoc (Join-Path $dir 'b.docx') @('受注の説明。もう一度、受注。', @(, @('受注', '受注日')))
    $read = { param($o) $script:found = @(& (Join-Path $script:ToolsDir 'Search-Excel.ps1') -Path $dir -NoExcel -OutXlsx $out @o 6>$null 3>$null); @(Read-MarkedColumn $out 'F') }

    $text = @(& $read @{ Pattern = '受注'; IncludeWord = $true })
    foreach ($want in @('【受注】一覧', '【受注】番号と【受注】日', '【受注】↵一覧<&>', '発注と【受注】の差', '【受注】', '【受注】の説明。もう一度、【受注】。', '【受注】 | 【受注】日')) { Assert-True ($text -ccontains $want) "$want / $($text -join ' ; ')" }
    # 印を除けば、画面に出す結果と同じ文字
    Assert-Equal (@($script:found | ForEach-Object { $_.Text }) -join ';') (($text -join ';') -replace '[【】]', '')
    Assert-Equal '【ｶﾞｲﾄﾞ】 と 【ガイド】、【ＡＢＣ】' (@(& $read @{ Pattern = 'ガイド|abc'; IgnoreWidth = $true }) -join ';')
    Assert-Equal '【SCR001SCR002】 へ' (@(& $read @{ Pattern = 'SCR\d+' }) -join ';') '続いている一致はまとめる'
    # 長さの無い一致だけなら強調しない。セルの全体・表の 1 つのセルだけに一致するもの
    Assert-Equal 'SCR001SCR002 へ' (@(& $read @{ Pattern = '(?=SCR001)' }) -join ';')
    Assert-Equal '【受注】;【受注】 | 受注日' (@(& $read @{ Pattern = '^受注$'; IncludeWord = $true }) -join ';')
    # 図形は、改行をまたいで見つけた文字も
    New-ChartSearchBook (Join-Path $dir 'a.xlsx')
    $shapes = @(& $read @{ Pattern = '受注|売上|月' })
    Assert-Equal 0 @($shapes | Where-Object { $_ -notmatch '【' }).Count ($shapes -join ' ; ')
}

Test-Case 'Search-Excel: -OutXlsx の「条件」のシートに、何をどこでどう探したかを残す（0 件のときも。使わなかった指定は書かない）' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir '一覧.xlsx') ([ordered]@{ '一覧' = @(@('番号', '名前'), @('1', '受注番号'), @('2', '受注日')) })
    [System.IO.File]::WriteAllText((Join-Path $dir '壊れた.xlsx'), 'x')
    $dir = (Get-Item -LiteralPath $dir).FullName   # 一時フォルダが短い名前（RUNNER~1 など）のとき、結果と同じ書き方にする
    $out = Join-Path (New-TestDir) 'r.xlsx'
    $before = [datetime]::Now.AddMinutes(-1)
    $run = {
        param([hashtable] $Options)
        $null = & $SearchExcel -NoExcel -OutXlsx $out @Options 6>$null 3>$null
        $sheet = Read-XlsxSheet $out 2
        Assert-Equal @('検索結果', '条件') $sheet.Sheets
        Assert-Equal '項目|内容' ('{0}|{1}' -f $sheet.Rows[1]['A'], $sheet.Rows[1]['B'])
        $script:conditions = [ordered]@{}
        $last = ''
        foreach ($no in @($sheet.Rows.Keys | Sort-Object | Where-Object { $_ -gt 1 })) {
            if ($sheet.Rows[$no]['A']) { $last = $sheet.Rows[$no]['A']; $script:conditions[$last] = @() }
            $script:conditions[$last] += $sheet.Rows[$no]['B']
        }
    }
    & $run @{ Pattern = '受注'; Path = $dir; SimpleMatch = $true }
    $at = [datetime]::ParseExact($conditions['実行した日時'][0], 'yyyy/MM/dd HH:mm', [cultureinfo]::InvariantCulture)
    Assert-True ($at -ge $before -and $at -le [datetime]::Now) $conditions['実行した日時'][0]
    $conditions.Remove('実行した日時')
    Assert-Equal @('探した文字=受注', '見つかった件数=2 件（1 ファイル）', '探したファイル=1 件', '読めなかったファイル=壊れた.xlsx', "探した場所=$dir", '中のフォルダ=探した', '探し方=入れた文字をそのまま探した',
        '大文字と小文字=区別していない', '全角と半角=区別した', 'Word の文書=探していない', '探したところ=セルの値、数式、コメント、図形やグラフの文字、シート名、ヘッダーとフッター、名前の定義、入力規則', '非表示のシート=探した') @($conditions.Keys | ForEach-Object { '{0}={1}' -f $_, ($conditions[$_] -join '/') })

    # 指定を変えたとき。見つからない場所も書く
    $file = Join-Path $dir '一覧.xlsx'; $none = Join-Path $dir '無い.xlsx'
    & $run @{ Pattern = '=在庫(\d+)'; Path = @($file, $none); CaseSensitive = $true; IgnoreWidth = $true; IncludeWord = $true; Target = @('Comment', 'Value'); SheetNamePattern = '一覧'; SheetNameExclude = '表紙'; SkipHiddenSheets = $true; FillMerged = $true; Extensions = @('.xlsx') }
    $conditions.Remove('実行した日時')
    Assert-Equal @('探した文字==在庫(\d+)', '見つかった件数=0 件（0 ファイル）', '探したファイル=1 件', "探した場所=$file/$none（見つかりません）", '探し方=正規表現で探した', '大文字と小文字=区別した', '全角と半角=区別していない', 'Word の文書=探した',
        '探したところ=セルの値、コメント', '対象のシートの名前=一覧', '除いたシートの名前=表紙', '非表示のシート=探していない', '結合したセル=結合したどの行にも出した', '探した拡張子=.docm、.docx、.xlsx') @($conditions.Keys | ForEach-Object { '{0}={1}' -f $_, ($conditions[$_] -join '/') })
    & $run @{ Pattern = '受注'; Path = $dir; NoRecurse = $true }
    Assert-Equal '探していない' $conditions['中のフォルダ'][0]
}

Test-Case 'Search-Excel: -OutXlsx の拡張子が .xlsx 以外ならエラー' {
    Assert-Throws { & $SearchExcel -Pattern 'x' -Path $grep -OutXlsx (Join-Path (New-TestDir) 'r.csv') 6>$null } '\.xlsx'
}

Test-Case 'Search-Excel: Out-GridView が無い環境で -Open はエラー' -NonWindowsOnly {
    Assert-Throws { & $SearchExcel -Pattern 'x' -Path $grep -Open 6>$null } 'Out-GridView'
}

Test-Case 'Search-Excel: 不正な正規表現は分かりやすいエラー' {
    Assert-Throws { & $SearchExcel -Pattern '(abc' -Path $grep 6>$null } 'SimpleMatch'
}

function New-SearchDocx {
    #     段落・タブ・削除した変更履歴・表・テキストボックス（互換用の写し付き）・内容コントロール・コメント・ヘッダー・脚注のある Word 文書
    param([string] $Path)
    $ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"'
    $p = { param($t) '<w:p><w:r><w:t>' + $t + '</w:t></w:r></w:p>' }
    $box = '<w:txbxContent><w:p><w:r><w:t>受注番号は自動採番</w:t></w:r></w:p></w:txbxContent>'
    $row = { param($cells) '<w:tr>' + ((@($cells | ForEach-Object { '<w:tc>' + (& $p $_) + '</w:tc>' })) -join '') + '</w:tr>' }
    $body = '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>受注番号の採番ルール</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>' +
        '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="840"/></w:tabs></w:pPr><w:r><w:t>受注日</w:t></w:r><w:r><w:tab/><w:t>必須</w:t></w:r></w:p>' +
        '<w:p><w:r><w:t>残す文</w:t></w:r><w:del w:id="5" w:author="山田"><w:r><w:delText>受注番号（旧）</w:delText></w:r></w:del></w:p>' +
        '<w:tbl>' + (& $row @('項目', '桁数')) + (& $row @('受注番号', '10')) + (& $row @('受注日', '8')) + '</w:tbl>' +
        '<w:p><w:r><w:t>図の説明</w:t></w:r><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:wsp><wps:txbx>' + $box + '</wps:txbx></wps:wsp></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>' + $box + '</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>' +
        '<w:sdt><w:sdtContent>' + (& $p '受注番号の桁数は10桁') + '</w:sdtContent></w:sdt>' + (& $p '以上')
    $parts = [ordered]@{
        'word/document.xml' = '<?xml version="1.0" encoding="UTF-8"?><w:document ' + $ns + '><w:body>' + $body + '</w:body></w:document>'
        'word/header1.xml' = '<?xml version="1.0" encoding="UTF-8"?><w:hdr ' + $ns + '>' + (& $p '受注システム 基本設計書') + '</w:hdr>'
        'word/footnotes.xml' = '<?xml version="1.0" encoding="UTF-8"?><w:footnotes ' + $ns + '><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1">' + (& $p '受注番号は年度で切り替える') + '</w:footnote></w:footnotes>'
        'word/comments.xml' = '<?xml version="1.0" encoding="UTF-8"?><w:comments ' + $ns + '><w:comment w:id="0" w:author="佐藤">' + (& $p '受注番号の桁数を確認') + '</w:comment></w:comments>'
    }
    $fs = [System.IO.File]::Create($Path)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($k in $parts.Keys) {
            $sw = New-Object System.IO.StreamWriter($zip.CreateEntry($k).Open(), (New-Object System.Text.UTF8Encoding($false)))
            $sw.Write($parts[$k]); $sw.Dispose()
        }
        $zip.Dispose()
    }
    finally { $fs.Dispose() }
}

Test-Case 'Search-Excel: -IncludeWord で Word の段落・表の行・テキストボックス・内容コントロール・脚注・コメントを探す（削除した変更履歴は探さない）' {
    $dir = New-TestDir
    New-SearchDocx (Join-Path $dir '基本設計書.docx')
    $hits = Invoke-Search -Pattern '受注番号' -Path $dir -IncludeWord
    Assert-Equal @(
        '本文!段落 1|段落|受注番号の採番ルール|',
        '本文!表 1 の 2 行目|表|受注番号 | 10|',
        '本文!段落 5|段落|受注番号の桁数は10桁|',
        '本文!テキストボックス 1|図形|受注番号は自動採番|テキストボックス 1',
        '脚注!段落 1|段落|受注番号は年度で切り替える|',
        '本文!段落 1|コメント|受注番号の桁数を確認|佐藤') @($hits | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Text, $_.Name }) 'テキストボックスは互換用の写しを数えない。コメントは付いている段落'
    Assert-Equal "受注日`t必須" (Invoke-Search -Pattern '受注日' -Path $dir -IncludeWord -Target Value)[0].Text 'タブ位置の設定はタブにしない'
    Assert-Equal 0 (Invoke-Search -Pattern '旧' -Path $dir -IncludeWord).Count '削除した文字'
    Assert-Equal @('ヘッダー!段落 1|ヘッダー・フッター') @(Invoke-Search -Pattern 'システム' -Path $dir -IncludeWord -Target HeaderFooter | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Kind })
    Assert-Equal 0 (Invoke-Search -Pattern '受注番号' -Path $dir).Count '-IncludeWord が無ければ Word は探さない（他のツールから呼ぶとき）'

    # 結果の Excel のリンクは文書を開くだけ（Excel のセルの場所を付けない）
    $out = Join-Path $dir '結果.xlsx'
    $null = Invoke-Search -Pattern '受注番号' -Path (Join-Path $dir '基本設計書.docx') -IncludeWord -OutXlsx $out
    $links = @((Read-XlsxSheet -Path $out).Links)
    Assert-Equal 6 $links.Count
    Assert-True (@($links | Where-Object { $_.Location -or $_.Target -notlike '*基本設計書.docx' }).Count -eq 0) ($links | Out-String)
}

Test-Case 'Search-Excel: 経過時間の表示形式（[h]:mm・[h]:mm:ss など）のセルは、Excel の表示と同じ 7:30・31:15 の形で検索される（時刻の書式は 07:30:00 のまま）' {
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -Force -DisableNameChecking
    $path = Join-Path (New-TestDir) '工数.xlsx'
    $rows = @(@('[h]:mm', 0.3125), @('[h]:mm', (31.25 / 24)), @('[h]:mm:ss（組み込み）', (31.25 / 24)), @('[mm]:ss', 0.3125), @('[h]"時間"mm"分"', 0.3125), @('h:mm（時刻）', 0.3125), @('数値', 0.3125))
    Export-Workbook -FilePath $path -Sheets @(@{ Name = '工数'; Columns = @(@{ Header = '書式'; Width = 16 }, @{ Header = '値'; Width = 8 }); Rows = @($rows | ForEach-Object { @{ Values = $_ } }) })
    # B2・B3 は [h]:mm、B4 は組み込みの [h]:mm:ss（46）、B5 は [mm]:ss、B6 は [h]"時間"mm"分"、B7 は時刻の h:mm（組み込みの 20）にする
    $first = Add-CellFormat $path @(177, 46, 178, 179, 20) '<numFmt numFmtId="177" formatCode="[h]:mm"/><numFmt numFmtId="178" formatCode="[mm]:ss"/><numFmt numFmtId="179" formatCode="[h]&quot;時間&quot;mm&quot;分&quot;"/>'
    Edit-ZipText $path 'xl/worksheets/sheet1.xml' {
        param($x)
        foreach ($p in @(@('B2', 0), @('B3', 0), @('B4', 1), @('B5', 2), @('B6', 3), @('B7', 4))) { $x = $x.Replace(('<c r="{0}" s="2">' -f $p[0]), ('<c r="{0}" s="{1}">' -f $p[0], ($first + $p[1]))) }
        $x
    }
    $hits = Invoke-Search -Pattern '\S' -Path $path -Target Value
    Assert-Equal @('7:30', '31:15', '31:15:00', '450:00', '7時間30分', '07:30:00', '0.3125') @(2..8 | ForEach-Object { $c = 'B' + $_; @($hits | Where-Object { $_.Cell -eq $c })[0].Text }) '経過時間は 24 時間を超えても時間で数える。時刻・数値の書式はこれまでどおり'
}

Test-Case 'Search-Excel: -FillMerged は、結合したセルの値を範囲の最初の列の下の行にも返す（右の列には返さない。付けなければ左上のセルだけ）' {
    $path = Join-Path (New-TestDir) '結合.xlsx'
    New-SheetsBook $path ([ordered]@{ 'ケース' = @(@('No', '手順', '期待結果', '備考', ''), @('1', '検索する', '一覧に表示される', '横に結合', ''), @('2', '', '', '', ''), @('3', '', '', '縦横に結合', '')) })
    # B2:B4・C2:C3 は縦に、D2:E2 は横に、D4:E5 は縦横に結合する
    Edit-ZipText $path 'xl/worksheets/sheet1.xml' { param($t) $t.Replace('<pageMargins', '<mergeCells count="4"><mergeCell ref="B2:B4"/><mergeCell ref="C2:C3"/><mergeCell ref="D2:E2"/><mergeCell ref="D4:E5"/></mergeCells><pageMargins') }
    $cells = { param($hits) @($hits | ForEach-Object { '{0}|{1}' -f $_.Cell, $_.Text }) }
    $global:ExcelToolsSearchCache = @{ '__Reused' = 0 }
    try {
        $plain = Invoke-Search -Pattern '\S' -Path $path -Target Value
        $filled = Invoke-Search -Pattern '\S' -Path $path -Target Value -FillMerged
        Assert-Equal 0 $global:ExcelToolsSearchCache['__Reused'] '-FillMerged の有無は、読み取り結果の使い回しでは別の条件'
    }
    finally { Remove-Variable -Name ExcelToolsSearchCache -Scope Global -ErrorAction SilentlyContinue }
    $topLeft = @('A1|No', 'B1|手順', 'C1|期待結果', 'D1|備考', 'A2|1', 'B2|検索する', 'C2|一覧に表示される', 'D2|横に結合', 'A3|2', 'A4|3', 'D4|縦横に結合')
    Assert-Equal $topLeft (& $cells $plain) '付けなければ、これまでどおり左上のセルだけ'
    Assert-Equal ($topLeft + @('B3|検索する', 'B4|検索する', 'C3|一覧に表示される', 'D5|縦横に結合')) (& $cells $filled) '右の列（E2・E4・E5）には返さない'
}

Test-Case 'Search-Excel: 値が数のセル（日付の書式は除く）は、表示しない Number が $true（結合したセルの下の行・読み取り結果の使い回しの写しも。-OutCsv には出さない）' {
    $dir = New-TestDir
    $path = Join-Path $dir '番号.xlsx'
    New-SheetsBook $path ([ordered]@{ '日報' = @(@('WBS番号', '日付', '時間'), @([double]1.1, [datetime]'2026-10-05', '1.10'), @('', '', '')) })
    Edit-ZipText $path 'xl/worksheets/sheet1.xml' { param($t) $t.Replace('<pageMargins', '<mergeCells count="1"><mergeCell ref="A2:A3"/></mergeCells><pageMargins') }
    $cells = { param($hits) @($hits | Sort-Object Cell | ForEach-Object { '{0}|{1}|{2}' -f $_.Cell, $_.Text, $_.Number }) }
    $expected = @('A1|WBS番号|False', 'A2|1.1|True', 'A3|1.1|True', 'B1|日付|False', 'B2|2026/10/05|False', 'C1|時間|False', 'C2|1.10|False')
    $global:ExcelToolsSearchCache = @{ '__Reused' = 0 }
    try {
        Assert-Equal $expected (& $cells (Invoke-Search -Pattern '\S' -Path $path -Target Value -FillMerged))
        Assert-Equal $expected (& $cells (Invoke-Search -Pattern '\S' -Path $path -Target Value -FillMerged)) '使い回しの写しも'
        Assert-True ($global:ExcelToolsSearchCache['__Reused'] -ge 1) ([string]$global:ExcelToolsSearchCache['__Reused'])
    }
    finally { Remove-Variable -Name ExcelToolsSearchCache -Scope Global -ErrorAction SilentlyContinue }
    $csv = Join-Path $dir '結果.csv'
    $null = Invoke-Search -Pattern '1\.1' -Path $path -Target Value -OutCsv $csv
    Assert-Equal 'ファイル,シート,セル,種類,内容,名前,フルパス' ((Get-Content -LiteralPath $csv -Encoding UTF8)[0] -replace '"', '')
}

Test-Case 'Search-Excel: 図形の段落の中の改行（<a:br>。Shift+Enter の改行）も、段落の区切りと同じく ↵ にする。図形は改行をまたいでも一致し、セルはまたがない' {
    $path = Join-Path (New-TestDir) '図形.xlsx'
    New-SheetsBook $path ([ordered]@{ 'S' = @(@('項目'), @("受注`n管理")) })
    Add-TestDrawing $path @(@{ Kind = 'sp'; Name = '図1'; Text = 'X'; From = @(1, 1); To = @(4, 4) })
    Edit-ZipText $path 'xl/drawings/drawing1.xml' { param($x) $x.Replace('<a:p><a:r><a:t>X</a:t></a:r></a:p>', '<a:p><a:r><a:t>受注</a:t></a:r><a:br/><a:r><a:t>管理システム</a:t></a:r></a:p><a:p><a:r><a:t>概要</a:t></a:r></a:p>') }
    $hits = Invoke-Search -Pattern '管理' -Path $path -Target Shape
    Assert-Equal @('S!B2|受注↵管理システム↵概要|図1') @($hits | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Text, $_.Name })
    foreach ($p in '受注管理', '管理システム概要', 'システム概要') {
        Assert-Equal @('S!B2|受注↵管理システム↵概要') @(Invoke-Search -Pattern $p -Path $path -Target Shape | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Text }) "図形は改行（段落の中・段落の区切り）をまたいでも一致する: $p"
    }
    Assert-Equal 1 (Invoke-Search -Pattern '受注管理' -Path $path -Target Shape -SimpleMatch).Count '-SimpleMatch でも同じ'
    Assert-Equal 0 (Invoke-Search -Pattern '受注概要' -Path $path -Target Shape -SimpleMatch).Count '改行を除いてつないだ文字にない語は一致しない'
    Assert-Equal 1 (Invoke-Search -Pattern '受注\n管理' -Path $path -Target Shape).Count '改行を書いた正規表現も、これまでどおり一致する'
    Assert-Equal @('S!A2') @(Invoke-Search -Pattern '受注' -Path $path -Target Value | ForEach-Object { $_.Location }) 'セルの改行の文字'
    Assert-Equal 0 (Invoke-Search -Pattern '受注管理' -Path $path -Target Value).Count 'セルの値は改行をまたいでは一致しない'
}

Test-Case 'Search-Excel: グラフ（タイトル・軸ラベル・書き込んだ系列名・グラフの中のテキストボックス）・SmartArt・新しい種類のグラフ・グラフシートの文字も、図形として探す' {
    $dir = New-TestDir
    New-ChartSearchBook (Join-Path $dir 'グラフ.xlsx')
    $show = { param($Pattern) @(Invoke-Search -Pattern $Pattern -Path $dir -Target Shape | Where-Object { $_ } | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Sheet, $_.Cell, $_.Name, $_.Text }) }

    # グラフは 1 つを 1 件にし、要素ごとに改行でつなぐ（タイトル → 系列名 → 軸ラベル → グラフの中のテキストボックス）
    $chart1 = 'S|D2|グラフ 1|売上の推移↵目標↵月↵金額↵（千円）↵4月は見込み'
    foreach ($p in '売上の推移', '目標', '^月$', '金額（千円）', '見込み') { Assert-Equal @($chart1) (& $show $p) "グラフ: $p" }
    Assert-Equal 0 (& $show '実績').Count 'セルを参照する系列名（セルで見つかる）・書式だけのデータラベルは探さない'
    Assert-Equal 0 (& $show '目標月').Count '要素（系列名と軸ラベル）をまたいでは一致しない'

    # SmartArt は、ノードごとの文字（1 つのノードの中の改行はまたぐ）
    $smart = 'S|D16|図表 1|受付↵審査↵（2 日以内）↵承認'
    foreach ($p in '受付', '審査（2 日以内）', '承認') { Assert-Equal @($smart) (& $show $p) "SmartArt: $p" }
    Assert-Equal 0 (& $show '受付審査').Count 'ノードをまたいでは一致しない'

    # 新しい種類のグラフ（chartEx）。互換用の図形（mc:Fallback）は数えない
    Assert-Equal @('S|D31|グラフ 2|利益の増減') (& $show '利益')
    Assert-Equal 0 (& $show 'このグラフは').Count '互換用の図形は数えない'

    # グラフシート（位置のセルは無い）
    Assert-Equal @('グラフ1||グラフ 3|グラフシートのタイトル') (& $show 'グラフシートのタイトル')
    Assert-Equal @('グラフ1||テキスト ボックス 2|グラフシートの注記') (& $show 'グラフシートの注記')
    Assert-Equal @('S|A5|図1|ふつうの図形') (& $show 'ふつう') 'シートのふつうの図形はこれまでどおり'
    Assert-Equal @('S!A1', 'S!B1', 'S!A2') @(Invoke-Search -Pattern '月|実績' -Path $dir -Target Value | ForEach-Object { $_.Location }) 'セルの値はこれまでどおり'
    Assert-Equal 0 (Invoke-Search -Pattern '売上の推移' -Path $dir -Target Value).Count 'グラフの文字は図形（-Target Shape）だけで探す'
}

Test-Case 'Search-Excel: Word のテキストボックスも、改行（段落の区切り）をまたいで一致する' {
    $dir = New-TestDir
    $path = Join-Path $dir '基本設計書.docx'
    New-SearchDocx $path
    Edit-ZipText $path 'word/document.xml' { param($x) $x.Replace('<w:t>受注番号は自動採番</w:t></w:r></w:p>', '<w:t>受注番号は自動</w:t></w:r></w:p><w:p><w:r><w:t>採番</w:t></w:r></w:p>') }
    Assert-Equal @('本文!テキストボックス 1|図形|受注番号は自動↵採番') @(Invoke-Search -Pattern '自動採番' -Path $dir -IncludeWord -Target Shape | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Text }) 'テキストボックスは互換用の写しを数えない'
}

Test-Case 'Search-Excel: 曜日（aaa・aaaa）・元号（g）・和暦の年（e）だけを表示する表示形式のセルも、日付（yyyy/MM/dd）で検索される（G/標準 の表示形式は数値のまま）' {
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -Force -DisableNameChecking
    $path = Join-Path (New-TestDir) 'WBS.xlsx'
    $rows = @(@('aaa', 46296), @('aaaa', 46297), @('[$-411]ggge"年"', 46298), @('[$-411]e"年"', 46299), @('G/標準"件"', 46300))
    Export-Workbook -FilePath $path -Sheets @(@{ Name = 'WBS'; Columns = @(@{ Header = '書式'; Width = 16 }, @{ Header = '値'; Width = 8 }); Rows = @($rows | ForEach-Object { @{ Values = $_ } }) })
    # B2〜B6 に、上の表示形式（177〜181）を順に付ける
    $first = Add-CellFormat $path @(177..181) '<numFmt numFmtId="177" formatCode="aaa"/><numFmt numFmtId="178" formatCode="aaaa"/><numFmt numFmtId="179" formatCode="[$-411]ggge&quot;年&quot;"/><numFmt numFmtId="180" formatCode="[$-411]e&quot;年&quot;"/><numFmt numFmtId="181" formatCode="G/標準&quot;件&quot;"/>'
    Edit-ZipText $path 'xl/worksheets/sheet1.xml' {
        param($x)
        foreach ($row in 2..6) { $x = $x.Replace(('<c r="B{0}" s="2">' -f $row), ('<c r="B{0}" s="{1}">' -f $row, ($first + $row - 2))) }
        $x
    }
    $hits = Invoke-Search -Pattern '\S' -Path $path -Target Value
    Assert-Equal @('2026/10/01', '2026/10/02', '2026/10/03', '2026/10/04', '46300') @(2..6 | ForEach-Object { $c = 'B' + $_; @($hits | Where-Object { $_.Cell -eq $c })[0].Text })
}

Test-Case 'Search-Excel: 日付のセル（t="d"。値は 2026-10-01T09:30:00 の形）はシリアル値の日付と同じ形で、1904 年からの日付のブックの時刻だけの値も時刻だけで検索される' {
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -Force -DisableNameChecking
    $path = Join-Path (New-TestDir) '日付.xlsx'
    Export-Workbook -FilePath $path -Sheets @(@{ Name = '予定'; Columns = @(@{ Header = '項目'; Width = 10 }, @{ Header = '値'; Width = 20 }); Rows = @(@{ Values = @('日付', 1) }, @{ Values = @('日時', 2) }, @{ Values = @('時刻', 3) }) })
    Edit-ZipText $path 'xl/worksheets/sheet1.xml' {
        param($x)
        $x.Replace('<c r="B2" s="2"><v>1</v>', '<c r="B2" s="4" t="d"><v>2026-10-01T00:00:00</v>').Replace('<c r="B3" s="2"><v>2</v>', '<c r="B3" s="4" t="d"><v>2026-10-01T09:30:00</v>').Replace('<c r="B4" s="2"><v>3</v>', '<c r="B4" s="4" t="d"><v>09:30:00</v>')
    }
    $hits = Invoke-Search -Pattern '\S' -Path $path -Target Value
    Assert-Equal @('2026/10/01', '2026/10/01 09:30:00', '09:30:00') @(2..4 | ForEach-Object { $c = 'B' + $_; @($hits | Where-Object { $_.Cell -eq $c })[0].Text }) '日付のセル'

    # 1904 年からの日付のブック（Mac の Excel で作ったものなど）: B2 は日付（yyyy/mm/dd）、B3 は時刻（h:mm）の表示形式
    $path = Join-Path (New-TestDir) '1904.xlsx'
    Export-Workbook -FilePath $path -Sheets @(@{ Name = '予定'; Columns = @(@{ Header = '項目'; Width = 10 }, @{ Header = '値'; Width = 20 }); Rows = @(@{ Values = @('日付', 44834) }, @{ Values = @('時刻', 0.375) }) })
    Edit-ZipText $path 'xl/workbook.xml' { param($x) $x.Replace('<bookViews>', '<workbookPr date1904="1"/><bookViews>') }
    $first = Add-CellFormat $path 20
    Edit-ZipText $path 'xl/worksheets/sheet1.xml' { param($x) $x.Replace('<c r="B2" s="2">', '<c r="B2" s="4">').Replace('<c r="B3" s="2">', ('<c r="B3" s="{0}">' -f $first)) }
    $hits = Invoke-Search -Pattern '\S' -Path $path -Target Value
    Assert-Equal @('2026/10/01', '09:00:00') @(2..3 | ForEach-Object { $c = 'B' + $_; @($hits | Where-Object { $_.Cell -eq $c })[0].Text }) '1904 年からの日付のブック'
}

Test-Case 'Search-Excel: マクロシート（Excel 4.0 マクロ。リレーションの種類は xlMacrosheet・xlIntlMacrosheet）のセルも検索される' {
    $path = Join-Path (New-TestDir) '集計.xlsm'
    New-SheetsBook $path ([ordered]@{ '一覧' = @(@('項目'), @('TODO 一覧')); 'マクロ1' = @(@('項目'), @('TODO 集計')); 'マクロ2' = @(@('項目'), @('TODO 転記')) })
    # 2 つ目をマクロシート、3 つ目を国際マクロシートにする（リレーションの種類・パーツの種類・XML の先頭の要素）
    $kinds = @(@(2, 'xlMacrosheet', 'macrosheet'), @(3, 'xlIntlMacrosheet', 'intlmacrosheet'))
    Edit-ZipText $path 'xl/_rels/workbook.xml.rels' {
        param($t)
        foreach ($k in $kinds) { $t = $t.Replace(('http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{0}.xml"' -f $k[0]), ('http://schemas.microsoft.com/office/2006/relationships/{0}" Target="worksheets/sheet{1}.xml"' -f $k[1], $k[0])) }
        $t
    }
    Edit-ZipText $path '[Content_Types].xml' {
        param($t)
        foreach ($k in $kinds) { $t = $t.Replace(('/xl/worksheets/sheet{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"' -f $k[0]), ('/xl/worksheets/sheet{0}.xml" ContentType="application/vnd.ms-excel.{1}+xml"' -f $k[0], $k[2])) }
        $t
    }
    foreach ($k in $kinds) {
        Edit-ZipText $path ('xl/worksheets/sheet{0}.xml' -f $k[0]) { param($t) $t.Replace('<worksheet xmlns=', '<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns=').Replace('</worksheet>', '</xm:macrosheet>') }
    }
    $hits = Invoke-Search -Pattern 'TODO' -Path $path -Target Value
    Assert-Equal @('一覧!A2', 'マクロ1!A2', 'マクロ2!A2') @($hits | ForEach-Object { $_.Location })
}

Test-Case 'Search-Excel: 一致しないセルを先に除いても、結果は 1 つずつ見たときと同じ（共有文字列・数・日付・数式・文字の書き方・行番号の無いセル）' {
    $dir = New-TestDir
    $main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $rel  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $pkgRel = 'http://schemas.openxmlformats.org/package/2006/relationships'
    $cells = @(
        't="s"><v>0</v>', 't="s"><v>1</v>', 't="s"><v>2</v>', 't="s"><v>02</v>', 't="s"><v>12</v>', 't="s"><f>B1&amp;"受注"</f><v>1</v>', 't="s">',
        't="str"><v>受注番号</v>', 't="str"><v>&#21463;&#27880;</v>', 't="str"><f>"受"&amp;"注"</f><v>受注</v>', 't="str"><f>"x"</f><v></v>',
        't="e"><v>#N/A</v>', 't="b"><v>1</v>', 't="b"><f>TRUE()</f><v>0</v>',
        '><v>12</v>', 't="n"><v>0.30000000000000004</v>', '><v>1E+20</v>', '><v>1.5E-7</v>', 's="1"><v>46296</v>', 's="1"><v>0.375</v>', 's="2"><v>1.3125</v>',
        '><f>SUM(A1:A3)</f><v>12</v>', '><f>受注一覧!A1</f><v/>', '><f t="shared" ref="X1:Z1" si="0">B10+受注率</f><v>1</v>', '><f t="shared" si="0"/><v>2</v>', 't="d"><v>2026-10-01T09:30:00</v>',
        't="inlineStr"><is><t>受注ID</t></is>', 't="inlineStr"><is><t xml:space="preserve"> ＩＤ と１２ </t></is>', 't="inlineStr"><is><r><t>受</t></r><r><t>注</t></r></is>', 't="inlineStr"><is><t>受</t><rPh sb="0" eb="1"><t>ジュ</t></rPh><t>注</t></is>',
        's="1"/>', 's="1"></c>', '/>', 't="s"/>',
        # 語が、XML の中にはそのままの形で現れないもの（商品・出荷。在庫は 4 枚目）
        't="str"><v>&#21830;品</v>', 't="inlineStr"><is><r><t>出</t></r><r><t>荷</t></r></is>')
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -Force -DisableNameChecking
    $row = ''
    for ($i = 0; $i -lt $cells.Count; $i++) {
        $row += ('<c r="{0}1" {1}' -f (ConvertTo-ColumnName ($i + 1)), $cells[$i]).Replace('" >', '">').Replace('" />', '"/>')
        if (-not $cells[$i].EndsWith('/>') -and -not $cells[$i].EndsWith('</c>')) { $row += '</c>' }
        elseif ($cells[$i].EndsWith('<v/>') -or $cells[$i].EndsWith('<v></v>')) { $row += '</c>' }
    }
    $sheet = '<worksheet xmlns="{0}"><cols><col min="1" max="2" width="3"/></cols><sheetData>{1}<row r="1" spans="1:9">{2}</row><row r="2"/><row r="3"><c r="A3" s="1"/></row></sheetData><mergeCells count="1"><mergeCell ref="A1:A4"/></mergeCells><headerFooter><oddHeader>&amp;L受注</oddHeader></headerFooter></worksheet>'
    # 3 枚目は、番地の無いセルと行（位置を数えて求める）
    $noRef = '<worksheet xmlns="{0}"><sheetData><row r="2"><c r="B2" s="1"/><c t="s"><v>1</v></c></row><row><c/><c t="s"><v>1</v></c></row></sheetData></worksheet>' -f $main
    # 4 枚目は、_xHHHH_ のエスケープのあるセル
    $escaped = '<worksheet xmlns="{0}"><sheetData><row r="1"><c r="A1" t="str"><v>_x5728_庫</v></c><c r="B1" t="str"><v>改行_x000A_出荷</v></c></row></sheetData></worksheet>' -f $main
    $parts = [ordered]@{
        '_rels/.rels' = '<Relationships xmlns="{0}"><Relationship Id="r1" Type="{1}/officeDocument" Target="xl/workbook.xml"/></Relationships>' -f $pkgRel, $rel
        'xl/workbook.xml' = '<workbook xmlns="{0}" xmlns:r="{1}"><sheets><sheet name="除く" sheetId="1" r:id="s1"/><sheet name="1つずつ" sheetId="2" r:id="s2"/><sheet name="番地なし" sheetId="3" r:id="s3"/><sheet name="エスケープ" sheetId="4" r:id="s4"/></sheets></workbook>' -f $main, $rel
        'xl/_rels/workbook.xml.rels' = ('<Relationships xmlns="{0}">' -f $pkgRel) + ((1..4 | ForEach-Object { '<Relationship Id="s{0}" Type="{1}/worksheet" Target="worksheets/sheet{0}.xml"/>' -f $_, $rel }) -join '') + ('<Relationship Id="t" Type="{0}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="y" Type="{0}/styles" Target="styles.xml"/></Relationships>' -f $rel)
        'xl/sharedStrings.xml' = '<sst xmlns="{0}"><si><t>顧客コード</t></si><si><t>受注番号</t></si><si><t>ID</t></si></sst>' -f $main
        'xl/styles.xml' = '<styleSheet xmlns="{0}"><numFmts count="1"><numFmt numFmtId="170" formatCode="FORMAT"/></numFmts><cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="170"/></cellXfs></styleSheet>' -f $main
        'xl/worksheets/sheet1.xml' = $sheet -f $main, '', $row
        'xl/worksheets/sheet2.xml' = $sheet -f $main, '<!-- コメントがあると、先に除かない -->', $row
        'xl/worksheets/sheet3.xml' = $noRef
        'xl/worksheets/sheet4.xml' = $escaped
    }
    # 経過時間の書式に文字があるブック（文字.xlsx）は、数のセルにも文字が出るので、先に除くセルが少ない
    $path = Join-Path $dir '書き方.xlsx'
    $letters = Join-Path $dir '文字.xlsx'
    foreach ($b in @($path, '[h]:mm'), @($letters, '[h]&quot;時間&quot;mm')) {
        $zip = [System.IO.Compression.ZipArchive]::new([System.IO.File]::Create($b[0]), [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($k in $parts.Keys) {
                $sw = New-Object System.IO.StreamWriter($zip.CreateEntry($k).Open(), (New-Object System.Text.UTF8Encoding($false)))
                $sw.Write($parts[$k].Replace('FORMAT', $b[1])); $sw.Dispose()
            }
        }
        finally { $zip.Dispose() }
    }

    $list = { param($hits, $name) @($hits | Where-Object { $_.Sheet -eq $name -and $_.Kind -ne 'シート名' } | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Cell, $_.Kind, $_.Text, $_.Number }) }
    foreach ($p in '受注', '受注|ID', 'ID', '時間', 'TRUE', '12', 'C10', '=受注', '=SUM', 'N/A', '商品', '在庫', '出荷', '率', '無い語', '^受注', '受.*号', '\d', '\S',
        '受注(番号|率)', '(受注|ID)', '商品?', '(在庫|)', '[^受]注', 'C1\d', '=SUM\(', '\d+時間', '無い.+語$', '受注(?!番号)') {
        foreach ($o in @{}, @{ SimpleMatch = $true }, @{ IgnoreWidth = $true }, @{ CaseSensitive = $true }, @{ Target = 'Formula' }, @{ Target = 'Value'; FillMerged = $true }) {
            $hits = @(& $SearchExcel -Pattern $p -Path $path @o 6>$null)
            $note = '{0} {1}' -f $p, (@($o.Keys | ForEach-Object { '-' + $_ }) -join ' ')
            Assert-Equal (& $list $hits '1つずつ') (& $list $hits '除く') $note
        }
    }
    # 比べる 2 枚とも見つからない、ということが無いように、主なものは中身も確かめる
    Assert-Equal @('B1', 'F1', 'F1', 'H1', 'I1', 'J1', 'W1', 'X1', 'Y1', 'AA1', 'AC1', 'AD1') @((& $list @(& $SearchExcel -Pattern '受注' -Path $path 6>$null) '除く') | Where-Object { $_ -match '^[A-Z]+1\|' } | ForEach-Object { $_.Split('|')[0] }) '受注 のセル'
    foreach ($e in @('商品', 'AI1|値|商品|False'), @('出荷', 'AJ1|値|出荷|False'), @('C10', 'Y1|数式|=C10+受注率|False'), @('=SUM', 'V1|数式|=SUM(A1:A3)|False'),
        @('^商.', 'AI1|値|商品|False'), @('出(荷|庫)', 'AJ1|値|出荷|False'), @('C1\d\+', 'Y1|数式|=C10+受注率|False'), @('SUM\(', 'V1|数式|=SUM(A1:A3)|False')) {
        Assert-Equal @($e[1]) (& $list @(& $SearchExcel -Pattern $e[0] -Path $path 6>$null) '除く') $e[0]
    }
    Assert-Equal @('U1|値|31時間30|False') (& $list @(& $SearchExcel -Pattern '時間' -Path $letters 6>$null) '除く') '書式の文字'
    Assert-Equal @('U1|値|31時間30|False') (& $list @(& $SearchExcel -Pattern '\d+時間\d+' -Path $letters 6>$null) '除く') '書式の文字（正規表現）'
    Assert-Equal @('A1|値|在庫|False') (& $list @(& $SearchExcel -Pattern '在庫' -Path $path 6>$null) 'エスケープ') 'エスケープ'
    Assert-Equal @('番地なし!C2', '番地なし!B3') @(& $SearchExcel -Pattern '受注番号' -Path $path -SheetNamePattern '番地なし' 6>$null | ForEach-Object { $_.Location }) '番地の無いセル'
}

Test-Case 'Search-Excel: 共有文字列は一致しそうなものだけ読んでも、結果は全部読んだときと同じ。途中で切れたブックは知らせる' {
    $dir = New-TestDir
    $path = Join-Path $dir '文字列.xlsx'
    New-SheetsBook $path ([ordered]@{ 'S' = @(@('見出し'), @('値')) })
    $main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $items = @(
        '<si><t>顧客コード</t></si>', '<si/>', '<si><t>受注番号</t></si>', '<si><r><rPr><b/></rPr><t>受</t></r><r><t xml:space="preserve">注 一覧</t></r></si>', '<si><t>&#21463;注日</t></si>',
        '<si><t>a&amp;b</t></si>', '<si />', '<si><t>受</t><rPh sb="0" eb="1"><t>ID</t></rPh><phoneticPr fontId="1"/></si>', '<si><t>_x5728_庫</t></si>', "<si>`n<t>在庫`r`n番号</t>`n</si>", '<si><t/></si>',
        '<si><t>site</t></si>', '<si><t xml:space="preserve"> ID </t></si>', '<si><t>ＩＤ</t></si>', '<si><t>出荷先</t></si>')
    $table = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="{0}"{1}>{2}</sst>'
    $cells = for ($i = 0; $i -lt $items.Count; $i++) { '<row r="{0}"><c r="A{0}" t="s"><v>{1}</v></c></row>' -f ($i + 1), $i }
    Set-TestZipParts $path @{
        'xl/worksheets/sheet1.xml' = '<worksheet xmlns="{0}"><sheetData>{1}</sheetData></worksheet>' -f $main, (-join $cells)
        'xl/_rels/workbook.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="../xl/./worksheets/sheet1.xml"/><Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="/xl/sharedStrings.xml"/></Relationships>'
        'xl/sharedStrings.xml' = $table -f $main, '', (-join $items)
    }
    foreach ($c in @('受注', 'A3 A4 A5'), @('注 一', 'A4'), @('番号', 'A3 A10'), @('a&b', 'A6'), @('在庫', 'A9 A10'), @('ID', 'A13'), @('si', 'A12'), @('t', 'A12'), @('r', ''), @('preserve', ''),
        @('&', 'A6'), @('出荷先', 'A15'), @('見つからない語', '')) {
        Assert-Equal $c[1] ((& $SearchExcel $c[0] $path -SimpleMatch -Target Value 6>$null | ForEach-Object { $_.Cell }) -join ' ') $c[0]
    }
    foreach ($c in @('受注(番号|日)', 'A3 A5'), @('^受.*', 'A3 A4 A5 A8'), @('在庫\s番号', 'A10'), @('在庫\n番号', 'A10'), @('(出荷|顧客)', 'A1 A15')) {
        Assert-Equal $c[1] ((& $SearchExcel $c[0] $path -Target Value 6>$null | ForEach-Object { $_.Cell }) -join ' ') $c[0]
    }
    Assert-Equal 'A13 A14' ((& $SearchExcel 'ID' $path -SimpleMatch -IgnoreWidth -Target Value 6>$null | ForEach-Object { $_.Cell }) -join ' ') '全角と半角を区別しない'
    Assert-Equal '' ((& $SearchExcel 'id' $path -SimpleMatch -CaseSensitive -Target Value 6>$null | ForEach-Object { $_.Cell }) -join ' ') '大文字と小文字を区別する'

    # 途中で切れているテーブルは、語が残りの部分にあったかもしれないので、見つからなかったことにしない
    Edit-ZipText $path 'xl/sharedStrings.xml' { param($x) $x.Substring(0, $x.IndexOf('<si><t>出荷先')) }
    $broken = @(& $SearchExcel '出荷先' $path -SimpleMatch 6>$null 3>&1)
    Assert-Equal 1 $broken.Count '切れたテーブル'
    Assert-Match "$($broken[0])" '読めませんでした: 文字列.xlsx' '切れたテーブル'
}

Test-Case 'Search-Excel: ファイルが多くて同時に読むときも、結果・順番・読めなかったファイルの知らせは、1 つずつ読んだときと同じ' {
    # 少ないファイルでも必ず同時に読む写しと比べる
    $together = Join-Path (New-TogetherTools) 'Search-Excel.ps1'

    $dir = New-TestDir
    foreach ($i in 1..14) { New-SheetsBook (Join-Path $dir ('設計書{0:00}.xlsx' -f $i)) ([ordered]@{ 'S' = @(@('受注番号', '数'), @("受注$i", $i)); '受注一覧' = @(@('x'), @('受注')) }) }
    New-WordDoc (Join-Path $dir '設計書05の説明.docx') @('受注の説明', '出荷の説明')
    [System.IO.File]::WriteAllText((Join-Path $dir '設計書03の写し.xlsx'), 'PK こわれたファイル')
    [System.IO.File]::WriteAllBytes((Join-Path $dir '設計書07の保護.xlsx'), [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1))
    [System.IO.File]::WriteAllBytes((Join-Path $dir '設計書09の古い形式.xls'), [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1))

    $list = {
        param($Found)
        @($Found | ForEach-Object {
            if ($_ -is [System.Management.Automation.WarningRecord]) { "警告: $_" }
            else { ($_.File, $_.Location, $_.Sheet, $_.Cell, $_.Kind, $_.Text, $_.Name, $_.Path, $_.Number) -join '|' }
        })
    }
    foreach ($o in @{ Pattern = '受注' }, @{ Pattern = '\d' }, @{ Pattern = '見つからない語' }, @{ Pattern = '受注'; Target = 'Value'; FillMerged = $true; SheetNameExclude = '一覧'; CaseSensitive = $true }) {
        $global:TestAhead = 0
        $one  = @(& $list @(& $SearchExcel @o -Path $dir -IncludeWord -NoExcel 6>$null 3>&1))
        $many = @(& $list @(& $together @o -Path $dir -IncludeWord -NoExcel 6>$null 3>&1))
        Assert-Equal $one $many $o.Pattern
        Assert-Equal 2 @($many -match '^警告: 読めませんでした').Count '読めなかったファイル'
        if ([Environment]::ProcessorCount -ge 2) { Assert-True ($global:TestAhead -ge 1) '同時に読んでいる' }
    }
    # 途中でやめても、残りを読み終えるまで待たずに終わり、次の検索もできる
    Assert-Equal 2 @(& $together '受注' $dir -NoExcel 6>$null 3>$null | Select-Object -First 2).Count '途中でやめる'
    $hits = @(& $together '受注番号' $dir -NoExcel 6>$null 3>$null)
    Assert-Equal 14 $hits.Count '次の検索'
    Assert-Equal @('SearchExcelHit') @($hits | ForEach-Object { $_.GetType().Name } | Select-Object -Unique) '結果の型'
    Remove-Variable -Name TestAhead -Scope Global
}

Test-Case 'Search-Excel: 図形・グラフの文字は、空白だけが別の部分に分かれていても、空白を含めて一致する（英数字と日本語が混ざると Excel が分ける）' {
    $path = Join-Path (New-TestDir) '図形.xlsx'
    New-SheetsBook $path ([ordered]@{ 'S' = @(@('項目'), @('値')) })
    Add-TestDrawing $path @(@{ Kind = 'sp'; Name = '図1'; Text = 'X'; From = @(1, 1); To = @(4, 4) }, @{ Kind = 'sp'; Name = '図2'; Text = 'Y'; From = @(1, 6); To = @(4, 9) })
    Edit-ZipText $path 'xl/drawings/drawing1.xml' { param($x) $x.Replace('<a:r><a:t>X</a:t></a:r>', '<a:r><a:t>Order</a:t></a:r><a:r><a:t> </a:t></a:r><a:r><a:t>一覧</a:t></a:r>').Replace('<a:t>Y</a:t>', '<a:t> </a:t>') }
    Assert-Equal @('Order 一覧') @(Invoke-Search -Pattern 'Order 一覧' -Path $path -Target Shape -SimpleMatch | ForEach-Object { $_.Text })
    Assert-Equal 0 (Invoke-Search -Pattern 'Order一覧' -Path $path -Target Shape -SimpleMatch).Count '空白の無い語には一致しない'
    Assert-Equal @('図1') @(Invoke-Search -Pattern '[\s\S]' -Path $path -Target Shape | ForEach-Object { $_.Name }) '空白だけの図形は出さない'
}

Test-Case 'Search-Excel・Replace-Excel: 開けないフォルダがあれば、中のファイルを見ていないことを警告で知らせる' {
    # 管理者（root）はどのフォルダも開けるので、確かめられない
    if (-not $script:OnWindows -and (& id -u) -eq '0') { return }
    $dir = New-TestDir
    foreach ($n in '開ける', '開けない') {
        New-Item -ItemType Directory -Path (Join-Path $dir $n) | Out-Null
        New-SheetsBook (Join-Path (Join-Path $dir $n) "$n.xlsx") ([ordered]@{ 'S' = @(@('受注'), @('値')) })
    }
    $closed = Join-Path $dir '開けない'
    if ($script:OnWindows) { & icacls $closed /deny '*S-1-1-0:(RD)' | Out-Null } else { & chmod 000 $closed }
    try {
        $search = @(& $SearchExcel '受注' $dir -SimpleMatch -NoExcel 6>$null 3>&1)
        $replace = @(& (Join-Path $script:ToolsDir 'Replace-Excel.ps1') '受注' '販売' $dir -SimpleMatch -WhatIf 6>$null 3>&1)
        $noRecurse = @(& $SearchExcel '受注' $dir -SimpleMatch -NoExcel -NoRecurse 6>$null 3>&1 | Where-Object { $_ -match '開けない' })
    }
    finally { if ($script:OnWindows) { & icacls $closed /remove:d '*S-1-1-0' | Out-Null } else { & chmod 755 $closed } }
    foreach ($r in @($search, '検索'), @($replace, '置換')) {
        $warnings = @($r[0] | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
        Assert-Equal 1 $warnings.Count ('{0}: {1}' -f $r[1], ($warnings -join ' / '))
        Assert-Match "$($warnings[0])" '開けないため、中のファイルを見ていません: .*開けない' $r[1]
        Assert-Equal @('開ける/開ける.xlsx') @($r[0] | Where-Object { $_ -isnot [System.Management.Automation.WarningRecord] } | ForEach-Object { ConvertTo-Slash $_.File }) $r[1]
    }
    Assert-Equal 0 $noRecurse.Count 'サブフォルダを見ないときは知らせない'
}

Test-Case 'Search-Excel: Get-Help でヘルプが表示される' {
    $h = Get-Help $SearchExcel
    Assert-Match $h.Synopsis 'grep'
    Assert-True (@($h.examples.example).Count -ge 4) '使用例'
}

Test-Case 'Search-Excel: Word の文書の中のグラフ（表示している系列名・項目名も）・SmartArt の文字も、図形として探す' {
    $path = Join-Path (New-TestDir) '基本設計書.docx'
    New-ChartWordDoc $path
    $show = { param($Pattern, $More = @{}) @(& $SearchExcel $Pattern $path -IncludeWord @More 6>$null | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Name, $_.Text }) }
    $chart = '本文!グラフ 1|図形|グラフ 1|売上の推移↵目標↵東京支店↵実績↵月↵金額↵（千円）↵4月は見込み'
    foreach ($p in '推移', '^月$', '金額（千円）', '見込み', '目標', '東京支店') { Assert-Equal @($chart) (& $show $p) "グラフ: $p" }
    Assert-Equal 0 (& $show '777').Count '数値は探さない'
    Assert-Equal @('本文!SmartArt 1|図形|SmartArt 1|受付↵審査↵（2 日以内）↵承認') (& $show '審査（2 日以内）')
    $chartEx = '本文!グラフ 2|図形|グラフ 2|利益の増減↵実績'
    Assert-Equal @($chartEx) (& $show '利益') '新しい種類のグラフ。互換用の写しは数えない'
    Assert-Equal @($chart, $chartEx) (& $show '実績') '表を参照する系列名'
    Assert-Equal @('本文!段落 1|段落||売上の説明') (& $show '売上' @{ Target = 'Value' })
}

Test-Case 'Search-Excel: -IncludeWord のとき、古い形式の Word 文書（.doc）は探していないことを、名前と一緒に知らせる' {
    $dir = New-TestDir
    New-WordDoc (Join-Path $dir '新しい.docx') @('受注')
    New-Item -ItemType Directory -Path (Join-Path $dir '下') | Out-Null
    foreach ($n in '下/古い.doc', '~$古い.doc') { [System.IO.File]::WriteAllBytes((Join-Path $dir $n), [byte[]](0xD0, 0xCF, 0x11, 0xE0)) }
    $warn = { param($Path, $More) @(& $SearchExcel -Pattern '受注' -Path $Path @More 6>$null 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { ConvertTo-Slash ([string]$_) }) }
    $said = @(& $warn $dir @{ IncludeWord = $true })
    Assert-Equal 1 $said.Count
    Assert-Match $said[0] '（\.doc）は扱えないため、探していない文書が 1 件あります: 下/古い\.doc。「古い形式.*」（Convert-OldFormat\.ps1）で \.docx に'
    Assert-Match @(& $warn (Join-Path $dir '下/古い.doc') @{ IncludeWord = $true })[0] '古い\.doc' '.doc だけを指定したとき'
    Assert-Equal 0 @(& $warn $dir @{ NoExcel = $true } | Where-Object { $_ -match '\.doc' }).Count 'Word を探さないときは言わない'
}

Test-Case 'Search-Excel: 探していないファイル（Word・PowerPoint・PDF など）を、名前と一緒に知らせる。拡張子を選んだときは知らせない' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir 'a.xlsx') ([ordered]@{ '一覧' = @(@('受注'), @('1')) })
    New-WordDoc (Join-Path $dir '手順.docx') @('受注')
    foreach ($n in '説明.pptx', '~$説明.pptx', '図/構成.vsdx', '手順.PDF', '写真.png', 'メモ.txt', '取込.csv', '前の結果.csv', '部品.xlam', '書き換える前のファイル.txt') {
        $f = Join-Path $dir $n
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $f) | Out-Null
        [System.IO.File]::WriteAllText($f, 'x')
    }
    $slash = [System.IO.Path]::DirectorySeparatorChar
    $text = Get-HostText { & $SearchExcel 受注 $dir -OutCsv (Join-Path $dir '前の結果.csv') }
    Assert-Match $text 'Word の文書は探していません（1 件）: 手順\.docx。Word も探すときは、-IncludeWord（画面では「Word の文書も探す」）'
    Assert-Match $text ([regex]::Escape('Excel・Word ではないため、探していないファイル 6 件（'))
    foreach ($n in 'PDF 1 件', 'PowerPoint 1 件', 'Visio 1 件', 'CSV 1 件', 'テキスト 1 件', 'アドイン 1 件') { Assert-Match $text $n }
    foreach ($n in '手順.PDF', '説明.pptx', ('図{0}構成.vsdx' -f $slash), 'メモ.txt', '取込.csv', '部品.xlam') { Assert-Match $text ([regex]::Escape($n)) }
    Assert-NotMatch ($text -replace '結果を保存しました.*', '') '写真|~\$|前の結果|書き換える前' '画像・一時ファイル・前回の結果・印のファイルは知らせない'
    Assert-NotMatch (Get-HostText { & $SearchExcel 受注 $dir -IncludeWord }) 'Word の文書は探していません'
    Assert-NotMatch (Get-HostText { & $SearchExcel 受注 $dir -Extensions .xlsx }) '探していない'
    # 読める文書が 1 つも無いときも、理由が分かるように知らせる
    Assert-Match (Get-HostText { & $SearchExcel 受注 (Join-Path $dir '説明.pptx') 3>$null }) '探していないファイル 1 件（PowerPoint 1 件）: 説明\.pptx'
}

Test-Case 'Search-Excel: セルの中で、途中に改行や空白が入った語は、見つけていないことを知らせる' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir '一覧.xlsx') ([ordered]@{ '一覧' = @(@("受注`n番号", '氏　名'), @('受 注 番 号', '受注番号'), @('API Design', "受注`n番号")) })
    $run = { param([string] $Pattern, [hashtable] $Options = @{ SimpleMatch = $true }) Get-HostText { $script:r = @(& $SearchExcel -Pattern $Pattern -Path $dir @Options) } }
    $text = & $run '受注番号'
    Assert-Equal @('一覧!B2') @($r | ForEach-Object Location)
    Assert-Match $text '途中に改行や空白が入った文字は見つけていません（2 件）: ' '見つかったときも、見落とさないように知らせる'
    foreach ($p in '「受 注 番 号」（一覧.xlsx）', '「受注↵番号」（一覧.xlsx）') { Assert-True $text.Contains($p) $p }
    Assert-Match $text ([regex]::Escape('「受\s*注\s*番\s*号」を探してください'))
    Assert-NotMatch (& $run '受\s*注\s*番\s*号' @{}) '途中に改行' '案内した正規表現では、全部見つかる'
    Assert-Equal @('一覧!A1', '一覧!A2', '一覧!B2', '一覧!B3') @($r | ForEach-Object Location | Sort-Object)
    Assert-Match (& $run '氏名' @{}) '「氏　名」（一覧\.xlsx）' '正規表現の記号の無い語も同じ'
    Assert-NotMatch (& $run 'ID') '途中に改行' '英数字の間の空白は、別の語の区切り'
    foreach ($o in @{ Target = 'Comment' }, @{ SheetNamePattern = '一覧' }) { Assert-NotMatch (& $run '受注番号' (@{ SimpleMatch = $true } + $o)) '途中に改行' }
    Assert-NotMatch (& $run '注番') '前か後ろに空白' '案内は 1 つだけ'
}

Test-Case 'Find-GapText: 共有文字列とシートに直接書いた文字のどちらからも、途中に改行や空白が入った語を探す' {
    $path = Join-Path (New-TestDir) 'b.xlsx'
    New-SheetsBook $path ([ordered]@{ 'S' = @(, @('x')) })
    Set-TestZipParts $path @{
        'xl/sharedStrings.xml' = "<sst><si><t>前の説明が長い文の受注_x000D_`n番号と後の説明が長い文</t></si><si><t>受注</t></si><si><t>番号</t></si></sst>"
        'xl/worksheets/s.xml'  = '<worksheet><f>受注 番号</f><is><t>&#21463;&#27880;&#12288;&#30058;&#21495;</t></is></worksheet>'
    }
    $rx = [regex](Get-GapPattern '受注番号')
    $pkg = Open-ZipPackage -FilePath $path
    try {
        Assert-Equal @('の説明が長い文の受注↵番号と後の説明が長い') @(Find-GapText $pkg 'xl/sharedStrings.xml' @() $rx) '前後 8 文字まで。別のセルの文字とはつながない'
        Assert-Equal @('受注　番号') @(Find-GapText $pkg '' @('xl/worksheets/s.xml') $rx) '数式の文字は見ない。&#…; の文字も読む'
    }
    finally { $pkg.Zip.Dispose() }
    Assert-Equal @('ID', '受', 'あ い', '') @('ID', '受', 'あ い', '' | Where-Object { -not (Get-GapPattern $_) }) '調べない語'
    Assert-Equal '画\s*面\s*ID\s*一\s*覧' (Get-GapPattern '画面ID一覧')
}

Test-Case 'Search-Excel: 日付・金額を画面に見える形で探したとき、全角・半角の違いや空白で見つからないときに、探し方を案内する' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir '一覧.xlsx') ([ordered]@{ '一覧' = @(@('コード', '状態'), @('ＡＢＣ－１', '受注'), @('2026/12/1 に変更', '出荷')) })
    $run = { param([string] $Pattern, [hashtable] $Options = @{}) Get-HostText { $script:r = @(& $SearchExcel -Pattern $Pattern -Path $dir -SimpleMatch @Options) } }
    $text = & $run '2026年12月1日'
    Assert-Match $text '「2026/12/01」でも探してください'
    Assert-NotMatch $text '全角と半角' '案内は 1 つだけ'
    $text = & $run '2026/12/1'
    Assert-Equal 1 $r.Count '文字で入力した日付は見つかる'
    Assert-Match $text '「2026/12/01」でも探してください（「2026/12/1」では、文字で入力したものだけが見つかります）' '見つかったときも、日付のセルを見落とさないように案内する'
    Assert-NotMatch (& $run '2026/12/1' @{ Target = 'Comment' }) 'でも探してください' 'セルの値を探さないとき'
    Assert-Match (& $run 'ABC') '全角と半角は、違う文字として探しました。.*「全角と半角を区別しない」'
    Assert-NotMatch (& $run 'ABC' @{ IgnoreWidth = $true }) '全角と半角は'
    Assert-Match (& $run '受注　') '前か後ろに空白があります'
    foreach ($p in '受注', '保留') { Assert-NotMatch (& $run $p) '全角と半角は|空白|でも探してください' $p }
}
