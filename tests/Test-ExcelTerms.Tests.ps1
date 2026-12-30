#     Test-ExcelTerms.ps1 と Replace-Excel.ps1 -ListPath のテスト。フィクスチャは tests\fixtures\terms（make_fixtures.py で生成）

$TermsTool = Join-Path $script:ToolsDir 'Test-ExcelTerms.ps1'
$ReplaceTool = Join-Path $script:ToolsDir 'Replace-Excel.ps1'

function Invoke-Terms {
    param([hashtable] $Options)
    return , @(& $TermsTool @Options 6>$null 3>$null)
}

function Get-VariantKeys {
    param($Results)
    return @($Results | ForEach-Object { '{0}→{1}|{2}|{3}' -f $_.Variant, $_.Preferred, $_.Kind, $_.Count } | Sort-Object)
}

Test-Case 'Test-ExcelTerms: 用語集の揺れと、長音・全角半角の揺れを見つける' {
    $dir = Copy-Fixture 'terms'
    $r = Invoke-Terms @{ Path = $dir; Glossary = (Join-Path $dir '用語集.csv') }
    Assert-Equal (@(
        'ＩＤ→ID|全角・半角|1',
        'インタフェース→インターフェース|長音（ー）|1',
        'サーバ→サーバー|長音（ー）|1',
        'ユーザ→ユーザー|用語集|1',
        'ﾕｰｻﾞｰ→ユーザー|全角・半角|1',
        '出来る→できる|用語集|1') | Sort-Object) (Get-VariantKeys $r)
    # 「ユーザー」の中の「ユーザ」は数えない。推奨の表記の件数も出す
    Assert-Equal 2 (@($r | Where-Object Variant -eq 'ユーザ')[0].PreferredCount)
    Assert-Equal 'a.xlsx 機能!A2' (@($r | Where-Object Variant -eq 'ユーザ')[0].Examples)
    # 大文字・小文字だけの違い（Id / ID）は揺れにしない
    Assert-Equal 0 @($r | Where-Object { $_.Variant -ceq 'Id' -or $_.Preferred -ceq 'Id' }).Count
}

Test-Case 'Test-ExcelTerms: -NoAuto では用語集だけで確かめる。用語集の正しい表記は自動の検出より優先する' {
    $dir = Copy-Fixture 'terms'
    $r = Invoke-Terms @{ Path = $dir; Glossary = (Join-Path $dir '用語集.csv'); NoAuto = $true }
    Assert-Equal (@('ユーザ→ユーザー|用語集|1', '出来る→できる|用語集|1') | Sort-Object) (Get-VariantKeys $r)

    # 用語集で「サーバ」を正しい表記にすると、自動の検出も「サーバ」に合わせる
    $g = Join-Path $dir 'g2.csv'
    [System.IO.File]::WriteAllText($g, "正しい表記,揺れ`r`nサーバ,サーバー`r`n", (New-Object System.Text.UTF8Encoding($true)))
    $r = Invoke-Terms @{ Path = $dir; Glossary = $g }
    Assert-True (@($r | Where-Object { $_.Variant -eq 'サーバー' -and $_.Preferred -eq 'サーバ' }).Count -eq 1) 'サーバー→サーバ'
    Assert-Equal 0 @($r | Where-Object { $_.Variant -eq 'サーバ' }).Count '逆向きの指摘をしない'
}

Test-Case 'Test-ExcelTerms: 用語集が無いときは、自動では見つけない違いがあることを知らせる' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir 'a.xlsx') ([ordered]@{ 'S' = @(@('申込書', '申し込み書'), @('登録できる', '登録出来る')) })
    $terms = Join-Path $script:ToolsDir 'Test-ExcelTerms.ps1'
    $text = Get-HostText { $null = & $terms -Path $dir }
    Assert-Match $text '表記ゆれ 0 種類'
    Assert-Match $text '「申込／申し込み」「出来る／できる」のような違いは、用語集.*を入れたときだけ調べます'
    $list = Join-Path (New-TestDir) '用語集.csv'
    @('正しい表記,揺れ', '申込,申し込み', 'できる,出来る') | Set-Content -LiteralPath $list -Encoding UTF8
    $text = Get-HostText { $null = & $terms -Path $dir -Glossary $list }
    Assert-Match $text '表記ゆれ 2 種類'
    Assert-NotMatch $text '入れたときだけ'
}

Test-Case 'Test-ExcelTerms: -OutCsv の置換リストを Replace-Excel -ListPath に渡すと、揺れがなくなる' {
    $dir = Copy-Fixture 'terms'
    $csv = Join-Path (New-TestDir) 'list.csv'
    $null = Invoke-Terms @{ Path = $dir; Glossary = (Join-Path $dir '用語集.csv'); OutCsv = $csv }
    $rows = @(Import-Csv -LiteralPath $csv -Encoding UTF8)
    Assert-Equal 6 $rows.Count
    Assert-Equal '置換前|置換後|正規表現|種類|件数|例' (@($rows[0].PSObject.Properties | ForEach-Object { $_.Name }) -join '|')

    $replaced = @(& $ReplaceTool -ListPath $csv -Path $dir -Force 6>$null 3>$null)
    Assert-Equal 6 @($replaced | Where-Object Result -eq '置換').Count
    $after = Invoke-Terms @{ Path = $dir; Glossary = (Join-Path $dir '用語集.csv') }
    Assert-Equal 0 $after.Count ((Get-VariantKeys $after) -join ', ')
    # 置換後の文字の一部（「ユーザー管理」の「ユーザ」）は置換しない
    $texts = @(& (Join-Path $script:ToolsDir 'Search-Excel.ps1') -Pattern 'ユーザ' -Path $dir 6>$null | ForEach-Object { $_.Text } | Sort-Object)
    Assert-Equal (@('ユーザーIDを入力', 'ユーザー一覧', 'ユーザー管理', 'ユーザー登録') | Sort-Object) $texts
}

Test-Case 'Replace-Excel: -ListPath は Shift_JIS の CSV と正規表現の行も扱え、何度実行しても同じ結果になる' {
    $dir = Copy-Fixture 'terms'
    $csv = Join-Path (New-TestDir) 'list.csv'
    $sjis = [System.Text.Encoding]::GetEncoding(932)
    [System.IO.File]::WriteAllText($csv, "置換前,置換後,正規表現`r`nユーザ,ユーザー,`r`n(変更|削除)出来る,`$1できる,○`r`n", $sjis)
    $r = @(& $ReplaceTool -ListPath $csv -Path $dir -Force 6>$null 3>$null)
    Assert-Equal (@('a.xlsx|機能!A2|ユーザ登録 → ユーザー登録', 'b.xlsx|画面!A4|変更出来る → 変更できる') | Sort-Object) @($r | ForEach-Object { '{0}|{1}|{2}' -f $_.File, $_.Location, $_.Change } | Sort-Object)
    # 2 回目は置換する箇所がない（「ユーザー」の中の「ユーザ」を置換して「ユーザーー」にしない）
    $again = @(& $ReplaceTool -ListPath $csv -Path $dir -Force 6>$null 3>$null)
    Assert-Equal 0 $again.Count
    $single = @(& $ReplaceTool -Pattern 'ユーザ' -Replacement 'ユーザー' -Path $dir -SimpleMatch -Force 6>$null 3>$null)
    Assert-Equal 0 $single.Count '-Pattern でも同じ'
}

Test-Case 'Replace-Excel: -ListPath と -Pattern の指定の誤りを知らせる' {
    $dir = Copy-Fixture 'terms'
    Assert-Throws { & $ReplaceTool -Pattern 'a' -ListPath (Join-Path $dir '用語集.csv') -Path $dir -Force 6>$null } '同時に指定できません'
    Assert-Throws { & $ReplaceTool -ListPath (Join-Path $dir '用語集.csv') -Path $dir -Force 6>$null } '「置換前」「置換後」の列'
    Assert-Throws { & $ReplaceTool -Pattern 'a' -Path $dir -Force 6>$null } '-Replacement'
    Assert-Throws { & $ReplaceTool -Path $dir -Force 6>$null } '-ListPath'
}

Test-Case 'Test-ExcelTerms: -OutXlsx の「条件」のシートに、どこで何を調べたかを残す' {
    $dir = (Get-Item -LiteralPath (New-TestDir)).FullName
    $file = Join-Path $dir 'a.xlsx'; $csv = Join-Path $dir '用語集.csv'; $out = Join-Path (New-TestDir) 'r.xlsx'
    New-SheetsBook $file ([ordered]@{ '一覧' = @(@('ユーザ', '申し込み'), @('ユーザー', '申込'), @('ユーザー', 'x')) })
    [System.IO.File]::WriteAllText($csv, "正しい表記,揺れ`r`n申込,申し込み", (New-Object System.Text.UTF8Encoding($true)))
    $run = { param([hashtable] $Options) $null = & $TermsTool -OutXlsx $out @Options 6>$null 3>$null; return Read-ConditionSheet $out }
    Assert-Equal @('結果=表記ゆれ 1 種類（1 か所）', '調べたファイル=1 件', "調べた場所=$dir", '中のフォルダ=調べた', '用語集=使っていない', '長音と全角・半角の違い=調べた', '調べたところ=セルの値、コメント、図形やグラフの文字', 'Word の文書=調べていない') @(& $run @{ Path = $dir })
    Assert-Equal @('表記ゆれ', '出現箇所', '調べたファイル', '条件') (Read-XlsxSheet $out).Sheets
    Assert-Equal @('結果=表記ゆれ 1 種類（1 か所）', '調べたファイル=1 件', "調べた場所=$file", "用語集=$csv", '長音と全角・半角の違い=調べていない', '調べたところ=セルの値、シート名', 'Word の文書=調べた') @(& $run @{ Path = $file; Glossary = $csv; NoAuto = $true; Target = @('SheetName', 'Value'); IncludeWord = $true })
}

Test-Case 'Test-ExcelTerms: -OutXlsx で出現箇所へのリンク付きの一覧を保存する' {
    $dir = Copy-Fixture 'terms'
    $out = Join-Path (New-TestDir) 'terms.xlsx'
    $null = Invoke-Terms @{ Path = $dir; OutXlsx = $out }
    $summary = Read-XlsxSheet -Path $out -Index 1
    Assert-Equal '直す（× なら変えない）|揺れ|そろえる表記（書き換えられます）|種類|件数|推奨|推奨の件数|ファイル数|例' (@('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I' | ForEach-Object { $summary.Rows[1][$_] }) -join '|')
    Assert-Equal @('○') @(2..6 | ForEach-Object { $summary.Rows[$_]['A'] } | Select-Object -Unique) '最初は全部 ○'
    Assert-Equal 6 $summary.Rows.Count '見出しと、用語集なしで見つかる 5 種類（ユーザ も自動で見つかる）'
    $detail = Read-XlsxSheet -Path $out -Index 2
    Assert-True (@($detail.Links | Where-Object { $_.Location -eq "'機能'!A4" }).Count -eq 1) 'ＩＤ の出現箇所へのリンク'
    # 揺れている語だけを赤い太字にする
    $words = @($detail.Rows.Keys | Sort-Object | Where-Object { $_ -ge 2 } | ForEach-Object { $detail.Rows[$_]['B'] })
    $marked = @(Read-MarkedColumn $out 'G' 2)
    for ($i = 0; $i -lt $words.Count; $i++) { Assert-True $marked[$i].Contains('【' + $words[$i] + '】') "$($words[$i]): $($marked[$i])" }
}

Test-Case 'Test-ExcelTerms: -IncludeWord で Word の文書の揺れも数え、出現箇所のリンクは文書を開くだけにする' {
    $dir = Copy-Fixture 'terms'
    $fs = [System.IO.File]::Create((Join-Path $dir '基本設計書.docx'))
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
    $sw = New-Object System.IO.StreamWriter($zip.CreateEntry('word/document.xml').Open(), (New-Object System.Text.UTF8Encoding($false)))
    $sw.Write('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>サーバーを再起動する</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>ＩＤ</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>')
    $sw.Dispose(); $zip.Dispose(); $fs.Dispose()

    $before = Invoke-Terms @{ Path = $dir }
    Assert-Equal 1 (@($before | Where-Object Variant -eq 'サーバ')[0].PreferredCount) '-IncludeWord が無ければ Word は調べない'
    $out = Join-Path (New-TestDir) 'terms.xlsx'
    $text = Get-HostText { $script:r = @(& $TermsTool -Path $dir -IncludeWord -OutXlsx $out 3>$null) }
    Assert-Equal '1|2|2' ('{0}|{1}|{2}' -f @($script:r | Where-Object Variant -eq 'サーバ')[0].Count, @($script:r | Where-Object Variant -eq 'サーバ')[0].PreferredCount, @($script:r | Where-Object Variant -ceq 'ＩＤ')[0].Count) 'Word の本文の「サーバー」と表の「ＩＤ」も数える'
    Assert-NotMatch $text '-IncludeWord を付けると' '置換リストを作らないときは、そのまま直せる（-Plan）'
    Assert-Match $text '次にすること: この Excel の「表記ゆれ」のシートで'
    $text = Get-HostText { $null = & $TermsTool -Path $dir -IncludeWord -OutCsv (Join-Path (New-TestDir) 'list.csv') 3>$null }
    Assert-Match $text '置換リストで直すとき、Word の文書の揺れ（基本設計書\.docx）は、Replace-Excel\.ps1 に -IncludeWord を付けると一緒に直せます'
    $detail = Read-XlsxSheet -Path $out -Index 2
    $wordLinks = @($detail.Links | Where-Object { $_.Target -like '*基本設計書.docx' })
    Assert-Equal 1 $wordLinks.Count '揺れ（ＩＤ）の出現箇所'
    Assert-True (@($wordLinks | Where-Object { $_.Location }).Count -eq 0) 'Word はセルの場所を付けない'
}

Test-Case 'Test-ExcelTerms: -OutCsv の自動の検出の行は、見つけた語だけを置換する正規表現にし、長い表記から並べる（ほかの語や長い揺れの一部を置換しない）' {
    $dir = New-TestDir
    $cells = @('モニター設定', 'モニター一覧', 'モニタ画面', 'モニタリング方式', 'ユーザー', 'ユーザー', 'ユーザー', 'ﾕｰｻﾞ登録', 'ﾕｰｻﾞ一覧', 'ﾕｰｻﾞｰ管理', 'ID', 'ＩＤ番号', 'ＩＤＥ環境', 'ｉｄ')
    New-SheetsBook (Join-Path $dir 'a.xlsx') ([ordered]@{ '機能' = @(, @('項目')) + @($cells | ForEach-Object { , @($_) }) })
    $csv = Join-Path (New-TestDir) 'list.csv'
    $null = Invoke-Terms @{ Path = $dir; OutCsv = $csv }
    $rows = @(Import-Csv -LiteralPath $csv -Encoding UTF8)
    $kana = '(?<![ァ-ヴーｦ-ﾟ]){0}(?![ァ-ヴーｦ-ﾟ])'
    $alnum = '(?-i)(?<![A-Za-z0-9Ａ-Ｚａ-ｚ０-９]){0}(?![A-Za-z0-9Ａ-Ｚａ-ｚ０-９])'
    Assert-Equal @(($kana -f 'ﾕｰｻﾞｰ'), ($kana -f 'ﾕｰｻﾞ'), ($kana -f 'モニタ'), ($alnum -f 'ＩＤ')) @($rows | ForEach-Object { $_.'置換前' }) '長い表記から、前後にカタカナ・英数字が続かない語だけに一致する正規表現'
    Assert-Equal @('○', '○', '○', '○') @($rows | ForEach-Object { $_.'正規表現' })

    $null = & $ReplaceTool -ListPath $csv -Path $dir -Force 6>$null 3>$null
    $texts = @(& (Join-Path $script:ToolsDir 'Search-Excel.ps1') -Pattern '\S' -Path $dir -Target Value 6>$null | Where-Object Cell -ne 'A1' | ForEach-Object { $_.Text } | Sort-Object)
    # 「モニタリング」「ＩＤＥ」は別の語。「ﾕｰｻﾞｰ」の中の「ﾕｰｻﾞ」は置換しない（「ユーザーｰ管理」にしない）。
    # 大文字・小文字の違う「ｉｄ」は、揺れとして見つけていないので置換しない
    Assert-Equal (@('モニター設定', 'モニター一覧', 'モニター画面', 'モニタリング方式', 'ユーザー', 'ユーザー', 'ユーザー', 'ユーザー登録', 'ユーザー一覧', 'ユーザー管理', 'ID', 'ID番号', 'ＩＤＥ環境', 'ｉｄ') | Sort-Object) $texts
    Assert-Equal 0 (Invoke-Terms @{ Path = $dir }).Count '揺れがなくなる'
}

Test-Case 'Test-ExcelTerms: 全角の英数字と半角カタカナは推奨にしない。半角カタカナしか無ければ、全角にした表記のうち多い方（同じ数なら長音のある方）を推奨にする' {
    $dir = New-TestDir
    # 表記の順（実行ごとに変わるハッシュの順）によらないことを、いくつもの語で確かめる
    $cells = @('ＩＤ', 'ＩＤ', 'ＩＤ', 'ID',
        'ｻｰﾊﾞ', 'ｻｰﾊﾞ', 'ｻｰﾊﾞｰ', 'ﾌﾟﾘﾝﾀ', 'ﾌﾟﾘﾝﾀ', 'ﾌﾟﾘﾝﾀｰ', 'ｺﾝﾋﾟｭｰﾀ', 'ｺﾝﾋﾟｭｰﾀ', 'ｺﾝﾋﾟｭｰﾀｰ',
        'ﾓﾆﾀｰ', 'ﾓﾆﾀｰ', 'ﾓﾆﾀ', 'ﾌｫﾙﾀﾞｰ', 'ﾌｫﾙﾀﾞｰ', 'ﾌｫﾙﾀﾞ', 'ﾒﾓﾘ', 'ﾒﾓﾘｰ')
    New-SheetsBook (Join-Path $dir 'a.xlsx') ([ordered]@{ 'S' = @(, @('項目')) + @($cells | ForEach-Object { , @($_) }) })
    $r = Invoke-Terms @{ Path = $dir }
    Assert-Equal (@('ＩＤ→ID|全角・半角|3',
            'ｻｰﾊﾞ→サーバ|全角・半角|2', 'ｻｰﾊﾞｰ→サーバ|長音（ー）|1', 'ﾌﾟﾘﾝﾀ→プリンタ|全角・半角|2', 'ﾌﾟﾘﾝﾀｰ→プリンタ|長音（ー）|1',
            'ｺﾝﾋﾟｭｰﾀ→コンピュータ|全角・半角|2', 'ｺﾝﾋﾟｭｰﾀｰ→コンピュータ|長音（ー）|1', 'ﾓﾆﾀｰ→モニター|全角・半角|2', 'ﾓﾆﾀ→モニター|長音（ー）|1',
            'ﾌｫﾙﾀﾞｰ→フォルダー|全角・半角|2', 'ﾌｫﾙﾀﾞ→フォルダー|長音（ー）|1', 'ﾒﾓﾘｰ→メモリー|全角・半角|1', 'ﾒﾓﾘ→メモリー|長音（ー）|1') | Sort-Object) (Get-VariantKeys $r)
    # 件数と推奨が同じ行は、揺れの表記の順に並べる（実行ごとに順が変わらない）
    Assert-Equal 'ﾒﾓﾘ|ﾒﾓﾘｰ' (@($r | Where-Object Preferred -eq 'メモリー' | ForEach-Object { $_.Variant }) -join '|')
}

Test-Case 'Test-ExcelTerms: 推奨の表記の件数は、揺れの中の箇所（揺れ「サーバー」の中の「サーバ」）を数えず、同じ正しい表記の行が複数あっても重ねて数えない' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir 'a.xlsx') ([ordered]@{ 'S' = @(@('項目'), @('サーバー'), @('サーバ'), @('サーバ'), @('サーバ'), @('ユーザー'), @('ユーザ'), @('ﾕｰｻﾞｰ')) })
    $g = Join-Path (New-TestDir) 'g.csv'
    [System.IO.File]::WriteAllText($g, "正しい表記,揺れ`r`nサーバ,サーバー`r`nユーザー,ユーザ`r`nユーザー,ﾕｰｻﾞｰ`r`n", (New-Object System.Text.UTF8Encoding($true)))
    $r = Invoke-Terms @{ Path = $dir; Glossary = $g; NoAuto = $true }
    Assert-Equal (@('サーバー→サーバ|1|3', 'ユーザ→ユーザー|1|1', 'ﾕｰｻﾞｰ→ユーザー|1|1') | Sort-Object) @($r | ForEach-Object { '{0}→{1}|{2}|{3}' -f $_.Variant, $_.Preferred, $_.Count, $_.PreferredCount } | Sort-Object)
}

function New-TermsPlan {
    #     表記ゆれのある設計書と、見つけた一覧（Plan）を作る
    $dir = New-TestDir
    $docs = Join-Path $dir '設計書'
    New-Item -ItemType Directory -Path $docs | Out-Null
    New-SheetsBook (Join-Path $docs 'a.xlsx') ([ordered]@{ '画面' = @(@('ユーザ登録とユーザ一覧'), @('ユーザー管理'), @('サーバの設定'), @('ＩＤを入力'), @('モニタリング'), @('モニタ'), @('ユーザー')) })
    New-SheetsBook (Join-Path $docs 'b.xlsx') ([ordered]@{ '画面' = @(@('サーバー'), @('サーバー'), @('サーバー'), @('ID'), @('ID'), @('ID'), @('モニター'), @('モニター'), @('ユーザ')) })
    New-ReplaceDocx (Join-Path $docs '手順.docx') '@P{ＩＤ と サーバ}'
    $plan = Join-Path $dir '表記ゆれ.xlsx'
    $null = & $TermsTool $docs -IncludeWord -OutXlsx $plan 6>$null 3>$null
    return [pscustomobject]@{ Dir = $dir; Docs = $docs; Plan = $plan; Backup = (Join-Path $dir '控え') }
}

function Find-PlanCell {
    #     シート（番号）の中で、列の文字が Text の最初の行の、別の列のセル（A2 など）
    param([string] $Path, [int] $Index, [string] $Column, [string] $Text, [string] $To)
    $sheet = Read-XlsxSheet -Path $Path -Index $Index
    return $sheet.Rows.Keys | Sort-Object | Where-Object { [string]$sheet.Rows[$_][$Column] -ceq $Text } | Select-Object -First 1 | ForEach-Object { "$To$_" }
}

function Get-DocTexts {
    param([string] $Path)
    return @(& (Join-Path $script:ToolsDir 'Search-Excel.ps1') -Pattern '\S' -Path $Path -IncludeWord -Target Value 6>$null | ForEach-Object { '{0}={1}' -f $_.File, $_.Text })
}

Test-Case 'Test-ExcelTerms: -Plan は、選んだとおりに直す。× にした語・場所と、別の語（モニタリング）は変えず、Word も一緒に直す' {
    $p = New-TermsPlan
    Set-CellValues $p.Plan '表記ゆれ' @{ (Find-PlanCell $p.Plan 1 'B' 'サーバ' 'A') = '×' }
    Set-CellValues $p.Plan '出現箇所' @{ (Find-PlanCell $p.Plan 2 'E' '画面!A7' 'A') = '×' }

    $before = Get-DocTexts $p.Docs
    $r = @(& $TermsTool -Plan $p.Plan -WhatIf 6>$null 3>$null)
    Assert-Equal @('置換予定') @($r | ForEach-Object { $_.Result } | Select-Object -Unique)
    Assert-Equal $before (Get-DocTexts $p.Docs) '-WhatIf では変えない'

    $out = Join-Path $p.Dir '結果.xlsx'
    $text = Get-HostText { $script:r = @(& $TermsTool -Plan $p.Plan -Force -BackupDir $p.Backup -OutXlsx $out 3>$null) }
    Assert-Equal @('a.xlsx=ユーザ登録とユーザ一覧', 'a.xlsx=ユーザ管理', 'a.xlsx=サーバの設定', 'a.xlsx=IDを入力', 'a.xlsx=モニタリング', 'a.xlsx=モニター', 'a.xlsx=ユーザー',
        'b.xlsx=サーバー', 'b.xlsx=サーバー', 'b.xlsx=サーバー', 'b.xlsx=ID', 'b.xlsx=ID', 'b.xlsx=ID', 'b.xlsx=モニター', 'b.xlsx=モニター', 'b.xlsx=ユーザ', '手順.docx=ID と サーバ') (Get-DocTexts $p.Docs)
    Assert-Match $text '「出現箇所」で × にした 1 か所は、そのままにします'
    Assert-Match $text '表記をそろえました: 4 か所'
    Assert-True (Test-Path -LiteralPath (Join-Path $p.Backup 'a.xlsx')) '書き換える前のファイルを残す'
    Assert-True (@(Read-ConditionSheet $out) -contains "元にした一覧=$($p.Plan)") '「条件」のシートには、一時的に作った一覧ではなく、選んだ一覧の場所を書く'
    Assert-Match (Get-HostText { $null = & $TermsTool -Plan $p.Plan -Force 3>$null }) '直す所がありませんでした' 'もう一度実行しても、何も変えない'
}

Test-Case 'Test-ExcelTerms: -Plan で「そろえる表記」を推奨から変えると、推奨で書いてある所も、調べた全部のファイルで直す' {
    $p = New-TermsPlan
    Set-CellValues $p.Plan '表記ゆれ' @{ (Find-PlanCell $p.Plan 1 'B' 'ユーザー' 'C') = 'ユーザー'; (Find-PlanCell $p.Plan 1 'B' 'サーバ' 'A') = '×'; (Find-PlanCell $p.Plan 1 'B' 'モニタ' 'A') = '×'; (Find-PlanCell $p.Plan 1 'B' 'ＩＤ' 'A') = '×' }
    $text = Get-HostText { $script:r = @(& $TermsTool -Plan $p.Plan -Force 3>$null) }
    Assert-Match $text '「ユーザー」にそろえるので、いま「ユーザ」と書いてある所（3 か所）も変えます'
    Assert-Equal @('a.xlsx|画面!A1|ユーザ登録とユーザ一覧 → ユーザー登録とユーザー一覧', 'b.xlsx|画面!A9|ユーザ → ユーザー') @($script:r | ForEach-Object { '{0}|{1}|{2}' -f $_.File, $_.Location, $_.Change }) 'b.xlsx には、揺れ（ユーザー）が無くても直す'
}

Test-Case 'Test-ExcelTerms: -Plan は、一覧の書き間違い・調べた後に増えた所・無くなったファイルを知らせ、書き間違いがあれば何も変えない' {
    $p = New-TermsPlan
    $good = [System.IO.File]::ReadAllBytes($p.Plan)
    $before = Get-DocTexts $p.Docs
    Set-CellValues $p.Plan '表記ゆれ' @{ A2 = 'はい'; C3 = ' ' }
    Assert-Throws { & $TermsTool -Plan $p.Plan -Force 6>$null 3>$null } '「直す」は、○ か × にしてください（いまは「はい」）[\s\S]*3 行目: .*「そろえる表記」が空欄です'
    Assert-Equal $before (Get-DocTexts $p.Docs)
    Assert-Throws { & $TermsTool -Plan (Join-Path $p.Docs 'a.xlsx') -Force 6>$null } '表記ゆれの一覧ではないようです'

    [System.IO.File]::WriteAllBytes($p.Plan, $good)
    Set-CellValues (Join-Path $p.Docs 'a.xlsx') '画面' @{ A5 = 'サーバを足した' }
    Remove-Item -LiteralPath (Join-Path $p.Docs '手順.docx')
    $warnings = @(& $TermsTool -Plan $p.Plan -Force 3>&1 6>$null | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message }) -join "`n"
    Assert-Match $warnings 'ファイルが見つからないので、直していません（1 件）: 手順\.docx'
    Assert-Match $warnings '一覧に無い所が 1 か所あります'
    Assert-True ((Get-DocTexts $p.Docs) -contains 'a.xlsx=サーバを足した')
}

Test-Case 'Test-ExcelTerms: -Plan は、同じセルに同じ語がいくつもあるとき、× にした所だけを残す。数が変わっていて分からなければ、直さずに知らせる' {
    $dir = New-TestDir
    $book = Join-Path $dir 'a.xlsx'
    New-SheetsBook $book ([ordered]@{ '画面' = @(@('ユーザ 1・ユーザ 2・ユーザ 3'), @('ユーザー'), @('ユーザー'), @('ユーザー'), @('ユーザー')) })
    $plan = Join-Path (New-TestDir) '表記ゆれ.xlsx'
    $null = & $TermsTool $book -OutXlsx $plan 6>$null
    Set-CellValues $plan '出現箇所' @{ A3 = '×' }
    $good = [System.IO.File]::ReadAllBytes($book)
    $null = & $TermsTool -Plan $plan -Force 6>$null
    Assert-Equal 'a.xlsx=ユーザー 1・ユーザ 2・ユーザー 3' (Get-DocTexts $dir)[0]

    [System.IO.File]::WriteAllBytes($book, $good)
    Set-CellValues $book '画面' @{ A1 = 'ユーザ 2・ユーザ 3' }
    $warnings = @(& $TermsTool -Plan $plan -Force 3>&1 6>$null | ForEach-Object { "$_" }) -join "`n"
    Assert-Match $warnings 'どれを × にしたのか分からないので、直していません（1 か所）: a\.xlsx 画面!A1'
    Assert-Equal 'a.xlsx=ユーザ 2・ユーザ 3' (Get-DocTexts $dir)[0]
}

Test-Case 'Test-ExcelTerms: -Plan で、元の表記を含む長い表記にそろえても、もうその表記の所は変えない（申込みみ にならない）' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir 'a.xlsx') ([ordered]@{ '画面' = @(@('申込の一覧'), @('申込みの一覧'), @('お申し込み'), @('申込と申込みと申し込み')) })
    $glossary = Join-Path (New-TestDir) '用語集.csv'
    Set-Content -LiteralPath $glossary -Value @('正しい表記,揺れ', '申込,申し込み') -Encoding UTF8
    $plan = Join-Path (New-TestDir) '表記ゆれ.xlsx'
    $null = & $TermsTool $dir -Glossary $glossary -NoAuto -OutXlsx $plan 6>$null
    Assert-Equal @('○', '申し込み', '申込') @('A', 'B', 'C' | ForEach-Object { (Read-XlsxSheet $plan).Rows[2][$_] })
    Set-CellValues $plan '表記ゆれ' @{ C2 = '申込み' }
    $null = & $TermsTool -Plan $plan -Force 6>$null
    $expected = @('a.xlsx=申込みの一覧', 'a.xlsx=申込みの一覧', 'a.xlsx=お申込み', 'a.xlsx=申込みと申込みと申込み')
    Assert-Equal $expected (Get-DocTexts $dir)
    Assert-Match (Get-HostText { $null = & $TermsTool -Plan $plan -Force }) '直す所がありませんでした'
    Assert-Equal $expected (Get-DocTexts $dir) 'もう一度実行しても変わらない'
}

Test-Case 'Test-ExcelTerms: Get-Help でヘルプが表示される' {
    $h = Get-Help $TermsTool
    Assert-Match $h.Synopsis '表記ゆれ'
    Assert-True (@($h.parameters.parameter | Where-Object { $_.name -notin @('WhatIf', 'Confirm') -and -not $_.description }).Count -eq 0) '説明のないパラメーター'
}
