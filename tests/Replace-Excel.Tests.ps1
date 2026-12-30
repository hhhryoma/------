#     Replace-Excel.ps1 のテスト。フィクスチャは tests\fixtures\replace と tests\fixtures\grep（make_fixtures.py で生成）

$ReplaceExcel = Join-Path $script:ToolsDir 'Replace-Excel.ps1'
$SearchExcel = Join-Path $script:ToolsDir 'Search-Excel.ps1'

function Invoke-Replace {
    param([hashtable] $Options)
    return , @(& $ReplaceExcel @Options 6>$null 3>$null)
}

function Get-Texts {
    #     Search-Excel で、ファイルの中の文字を「場所=文字」の一覧にする
    param([string] $Path, [string] $Pattern = '[\s\S]')
    return @(& $SearchExcel -Pattern $Pattern -Path ([System.Management.Automation.WildcardPattern]::Escape($Path)) -Target Value, Comment, Shape 6>$null 3>$null |
        ForEach-Object { '{0}={1}' -f $_.Location, $_.Text } | Sort-Object)
}

function Read-PartText {
    param([string] $Path, [string] $Name)
    $fs = [System.IO.File]::OpenRead($Path)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
        $sr = New-Object System.IO.StreamReader($zip.GetEntry($Name).Open())
        try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
    }
    finally { $fs.Dispose() }
}

function Assert-WellFormed {
    #     xlsx の中の XML がすべて読めることを確かめる
    param([string] $Path)
    $fs = [System.IO.File]::OpenRead($Path)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
        foreach ($e in $zip.Entries) {
            if ($e.FullName -notmatch '\.(xml|rels)$') { continue }
            $sr = New-Object System.IO.StreamReader($e.Open())
            try { $null = [xml]$sr.ReadToEnd() } catch { throw "$($e.FullName) が XML として読めません: $($_.Exception.Message)" } finally { $sr.Dispose() }
        }
    }
    finally { $fs.Dispose() }
}

Test-Case 'Replace-Excel: -WhatIf では置換する箇所を示すだけで、ファイルを変えない' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'shared.xlsx'
    $hash = (Get-FileHash -LiteralPath $file).Hash
    $r = Invoke-Replace @{ Pattern = '受注管理システム'; Replacement = '販売管理システム'; Path = $file; SimpleMatch = $true; WhatIf = $true }
    Assert-Equal @('本文!A1', '表紙!A1', '表紙!A2') @($r | ForEach-Object { $_.Location } | Sort-Object)
    Assert-Equal @('置換予定') @($r | ForEach-Object { $_.Result } | Sort-Object -Unique)
    Assert-Equal '受注管理システム 基本設計書 → 販売管理システム 基本設計書' (@($r | Where-Object Location -eq '表紙!A1')[0].Change)
    Assert-Equal $hash (Get-FileHash -LiteralPath $file).Hash 'ファイルが変わっています'
}

Test-Case 'Replace-Excel: 共有文字列を置換し、ふりがなは消し、ほかの文字列は変えない' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'shared.xlsx'
    $before = Get-Texts $file
    $r = Invoke-Replace @{ Pattern = '受注管理システム'; Replacement = '販売管理システム'; Path = $file; SimpleMatch = $true; Force = $true }
    Assert-Equal @('置換') @($r | ForEach-Object { $_.Result } | Sort-Object -Unique)
    Assert-WellFormed $file
    $expected = @($before | ForEach-Object { $_.Replace('受注管理システム', '販売管理システム') } | Sort-Object)
    Assert-Equal $expected (Get-Texts $file)
    $sst = Read-PartText $file 'xl/sharedStrings.xml'
    Assert-NotMatch $sst 'ジュチュウ' '置換した文字列のふりがなが残っています'
    Assert-Match $sst '<si><t xml:space="preserve">販売管理システム</t><phoneticPr fontId="1" ?/></si>' 'ふりがなの設定（phoneticPr）は残す'
}

Test-Case 'Replace-Excel: 対象外のシートと共有している文字列は、元の文字列を残して対象のセルだけ付け替える' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'shared.xlsx'
    $r = Invoke-Replace @{ Pattern = '受注管理システム'; Replacement = '販売管理システム'; Path = $file; SimpleMatch = $true; Force = $true; SheetNamePattern = '^表紙$' }
    Assert-Equal @('表紙!A1', '表紙!A2') @($r | ForEach-Object { $_.Location } | Sort-Object)
    $texts = Get-Texts $file
    Assert-True ($texts -contains '本文!A1=受注管理システム') '対象外のシートの文字は元のまま'
    Assert-True ($texts -contains '表紙!A2=販売管理システム') '対象のシートの同じ文字列は置換'
    $sst = Read-PartText $file 'xl/sharedStrings.xml'
    Assert-Match $sst 'uniqueCount="6"' '置換後の文字列を 1 つ足す'
}

Test-Case 'Replace-Excel: 正規表現の $1 を使え、書式の違う部分にまたがる文字も置換できる' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'shared.xlsx'
    # 「第1.0版」は LibreOffice がフォントごとに 3 つの部分（第 / 1.0 / 版）に分けて保存している
    Assert-Match (Read-PartText $file 'xl/sharedStrings.xml') '<t xml:space="preserve">第</t></r><r>.*?<t xml:space="preserve">1.0</t>' '前提: 部分に分かれている'
    $null = Invoke-Replace @{ Pattern = '第(\d+)\.0版'; Replacement = '第$1.1版'; Path = $file; Force = $true }
    Assert-True ((Get-Texts $file) -contains '表紙!A3=第1.1版')
}

Test-Case 'Replace-Excel: 文字列の一部だけの書式（赤字）は、置換していない文字ではそのまま' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'shared.xlsx'
    $null = Invoke-Replace @{ Pattern = '客の正式'; Replacement = '客X'; Path = $file; Force = $true }
    Assert-True ((Get-Texts $file) -contains '本文!B1=顧客X名称')
    # 一致の先頭がある部分（黒の「顧客の」）に置換後の文字が入り、赤の部分には「名称」が残る
    Assert-Match (Read-PartText $file 'xl/sharedStrings.xml') '<t xml:space="preserve">顧客X</t></r><r><rPr>(?:(?!</rPr>).)*FFFF0000(?:(?!</rPr>).)*</rPr><t xml:space="preserve">名称</t>'
}

Test-Case 'Replace-Excel: ピボットテーブルの元の表の見出しを置換したときは、更新で項目が外れることを知らせる' {
    $dir = New-TestDir
    $main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    $make = {
        param($Name, $Source)
        $file = Join-Path $dir $Name
        New-SheetsBook $file ([ordered]@{ '明細' = @(@('受注番号', '金額', '受注メモ'), @('受注1', '10', '受注2')); '集計' = @(@('受注の集計'), @('x')) })
        Set-TestZipParts $file @{ 'xl/pivotCache/pivotCacheDefinition1.xml' = "<pivotCacheDefinition $main><cacheSource type=`"worksheet`"><worksheetSource $Source/></cacheSource></pivotCacheDefinition>" }
        $file
    }
    $replace = @{ Pattern = '受注'; Replacement = '販売'; SimpleMatch = $true; Force = $true }
    $message = 'a.xlsx: ピボットテーブルの元の表の見出しを置換{0}（明細!A1）。ピボットテーブルを更新すると、その項目が表から外れるので、項目を置き直してください'
    # 範囲の外の見出し（C1）・中の行・ほかのシートは知らせない
    $a = & $make 'a.xlsx' 'ref="A1:B2" sheet="明細"'
    $null = & $ReplaceExcel @replace -Path $a -WhatIf -WarningVariable w -WarningAction SilentlyContinue 6>$null
    Assert-Equal @($message -f 'します') @($w | ForEach-Object { $_.Message })
    $null = & $ReplaceExcel @replace -Path $a -WarningVariable w -WarningAction SilentlyContinue 6>$null
    Assert-Equal @($message -f 'しました') @($w | ForEach-Object { $_.Message })
    # 列だけの範囲は 1 行目が見出し。見出しを変えないときは知らせない
    $b = & $make 'b.xlsx' 'ref="A:C" sheet="明細"'
    $null = & $ReplaceExcel @replace -Path $b -WarningVariable w -WarningAction SilentlyContinue 6>$null
    Assert-Match (@($w) | ForEach-Object { $_.Message }) '（明細!A1、明細!C1）'
    $c = & $make 'c.xlsx' 'ref="A2:C2" sheet="集計"'
    $null = & $ReplaceExcel @replace -Path $c -WarningVariable w -WarningAction SilentlyContinue 6>$null
    Assert-Equal 0 @($w).Count
}

Test-Case 'Replace-Excel: テーブルの見出しは置換せず知らせる。セル内の文字列・コメントは置換する' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'table.xlsx'
    $table = Read-PartText $file 'xl/tables/table1.xml'
    $w = $null
    $r = @(& $ReplaceExcel -Pattern 'TODO' -Replacement '済' -Path $file -Force -WarningVariable w -WarningAction SilentlyContinue 6>$null)
    Assert-Equal @('一覧!A2|コメント', '一覧!A2|値') @($r | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Kind } | Sort-Object)
    Assert-Match (($w | ForEach-Object { $_.Message }) -join "`n") 'テーブルの見出し.*一覧!A1'
    $texts = Get-Texts $file
    Assert-True ($texts -contains '一覧!A1=TODO列') '見出しは元のまま'
    Assert-True ($texts -contains '一覧!A2=済値')
    Assert-True ($texts -contains '一覧!A2=済: 確認') 'コメント'
    Assert-Equal $table (Read-PartText $file 'xl/tables/table1.xml') 'テーブルの定義は変えない'
}

Test-Case 'Replace-Excel: -Target Formula で数式を置換し、開いたときに再計算させる' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'table.xlsx'
    $r = Invoke-Replace @{ Pattern = 'B3\)'; Replacement = 'B4)'; Path = $file; Target = 'Formula'; Force = $true }
    Assert-Equal '一覧!C2|数式|=SUM(B2:B3) → =SUM(B2:B4)' ('{0}|{1}|{2}' -f $r[0].Location, $r[0].Kind, $r[0].Change)
    Assert-Match (Read-PartText $file 'xl/worksheets/sheet1.xml') '<f>SUM\(B2:B4\)</f>'
    Assert-Match (Read-PartText $file 'xl/workbook.xml') '<calcPr [^>]*fullCalcOnLoad="1"'
    Assert-WellFormed $file
}

Test-Case 'Replace-Excel: 共有数式（コピーした数式）は写しのセルも置換し、同じ形なら共有のまま、一部だけ変わるなら共有をやめる' {
    $dir = Copy-Fixture 'formula'
    $file = Join-Path $dir '明細.xlsx'
    $r = Invoke-Replace @{ Pattern = 'ROUND('; Replacement = 'ROUNDDOWN('; SimpleMatch = $true; Path = $file; Target = 'Formula'; Force = $true }
    Assert-Equal @('C2', 'C3', 'C4', 'C5', 'C6') @($r | ForEach-Object { $_.Cell }) '写しのセルも記録する'
    Assert-Equal '=ROUND(A6*B6*(1+税率),0) → =ROUNDDOWN(A6*B6*(1+税率),0)' $r[4].Change
    $sheet = Read-PartText $file 'xl/worksheets/sheet1.xml'
    Assert-Match $sheet '<f t="shared" ref="C2:C6" si="0">ROUNDDOWN\(A2\*B2' '先頭の数式だけ書き換える'
    Assert-Equal 4 ([regex]::Matches($sheet, '<f t="shared" si="0" ?/>').Count) '写しのセルは共有のまま'

    $r = Invoke-Replace @{ Pattern = 'A4*B4'; Replacement = 'A4*B3'; SimpleMatch = $true; Path = $file; Target = 'Formula'; Force = $true }
    Assert-Equal '明細!C4|=ROUNDDOWN(A4*B4*(1+税率),0) → =ROUNDDOWN(A4*B3*(1+税率),0)' ('{0}|{1}' -f $r[0].Location, $r[0].Change)
    Assert-Equal 1 $r.Count
    $sheet = Read-PartText $file 'xl/worksheets/sheet1.xml'
    Assert-Match $sheet '<c r="C3"><f>ROUNDDOWN\(A3\*B3\*\(1\+税率\),0\)</f>' 'ほかのセルにも数式を書く'
    Assert-Match $sheet '<c r="C4"><f>ROUNDDOWN\(A4\*B3\*'
    Assert-Equal 0 ([regex]::Matches($sheet, 'si="0"').Count) 'C 列の共有をやめる'
    Assert-Equal 4 ([regex]::Matches($sheet, '<f t="shared" si="1" ?/>').Count) 'ほかの共有数式はそのまま'
    $texts = @(& $SearchExcel -Pattern '.' -Path ([System.Management.Automation.WildcardPattern]::Escape($file)) -Target Formula 6>$null | Where-Object Cell -eq 'C6')
    Assert-Equal '=ROUNDDOWN(A6*B6*(1+税率),0)' $texts[0].Text
    Assert-WellFormed $file
}

function Get-ListNotice {
    #     置換リスト（CSV の行）で試しに実行したときの、警告と画面の文
    param([string] $Path, [string[]] $Lines, [string] $Extension = '.csv')
    $list = Join-Path (New-TestDir) ('list' + $Extension)
    $Lines | Set-Content -LiteralPath $list -Encoding UTF8
    return (@(& $ReplaceExcel -ListPath $list -Path $Path -IncludeWord -WhatIf 3>&1 6>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] -or $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { "$_" }) -join "`n")
}

Test-Case 'Replace-Excel: 置換リストの、二重に置き換わる行・使われなかった行・前後の空白を知らせる' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir '項目.xlsx') ([ordered]@{ '項目' = @(@('No', '項目名'), @('1', '受注番号'), @('2', '出荷番号'), @('3', 'SCR001')) })
    New-WordDoc (Join-Path $dir '手順.docx') @('SCR002 を開く', '納品書')

    $text = Get-ListNotice $dir @('置換前,置換後', '受注番号,出荷番号', '出荷番号,受注番号')
    Assert-Match $text '下の行がもう一度置き換えています（1 組）: 受注番号 → 出荷番号 → 受注番号。' '入れ替えるつもりの行'
    Assert-NotMatch $text '置き換える箇所が無かった行'
    $text = Get-ListNotice $dir @('置換前,置換後', 'SCR001,SCR002', 'SCR002,SCR003')
    Assert-Match $text 'もう一度置き換えています（1 組）: SCR001 → SCR002 → SCR003。' '番号をずらすつもりの行（もとの SCR002 は Word にある）'

    # 知らせに書いたとおりの直し方なら、警告は出ない
    Assert-NotMatch (Get-ListNotice $dir @('置換前,置換後', '受注番号,★1', '出荷番号,受注番号', '★1,出荷番号')) 'もう一度|箇所が無かった'
    Assert-NotMatch (Get-ListNotice $dir @('置換前,置換後', 'SCR002,SCR003', 'SCR001,SCR002')) 'もう一度|箇所が無かった'
    # 置換後の文字の一部に一致するだけの行は、置き換えないので知らせない
    Assert-NotMatch (Get-ListNotice $dir @('置換前,置換後', '受注番号,受注番号ID', '受注番号I,受注番号ID')) 'もう一度'

    $text = Get-ListNotice $dir @('置換前,置換後,正規表現', '受注,販売,', '受注番号,注文番号,', '納品書 ,納品書類,', '無い語,別の語,', '納(品)書,$1名,○')
    Assert-Match $text '置き換える箇所が無かった行（3 件。上の行で先に置き換わったものも含みます）: ' 'Word で使われた行は含めない'
    foreach ($w in '「受注番号」', '「納品書 」', '「無い語」') { Assert-Match $text $w }
    Assert-NotMatch $text '「受注」|「納\(品\)書」'
    Assert-Match $text '前か後ろに空白のある文字があります。空白も含めて置換します（1 件）: 「納品書 」→「納品書類」'
    Assert-Match (Get-ListNotice $dir @('置換前,置換後', '無い語,別の語')) '置き換える箇所が無かった行（1 件' '置換する箇所が 1 つも無いとき'
    Assert-NotMatch (Get-HostText { & $ReplaceExcel -Pattern 無い語 -Replacement 別の語 -Path $dir -WhatIf }) '置換リスト' 'リストを使わないとき'
}

Test-Case 'Replace-Excel: 置換リストの見出しや形式が違うときは、直し方を知らせる' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir '項目.xlsx') ([ordered]@{ '項目' = @(@('No', '項目名'), @('1', '受注番号')) })
    Assert-Throws { Get-ListNotice $dir @('受注番号,販売番号', '出荷番号,配送番号') } '1 行目を「置換前,置換後」の見出しにしてください（いまの 1 行目: 受注番号,販売番号）'
    Assert-Throws { Get-ListNotice $dir @("置換前`t置換後", "受注番号`t販売番号") '.txt' } '列の区切りがタブです'
    Assert-Throws { Get-ListNotice $dir @('置換前,置換後') '.xlsx' } '置換リストには CSV を指定してください'
}

Test-Case 'Replace-Excel: ヘッダー・フッターと入力規則のリスト・メッセージも置換する（書式・ページ番号などはそのまま）' {
    $dir = Copy-Fixture 'formula'
    $file = Join-Path $dir '明細.xlsx'
    $list = Join-Path (New-TestDir) 'list.csv'
    @('置換前,置換後', '受注管理システム,販売管理システム', 'A&B,A&C', '対応中,作業中', 'リストから,一覧から', '集計,合計') | Set-Content -LiteralPath $list -Encoding UTF8
    $r = Invoke-Replace @{ ListPath = $list; Path = $file; Force = $true }
    Assert-Equal @(
        '明細|ヘッダー・フッター|ヘッダー（左）|受注管理システム → 販売管理システム',
        '明細|ヘッダー・フッター|フッター（右）|株式会社A&B → 株式会社A&C',
        '明細!F2|入力規則|リスト（F2:F6）|未着手,対応中,完了 → 未着手,作業中,完了',
        '明細!F2|入力規則|入力時メッセージ（F2:F6）|未着手・対応中・完了から選んでください → 未着手・作業中・完了から選んでください',
        '明細!F2|入力規則|エラーメッセージ（F2:F6）|リストから選んでください → 一覧から選んでください') `
        @($r | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Name, $_.Change }) 'ほかのシートを参照するリスト（数式）は -Target Formula のときだけ'
    $sheet = Read-PartText $file 'xl/worksheets/sheet1.xml'
    Assert-Match $sheet '<oddHeader>&amp;L&amp;"ＭＳ ゴシック,太字"販売管理システム&amp;"ＭＳ ゴシック,標準"&amp;R&amp;D</oddHeader>'
    Assert-Match $sheet '<oddFooter>&amp;C&amp;P / &amp;N&amp;R株式会社A&amp;&amp;C</oddFooter>' '文字の & は && のまま'
    Assert-Match $sheet '<formula1>"未着手,作業中,完了"</formula1>'
    Assert-Match $sheet "<xm:f>'集計 A1'!\`$A\`$1:\`$A\`$3</xm:f>"
    Assert-WellFormed $file

    $r = Invoke-Replace @{ Pattern = "'集計 A1'"; Replacement = "'担当者'"; SimpleMatch = $true; Path = $file; Target = 'Formula'; Force = $true }
    Assert-Equal @('明細!E2', '明細!E3', '明細!E4', '明細!E5', '明細!E6', '明細!G2') @($r | ForEach-Object { $_.Location })
    Assert-Equal "リスト（G2:G6）|='集計 A1'!`$A`$1:`$A`$3 → ='担当者'!`$A`$1:`$A`$3" ('{0}|{1}' -f $r[5].Name, $r[5].Change)
}

Test-Case 'Replace-Excel: 図形・隠しシート・セル番地を省略したセルも置換し、-BackupDir には変えたファイルだけ残す' {
    $dir = Copy-Fixture 'grep'
    $backup = Join-Path (New-TestDir) 'backup'
    $r = Invoke-Replace @{ Pattern = 'TODO'; Replacement = 'DONE'; Path = $dir; Force = $true; BackupDir = $backup }
    $byFile = @{}
    foreach ($x in $r) { $byFile[(ConvertTo-Slash $x.File)] += @($x) }
    Assert-Equal @('sample.xlsx|Sheet3!A2000|値', 'sample.xlsx|作業用!A1|値', 'sample.xlsx|顧客一覧!B10|図形', 'sample.xlsx|顧客一覧!B4|値', 'sample.xlsx|顧客一覧!G3|図形', 'sub/inline.xlsx|inline!A1|値', 'sub/inline.xlsx|inline!B2|値', "sub/quote.xlsx|O'Brien 表 1!C5|値") `
        @($r | Where-Object Result -eq '置換' | ForEach-Object { '{0}|{1}|{2}' -f (ConvertTo-Slash $_.File), $_.Location, $_.Kind } | Sort-Object)
    Assert-Equal 'スキップ' $byFile['sub/encrypted.xlsx'][0].Result 'パスワード付き'
    Assert-Equal '失敗' $byFile['sub/broken.xlsx'][0].Result '壊れたファイル'
    Assert-Equal 0 @(Get-Texts (Join-Path $dir 'sample.xlsx') 'TODO').Count 'sample.xlsx に TODO が残っています'
    Assert-Equal 'インライン↵DONE' (@($r | Where-Object Location -eq 'inline!A1')[0].After) '改行（_x000D_）は表示では ↵'
    Assert-WellFormed (Join-Path $dir 'sample.xlsx')
    # 印のファイル（設計書を読むツールが、このフォルダを読まないように）も置く
    Assert-Equal @('sample.xlsx', 'sub/inline.xlsx', 'sub/quote.xlsx', '書き換える前のファイル.txt', '元の場所.csv' | Sort-Object) @(Get-ChildItem -LiteralPath $backup -Recurse -File | ForEach-Object { ConvertTo-Slash $_.FullName.Substring($backup.Length + 1) } | Sort-Object)
    Assert-Match ([System.IO.File]::ReadAllText((Join-Path $backup '書き換える前のファイル.txt'))) 'Replace-Excel\.ps1 が書き換える前のファイル'
    Assert-Equal (Get-FileHash -LiteralPath (Join-Path $script:Fixtures 'grep/sample.xlsx')).Hash (Get-FileHash -LiteralPath (Join-Path $backup 'sample.xlsx')).Hash 'バックアップは元のまま'
}

Test-Case 'Replace-Excel: 読み取り専用のファイルは書き換えない' {
    $dir = Copy-Fixture 'replace'
    $file = Get-Item -LiteralPath (Join-Path $dir 'shared.xlsx')
    $file.IsReadOnly = $true
    try {
        $hash = (Get-FileHash -LiteralPath $file.FullName).Hash
        $r = Invoke-Replace @{ Pattern = '受注'; Replacement = '販売'; Path = $file.FullName; Force = $true }
        Assert-Equal 'スキップ' $r[0].Result
        Assert-Match $r[0].Detail '読み取り専用'
        Assert-Equal $hash (Get-FileHash -LiteralPath $file.FullName).Hash
    }
    finally { (Get-Item -LiteralPath $file.FullName).IsReadOnly = $false }
}

Test-Case 'Replace-Excel: 開いている（ロックされた）ファイルは失敗として知らせる' -WindowsOnly {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'shared.xlsx'
    $lock = [System.IO.File]::Open($file, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::Read)
    try {
        $r = Invoke-Replace @{ Pattern = '受注'; Replacement = '販売'; Path = $file; Force = $true }
        Assert-Equal @('失敗') @($r | ForEach-Object { $_.Result } | Sort-Object -Unique)
        Assert-Match $r[0].Detail '開いている'
    }
    finally { $lock.Dispose() }
}

Test-Case 'Replace-Excel: -OutXlsx で置換した箇所をリンク付きで保存する' {
    $dir = Copy-Fixture 'replace'
    $out = Join-Path (New-TestDir) 'result.xlsx'
    $null = Invoke-Replace @{ Pattern = '受注管理システム'; Replacement = '販売管理システム'; Path = $dir; SimpleMatch = $true; WhatIf = $true; OutXlsx = $out }
    $sheet = Read-XlsxSheet -Path $out -Index 1
    Assert-Equal '置換前' $sheet.Rows[1]['F']
    Assert-Equal 4 $sheet.Rows.Count '見出しと 3 か所'
    Assert-True (@($sheet.Links | Where-Object { $_.Location -eq "'表紙'!A2" }).Count -eq 1) '該当セルへのリンク'
}

Test-Case 'Replace-Excel: -OutXlsx の「置換前」「置換後」は、変わる文字だけを赤い太字にし、強調の付いた一覧も -Selection・-SearchResult で使える' {
    $dir = New-TestDir; $work = New-TestDir
    $book = Join-Path $dir 'a.xlsx'
    New-SheetsBook $book ([ordered]@{ '一覧' = @(@('受注番号と受注日'), @("受注`n一覧"), @('SCR001 と SCR002'), @('ユーザと ユーザー'), @('発注と受注の差')) })
    $csv = Join-Path $work 'l.csv'; $out = Join-Path $work 'r.xlsx'
    [System.IO.File]::WriteAllText($csv, "置換前,置換後,正規表現`r`nユーザ,ユーザー,`r`nSCR(\d+),画面`$1,○`r`n画面001,初期画面,`r`n受注番号,受注No,`r`n受注,販売,", (New-Object System.Text.UTF8Encoding($true)))
    $null = Invoke-Replace @{ ListPath = $csv; Path = $dir; WhatIf = $true; OutXlsx = $out }
    # 上の行で変えた文字を下の行がまた変えたときは、もとの文字から、最後の文字まで
    Assert-Equal '【受注番号】と【受注】日;【受注】↵一覧;【SCR001】 と 【SCR002】;【ユーザ】と ユーザー;発注と【受注】の差' (@(Read-MarkedColumn $out 'F') -join ';')
    Assert-Equal '【販売No】と【販売】日;【販売】↵一覧;【初期画面】 と 【画面002】;【ユーザー】と ユーザー;発注と【販売】の差' (@(Read-MarkedColumn $out 'G') -join ';')

    # 規則が 1 つのとき: 正規表現の $1・置換後の文字の一部（置き換えない）・消すだけ・$ の付いた文字
    foreach ($case in @(
            @('SCR(\d+)', 'ID-$1', $false, '【SCR001】 と 【SCR002】', '【ID-001】 と 【ID-002】'),
            @('(SCR)(?=001)', '\L$1', $false, '【SCR】001 と SCR002', '【scr】001 と SCR002'),
            @('ユーザ', 'ユーザー', $true, '【ユーザ】と ユーザー', '【ユーザー】と ユーザー'),
            @('と受注', '', $true, '受注番号【と受注】日;発注【と受注】の差', '受注番号日;発注の差'),
            @('発注', '$0円', $true, '【発注】と受注の差', '【$0円】と受注の差'))) {
        $null = Invoke-Replace @{ Pattern = $case[0]; Replacement = $case[1]; Path = $dir; SimpleMatch = $case[2]; WhatIf = $true; OutXlsx = $out }
        Assert-Equal $case[3] (@(Read-MarkedColumn $out 'F') -join ';') $case[0]
        Assert-Equal $case[4] (@(Read-MarkedColumn $out 'G') -join ';') $case[0]
    }

    # 強調の付いた一覧を、そのまま使える（1 か所だけ × にする）
    $null = Invoke-Replace @{ Pattern = '受注'; Replacement = '販売'; Path = $dir; SimpleMatch = $true; WhatIf = $true; OutXlsx = $out }
    $row = @((Read-XlsxSheet -Path $out).Rows.GetEnumerator() | Where-Object { $_.Value['F'] -eq '発注と受注の差' })[0].Key
    Set-CellValues $out '置換結果' @{ "A$row" = '×' }
    $r = @(Invoke-Replace @{ Pattern = '受注'; Replacement = '販売'; Path = $dir; SimpleMatch = $true; Selection = $out; Force = $true })
    Assert-Equal '置換,置換,そのまま' (@($r | ForEach-Object { $_.Result }) -join ',')

    # 検索の結果に書いた文への置き換え（2 つの文を比べて強調する。足しただけなら、足した文字だけ）
    $found = Join-Path $work 'f.xlsx'; $out2 = Join-Path $work 'r2.xlsx'
    $null = & (Join-Path $script:ToolsDir 'Search-Excel.ps1') -Pattern '発注|SCR' -Path $dir -NoExcel -OutXlsx $found 6>$null 3>$null
    $rows = (Read-XlsxSheet -Path $found).Rows
    $cells = @{}
    foreach ($no in $rows.Keys) { if ($rows[$no]['F'] -eq '発注と受注の差') { $cells["G$no"] = '発注と受注の差額' } elseif ($rows[$no]['F'] -eq 'SCR001 と SCR002') { $cells["G$no"] = 'SCR001 と SCR009' } }
    Set-CellValues $found '検索結果' $cells
    $null = Invoke-Replace @{ SearchResult = $found; Force = $true; OutXlsx = $out2 }
    Assert-Equal 'SCR001 と 【SCR002】;発注と受注の差' (@(Read-MarkedColumn $out2 'E') -join ';')
    Assert-Equal 'SCR001 と 【SCR009】;発注と受注の差【額】' (@(Read-MarkedColumn $out2 'F') -join ';')
}

Test-Case 'Replace-Excel: -OutXlsx の「条件」のシートに、何をどこでどう置き換えたかを残す（試しに実行・本番・置換リスト・選んだ一覧・検索の結果）' {
    $work = New-TestDir
    $dir = Join-Path $work '設計書'
    $null = New-Item -ItemType Directory -Path $dir
    $dir = (Get-Item -LiteralPath $dir).FullName   # 一時フォルダが短い名前（RUNNER~1 など）のとき、結果と同じ書き方にする
    $file = Join-Path $dir '一覧.xlsx'
    New-SheetsBook $file ([ordered]@{ '一覧' = @(@('番号', '名前'), @('1', '受注番号'), @('2', '受注日')) })
    $out = Join-Path $work 'r.xlsx'; $csv = Join-Path $work 'l.csv'; $found = Join-Path $work 'f.xlsx'; $kept = Join-Path $work '前'
    $run = {
        param([hashtable] $Options, [string] $FilePath = $out)
        $null = Invoke-Replace (@{ OutXlsx = $FilePath } + $Options)
        $sheet = Read-XlsxSheet $FilePath 2
        Assert-Equal @('置換結果', '条件') $sheet.Sheets
        $last = ''
        $lines = New-Object System.Collections.Generic.List[string]
        foreach ($no in @($sheet.Rows.Keys | Sort-Object | Where-Object { $_ -gt 2 })) {
            if ($sheet.Rows[$no]['A']) { $last = $sheet.Rows[$no]['A'] }
            $lines.Add($last + '=' + $sheet.Rows[$no]['B'])
        }
        return $lines.ToArray()
    }
    $tried = '実行のしかた=試しに実行（ファイルは書き換えていない）'
    $all = '置き換えるところ=セルの文字、コメント、図形やグラフの文字、ヘッダーとフッター、入力規則'
    Assert-Equal @($tried, '結果=置換予定 2', '調べたファイル=1 件', '置き換える文字=「受注」→「販売」', "対象の場所=$dir", '中のフォルダ=対象にした', '探し方=入れた文字をそのまま探した', '大文字と小文字=区別していない',
        'Word の文書=対象にしていない', 'シートの名前=対象にしていない', 'ファイルの名前=対象にしていない', $all, '非表示のシート=対象にした') @(& $run @{ Pattern = '受注'; Replacement = '販売'; Path = $dir; SimpleMatch = $true; WhatIf = $true })

    # 選んだ一覧と、置換リスト（全部の行。消す行・正規表現の行）
    Set-CellValues $out '置換結果' @{ A3 = '×' }
    $lines = @(& $run @{ Pattern = '受注'; Replacement = '販売'; Path = $dir; SimpleMatch = $true; WhatIf = $true; Selection = $out } (Join-Path $work 'r2.xlsx'))
    Assert-Equal '結果=置換予定 1 / そのまま 1' $lines[1]
    Assert-True ($lines -contains "置き換える箇所を選んだ一覧=$out")
    [System.IO.File]::WriteAllText($csv, "置換前,置換後,正規表現`r`n無い文字,別の文字,`r`n受注(日),出荷`$1,○`r`n番号,,", (New-Object System.Text.UTF8Encoding($true)))
    $lines = @(& $run @{ ListPath = $csv; Path = $file; WhatIf = $true; CaseSensitive = $true; IncludeWord = $true; IncludeName = $true; IncludeFileName = $true; Target = 'Value'; SheetNamePattern = '一覧'; SheetNameExclude = '表紙'; SkipHiddenSheets = $true })
    Assert-Equal @("置換リスト=$csv", '置き換える文字=「無い文字」→「別の文字」', '置き換える文字=「受注(日)」→「出荷$1」（正規表現）', '置き換える文字=「番号」を消す', "対象の場所=$file", '大文字と小文字=区別した', 'Word の文書=対象にした', 'シートの名前=対象にした',
        'ファイルの名前=対象にした', '置き換えるところ=セルの文字', '対象のシートの名前=一覧', '除いたシートの名前=表紙', '非表示のシート=対象にしていない') $lines[3..99]

    # 検索の結果から: 元の検索で探した文字も引き継ぐ。書き換えたときは、前のファイルの場所も
    $null = & (Join-Path $script:ToolsDir 'Search-Excel.ps1') -Pattern '受注' -Path $dir -NoExcel -OutXlsx $found 6>$null 3>$null
    Set-CellValues $found '検索結果' @{ G2 = '販売番号' }
    Assert-Equal @('実行のしかた=本番', '結果=置換 1', '調べたファイル=1 件', "書いた検索の結果=$found", '検索で探した文字=受注', "書き換える前のファイル=$kept") @(& $run @{ SearchResult = $found; Force = $true; BackupDir = $kept })
    Assert-Equal '大文字と小文字=区別せずに探し、元の文字に合わせた' @(@(& $run @{ Pattern = '受注'; Replacement = 'Order'; Path = $dir; PreserveCase = $true; WhatIf = $true }) -like '大文字と小文字=*')[0]
}

Test-Case 'Replace-Excel: 一致しなければ何も変えず、不正な正規表現はエラー' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'shared.xlsx'
    $hash = (Get-FileHash -LiteralPath $file).Hash
    $r = Invoke-Replace @{ Pattern = '存在しない文字'; Replacement = 'x'; Path = $file; Force = $true }
    Assert-Equal 0 $r.Count
    Assert-Equal $hash (Get-FileHash -LiteralPath $file).Hash
    Assert-Throws { & $ReplaceExcel -Pattern '(' -Replacement 'x' -Path $file -Force 6>$null } '正規表現として不正'
}

Test-Case 'Replace-Excel: 置換後の文字と大文字・小文字だけが違う語も置換する（置換後の文字の一部は、大文字・小文字が違っても置換しない）' {
    $file = Join-Path (New-TestDir) 'case.xlsx'
    New-SheetsBook $file ([ordered]@{ 'S' = @(@('項目'), @('Javascriptで実装'), @('JAVASCRIPT'), @('JavaScript'), @('DOCUMENT')) })
    $opt = @{ Pattern = 'Javascript'; Replacement = 'JavaScript'; Path = $file; SimpleMatch = $true; Force = $true }
    $r = Invoke-Replace $opt
    Assert-Equal @('S!A2|Javascriptで実装 → JavaScriptで実装', 'S!A3|JAVASCRIPT → JavaScript') @($r | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Change } | Sort-Object)
    Assert-Equal 0 (Invoke-Replace $opt).Count '2 回目は置換する箇所がない'
    $r = Invoke-Replace @{ Pattern = 'Doc'; Replacement = 'Document'; Path = $file; SimpleMatch = $true; Force = $true }
    Assert-Equal 0 $r.Count '「DOCUMENT」の「DOC」は置換しない（「DocumentUMENT」にしない）'
}

Test-Case 'Replace-Excel: -BackupDir には、別々のフォルダの同じ名前のファイルをフォルダごとに分けて残し、前に残したファイルは上書きしない' {
    $dir = New-TestDir
    $hashes = New-Object System.Collections.Generic.List[string]
    foreach ($round in @('第1回', '第2回')) {
        $file = Join-Path $dir "$round/仕様書.xlsx"
        New-Item -ItemType Directory -Force -Path (Split-Path $file -Parent) | Out-Null
        New-SheetsBook $file ([ordered]@{ 'S' = @(@('項目'), @("受注管理システム $round"), @('TODO')) })
        $hashes.Add((Get-FileHash -LiteralPath $file).Hash)
    }
    $roots = @((Join-Path $dir '第1回'), (Join-Path $dir '第2回'))
    $backup = Join-Path $dir 'bk'
    $null = Invoke-Replace @{ Pattern = '受注'; Replacement = '販売'; Path = $roots; Force = $true; BackupDir = $backup }
    Assert-Equal $hashes.ToArray() @(@('第1回', '第2回') | ForEach-Object { (Get-FileHash -LiteralPath (Join-Path $backup "$_/仕様書.xlsx")).Hash }) '指定したフォルダの名前のフォルダに、元のファイルを残す'

    # 2 回目の置換でも、前に残したファイルは上書きせず、番号を付けて残す
    $replaced = (Get-FileHash -LiteralPath (Join-Path $dir '第1回/仕様書.xlsx')).Hash
    $text = Get-HostText { $null = & $ReplaceExcel -Pattern 'TODO' -Replacement '済み' -Path $roots -Force -BackupDir $backup }
    Assert-Equal $hashes[0] (Get-FileHash -LiteralPath (Join-Path $backup '第1回/仕様書.xlsx')).Hash '1 回目に残した元のファイル'
    Assert-Equal $replaced (Get-FileHash -LiteralPath (Join-Path $backup '第1回/仕様書 (2).xlsx')).Hash '2 回目に書き換える前のファイル'
    Assert-Match $text '番号を付けて残し.*仕様書 \(2\)\.xlsx'
}

Test-Case 'Replace-Excel: 書き換えたシートの、属性の中の改行・タブ（入力規則のメッセージなど）と文字の中の CR は変えない（文字の中の改行は改行のまま書く）' {
    $file = Join-Path (New-TestDir) '入力規則.xlsx'
    New-SheetsBook $file ([ordered]@{ 'S' = @(@('状態'), @('x')) })
    # Excel は属性の中の改行を &#10; と書く。一致するのはヘッダーだけで、シート全体を書き直す
    Edit-ZipText $file 'xl/worksheets/sheet1.xml' {
        param($x)
        $x = $x.Replace('<t xml:space="preserve">x</t>', "<t>1行目`n2行目&#13;`n3行目</t>")
        $x = $x.Replace('<pageMargins', '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" prompt="1行目&#10;2行目" error="一覧&#9;から選ぶ" sqref="A2"><formula1>"未着手,完了"</formula1></dataValidation></dataValidations><pageMargins')
        $x.Replace('</worksheet>', '<headerFooter><oddHeader>&amp;L受注管理システム</oddHeader></headerFooter></worksheet>')
    }
    $r = Invoke-Replace @{ Pattern = '受注管理システム'; Replacement = '販売管理システム'; Path = $file; SimpleMatch = $true; Force = $true }
    Assert-Equal @('S|ヘッダー・フッター|置換') @($r | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Result })
    $hits = @(& $SearchExcel -Pattern '行目|一覧' -Path ([System.Management.Automation.WildcardPattern]::Escape($file)) -Target Validation 6>$null)
    Assert-Equal @('入力時メッセージ（A2）|1行目↵2行目', "エラーメッセージ（A2）|一覧`tから選ぶ") @($hits | ForEach-Object { '{0}|{1}' -f $_.Name, $_.Text })
    $sheet = Read-PartText $file 'xl/worksheets/sheet1.xml'
    Assert-Match $sheet 'prompt="1行目&#xA;2行目" error="一覧&#x9;から選ぶ"'
    Assert-True ($sheet.Contains("<t>1行目`n2行目&#xD;`n3行目</t>")) 'セルの文字の改行は改行のまま（&#xA; にしない）、CR は文字参照で書く'
    Assert-WellFormed $file
}

Test-Case 'Replace-Excel: 置換する箇所を調べた後にファイルが保存し直されたら（ほかの人の保存・OneDrive などの同期）、古い内容から求めた置換は書き込まず失敗として知らせる' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'shared.xlsx'
    # 新しい版: ほかの人が文字列を足して保存した（共有文字列の番号が 1 つずれる）
    $newer = Join-Path (New-TestDir) 'newer.xlsx'
    Copy-Item -LiteralPath $file -Destination $newer
    Edit-ZipText $newer 'xl/sharedStrings.xml' { param($x) $x.Replace('uniqueCount="5"><si>', 'uniqueCount="6"><si><t>新しい行</t></si><si>') }
    foreach ($part in @('xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml')) {
        Edit-ZipText $newer $part { param($x) [regex]::Replace($x, '(t="s"><v>)(\d+)', { param($m) $m.Groups[1].Value + ([int]$m.Groups[2].Value + 1) }) }
    }
    $hash = (Get-FileHash -LiteralPath $newer).Hash
    $backup = Join-Path (New-TestDir) 'backup'
    # 置換する箇所を調べ終えて確認を待つあいだに、新しい版が保存される（ツールからは関数が優先して見える）
    function Write-Progress { param($Activity, $Status, $PercentComplete, [switch] $Completed) if ($Completed) { Copy-Item -LiteralPath $newer -Destination $file -Force } }
    $r = Invoke-Replace @{ Pattern = '受注管理システム'; Replacement = '販売管理システム'; Path = $file; SimpleMatch = $true; Force = $true; BackupDir = $backup }
    Assert-Equal @('失敗') @($r | ForEach-Object { $_.Result } | Sort-Object -Unique)
    Assert-Match $r[0].Detail '更新され'
    Assert-Equal $hash (Get-FileHash -LiteralPath $file).Hash '新しい版のまま'
    Assert-True (-not (Test-Path -LiteralPath $backup)) '書き換えないファイルは -BackupDir に残さない'
}

Test-Case 'Replace-Excel: セルの文字の _x000D_（CR）などのエスケープは、Search-Excel と同じく元の文字に戻してから置換し、書くときにエスケープし直す' {
    $file = Join-Path (New-TestDir) 'escape.xlsx'
    New-SheetsBook $file ([ordered]@{ 'S' = @(@('項目'), @('a'), @('b'), @('c'), @('d')) })
    # Excel はセルの中の CR を _x000D_、制御文字を _x0007_、もとからある「_x0041_」の形の文字を _x005F_x0041_ と書く
    Edit-ZipText $file 'xl/worksheets/sheet1.xml' {
        param($x)
        $x = $x.Replace('<t xml:space="preserve">a</t>', "<t>ORDER_ID_x000D_`n受注番号</t>").Replace('<t xml:space="preserve">b</t>', "<t>TODO_x000D_`n確認</t>")
        $x.Replace('<t xml:space="preserve">c</t>', '<t>KEY_x005F_x0041_</t>').Replace('<t xml:space="preserve">d</t>', '<t>BEL_x0007__END</t>')
    }
    $r = Invoke-Replace @{ Pattern = '_'; Replacement = '-'; Path = $file; SimpleMatch = $true; Force = $true }
    Assert-Equal @('S!A2|ORDER-ID↵受注番号', 'S!A4|KEY-x0041-', 'S!A5|BEL-END') @($r | ForEach-Object { '{0}|{1}' -f $_.Location, $_.After }) 'エスケープの途中では一致させない'
    $r = Invoke-Replace @{ Pattern = 'TODO\s+確認'; Replacement = '確認済み'; Path = $file; Force = $true }
    Assert-Equal @('S!A3|TODO↵確認 → 確認済み') @($r | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Change }) 'Search-Excel で見つかる CR・改行にも一致する'
    $r = Invoke-Replace @{ Pattern = 'KEY'; Replacement = '_x0042_'; Path = $file; SimpleMatch = $true; Force = $true }
    Assert-Equal @('S!A4|_x0042_-x0041-') @($r | ForEach-Object { '{0}|{1}' -f $_.Location, $_.After }) '置換後の文字の「_x0042_」は文字のまま'
    Assert-Equal @('S!A2=ORDER-ID↵受注番号', 'S!A3=確認済み', 'S!A4=_x0042_-x0041-', "S!A5=BEL`a-END") @(Get-Texts $file '^(?!項目)')
    $sheet = Read-PartText $file 'xl/worksheets/sheet1.xml'
    Assert-True ($sheet.Contains("<t>ORDER-ID_x000D_`n受注番号</t>")) 'CR は _x000D_ に戻す'
    Assert-Match $sheet '<t>_x005F_x0042_-x0041-</t>'
    Assert-Match $sheet '<t>BEL_x0007_-END</t>'
    Assert-WellFormed $file
}

function Invoke-ShapeReplace {
    #     図形の中身（<a:p> の並び）を置換して、置換後の <a:p> の並びと、記録（置換前 → 置換後）を返す
    param([string] $Body, [hashtable] $Options)
    $file = Join-Path (New-TestDir) '図形.xlsx'
    New-SheetsBook $file ([ordered]@{ 'S' = @(@('項目'), @('x')) })
    Add-TestDrawing $file @(@{ Kind = 'sp'; Name = '図1'; Text = 'X'; From = @(1, 1); To = @(4, 4) })
    Edit-ZipText $file 'xl/drawings/drawing1.xml' { param($x) $x.Replace('<a:p><a:r><a:t>X</a:t></a:r></a:p>', $Body) }
    $r = Invoke-Replace (@{ Path = $file; Force = $true } + $Options)
    $xml = [regex]::Match((Read-PartText $file 'xl/drawings/drawing1.xml'), '<a:bodyPr ?/>(.*)</xdr:txBody>').Groups[1].Value -replace ' />', '/>' -replace '<a:t></a:t>', '<a:t/>'
    return [pscustomobject]@{ Xml = $xml; Changes = @($r | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Change }) }
}

Test-Case 'Replace-Excel: セルの中で、途中に改行や空白が入った語は、置換していないことを知らせる' {
    $dir = New-TestDir
    $path = Join-Path $dir '一覧.xlsx'
    New-SheetsBook $path ([ordered]@{ '一覧' = @(@("受注`n番号", '氏　名'), @('受注番号', 'x')) })
    $text = Get-HostText { & $ReplaceExcel -SimpleMatch 受注番号 注文番号 -Path $path -WhatIf }
    Assert-Match $text '途中に改行や空白が入った文字は置換していません（1 件）: 「受注↵番号」（一覧\.xlsx）.*で「受\\s\*注\\s\*番\\s\*号」を置換してください（途中の改行や空白は消えます）'
    # 案内した正規表現で置換できる
    $r = @(& $ReplaceExcel '受\s*注\s*番\s*号' 注文番号 -Path $path -WhatIf 3>$null 6>$null)
    Assert-Equal @('一覧!A1|注文番号', '一覧!A2|注文番号') @($r | ForEach-Object { '{0}|{1}' -f $_.Location, $_.After })
    # 置換リスト。途中に空白の入った語が無ければ知らせない
    $list = Join-Path $dir 'list.csv'
    [System.IO.File]::WriteAllText($list, "置換前,置換後`r`n氏名,お名前`r`n受注番号,注文番号`r`n", (New-Object System.Text.UTF8Encoding $true))
    $text = Get-HostText { & $ReplaceExcel -ListPath $list -Path $path -WhatIf }
    Assert-Match $text '置換していません（2 件）: .*「正規表現」の列を ○ にした行'
    foreach ($p in '「氏　名」（一覧.xlsx）', '「受注↵番号」（一覧.xlsx）') { Assert-True $text.Contains($p) $p }
    Assert-NotMatch (Get-HostText { & $ReplaceExcel -SimpleMatch x y -Path $path -WhatIf }) '途中に改行'
}

Test-Case 'Replace-Excel: 図形は、改行（段落・Shift+Enter の <a:br>）をまたぐ文字も置換し、改行の位置は変えない' {
    $p = { param([string[]] $Lines) '<a:p>' + (@($Lines | ForEach-Object { "<a:r><a:t>$_</a:t></a:r>" }) -join '<a:br/>') + '</a:p>' }
    $r = Invoke-ShapeReplace ((& $p '受注', '管理システム') + (& $p '受注管理')) @{ Pattern = '受注管理'; Replacement = '販売管理'; SimpleMatch = $true }
    Assert-Equal @('S!B2|受注↵管理システム↵受注管理 → 販売↵管理システム↵販売管理') $r.Changes
    Assert-Equal ((& $p '販売', '管理システム') + (& $p '販売管理')) $r.Xml

    # 変わらない文字は元の行に残し、増えた文字は変わる文字の行に入れる。段落をまたぐときも同じ
    $case = { param($Body, $From, $To, $Expected, $Name) Assert-Equal $Expected (Invoke-ShapeReplace $Body @{ Pattern = $From; Replacement = $To; SimpleMatch = $true }).Xml $Name }
    & $case ((& $p '受注') + (& $p '一覧')) '受注一覧' '受注明細一覧' ((& $p '受注明細') + (& $p '一覧')) '足した文字'
    & $case (& $p '基幹', 'システム') '基幹システム' '販売管理システム' (& $p '販売管理', 'システム') '前の行だけが変わる'
    & $case (& $p '画面', '一覧表') '画面一覧' '帳票目録' (& $p '帳票', '目録表') '同じ位置の文字の行に入れる'
    & $case (& $p '得', '意', '先') '得意先' '顧客' (& $p '顧', '客') '文字が無くなった行は、改行ごと消す'
    & $case ((& $p '概要') + (& $p '（仮', '）') + (& $p '以上')) '（仮）' '' ((& $p '概要') + (& $p '以上')) '段落の全部の行が無くなったら、段落ごと消す'
    & $case ((& $p '（') + (& $p '仮）')) '（仮）' '' '<a:p><a:r><a:t/></a:r></a:p>' '全部が無くなっても、段落は 1 つ残す'

    # 行の中の一致があるところは、行の中だけを置換する（つないだ文字で重ねて置換しない）
    Assert-Equal (& $p '「受注」', '「一覧」') (Invoke-ShapeReplace (& $p '受注', '一覧') @{ Pattern = '.+'; Replacement = '「$0」' }).Xml '行ごと'
    Assert-Equal (& $p '第2', '版 改') (Invoke-ShapeReplace (& $p '第1', '版 改') @{ Pattern = '第\d+版'; Replacement = '第2版' }).Xml '正規表現'
    # 置換後の文字の一部（改行をまたぐ「ユーザー」）は置換しない
    Assert-Equal @() (Invoke-ShapeReplace (& $p 'ユーザ', 'ー管理') @{ Pattern = 'ユーザ'; Replacement = 'ユーザー'; SimpleMatch = $true }).Changes

    # 部分ごとの書式は、変えていない文字ではそのまま
    $r = Invoke-ShapeReplace '<a:p><a:r><a:rPr b="1"/><a:t>新受</a:t></a:r><a:r><a:t>注</a:t></a:r><a:br/><a:r><a:rPr i="1"/><a:t>一覧</a:t></a:r><a:r><a:t>画面</a:t></a:r></a:p>' @{ Pattern = '受注一覧'; Replacement = '発注一覧'; SimpleMatch = $true }
    Assert-Equal '<a:p><a:r><a:rPr b="1"/><a:t>新発注</a:t></a:r><a:r><a:t/></a:r><a:br/><a:r><a:rPr i="1"/><a:t>一覧</a:t></a:r><a:r><a:t>画面</a:t></a:r></a:p>' $r.Xml
}

Test-Case 'Replace-Excel: グラフ（タイトル・軸ラベル・書き込んだ系列名・中のテキストボックス）・SmartArt・新しい種類のグラフ・グラフシートの文字も置換する' {
    $dir = New-TestDir
    $file = Join-Path $dir 'グラフ.xlsx'
    New-ChartSearchBook $file
    $csv = Join-Path $dir 'list.csv'
    [System.IO.File]::WriteAllText($csv, "置換前,置換後,正規表現`n売上の推移,販売の推移,`n目標,計画,`n金額（千円）,金額（百万円）,`n見込み,予測,`n受付,受領,`n審査（2 日以内）,審査（3 日以内）,`n受領審査,×,`n利益,損益,`nグラフシートの,別シートの,`n実績,実際,`nこのグラフ,その図,`n", (New-Object System.Text.UTF8Encoding($true)))
    $r = Invoke-Replace @{ ListPath = $csv; Path = $file; Force = $true }
    Assert-Equal @(
        'S!B1|値||実績 → 実際', 'S!D2|図形|グラフ 1|売上の推移 → 販売の推移', 'S!D2|図形|グラフ 1|目標 → 計画', 'S!D2|図形|グラフ 1|金額↵（千円） → 金額↵（百万円）', 'S!D2|図形|グラフ 1|4月は見込み → 4月は予測',
        'S!D16|図形|図表 1|受付 → 受領', 'S!D16|図形|図表 1|審査↵（2 日以内） → 審査↵（3 日以内）', 'S!D31|図形|グラフ 2|利益の増減 → 損益の増減',
        'グラフ1|図形|グラフ 3|グラフシートのタイトル → 別シートのタイトル', 'グラフ1|図形|テキスト ボックス 2|グラフシートの注記 → 別シートの注記') @($r | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Name, $_.Change })
    Assert-WellFormed $file
    # 検索ツールで、置換後の文字が見つかる
    $texts = Get-Texts $file
    foreach ($t in 'S!D2=販売の推移↵計画↵月↵金額↵（百万円）↵4月は予測', 'S!D16=受領↵審査↵（3 日以内）↵承認', 'S!D31=損益の増減', 'グラフ1=別シートのタイトル', 'グラフ1=別シートの注記') { Assert-True ($texts -ccontains $t) "$t : $($texts -join ' / ')" }
    # SmartArt の表示用の写しは、ノードの分の段落だけを同じように変える（2 つのノードをまたぐ「受領審査」は変えない）
    Assert-Equal @('受領', '審査', '（3 日以内）', '承認') @([regex]::Matches((Read-PartText $file 'xl/diagrams/drawing1.xml'), '<a:t>([^<]*)</a:t>') | ForEach-Object { $_.Groups[1].Value })
    # 新しい種類のグラフは、書式の中の写しも変える。系列名の写し（セルを参照）は変えない（Excel が開いたときに作り直す）
    $cx = Read-PartText $file 'xl/charts/chartEx1.xml'
    Assert-Match $cx '<cx:v>損益の増減</cx:v>.*<a:t>損益の増減</a:t>.*<cx:v>実績</cx:v>'
    Assert-Match (Read-PartText $file 'xl/drawings/drawing1.xml') 'その図は、お使いの' '互換用の図形は、置換はするが記録はしない'

    # -Target・シートの絞り込み
    Assert-Equal 0 (Invoke-Replace @{ Pattern = '推移'; Replacement = 'x'; Path = $file; Target = 'Value'; Force = $true }).Count
    Assert-Equal @('グラフ1') @(Invoke-Replace @{ Pattern = 'タイトル'; Replacement = '題'; Path = $file; SheetNamePattern = '^グラフ1$'; Force = $true } | ForEach-Object { $_.Location })
    Assert-Equal 0 (Invoke-Replace @{ Pattern = '注記'; Replacement = 'x'; Path = $file; SheetNameExclude = '^グラフ1$'; Force = $true }).Count
}

Test-Case 'Replace-Excel: -PreserveCase は、置換後の文字を元の文字の大文字・小文字に合わせる（語ごと。$1 は一致したまま、大文字・小文字だけの置換と \L・\U は書いたとおり）' {
    $dir = New-TestDir
    $file = Join-Path $dir 'a.xlsx'
    foreach ($case in @(
            @('ORDER', 'SALES', $true, 'ORDER order Order orderNo t_order', 'SALES sales Sales salesNo t_sales'),
            @('order_no', 'sales_no', $true, 'ORDER_NO order_no Order_No', 'SALES_NO sales_no Sales_No'),
            @('T_ORDER', 'T_SALES_ORDER', $true, 'T_ORDER t_order T_order T_Order', 'T_SALES_ORDER t_sales_order T_sales_order T_Sales_Order'),
            @('OrderNo', 'SalesNo', $true, 'OrderNo orderNo ORDERNO orderno', 'SalesNo salesNo SALESNO salesno'),
            @('OrderNo', 'SALESNO', $true, 'OrderNo orderno', 'SALESNO salesno'),
            @('javascript', 'TypeScript', $true, 'JavaScript javascript JAVASCRIPT', 'TypeScript typescript TYPESCRIPT'),
            @('ＯＲＤＥＲ', 'ＳＡＬＥＳ', $true, 'ｏｒｄｅｒ Ｏｒｄｅｒ', 'ｓａｌｅｓ Ｓａｌｅｓ'),
            @('order', '受注', $true, 'ORDER order', '受注 受注'),
            @('受注', 'Order', $true, '受注と受注', 'OrderとOrder'),
            @('WEB', 'Web', $true, 'web WEB Web', 'Web Web Web'),
            @('ORDER(\w*)', 'SALES$1', $false, 'OrderNo orderNo ORDER_NO order', 'SalesNo salesNo SALES_NO sales'),
            @('(?<a>order)(\d+)no', '${a}s$1num$$x', $false, 'Order12No ORDER3NO', 'Orders12Num$X ORDERS3NUM$X'),
            @('(order)', '$1s', $false, 'ORDER order Order', 'ORDERS orders Orders'),
            @('([a-z]+)order', '$1sales', $false, 'myOrder MYORDER myorder', 'mySales MYSALES mysales'),
            @('order', '$0_old', $false, 'ORDER order', 'ORDER_OLD order_old'),
            @('order', '\L$0_X', $false, 'ORDER', 'order_X'))) {
        New-SheetsBook $file ([ordered]@{ 'S' = @(, @($case[3])) })
        $null = Invoke-Replace @{ Pattern = $case[0]; Replacement = $case[1]; Path = $file; SimpleMatch = $case[2]; PreserveCase = $true; Force = $true }
        Assert-Equal $case[4] (Read-XlsxSheet $file).Rows[1]['A'] ('{0} → {1}' -f $case[0], $case[1])
    }

    # 置換リストの全部の行・シート名と数式・ファイル名・Word にも効き、一覧では変わった文字を強調する
    Remove-Item -LiteralPath $file
    $file = Join-Path $dir 'Order_一覧.xlsx'
    $out = Join-Path (New-TestDir) 'r.xlsx'; $csv = Join-Path (New-TestDir) 'l.csv'
    New-SheetsBook $file ([ordered]@{ 'Order一覧' = @(@('order_id と USER'), @('x')); 'B' = @(, @('orders')) })
    New-WordDoc (Join-Path $dir 'b.docx') @('Order の User', 'ORDER')
    [System.IO.File]::WriteAllText($csv, "置換前,置換後`r`nORDER,SALES`r`nuser,customer", (New-Object System.Text.UTF8Encoding($true)))
    $r = Invoke-Replace @{ ListPath = $csv; Path = $dir; PreserveCase = $true; IncludeWord = $true; IncludeName = $true; IncludeFileName = $true; Force = $true; OutXlsx = $out }
    $changes = @($r | ForEach-Object { $_.Change })
    foreach ($want in @('order_id と USER → sales_id と CUSTOMER', 'orders → saless', 'Order一覧 → Sales一覧', 'Order の User → Sales の Customer', 'ORDER → SALES')) { Assert-True ($changes -ccontains $want) "$want / $($changes -join ' ; ')" }
    Assert-Equal 'Sales_一覧.xlsx' @(Get-ChildItem -LiteralPath $dir -Filter '*.xlsx' | ForEach-Object { $_.Name })[0]
    Assert-True (@(Read-MarkedColumn $out 'G') -ccontains '【sales】_id と 【CUSTOMER】') ((Read-MarkedColumn $out 'G') -join ' ; ')

    Assert-Throws { Invoke-Replace @{ Pattern = 'a'; Replacement = 'b'; Path = $dir; PreserveCase = $true; CaseSensitive = $true; WhatIf = $true } } '同時に指定できません'
    Assert-Throws { Invoke-Replace @{ SearchResult = $out; PreserveCase = $true; WhatIf = $true } } '-SearchResult と -PreserveCase は同時に指定できません'
}

Test-Case 'Replace-Excel: 正規表現の置換後の文字に \L$0（小文字）・\U$0（大文字）を書ける。後ろが $ でない \L・\U はただの文字' {
    $dir = New-TestDir
    $file = Join-Path $dir 'a.xlsx'
    $texts = @('SELECT ORDER_ID FROM T_ORDER WHERE Order_Date = 1', 'PDF と order_id', 'user_name', 'server')
    $new = { New-SheetsBook $file ([ordered]@{ 'S' = @($texts | ForEach-Object { , @($_) }) }) }
    $values = { $s = Read-XlsxSheet $file; @(1..4 | ForEach-Object { $s.Rows[$_]['A'] }) }
    & $new
    $r = Invoke-Replace @{ Pattern = '[A-Z]+_[A-Z_]+'; Replacement = '\L$0'; Path = $file; Force = $true }
    Assert-Equal @('S!A1') @($r | ForEach-Object { $_.Location }) 'もともと小文字の語は変えない'
    Assert-Equal @('SELECT order_id FROM t_order WHERE order_date = 1', 'PDF と order_id', 'user_name', 'server') (& $values)
    Assert-Equal 0 (Invoke-Replace @{ Pattern = '[A-Z]+_[A-Z_]+'; Replacement = '\L$0'; Path = $file; Force = $true }).Count '2 回目は変わらない'

    & $new
    $null = Invoke-Replace @{ Pattern = '^(?<a>[a-z])([a-z]+)_(\w)(\w+)$'; Replacement = '<\U${a}$1\U$2$3>\L'; Path = $file; Force = $true; CaseSensitive = $true }
    Assert-Equal '<UserName>\L' (& $values)[2] '1 つの $ だけに効く'

    & $new
    $null = Invoke-Replace @{ Pattern = '^server$'; Replacement = 'D:\Users\Logs$$'; Path = $file; Force = $true }
    Assert-Equal 'D:\Users\Logs$' (& $values)[3] 'フォルダの名前は変わらない'
    $null = Invoke-Replace @{ Pattern = 'user_name'; Replacement = '\U$0'; Path = $file; Force = $true; SimpleMatch = $true }
    Assert-Equal '\U$0' (& $values)[2] '-SimpleMatch ではただの文字'

    # 置換リスト
    & $new
    $csv = Join-Path $dir 'list.csv'
    [System.IO.File]::WriteAllText($csv, "置換前,置換後,正規表現`n[A-Z]+_[A-Z_]+,\L`$0,○`nserver,\U`$0,○`n", (New-Object System.Text.UTF8Encoding($true)))
    $null = Invoke-Replace @{ ListPath = $csv; Path = $file; Force = $true }
    Assert-Equal @('SELECT order_id FROM t_order WHERE order_date = 1', 'PDF と order_id', 'user_name', 'SERVER') (& $values)
}

Test-Case 'Replace-Excel: -BackupDir の中のファイルは置換しないが、名前の先頭が -BackupDir と同じだけのフォルダ（旧版_設計書資料 など）のファイルは置換する' {
    $root = New-TestDir
    foreach ($sub in @('設計書', '旧版_設計書資料', '旧版')) {
        New-Item -ItemType Directory -Path (Join-Path $root $sub) | Out-Null
        New-SheetsBook (Join-Path $root "$sub/仕様書.xlsx") ([ordered]@{ 'S' = @(@('項目'), @('受注管理システム')) })
    }
    $r = Invoke-Replace @{ Pattern = '受注'; Replacement = '販売'; Path = $root; Force = $true; BackupDir = (Join-Path $root '旧版') }
    $replaced = @($r | Where-Object Result -eq '置換' | ForEach-Object { ConvertTo-Slash $_.File })
    Assert-Equal 2 $replaced.Count ($replaced -join ', ')
    Assert-True ($replaced -contains '旧版_設計書資料/仕様書.xlsx') ($replaced -join ', ')
    Assert-True ($replaced -contains '設計書/仕様書.xlsx') ($replaced -join ', ')
    Assert-Equal @('S!A2=受注管理システム') @(Get-Texts (Join-Path $root '旧版/仕様書.xlsx') '受注') '-BackupDir の中の（前に残した）ファイルは元のまま'
}

Test-Case 'Replace-Excel: 前に書き換える前のファイルを残したフォルダ（印のあるフォルダ）の中は置換せずに知らせる。そのフォルダを指定したときは置換する' {
    $root = New-TestDir
    New-SheetsBook (Join-Path $root '仕様書.xlsx') ([ordered]@{ 'S' = @(@('項目'), @('受注管理システム')) })
    $first = Join-Path $root '結果/書き換える前_1'
    $null = Invoke-Replace @{ Pattern = '受注'; Replacement = '販売'; Path = $root; Force = $true; BackupDir = $first }
    $second = Join-Path $root '結果/書き換える前_2'
    $r = @(& $ReplaceExcel -Pattern '受注|販売' -Replacement '購買' -Path $root -Force -BackupDir $second 6>&1)
    Assert-Match (@($r | Where-Object { $_ -is [System.Management.Automation.InformationRecord] }) -join "`n") '書き換えません: 結果[\\/]書き換える前_1'
    Assert-Equal @('仕様書.xlsx') @($r | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] } | ForEach-Object { $_.File })
    Assert-Equal @('S!A2=受注管理システム') @(Get-Texts (Join-Path $first '仕様書.xlsx') '.*管理システム') '前の日に残したファイル'
    Assert-Equal @('S!A2=販売管理システム') @(Get-Texts (Join-Path $second '仕様書.xlsx') '.*管理システム') '今回残したファイル'
    Assert-Equal @('S!A2=購買管理システム') @(Get-Texts (Join-Path $root '仕様書.xlsx') '.*管理システム')
    $null = Invoke-Replace @{ Pattern = '受注'; Replacement = '購買'; Path = $first; Force = $true }
    Assert-Equal @('S!A2=購買管理システム') @(Get-Texts (Join-Path $first '仕様書.xlsx') '.*管理システム') 'そのフォルダを指定したとき'
}

Test-Case 'Replace-Excel・Reset-ExcelView・Test-ExcelDeliverable: 書き換える前のファイルを残せないときは、書き換えずに理由を知らせる' {
    $dir = New-TestDir
    $file = Join-Path $dir 'bad.xlsx'
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'deliverable/bad.xlsx') -Destination $file
    $hash = (Get-FileHash -LiteralPath $file).Hash
    # 同じ名前のファイルがあって、フォルダを作れない保存先
    $blocked = Join-Path $dir '保存先'
    [System.IO.File]::WriteAllText($blocked, 'x')
    $runs = [ordered]@{
        'Replace-Excel.ps1'         = @{ Pattern = '.'; Replacement = 'x'; Force = $true }
        'Reset-ExcelView.ps1'       = @{}
        'Test-ExcelDeliverable.ps1' = @{ Fix = $true }
    }
    foreach ($tool in $runs.Keys) {
        $a = $runs[$tool]
        $out = @(& (Join-Path $script:ToolsDir $tool) -Path $file -BackupDir $blocked @a 6>$null 3>&1)
        Assert-Match (@($out | Where-Object { $_ -is [System.Management.Automation.WarningRecord] }) -join "`n") '書き換える前のファイルを残せないため、書き換えていません: .+残す場所: .*保存先' $tool
        Assert-Equal $hash (Get-FileHash -LiteralPath $file).Hash "${tool}: 書き換えない"
    }
}

Test-Case 'Replace-Excel: ヘルプの注意書き（.NOTES）は、既定で置換するヘッダー・フッターを「置換しません」に挙げず、README と同じく名前の定義を挙げる' {
    $notes = (Get-Help $ReplaceExcel -Full).alertSet.alert.Text -join "`n"
    Assert-Match $notes '数値・日付のセルと、テーブル・ピボットテーブルの名前は置換しません'
    Assert-NotMatch $notes 'ヘッダー[^。]*置換しません'
}

Test-Case 'Replace-Excel: マクロシート（Excel 4.0 マクロ。リレーションの種類は xlMacrosheet）の文字も置換する' {
    $file = Join-Path (New-TestDir) '集計.xlsm'
    New-SheetsBook $file ([ordered]@{ '一覧' = @(@('項目'), @('受注管理')); 'マクロ' = @(@('項目'), @('受注集計')) })
    Edit-ZipText $file 'xl/_rels/workbook.xml.rels' { param($t) $t.Replace('http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"', 'http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" Target="worksheets/sheet2.xml"') }
    Edit-ZipText $file '[Content_Types].xml' { param($t) $t.Replace('/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"', '/xl/worksheets/sheet2.xml" ContentType="application/vnd.ms-excel.macrosheet+xml"') }
    Edit-ZipText $file 'xl/worksheets/sheet2.xml' { param($t) $t.Replace('<worksheet xmlns=', '<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns=').Replace('</worksheet>', '</xm:macrosheet>') }
    $r = Invoke-Replace @{ Pattern = '受注'; Replacement = '販売'; Path = $file; Force = $true }
    $changes = @($r | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Change })
    Assert-Equal 2 $changes.Count ($changes -join ' / ')
    Assert-True ($changes -contains 'マクロ!A2|受注集計 → 販売集計') ($changes -join ' / ')
    Assert-Match (Read-PartText $file 'xl/worksheets/sheet2.xml') '販売集計'
    Assert-WellFormed $file
}

Test-Case 'Replace-Excel: 一致しない文字列・セルを先に除いても、置換する箇所は変わらない（ふりがな・書式の分かれた文字・変わった書き方のセル・規則の連鎖）' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'shared.xlsx'
    $strings = '<si><t>受注</t></si><si><t>受注一覧</t><rPh sb="0" eb="2"><t>ジュチュウ</t></rPh><phoneticPr fontId="1"/></si><si><r><t>受</t></r><r><t>注残</t></r></si><si><t>出荷</t></si><si><t>販売元</t></si>'
    Edit-ZipText $file 'xl/sharedStrings.xml' { param($x) [regex]::Replace($x, '(?s)(<sst[^>]*>).*(</sst>)', ('${1}' + $strings + '${2}')) }
    $setCells = {
        param([string] $Part, [string] $Cells)
        Edit-ZipText $file $Part { param($x) [regex]::Replace($x, '(?s)<sheetData>.*</sheetData>', ('<sheetData><row r="1">' + $Cells + '</row></sheetData>')) }
    }
    & $setCells 'xl/worksheets/sheet1.xml' '<c r="A1" t="s"><v>0</v></c><c r="B1"><v>0</v></c><c r="C1" s="0" t="s"><v>1</v></c><c r="D1" t="s"><v>2</v></c><c r="E1" t="s"><v>3</v></c><c r="F1" t="s"><v>4</v></c><c r="G1" t="str"><f>"0"</f><v>0</v></c><c r="H1" t="s"><v>10</v></c>'
    # 同じ番号の数値のセル（B1）・別の番号（10）は変えず、変わった書き方のセルも見つける
    $odd = [ordered]@{
        '番地の省略' = '<c t="s"><v>0</v></c>'
        '一重引用符' = "<c r='A1' t='s'><v>0</v></c>"
        '先頭の 0' = '<c r="A1" t="s"><v>000</v></c>'
        '空白' = '<c r="A1" t="s"><v> 0 </v></c>'
        '文字参照' = '<c r="A1" t="s"><v>&#48;</v></c>'
        'CDATA' = '<c r="A1" t="s"><v><![CDATA[0]]></v></c>'
        '接頭辞' = '<x:c xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" r="A1" t="s"><x:v>0</x:v></x:c>'
        '属性' = '<c r="A1" t="s"><v xml:space="preserve">0</v></c>'
    }
    foreach ($name in $odd.Keys) {
        & $setCells 'xl/worksheets/sheet2.xml' ($odd[$name] + '<c r="B1" t="s"><v>1</v></c><c r="C1"><v>1</v></c>')
        $r = Invoke-Replace @{ Pattern = '受注(一覧)?$'; Replacement = 'X'; Path = $file; WhatIf = $true }
        Assert-Equal @('本文!A1', '本文!B1', '表紙!A1', '表紙!C1') @($r | Where-Object Kind -eq '値' | ForEach-Object { $_.Location } | Sort-Object) $name
    }

    # 前の規則で変わった文字に、後の規則が一致する。どの規則にも一致しない文字列は変えない
    $list = Join-Path $dir '置換リスト.csv'
    [System.IO.File]::WriteAllText($list, "置換前,置換後,正規表現`r`n受注,販売,`r`n販売元,仕入先,`r`n^販売`$,売上,○`r`n", (New-Object System.Text.UTF8Encoding($true)))
    $r = Invoke-Replace @{ ListPath = $list; Path = $file; SheetNamePattern = '^表紙$'; WhatIf = $true }
    Assert-Equal @('A1|受注 → 売上', 'C1|受注一覧 → 販売一覧', 'D1|受注残 → 販売残', 'F1|販売元 → 仕入先') @($r | Where-Object Kind -eq '値' | ForEach-Object { '{0}|{1}' -f $_.Cell, $_.Change } | Sort-Object)
}

Test-Case 'Replace-Excel: 数式のあるブックでセルの文字を置換したら、開いたときに再計算させる（置換したセルを参照する数式が、古い文字のまま表示されないように）' {
    $make = {
        param([string] $Cell, [string] $Formula)
        $path = Join-Path (New-TestDir) '参照.xlsx'
        New-SheetsBook $path ([ordered]@{ '表紙' = @(@('受注管理システム'), @('X')); '本文' = @(@('Y'), @('別')) })
        if ($Cell) { Edit-ZipText $path 'xl/worksheets/sheet1.xml' { param($x) [regex]::Replace($x, '<c r="A1"[^>]*>.*?</c>', $Cell) } }
        if ($Formula) { Edit-ZipText $path 'xl/worksheets/sheet2.xml' { param($x) [regex]::Replace($x, '<c r="A1"[^>]*>.*?</c>', $Formula) } }
        Edit-ZipText $path 'xl/workbook.xml' { param($x) [regex]::Replace($x, '<calcPr[^>]*/>', '').Replace('</workbook>', '<calcPr calcId="191029"/></workbook>') }
        return $path
    }
    $formula = '<c r="A1" t="str"><f>表紙!A1</f><v>受注管理システム</v></c>'
    $calc = { param($Path) [regex]::Match((Read-PartText $Path 'xl/workbook.xml'), '<calcPr[^>]*/>').Value }
    $a = @{ Pattern = '受注管理'; Replacement = '販売管理'; Force = $true }

    $file = & $make '' $formula
    Assert-Equal @('表紙!A1') @(Invoke-Replace ($a + @{ Path = $file }) | ForEach-Object { $_.Location })
    Assert-Equal '<calcPr calcId="191029" fullCalcOnLoad="1"/>' (& $calc $file) '共有文字列'
    Assert-Match (Read-PartText $file 'xl/worksheets/sheet2.xml') '<f>表紙!A1</f><v>受注管理システム</v>' '数式と計算結果は書き換えない'
    Assert-WellFormed $file

    $file = & $make '' $formula
    $null = Invoke-Replace ($a + @{ Path = $file; SheetNamePattern = '^表紙$' })
    Assert-Equal '<calcPr calcId="191029" fullCalcOnLoad="1"/>' (& $calc $file) '数式が対象外のシートにあるとき'

    $file = & $make '<c r="A1" t="inlineStr"><is><t>受注管理システム</t></is></c>' '<x:c xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" r="A1"><x:f ca="1">LEN(表紙!A1)</x:f><x:v>8</x:v></x:c>'
    $null = Invoke-Replace ($a + @{ Path = $file })
    Assert-Equal '<calcPr calcId="191029" fullCalcOnLoad="1"/>' (& $calc $file) 'セル内の文字列'

    $file = & $make '' ''
    $null = Invoke-Replace ($a + @{ Path = $file })
    Assert-Equal '<calcPr calcId="191029"/>' (& $calc $file) '数式の無いブックは変えない'

    $file = & $make '<c r="A1"><v>1</v></c>' $formula
    Add-TestDrawing $file @(@{ Kind = 'sp'; Name = '図1'; Text = '受注管理'; From = @(1, 1); To = @(4, 4) })
    Assert-Equal @('図形') @(Invoke-Replace ($a + @{ Path = $file }) | ForEach-Object { $_.Kind })
    Assert-Equal '<calcPr calcId="191029"/>' (& $calc $file) '図形だけを置換したときは変えない'
}

function Get-ReferenceTexts {
    #     ブックのシート名・名前の定義・数式・入力規則を、Search-Excel で「種類|場所|文字」の一覧にする
    param([string] $Path, [string[]] $Target = @('SheetName', 'DefinedName', 'Formula'))
    return @(& $SearchExcel -Pattern '[\s\S]' -Path ([System.Management.Automation.WildcardPattern]::Escape($Path)) -Target $Target 6>$null 3>$null | ForEach-Object { '{0}|{1}|{2}' -f $_.Kind, $_.Location, $_.Text })
}

Test-Case 'Replace-Excel: -IncludeName で、シート名と名前の定義を置換し、参照している数式・リンク・グラフ・入力規則・図形・印刷範囲も直す' {
    $dir = New-TestDir
    $file = Join-Path $dir 'A.xlsx'
    Copy-Item -LiteralPath (Join-Path (Copy-Fixture 'merge') 'A.xlsx') -Destination $file
    $list = Join-Path (New-TestDir) 'list.csv'
    @('置換前,置換後', '一覧,台帳', '表紙,扉', '税率,消費税率') | Set-Content -LiteralPath $list -Encoding UTF8
    $before = @(Get-ReferenceTexts $file)
    $r = Invoke-Replace @{ ListPath = $list; Path = $file; IncludeName = $true; Force = $true }
    Assert-Equal @('シート名|表紙|表紙 → 扉', 'シート名|一覧 表|一覧 表 → 台帳 表', '名前の定義|税率|税率 → 消費税率') @($r | Select-Object -First 3 | ForEach-Object { '{0}|{1}|{2}' -f $_.Kind, $_.Location, $_.Change })
    Assert-WellFormed $file
    # 数式・名前の定義は、名前だけが変わる（数・順番・ほかの文字は同じ）。C3 の "表紙!A1" はただの文字なので変わらない
    $expected = @($before | ForEach-Object { if ($_ -like '数式|表紙!C3|*') { $_ -replace '^数式.表紙', '数式|扉'; return }; ($_ -replace '一覧 表', '台帳 表' -replace '表紙(?=[|!:]|$)', '扉' -replace '(?<![一-龥])税率', '消費税率') })
    Assert-Equal $expected @(Get-ReferenceTexts $file)
    # どのパーツにも、古い名前の参照が残らない
    foreach ($part in @('xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'docProps/app.xml')) {
        Assert-NotMatch ((Read-PartText $file $part) -replace '"表紙!A1"|<v>[^<]*</v>', '') "(?:表紙|一覧 表)(?:'|&apos;)?!" $part
    }
    Assert-Match (Read-PartText $file 'xl/charts/chart1.xml') "'台帳 表'!\`$B\`$2:\`$B\`$4"
    Assert-Match (Read-PartText $file 'xl/drawings/drawing1.xml') "textlink=`"'台帳 表'!\`$A\`$2`""
    Assert-Match (Read-PartText $file 'docProps/app.xml') '<vt:lpstr>扉!Print_Area</vt:lpstr>'
    Assert-Match (Read-PartText $file 'xl/workbook.xml') 'fullCalcOnLoad="1"'
    Assert-Equal 0 (Invoke-Replace @{ ListPath = $list; Path = $file; IncludeName = $true; Force = $true }).Count '2 回目は何も変わらない'
}

Test-Case 'Replace-Excel: -IncludeName は、フォーム・ピボットテーブル・図形のリンク・テーブルの計算列・複数のシートにまたがる数式も直し、文字だけのところは変えない' {
    $file = Join-Path (New-TestDir) 'a.xlsx'
    New-SheetsBook $file ([ordered]@{ '受注' = @(@('a'), @('1')); '受注 明細' = @(@('b'), @('2')); '参照' = @(@('c'), @('3'), @('4'), @('5'), @('6'), @('7')) })
    Edit-ZipText $file 'xl/workbook.xml' { param($x) $x -replace '</sheets>', '</sheets><definedNames><definedName name="受注_範囲">受注!$A$1:$A$9</definedName><definedName name="受注_範囲" localSheetId="1">''受注 明細''!$A$1</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">受注!$1:$1</definedName></definedNames>' }
    $formulas = @('SUM(受注:''受注 明細''!A1)', 'SUM(''受注:受注 明細''!A1)', 'SUM(A1:受注!B2)', '受注!受注_範囲', 'IF(A1=&quot;受注!&quot;,受注_範囲,受注(1))', 'INDIRECT(&quot;受注!A1&quot;)&amp;&quot;受注&quot;')
    Edit-ZipText $file 'xl/worksheets/sheet3.xml' { param($x) $x -replace '</sheetData>', ('<row r="20">' + (-join @(0..5 | ForEach-Object { '<c r="{0}20"><f>{1}</f><v>0</v></c>' -f 'ABCDEF'[$_], $formulas[$_] })) + '</row></sheetData>') }
    $main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    Set-TestZipParts $file @{
        'xl/ctrlProps/ctrlProp1.xml' = '<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="List" fmlaLink="受注!$A$1" fmlaRange="''受注 明細''!$A$1:$A$3"/>'
        'xl/drawings/vmlDrawing9.vml' = '<xml xmlns:x="urn:schemas-microsoft-com:office:excel"><x:ClientData ObjectType="Drop"><x:FmlaLink>受注!$A$1</x:FmlaLink><x:FmlaMacro>[0]!受注_登録</x:FmlaMacro><br></x:ClientData></xml>'
        'xl/pivotCache/pivotCacheDefinition1.xml' = "<pivotCacheDefinition $main><cacheSource type=`"worksheet`"><worksheetSource ref=`"A1:B3`" sheet=`"受注 明細`"/></cacheSource><cacheFields count=`"1`"><cacheField name=`"受注`"/></cacheFields></pivotCacheDefinition>"
        'xl/pivotCache/pivotCacheDefinition2.xml' = "<pivotCacheDefinition $main><cacheSource type=`"worksheet`"><worksheetSource name=`"受注_範囲`"/></cacheSource></pivotCacheDefinition>"
        'xl/drawings/_rels/drawing9.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="#''受注%20明細''!A1"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/#受注!A1" TargetMode="External"/></Relationships>'
        'xl/tables/table9.xml' = "<table $main id=`"9`" displayName=`"T9`" ref=`"A1:B2`"><tableColumns count=`"1`"><tableColumn id=`"1`" name=`"受注`"><calculatedColumnFormula>受注!A1*2</calculatedColumnFormula></tableColumn></tableColumns></table>"
    }
    $null = Invoke-Replace @{ Pattern = '受注'; Replacement = '販売 管理'; SimpleMatch = $true; Path = $file; IncludeName = $true; Force = $true }
    $book = Read-PartText $file 'xl/workbook.xml'
    Assert-Equal @('販売 管理', '販売 管理 明細', '参照') @([regex]::Matches($book, '<sheet [^>]*?name="([^"]*)"') | ForEach-Object { $_.Groups[1].Value })
    Assert-Match $book '<definedName name="受注_範囲">''販売 管理''!\$A\$1:\$A\$9</definedName><definedName name="受注_範囲" localSheetId="1">''販売 管理 明細''!\$A\$1<' '名前の定義には空白を使えないので、名前はそのままで中身だけ直す'
    Assert-Match $book '>''販売 管理''!\$1:\$1<' '印刷タイトル'
    $sheet = Read-PartText $file 'xl/worksheets/sheet3.xml'
    Assert-Equal @('SUM(受注:''販売 管理 明細''!A1)', 'SUM(''販売 管理:販売 管理 明細''!A1)', 'SUM(A1:''販売 管理''!B2)', '''販売 管理''!受注_範囲', 'IF(A1="受注!",受注_範囲,受注(1))', 'INDIRECT("''販売 管理''!A1")&amp;"受注"') @([regex]::Matches($sheet, '<f>(.*?)</f>') | ForEach-Object { $_.Groups[1].Value.Replace('&quot;', '"') })
    Assert-Match (Read-PartText $file 'xl/ctrlProps/ctrlProp1.xml') 'fmlaLink="''販売 管理''!\$A\$1" fmlaRange="''販売 管理 明細''!\$A\$1:\$A\$3"'
    Assert-Match (Read-PartText $file 'xl/drawings/vmlDrawing9.vml') '<x:FmlaLink>(?:''|&apos;)販売 管理(?:''|&apos;)!\$A\$1</x:FmlaLink><x:FmlaMacro>\[0\]!受注_登録</x:FmlaMacro><br>'
    Assert-Match (Read-PartText $file 'xl/pivotCache/pivotCacheDefinition1.xml') 'sheet="販売 管理 明細"[\s\S]*<cacheField name="受注"'
    Assert-Match (Read-PartText $file 'xl/pivotCache/pivotCacheDefinition2.xml') 'worksheetSource name="受注_範囲"'
    Assert-Match (Read-PartText $file 'xl/drawings/_rels/drawing9.xml.rels') 'Target="#''販売%20管理%20明細''!A1"[\s\S]*Target="https://example.com/#受注!A1"'
    Assert-Match (Read-PartText $file 'xl/tables/table9.xml') 'name="受注"[^>]*><calculatedColumnFormula>''販売 管理''!A1\*2<'
}

Test-Case 'Replace-Excel: -IncludeName と -Target Formula を一緒に使っても、数式の中のシート名は実際のシートの名前と合う（共有数式・入力規則も）' {
    $make = {
        $file = Join-Path (New-TestDir) 'a.xlsx'
        New-SheetsBook $file ([ordered]@{ '受注' = @(@('a'), @('1')); '受注受注受注受注受注受注受注受注受注' = @(@('b'), @('2')); '参照' = @(@('c'), @('3')) })
        Edit-ZipText $file 'xl/worksheets/sheet3.xml' { param($x) $x -replace '</sheetData>', '<row r="8"><c r="A8"><f t="shared" ref="A8:A9" si="0">受注!A1&amp;"受注"</f><v>0</v></c><c r="B8"><f>受注受注受注受注受注受注受注受注受注!B1&amp;"受注"</f><v>0</v></c></row><row r="9"><c r="A9"><f t="shared" si="0"/><v>0</v></c></row></sheetData><dataValidations count="1"><dataValidation type="list" sqref="C1"><formula1>受注!$A$1:$A$3</formula1></dataValidation></dataValidations>' }
        $file
    }
    $formulas = { param($file) [regex]::Matches((Read-PartText $file 'xl/worksheets/sheet3.xml'), '<(f|formula1)\b[^>]*>([^<]+)</') | ForEach-Object { $_.Groups[2].Value.Replace('&amp;', '&').Replace('&quot;', '"') } }

    # シート 2 は「販売管理」9 回で 31 文字を超えるので、名前を変えない。参照も変えない
    $file = & $make
    $r = Invoke-Replace @{ Pattern = '受注'; Replacement = '販売管理'; SimpleMatch = $true; Path = $file; Target = 'Value', 'Formula', 'Validation'; IncludeName = $true; Force = $true }
    Assert-Equal @('販売管理!A1&"販売管理"', '受注受注受注受注受注受注受注受注受注!B1&"販売管理"', '販売管理!$A$1:$A$3') @(& $formulas $file)
    Assert-Equal '=受注!A2&"受注" → =販売管理!A2&"販売管理"' @($r | Where-Object Cell -eq 'A9')[0].Change '写しのセルの記録も、置換前は古い名前・置換後は新しい名前'
    Assert-WellFormed $file

    # シート名を変えないときは、数式の中のシート名も変えない（変えると参照が壊れる）
    $file = & $make
    $null = Invoke-Replace @{ Pattern = '受注'; Replacement = '販売管理'; SimpleMatch = $true; Path = $file; Target = 'Formula'; Force = $true }
    Assert-Equal @('受注!A1&"販売管理"', '受注受注受注受注受注受注受注受注受注!B1&"販売管理"', '受注!$A$1:$A$3') @(& $formulas $file)
    # 置換した名前のシートがあれば、参照先を変える置換なので変える
    $file = & $make
    $null = Invoke-Replace @{ Pattern = '^受注!'; Replacement = '参照!'; Path = $file; Target = 'Formula'; Force = $true }
    Assert-Equal '参照!A1&"受注"' @(& $formulas $file)[0]
}

Test-Case 'Replace-Excel: シート名にできない名前・ほかのシートと同じ名前・保護されたブックのシート名は置換せず、理由を知らせる' {
    $run = {
        param($Sheets, [hashtable] $Options, [scriptblock] $Edit)
        $file = Join-Path (New-TestDir) 'a.xlsx'
        New-SheetsBook $file $Sheets
        if ($Edit) { Edit-ZipText $file 'xl/workbook.xml' $Edit }
        $warnings = @(& $ReplaceExcel -Path $file -IncludeName -Force @Options 3>&1 6>$null | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message })
        $names = @([regex]::Matches((Read-PartText $file 'xl/workbook.xml'), '<sheet [^>]*?name="([^"]*)"') | ForEach-Object { $_.Groups[1].Value })
        '{0}|{1}' -f ($names -join ','), ($warnings -join ' ')
    }
    $two = [ordered]@{ '受注' = @(@('a'), @('1')); '販売' = @(@('b'), @('2')) }
    Assert-Match (& $run $two @{ Pattern = '受注'; Replacement = '販売' }) '^受注,販売\|.*「受注」（ほかのシートと同じ「販売」になるため）'
    Assert-Match (& $run $two @{ Pattern = '受注'; Replacement = '受/注' }) '^受注,販売\|.*使えない文字'
    Assert-Match (& $run $two @{ Pattern = '受注'; Replacement = '' }) '^受注,販売\|.*名前が空になるため'
    Assert-Match (& $run $two @{ Pattern = '受注'; Replacement = ('長' * 32) }) '^受注,販売\|.*31 文字を超えるため'
    Assert-Match (& $run $two @{ Pattern = '受注'; Replacement = '発注' } { param($x) $x -replace '<sheets>', '<workbookProtection lockStructure="1"/><sheets>' }) '^受注,販売\|.*ブックの構成が保護されているため'
    # 2 つのシートが入れ替わりに同じ名前になるときは、どちらも変えない
    Assert-Match (& $run ([ordered]@{ '一覧1' = @(@('a'), @('1')); '一覧2' = @(@('b'), @('2')) }) @{ Pattern = '\d'; Replacement = '' }) '^一覧1,一覧2\|'
    # 対象外にしたシートの名前は変えない
    Assert-Match (& $run ([ordered]@{ '受注1' = @(@('a'), @('1')); '受注2' = @(@('b'), @('2')) }) @{ Pattern = '受注'; Replacement = '販売'; SheetNameExclude = '2$' }) '^販売1,受注2\|$'
}

Test-Case 'Replace-Excel: -IncludeName は、ほかのブックのシートへのリンクと参照も直す。先にシート名だけ変えてあったリンクも、後から直せる' {
    $make = {
        $dir = New-TestDir
        New-SheetsBook (Join-Path $dir '設計書.xlsx') ([ordered]@{ '受注一覧' = @(@('a'), @('1')) })
        New-SheetsBook (Join-Path $dir '目次.xlsx') ([ordered]@{ '目次' = @(@('b'), @('2')) })
        $menu = Join-Path $dir '目次.xlsx'
        Edit-ZipText $menu 'xl/worksheets/sheet1.xml' { param($x) ($x -replace '</sheetData>', '<row r="8"><c r="A8"><f>[1]受注一覧!A1</f><v>0</v></c><c r="B8"><f>HYPERLINK("設計書.xlsx#受注一覧!A1","x")</f><v>0</v></c><c r="C8"><f>HYPERLINK("[無い.xlsx]受注一覧!A1","x")</f><v>0</v></c></row></sheetData>') -replace '(?s)(<pageMargins.*)?</worksheet>', '<hyperlinks><hyperlink xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ref="A2" r:id="rId91" location="受注一覧!B5"/></hyperlinks>$1</worksheet>' }
        Edit-ZipText $menu 'xl/workbook.xml' { param($x) $x -replace '</sheets>', '</sheets><externalReferences><externalReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId91"/></externalReferences>' }
        Edit-ZipText $menu 'xl/_rels/workbook.xml.rels' { param($x) $x -replace '</Relationships>', '<Relationship Id="rId91" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>' }
        $rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId91" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{0}" Target="%E8%A8%AD%E8%A8%88%E6%9B%B8.xlsx" TargetMode="External"/></Relationships>'
        Set-TestZipParts $menu @{
            'xl/worksheets/_rels/sheet1.xml.rels' = ($rels -f 'hyperlink')
            'xl/externalLinks/externalLink1.xml' = '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId91"><sheetNames><sheetName val="受注一覧"/></sheetNames></externalBook></externalLink>'
            'xl/externalLinks/_rels/externalLink1.xml.rels' = ($rels -f 'externalLinkPath')
        }
        $dir
    }
    $check = {
        param($Dir)
        $menu = Join-Path $Dir '目次.xlsx'
        $sheet = Read-PartText $menu 'xl/worksheets/sheet1.xml'
        Assert-Match $sheet '<f>\[1\]販売一覧!A1</f>'
        Assert-Match $sheet '<f>HYPERLINK\("設計書\.xlsx#販売一覧!A1","x"\)</f>'
        Assert-Match $sheet '<f>HYPERLINK\("\[無い\.xlsx\]受注一覧!A1","x"\)</f>' '無いブックへのリンクは変えない'
        Assert-Match $sheet 'location="販売一覧!B5"'
        Assert-Match (Read-PartText $menu 'xl/externalLinks/externalLink1.xml') '<sheetName val="販売一覧"'
        Assert-WellFormed $menu
    }
    $options = @{ Pattern = '受注'; Replacement = '販売'; SimpleMatch = $true; IncludeName = $true; Force = $true }
    $dir = & $make
    $r = Invoke-Replace ($options + @{ Path = $dir })
    & $check $dir
    Assert-Equal @('設計書.xlsx|シート名||受注一覧 → 販売一覧', '目次.xlsx|リンク|目次!B8|=HYPERLINK("設計書.xlsx#受注一覧!A1","x") → =HYPERLINK("設計書.xlsx#販売一覧!A1","x")', '目次.xlsx|リンク|目次!A2|設計書.xlsx#受注一覧!B5 → 設計書.xlsx#販売一覧!B5', '目次.xlsx|リンク||[設計書.xlsx]受注一覧 → [設計書.xlsx]販売一覧' | Sort-Object) `
        @($r | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.File, $_.Kind, $(if ($_.Kind -eq 'リンク') { $_.Location }), ('{0} → {1}' -f $_.Before, $_.After) } | Sort-Object) '直したリンクも一覧に出す'
    Assert-Equal 0 (Invoke-Replace ($options + @{ Path = $dir })).Count

    # リンク元のブックだけ後から置換しても、リンク先の今のシート名に合わせる
    $dir = & $make
    $null = Invoke-Replace ($options + @{ Path = (Join-Path $dir '設計書.xlsx') })
    Assert-Match (Read-PartText (Join-Path $dir '目次.xlsx') 'xl/worksheets/sheet1.xml') 'location="受注一覧!B5"'
    $null = Invoke-Replace ($options + @{ Path = (Join-Path $dir '目次.xlsx') })
    & $check $dir

    # リンク先のシート名を変えないとき（読み取り専用など）は、リンクも変えない
    $dir = & $make
    $target = Get-Item -LiteralPath (Join-Path $dir '設計書.xlsx')
    $target.IsReadOnly = $true
    try { $r = Invoke-Replace ($options + @{ Path = $dir }) } finally { $target.IsReadOnly = $false }
    Assert-Equal @('スキップ') @($r | ForEach-Object { $_.Result })
    Assert-Match (Read-PartText (Join-Path $dir '目次.xlsx') 'xl/worksheets/sheet1.xml') 'location="受注一覧!B5"'
}

Test-Case 'Replace-Excel: -IncludeName は、Word からのリンク・フィールド・貼り付けた表とグラフにあるシート名と名前の定義も直す。ファイル名と一緒に変えても、後から変えても同じ' {
    $make = {
        $dir = New-TestDir
        $book = Join-Path $dir '受注設計.xlsx'
        New-SheetsBook $book ([ordered]@{ '受注一覧' = @(@('a'), @('1')); '受注 詳細' = @(@('b'), @('2')); '概要' = @(@('c'), @('3')) })
        Edit-ZipText $book 'xl/workbook.xml' { param($x) $x -replace '</sheets>', '</sheets><definedNames><definedName name="受注範囲">受注一覧!$A$1:$B$2</definedName></definedNames>' }
        $full = $book.Replace('\', '/').TrimStart('/')
        $word = Join-Path $dir '説明.docx'
        New-WordDoc $word @('説明')
        $targets = @('受注設計.xlsx', '受注設計.xlsx#受注一覧!C3', "file:///$full!受注一覧!R1C1:R5C3", 'https://example.com/受注設計.xlsx', '無い.xlsx')
        $links = @(@(1, "w:anchor=""受注一覧!A1"""), @(1, "w:anchor=""'受注 詳細'!B2"""), @(1, 'w:anchor="受注範囲"'), @(1, 'w:docLocation="概要!A1"'), @(4, 'w:anchor="受注一覧!A1"'), @(5, 'w:anchor="受注一覧!A1"'))
        $body = -join @($links | ForEach-Object { '<w:p><w:hyperlink xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId{0}" {1}><w:r><w:t>x</w:t></w:r></w:hyperlink></w:p>' -f ($_[0] + 70), $_[1] })
        $body += '<w:p><w:hyperlink w:anchor="受注一覧"><w:r><w:t>しおり</w:t></w:r></w:hyperlink></w:p>'
        $fields = @(@(' HYPERLINK "受注設計.xlsx" \l "受注', '一覧!A1" \o "受注の一覧" '), @(' HYPERLINK \l "受注一覧" '), @(' LINK Excel.Sheet.12 ".\\受注設計.xlsx" "受注 詳細!R1C1:R2C2" \a \f 5 '), @(' LINK Excel.Sheet.12 .\\受注設計.xlsx 受注範囲 \a '), @(' LINK Excel.Chart.8 "受注設計.xlsx" "受注一覧![受注設計.xlsx]受注一覧 グラフ 1" \a '))
        foreach ($f in $fields) { $body += '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' + (-join @($f | ForEach-Object { '<w:r><w:instrText xml:space="preserve">' + $_ + '</w:instrText></w:r>' })) + '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' }
        Edit-ZipText $word 'word/document.xml' { param($x) $x.Replace('</w:body>', $body + '</w:body>') }
        $rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{0}</Relationships>'
        $rel = '<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{1}" Target="{2}" TargetMode="External"/>'
        Set-TestZipParts $word @{
            'word/_rels/document.xml.rels' = ($rels -f (-join @(for ($i = 0; $i -lt $targets.Count; $i++) { $rel -f ($i + 71), 'hyperlink', $targets[$i] })))
            'word/charts/chart1.xml' = '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:f>[受注設計.xlsx]受注一覧!$A$1</c:f><c:f>''[受注設計.xlsx]受注 詳細''!$A$1:$A$3</c:f><c:f>(概要!$A$1,受注一覧!$C$1)</c:f><c:f>[受注設計.xlsx]!受注範囲</c:f><c:externalData r:id="rId1"/></c:chartSpace>'
            'word/charts/_rels/chart1.xml.rels' = ($rels -f ($rel -f 1, 'oleObject', '受注設計.xlsx'))
        }
        $dir
    }
    $check = {
        param($Dir, [string] $Book)
        $word = Join-Path $Dir '説明.docx'
        $doc = (Read-PartText $word 'word/document.xml').Replace('&apos;', "'")
        Assert-Equal @('販売一覧!A1', "'販売 詳細'!B2", '販売範囲', '受注一覧!A1', '受注一覧!A1', '受注一覧') @([regex]::Matches($doc, 'w:anchor="([^"]*)"') | ForEach-Object { $_.Groups[1].Value }) 'URL・無いブック・Word の中へのリンクは変えない'
        Assert-Equal @("HYPERLINK ""$Book"" \l ""販売一覧!A1"" \o ""受注の一覧""", 'HYPERLINK \l "受注一覧"', "LINK Excel.Sheet.12 "".\\$Book"" ""販売 詳細!R1C1:R2C2"" \a \f 5", "LINK Excel.Sheet.12 .\\$Book 販売範囲 \a", "LINK Excel.Chart.8 ""$Book"" ""販売一覧![$Book]販売一覧 グラフ 1"" \a") `
            @([regex]::Matches($doc, '<w:instrText[^>]*>([^<]+)</w:instrText>') | ForEach-Object { $_.Groups[1].Value.Trim() })
        $rels = Read-PartText $word 'word/_rels/document.xml.rels'
        Assert-Match $rels ('Target="' + [regex]::Escape($Book) + '#販売一覧!C3"')
        Assert-Match $rels ('Target="file:///[^"]*/' + [regex]::Escape($Book) + '!販売一覧!R1C1:R5C3"')
        Assert-Equal @("[$Book]販売一覧!`$A`$1", "'[$Book]販売 詳細'!`$A`$1:`$A`$3", '(概要!$A$1,販売一覧!$C$1)', "[$Book]!販売範囲") @([regex]::Matches((Read-PartText $word 'word/charts/chart1.xml').Replace('&apos;', "'"), '<c:f>([^<]*)</c:f>') | ForEach-Object { $_.Groups[1].Value })
        Assert-WellFormed $word
    }
    $options = @{ Pattern = '受注'; Replacement = '販売'; SimpleMatch = $true; IncludeName = $true; IncludeWord = $true; Force = $true }

    # シート名だけ → 後からファイル名も
    $dir = & $make
    $r = Invoke-Replace ($options + @{ Path = $dir })
    & $check $dir '受注設計.xlsx'
    $links = @($r | Where-Object { $_.Kind -eq 'リンク' } | ForEach-Object { '{0}|{1} → {2}' -f $_.Location, $_.Before, $_.After })
    Assert-Equal 10 $links.Count
    Assert-True ($links -contains "本文|受注設計.xlsx#'受注 詳細'!B2 → 受注設計.xlsx#'販売 詳細'!B2") ($links -join "`n")
    Assert-Equal 0 (Invoke-Replace ($options + @{ Path = $dir })).Count '2 回目は何も変わらない'
    $null = Invoke-Replace ($options + @{ Path = $dir; IncludeFileName = $true })
    & $check $dir '販売設計.xlsx'

    # 一緒に変えたときは、同じリンクの記録は 1 件
    $dir = & $make
    $r = Invoke-Replace ($options + @{ Path = $dir; IncludeFileName = $true })
    & $check $dir '販売設計.xlsx'
    Assert-Equal 1 @($r | Where-Object { $_.Before -ceq '受注設計.xlsx#受注一覧!C3' -and $_.After -ceq '販売設計.xlsx#販売一覧!C3' }).Count
    Assert-Equal 0 @($r | Where-Object { $_.Kind -eq 'リンク' -and $_.Before -like '*販売*' }).Count

    # Word だけ後から置換しても、ブックの今のシート名と名前に合わせる
    $dir = & $make
    $null = Invoke-Replace ($options + @{ Path = (Join-Path $dir '受注設計.xlsx') })
    $null = Invoke-Replace ($options + @{ Path = (Join-Path $dir '説明.docx') })
    & $check $dir '受注設計.xlsx'
}

Test-Case 'Replace-Excel: 付けないときはシート名を変えず、置換していないシート名・名前の定義を知らせる。結果の一覧のリンクは新しいシート名になる' {
    $dir = New-TestDir
    $file = Join-Path $dir 'a.xlsx'
    New-SheetsBook $file ([ordered]@{ '受注 一覧' = @(@('受注番号'), @('1')); '概要' = @(@('b'), @('2')) })
    $warnings = @(& $ReplaceExcel -Pattern '受注' -Replacement '販売' -Path $file -Force 3>&1 6>$null | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message })
    Assert-Match ($warnings -join ' ') 'シート名・名前の定義にも、置換する文字があります（1 件）: 受注 一覧（a\.xlsx）。これも置換するときは、-IncludeName（画面では「シートの名前も置き換える」）'
    Assert-Match (Read-PartText $file 'xl/workbook.xml') 'name="受注 一覧"'
    Assert-Equal 0 @(& $ReplaceExcel -Pattern '無い文字' -Replacement 'x' -Path $file -Force 3>&1 6>$null).Count

    $out = Join-Path $dir '結果.xlsx'
    $null = Invoke-Replace @{ Pattern = '販売|受注'; Replacement = '発注'; Path = $file; IncludeName = $true; Force = $true; OutXlsx = $out }
    $locations = @([regex]::Matches((Read-PartText $out 'xl/worksheets/sheet1.xml'), 'location="([^"]*)"') | ForEach-Object { $_.Groups[1].Value.Replace('&apos;', "'") })
    Assert-True ($locations -contains "'発注 一覧'!A1") ($locations -join ' ')
    Assert-Equal 0 @($locations | Where-Object { $_ -like '*受注*' }).Count
}

Test-Case 'Replace-Excel: 置換していない、数式の中の文字と条件付き書式の条件を、場所と一緒に知らせる' {
    $dir = New-TestDir
    $path = Join-Path $dir '状態.xlsx'
    New-SheetsBook $path ([ordered]@{ '受注一覧' = @(@('状態', '件数'), @('受注', 'x1'), @('出荷', 'x2'), @('受注', 'x3'), @('受注', 'x4'), @('保留', 'x5'), @('保留', 'x6')) })
    $xml = Read-ZipEntryText $path 'xl/worksheets/sheet1.xml'
    # 文字のある数式、共有数式、シート名だけの数式（別に知らせる）、文字の無い数式、関係の無い文字の数式
    $formulas = [ordered]@{ B2 = '<f>COUNTIF(A2:A7,"受注")</f>'; B3 = '<f t="shared" ref="B3:B4" si="0">IF(A3=&quot;受注&quot;,1,0)</f>'; B4 = '<f t="shared" si="0"/>'; B5 = '<f>INDIRECT("受注一覧!A"&amp;2)</f>'; B6 = '<f>受注一覧!A2</f>'; B7 = '<f>IF(A7="出荷",1,0)</f>' }
    foreach ($ref in $formulas.Keys) { $xml = [regex]::Replace($xml, ('<c r="{0}"([^>]*?) t="\w+"([^>]*)>.*?</c>' -f $ref), ('<c r="{0}"$1$2>{1}<v>0</v></c>' -f $ref, $formulas[$ref].Replace('$', '$$'))) }
    Assert-Equal 6 ([regex]::Matches($xml, '<f[ >]').Count) 'テスト用の数式'
    $rule = '<conditionalFormatting sqref="{0}"><cfRule type="{1}" priority="{2}"{3}><formula>{4}</formula></cfRule></conditionalFormatting>'
    $xml = [regex]::Replace($xml, '<autoFilter[^>]*/>', '').Replace('</sheetData>', '</sheetData>' + ($rule -f 'A2:A7', 'cellIs', 1, ' operator="equal"', '"受注"') + ($rule -f 'B2:B7', 'expression', 2, '', '$A2="出荷"'))
    Set-TestZipParts $path @{ 'xl/worksheets/sheet1.xml' = $xml }

    $run = { param([hashtable] $Options) @(& $ReplaceExcel -Pattern 受注 -Replacement 販売 -Path $path @Options 6>$null 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { "$_" }) }
    $w = & $run @{ WhatIf = $true }
    Assert-Equal 3 $w.Count '試しに実行: シート名・数式・条件付き書式'
    Assert-Match $w[1] '数式の中に " " で書いた文字は置換していません（2 か所）: 受注一覧!B2 など 2 か所（状態\.xlsx）' 'シート名だけの数式と、一致しない数式は数えない'
    Assert-Match $w[1] '「置き換えるところ」で Formula だけを選ぶ'
    Assert-Match $w[2] '条件付き書式の条件にある文字は置換していません（1 か所）: 受注一覧!A2:A7（状態\.xlsx）'
    Assert-Equal 0 @(& $run @{ WhatIf = $true; Target = 'Shape', 'Comment' }).Count 'セルを置換しないときは知らせない'

    # 案内のとおりに、もう一度 -Target Formula で実行すれば、数式の知らせは無くなる
    $w = & $run @{ Force = $true; IncludeName = $true }
    Assert-Equal 2 $w.Count '本番'
    Assert-Match $w[0] '販売一覧!B2 など 2 か所' '本番では、変えた後のシート名で知らせる'
    $w = @(& $run @{ Force = $true; Target = 'Formula' })
    Assert-Equal 1 $w.Count
    Assert-Match $w[0] '条件付き書式の条件'
    $xml = Read-ZipEntryText $path 'xl/worksheets/sheet1.xml'
    Assert-Match $xml 'COUNTIF\(A2:A7,"販売"\)'
    Assert-Match $xml '<formula>"受注"</formula>' '条件付き書式は変えない'
}

Test-Case 'Replace-Excel: 数・日付として入力したセルは置換せず、検索では見つかるセルが残ることを、場所と一緒に知らせる' {
    $dir = New-TestDir
    $path = Join-Path $dir '予定.xlsx'
    New-SheetsBook $path ([ordered]@{ '予定' = @(@('日付', '金額', '備考'), @('x1', 'x2', '2026/12/01 に開始'), @('x3', 'x4', '1234567 円')) })
    $styles = Read-ZipEntryText $path 'xl/styles.xml'
    $xf = [regex]::Matches([regex]::Match($styles, '(?s)<cellXfs.*?</cellXfs>').Value, '<xf ').Count
    $styles = $styles -replace '</cellXfs>', '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs>' -replace '<cellXfs count="\d+"', ('<cellXfs count="{0}"' -f ($xf + 1))
    $xml = Read-ZipEntryText $path 'xl/worksheets/sheet1.xml'
    # A2 = 2026/12/01（日付）、B2 = 1234567、A3 = 数式の日付、B3 = 1234567 の文字の数式
    $cells = @{ A2 = ('<c r="A2" s="{0}"><v>46357</v></c>' -f $xf); B2 = '<c r="B2"><v>1234567</v></c>'; A3 = ('<c r="A3" s="{0}"><f>A2</f><v>46357</v></c>' -f $xf); B3 = '<c r="B3"><f>B2</f><v>1234567</v></c>' }
    foreach ($ref in $cells.Keys) { $xml = [regex]::Replace($xml, ('<c r="{0}"[^>]*>.*?</c>' -f $ref), $cells[$ref]) }
    Set-TestZipParts $path @{ 'xl/worksheets/sheet1.xml' = $xml; 'xl/styles.xml' = $styles }

    $run = { param([hashtable] $Options) @(& $ReplaceExcel -Path $path -WhatIf @Options 6>$null 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { "$_" }) }
    $cases = @(
        @('2026/12/01', $true, '予定!A2'), @('2026年12月1日', $true, '予定!A2'), @('1234567', $true, '予定!B2'), @('1,234,567', $true, '予定!B2'), @('\d{7}', $false, '予定!B2'), @('(金額)?12345\d+', $false, '予定!B2')
    )
    foreach ($c in $cases) {
        $w = @(& $run @{ Pattern = $c[0]; Replacement = 'z'; SimpleMatch = $c[1] })
        Assert-Equal 1 $w.Count $c[0]
        Assert-Match $w[0] ('数や日付として入力したセルは置換していません（1 か所）: {0}（予定\.xlsx）' -f $c[2]) '数式のセルと文字のセルは数えない'
    }
    $w = @(& $run @{ Pattern = '\d+'; Replacement = 'z' })
    Assert-Match $w[0] '（2 か所）: 予定!A2 など 2 か所（予定\.xlsx）'
    Assert-Equal 0 @(& $run @{ Pattern = '開始'; Replacement = '終了' }).Count
    Assert-Equal 0 @(& $run @{ Pattern = '\s'; Replacement = '' }).Count '数字に一致しない規則'
    Assert-Equal 0 @(& $run @{ Pattern = '1234567'; Replacement = 'z'; Target = 'Comment' }).Count 'セルを置換しないとき'
    Assert-Equal 0 @(& $run @{ Pattern = '1234567'; Replacement = 'z'; SheetNameExclude = '予定' }).Count '外したシート'
}

Test-Case 'Replace-Excel: 置換していないファイル（PowerPoint・PDF など）を、名前と一緒に知らせる' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir 'a.xlsx') ([ordered]@{ '一覧' = @(@('受注'), @('1')) })
    foreach ($n in '説明.pptx', '手順.pdf', '写真.png', '取込.csv') { [System.IO.File]::WriteAllText((Join-Path $dir $n), 'x') }
    $text = Get-HostText { $null = & $ReplaceExcel 受注 販売 $dir -Force }
    Assert-Match $text 'Excel・Word ではないため、置換していないファイル 3 件（CSV 1 件・PDF 1 件・PowerPoint 1 件）: '
    Assert-Match $text '取込\.csv'
    Assert-Match $text '説明\.pptx'
    Assert-NotMatch $text '写真'
}

function New-FileLinkSet {
    #     ファイルの名前を変えると直すところ（いろいろな書き方のリンク・ほかのブックへの参照・数式・Word のリンクとフィールド）のあるフォルダ
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir '受注一覧.xlsx') ([ordered]@{ '一覧' = @(@('受注番号'), @('1')) })
    New-SheetsBook (Join-Path $dir '参照.xlsx') ([ordered]@{ 'S' = @(@('b'), @('2')) })
    $book = Join-Path $dir '参照.xlsx'
    $full = (Join-Path $dir '受注一覧.xlsx').Replace('\', '/').TrimStart('/')
    $targets = @('受注一覧.xlsx', '%E5%8F%97%E6%B3%A8%E4%B8%80%E8%A6%A7.xlsx', "file:///$full", '受注説明.docx', 'https://example.com/a/%E5%8F%97%E6%B3%A8%E4%B8%80%E8%A6%A7.xlsx?web=1', '無い受注.xlsx', 'mailto:受注@example.com')
    $formulas = @('HYPERLINK("受注一覧.xlsx","x")', 'HYPERLINK("[受注一覧.xlsx]一覧!A1","x")', 'INDIRECT("''[受注一覧.xlsx]一覧''!A1")', '[1]一覧!A1', '"受注一覧.xlsx の文字"', 'HYPERLINK("受注一覧.xlsx#一覧!A1","受注一覧.xlsx")')
    $rows = -join @(for ($i = 0; $i -lt $formulas.Count; $i++) { '<row r="{0}"><c r="A{0}"><f>{1}</f><v>0</v></c></row>' -f ($i + 8), $formulas[$i] })
    $links = -join @(for ($i = 0; $i -lt $targets.Count; $i++) { '<hyperlink ref="C{0}" r:id="rId{1}"/>' -f ($i + 1), ($i + 50) })
    Edit-ZipText $book 'xl/worksheets/sheet1.xml' { param($x) ($x -replace '</sheetData>', ($rows + '</sheetData>')) -replace '</worksheet>', ('<hyperlinks xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + $links + '</hyperlinks></worksheet>') }
    Edit-ZipText $book 'xl/workbook.xml' { param($x) $x -replace '</sheets>', '</sheets><externalReferences><externalReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId91"/></externalReferences>' }
    Edit-ZipText $book 'xl/_rels/workbook.xml.rels' { param($x) $x -replace '</Relationships>', '<Relationship Id="rId91" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>' }
    $rel = '<Relationship Id="{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{1}" Target="{2}" TargetMode="External"/>'
    $rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{0}</Relationships>'
    Set-TestZipParts $book @{
        'xl/worksheets/_rels/sheet1.xml.rels' = ($rels -f (-join @(for ($i = 0; $i -lt $targets.Count; $i++) { $rel -f ('rId{0}' -f ($i + 50)), 'hyperlink', $targets[$i] })))
        'xl/externalLinks/externalLink1.xml' = '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"><sheetNames><sheetName val="一覧"/></sheetNames></externalBook></externalLink>'
        'xl/externalLinks/_rels/externalLink1.xml.rels' = ($rels -f (($rel -f 'rId1', 'externalLinkPath', '受注一覧.xlsx') + ($rel -f 'rId2', 'externalLinkPath', "file:///$full")))
    }
    $word = Join-Path $dir '受注説明.docx'
    New-WordDoc $word @('説明')
    $field = { param($Parts) '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' + (-join @($Parts | ForEach-Object { '<w:r><w:instrText xml:space="preserve">' + $_ + '</w:instrText></w:r>' })) + '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>x</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' }
    $body = (& $field @(' HYPERLINK "受注', '一覧.xlsx" \l "A1" ')) + (& $field @(' LINK Excel.Sheet.12 ".\\受注一覧.xlsx" "一覧!R1C1" ')) + '<w:p><w:fldSimple w:instr=" HYPERLINK &quot;受注一覧.xlsx&quot; "><w:r><w:t>y</w:t></w:r></w:fldSimple></w:p>'
    Edit-ZipText $word 'word/document.xml' { param($x) $x.Replace('</w:body>', $body + '</w:body>') }
    Set-TestZipParts $word @{ 'word/_rels/document.xml.rels' = ($rels -f ($rel -f 'rId7', 'hyperlink', '受注一覧.xlsx')) }
    return $dir
}

function Assert-FileLinks {
    #     New-FileLinkSet のリンクが、全部新しいファイルの名前になっている
    param([string] $Dir, [string] $Word)
    $book = Join-Path $Dir '参照.xlsx'
    $rels = Read-PartText $book 'xl/worksheets/_rels/sheet1.xml.rels'
    $targets = @([regex]::Matches($rels, 'Target="([^"]*)"') | ForEach-Object { $_.Groups[1].Value })
    $full = (Join-Path $Dir '販売一覧.xlsx').Replace('\', '/').TrimStart('/')
    Assert-Equal @('販売一覧.xlsx', '%E8%B2%A9%E5%A3%B2%E4%B8%80%E8%A6%A7.xlsx', "file:///$full", $Word, 'https://example.com/a/%E5%8F%97%E6%B3%A8%E4%B8%80%E8%A6%A7.xlsx?web=1', '無い受注.xlsx', 'mailto:受注@example.com') $targets '書き方はそのままで、ファイルの名前だけが変わる'
    Assert-Equal 2 ([regex]::Matches((Read-PartText $book 'xl/externalLinks/_rels/externalLink1.xml.rels'), '販売一覧\.xlsx').Count) 'ほかのブックへの参照（相対パスとフルパス）'
    $sheet = Read-PartText $book 'xl/worksheets/sheet1.xml'
    foreach ($f in 'HYPERLINK("販売一覧.xlsx","x")', 'HYPERLINK("[販売一覧.xlsx]一覧!A1","x")', "INDIRECT(""'[販売一覧.xlsx]一覧'!A1"")", '[1]一覧!A1', '"受注一覧.xlsx の文字"') { Assert-Match $sheet ('<f>' + [regex]::Escape($f) + '</f>') }
    Assert-Match $sheet '<f>HYPERLINK\("販売一覧\.xlsx#一覧!A1",'
    Assert-Match (Read-PartText $book 'xl/workbook.xml') 'fullCalcOnLoad="1"' '数式のリンクを直したら、開いたときに再計算する'
    Assert-WellFormed $book
}

Test-Case 'Replace-Excel: -IncludeFileName で、ファイルの名前を置換し、ほかのブックと Word からのリンク・参照・数式・フィールドも直す' {
    $dir = New-FileLinkSet
    $options = @{ Pattern = '受注'; Replacement = '販売'; SimpleMatch = $true; Path = $dir; IncludeWord = $true; IncludeFileName = $true; Force = $true }
    $out = Join-Path (New-TestDir) '結果.xlsx'
    $output = @(& $ReplaceExcel @options -OutXlsx $out 3>&1 6>$null)
    $warnings = @($output | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message })
    $r = @($output | Where-Object { $_ -isnot [System.Management.Automation.WarningRecord] })
    Assert-Equal @('参照.xlsx', '販売一覧.xlsx', '販売説明.docx' | Sort-Object) @(Get-ChildItem -LiteralPath $dir -Name | Sort-Object)
    Assert-FileLinks $dir '販売説明.docx'
    $word = Join-Path $dir '販売説明.docx'
    $doc = Read-PartText $word 'word/document.xml'
    Assert-Match $doc ' HYPERLINK "販売一覧\.xlsx" \\l "A1" ' '分かれているフィールドも直す'
    Assert-Match $doc ' LINK Excel\.Sheet\.12 "\.\\\\販売一覧\.xlsx" "一覧!R1C1" '
    Assert-Match $doc 'w:instr=" HYPERLINK &quot;販売一覧\.xlsx&quot; "'
    Assert-Match (Read-PartText $word 'word/_rels/document.xml.rels') 'Target="販売一覧\.xlsx"'
    Assert-WellFormed $word
    Assert-Equal @('ファイル名|受注一覧.xlsx → 販売一覧.xlsx', 'ファイル名|受注説明.docx → 販売説明.docx') @($r | Where-Object Kind -eq 'ファイル名' | ForEach-Object { '{0}|{1} → {2}' -f $_.Kind, $_.Before, $_.After } | Sort-Object)
    Assert-Equal @('S!A13', 'S!A8', 'S!C1') @($r | Where-Object { $_.File -eq '参照.xlsx' -and @('S!C1', 'S!A8', 'S!A13') -contains $_.Location } | ForEach-Object { $_.Location } | Sort-Object) '直したリンクの場所も一覧に出す'
    foreach ($x in $r) { Assert-True (Test-Path -LiteralPath $x.Path) ('結果の Path は新しい場所: {0}' -f $x.Path) }
    Assert-Match (Read-PartText $out 'xl/worksheets/_rels/sheet1.xml.rels') '%E8%B2%A9%E5%A3%B2%E4%B8%80%E8%A6%A7\.xlsx|販売一覧\.xlsx'
    Assert-Equal 2 $warnings.Count
    Assert-Match $warnings[0] '数式の中に " " で書いた文字は置換していません（1 か所）: S!A12（参照\.xlsx）' 'ファイルを指していない文字は、残っていることを知らせる（直したリンクは数えない）'
    Assert-Match $warnings[1] 'SharePoint などの URL のリンクは直していません。.*（1 件）: 受注一覧\.xlsx'
    Assert-Equal 0 (Invoke-Replace $options).Count '2 回目は何も変わらない'
}

Test-Case 'Replace-Excel: -IncludeFileName は、試しに実行では名前を変えず、変わる名前を先に知らせる。付けないときは、名前に残る文字を知らせる' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir '受注.xlsx') ([ordered]@{ 'S' = @(@('a'), @('1')) })
    [System.IO.File]::WriteAllText((Join-Path $dir '受注手順.pdf'), 'x')
    $text = Get-HostText { $script:r = @(& $ReplaceExcel -Pattern 受注 -Replacement 販売 -Path $dir -IncludeFileName -WhatIf 3>$null) }
    Assert-Match $text '次の 1 ファイルは、名前も変えます。SharePoint・Teams・メールなどに貼ったリンク'
    Assert-Match $text '受注\.xlsx → 販売\.xlsx'
    Assert-Equal @('ファイル名|置換予定') @($script:r | ForEach-Object { '{0}|{1}' -f $_.Kind, $_.Result })
    Assert-True (Test-Path -LiteralPath (Join-Path $dir '受注.xlsx'))
    $warnings = @(& $ReplaceExcel -Pattern 受注 -Replacement 販売 -Path $dir -Force 3>&1 6>$null)
    Assert-Equal 1 $warnings.Count
    Assert-Match "$($warnings[0])" 'ファイルの名前にも、置換する文字があります（2 件）: .*-IncludeFileName（画面では「ファイルの名前も置き換える」）'
    # 中身は変えずに名前だけを変えたファイルは、バイト単位で同じ
    $hash = (Get-FileHash -LiteralPath (Join-Path $dir '受注.xlsx')).Hash
    $warnings = @(& $ReplaceExcel -Pattern 受注 -Replacement 販売 -Path $dir -IncludeFileName -Force 3>&1 6>$null | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
    Assert-Equal $hash (Get-FileHash -LiteralPath (Join-Path $dir '販売.xlsx')).Hash
    Assert-Match "$($warnings[0])" '中の文字を置換していないファイルは、名前も変えていません（1 件）: 受注手順\.pdf'
}

Test-Case 'Replace-Excel: -IncludeFileName は、使えない名前・同じ名前になるもの・読み取り専用・壊れたファイル・フォルダの名前を変えずに知らせる' {
    $dir = New-TestDir
    New-Item -ItemType Directory -Path (Join-Path $dir '受注フォルダ') | Out-Null
    foreach ($n in 'A区分.xlsx', 'C種別.xlsx', 'B受注.xlsx', 'B販売.xlsx', '受注1.xlsx', '注文1.xlsx', '確定受注.xlsx', 'abc.xlsx') { New-SheetsBook (Join-Path $dir $n) ([ordered]@{ 'S' = @(@('a'), @('1')) }) }
    [System.IO.File]::WriteAllText((Join-Path $dir '壊れた受注.xlsx'), 'x')
    New-SheetsBook (Join-Path $dir '受注フォルダ/x.xlsx') ([ordered]@{ 'S' = @(@('a'), @('1')) })
    $list = Join-Path (New-TestDir) 'list.csv'
    [System.IO.File]::WriteAllText($list, "置換前,置換後`r`n区分,/`r`n種別,<|>`r`n受注,販売`r`n注文,販売`r`nabc,ABC`r`n", (New-Object System.Text.UTF8Encoding($true)))
    $readOnly = Get-Item -LiteralPath (Join-Path $dir '確定受注.xlsx')
    $readOnly.IsReadOnly = $true
    try { $warnings = @(& $ReplaceExcel -ListPath $list -Path $dir -IncludeFileName -Force 3>&1 6>$null | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message }) }
    finally { $readOnly.IsReadOnly = $false }
    $text = $warnings -join "`n"
    Assert-Match $text 'ファイルの名前を置換できません（7 件）'
    Assert-Match $text 'A区分\.xlsx（ファイル名に使えない文字'
    Assert-Match $text 'C種別\.xlsx（ファイル名に使えない文字'
    Assert-Match $text 'B受注\.xlsx（同じ名前のファイル「B販売\.xlsx」があるため）'
    Assert-Match $text '受注1\.xlsx（ほかのファイルと同じ「販売1\.xlsx」になるため）'
    Assert-Match $text '注文1\.xlsx（ほかのファイルと同じ'
    Assert-Match $text '確定受注\.xlsx（読み取り専用のため）'
    Assert-Match $text '壊れた受注\.xlsx（中を読めないため）'
    Assert-Match $text 'フォルダの名前は変えません（1 件）: 受注フォルダ'
    $names = @(Get-ChildItem -LiteralPath $dir -Name)
    foreach ($n in 'A区分.xlsx', 'B受注.xlsx', '受注1.xlsx', '注文1.xlsx', '確定受注.xlsx', '壊れた受注.xlsx', '受注フォルダ') { Assert-True ($names -ccontains $n) $n }
    Assert-True ($names -ccontains 'ABC.xlsx') '大文字と小文字だけの変更もできる'
}

Test-Case 'Replace-Excel: 開いていて名前を変えられなかったファイルは失敗にして知らせ、もう一度実行すると変わる。前に変えたファイルへの古いリンクも後から直す' {
    $dir = New-FileLinkSet
    $options = @{ Pattern = '受注'; Replacement = '販売'; SimpleMatch = $true; IncludeFileName = $true; IncludeWord = $true; Force = $true }
    $lock = [System.IO.File]::Open((Join-Path $dir '受注一覧.xlsx'), [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
    try { $output = @(& $ReplaceExcel @options -Path $dir 3>&1 6>$null) } finally { $lock.Dispose() }
    $warnings = @($output | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message }) -join "`n"
    Assert-Match $warnings 'ほかのファイルのリンクは新しいファイル名に直しましたが、次のファイルの名前は変えられませんでした。.*: 受注一覧\.xlsx'
    Assert-Equal @('失敗') @($output | Where-Object { $_.File -eq '受注一覧.xlsx' } | ForEach-Object { $_.Result } | Select-Object -Unique)
    Assert-True (Test-Path -LiteralPath (Join-Path $dir '受注一覧.xlsx'))
    $null = Invoke-Replace ($options + @{ Path = $dir })
    Assert-FileLinks $dir '販売説明.docx'
    Assert-True (Test-Path -LiteralPath (Join-Path $dir '販売一覧.xlsx'))

    # リンク先だけ先に名前を変えたとき
    $dir = New-FileLinkSet
    $null = Invoke-Replace ($options + @{ Path = @((Join-Path $dir '受注一覧.xlsx'), (Join-Path $dir '受注説明.docx')) })
    Assert-Match (Read-PartText (Join-Path $dir '参照.xlsx') 'xl/worksheets/_rels/sheet1.xml.rels') 'Target="受注一覧\.xlsx"'
    $null = Invoke-Replace ($options + @{ Path = (Join-Path $dir '参照.xlsx') })
    Assert-FileLinks $dir '販売説明.docx'
}

Test-Case 'Replace-Excel: Get-Help でヘルプが表示される' {
    $h = Get-Help $ReplaceExcel
    Assert-Match $h.Synopsis '置換'
    Assert-True (@($h.parameters.parameter | Where-Object { $_.name -notin @('WhatIf', 'Confirm') -and -not $_.description }).Count -eq 0) '説明のないパラメーター'
}

Test-Case 'Replace-Excel: Word の文書は置換していないことを、名前と一緒に知らせる（検索では見つかるので、直し漏れになる）' {
    $dir = New-TestDir
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'deliverable/bad.xlsx') -Destination (Join-Path $dir '設計書.xlsx')
    foreach ($n in '運用手順.docx', '下/マクロ付き.docm', '~$運用手順.docx') { New-WordDoc (Join-Path $dir $n) @('受注管理') }
    $tool = Join-Path $script:ToolsDir 'Replace-Excel.ps1'
    $warn = { param($p) @(& $tool 'どこにも無い文字' 'x' $p -WhatIf 6>$null 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { ConvertTo-Slash ([string]$_) } | Where-Object { $_ -match 'Word' }) }
    $said = @(& $warn $dir)
    Assert-Equal 1 $said.Count
    Assert-Match $said[0] '（2 件）: (運用手順\.docx、下/マクロ付き\.docm|下/マクロ付き\.docm、運用手順\.docx)。.*-IncludeWord'
    Assert-Match (@(& $warn (Join-Path $dir '運用手順.docx')) -join '') '（1 件）: 運用手順\.docx。' 'Word だけを指定したとき'
    Assert-Equal 0 @(& $warn (Join-Path $dir '設計書.xlsx')).Count '無ければ何も言わない'

    # 古い形式（.doc）は、-IncludeWord を付けても置換できない
    $old = New-TestDir
    [System.IO.File]::WriteAllBytes((Join-Path $old '古い.doc'), [byte[]](0xD0, 0xCF, 0x11, 0xE0))
    Assert-Match @(& $tool 'x' 'y' $old -IncludeWord -WhatIf 6>$null 3>&1 | ForEach-Object { [string]$_ })[0] '（\.doc）は扱えないため、置換していない文書が 1 件あります: 古い\.doc。「古い形式.*」（Convert-OldFormat\.ps1）で \.docx に'

    # 多いときは 10 件と残りの件数
    $many = New-TestDir
    foreach ($i in 1..12) { New-WordDoc (Join-Path $many ('手順{0:00}.docx' -f $i)) @('x') }
    Assert-Match (@(& $warn $many) -join '') '（12 件）: 手順01\.docx、.*手順10\.docx ほか 2 件。'
}

function New-ReplaceDocx {
    #     Word の置換のテスト用の文書。Body は w:body の中の XML（@P{文字} は段落、@R{文字} は文字の部分に置き換える）
    param([string] $Path, [string] $Body, $Parts = [ordered]@{})
    $x = {
        param($t)
        $t = [regex]::Replace($t, '@P\{([^}]*)\}', '<w:p>@R{$1}</w:p>')
        [regex]::Replace($t, '@R\{([^}]*)\}', '<w:r><w:t xml:space="preserve">$1</w:t></w:r>')
    }
    $ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"'
    $all = [ordered]@{ 'word/document.xml' = '<w:document ' + $ns + '><w:body>' + $Body + '</w:body></w:document>' }
    foreach ($k in $Parts.Keys) { $all[$k] = $Parts[$k].Replace('@NS', $ns) }
    $fs = [System.IO.File]::Create($Path)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($k in $all.Keys) {
            $sw = New-Object System.IO.StreamWriter($zip.CreateEntry($k).Open(), (New-Object System.Text.UTF8Encoding($false)))
            $sw.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + (& $x $all[$k])); $sw.Dispose()
        }
        $zip.Dispose()
    }
    finally { $fs.Dispose() }
}

function Invoke-WordReplace {
    #     Word も置換し、「場所|種類|置換前|置換後」の並びを返す
    param([string] $From, [string] $To, [string] $Path, [hashtable] $More = @{})
    @(& (Join-Path $script:ToolsDir 'Replace-Excel.ps1') $From $To $Path -IncludeWord -Force @More 6>$null 3>$null | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Before, $_.After })
}

$wordBox = '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:wsp><wps:txbx><w:txbxContent>@BOX</w:txbxContent></wps:txbx></wps:wsp></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>@BOX</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>'

Test-Case 'Replace-Excel: -IncludeWord で、Word の段落・表・テキストボックス・脚注・ヘッダー・コメントを、書式を変えずに置換する（場所は Search-Excel と同じ）' {
    $dir = New-TestDir
    $path = Join-Path $dir '基本設計書.docx'
    $body = '<w:p><w:commentRangeStart w:id="0"/>@R{受注}<w:r><w:rPr><w:b/></w:rPr><w:t>管理システム</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>' +
        '<w:p>@R{残す }<w:del w:id="5" w:author="山田"><w:r><w:delText>受注管理（旧）</w:delText></w:r></w:del><w:ins w:id="6" w:author="山田">@R{受注管理（新）}</w:ins></w:p>' +
        '<w:tbl><w:tr><w:tc>@P{名称}</w:tc><w:tc>@P{受注管理}@P{（受注管理の略称）}</w:tc></w:tr></w:tbl>' +
        '<w:p>@R{図}' + $wordBox.Replace('@BOX', '@P{受注}@P{管理の画面}') + '</w:p>@P{変わらない}'
    $note = '<w:footnotes @NS><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1">@P{受注管理の注}</w:footnote></w:footnotes>'
    New-ReplaceDocx $path $body ([ordered]@{ 'word/header1.xml' = '<w:hdr @NS>@P{受注管理 設計書}</w:hdr>'; 'word/footnotes.xml' = $note; 'word/comments.xml' = '<w:comments @NS><w:comment w:id="0" w:author="佐藤">@P{受注管理の名前を確認}</w:comment></w:comments>'; 'word/styles.xml' = '<w:styles @NS/>' })
    $before = Read-PartText $path 'word/styles.xml'
    $kept = Join-Path $dir '控え'

    # -WhatIf では書き換えない
    $hash = (Get-FileHash -LiteralPath $path).Hash
    $plan = @(& (Join-Path $script:ToolsDir 'Replace-Excel.ps1') '受注管理' '販売管理' $path -IncludeWord -WhatIf 6>$null)
    Assert-Equal 8 $plan.Count
    Assert-Equal '置換予定' $plan[0].Result
    Assert-Equal $hash (Get-FileHash -LiteralPath $path).Hash '試しに実行'

    $found = @(& (Join-Path $script:ToolsDir 'Search-Excel.ps1') '受注管理' $path -IncludeWord 6>$null | ForEach-Object { $_.Location } | Sort-Object -Unique)
    $done = Invoke-WordReplace '受注管理' '販売管理' $path @{ BackupDir = $kept }
    Assert-Equal @(
        '本文!段落 1|段落|受注管理システム|販売管理システム',
        '本文!段落 2|段落|残す 受注管理（新）|残す 販売管理（新）',
        '本文!表 1 の 1 行目|表|受注管理|販売管理',
        '本文!表 1 の 1 行目|表|（受注管理の略称）|（販売管理の略称）',
        '本文!テキストボックス 1|図形|受注↵管理の画面|販売↵管理の画面',
        '脚注!段落 1|段落|受注管理の注|販売管理の注',
        'ヘッダー!段落 1|ヘッダー・フッター|受注管理 設計書|販売管理 設計書',
        '本文!段落 1|コメント|受注管理の名前を確認|販売管理の名前を確認') $done
    Assert-Equal $found @($done | ForEach-Object { $_.Split('|')[0] } | Sort-Object -Unique) '検索で見つかる場所と同じ'
    Assert-Equal 0 @(& (Join-Path $script:ToolsDir 'Search-Excel.ps1') '受注' $path -IncludeWord 6>$null).Count '残りなし'

    Assert-WellFormed $path
    $xml = Read-PartText $path 'word/document.xml'
    Assert-Match $xml '<w:t xml:space="preserve">販売管理</w:t></w:r><w:r><w:rPr><w:b ?/></w:rPr><w:t[^>]*>システム</w:t>' '太字は「システム」に残る'
    Assert-Match $xml '<w:delText>受注管理（旧）</w:delText>' '削除した変更履歴は変えない'
    Assert-Equal 2 ([regex]::Matches($xml, '販売</w:t></w:r></w:p><w:p><w:r><w:t[^>]*>管理の画面').Count) 'テキストボックスは互換用の写しも同じにする'
    Assert-Equal $before (Read-PartText $path 'word/styles.xml') 'ほかのパーツはそのまま'

    # 元に戻せる
    $null = & (Join-Path $script:ToolsDir 'Restore-ExcelBackup.ps1') $kept -Force 6>$null
    Assert-Equal $hash (Get-FileHash -LiteralPath $path).Hash '元に戻す'
}

Test-Case 'Replace-Excel: Word のタブ・改行・ルビ・空になった行も、文書を壊さずに置換する' {
    $dir = New-TestDir
    $path = Join-Path $dir 'a.docx'
    $ruby = '<w:r><w:ruby><w:rubyPr/><w:rt>@R{じゅちゅう}</w:rt><w:rubyBase>@R{受注}</w:rubyBase></w:ruby></w:r>'
    New-ReplaceDocx $path ('<w:p>@R{項目}<w:r><w:tab/></w:r>@R{名前}<w:r><w:br/></w:r>@R{次の行}</w:p><w:p>' + $ruby + '@R{の説明}</w:p><w:p>' + $ruby + '@R{と出荷}</w:p>')
    Assert-Equal @("本文!段落 1|段落|項目`t名前↵次の行|項目 名前`t次の行") (Invoke-WordReplace '項目\t名前\n' "項目 名前`t" $path)
    Assert-Match (Read-PartText $path 'word/document.xml') '<w:p><w:r><w:t[^>]*>項目 名前</w:t><w:tab ?/></w:r>' 'タブは文字でなく w:tab にする'
    Assert-Equal @('本文!段落 2|段落|受注の説明|販売の説明') (Invoke-WordReplace '受注の' '販売の' $path)
    $xml = Read-PartText $path 'word/document.xml'
    Assert-Equal 1 ([regex]::Matches($xml, '<w:ruby>').Count) '変えた文字のルビだけを外す'
    Assert-Match $xml '<w:p><w:r><w:t[^>]*>販売の</w:t></w:r><w:r><w:t[^>]*>説明</w:t>'
    Assert-Equal @("本文!段落 3|段落|受注と出荷|受注↵と出荷") (Invoke-WordReplace 'と出荷' "`nと出荷" $path) '改行も入れられる'
    Assert-Match (Read-PartText $path 'word/document.xml') '<w:br ?/><w:t[^>]*>と出荷</w:t>'
    Assert-WellFormed $path

    # テキストボックスで文字が無くなった段落は消す。セルの最後の段落と、ブックマークのある段落は残す
    $box = Join-Path $dir 'b.docx'
    New-ReplaceDocx $box ('<w:p>' + $wordBox.Replace('@BOX', '@P{受注}@P{管理}@P{の画面}') + '</w:p><w:p>' + $wordBox.Replace('@BOX', '<w:tbl><w:tr><w:tc>@P{受注}</w:tc><w:tc>@P{管理}</w:tc></w:tr></w:tbl><w:p><w:bookmarkStart w:id="1" w:name="x"/>@R{受注}<w:bookmarkEnd w:id="1"/></w:p>@P{管理}') + '</w:p>')
    $null = Invoke-WordReplace '受注管理' '' $box
    Assert-WellFormed $box
    $xml = Read-PartText $box 'word/document.xml'
    Assert-Equal 2 ([regex]::Matches($xml, '<w:txbxContent><w:p><w:r><w:t[^>]*>の画面</w:t></w:r></w:p></w:txbxContent>').Count) '空の段落は消す'
    Assert-Equal 4 ([regex]::Matches($xml, '<w:tc><w:p>').Count) 'セルには段落が残る'
    Assert-Equal 2 ([regex]::Matches($xml, '<w:bookmarkStart').Count)
}

Test-Case 'Replace-Excel: Word の表紙のタイトルなど、文書のプロパティを表示している文字は、プロパティも一緒に 1 回だけ置換する（元の文字に戻らないように）' {
    $path = Join-Path (New-TestDir) '基本設計書.docx'
    $sdt = '<w:sdt><w:sdtPr><w:dataBinding w:prefixMappings="@MAP" w:xpath="@XPATH" w:storeItemID="@ID"/></w:sdtPr><w:sdtContent>@P{@TEXT}</w:sdtContent></w:sdt>'
    $title = $sdt.Replace('@MAP', "xmlns:ns0='http://purl.org/dc/elements/1.1/' xmlns:ns1='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' ").Replace('@XPATH', '/ns1:coreProperties[1]/ns0:title[1]').Replace('@ID', '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}').Replace('@TEXT', '設計書 第1版')
    $custom = $sdt.Replace('@MAP', "xmlns:q='urn:cover'").Replace('@XPATH', '/q:cover/q:version').Replace('@ID', '{11111111-2222-3333-4444-555555555555}').Replace('@TEXT', '第1版')
    $field = { param($code, $text) '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ' + $code + ' </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>@R{' + $text + '}<w:r><w:fldChar w:fldCharType="end"/></w:r>' }
    $body = $title + $custom + '<w:p>' + (& $field 'TITLE  \* MERGEFORMAT' '設計書 第1版') + (& $field 'DOCPROPERTY "版" \* MERGEFORMAT' '第1版') + (& $field 'FILENAME' '第1版.docx') + (& $field 'PAGE' '第1版') + '</w:p>'
    New-ReplaceDocx $path $body ([ordered]@{
            'docProps/core.xml' = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>設計書 第1版</dc:title><dc:subject>第1版の件名</dc:subject></cp:coreProperties>'
            'docProps/custom.xml' = '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property pid="2" name="版"><vt:lpwstr>第1版</vt:lpwstr></property><property pid="3" name="別"><vt:lpwstr>第1版</vt:lpwstr></property></Properties>'
            'customXml/item1.xml' = '<cover xmlns="urn:cover"><version>第1版</version></cover>'
            'customXml/itemProps1.xml' = '<ds:datastoreItem ds:itemID="{11111111-2222-3333-4444-555555555555}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>'
        })
    $all = @(& (Join-Path $script:ToolsDir 'Replace-Excel.ps1') '第(\d)版' '第1$1版' $path -IncludeWord -Force 6>$null 3>&1)
    $warned = @($all | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
    Assert-Equal 1 $warned.Count
    Assert-Match ([string]$warned[0]) 'フィールド FILENAME）' '元の文字に戻るもの（ページ番号などは知らせない）'
    Assert-Equal @('文書のプロパティ!タイトル|設計書 第11版', '文書のプロパティ!版|第11版') @($all | Where-Object { $_.Kind -eq 'プロパティ' } | ForEach-Object { '{0}|{1}' -f $_.Location, $_.After })
    Assert-Match (Read-PartText $path 'docProps/core.xml') '<dc:title>設計書 第11版</dc:title><dc:subject>第1版の件名</dc:subject>' '表示していないプロパティは変えない。2 か所に表示していても 1 回だけ'
    Assert-Match (Read-PartText $path 'docProps/custom.xml') 'name="版"><vt:lpwstr>第11版</vt:lpwstr>.*name="別"><vt:lpwstr>第1版<'
    Assert-Match (Read-PartText $path 'customXml/item1.xml') '<version>第11版</version>'
}

Test-Case 'Replace-Excel: Word の対象は -Target と部分の名前で絞り込める。読めない文書は書き換えずに知らせる' {
    $dir = New-TestDir
    $path = Join-Path $dir 'a.docx'
    $make = { New-ReplaceDocx $path ('@P{受注}<w:p>' + $wordBox.Replace('@BOX', '@P{受注}') + '</w:p>') ([ordered]@{ 'word/footer1.xml' = '<w:ftr @NS>@P{受注}</w:ftr>' }) }
    $where = { param($more) @(Invoke-WordReplace '受注' '販売' $path $more | ForEach-Object { $_.Split('|')[0] }) }
    & $make; Assert-Equal @('本文!段落 1') (& $where @{ Target = 'Value' })
    & $make; Assert-Equal @('本文!テキストボックス 1') (& $where @{ Target = 'Shape' })
    & $make; Assert-Equal @('フッター!段落 1') (& $where @{ Target = 'HeaderFooter' })
    & $make; Assert-Equal @('フッター!段落 1') (& $where @{ SheetNamePattern = 'フッター' })
    & $make; Assert-Equal @('本文!段落 1', '本文!テキストボックス 1') (& $where @{ SheetNameExclude = 'フッター' })

    # Strict Open XML 形式は、1 つも見つからないように見えてしまうので、失敗として知らせる（検索も）
    & $make
    Edit-ZipText $path 'word/document.xml' { param($t) $t.Replace('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main') }
    $r = @(& (Join-Path $script:ToolsDir 'Replace-Excel.ps1') '受注' '販売' $path -IncludeWord -Force 6>$null 3>$null)
    Assert-Equal '失敗' $r[0].Result
    Assert-Match $r[0].Detail 'Strict Open XML 形式'
    Assert-Match (@(& (Join-Path $script:ToolsDir 'Search-Excel.ps1') '受注' $path -IncludeWord 6>$null 3>&1) -join '') 'Strict Open XML 形式'

    # パスワード付きの文書
    [System.IO.File]::WriteAllBytes($path, [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1))
    Assert-Equal 'スキップ' @(& (Join-Path $script:ToolsDir 'Replace-Excel.ps1') '受注' '販売' $path -IncludeWord -Force 6>$null 3>$null)[0].Result
}

Test-Case 'Replace-Excel: Word の文書の中のグラフ（表示している系列名・項目名も）・SmartArt の文字も置換し、元の表に残ることを知らせる' {
    $dir = New-TestDir
    $path = Join-Path $dir '基本設計書.docx'
    New-ChartWordDoc $path
    $csv = Join-Path $dir 'list.csv'
    [System.IO.File]::WriteAllText($csv, "置換前,置換後`n売上の,販売の`n金額（千円）,金額（百万円）`n見込み,予測`n受付,受領`n審査（2 日以内）,審査（3 日以内）`n利益,損益`n東京支店,東京本店`n実績,実際`n777,888`n", (New-Object System.Text.UTF8Encoding($true)))
    $all = @(& $ReplaceExcel -ListPath $csv -Path $path -IncludeWord -Force 6>$null 3>&1)
    $warned = @($all | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
    Assert-Equal 1 $warned.Count
    Assert-Match ([string]$warned[0]) '系列名・項目名（グラフ 1、グラフ 2）も置換しますが、グラフの元の表は変えません'
    Assert-Equal @(
        '本文!段落 1|段落|売上の説明 → 販売の説明',
        '本文!グラフ 1|図形|東京支店 → 東京本店', '本文!グラフ 1|図形|実績 → 実際', '本文!グラフ 1|図形|売上の推移 → 販売の推移', '本文!グラフ 1|図形|金額↵（千円） → 金額↵（百万円）', '本文!グラフ 1|図形|4月は見込み → 4月は予測',
        '本文!SmartArt 1|図形|受付 → 受領', '本文!SmartArt 1|図形|審査↵（2 日以内） → 審査↵（3 日以内）',
        '本文!グラフ 2|図形|実績 → 実際', '本文!グラフ 2|図形|利益の増減 → 損益の増減') @($all | Where-Object { $_.Location } | ForEach-Object { '{0}|{1}|{2} → {3}' -f $_.Location, $_.Kind, $_.Before, $_.After })
    Assert-WellFormed $path
    $texts = @(& (Join-Path $script:ToolsDir 'Search-Excel.ps1') '.' $path -IncludeWord -Target Shape 6>$null | ForEach-Object { $_.Text })
    Assert-Equal @('販売の推移↵目標↵東京本店↵実際↵月↵金額↵（百万円）↵4月は予測', '受領↵審査↵（3 日以内）↵承認', '損益の増減↵実際') $texts
    $chart = Read-PartText $path 'word/charts/chart1.xml'
    Assert-Equal 2 ([regex]::Matches($chart, '東京本店').Count) '系列ごとの写しも全部変える'
    Assert-Match $chart '<c:v>777</c:v>' '数値は変えない'
    Assert-Match (Read-PartText $path 'word/diagrams/drawing1.xml') '受領.*3 日以内' '表示用の写し'

    # 元の表に関係のない文字だけなら知らせない。-Target で外せる
    Assert-Equal 0 @(& $ReplaceExcel '目標' '計画' $path -IncludeWord -Force 6>$null 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] }).Count
    Assert-Equal 0 @(& $ReplaceExcel '計画' '目標' $path -IncludeWord -Force -Target Value 6>$null).Count
}

function Set-PlaceMark {
    #     置換する箇所の一覧（-OutXlsx）の「置換する」の列を書き換える。Rows: 「場所|種類|置換前」（$null なら全部の行）
    param([string] $List, [string[]] $Rows, [string] $Mark = '×')
    $placeRows = (Read-XlsxSheet $List).Rows
    Edit-ZipText $List 'xl/worksheets/sheet1.xml' {
        param($sheetXml)
        foreach ($no in $placeRows.Keys) {
            $v = $placeRows[$no]
            if ($no -eq 1 -or -not $v['A']) { continue }
            if ($null -ne $Rows -and $Rows -notcontains ('{0}|{1}|{2}' -f $v['C'], $v['D'], $v['F'])) { continue }
            $sheetXml = [regex]::Replace($sheetXml, ('(<c r="A{0}"[^>]*><is><t[^>]*>)[^<]*' -f $no), ('${1}' + $Mark))
        }
        $sheetXml
    }
}

function Get-PartNames {
    param([string] $Path)
    $fs = [System.IO.File]::OpenRead($Path)
    try { return @((New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)).Entries | ForEach-Object { $_.FullName }) } finally { $fs.Dispose() }
}

function New-PlaceList {
    #     試しに実行して、置換する箇所の一覧を作る。Keep: × にする行（Set-PlaceMark の Rows）
    param([hashtable] $Options, [string[]] $Keep)
    $list = Join-Path (New-TestDir) '置換する箇所.xlsx'
    $null = Invoke-Replace ($Options + @{ WhatIf = $true; OutXlsx = $list })
    if ($Keep) { Set-PlaceMark $list $Keep }
    return $list
}

Test-Case 'Replace-Excel: -Selection は、一覧で ○ の箇所だけを置換する（全部 ○ なら付けないときと同じ、全部 × なら書き換えない、× だけが残る）' {
    $dir = New-TestDir
    $formula = Join-Path (Copy-Fixture 'formula') '明細.xlsx'
    $replace = Copy-Fixture 'replace'
    New-ChartSearchBook (Join-Path $dir 'グラフ.xlsx')
    $body = '@P{受注管理の画面}<w:tbl><w:tr><w:tc>@P{受注管理}</w:tc></w:tr></w:tbl><w:p>' + $wordBox.Replace('@BOX', '@P{受注}@P{管理の画面}') + '</w:p>@P{受注管理の一覧}<w:p>' + $wordBox.Replace('@BOX', '@P{受注}') + '</w:p>'
    New-ReplaceDocx (Join-Path $dir '説明.docx') $body ([ordered]@{ 'word/header1.xml' = '<w:hdr @NS>@P{受注管理 設計書}</w:hdr>'; 'word/comments.xml' = '<w:comments @NS><w:comment w:id="0" w:author="佐藤">@P{受注の名前}</w:comment></w:comments>' })
    $files = @($formula, (Join-Path $replace 'shared.xlsx'), (Join-Path $replace 'table.xlsx'), (Join-Path $dir 'グラフ.xlsx'), (Join-Path $dir '説明.docx'))
    $total = 0
    foreach ($source in $files) {
        $name = Split-Path $source -Leaf
        $work = New-TestDir
        $file = Join-Path $work $name
        $options = @{ Pattern = '[ぁ-んァ-ヶ一-龥]{2,}'; Replacement = '□'; Path = $file; IncludeWord = $true; Target = @('Value', 'Formula', 'Comment', 'Shape', 'HeaderFooter', 'Validation') }
        Copy-Item -LiteralPath $source -Destination $file
        $list = New-PlaceList $options
        $places = @((Read-XlsxSheet $list).Rows.GetEnumerator() | Where-Object { $_.Key -gt 1 } | Sort-Object Key | ForEach-Object { '{0}|{1}|{2}' -f $_.Value['C'], $_.Value['D'], $_.Value['F'] })
        $total += $places.Count
        Assert-True ($places.Count -ge 2) "$name の箇所の数"

        # 全部 ○
        $plain = Join-Path (New-TestDir) $name
        Copy-Item -LiteralPath $source -Destination $plain
        $null = Invoke-Replace (@{} + $options + @{ Force = $true; Selection = $list })
        $options.Path = $plain
        $null = Invoke-Replace ($options + @{ Force = $true })
        $options.Path = $file
        foreach ($part in (Get-PartNames $plain)) { Assert-Equal (Read-PartText $plain $part) (Read-PartText $file $part) "$name の $part は、-Selection を付けないときと同じ" }

        # 全部 ×
        Copy-Item -LiteralPath $source -Destination $file -Force
        $hash = (Get-FileHash -LiteralPath $file).Hash
        Set-PlaceMark $list
        $r = Invoke-Replace ($options + @{ Force = $true; Selection = $list })
        Assert-Equal @('そのまま') @($r | ForEach-Object { $_.Result } | Sort-Object -Unique) $name
        Assert-Equal $places.Count $r.Count $name
        Assert-Equal $hash (Get-FileHash -LiteralPath $file).Hash "$name は書き換えない"

        # 1 つおきに ×（置換した後にもう一度調べると、× の箇所だけが見つかる）
        Set-PlaceMark $list $null '○'
        $keep = @(for ($i = 0; $i -lt $places.Count; $i += 2) { $places[$i] })
        Set-PlaceMark $list $keep
        $r = Invoke-Replace ($options + @{ Force = $true; Selection = $list })
        Assert-Equal @() @($r | Where-Object { @('置換', 'そのまま') -notcontains $_.Result }) $name
        $rest = @($places | Where-Object { $keep -contains $_ } | Sort-Object)
        $r = Invoke-Replace ($options + @{ WhatIf = $true })
        Assert-Equal $rest @($r | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Before } | Sort-Object) "$name に残った箇所"
        Assert-WellFormed $file
    }
    Assert-True ($total -ge 40) "箇所の数: $total"
}

Test-Case 'Replace-Excel: -Selection で、シート名・ファイル名を × にすると、参照とリンクも変えない。リンクの行は「自動」で選べない' {
    $dir = New-FileLinkSet
    New-SheetsBook (Join-Path $dir '受注明細.xlsx') ([ordered]@{ '受注 明細' = @(@('受注番号'), @('1')); '受注 概要' = @(@('a'), @('2')) })
    Edit-ZipText (Join-Path $dir '受注明細.xlsx') 'xl/worksheets/sheet2.xml' { param($t) $t.Replace('</sheetData>', '<row r="9"><c r="A9"><f>''受注 明細''!A1&amp;''受注 概要''!A1&amp;"受注"</f><v>x</v></c></row></sheetData>') }
    $options = @{ Pattern = '受注'; Replacement = '販売'; SimpleMatch = $true; Path = $dir; IncludeWord = $true; IncludeName = $true; IncludeFileName = $true; Target = @('Value', 'Formula') }
    $list = New-PlaceList $options @('|ファイル名|受注一覧.xlsx', '受注 概要|シート名|受注 概要')
    $rows = (Read-XlsxSheet $list).Rows
    Assert-Equal @('自動') @($rows.Values | Where-Object { $_['D'] -eq 'リンク' } | ForEach-Object { $_['A'] } | Sort-Object -Unique)
    Assert-Match (Read-PartText $list 'xl/worksheets/sheet1.xml') '<dataValidation type="list"[^>]* sqref="A2:A\d+"><formula1>"○,×"</formula1></dataValidation></dataValidations><hyperlinks>'
    $link = @($rows.Values | Where-Object { $_['D'] -eq 'リンク' })[0]
    Set-PlaceMark $list @('{0}|{1}|{2}' -f $link['C'], $link['D'], $link['F'])

    $output = @(& $ReplaceExcel @options -Force -Selection $list 3>&1 6>$null)
    $warnings = @($output | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message })
    Assert-Match ($warnings -join "`n") '種類が「リンク」「プロパティ」の行は、ファイル名やシート名などに合わせて直すので、× にしても直します: \d+ 行目'
    Assert-Equal @() @($warnings | Where-Object { $_ -match '一覧' -and $_ -notmatch '種類が「リンク」' }) '一覧と合わないものは無い'
    Assert-Equal @('参照.xlsx', '受注一覧.xlsx', '販売説明.docx', '販売明細.xlsx' | Sort-Object) @(Get-ChildItem -LiteralPath $dir -Name | Sort-Object)
    Assert-Match (Read-PartText (Join-Path $dir '販売説明.docx') 'word/_rels/document.xml.rels') 'Target="受注一覧\.xlsx"' '名前を変えないファイルへのリンクはそのまま'
    $book = Join-Path $dir '販売明細.xlsx'
    Assert-Match (Read-PartText $book 'xl/workbook.xml') 'name="販売 明細".*name="受注 概要"'
    Assert-Match (Read-PartText $book 'xl/worksheets/sheet2.xml') '<f>(''|&apos;)販売 明細(''|&apos;)!A1&amp;(''|&apos;)受注 概要(''|&apos;)!A1&amp;"販売"</f>' '数式の文字は置換し、× のシートの名前は変えない'
    Assert-Equal @('受注 概要|そのまま', '受注一覧.xlsx|そのまま') @($output | Where-Object { $_.Result -eq 'そのまま' } | ForEach-Object { '{0}|{1}' -f $_.Before, $_.Result } | Sort-Object)
}

Test-Case 'Replace-Excel: -Selection は、一覧に ○ の箇所があるファイルだけを開く（× だけのファイルは、一覧の内容で「そのまま」と出す）' {
    $dir = New-TestDir
    foreach ($name in 'a', 'b', 'c') { New-SheetsBook (Join-Path $dir "$name.xlsx") ([ordered]@{ 'S' = @(@("受注$name"), @('受注の画面'), @('受注の画面')) }) }
    New-WordDoc (Join-Path $dir 'd.docx') @('受注の説明')
    $options = @{ Pattern = '受注'; Replacement = '販売'; SimpleMatch = $true; Path = $dir; IncludeWord = $true }
    $list = New-PlaceList $options
    $before = @((Read-XlsxSheet $list).Rows.GetEnumerator() | Where-Object { $_.Key -gt 1 } | Sort-Object Key | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Value['B'], $_.Value['C'], $_.Value['F'], $_.Value['G'] })
    Assert-Equal 10 $before.Count
    # a の A2 だけを ○ にする。ほかのファイルは、開くと「失敗」になるようにしておく
    Edit-ZipText $list 'xl/worksheets/sheet1.xml' { param($t) $t -replace '(<c r="A(?!3")\d+"[^>]*><is><t[^>]*>)○', '${1}×' }
    foreach ($name in 'b.xlsx', 'c.xlsx', 'd.docx') { [System.IO.File]::WriteAllText((Join-Path $dir $name), 'PK 壊れたファイル') }
    $text = Get-HostText { $script:openedOnly = @(& $ReplaceExcel @options -Force -Selection $list 3>$null) }
    Assert-Match $text '一覧に ○ の箇所が無いファイルは、開いていません（3 件）'
    Assert-Equal $before @($script:openedOnly | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.File, $_.Location, $_.Before, $_.After }) '一覧の順に、全部の行を出す'
    Assert-Equal @('a.xlsx S!A2') @($script:openedOnly | Where-Object { $_.Result -eq '置換' } | ForEach-Object { $_.File + ' ' + $_.Location })
    Assert-Equal @('一覧で ○ にしていない箇所です') @($script:openedOnly | Where-Object { $_.Result -eq 'そのまま' } | ForEach-Object { $_.Detail } | Sort-Object -Unique)
    Assert-Equal 'S' $script:openedOnly[-2].Sheet
    Assert-Equal 'A3' $script:openedOnly[-2].Cell
    Assert-Equal @('S!A1=受注a', 'S!A2=販売の画面', 'S!A3=受注の画面') (Get-Texts (Join-Path $dir 'a.xlsx'))

    # 全部 × なら、どのファイルも開かない（見つからないという知らせも出さない）
    Set-PlaceMark $list
    $w = $null
    $r = @(& $ReplaceExcel @options -Force -Selection $list -WarningVariable w -WarningAction SilentlyContinue 6>$null)
    Assert-Equal 10 @($r | Where-Object { $_.Result -eq 'そのまま' }).Count
    Assert-Equal @() @($w | ForEach-Object { $_.Message })
}

Test-Case 'Replace-Excel: -Selection で、名前だけを ○ にしても、ほかのファイルを開いてリンクを直す' {
    $dir = New-FileLinkSet
    $options = @{ Pattern = '受注一覧'; Replacement = '販売一覧'; SimpleMatch = $true; Path = $dir; IncludeWord = $true; IncludeFileName = $true }
    $list = New-PlaceList $options
    Set-PlaceMark $list
    Set-PlaceMark $list @('|ファイル名|受注一覧.xlsx') '○'
    $r = Invoke-Replace ($options + @{ Force = $true; Selection = $list })
    Assert-True (Test-Path -LiteralPath (Join-Path $dir '販売一覧.xlsx')) '名前が変わる'
    Assert-Match (Read-PartText (Join-Path $dir '参照.xlsx') 'xl/worksheets/_rels/sheet1.xml.rels') 'Target="販売一覧\.xlsx"'
    Assert-Match (Read-PartText (Join-Path $dir '受注説明.docx') 'word/_rels/document.xml.rels') 'Target="販売一覧\.xlsx"'
    Assert-Equal @() @($r | Where-Object { @('置換', 'そのまま') -notcontains $_.Result })
}

Test-Case 'Replace-Excel: Excel で保存し直した一覧（共有文字列・ふりがな・書式の分かれた文字・数のセル）も、-Selection・-SearchResult で同じように読める' {
    # 一覧の文字を、Excel と同じように共有文字列にする。More: 1 行目の後に足すセル
    $save = {
        param([string] $List, [string] $More)
        $strings = New-Object System.Collections.Generic.List[string]
        Edit-ZipText $List 'xl/worksheets/sheet1.xml' {
            param($t)
            $t = [regex]::Replace($t, ' t="inlineStr"><is>(.*?)</is></c>', {
                    param($m)
                    $text = $m.Groups[1].Value
                    if (-not $text.Contains('<r>')) { $text += '<rPh sb="0" eb="1"><t>フリガナ</t></rPh><phoneticPr fontId="1"/>' }
                    $strings.Add($text)
                    ' t="s"><v>{0}</v></c>' -f ($strings.Count - 1)
                })
            $t.Replace('<row r="2"', '<row r="2" customFormat="0"') -replace '(<row r="2".*?)(</row>)', ('${1}' + $More + '${2}')
        }
        Set-TestZipParts $List @{ 'xl/sharedStrings.xml' = '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + (-join @($strings | ForEach-Object { '<si>' + $_ + '</si>' })) + '</sst>' }
        Edit-ZipText $List 'xl/_rels/workbook.xml.rels' { param($t) $t -replace '</Relationships>', '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>' }
        Edit-ZipText $List '[Content_Types].xml' { param($t) $t -replace '</Types>', '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>' }
    }
    $cells = [ordered]@{ 'S' = @(@("受注`nの一覧"), @('発注と受注の差'), @('受注 <A> & "B"')) }
    foreach ($more in '', '<c r="Z2"><v>12.5</v></c>') {
        $dir = New-TestDir
        $file = Join-Path $dir 'a.xlsx'
        New-SheetsBook $file $cells
        $options = @{ Pattern = '受注'; Replacement = '販売'; SimpleMatch = $true; Path = $dir }
        $list = New-PlaceList $options @('S!A2|値|発注と受注の差')
        & $save $list $more
        $w = $null
        $r = @(& $ReplaceExcel @options -Force -Selection $list -WarningVariable w -WarningAction SilentlyContinue 6>$null)
        Assert-Equal @() @($w | ForEach-Object { $_.Message })
        Assert-Equal @('置換', 'そのまま', '置換') @($r | ForEach-Object { $_.Result })
        Assert-Equal @('S!A1=販売↵の一覧', 'S!A2=発注と受注の差', 'S!A3=販売 <A> & "B"') (Get-Texts $file)

        $list = Join-Path (New-TestDir) '検索結果.xlsx'
        $null = & $SearchExcel '発注' -Path $dir -OutXlsx $list 6>$null 3>$null
        Edit-ZipText $list 'xl/worksheets/sheet1.xml' { param($t) $t -replace '<c r="G2" s="5"\s*/>', '<c r="G2" s="5" t="inlineStr"><is><t>発注と販売の差</t></is></c>' }
        & $save $list $more
        $r = Invoke-Replace @{ SearchResult = $list; Force = $true }
        Assert-Equal @('置換') @($r | ForEach-Object { $_.Result })
        Assert-Equal @('S!A1=販売↵の一覧', 'S!A2=発注と販売の差', 'S!A3=販売 <A> & "B"') (Get-Texts $file)
    }
}

Test-Case 'Replace-Excel: -Selection は、一覧に無い箇所・置換後の文字が違う箇所を置換せずに知らせ、見つからない ○ も知らせる' {
    $dir = New-TestDir
    $file = Join-Path $dir 'a.xlsx'
    $cells = [ordered]@{ 'S' = @(@('項目'), @('受注の画面'), @('発注と受注の差'), @('Aの受注')) }
    New-SheetsBook $file $cells
    $options = @{ Pattern = '受注'; Replacement = '販売'; SimpleMatch = $true; Path = $dir }
    $list = New-PlaceList $options @('S!A3|値|発注と受注の差')
    $run = {
        param($more)
        $all = @{} + $options
        foreach ($k in $more.Keys) { $all[$k] = $more[$k] }
        $script:placeOutput = @(& $ReplaceExcel @all -Selection $list 3>&1 6>$null)
        @($script:placeOutput | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message }) -join "`n"
    }

    # 指定が一覧と違う
    $hash = (Get-FileHash -LiteralPath $file).Hash
    Assert-Match (& $run @{ Replacement = '営業'; Force = $true }) '置換後の文字が一覧と違うので、置換しません（2 か所）: a\.xlsx S!A2、a\.xlsx S!A4'
    Assert-Match (& $run @{ Pattern = '項目'; Force = $true }) '一覧の箇所が、1 つも見つかりません'
    Assert-Equal $hash (Get-FileHash -LiteralPath $file).Hash

    # 一覧を作った後に、A2 を直し、A5 を足した
    $cells['S'] = @(@('項目'), @('受注の新しい画面'), @('発注と受注の差'), @('Aの受注'), @('受注の追加'))
    Remove-Item -LiteralPath $file
    New-SheetsBook $file $cells
    $text = & $run @{ Force = $true }
    Assert-Match $text '一覧に無い箇所なので、置換しません（2 か所）: a\.xlsx S!A2、a\.xlsx S!A5'
    Assert-Match $text '一覧で ○ の箇所のうち、見つからないものがあります（1 か所）。.*: a\.xlsx S!A2'
    Assert-Equal @('S!A1=項目', 'S!A2=受注の新しい画面', 'S!A3=発注と受注の差', 'S!A4=Aの販売', 'S!A5=受注の追加') (Get-Texts $file)
    Assert-Equal 1 @($script:placeOutput | Where-Object { $_.Result -eq '置換' }).Count

    # 一覧の書き方
    foreach ($mark in '〇', 'o') { Set-PlaceMark $list $null $mark; $null = & $run @{ WhatIf = $true } }
    Set-PlaceMark $list @('S!A4|値|Aの受注') '△'
    Assert-Throws { & $run @{ WhatIf = $true } } '「置換する」には、○ か × を入れてください: \d 行目「△」'
    Assert-Throws { Invoke-Replace ($options + @{ WhatIf = $true; Selection = $file }) } '「置換する」.*の列がありません'
    Assert-Throws { Invoke-Replace ($options + @{ WhatIf = $true; Selection = (Join-Path $dir '無い.xlsx') }) } '見つかりません'
    Set-PlaceMark $list $null '○'
    $lock = [System.IO.File]::Open($list, 'Open', 'Read', 'Read')
    try { Assert-Throws { & $run @{ WhatIf = $true } } '箇所の一覧を開いているようです。保存して閉じてから' } finally { $lock.Dispose() }
}

Test-Case 'Replace-Excel: -Selection は、同じ場所に同じ文字がいくつもあれば一覧の行の順に合わせ、数が違うときはそのファイルを書き換えない' {
    $path = Join-Path (New-TestDir) 'a.docx'
    New-ReplaceDocx $path '<w:tbl><w:tr><w:tc>@P{受注}@P{間}@P{受注}</w:tc></w:tr></w:tbl>@P{受注の画面}'
    $options = @{ Pattern = '受注'; Replacement = '販売'; Path = $path; IncludeWord = $true }
    $list = New-PlaceList $options
    # 1 つ目だけを × にする
    Edit-ZipText $list 'xl/worksheets/sheet1.xml' { param($t) $t -replace '(<c r="A2"[^>]*><is><t[^>]*>)○', '${1}×' }
    $r = Invoke-Replace ($options + @{ Force = $true; Selection = $list })
    Assert-Equal @('そのまま', '置換', '置換') @($r | ForEach-Object { $_.Result })
    Assert-Equal @('受注', '間', '販売', '販売の画面') @([regex]::Matches((Read-PartText $path 'word/document.xml'), '<w:t[^>]*>([^<]*)</w:t>') | ForEach-Object { $_.Groups[1].Value })

    # もう一度実行すると、残った 1 つが ○ と × のどちらの行か分からない
    $hash = (Get-FileHash -LiteralPath $path).Hash
    $r = Invoke-Replace ($options + @{ Force = $true; Selection = $list })
    Assert-Equal '失敗' $r[0].Result
    Assert-Match $r[0].Detail '同じ文字の箇所の数が一覧と違うため、どれを残すのか決められません（a\.docx 本文!表 1 の 1 行目）'
    Assert-Equal $hash (Get-FileHash -LiteralPath $path).Hash
}
