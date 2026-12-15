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
    Edit-ZipText $path 'xl/styles.xml' {
        param($x)
        $x = $x.Replace('</numFmts>', '<numFmt numFmtId="177" formatCode="[h]:mm"/><numFmt numFmtId="178" formatCode="[mm]:ss"/><numFmt numFmtId="179" formatCode="[h]&quot;時間&quot;mm&quot;分&quot;"/></numFmts>')
        $x.Replace('<cellXfs count="5">', '<cellXfs count="10">').Replace('</cellXfs>', ((@(177, 46, 178, 179, 20) | ForEach-Object { '<xf numFmtId="{0}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' -f $_ }) -join '') + '</cellXfs>')
    }
    Edit-ZipText $path 'xl/worksheets/sheet1.xml' {
        param($x)
        foreach ($p in @(@('B2', 5), @('B3', 5), @('B4', 6), @('B5', 7), @('B6', 8), @('B7', 9))) { $x = $x.Replace(('<c r="{0}" s="2">' -f $p[0]), ('<c r="{0}" s="{1}">' -f $p[0], $p[1])) }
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

function Set-TestZipParts {
    #     ブック（zip）のパーツを足す・置き換える（テスト用）。Parts: パーツ名 → 文字
    param([string] $Path, [hashtable] $Parts)
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $fs = [System.IO.File]::Open($Path, 'Open', 'ReadWrite')
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Update)
        foreach ($name in $Parts.Keys) {
            $e = $zip.GetEntry($name)
            if ($e) { $e.Delete() }
            $bytes = $utf8.GetBytes($Parts[$name])
            $st = $zip.CreateEntry($name).Open(); $st.Write($bytes, 0, $bytes.Length); $st.Dispose()
        }
        $zip.Dispose()
    }
    finally { $fs.Dispose() }
}

function New-ChartSearchBook {
    #     グラフ（タイトル・軸ラベル・系列名・グラフの中のテキストボックス）・SmartArt・新しい種類のグラフ（chartEx。互換用の図形付き）・
    #     グラフシートのあるブック（テスト用）
    param([string] $Path)
    $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $ns = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    $relNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $rels = { param([string[]] $Items) $head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ($Items -join '') + '</Relationships>' }
    $rel = { param([string] $Id, [string] $Type, [string] $Target) '<Relationship Id="{0}" Type="{1}" Target="{2}"/>' -f $Id, $Type, $Target }
    $anchor = { param([int] $Col, [int] $Row, [string] $Body) '<xdr:twoCellAnchor><xdr:from><xdr:col>{0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{3}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{4}<xdr:clientData/></xdr:twoCellAnchor>' -f $Col, $Row, ($Col + 4), ($Row + 8), $Body }
    $frame = { param([int] $Id, [string] $Name, [string] $Data) '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{0}" name="{1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic>{2}</a:graphic></xdr:graphicFrame>' -f $Id, $Name, $Data }
    $chartData = { param([string] $Id) '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="{0}"/></a:graphicData>' -f $Id }
    $rich = { param([string] $Text) '<c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>{0}</a:t></a:r></a:p></c:rich></c:tx>' -f $Text }
    $chart = {
        param([string] $Title, [string] $Body)
        $head + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:title>' + (& $rich $Title) + '</c:title><c:plotArea><c:layout/>' + $Body + '</c:plotArea></c:chart><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr></c:chartSpace>'
    }

    New-SheetsBook $Path ([ordered]@{ 'S' = @(@('月', '実績'), @('4月', 10)) })
    Add-TestDrawing $Path @(@{ Kind = 'sp'; Name = '図1'; Text = 'ふつうの図形'; From = @(0, 4); To = @(2, 6) })
    $smartArt = '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rIdDm" r:lo="rIdLo" r:qs="rIdQs" r:cs="rIdCs"/></a:graphicData>'
    $chartEx = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">' +
        (& $anchor 3 30 (& $frame 12 'グラフ 2' '<a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" r:id="rIdCx"/></a:graphicData>')) +
        '</mc:Choice><mc:Fallback>' + (& $anchor 3 30 '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="13" name="四角形 2"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>このグラフは、お使いのバージョンの Excel では利用できません。</a:t></a:r></a:p></xdr:txBody></xdr:sp>') + '</mc:Fallback></mc:AlternateContent>'
    Edit-ZipText $Path 'xl/drawings/drawing1.xml' {
        param($x)
        $x.Replace('</xdr:wsDr>', (& $anchor 3 1 (& $frame 10 'グラフ 1' (& $chartData 'rIdCh'))) + (& $anchor 3 15 (& $frame 11 '図表 1' $smartArt)) + $chartEx + '</xdr:wsDr>').Replace('<xdr:wsDr ', '<xdr:wsDr xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ')
    }
    # 系列は、書き込んだ名前（目標）と、セルを参照する名前（実績。セルで見つかるので除く）。データラベルは書式（c:txPr）だけ
    $bar = '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>' +
        '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>目標</c:v></c:tx><c:dLbls><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr></c:dLbls></c:ser>' +
        '<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:f>S!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>実績</c:v></c:pt></c:strCache></c:strRef></c:tx></c:ser>' +
        '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
        '<c:catAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:title>' + (& $rich '月') + '</c:title><c:crossAx val="2"/></c:catAx>' +
        '<c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>金額</a:t></a:r><a:br/><a:r><a:t>（千円）</a:t></a:r></a:p></c:rich></c:tx></c:title><c:crossAx val="1"/></c:valAx>'
    $userShapes = $head + '<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cdr:relSizeAnchor><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.1</cdr:y></cdr:from><cdr:to><cdr:x>0.4</cdr:x><cdr:y>0.3</cdr:y></cdr:to><cdr:sp macro="" textlink=""><cdr:nvSpPr><cdr:cNvPr id="2" name="テキスト ボックス 1"/><cdr:cNvSpPr txBox="1"/></cdr:nvSpPr><cdr:spPr/><cdr:txBody><a:bodyPr/><a:p><a:r><a:t>4月は見込み</a:t></a:r></a:p></cdr:txBody></cdr:sp></cdr:relSizeAnchor></c:userShapes>'
    $pt = { param([string] $Id, [string] $Body) '<dgm:pt modelId="{0}"{1}</dgm:pt>' -f $Id, $Body }
    $diagram = $head + '<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst>' +
        (& $pt '{0}' ' type="doc"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:p><a:endParaRPr lang="ja-JP"/></a:p></dgm:t>') +
        (& $pt '{1}' '><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:p><a:r><a:t>受付</a:t></a:r></a:p></dgm:t>') +
        (& $pt '{2}' ' type="parTrans"><dgm:prSet/><dgm:spPr/>') +
        (& $pt '{3}' '><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:p><a:r><a:t>審査</a:t></a:r></a:p><a:p><a:r><a:t>（2 日以内）</a:t></a:r></a:p></dgm:t>') +
        (& $pt '{4}' '><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:p><a:r><a:t>承認</a:t></a:r></a:p></dgm:t>') +
        '</dgm:ptLst><dgm:cxnLst/><dgm:bg/><dgm:whole/></dgm:dataModel>'
    $chartExXml = $head + '<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:f>S!$B$2</cx:f></cx:numDim></cx:data></cx:chartData><cx:chart><cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>利益の増減</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="waterfall"><cx:tx><cx:txData><cx:f>S!$B$1</cx:f><cx:v>実績</cx:v></cx:txData></cx:tx><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>'

    # グラフシート（位置はセルでなく absoluteAnchor）。グラフと、グラフシートに置いたテキストボックス
    $sheetDrawing = $head + '<xdr:wsDr ' + $ns + '><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="100" cy="100"/>' + (& $frame 2 'グラフ 3' (& $chartData 'rIdCh2')) + '<xdr:clientData/></xdr:absoluteAnchor>' +
        '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="100" cy="100"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="テキスト ボックス 2"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>グラフシートの注記</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>'
    $chartSheet = $head + '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' + $relNs + '"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rIdD"/></chartsheet>'

    Set-TestZipParts $Path @{
        'xl/drawings/_rels/drawing1.xml.rels' = (& $rels @((& $rel 'rIdCh' "$relNs/chart" '../charts/chart1.xml'), (& $rel 'rIdDm' "$relNs/diagramData" '../diagrams/data1.xml'), (& $rel 'rIdCx' 'http://schemas.microsoft.com/office/2014/relationships/chartEx' '../charts/chartEx1.xml')))
        'xl/charts/chart1.xml' = (& $chart '売上の推移' $bar).Replace('</c:chartSpace>', '<c:userShapes r:id="rIdU"/></c:chartSpace>')
        'xl/charts/_rels/chart1.xml.rels' = (& $rels @(& $rel 'rIdU' "$relNs/chartUserShapes" '../drawings/drawing9.xml'))
        'xl/drawings/drawing9.xml' = $userShapes
        'xl/diagrams/data1.xml' = $diagram
        'xl/charts/chartEx1.xml' = $chartExXml
        'xl/chartsheets/sheet1.xml' = $chartSheet
        'xl/chartsheets/_rels/sheet1.xml.rels' = (& $rels @(& $rel 'rIdD' "$relNs/drawing" '../drawings/drawing8.xml'))
        'xl/drawings/drawing8.xml' = $sheetDrawing
        'xl/drawings/_rels/drawing8.xml.rels' = (& $rels @(& $rel 'rIdCh2' "$relNs/chart" '../charts/chart2.xml'))
        'xl/charts/chart2.xml' = (& $chart 'グラフシートのタイトル' '')
    }
    Edit-ZipText $Path 'xl/workbook.xml' { param($x) $x.Replace('</sheets>', '<sheet name="グラフ1" sheetId="99" r:id="rIdChartSheet"/></sheets>') }
    Edit-ZipText $Path 'xl/_rels/workbook.xml.rels' { param($x) $x.Replace('</Relationships>', (& $rel 'rIdChartSheet' "$relNs/chartsheet" 'chartsheets/sheet1.xml') + '</Relationships>') }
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
    Edit-ZipText $path 'xl/styles.xml' {
        param($x)
        $x = $x.Replace('</numFmts>', '<numFmt numFmtId="177" formatCode="aaa"/><numFmt numFmtId="178" formatCode="aaaa"/><numFmt numFmtId="179" formatCode="[$-411]ggge&quot;年&quot;"/><numFmt numFmtId="180" formatCode="[$-411]e&quot;年&quot;"/><numFmt numFmtId="181" formatCode="G/標準&quot;件&quot;"/></numFmts>')
        $x.Replace('<cellXfs count="5">', '<cellXfs count="10">').Replace('</cellXfs>', ((@(177..181) | ForEach-Object { '<xf numFmtId="{0}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' -f $_ }) -join '') + '</cellXfs>')
    }
    Edit-ZipText $path 'xl/worksheets/sheet1.xml' {
        param($x)
        foreach ($row in 2..6) { $x = $x.Replace(('<c r="B{0}" s="2">' -f $row), ('<c r="B{0}" s="{1}">' -f $row, ($row + 3))) }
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
    Edit-ZipText $path 'xl/styles.xml' { param($x) $x.Replace('<cellXfs count="5">', '<cellXfs count="6">').Replace('</cellXfs>', '<xf numFmtId="20" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>') }
    Edit-ZipText $path 'xl/worksheets/sheet1.xml' { param($x) $x.Replace('<c r="B2" s="2">', '<c r="B2" s="4">').Replace('<c r="B3" s="2">', '<c r="B3" s="5">') }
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

Test-Case 'Search-Excel: Get-Help でヘルプが表示される' {
    $h = Get-Help $SearchExcel
    Assert-Match $h.Synopsis 'grep'
    Assert-True (@($h.examples.example).Count -ge 4) '使用例'
}
