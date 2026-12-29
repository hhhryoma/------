#     Replace-Excel.ps1 -SearchResult（検索の結果の「置換後」に書いた文への置き換え）のテスト。Invoke-Replace・New-ReplaceDocx などは Replace-Excel.Tests.ps1 のもの

function New-WrittenList {
    #     検索して、「置換後」を書く一覧を作る
    param([string[]] $Path, [string] $Pattern = '(?s).')
    $list = Join-Path (New-TestDir) '検索結果.xlsx'
    $null = & $SearchExcel $Pattern -Path $Path -IncludeWord -OutXlsx $list 6>$null 3>$null
    return $list
}

function Get-WrittenRow {
    #     一覧の行を、行の順に返す
    param([string] $List)
    $rows = (Read-XlsxSheet $List).Rows
    foreach ($no in @($rows.Keys | Where-Object { $_ -gt 1 } | Sort-Object)) {
        [pscustomobject]@{ No = $no; File = $rows[$no]['A']; Place = $rows[$no]['B']; Kind = $rows[$no]['E']; Text = $rows[$no]['F']; New = [string]$rows[$no]['G']; Key = ('{0}|{1}' -f $rows[$no]['B'], $rows[$no]['E']) }
    }
}

function Set-WrittenText {
    #     一覧の「置換後」に書く。Texts: 行の番号か「場所|種類」 → 文（@{ Xml = '…' } なら、セルの中身と属性をそのまま入れる）
    param([string] $List, [hashtable] $Texts)
    $cells = @{}
    $used = @{}
    foreach ($r in (Get-WrittenRow $List)) {
        foreach ($k in @($r.No, $r.Key)) { if ($Texts.ContainsKey($k)) { $cells[[string]$r.No] = $Texts[$k]; $used[$k] = $true } }
    }
    foreach ($k in $Texts.Keys) { if (-not $used.ContainsKey($k)) { throw "一覧に無い行です: $k" } }
    Edit-ZipText $List 'xl/worksheets/sheet1.xml' {
        param($t)
        [regex]::Replace($t, '<c r="G(\d+)" s="5"\s*/>', {
                param($m)
                $new = $cells[$m.Groups[1].Value]
                if ($null -eq $new) { return $m.Value }
                if ($new -is [hashtable]) { return '<c r="G{0}" {1}</c>' -f $m.Groups[1].Value, $new.Xml }
                '<c r="G{0}" s="5" t="inlineStr"><is><t xml:space="preserve">{1}</t></is></c>' -f $m.Groups[1].Value, [System.Security.SecurityElement]::Escape($new)
            })
    }
}

function Invoke-Written {
    #     一覧のとおりに置き換えて、結果と知らせを返す
    param([string] $List, [hashtable] $More = @{ Force = $true })
    $w = $null
    $r = @(& $ReplaceExcel -SearchResult $List @More -WarningVariable w -WarningAction SilentlyContinue 6>$null)
    return [pscustomobject]@{ Rows = $r; Notice = (@($w | ForEach-Object { $_.Message }) -join "`n") }
}

Test-Case 'Replace-Excel -SearchResult: 検索の結果の Excel には、内容の隣に、書き込む「置換後」の列がある（色を付けて、空のままにする）' {
    $file = Join-Path (New-TestDir) '一覧.xlsx'
    New-SheetsBook $file ([ordered]@{ '一覧' = @(@('項目'), @('受注番号')) })
    $list = New-WrittenList $file '受注'
    $head = (Read-XlsxSheet $list).Rows[1]
    Assert-Equal @('ファイル', '場所', 'シート', 'セル', '種類', '内容', '置換後（変える行だけ書く）', '名前', 'フルパス') @('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I' | ForEach-Object { $head[$_] })
    Assert-Match (Read-PartText $list 'xl/worksheets/sheet1.xml') '<c r="G2" s="5"\s*/>'
    $styles = [xml](Read-PartText $list 'xl/styles.xml')
    $xf = $styles.styleSheet.cellXfs.xf[5]
    Assert-Equal 'FFFFF9E1' $styles.styleSheet.fills.fill[[int]$xf.fillId].patternFill.fgColor.rgb
    Assert-Equal ([string]$styles.styleSheet.cellXfs.xf.Count) $styles.styleSheet.cellXfs.count
    Assert-Equal ([string]$styles.styleSheet.fills.fill.Count) $styles.styleSheet.fills.count
}

Test-Case 'Replace-Excel -SearchResult: 書いた行だけを、書いたとおりの文にする（値・数式・コメント・図形・グラフ・ヘッダー・入力規則・Word。もう一度検索して全部の行を比べる）' {
    $dir = New-TestDir
    Copy-Item -LiteralPath (Join-Path (Copy-Fixture 'formula') '明細.xlsx') -Destination $dir
    $replace = Copy-Fixture 'replace'
    Copy-Item -LiteralPath (Join-Path $replace 'shared.xlsx'), (Join-Path $replace 'table.xlsx') -Destination $dir
    New-ChartSearchBook (Join-Path $dir 'グラフ.xlsx')
    $body = '@P{受注管理の画面}<w:tbl><w:tr><w:tc>@P{受注管理}</w:tc><w:tc>@P{一覧の}@P{画面}</w:tc></w:tr></w:tbl><w:p>' + $wordBox.Replace('@BOX', '@P{受注}@P{管理の画面}') + '</w:p>@P{受注管理の一覧}'
    New-ReplaceDocx (Join-Path $dir '説明.docx') $body ([ordered]@{ 'word/header1.xml' = '<w:hdr @NS>@P{受注管理 設計書}</w:hdr>'; 'word/comments.xml' = '<w:comments @NS><w:comment w:id="0" w:author="佐藤">@P{受注の名前}</w:comment></w:comments>' })
    New-ChartWordDoc (Join-Path $dir 'グラフ.docx')
    $list = New-WrittenList $dir
    $rows = @(Get-WrittenRow $list)
    $texts = @{}
    foreach ($r in $rows) {
        # 3 行に 1 行は空欄のまま。ほかは、行ごとに違う文にする
        if ($r.No % 3 -eq 0 -or @('シート名', '名前の定義') -contains $r.Kind) { continue }
        if ($r.Text.StartsWith('=')) { $new = [regex]::Replace($r.Text, '"([^"]+)"', ('"$1' + $r.No + '"')) }
        else { $new = (@([regex]::Split($r.Text, '(↵| \| |&\[[^\]]+\])') | ForEach-Object { if ($_ -match '^(↵| \| |&\[[^\]]+\]|\s*)$') { $_ } else { $_.Insert([int]($_.Length / 2), ('追加{0}' -f $r.No)) } }) -join '') }
        if ($new -cne $r.Text) { $texts[$r.No] = $new }
    }
    Set-WrittenText $list $texts
    $done = Invoke-Written $list
    $left = @{}
    foreach ($x in $done.Rows) { if ($x.Result -eq 'そのまま') { $left['{0}|{1}|{2}' -f $x.File, $x.Location, $x.Before] = $x.Detail } else { Assert-Equal '置換' $x.Result $x.Location } }

    $now = @{}
    foreach ($h in @(& $SearchExcel '(?s).' -Path $dir -IncludeWord 6>$null 3>$null)) {
        $key = '{0}|{1}|{2}' -f $h.File, $h.Location, $h.Kind
        if (-not $now.ContainsKey($key)) { $now[$key] = New-Object System.Collections.Generic.List[string] }
        $now[$key].Add($h.Text.Trim())
    }
    $changed = @{}
    foreach ($r in $rows) {
        $want = $r.Text
        if ($texts.ContainsKey($r.No)) {
            $why = $left['{0}|{1}|{2}' -f $r.File, $r.Place, $r.Text]
            if ($why) { Assert-Match $why '数・日付|数式の結果|テーブルの見出し' $r.Key }
            else { $want = $texts[$r.No]; $changed[$r.Kind] = 1 + $changed[$r.Kind] }
        }
        $key = '{0}|{1}|{2}' -f $r.File, $r.Place, $r.Kind
        Assert-True ($now.ContainsKey($key) -and $now[$key].Remove($want.Trim())) ('{0} 行目 {1}: 「{2}」になっていない（{3}）' -f $r.No, $key, $want, ($now[$key] -join '／'))
    }
    foreach ($k in '値', '数式', 'コメント', '図形', 'ヘッダー・フッター', '入力規則', '段落', '表') { Assert-True ($changed[$k] -gt 0) "$k を 1 つは変えている" }
    foreach ($f in (Get-ChildItem -LiteralPath $dir -File)) { Assert-WellFormed $f.FullName }

    # もう一度実行しても、二重に置き換えない
    $hash = @(Get-ChildItem -LiteralPath $dir -File | Sort-Object Name | ForEach-Object { (Get-FileHash -LiteralPath $_.FullName).Hash })
    $again = Invoke-Written $list
    Assert-Equal @('そのまま') @($again.Rows | ForEach-Object { $_.Result } | Sort-Object -Unique)
    Assert-Equal $hash @(Get-ChildItem -LiteralPath $dir -File | Sort-Object Name | ForEach-Object { (Get-FileHash -LiteralPath $_.FullName).Hash })
}

Test-Case 'Replace-Excel -SearchResult: 同じ文字のセルも、場所ごとに違う文にできる。変わらない文字の書式（赤字など）はそのまま' {
    $dir = Copy-Fixture 'replace'
    $file = Join-Path $dir 'shared.xlsx'
    $before = Get-Texts $file
    $list = New-WrittenList $file
    $same = @(Get-WrittenRow $list | Where-Object { $_.Kind -eq '値' } | Group-Object Text | Where-Object { $_.Count -ge 2 })[0].Group
    Set-WrittenText $list @{ $same[0].Key = '一つ目'; $same[1].Key = "二つ目↵改行"; '本文!B1|値' = '取引先の正式名称（和文）' }
    $r = Invoke-Written $list
    Assert-Equal 3 @($r.Rows | Where-Object Result -eq '置換').Count
    Assert-Equal '' $r.Notice
    $want = @($before | ForEach-Object {
            if ($_ -ceq ('{0}={1}' -f $same[0].Place, $same[0].Text)) { $same[0].Place + '=一つ目' } elseif ($_ -ceq ('{0}={1}' -f $same[1].Place, $same[1].Text)) { $same[1].Place + '=二つ目↵改行' }
            elseif ($_ -like '本文!B1=*') { '本文!B1=取引先の正式名称（和文）' } else { $_ } } | Sort-Object)
    Assert-Equal $want (Get-Texts $file)
    # 「顧客」を「取引先」に変え、「（和文）」を足した。赤い字は「正式名称」の側に残る
    Assert-Match (Read-PartText $file 'xl/sharedStrings.xml') '取引先の</t></r><r><rPr>(?:(?!</rPr>).)*FFFF0000(?:(?!</rPr>).)*</rPr><t[^>]*>正式名称（和文）</t>'
    $sst = [xml](Read-PartText $file 'xl/sharedStrings.xml')
    Assert-Equal ([string]@($sst.sst.si).Count) $sst.sst.uniqueCount '文字列の数'
    Assert-WellFormed $file
}

Test-Case 'Replace-Excel -SearchResult: どんな直し方でも、書いたとおりの文になる（前後に足す・途中を変える・改行や書式の分かれた文字）' {
    # 決まった組と、文字の並びを変えて作った組（元の文, 書く文）
    $pairs = New-Object System.Collections.Generic.List[object]
    foreach ($p in @(@('E001', '(E001)'), @('注', '【注】'), @("E001`nの説明", '(E001)↵の説明'), @('E001 と E002', '(E001) と (E002)'), @('受注', '新受注一覧'), @('E001', 'E001、E002'), @('受注一覧', '一覧'))) { $pairs.Add($p) }
    $random = New-Object System.Random 7
    $parts = @('受', '注', '一覧', 'E001', 'b', '（', '）', '、', ' ', '↵')
    $make = { param($max) (-join @(for ($n = $random.Next(1, $max); $n -gt 0; $n--) { $parts[$random.Next($parts.Count)] })).Trim(' ', '↵') }
    while ($pairs.Count -lt 260) {
        $old = & $make 7; $new = & $make 8
        if ($old -and $new -and $old -cne $new) { $pairs.Add(@($old.Replace('↵', "`n"), $new)) }
    }
    $dir = New-TestDir
    $plain = Join-Path $dir '1.xlsx'; $rich = Join-Path $dir '2.xlsx'
    foreach ($file in $plain, $rich) { New-SheetsBook $file ([ordered]@{ 'S' = @($pairs | ForEach-Object { , @($_[0]) }) }) }
    # 2 冊目は、文字の途中で書式を分ける
    Edit-ZipText $rich 'xl/worksheets/sheet1.xml' {
        param($t)
        [regex]::Replace($t, '<is><t[^>]*>([^<&]{2,})</t></is>', {
                param($m)
                $text = $m.Groups[1].Value; $at = [int][math]::Floor($text.Length / 2)
                '<is><r><t xml:space="preserve">{0}</t></r><r><rPr><b/></rPr><t xml:space="preserve">{1}</t></r></is>' -f $text.Substring(0, $at), $text.Substring($at)
            })
    }
    Assert-Match (Read-PartText $rich 'xl/worksheets/sheet1.xml') '<rPr><b/></rPr>'

    $list = New-WrittenList $dir
    $texts = @{}
    foreach ($r in (Get-WrittenRow $list)) { if ($r.Kind -eq '値') { $texts[$r.No] = $pairs[[int]($r.Place -replace '^S!A') - 1][1] } }
    Set-WrittenText $list $texts
    $r = Invoke-Written $list
    Assert-Equal '' $r.Notice
    foreach ($file in $plain, $rich) {
        $now = @(& $SearchExcel '(?s).' -Path $file -Target Value 6>$null)
        Assert-Equal $pairs.Count $now.Count
        $wrong = @(for ($i = 0; $i -lt $pairs.Count; $i++) { if ($now[$i].Text -cne $pairs[$i][1]) { '「{0}」→「{1}」が「{2}」になる' -f $pairs[$i][0], $pairs[$i][1], $now[$i].Text } })
        Assert-Equal @() $wrong (Split-Path $file -Leaf)
    }
}

Test-Case 'Replace-Excel -SearchResult: 置き換えられない行は、理由と一緒に知らせて、結果の Excel にも残す' {
    $dir = New-TestDir
    $file = Join-Path $dir '一覧.xlsx'
    New-SheetsBook $file ([ordered]@{ '一覧' = @(@('項目', '値'), @('受注番号', '受注A'), @('受注日', '受注B'), @('発注', '受注C'), @('区分', '受注D'), @('備考', '受注E'), @('終わり', '受注F')) })
    Edit-ZipText $file 'xl/worksheets/sheet1.xml' { param($t) $t.Replace('</sheetData>', '<row r="9"><c r="A9"><v>12345</v></c><c r="B9" t="str"><f>A2&amp;"の件"</f><v>受注番号の件</v></c><c r="C9" t="b"><v>1</v></c></row></sheetData>') }
    New-SheetsBook (Join-Path $dir '消える.xlsx') ([ordered]@{ 'S' = @(@('a'), @('受注')) })
    $list = New-WrittenList $dir
    Set-WrittenText $list @{
        '一覧!A9|値' = '未定'; '一覧!B9|値' = '販売番号の件'; '一覧!B9|数式' = '=A3&"の件"'; '一覧!C9|値' = 'はい'
        '一覧!A2|値' = '販売番号'; '一覧!A3|値' = '販売日'; '一覧!A4|値' = '仕入'; 'S!A2|値' = '販売'
        # 日付・％ と読まれた数、数式のエラー、数
        '一覧!B2|値' = @{ Xml = 's="4"><v>46000</v>' }; '一覧!B3|値' = @{ Xml = 's="5" t="e"><f>NA()</f><v>#N/A</v>' }; '一覧!B4|値' = @{ Xml = 's="5"><v>20</v>' }
        '一覧!B5|値' = @{ Xml = 's="5" t="str"><f>SUBSTITUTE(F2,"受注","販売")</f><v>販売D</v>' }; '一覧!B6|値' = '受注E'; '一覧!B7|値' = '=1+1'
    }
    # 検索した後に、変わったセルと、無くなったファイル
    Edit-ZipText $file 'xl/worksheets/sheet1.xml' { param($t) $t.Replace('>受注日<', '>受注した日<').Replace('>発注<', '>仕入<') }
    Remove-Item -LiteralPath (Join-Path $dir '消える.xlsx')
    $out = Join-Path (New-TestDir) '結果.xlsx'
    $r = Invoke-Written $list @{ Force = $true; OutXlsx = $out }
    Assert-Equal @('一覧!A2=販売番号', '一覧!B4=20', '一覧!B5=販売D') @($r.Rows | Where-Object Result -eq '置換' | ForEach-Object { '{0}={1}' -f $_.Location, $_.After } | Sort-Object)
    $why = @{}
    foreach ($x in $r.Rows) { if ($x.Result -eq 'そのまま') { $why['{0}|{1}' -f $x.Location, $x.Kind] = $x.Detail } }
    foreach ($e in @(
            @('一覧!A9|値', '^数・日付・TRUE などのセルです'), @('一覧!C9|値', '^数・日付・TRUE などのセルです'), @('一覧!B9|値', '^数式の結果を表示しているセルです'), @('一覧!B9|数式', '" " で囲んだ文字だけ'),
            @('一覧!A3|値', '検索した後に、文が変わって'), @('一覧!A4|値', 'もう置き換えてあります'), @('S!A2|値', 'ファイルが見つかりません'),
            @('一覧!B2|値', "日付・％・金額などの数.*先頭に ' を付けて"), @('一覧!B3|値', 'エラーになっています'), @('一覧!B7|値', '= で始まる文字'))) { Assert-Match $why[$e[0]] $e[1] $e[0] }
    Assert-Equal 10 $why.Count
    Assert-Match $r.Notice '置き換えていない行があります（1 行）: \d+ 行目 一覧!A3（一覧\.xlsx）。検索した後に、文が変わっています。もう一度検索してください'
    Assert-NotMatch $r.Notice 'もう置き換えてあります'
    $sheet = (Read-XlsxSheet $out).Rows
    Assert-Equal @('ファイル', '場所', '種類', '結果', '置換前', '置換後', '詳細') @('A', 'B', 'C', 'D', 'E', 'F', 'G' | ForEach-Object { $sheet[1][$_] }) '「置換する」の列は付けない'
    Assert-Equal 14 $sheet.Count
    Assert-WellFormed $file

    # 書き換えるものが 1 つも無くても、理由の一覧は作る
    $r = Invoke-Written $list @{ OutXlsx = $out }
    Assert-Equal 13 $r.Rows.Count
    Assert-Equal 14 (Read-XlsxSheet $out).Rows.Count
}

Test-Case 'Replace-Excel -SearchResult: 数のセルは、ふつうの書き方の数なら、数のまま変える（007・1,234・日付のセル・数式の結果は変えずに知らせる）' {
    $dir = New-TestDir
    $file = Join-Path $dir '一覧.xlsx'
    New-SheetsBook $file ([ordered]@{ '一覧' = @(@('番号', '名前'), @('x', 'y')) })
    Edit-ZipText $file 'xl/worksheets/sheet1.xml' {
        param($t)
        $cells = '<row r="4"><c r="A4"><v>1002</v></c><c r="B4"><v>1002</v></c><c r="C4"><v>1002</v></c><c r="D4" s="4"><v>46000</v></c><c r="E4"><f>A4+0</f><v>1002</v></c><c r="F4" t="n"><v>-1.5</v></c></row>'
        $t.Replace('</sheetData>', $cells + '</sheetData>')
    }
    $list = New-WrittenList $dir
    $day = @(Get-WrittenRow $list | Where-Object Place -eq '一覧!D4')[0]
    Assert-Match $day.Text '^2025' '日付は、日付の形で出る'
    Set-WrittenText $list @{ '一覧!A4|値' = '1005'; '一覧!B4|値' = '007'; '一覧!C4|値' = '1,234'; '一覧!D4|値' = '46001'; '一覧!E4|値' = '1005'; '一覧!F4|値' = '20' }
    $r = Invoke-Written $list
    Assert-Equal @('一覧!A4|1002|1005', '一覧!F4|-1.5|20') @($r.Rows | Where-Object Result -eq '置換' | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Before, $_.After })
    Assert-Equal @('一覧!B4', '一覧!C4', '一覧!D4', '一覧!E4') @($r.Rows | Where-Object Result -eq 'そのまま' | ForEach-Object { $_.Location } | Sort-Object)
    Assert-Match (Read-PartText $file 'xl/worksheets/sheet1.xml') '<c r="A4"><v>1005</v></c><c r="B4"><v>1002</v></c><c r="C4"><v>1002</v></c><c r="D4" s="4"><v>46000</v></c><c r="E4"><f>A4\+0</f><v>1002</v></c><c r="F4" t="n"><v>20</v></c>'
    Assert-WellFormed $file
    # もう一度実行しても、済んだものとして扱う
    Assert-Equal 2 @((Invoke-Written $list).Rows | Where-Object Detail -match 'もう置き換えてあります').Count
}

Test-Case 'Replace-Excel -SearchResult: 図形とコメントは、行を減らしたり増やしたりできる。ほかの行の書式は変えない' {
    $p = { param([string[]] $Lines) '<a:p>' + (@($Lines | ForEach-Object { "<a:r><a:t>$_</a:t></a:r>" }) -join '<a:br/>') + '</a:p>' }
    $try = {
        param([string] $Body, [string] $New)
        $file = Join-Path (New-TestDir) '図形.xlsx'
        New-SheetsBook $file ([ordered]@{ 'S' = @(@('項目'), @('x')) })
        Add-TestDrawing $file @(@{ Kind = 'sp'; Name = '図1'; Text = 'X'; From = @(1, 1); To = @(4, 4) })
        Edit-ZipText $file 'xl/drawings/drawing1.xml' { param($x) $x.Replace('<a:p><a:r><a:t>X</a:t></a:r></a:p>', $Body) }
        $list = New-WrittenList $file
        Set-WrittenText $list @{ 'S!B2|図形' = $New }
        $r = Invoke-Written $list
        Assert-Equal '' $r.Notice
        Assert-Equal $New.Replace("`n", '↵') @(& $SearchExcel '(?s).' -Path $file -Target Shape 6>$null)[0].Text
        [regex]::Match((Read-PartText $file 'xl/drawings/drawing1.xml'), '<a:bodyPr ?/>(.*)</xdr:txBody>').Groups[1].Value -replace ' />', '/>' -replace '<a:t></a:t>', '<a:t/>'
    }
    Assert-Equal ((& $p '受付') + (& $p '出荷')) (& $try ((& $p '受付') + (& $p '在庫') + (& $p '出荷')) '受付↵出荷') '段落を減らす'
    Assert-Equal ((& $p '受付') + (& $p '在庫', '検品') + (& $p '出荷')) (& $try ((& $p '受付') + (& $p '在庫') + (& $p '出荷')) '受付↵在庫↵検品↵出荷') '行を足す'
    Assert-Equal ((& $p '準備', '受付') + (& $p '出荷')) (& $try ((& $p '受付') + (& $p '出荷')) "準備`n受付↵出荷") 'いちばん上に足す（Excel の中で改行して書いても同じ）'
    $bold = '<a:p><a:r><a:rPr b="1"/><a:t>太字の行</a:t></a:r></a:p>'
    Assert-Equal ($bold + (& $p '細い行です')) (& $try ($bold + (& $p '細い行')) '太字の行↵細い行です') '変えない行はそのまま'
    Assert-Equal '<a:p><a:r><a:rPr b="1"/><a:t>販売</a:t></a:r><a:r><a:t>の画面と帳票</a:t></a:r></a:p>' (& $try '<a:p><a:r><a:rPr b="1"/><a:t>受注</a:t></a:r><a:r><a:t>の画面</a:t></a:r></a:p>' '販売の画面と帳票') '離れた 2 か所を変えても、間の文字の書式は変えない'
}

Test-Case 'Replace-Excel -SearchResult: ヘッダー・フッターのページ番号と、グラフ・Word の表の区切りは、数を変えると置き換えずに知らせる' {
    $dir = New-TestDir
    Copy-Item -LiteralPath (Join-Path (Copy-Fixture 'formula') '明細.xlsx') -Destination $dir
    New-ChartSearchBook (Join-Path $dir 'グラフ.xlsx')
    New-ReplaceDocx (Join-Path $dir '説明.docx') '<w:tbl><w:tr><w:tc>@P{名称}</w:tc><w:tc>@P{受注の}@P{画面}</w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>'
    $list = New-WrittenList $dir
    $rows = @(Get-WrittenRow $list)
    $page = @($rows | Where-Object { $_.Text -like '*&[[]ページ番号]*' })[0]
    $right = @($rows | Where-Object { $_.Kind -eq 'ヘッダー・フッター' -and $_.Text -like '株式会社*' })[0]
    $chart = @($rows | Where-Object { $_.Kind -eq '図形' -and $_.Text -like '*↵*' })[0]
    $table = @($rows | Where-Object { $_.Kind -eq '表' })[0]
    Assert-Equal '名称 | 受注の 画面 | ' ($table.Text.TrimEnd() + ' ')
    Set-WrittenText $list @{ $page.No = '- &[ページ番号]頁 / 全&[総ページ数]頁 -'; $right.No = '&[日付] 株式会社X'; $chart.No = '1 行だけ'; $table.No = '名称 | 受注の画面' }
    $r = Invoke-Written $list
    Assert-Match (Read-PartText (Join-Path $dir '明細.xlsx') 'xl/worksheets/sheet1.xml') '<oddFooter>&amp;C- &amp;P頁 / 全&amp;N頁 -&amp;R株式会社A&amp;&amp;B</oddFooter>'
    Assert-Match $r.Notice ('{0} 行目 .*&\[ページ番号\] などの項目は、数と順番を変えないでください' -f $right.No)
    Assert-Match $r.Notice ('{0} 行目 .*改行の印（↵）の数を変えないでください' -f $chart.No)
    Assert-Match $r.Notice ('{0} 行目 .*セルの区切り（ \| ）の数を変えないでください' -f $table.No)

    # 段落の中の変更は、その段落に入れる。段落をまたぐ変更は置き換えない
    $cells = { @([regex]::Matches((Read-PartText (Join-Path $dir '説明.docx') 'word/document.xml'), '<w:t[^>]*>([^<]*)</w:t>') | ForEach-Object { $_.Groups[1].Value }) }
    $list = New-WrittenList (Join-Path $dir '説明.docx')
    Set-WrittenText $list @{ '本文!表 1 の 1 行目|表' = '名称 | 受注する 一覧の画面 |' }
    Assert-Equal '' (Invoke-Written $list).Notice
    Assert-Equal @('名称', '受注する', '一覧の画面') (& $cells)
    $list = New-WrittenList (Join-Path $dir '説明.docx')
    Set-WrittenText $list @{ '本文!表 1 の 1 行目|表' = '名称 | 全部を書き直した | ' }
    Assert-Match (Invoke-Written $list).Notice '段落をまたいで書き換えているので'
    Assert-Equal @('名称', '受注する', '一覧の画面') (& $cells)
}

Test-Case 'Replace-Excel -SearchResult: 同じ文字の写し（スレッド形式のコメントの互換用のメモ、Word の表紙のタイトルのプロパティ）も一緒に変える' {
    $file = Join-Path (Copy-Fixture 'merge') 'B.xlsx'
    $note = '[スレッド化されたコメント]' + "`n`n" + 'コメント:' + "`n" + '    確認'
    Edit-ZipText $file 'xl/comments1.xml' { param($t) $t.Replace('<t>コメント2</t>', ('<t xml:space="preserve">' + $note + '</t>')) }
    Edit-ZipText $file 'xl/worksheets/_rels/sheet1.xml.rels' { param($t) $t.Replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>') }
    Edit-ZipText $file 'xl/worksheets/_rels/sheet3.xml.rels' { param($t) [regex]::Replace($t, '<Relationship Id="rId71"[^>]*/>', '') }
    $list = New-WrittenList $file '^確認$'
    $rows = @(Get-WrittenRow $list | Where-Object { $_.Kind -eq 'コメント' })
    Assert-Equal 1 $rows.Count
    Set-WrittenText $list @{ $rows[0].No = '確認した↵$1 も見る' }
    $r = Invoke-Written $list
    Assert-Equal 1 @($r.Rows | Where-Object Result -eq '置換').Count
    Assert-Match (Read-PartText $file 'xl/threadedComments/threadedComment1.xml') '確認した\r?\n\$1 も見る'
    Assert-Match (Read-PartText $file 'xl/comments1.xml') 'コメント:\r?\n +確認した\r?\n\$1 も見る</t>' '互換用のメモ'

    $path = Join-Path (New-TestDir) '基本設計書.docx'
    $title = '<w:sdt><w:sdtPr><w:dataBinding w:prefixMappings="xmlns:ns0=''http://purl.org/dc/elements/1.1/'' xmlns:ns1=''http://schemas.openxmlformats.org/package/2006/metadata/core-properties'' " w:xpath="/ns1:coreProperties[1]/ns0:title[1]" w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/></w:sdtPr><w:sdtContent>@P{設計書 第1版}</w:sdtContent></w:sdt>@P{第1版の説明}'
    New-ReplaceDocx $path $title ([ordered]@{ 'docProps/core.xml' = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>設計書 第1版</dc:title><dc:subject>第1版の件名</dc:subject></cp:coreProperties>' })
    $list = New-WrittenList $path '第1版'
    Set-WrittenText $list @{ '本文!段落 2|段落' = '第2版の説明' }
    Assert-Equal @('段落') @((Invoke-Written $list).Rows | ForEach-Object { $_.Kind })
    Assert-Match (Read-PartText $path 'docProps/core.xml') '<dc:title>設計書 第1版<' 'タイトルに書いていなければ変えない'
    Set-WrittenText $list @{ '本文!段落 1|段落' = '基本設計書（第2版）' }
    $r = Invoke-Written $list
    Assert-Equal @('段落|基本設計書（第2版）', 'プロパティ|基本設計書（第2版）') @($r.Rows | Where-Object Result -eq '置換' | ForEach-Object { '{0}|{1}' -f $_.Kind, $_.After })
    Assert-Match (Read-PartText $path 'docProps/core.xml') '<dc:title>基本設計書（第2版）</dc:title><dc:subject>第1版の件名<'
}

Test-Case 'Replace-Excel -SearchResult: シート名も置き換え、参照している数式と、一覧にあるほかのブックのリンクも直す' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir '明細.xlsx') ([ordered]@{ '受注 明細' = @(@('番号'), @('1')); '受注 概要' = @(@('a'), @('2')) })
    Edit-ZipText (Join-Path $dir '明細.xlsx') 'xl/worksheets/sheet2.xml' { param($t) $t.Replace('</sheetData>', '<row r="9"><c r="A9"><f>''受注 明細''!A1&amp;''受注 概要''!A1</f><v>x</v></c></row></sheetData>') }
    $list = New-WrittenList $dir '受注'
    Set-WrittenText $list @{ '受注 明細|シート名' = '売上 明細' }
    $r = Invoke-Written $list
    Assert-Equal @('受注 明細|売上 明細') @($r.Rows | Where-Object { $_.Kind -eq 'シート名' } | ForEach-Object { '{0}|{1}' -f $_.Before, $_.After })
    Assert-Equal @('売上 明細', '受注 概要') (Read-XlsxSheet (Join-Path $dir '明細.xlsx')).Sheets
    Assert-Match (Read-PartText (Join-Path $dir '明細.xlsx') 'xl/worksheets/sheet2.xml') "<f>'売上 明細'!A1&amp;'受注 概要'!A1</f>"

    # 使えない名前は、理由を知らせて変えない
    $list = New-WrittenList $dir '受注'
    Set-WrittenText $list @{ '受注 概要|シート名' = '受注/概要' }
    Assert-Match (Invoke-Written $list).Notice 'シート名に使えない文字'
    Assert-Equal @('売上 明細', '受注 概要') (Read-XlsxSheet (Join-Path $dir '明細.xlsx')).Sheets
}

Test-Case 'Replace-Excel -SearchResult: 試しに実行では変えない。書き換える前のファイルは、検索したフォルダの分け方のまま残り、元に戻せる' {
    $dir = New-TestDir
    $null = New-Item -ItemType Directory (Join-Path $dir '画面')
    $file = Join-Path (Join-Path $dir '画面') '一覧.xlsx'
    New-SheetsBook $file ([ordered]@{ '一覧' = @(@('項目'), @('受注番号')) })
    $hash = (Get-FileHash -LiteralPath $file).Hash
    $list = New-WrittenList $dir '受注'
    Set-WrittenText $list @{ '一覧!A2|値' = '販売番号' }
    $kept = Join-Path (New-TestDir) '控え'
    $r = Invoke-Written $list @{ WhatIf = $true; BackupDir = $kept }
    Assert-Equal @('置換予定') @($r.Rows | ForEach-Object { $_.Result })
    Assert-Equal $hash (Get-FileHash -LiteralPath $file).Hash
    $r = Invoke-Written $list @{ Force = $true; BackupDir = $kept }
    Assert-Equal @('置換') @($r.Rows | ForEach-Object { $_.Result })
    Assert-True (Test-Path -LiteralPath (Join-Path (Join-Path $kept '画面') '一覧.xlsx'))
    $null = & (Join-Path $script:ToolsDir 'Restore-ExcelBackup.ps1') $kept -Force 6>$null
    Assert-Equal $hash (Get-FileHash -LiteralPath $file).Hash '元に戻す'
}

Test-Case 'Replace-Excel -SearchResult: 使えない一覧と、一緒に指定できないものは、直し方を知らせる' {
    $dir = New-TestDir
    $file = Join-Path $dir '一覧.xlsx'
    New-SheetsBook $file ([ordered]@{ '一覧' = @(@('項目'), @('受注番号')) })
    $list = New-WrittenList $file '受注'
    Assert-Throws { Invoke-Written $list } '「置換後」に、変える文がどの行にも書かれていません'
    Assert-Throws { Invoke-Written $file } '検索の結果ではないようです'
    Assert-Throws { Invoke-Written (Join-Path $dir '無い.xlsx') } '見つかりません'
    Assert-Throws { Invoke-Written $list @{ Pattern = 'a'; Replacement = 'b' } } '-SearchResult と -Pattern・-Replacement は同時に指定できません'
    Assert-Throws { Invoke-Written $list @{ OutXlsx = $list } } '-SearchResult と違うファイル'
    # 「置換後」の列が無い、前の版の検索の結果
    Edit-ZipText $list 'xl/worksheets/sheet1.xml' { param($t) $t.Replace('置換後（変える行だけ書く）', '別の列') }
    Assert-Throws { Invoke-Written $list } '「置換後」の列がありません。もう一度検索して作り直すか'
}
