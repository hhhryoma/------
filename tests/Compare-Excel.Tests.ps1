#     Compare-Excel.ps1 のテスト。フィクスチャは tests\fixtures\compare（make_fixtures.py で生成）

$CompareExcel = Join-Path $script:ToolsDir 'Compare-Excel.ps1'
$cmpDir = Join-Path $script:Fixtures 'compare'

function Invoke-Compare {
    param([hashtable] $Options)
    return , @(& $CompareExcel @Options 6>$null)
}

function Get-DiffKeys {
    param($Diffs)
    return @($Diffs | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.File, $_.Location, $_.Kind, $_.Change } | Sort-Object)
}

function Read-ZipEntryText {
    #     xlsx の中の 1 つのパーツを文字列で読む
    param([string] $Path, [string] $Name)
    $fs = [System.IO.File]::OpenRead($Path)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
        $sr = New-Object System.IO.StreamReader($zip.GetEntry($Name).Open())
        try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
    }
    finally { $fs.Dispose() }
}

function New-TableBook {
    #     ExcelTools.psm1 の Export-Workbook で、1 シートの表のブックを作る（テスト用）
    param([string] $Path, [string[]] $Header, $Rows)
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -Force -DisableNameChecking
    Export-Workbook -FilePath $Path -Sheets @(@{
        Name = 'Data'
        Columns = @($Header | ForEach-Object { @{ Header = $_; Width = 10 } })
        Rows = @($Rows | ForEach-Object { @{ Values = $_ } })
    })
}

Test-Case 'Compare-Excel: 値・数式・行・コメント・シートの差分を出す' {
    $diffs = Invoke-Compare @{ Old = (Join-Path $cmpDir 'v1/項目定義.xlsx'); New = (Join-Path $cmpDir 'v2/項目定義.xlsx') }
    $expected = @(
        '項目定義.xlsx|項目定義!C3|値|変更',
        '項目定義.xlsx|項目定義!C6|数式|変更',
        '項目定義.xlsx|項目定義!A4|行|追加',
        '項目定義.xlsx|項目定義!A5|行|削除',
        '項目定義.xlsx|項目定義!B2|コメント|追加',
        '項目定義.xlsx|変更履歴|シート|追加',
        '項目定義.xlsx|旧メモ|シート|削除'
    ) | Sort-Object
    Assert-Equal $expected (Get-DiffKeys $diffs)
    $c3 = @($diffs | Where-Object Location -eq '項目定義!C3')[0]
    Assert-Equal '8' $c3.Old
    Assert-Equal '10' $c3.New
    Assert-Match (@($diffs | Where-Object Kind -eq '数式')[0].Detail) '=SUM\(C2:C4\) → =SUM\(C2:C5\)'
    Assert-Match (@($diffs | Where-Object { $_.Kind -eq '行' -and $_.Change -eq '追加' })[0].Detail) '顧客区分'
}

Test-Case 'Compare-Excel: 挿入した行より下の行は「変更」にならない' {
    # 顧客名の行は 4 行目 → 5 行目に移動しているが、内容は同じ
    $diffs = Invoke-Compare @{ Old = (Join-Path $cmpDir 'v1/項目定義.xlsx'); New = (Join-Path $cmpDir 'v2/項目定義.xlsx') }
    Assert-Equal 0 @($diffs | Where-Object { $_.Old -eq '顧客名' -or $_.New -eq '顧客名' }).Count
}

Test-Case 'Compare-Excel: フォルダどうしで、同じ・差分あり・追加・削除を判定する' {
    $out = Join-Path (New-TestDir) 'diff.xlsx'
    $diffs = Invoke-Compare @{ Old = (Join-Path $cmpDir 'v1'); New = (Join-Path $cmpDir 'v2'); OutXlsx = $out }
    Assert-Equal 0 @($diffs | Where-Object File -eq '同じ.xlsx').Count '同じファイル'
    Assert-Equal 'ファイル|追加' (@($diffs | Where-Object File -eq '追加された.xlsx' | ForEach-Object { '{0}|{1}' -f $_.Kind, $_.Change }) -join ',')
    Assert-Equal 'ファイル|削除' (@($diffs | Where-Object File -eq '削除された.xlsx' | ForEach-Object { '{0}|{1}' -f $_.Kind, $_.Change }) -join ',')

    $files = Read-XlsxSheet -Path $out -Index 2
    $state = @{}
    foreach ($r in 2..$files.Rows.Count) { $state[$files.Rows[$r]['A']] = $files.Rows[$r]['B'] }
    Assert-Equal '同じ' $state['同じ.xlsx']
    Assert-Equal '差分あり' $state['項目定義.xlsx']
    Assert-Equal '追加' $state['追加された.xlsx']
    Assert-Equal '削除' $state['削除された.xlsx']
}

Test-Case 'Compare-Excel: -OutXlsx の「条件」のシートに、何と何をどう比べたかを残す（フォルダ・ファイル・版を続けて）' {
    $dir = New-TestDir
    $dir = (Get-Item -LiteralPath $dir).FullName   # 一時フォルダが短い名前（RUNNER~1 など）のとき、結果と同じ書き方にする
    $out = Join-Path $dir 'diff.xlsx'
    $v1 = (Get-Item -LiteralPath (Join-Path $cmpDir 'v1')).FullName; $v2 = (Get-Item -LiteralPath (Join-Path $cmpDir 'v2')).FullName
    $null = Invoke-Compare @{ Old = $v1; New = $v2; OutXlsx = $out }
    Assert-Equal @('差分一覧', 'ファイル別', '条件') (Read-XlsxSheet $out).Sheets
    $lines = @(Read-ConditionSheet $out)
    Assert-Match $lines[2] '^結果=\d+ ファイル: .*同じ 1.* / 差分 \d+ 件'
    Assert-Equal @("旧（変更前）=$v1", "新（変更後）=$v2", '中のフォルダ=比べた', '比べ方=行や列の追加・削除でずれた分を合わせて比べた', 'セルの書式=比べていない', '改訂履歴の書き忘れ=確かめていない') @($lines | Where-Object { $_ -notlike '結果=*' })

    # ファイルどうし。指定を変えたとき
    $old = Join-Path $v1 '項目定義.xlsx'; $new = Join-Path $v2 '項目定義.xlsx'
    $null = Invoke-Compare @{ Old = $old; New = $new; OutXlsx = $out; KeyColumn = @('No', '項目名'); CompareFormat = $true; CheckHistory = $true; HistorySheet = '履歴'; Ignore = @('版情報', '表記'); NoColumnAlign = $true }
    Assert-Equal @("旧（変更前）=$old", "新（変更後）=$new", '比べ方=行や列の追加・削除でずれた分を合わせて比べた', '列のずれ=合わせていない', '行を見分ける列=No、項目名', 'セルの書式=比べた', '改訂履歴の書き忘れ=確かめた',
        '結果から除いた違い=版情報、表記', '改訂履歴のシートの名前=履歴') @(Read-ConditionSheet $out | Where-Object { $_ -notlike '結果=*' })

    # 版を続けて比べたときは、比べた版を順に
    $files = @('1.0', '1.1', '1.2' | ForEach-Object { $f = Join-Path $dir "一覧_v$_.xlsx"; New-SheetsBook $f ([ordered]@{ '一覧' = @(, @('商品', "名前$_")) }); $f })
    $null = Invoke-Compare @{ Versions = @($files[2], $files[0], $files[1]); OutXlsx = $out; NoRowAlign = $true }
    Assert-Equal @(('比べた版=' + ($files -join '/')), '結果=2 ファイル: 差分あり 2 / 差分 2 件', '比べ方=同じ番地のセルどうしを比べた') @(Read-ConditionSheet $out)[0..2]
}

Test-Case 'Compare-Excel: -OutXlsx のリンクは、削除は旧のファイル、それ以外は新のファイルを開く' {
    $out = Join-Path (New-TestDir) 'diff.xlsx'
    $null = Invoke-Compare @{ Old = (Join-Path $cmpDir 'v1/項目定義.xlsx'); New = (Join-Path $cmpDir 'v2/項目定義.xlsx'); OutXlsx = $out }
    $sheet = Read-XlsxSheet -Path $out -Index 1
    $byRef = @{}
    foreach ($r in 2..$sheet.Rows.Count) { $byRef[$sheet.Rows[$r]['C']] = $r }
    $linkOf = { param($loc) @($sheet.Links | Where-Object { $_.Ref -eq "C$($byRef[$loc])" })[0] }
    $changed = & $linkOf '項目定義!C3'
    Assert-Equal "'項目定義'!C3" $changed.Location
    Assert-Match $changed.Target 'v2'
    $deleted = & $linkOf '項目定義!A5'
    Assert-Equal "'項目定義'!A5" $deleted.Location
    Assert-Match $deleted.Target 'v1'
}

Test-Case 'Compare-Excel: 大きな表の先頭に 1 行挿入しても、差分は挿入と本当の変更だけ' {
    $dir = New-TestDir
    $oldRows = @(1..300 | ForEach-Object { , @("ID$_", "名前$_", $_) })
    $newRows = New-Object System.Collections.Generic.List[object]
    $newRows.Add(@('ID0', '先頭に追加', 0))
    foreach ($r in $oldRows) { $newRows.Add($r) }
    $newRows[251] = @('ID251', '名前を変更', 251)
    New-TableBook -Path (Join-Path $dir 'old.xlsx') -Header @('ID', '名前', '数') -Rows $oldRows
    New-TableBook -Path (Join-Path $dir 'new.xlsx') -Header @('ID', '名前', '数') -Rows $newRows

    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal @('new.xlsx|Data!A2|行|追加', 'new.xlsx|Data!B253|値|変更') (Get-DiffKeys $diffs)
    Assert-Equal 'Data!B252' (@($diffs | Where-Object Kind -eq '値')[0].OldLocation) '旧の場所'

    # 行を対応付けなければ、挿入した行より下がすべて変更になる
    $naive = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx'); NoRowAlign = $true }
    Assert-True ($naive.Count -gt 500) "行を対応付けない場合の差分: $($naive.Count)"
}

Test-Case 'Compare-Excel: 厳密な LCS の上限を超える大きさでも、挿入した行を正しく対応付ける' {
    $dir = New-TestDir
    $oldRows = @(1..1200 | ForEach-Object { , @("ID$_", "名前$_") })
    $newRows = New-Object System.Collections.Generic.List[object]
    foreach ($r in $oldRows) { $newRows.Add($r) }
    $newRows.Insert(0, @('ID0', '先頭に追加'))
    $newRows.RemoveAt(1001)                       # 旧の 1001 行目（ID1001）を削除
    New-TableBook -Path (Join-Path $dir 'old.xlsx') -Header @('ID', '名前') -Rows $oldRows
    New-TableBook -Path (Join-Path $dir 'new.xlsx') -Header @('ID', '名前') -Rows $newRows
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal @('new.xlsx|Data!A1002|行|削除', 'new.xlsx|Data!A2|行|追加') (Get-DiffKeys $diffs)
}

Test-Case 'Compare-Excel: -KeyColumn でキーの値どうしを対応付け、並べ替えは「移動」だけになる' {
    $dir = New-TestDir
    # 1 つのシートに 2 つの表（カラム定義とインデックス定義）。空行で区切る
    New-SheetsBook (Join-Path $dir 'old.xlsx') ([ordered]@{ 'T_ORDER' = @(
        @('No', '物理名', '桁数'),
        @('1', 'ORDER_NO', '12'), @('2', 'CUSTOMER_CD', '8'), @('3', 'ORDER_DATE', ''), @('4', 'REMARKS', '500'),
        @(),
        @('No', 'インデックス名', 'カラム'),
        @('1', 'IX_01', 'CUSTOMER_CD'), @('2', 'IX_02', 'ORDER_DATE')) })
    New-SheetsBook (Join-Path $dir 'new.xlsx') ([ordered]@{ 'T_ORDER' = @(
        @('No', '物理名', '桁数'),
        @('1', 'ORDER_DATE', ''), @('2', 'ORDER_NO', '12'), @('3', 'CUSTOMER_CD', '10'), @('4', 'STATUS', '2'),
        @(),
        @('No', 'インデックス名', 'カラム'),
        @('1', 'IX_02', 'ORDER_DATE'), @('2', 'IX_01', 'CUSTOMER_CD')) })

    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx'); KeyColumn = @('物理名', 'インデックス名') }
    $keys = Get-DiffKeys $diffs
    Assert-True ($keys -contains 'new.xlsx|T_ORDER!C4|値|変更') 'CUSTOMER_CD の桁数 8 → 10'
    Assert-True ($keys -contains 'new.xlsx|T_ORDER!A5|行|追加') 'STATUS の行を追加'
    Assert-True ($keys -contains 'new.xlsx|T_ORDER!A5|行|削除') 'REMARKS の行を削除（旧 5 行目）'
    Assert-Equal 'T_ORDER!A5' (@($diffs | Where-Object { $_.Kind -eq '行' -and $_.Change -eq '削除' })[0].OldLocation) '削除は旧の場所'
    Assert-Equal 2 @($diffs | Where-Object Change -eq '移動').Count '順番が変わった行（ORDER_DATE と IX_02）'
    # No 列（連番）の振り直しは差分になるが、キー以外の列の値が並べ替えで「変更」にならない
    Assert-Equal 0 @($diffs | Where-Object { $_.Kind -eq '値' -and ($_.Old -match '^(ORDER_|IX_|CUSTOMER)' -or $_.New -match '^(ORDER_|IX_|CUSTOMER)') }).Count 'キーの値は変更にならない'
}

Test-Case 'Compare-Excel: 内容が同じまま場所が変わった行は「移動」として出す' {
    $dir = New-TestDir
    $base = @(1..10 | ForEach-Object { , @("項目$_", "説明$_") })
    $moved = New-Object System.Collections.Generic.List[object]
    foreach ($r in $base) { $moved.Add($r) }
    $block = @($moved[1], $moved[2])
    $moved.RemoveRange(1, 2)
    $moved.InsertRange(6, [object[]]$block)       # 項目2・項目3 を後ろへ移動
    New-TableBook -Path (Join-Path $dir 'old.xlsx') -Header @('項目', '説明') -Rows $base
    New-TableBook -Path (Join-Path $dir 'new.xlsx') -Header @('項目', '説明') -Rows $moved
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal @('移動', '移動') @($diffs | ForEach-Object { $_.Change }) ((Get-DiffKeys $diffs) -join ', ')
    Assert-Match ($diffs[0].Detail + $diffs[1].Detail) '項目[23]'
}

Test-Case 'Compare-Excel: 中身がよく似たシートの名前変更を見つけ、中身の差分も出す' {
    $dir = New-TestDir
    $rows = @(1..8 | ForEach-Object { , @("項目$_", "値$_") })
    $changed = @($rows | ForEach-Object { , @($_[0], $_[1]) })
    $changed[3] = @('項目4', '値4（改）')
    New-SheetsBook (Join-Path $dir 'old.xlsx') ([ordered]@{ 'メモ' = @(, @('項目', '値')) + $rows; '別' = @(@('A'), @('x')) })
    New-SheetsBook (Join-Path $dir 'new.xlsx') ([ordered]@{ 'メモ（改）' = @(, @('項目', '値')) + $changed; '別' = @(@('A'), @('x')) })
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal @('new.xlsx|メモ（改）!B5|値|変更', 'new.xlsx|メモ（改）|シート|名前変更') (Get-DiffKeys $diffs)
    Assert-Match (@($diffs | Where-Object Change -eq '名前変更')[0].Detail) 'メモ → メモ（改）'
    Assert-Equal 'メモ!B5' (@($diffs | Where-Object Kind -eq '値')[0].OldLocation) '旧の場所は旧のシート名'
}

Test-Case 'Compare-Excel: 列を挿入しても、右側の列が「変更」にならない' {
    $dir = New-TestDir
    $old = @(1..12 | ForEach-Object { , @("ID$_", "名前$_", "$_") })
    $new = @(1..12 | ForEach-Object { , @("ID$_", "区分$($_ % 3)", "名前$_", "$_") })
    $new[4] = @('ID5', '区分2', '名前5（改）', '5')
    New-TableBook -Path (Join-Path $dir 'old.xlsx') -Header @('ID', '名前', '数') -Rows $old
    New-TableBook -Path (Join-Path $dir 'new.xlsx') -Header @('ID', '区分', '名前', '数') -Rows $new
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal @('new.xlsx|Data!B1|列|追加', 'new.xlsx|Data!C6|値|変更') (Get-DiffKeys $diffs)
    Assert-Equal 'Data!B6' (@($diffs | Where-Object Kind -eq '値')[0].OldLocation) '旧の場所は旧の列'

    $naive = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx'); NoColumnAlign = $true }
    Assert-True ($naive.Count -gt 20) "列を対応付けない場合の差分: $($naive.Count)"
}

Test-Case 'Compare-Excel: 行の挿入で振り直された No 列は「連番の振り直し」1 件にまとめる' {
    $dir = New-TestDir
    $old = @(1..10 | ForEach-Object { , @("$_", "項目$_", "$($_ * 100)") })
    $new = New-Object System.Collections.Generic.List[object]
    foreach ($r in $old) { $new.Add(@($r[0], $r[1], $r[2])) }
    $new.Insert(4, @('5', '追加項目', '999'))     # 5 行目に挿入し、以降の No を 1 ずつ振り直す
    for ($i = 5; $i -lt $new.Count; $i++) { $new[$i][0] = "$($i + 1)" }
    # 金額がたまたま同じだけ増えた行（番号が連続しない）はまとめない
    $new[1][2] = '201'; $new[2][2] = '301'
    New-TableBook -Path (Join-Path $dir 'old.xlsx') -Header @('No', '項目', '金額') -Rows $old
    New-TableBook -Path (Join-Path $dir 'new.xlsx') -Header @('No', '項目', '金額') -Rows $new
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal @('new.xlsx|Data!A6|行|追加', 'new.xlsx|Data!A7:A12|連番|変更', 'new.xlsx|Data!C3|値|変更', 'new.xlsx|Data!C4|値|変更') (Get-DiffKeys $diffs)
    $renum = @($diffs | Where-Object Kind -eq '連番')[0]
    Assert-Equal '連番の振り直し: 5～10 → 6～11（6 個）' $renum.Detail
    Assert-Equal 'Data!A6:A11' $renum.OldLocation '旧の場所は旧の範囲'
}

Test-Case 'Compare-Excel: 改訂履歴のシートの No の振り直しも比べ、版情報に分類する（比較できないことにしない）' {
    $dir = New-TestDir
    $header = @('No', '日付', '内容')
    $old = @(, $header) + @(1..4 | ForEach-Object { , @("$_", "2026/09/0$_", "変更$_") })
    # 2 行目に追記し、以降の No を 1 ずつ振り直す
    $new = @(, $header) + @(, @('1', '2026/09/01', '変更1')) + @(, @('2', '2026/09/01', '追記')) + @(2..4 | ForEach-Object { , @("$($_ + 1)", "2026/09/0$_", "変更$_") })
    New-SheetsBook (Join-Path $dir 'old.xlsx') ([ordered]@{ '本文' = @(@('項目'), @('A')); '改訂履歴' = $old })
    New-SheetsBook (Join-Path $dir 'new.xlsx') ([ordered]@{ '本文' = @(@('項目'), @('B')); '改訂履歴' = $new })
    $diffs = @(& $CompareExcel -Old (Join-Path $dir 'old.xlsx') -New (Join-Path $dir 'new.xlsx') 6>$null -WarningVariable script:renumWarnings -WarningAction SilentlyContinue)
    Assert-Equal 0 @($script:renumWarnings).Count ('警告: ' + (@($script:renumWarnings) -join ' | '))
    Assert-Equal @('本文!A2|値|', '改訂履歴!A3|行|版情報', '改訂履歴!A4:A6|連番|版情報') @($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Tag })
}

Test-Case 'Compare-Excel: 長い文字列の変更は、変わった部分だけを [-削除-]{+追加+} で示す' {
    $dir = New-TestDir
    New-TableBook -Path (Join-Path $dir 'old.xlsx') -Header @('No', '説明') -Rows @(
        @('1', '受注情報を受注テーブルに登録する。登録時に受注番号を採番し、ステータスを「受付」に設定する。'),
        @('2', "SELECT ORDER_NO, CUSTOMER_CD FROM T_ORDER WHERE STATUS = '01'"),
        @('3', '短い'),
        @('4', 'まったく別の文章に書き換えた場合はどうなるかを確認する'))
    New-TableBook -Path (Join-Path $dir 'new.xlsx') -Header @('No', '説明') -Rows @(
        @('1', '受注情報を受注テーブルに更新する。登録時に受注番号を採番し、ステータスを「受付済」に設定する。'),
        @('2', "SELECT ORDER_NO, CUSTOMER_CD, ORDER_DATE FROM T_ORDER WHERE STATUS = '02'"),
        @('3', '長い'),
        @('4', '内容を全面的に見直して、新しい仕様として記述しなおしたもの'))
    $out = Join-Path $dir 'diff.xlsx'
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx'); OutXlsx = $out }
    $detail = @{}
    foreach ($d in $diffs) { $detail[$d.Cell] = $d.Detail }
    Assert-Equal '値: …情報を受注テーブルに[-登録-]{+更新+}する。登録時に受注番…、ステータスを「受付{+済+}」に設定する。' $detail['B2']
    # 英数字は語の単位で比べ、空白や区切りは変更の外に出す
    Assert-Match $detail['B3'] '_CD\{\+, ORDER_DATE\+\} FROM'
    Assert-Match $detail['B3'] "'\[-01-\]\{\+02\+\}'"
    Assert-Equal '値: 短い → 長い' $detail['B4'] '短い文字列は全体を示す'
    Assert-Match $detail['B5'] '^値: まったく別の.* → 内容を全面的に' 'ほとんど書き換えた場合は全体を示す'
    Assert-Equal '受注情報を受注テーブルに登録する。登録時に受注番号を採番し、ステータスを「受付」に設定する。' (@($diffs | Where-Object Cell -eq 'B2')[0].Old) 'Old は元の文字列のまま'

    # -OutXlsx では、変更前の削除した部分を取り消し線、変更後の追加した部分を太字にする
    $xml = Read-ZipEntryText $out 'xl/worksheets/sheet1.xml'
    Assert-Match $xml '<c r="G2"[^>]*><is>(?:(?!</c>).)*<rPr><strike/>(?:(?!</c>).)*<t xml:space="preserve">登録</t>'
    Assert-Match $xml '<c r="H2"[^>]*><is>(?:(?!</c>).)*<rPr><b/><u/>(?:(?!</c>).)*<t xml:space="preserve">更新</t>'
    Assert-Equal '受注情報を受注テーブルに更新する。登録時に受注番号を採番し、ステータスを「受付済」に設定する。' (Read-XlsxSheet -Path $out -Index 1).Rows[2]['H'] '文字列としては変更後の全体'
}

foreach ($variant in @('', 'sst')) {
    $label = '文字列をセルに直接持つブック'
    if ($variant) { $label = '共有文字列のブック' }
    $fmtDir = Join-Path $cmpDir 'format'
    if ($variant) { $fmtDir = Join-Path $fmtDir $variant }
    Test-Case "Compare-Excel: -CompareFormat で太字・塗りつぶし・部分書式・取り消し線の変更を、範囲にまとめて出す（$label）" {
        $diffs = Invoke-Compare @{ Old = (Join-Path $fmtDir 'old.xlsx'); New = (Join-Path $fmtDir 'new.xlsx'); CompareFormat = $true }
        $got = @($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Detail })
        Assert-Equal @(
            '画面項目!A2|行|行を追加: A:0 | B:受注ID | C:新規に追加した項目',
            '画面項目!B3|書式|書式: 太字 なし → あり（旧 B2）',
            '画面項目!A4:C4|書式|書式: 塗りつぶし 黄 → なし（旧 A3:C3）',
            '画面項目!C5|書式|書式: 部分書式 「正式名称」赤 → なし（旧 C4）',
            '画面項目!C6|値|値: 個人・法人の区分 → 個人・法人・団体の区分（旧 C5）',
            '画面項目!C8:C9|書式|書式: 取り消し線 なし → あり（旧 C7:C8）') $got
        $fill = @($diffs | Where-Object Location -eq '画面項目!A4:C4')[0]
        Assert-Equal '塗りつぶし 黄' $fill.Old
        Assert-Equal '標準' $fill.New
    }
}

Test-Case 'Compare-Excel: -CompareFormat を付けなければ、書式は取り消し線だけを比べる' {
    foreach ($dir in 'format', 'format/sst') {
        $fmtDir = Join-Path $cmpDir $dir
        $diffs = Invoke-Compare @{ Old = (Join-Path $fmtDir 'old.xlsx'); New = (Join-Path $fmtDir 'new.xlsx') }
        Assert-Equal @('A2|行|行を追加: A:0 | B:受注ID | C:新規に追加した項目', 'C6|値|値: 個人・法人の区分 → 個人・法人・団体の区分（旧 C5）', 'C8:C9|書式|書式: 取り消し線 なし → あり（旧 C7:C8）') @($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Cell, $_.Kind, $_.Detail }) $dir
    }
}

Test-Case 'Compare-Excel: 取り消し線は、空のセルでは出さず、文字列の一部だけのものと、消したものも出す' {
    $dir = New-TestDir
    $rows = @(@('No', '項目', '桁', '備考'), @('1', '受注番号', '10', '必須'), @('2', '旧コード', '', '廃止'), @('3', '数量', '5', ''), @('4', '備考欄', '200', ''))
    foreach ($v in 'old', 'new') {
        $path = Join-Path $dir "$v.xlsx"
        New-SheetsBook $path ([ordered]@{ '項目' = $rows })
        $styles = Read-ZipEntryText $path 'xl/styles.xml'
        $font = [regex]::Matches([regex]::Match($styles, '(?s)<fonts.*?</fonts>').Value, '<font>|<font ').Count
        $xf = [regex]::Matches([regex]::Match($styles, '(?s)<cellXfs.*?</cellXfs>').Value, '<xf ').Count
        $styles = $styles -replace '</fonts>', '<font><strike/><b/><sz val="11"/></font></fonts>' -replace '</cellXfs>', ('<xf numFmtId="0" fontId="{0}" fillId="0" borderId="0" applyFont="1"/></cellXfs>' -f $font) -replace '(<fonts[^>]*?) count="\d+"', '$1' -replace '(<cellXfs[^>]*?) count="\d+"', '$1'
        $xml = Read-ZipEntryText $path 'xl/worksheets/sheet1.xml'
        # 旧: 数量のセル。新: 旧コードの行（間の空のセルと、右の空のセルも）と、空の行と、備考欄の「欄」だけ
        $refs = @('B4')
        if ($v -eq 'new') { $refs = @('A3', 'B3', 'C3', 'D3') }
        foreach ($ref in $refs) { $xml = [regex]::Replace($xml, ('<c r="{0}"( s="\d+")?' -f $ref), ('<c r="{0}" s="{1}"' -f $ref, $xf)) }
        if ($v -eq 'new') {
            if ($xml -notmatch '<c r="C3"') { $xml = $xml -replace '(<c r="D3")', ('<c r="C3" s="{0}"/>$1' -f $xf) }
            $xml = $xml -replace '(<row r="3"[^>]*>.*?)</row>', ('$1<c r="E3" s="{0}"/><c r="F3" s="{0}"/></row>' -f $xf)
            $xml = $xml -replace '</sheetData>', ('<row r="9"><c r="A9" s="{0}"/><c r="B9" s="{0}"/></row></sheetData>' -f $xf)
            $xml = [regex]::Replace($xml, '<c r="B5"[^>]*>.*?</c>', '<c r="B5" t="inlineStr"><is><r><t>備考</t></r><r><rPr><strike/><color rgb="FFFF0000"/></rPr><t>欄</t></r></is></c>')
        }
        Set-TestZipParts $path @{ 'xl/styles.xml' = $styles; 'xl/worksheets/sheet1.xml' = $xml }
    }
    $o = Join-Path $dir 'old.xlsx'; $n = Join-Path $dir 'new.xlsx'
    $get = { param([hashtable] $Options) $found = Invoke-Compare $Options; @($found | ForEach-Object { '{0}|{1}|{2}' -f $_.Cell, $_.Kind, $_.Detail } | Sort-Object) }
    Assert-Equal @('A3:D3|書式|書式: 取り消し線 なし → あり', 'B4|書式|書式: 取り消し線 あり → なし', 'B5|書式|書式: 部分書式 なし → 「欄」取り消し線') (& $get @{ Old = $o; New = $n })
    Assert-Match ((& $get @{ Old = $o; New = $n; CompareFormat = $true }) -join ' ') 'A3:F3\|書式\|書式: 太字 なし → あり、取り消し線 なし → あり.*「欄」取り消し線・赤' '-CompareFormat では、ほかの書式も一緒に出す'
}

function Get-XlsxCellFill {
    #     xlsx のセルの塗りつぶしの色（rgb）を返す（塗りつぶしなしは ''）
    param([string] $Path, [string] $SheetPart, [string] $Ref)
    $sheet = Read-ZipEntryText $Path $SheetPart
    $m = [regex]::Match($sheet, ('<c r="{0}"[^>]*>' -f $Ref))
    if (-not $m.Success) { $m = [regex]::Match($sheet, ('<c r="{0}"[^>]*/>' -f $Ref)) }
    if (-not $m.Success) { return $null }
    $s = 0
    $sm = [regex]::Match($m.Value, '\ss="(\d+)"')
    if ($sm.Success) { $s = [int]$sm.Groups[1].Value }
    $styles = [xml](Read-ZipEntryText $Path 'xl/styles.xml')
    $ns = New-Object System.Xml.XmlNamespaceManager($styles.NameTable)
    $ns.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    $xf = $styles.SelectNodes('//x:cellXfs/x:xf', $ns)[$s]
    $fill = $styles.SelectNodes('//x:fills/x:fill', $ns)[[int]$xf.GetAttribute('fillId')]
    $fg = $fill.SelectSingleNode('x:patternFill/x:fgColor', $ns)
    if ($fg) { return $fg.GetAttribute('rgb') }
    return ''
}

function Test-XlsxWellFormed {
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

Test-Case 'Compare-Excel: -OutMarkedDir で、新のブックの写しの差分のセルに色とメッセージを付け、差分一覧を足す' {
    $outDir = Join-Path (New-TestDir) 'marked'
    $newPath = Join-Path $cmpDir 'v2/項目定義.xlsx'
    $hash = (Get-FileHash -LiteralPath $newPath).Hash
    $null = Invoke-Compare @{ Old = (Join-Path $cmpDir 'v1'); New = (Join-Path $cmpDir 'v2'); OutMarkedDir = $outDir }
    Assert-Equal @('項目定義.xlsx') @(Get-ChildItem -LiteralPath $outDir -File | ForEach-Object { $_.Name }) '差分のあったファイルだけ'
    Assert-Equal $hash (Get-FileHash -LiteralPath $newPath).Hash '元のファイルは変えない'
    $marked = Join-Path $outDir '項目定義.xlsx'
    Test-XlsxWellFormed $marked

    # 中身は新のブックと同じで、差分一覧のシートと、印のメッセージ（入力規則）が増えただけ
    $diffs = Invoke-Compare @{ Old = $newPath; New = $marked }
    Assert-Equal @('項目定義.xlsx|差分一覧|シート|追加') @(Get-DiffKeys $diffs | Where-Object { $_ -notlike '*|入力規則|追加' })
    Assert-Match @($diffs | Where-Object Kind -eq '入力規則')[0].New '^すべての値 / 入力時'

    # 色: 変更は黄、追加した行は緑、変わっていないセルはそのまま
    Assert-Equal 'FFFFEB9C' (Get-XlsxCellFill $marked 'xl/worksheets/sheet1.xml' 'C3') '変更した値'
    Assert-Equal 'FFFFEB9C' (Get-XlsxCellFill $marked 'xl/worksheets/sheet1.xml' 'C6') '変更した数式'
    foreach ($ref in @('A4', 'B4', 'C4')) { Assert-Equal 'FFC6EFCE' (Get-XlsxCellFill $marked 'xl/worksheets/sheet1.xml' $ref) "追加した行 $ref" }
    Assert-Equal '' (Get-XlsxCellFill $marked 'xl/worksheets/sheet1.xml' 'C2') '変わっていないセル'

    # セルを選ぶと変更前の値が出る（入力時メッセージ）
    $sheet = Read-ZipEntryText $marked 'xl/worksheets/sheet1.xml'
    Assert-Match $sheet '<dataValidation [^>]*promptTitle="変更" prompt="変更前の値: 8" sqref="C3"/>'
    Assert-Match $sheet '<dataValidation [^>]*prompt="追加した行" sqref="A4:C4"/>'
    Assert-Match $sheet '</sheetData><dataValidations count="3">.*</dataValidations><pageMargins' '入力規則はスキーマの順序どおりの位置'

    # 差分一覧: この写しの中のセルへのリンク。削除した行は旧の場所を示し、リンクにしない
    $list = Read-XlsxSheet -Path $marked -Index 3
    Assert-Equal '差分一覧' $list.Sheets[2]
    $byLoc = @{}
    foreach ($r in 2..$list.Rows.Count) { $byLoc[$list.Rows[$r]['A']] = $r }
    Assert-True ($byLoc.ContainsKey('旧: 項目定義!A5')) '削除した行は「旧: 」を付ける'
    $link = @($list.Links | Where-Object { $_.Ref -eq "A$($byLoc['項目定義!C3'])" })[0]
    Assert-Equal "'項目定義'!C3" $link.Location
    Assert-Equal 0 @($list.Links | Where-Object { $_.Ref -eq "A$($byLoc['旧: 項目定義!A5'])" }).Count '削除した行はリンクなし'
}

Test-Case 'Compare-Excel: -OutMarkedDir で、値を消したセルは空のセルを作って印を付け、既存の入力規則とは重ねない' {
    $dir = New-TestDir
    New-TableBook -Path (Join-Path $dir 'old.xlsx') -Header @('ID', '名前', '備考') -Rows @(@('1', '受注', 'メモ1'), @('2', '顧客', 'メモ2'), @('3', '商品', 'メモ3'))
    New-TableBook -Path (Join-Path $dir 'new.xlsx') -Header @('ID', '名前', '備考') -Rows @(@('1', '受注（改）', 'メモ1'), @('2', '顧客', ''), @('3', '商品', 'メモ3'))
    # 新のブックの B2:B3 に、既存の入力規則（リスト）を付けておく
    $newPath = Join-Path $dir 'new.xlsx'
    $fs = [System.IO.File]::Open($newPath, [System.IO.FileMode]::Open)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Update)
        $entry = $zip.GetEntry('xl/worksheets/sheet1.xml')
        $sr = New-Object System.IO.StreamReader($entry.Open())
        $xml = $sr.ReadToEnd(); $sr.Dispose()
        $xml = $xml.Replace('<pageMargins', '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="B2:B3"><formula1>"受注,顧客"</formula1></dataValidation></dataValidations><pageMargins')
        $entry.Delete()
        $sw = New-Object System.IO.StreamWriter($zip.CreateEntry('xl/worksheets/sheet1.xml').Open())
        $sw.Write($xml); $sw.Dispose()
        $zip.Dispose()
    }
    finally { $fs.Dispose() }

    $outDir = Join-Path $dir 'marked'
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = $newPath; OutMarkedDir = $outDir }
    Assert-Equal (@('new.xlsx|Data!B2:B3|入力規則|追加', 'new.xlsx|Data!B2|値|変更', 'new.xlsx|Data!C3|値|削除') | Sort-Object) (Get-DiffKeys $diffs)
    $marked = Join-Path $outDir 'new.xlsx'
    Test-XlsxWellFormed $marked
    $sheet = Read-ZipEntryText $marked 'xl/worksheets/sheet1.xml'
    # 値を消したセル C3 は XML に無いので作る（B3 の後ろ）
    Assert-Match $sheet '<c r="B3"[^>]*>(?:(?!</row>).)*</c><c r="C3" s="\d+"/></row>'
    Assert-Equal 'FFFFC7CE' (Get-XlsxCellFill $marked 'xl/worksheets/sheet1.xml' 'C3') '値を消したセルは赤'
    Assert-Equal 'FFFFEB9C' (Get-XlsxCellFill $marked 'xl/worksheets/sheet1.xml' 'B2') '既存の入力規則のあるセルも色は付ける'
    Assert-Match $sheet '<dataValidations count="2"><dataValidation type="list"[^>]*sqref="B2:B3">.*</dataValidation><dataValidation [^>]*prompt="削除した値: メモ2" sqref="C3"/></dataValidations>' '既存の入力規則のあるセル（B2）にはメッセージを付けない'
}

function New-HistoryBooks {
    #     改訂履歴とテーブル定義のブックを旧・新で作る（-CheckHistory のテスト用）
    param([string] $Dir, $NewHistory, [string] $HistoryName = '改訂履歴', [switch] $AddSheet)
    $table = @(@('No', '論理名', '物理名', '桁数'), @('1', '受注番号', 'ORDER_NO', '12'), @('2', '顧客コード', 'CUSTOMER_CD', '8'), @('3', '合計金額', 'TOTAL_AMOUNT', '9'))
    $newTable = @(@('No', '論理名', '物理名', '桁数'), @('1', '受注番号', 'ORDER_NO', '12'), @('2', '顧客コード', 'CUSTOMER_CD', '8'), @('3', '合計金額', 'TOTAL_AMOUNT', '11'), @('4', '配送時間帯', 'DELIVERY_TIME_KBN', '2'))
    $oldSheets = [ordered]@{}
    $newSheets = [ordered]@{}
    $oldSheets[$HistoryName] = @(@('版', '日付', '内容'), @('1.0', '2026/10/01', '新規作成'))
    $newSheets[$HistoryName] = @(@('版', '日付', '内容'), @('1.0', '2026/10/01', '新規作成')) + $NewHistory
    $oldSheets['T_ORDER'] = $table
    $newSheets['T_ORDER'] = $newTable
    if ($AddSheet) { $newSheets['T_ITEM'] = @(@('No', '論理名'), @('1', '商品コード')) }
    New-SheetsBook (Join-Path $Dir 'old.xlsx') $oldSheets
    New-SheetsBook (Join-Path $Dir 'new.xlsx') $newSheets
}

Test-Case 'Compare-Excel: -CheckHistory で、改訂履歴に書かれていない変更を下書きとともに知らせる' {
    $dir = New-TestDir
    New-HistoryBooks $dir @(, @('1.1', '2026/10/12', '配送時間帯（DELIVERY_TIME_KBN）を追加')) -AddSheet
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx'); CheckHistory = $true }
    $found = @($diffs | Where-Object Kind -eq '改訂履歴')
    Assert-Equal @(
        'T_ORDER!D4|改訂履歴に記載が見当たりません: T_ORDER 合計金額（TOTAL_AMOUNT）: 桁数を 9 → 11 に変更',
        'T_ITEM|改訂履歴に記載が見当たりません: T_ITEM: シートを追加') @($found | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Detail })
    Assert-Equal 'T_ORDER 合計金額（TOTAL_AMOUNT）: 桁数を 9 → 11 に変更' $found[0].New '下書きは New に入れる'
    # 書かれている変更（DELIVERY_TIME_KBN の行の追加）は知らせない。全角・半角は区別しない
    $dir2 = New-TestDir
    New-HistoryBooks $dir2 @(@('1.1', '2026/10/12', '配送時間帯（ＤＥＬＩＶＥＲＹ＿ＴＩＭＥ＿ＫＢＮ）を追加'), @('', '', '合計金額の桁数を 11 に変更'))
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir2 'old.xlsx'); New = (Join-Path $dir2 'new.xlsx'); CheckHistory = $true }
    Assert-Equal 0 @($diffs | Where-Object Kind -eq '改訂履歴').Count (@($diffs | ForEach-Object { $_.Detail }) -join ' / ')
}

Test-Case 'Compare-Excel: -CheckHistory で、改訂履歴の追記漏れや改訂履歴のシートが無いことを知らせる' {
    $dir = New-TestDir
    New-HistoryBooks $dir @()
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx'); CheckHistory = $true }
    Assert-Equal @('改訂履歴|改訂履歴に追記がありません（ほかのシートの変更: 2 件）') @($diffs | Where-Object Kind -eq '改訂履歴' | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Detail })

    # シート名「履歴」は既定の名前に一致しないので、改訂履歴のシートが無い扱い。-HistorySheet で指定できる
    $dir2 = New-TestDir
    New-HistoryBooks $dir2 @() -HistoryName '履歴'
    $old2 = Join-Path $dir2 'old.xlsx'; $new2 = Join-Path $dir2 'new.xlsx'
    $diffs = Invoke-Compare @{ Old = $old2; New = $new2; CheckHistory = $true }
    Assert-Match (@($diffs | Where-Object Kind -eq '改訂履歴')[0].Detail) '改訂履歴のシートが見つかりません'
    $diffs = Invoke-Compare @{ Old = $old2; New = $new2; CheckHistory = $true; HistorySheet = '^履歴$' }
    Assert-Match (@($diffs | Where-Object Kind -eq '改訂履歴')[0].Detail) '改訂履歴に追記がありません'
    # -CheckHistory を付けなければ確かめない
    $diffs = Invoke-Compare @{ Old = $old2; New = $new2 }
    Assert-Equal 0 @($diffs | Where-Object Kind -eq '改訂履歴').Count
}

Test-Case 'Compare-Excel: -OutHistory で、変更した行ごとの改訂履歴の下書きを CSV に保存する（版数・更新日などの欄は除く）' {
    $dir = New-TestDir
    # 表紙の版数・更新日（版を上げるたびに変わる欄）と、改訂履歴のシートの変更は下書きに入れない
    $old = Join-Path $dir 'old.xlsx'; $new = Join-Path $dir 'new.xlsx'
    New-SheetsBook $old ([ordered]@{ '表紙' = @(@('項目', '値'), @('版数', '1.0'), @('更新日', '2026/10/01'), @('システム名', '受注管理')); '改訂履歴' = @(@('版', '日付', '内容'), @('1.0', '2026/10/01', '新規作成')); 'T_ORDER' = @(@('No', '論理名', '物理名', '桁数'), @('1', '受注番号', 'ORDER_NO', '12'), @('2', '合計金額', 'TOTAL_AMOUNT', '9')) })
    New-SheetsBook $new ([ordered]@{ '表紙' = @(@('項目', '値'), @('版数', '1.1'), @('更新日', '2026/10/12'), @('システム名', '販売管理')); '改訂履歴' = @(@('版', '日付', '内容'), @('1.0', '2026/10/01', '新規作成'), @('1.1', '2026/10/12', '')); 'T_ORDER' = @(@('No', '論理名', '物理名', '桁数'), @('1', '受注番号', 'ORDER_NO', '12'), @('2', '合計金額', 'TOTAL_AMOUNT', '11'), @('3', '配送時間帯', 'DELIVERY_TIME_KBN', '2')); 'T_ITEM' = @(@('No', '論理名'), @('1', '商品コード')) })
    $csv = Join-Path $dir 'history.csv'
    $null = Invoke-Compare @{ Old = $old; New = $new; OutHistory = $csv }
    $rows = @(Import-Csv -LiteralPath $csv -Encoding UTF8)
    Assert-Equal @(
        'new.xlsx|表紙|システム名を 受注管理 → 販売管理 に変更|表紙!B4',
        'new.xlsx|T_ORDER|合計金額（TOTAL_AMOUNT）: 桁数を 9 → 11 に変更|T_ORDER!D3',
        'new.xlsx|T_ORDER|配送時間帯（DELIVERY_TIME_KBN）: 行を追加|T_ORDER!A4',
        'new.xlsx|T_ITEM|シートを追加|T_ITEM') @($rows | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.'ファイル', $_.'改訂箇所', $_.'改訂内容', $_.'場所' })
    Assert-Equal 'EF-BB-BF' ([System.BitConverter]::ToString([System.IO.File]::ReadAllBytes($csv), 0, 3)) 'BOM 付き'
}

Test-Case 'Compare-Excel: フォルダどうしでは、版数だけが違う名前のファイルを同じファイルとして比べる' {
    $dir = New-TestDir
    $oldDir = Join-Path $dir 'v1.0'; $newDir = Join-Path $dir 'v1.1'
    $null = New-Item -ItemType Directory -Path $oldDir, $newDir
    New-TableBook (Join-Path $oldDir 'DD03_テーブル定義書_v1.0.xlsx') @('論理名', '物理名', '桁数') @(, @('受注番号', 'ORDER_NO', '10'))
    New-TableBook (Join-Path $newDir 'DD03_テーブル定義書_v1.1.xlsx') @('論理名', '物理名', '桁数') @(, @('受注番号', 'ORDER_NO', '12'))
    New-TableBook (Join-Path $newDir 'DD04_コード定義書_v1.0.xlsx') @('区分', '名称') @(, @('C001', '受注区分'))
    $csv = Join-Path $dir 'history.csv'
    $diffs = Invoke-Compare @{ Old = $oldDir; New = $newDir; OutHistory = $csv }
    Assert-Equal @('DD03_テーブル定義書_v1.1.xlsx|Data!C2|値|変更', 'DD04_コード定義書_v1.0.xlsx||ファイル|追加') (Get-DiffKeys $diffs)
    Assert-Equal @('DD03_テーブル定義書_v1.1.xlsx|Data|受注番号（ORDER_NO）: 桁数を 10 → 12 に変更', 'DD04_コード定義書_v1.0.xlsx|全体|新規作成') @(Import-Csv -LiteralPath $csv -Encoding UTF8 | ForEach-Object { '{0}|{1}|{2}' -f $_.'ファイル', $_.'改訂箇所', $_.'改訂内容' })
}

Test-Case 'Compare-Excel: フォルダどうしで、名前や場所の変わったファイルは、中身の似ているものどうしを比べる（別の設計書は組にしない）' {
    $dir = New-TestDir
    $old = Join-Path $dir 'v1'; $new = Join-Path $dir 'v2'
    $null = New-Item -ItemType Directory -Path $old, $new, (Join-Path $new '一覧')
    $header = @('論理名', '物理名', '型', '桁数', '備考')
    $orders = { param($Word, $Size) @(@("${Word}番号", 'ORDER_NO', 'CHAR', $Size, "${Word}を特定する番号"), @("${Word}日", 'ORDER_DATE', 'DATE', '', "${Word}を受け付けた日付"), @('顧客コード', 'CUSTOMER_CD', 'CHAR', '8', '顧客マスタに登録されたコード'), @('納品先住所', 'DELIVERY_ADDRESS', 'VARCHAR', '200', '出荷指示に印字する住所')) }
    $stocks = @(@('倉庫コード', 'WAREHOUSE_CD', 'CHAR', '4', '在庫を保管する倉庫'), @('在庫数量', 'STOCK_QUANTITY', 'NUMBER', '9', '引き当て前の数量'), @('棚番', 'SHELF_NO', 'CHAR', '6', '棚卸しで使う棚の番号'))
    New-TableBook (Join-Path $old 'TBL001_受注.xlsx') $header (& $orders '受注' '10')
    New-TableBook (Join-Path $new 'TBL001_販売.xlsx') $header (& $orders '販売' '12')                    # 名前と中身
    New-TableBook (Join-Path $old 'TBL002_在庫.xlsx') $header $stocks
    Copy-Item -LiteralPath (Join-Path $old 'TBL002_在庫.xlsx') -Destination (Join-Path $new '一覧')       # 場所だけ
    New-TableBook (Join-Path $old 'TBL003_請求.xlsx') $header @(@('請求番号', 'BILLING_NO', 'CHAR', '10', '請求書に印字する番号'), @('締め日', 'CLOSING_DATE', 'DATE', '', '月末に締める日付'))
    New-TableBook (Join-Path $new 'TBL009_社員.xlsx') $header @(@('社員番号', 'EMPLOYEE_NO', 'CHAR', '7', '人事システムの番号'), @('所属部署', 'DEPARTMENT', 'VARCHAR', '40', '兼務の部署は含めない'))
    New-WordDoc (Join-Path $old '手順書.docx') @('受注の登録手順', '一覧画面で新規登録のボタンを押し、顧客コードと納品先住所を入力します。', '登録のボタンを押すと、出荷指示を作成します。')
    New-WordDoc (Join-Path $new '操作手順.docx') @('受注の登録手順', '一覧画面で新規登録のボタンを押し、顧客コードと納品先住所を入力します。', '保存のボタンを押すと、出荷指示を作成します。')
    [System.IO.File]::WriteAllText((Join-Path $old '説明.pdf'), 'pdf の中身'); [System.IO.File]::WriteAllText((Join-Path $new '説明書.pdf'), 'pdf の中身')
    $out = Join-Path $dir '結果.xlsx'; $html = Join-Path $dir 'diff.html'; $csv = Join-Path $dir 'history.csv'
    $text = Get-HostText { $script:d = @(& $CompareExcel -Old $old -New $new -OutXlsx $out -OutHtml $html -OutHistory $csv) }
    $moved = '一覧{0}TBL002_在庫.xlsx' -f [System.IO.Path]::DirectorySeparatorChar
    $files = @($script:d | Where-Object Kind -eq 'ファイル' | ForEach-Object { '{0}|{1}|{2}' -f $_.Change, $_.Old, $_.New } | Sort-Object)
    Assert-Equal @(@('削除|TBL003_請求.xlsx|', '追加||TBL009_社員.xlsx', '名前変更|TBL001_受注.xlsx|TBL001_販売.xlsx', '名前変更|手順書.docx|操作手順.docx', '名前変更|説明.pdf|説明書.pdf', "移動|TBL002_在庫.xlsx|$moved") | Sort-Object) $files
    $size = @($script:d | Where-Object { $_.File -eq 'TBL001_販売.xlsx' -and $_.Old -eq '10' })
    Assert-Equal '値|変更|12' (($size | ForEach-Object { '{0}|{1}|{2}' -f $_.Kind, $_.Change, $_.New }) -join ',') '名前が変わっても、中のセルの違いが出る'
    Assert-Equal '本文!A3' (@($script:d | Where-Object { $_.File -eq '操作手順.docx' -and $_.Kind -eq '値' } | ForEach-Object Location) -join ',')
    foreach ($part in '6 ファイル: ', '差分あり 2', '名前変更 1', '移動 1', '追加 1', '削除 1') { Assert-Match $text $part }
    Assert-Match $text '名前か場所が変わったとみなして、前のファイルと比べました（4 件）: '
    $summary = Read-XlsxSheet -Path $out -Index 2
    $state = @{}
    foreach ($r in 2..$summary.Rows.Count) { $state[$summary.Rows[$r]['A']] = $summary.Rows[$r]['B'] }
    Assert-Equal '差分あり|移動|名前変更|削除|追加' (@('TBL001_販売.xlsx', $moved, '説明書.pdf', 'TBL003_請求.xlsx', 'TBL009_社員.xlsx' | ForEach-Object { $state[$_] }) -join '|')
    $data = [regex]::Match([System.IO.File]::ReadAllText($html), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    $file = @($data.files | Where-Object { $_.name -eq 'TBL001_販売.xlsx' })[0]
    Assert-Equal '差分あり|1|ファイル名を変更: TBL001_受注.xlsx → TBL001_販売.xlsx' ('{0}|{1}|{2}' -f $file.state, @($file.sheets).Count, $file.diffs[0].d)
    $drafts = @(Import-Csv -LiteralPath $csv -Encoding UTF8 | Where-Object { $_.'改訂箇所' -eq '全体' } | ForEach-Object { '{0}|{1}' -f $_.'ファイル', $_.'改訂内容' })
    Assert-True ($drafts -contains 'TBL001_販売.xlsx|ファイル名を変更（旧: TBL001_受注.xlsx）') ($drafts -join ' / ')
    Assert-True ($drafts -contains "$moved|ファイルの場所を変更（旧: TBL002_在庫.xlsx）") ($drafts -join ' / ')
}

Test-Case 'Compare-Excel: 名前の中の ID が違うファイルは、中身がほとんど同じときだけ組にする。同じ中身がいくつもあれば、名前の近いものを組にする' {
    $dir = New-TestDir
    $header = @('項目名', '項目ID', '必須', '説明')
    $rows = { param($Last) @(@('受注番号', 'orderNo', '○', '一覧で選んだ受注の番号を表示する'), @('顧客名', 'customerName', '○', '顧客マスタから取得した名称を表示する'), @('合計金額', 'totalAmount', '', '明細の金額を合計して表示する'), $Last) }
    foreach ($v in 'v1', 'v2') { $null = New-Item -ItemType Directory -Path (Join-Path $dir $v) }
    New-TableBook (Join-Path $dir 'v1/SCR001_受注詳細.xlsx') $header (& $rows @('備考', 'remarks', '', '納品のときの注意を入力する'))
    New-TableBook (Join-Path $dir 'v2/SCR002_受注取消.xlsx') $header (& $rows @('取消理由', 'cancelReason', '○', '取り消す理由を選ぶ'))
    foreach ($n in '甲', '乙') {
        New-TableBook (Join-Path $dir "v1/ひな形_$n.xlsx") $header (& $rows @('空', 'blank', '', 'ひな形のまま'))
        New-TableBook (Join-Path $dir "v2/新しいひな形_$n.xlsx") $header (& $rows @('空', 'blank', '', 'ひな形のまま'))
    }
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2') }
    Assert-Equal @(@('削除|SCR001_受注詳細.xlsx|', '追加||SCR002_受注取消.xlsx', '名前変更|ひな形_甲.xlsx|新しいひな形_甲.xlsx', '名前変更|ひな形_乙.xlsx|新しいひな形_乙.xlsx') | Sort-Object) @($d | ForEach-Object { '{0}|{1}|{2}' -f $_.Change, $_.Old, $_.New } | Sort-Object)
}

Test-Case 'Compare-Excel: フォルダに同じ文書の版が複数あれば、いちばん新しい版と比べ、古い版は比べない（版を上げたあとの作業中のフォルダ）' {
    # 納品した v1.0 と、v1.0 のファイルを直してから版を上げた作業中のフォルダ（v1.0 は新しい内容のまま残っている）
    $dir = New-TestDir
    $delivered = Join-Path $dir '納品/v1.0'; $work = Join-Path $dir '設計書'
    $null = New-Item -ItemType Directory -Path $delivered, $work
    $book = {
        param([string] $Path, [string] $Version, [bool] $Changed)
        $rows = @(@('No', '項目名', '桁数'), @('1', '受注番号', '10'))
        $history = @(@('版数', '改訂内容'), @('1.0', '新規作成'))
        if ($Changed) { $rows += , @('2', '顧客名', '40') }
        if ($Version -eq '1.1') { $history += , @('1.1', '顧客名を追加') }
        New-SheetsBook $Path ([ordered]@{ '表紙' = @(@('版数', $Version), @('更新日', '2026/10/01')); '画面項目定義' = $rows; '改訂履歴' = $history })
    }
    & $book (Join-Path $delivered '画面設計書_v1.0.xlsx') '1.0' $false
    & $book (Join-Path $work '画面設計書_v1.0.xlsx') '1.0' $true
    & $book (Join-Path $work '画面設計書_v1.1.xlsx') '1.1' $true
    New-TableBook (Join-Path $delivered 'コード定義書_v1.0.xlsx') @('区分', '名称') @(, @('C001', '受注区分'))
    New-TableBook (Join-Path $work 'コード定義書_v1.0.xlsx') @('区分', '名称') @(, @('C001', '受注区分'))
    $out = Join-Path $dir 'diff.xlsx'
    $text = Get-HostText { $script:d = @(& $CompareExcel $delivered $work -CheckHistory -OutXlsx $out) }
    Assert-Equal @('画面設計書_v1.1.xlsx|画面項目定義!A3|行|追加') @($script:d | Where-Object { -not $_.Tag } | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.File, $_.Location, $_.Kind, $_.Change }) '納品した v1.0 と新しい版 v1.1 を比べる（古い版を前の版と比べて「記載なし」、新しい版を「追加」にしない）'
    Assert-Match $text '3 ファイル: 同じ 1 / 差分あり 1 / 古い版 1 /'
    Assert-Match $text '新のフォルダに、同じ文書の版が複数あります。いちばん新しい版を比べ、古い版 1 件は比べません.*画面設計書_v1\.0\.xlsx（新しい版: 画面設計書_v1\.1\.xlsx）'
    $files = Read-XlsxSheet -Path $out -Index 2
    Assert-True (@($files.Rows.Values | Where-Object { $_['A'] -eq '画面設計書_v1.0.xlsx' -and $_['B'] -eq '古い版' }).Count -eq 1) 'ファイル別のシートに「古い版」'

    # 両方のフォルダに古い版があれば 1 行にする。古い版の無いフォルダどうしは、これまでどおり
    $text = Get-HostText { $script:d = @(& $CompareExcel $work $work) }
    Assert-Match $text '3 ファイル: 同じ 2 / 古い版 1 /'
    $text = Get-HostText { $script:d = @(& $CompareExcel $delivered $delivered) }
    Assert-NotMatch $text '古い版'

    # 版を続けて比べると（作業中のフォルダ 1 つ）、版情報のほかに違いの無い版を、前の版の上書きの疑いとして知らせる（-Ignore 版情報 でも）
    foreach ($ignore in @(@(), @('版情報'))) {
        $options = @{ Versions = @($work) }
        if ($ignore) { $options['Ignore'] = $ignore }
        $text = Get-HostText { $null = & $CompareExcel @options }
        Assert-Match $text '版情報（表紙の版数・改訂履歴など）のほかに違いの無い版があります。前の版のファイルが新しい内容で上書きされていませんか.*画面設計書_v1\.0\.xlsx → 画面設計書_v1\.1\.xlsx' "-Ignore $ignore"
    }
    $text = Get-HostText { $null = & $CompareExcel -Versions (Join-Path $delivered '画面設計書_v1.0.xlsx'), (Join-Path $work '画面設計書_v1.1.xlsx') }
    Assert-NotMatch $text '上書き' '中身も変えた版は知らせない'
}

Test-Case 'Compare-Excel: 比べるフォルダの中に前に保存した結果（-OutMarkedDir の写し・-OutXlsx）は比べない' {
    $dir = New-TestDir
    $old = Join-Path $dir 'old'; $new = Join-Path $dir 'new'
    $null = New-Item -ItemType Directory -Path $old, $new
    New-TableBook (Join-Path $old '画面設計書.xlsx') @('項目', '桁数') @(, @('受注番号', '10'))
    New-TableBook (Join-Path $new '画面設計書.xlsx') @('項目', '桁数') @(, @('受注番号', '12'))
    # 「差分一覧」のシートが途中にあるだけの設計書は比べる
    New-SheetsBook (Join-Path $new '変更管理.xlsx') ([ordered]@{ '差分一覧' = @(@('No', '内容'), @('1', '桁数の変更')); '表紙' = @(@('版数', '1.0'), @('更新日', '2026/10/01')) })
    $null = Invoke-Compare @{ Old = $old; New = $new; OutMarkedDir = (Join-Path $new '差分の印'); OutXlsx = (Join-Path $new '差分.xlsx') }
    Assert-True (Test-Path -LiteralPath (Join-Path $new '差分の印/画面設計書.xlsx')) '印を付けた写し'
    $text = Get-HostText { $script:d = @(& $CompareExcel $old $new) }
    Assert-Equal @(@('画面設計書.xlsx|Data!B2|値|変更', '変更管理.xlsx||ファイル|追加') | Sort-Object) (Get-DiffKeys $script:d)
    Assert-Match $text 'このツールが前に保存した結果（印を付けた写し・差分の一覧）2 件は比べません'
    Assert-Match $text '2 ファイル:'
}

Test-Case 'Compare-Excel: -OutHtml で、シートの値・列幅・結合セルと差分を入れた、差分を見る HTML を保存する' {
    $dir = New-TestDir
    $out = Join-Path $dir '差分.html'
    $null = Invoke-Compare @{ Old = (Join-Path $cmpDir 'v1'); New = (Join-Path $cmpDir 'v2'); OutHtml = $out }
    $html = [System.IO.File]::ReadAllText($out)
    Assert-True ($html.Contains('<title>Excel の差分</title>')) 'ひな形の HTML'
    $m = [regex]::Match($html, 'var DATA = (\{.*?\});\r?\n')
    Assert-True $m.Success 'データ（JSON）が入っている'
    Assert-True (-not $m.Groups[1].Value.Contains('<')) 'データの中の < は逃がす（</script> で HTML が壊れないように）'
    Assert-Equal 1 ([regex]::Matches($html, '"files":\[').Count) 'データは 1 か所だけに入れる'
    Assert-True ($html.Contains('id="saveCsv"') -and $html.Contains('指摘内容')) '差分のレビュー（確認・指摘を CSV に保存）'
    Assert-True ($html.Contains('id="saveNotes"') -and $html.Contains('id="loadNotes"')) 'レビューの記録の書き出し・読み込み'
    Assert-True ($html.Contains('id="navchanged"')) 'フォルダどうしでは、差分のあるファイルだけを一覧に出せる'
    $data = $m.Groups[1].Value | ConvertFrom-Json
    Assert-Equal @('同じ.xlsx|同じ|0', '追加された.xlsx|追加|1', '項目定義.xlsx|差分あり|7', '削除された.xlsx|削除|1') @($data.files | ForEach-Object { '{0}|{1}|{2}' -f $_.name, $_.state, $_.count })
    $file = @($data.files | Where-Object name -eq '項目定義.xlsx')[0]
    Assert-Equal @('項目定義|項目定義', '変更履歴|', '|旧メモ') @($file.sheets | ForEach-Object { '{0}|{1}' -f $_.name, $_.oldName }) '追加・削除したシートも並べる'
    $sheet = $file.sheets[0]
    Assert-Equal '10|8' ('{0}|{1}' -f $sheet.new.c.'3,3', $sheet.oldSheet.c.'3,3') '新と旧の値（行,列 → 文字）'
    Assert-Equal '=SUM(C2:C5)' $sheet.new.c.'6,3' '値の無い数式のセルは数式を表示する'
    Assert-True ($sheet.new.rows -ge 6 -and $sheet.new.cols -ge 3) ('{0} 行 {1} 列' -f $sheet.new.rows, $sheet.new.cols)
    $row = @($file.diffs | Where-Object { $_.k -eq '行' -and $_.ch -eq '削除' })[0]
    Assert-Equal '|A5' ('{0}|{1}' -f $row.nc, $row.oc) '削除した行は旧の行だけを持つ'
    Assert-True ($null -eq $data.files[0].sheets -or @($data.files[0].sheets).Count -eq 0) '同じファイルのシートは入れない'
}

Test-Case 'Compare-Excel: -OutHtml は、設計書の列幅と結合セルを入れる' {
    $dir = New-TestDir
    $design = Join-Path $script:RepoRoot 'docs/design-sample/DD05_メッセージ一覧.xlsx'
    $new = Join-Path $dir 'DD05_メッセージ一覧.xlsx'
    Copy-Item -LiteralPath $design -Destination $new
    $null = & (Join-Path $script:ToolsDir 'Replace-Excel.ps1') -Pattern '日付の形式が正しくありません' -Replacement '日付の形式が違います' -SimpleMatch -Path $new -Force 6>$null
    $out = Join-Path $dir 'diff.html'
    $null = Invoke-Compare @{ Old = $design; New = $new; OutHtml = $out }
    $data = [regex]::Match([System.IO.File]::ReadAllText($out), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    $sheet = @($data.files[0].sheets | Where-Object name -eq 'メッセージ一覧')[0]
    Assert-True (@($sheet.new.m).Count -gt 0) '結合セル'
    Assert-True (@($sheet.new.w.PSObject.Properties).Count -gt 0) '列幅'
    Assert-Equal 'K9' @($data.files[0].diffs)[0].nc
    Assert-Throws { & $CompareExcel $design $new -OutHtml (Join-Path $dir 'diff.txt') 6>$null } '拡張子は .html'
}

Test-Case 'Compare-Excel: -OutHtml は、左右に並べてそろえるための行・列の対応と、範囲の差分の場所を入れる' {
    $dir = New-TestDir
    $old = @(1..10 | ForEach-Object { , @("$_", "項目$_", "$($_ * 100)") })
    $new = New-Object System.Collections.Generic.List[object]
    foreach ($r in $old) { $new.Add(@($r[0], "区分$($r[0] % 3)", $r[1], $r[2])) }
    $new.RemoveAt(7)                                    # 項目8 を削除
    $new.Insert(4, @('5', '区分9', '追加項目', '999'))   # 5 番目に挿入し、No を振り直す
    for ($i = 0; $i -lt $new.Count; $i++) { $new[$i][0] = "$($i + 1)" }
    New-TableBook -Path (Join-Path $dir 'old.xlsx') -Header @('No', '項目', '金額') -Rows $old
    New-TableBook -Path (Join-Path $dir 'new.xlsx') -Header @('No', '区分', '項目', '金額') -Rows $new
    $out = Join-Path $dir 'diff.html'
    $null = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx'); OutHtml = $out }
    $data = [regex]::Match([System.IO.File]::ReadAllText($out), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    $sheet = $data.files[0].sheets[0]
    # 追加した新の 6 行目と、削除した旧の 9 行目は対応が無い
    Assert-Equal '1-1 2-2 3-3 4-4 5-5 6-7 7-8 8-9 10-10 11-11' ((@($sheet.rp) | Sort-Object { $_[0] } | ForEach-Object { '{0}-{1}' -f $_[0], $_[1] }) -join ' ') '行の対応（旧-新）'
    Assert-Equal '1-1 2-3 3-4' ((@($sheet.cp) | Sort-Object { $_[0] } | ForEach-Object { '{0}-{1}' -f $_[0], $_[1] }) -join ' ') '列の対応（挿入した B 列は無し）'
    $renum = @($data.files[0].diffs | Where-Object k -eq '連番')[0]
    Assert-Equal 'A7:A9|A6:A8' ('{0}|{1}' -f $renum.nc, $renum.oc) '連番の振り直しは範囲で色を付ける'

    # 列の挿入が無いシートは列の対応を入れない（同じ列どうしで並べる）
    $null = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'old.xlsx'); OutHtml = $out }
    New-TableBook -Path (Join-Path $dir 'new2.xlsx') -Header @('No', '項目', '金額') -Rows @($old | Select-Object -First 9)
    $null = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new2.xlsx'); OutHtml = $out }
    $sheet = ([regex]::Match([System.IO.File]::ReadAllText($out), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json).files[0].sheets[0]
    Assert-True ($null -eq $sheet.PSObject.Properties['cp']) '列の対応なし'
    Assert-Equal 10 @($sheet.rp).Count
}

Test-Case 'Compare-Excel: -OutHtml は、行の高さ・非表示の行と、図形の位置と文字を入れる' {
    $dir = New-TestDir
    $old = Join-Path $dir 'old.xlsx'; $new = Join-Path $dir 'new.xlsx'
    foreach ($p in @($old, $new)) {
        Copy-Item -LiteralPath (Join-Path $script:Fixtures 'grep/sample.xlsx') -Destination $p
        Edit-ZipText $p 'xl/worksheets/sheet1.xml' { param($t) $t -replace '(<row r="3"[^>]*?) hidden="false"', '$1 hidden="true"' }
    }
    $null = & (Join-Path $script:ToolsDir 'Replace-Excel.ps1') -Pattern 'TODO 図形内' -Replacement '済 図形内' -SimpleMatch -Path $new -Force 6>$null
    $out = Join-Path $dir 'diff.html'
    $diffs = Invoke-Compare @{ Old = $old; New = $new; OutHtml = $out }
    Assert-Equal '顧客一覧!G3|図形|変更' (@($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Change }) -join ' / ')
    $data = [regex]::Match([System.IO.File]::ReadAllText($out), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    $sheet = @($data.files[0].sheets | Where-Object name -eq '顧客一覧')[0].new
    Assert-Equal '20|0|38' ('{0}|{1}|{2}' -f $sheet.dh, $sheet.h.'3', $sheet.h.'4') '既定の行の高さ・非表示の行（0）・高い行（ピクセル）'
    Assert-True ($null -eq $sheet.h.PSObject.Properties['2']) '既定と同じ高さの行は入れない'
    # 互換用の代替表示（mc:Fallback）の重複は除く
    Assert-Equal @('テキスト ボックス 1|sp|3|7|6|9', 'Button 1|sp|10|2|11|3') @($sheet.sh | ForEach-Object { '{0}|{1}|{2}|{3}|{4}|{5}' -f $_.n, $_.k, $_.r1, $_.c1, $_.r2, $_.c2 })
    Assert-Equal "注意：済 図形内`n2行目" $sheet.sh[0].t
    Assert-True ([System.IO.File]::ReadAllText($out).Contains('id="showShapes"')) '図形を重ねる表示'
}

function New-DrawingBooks {
    #     画面のシートに表と図形・画像を置いた旧・新のブック（テスト用）。Rows は @{ Old = 行の配列; New = 行の配列 }（省略時は同じ表）
    param([string] $Dir, $OldItems, $NewItems, $Rows)
    $old = Join-Path $Dir 'old.xlsx'; $new = Join-Path $Dir 'new.xlsx'
    $table = @(@('No', '名称'), @('1', '受注日'), @('2', '顧客'), @('3', '支払方法'))
    $oldRows = $table; $newRows = $table
    if ($Rows) { $oldRows = $Rows.Old; $newRows = $Rows.New }
    New-SheetsBook $old ([ordered]@{ '画面' = $oldRows })
    New-SheetsBook $new ([ordered]@{ '画面' = $newRows })
    Add-TestDrawing $old $OldItems
    Add-TestDrawing $new $NewItems
    return [pscustomobject]@{ Old = $old; New = $new }
}

Test-Case 'Compare-Excel: 画像の貼り替え・追加・削除と、図形の移動、文字の無い図形（枠）の追加・削除を出す' {
    $b = New-DrawingBooks (New-TestDir) @(
        @{ Kind = 'pic'; Name = '図 1'; Png = 'Old'; From = @(1, 4); To = @(8, 20) },
        @{ Kind = 'sp'; Name = '楕円 5'; Text = '⑤'; From = @(2, 6); To = @(3, 7) },
        @{ Kind = 'sp'; Name = '正方形/長方形 7'; From = @(3, 9); To = @(6, 10) },
        @{ Kind = 'pic'; Name = 'ロゴ'; Png = 'Logo'; From = @(10, 0); To = @(11, 2) }) @(
        @{ Kind = 'pic'; Name = '図 4'; Png = 'New'; From = @(1, 4); To = @(8, 20) },
        @{ Kind = 'sp'; Name = '楕円 5'; Text = '⑤'; From = @(2, 12); To = @(3, 13) },
        @{ Kind = 'sp'; Name = '正方形/長方形 9'; From = @(4, 14); To = @(7, 15) },
        @{ Kind = 'pic'; Name = 'ロゴ'; Png = 'Logo'; From = @(10, 0); To = @(11, 2) })
    $diffs = Invoke-Compare @{ Old = $b.Old; New = $b.New }
    Assert-Equal @('B5|画像|変更', 'C13|図形|移動', 'D10|図形|削除', 'E15|図形|追加') @($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Cell, $_.Kind, $_.Change } | Sort-Object) 'スクリーンショットの貼り替え（名前が変わっても同じ場所なら貼り替え）。同じロゴは出さない'
    $pic = @($diffs | Where-Object Kind -eq '画像')[0]
    Assert-Equal '画像を変更: 図 1（40×30） → 図 4（40×30）' $pic.Detail
    Assert-Equal '図 1|図 4' ('{0}|{1}' -f $pic.Shape.OldName, $pic.Shape.NewName)
    Assert-True ($pic.Shape.OldImage -and $pic.Shape.NewImage -and $pic.Shape.OldImage -ne $pic.Shape.NewImage) '画像の中身の要約'
    Assert-Equal '図形を移動: ⑤（楕円 5）（旧 C7）' @($diffs | Where-Object Change -eq '移動')[0].Detail
    Assert-Equal '（正方形/長方形 7）' @($diffs | Where-Object Change -eq '削除')[0].Old '文字の無い図形は名前で示す'
}

Test-Case 'Compare-Excel: 行の挿入でセルと一緒に動いた図形・画像は「移動」にしない。同じ画像を別の場所に動かしたものは「移動」' {
    $rows = @{
        Old = @(@('No', '名称'), @('1', '受注日'), @('2', '顧客'), @('3', '支払方法'))
        New = @(@('No', '名称'), @('1', '受注日'), @('9', '担当者'), @('2', '顧客'), @('3', '支払方法'))
    }
    $b = New-DrawingBooks (New-TestDir) @(
        @{ Kind = 'pic'; Name = '図 1'; Png = 'Old'; From = @(1, 6); To = @(8, 20) },
        @{ Kind = 'sp'; Name = '楕円 5'; Text = '⑤'; From = @(2, 8); To = @(3, 9) },
        @{ Kind = 'pic'; Name = 'ロゴ'; Png = 'Logo'; From = @(10, 0); To = @(11, 2) }) @(
        @{ Kind = 'pic'; Name = '図 1'; Png = 'Old'; From = @(1, 7); To = @(8, 21) },
        @{ Kind = 'sp'; Name = '楕円 5'; Text = '⑤'; From = @(2, 9); To = @(3, 10) },
        @{ Kind = 'pic'; Name = 'ロゴ'; Png = 'Logo'; From = @(12, 0); To = @(13, 2) }) $rows
    $diffs = Invoke-Compare @{ Old = $b.Old; New = $b.New }
    Assert-Equal @('A3|行|追加', 'M1|画像|移動') @($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Cell, $_.Kind, $_.Change } | Sort-Object)
}

Test-Case 'Compare-Excel: グループの中の図形の移動を出し、グループごと足した図形・画像は 1 件にまとめる' {
    $group = { param($oval) @{ Kind = 'grpSp'; Name = 'グループ化 3'; From = @(1, 4); To = @(8, 20); Children = @(
                @{ Kind = 'pic'; Name = '図 1'; Png = 'Old'; Off = @(0, 0); Ext = @(1000, 1000) },
                @{ Kind = 'sp'; Name = '楕円 5'; Text = '⑤'; Off = $oval; Ext = @(80, 80) }) } }
    $b = New-DrawingBooks (New-TestDir) @((& $group @(100, 100))) @((& $group @(500, 600)),
        @{ Kind = 'grpSp'; Name = 'グループ化 8'; From = @(10, 4); To = @(14, 10); Children = @(
                @{ Kind = 'pic'; Name = '図 9'; Png = 'Logo'; Off = @(0, 0); Ext = @(1000, 1000) },
                @{ Kind = 'sp'; Name = '楕円 10'; Text = '⑥'; Off = @(10, 10); Ext = @(100, 100) }) })
    $diffs = Invoke-Compare @{ Old = $b.Old; New = $b.New }
    Assert-Equal @('B5|図形|移動', 'K5|図形|追加') @($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Cell, $_.Kind, $_.Change } | Sort-Object)
    Assert-Equal '図形を移動: ⑤（楕円 5）（グループ「グループ化 3」の中）' @($diffs | Where-Object Change -eq '移動')[0].Detail
    Assert-Equal '（グループ「グループ化 8」: 画像 1・図形 1） ⑥' @($diffs | Where-Object Change -eq '追加')[0].New
}

Test-Case 'Compare-Excel: -OutHtml は、図形・画像の差分のあるシートに画像を入れ、差分に旧・新の画像と図形の名前を入れる' {
    $dir = New-TestDir
    $old = Join-Path $dir 'old.xlsx'; $new = Join-Path $dir 'new.xlsx'
    New-SheetsBook $old ([ordered]@{ '画面' = @(@('No', '名称'), @('1', '受注日')); '説明' = @(@('項目', '内容'), @('目的', '受注を登録する')) })
    New-SheetsBook $new ([ordered]@{ '画面' = @(@('No', '名称'), @('1', '受注日')); '説明' = @(@('項目', '内容'), @('目的', '受注を登録・更新する')) })
    $group = { param($xy) @{ Kind = 'grpSp'; Name = 'グループ化 7'; From = @(10, 3); To = @(14, 10); Children = @(
                @{ Kind = 'pic'; Name = '図 8'; Png = 'New'; Off = @(0, 0); Ext = @(1000, 1000) }, @{ Kind = 'sp'; Name = '楕円 9'; Text = '⑥'; Off = $xy; Ext = @(100, 100) }) } }
    Add-TestDrawing $old @(@{ Kind = 'pic'; Name = '図 1'; Png = 'Old'; From = @(1, 3); To = @(8, 20) }, @{ Kind = 'sp'; Name = '楕円 5'; Text = '⑤'; From = @(2, 5); To = @(3, 6) }, (& $group @(100, 100)))
    Add-TestDrawing $new @(@{ Kind = 'pic'; Name = '図 1'; Png = 'Retake'; From = @(1, 3); To = @(8, 20) }, @{ Kind = 'sp'; Name = '楕円 5'; Text = '⑤'; From = @(2, 5); To = @(3, 6) }, (& $group @(500, 500)))
    Add-TestDrawing $old @(@{ Kind = 'pic'; Name = 'ロゴ'; Png = 'Logo'; From = @(4, 0); To = @(5, 2) }) -Sheet 2
    Add-TestDrawing $new @(@{ Kind = 'pic'; Name = 'ロゴ'; Png = 'Logo'; From = @(4, 0); To = @(5, 2) }) -Sheet 2
    $out = Join-Path $dir 'diff.html'
    $diffs = Invoke-Compare @{ Old = $old; New = $new; OutHtml = $out }
    Assert-Equal @('画面!B4|画像|変更', '画面!K4|図形|移動', '説明!B2|値|変更') @($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Change } | Sort-Object) '撮り直した画像は、データが違えば「変更」（同じ絵かは差分の画面で見る）'
    $data = [regex]::Match([System.IO.File]::ReadAllText($out), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    $d = @($data.files[0].diffs | Where-Object k -eq '画像')[0]
    Assert-True ($d.ha -and $d.hb -and $d.ha -ne $d.hb -and $d.so -eq '図 1' -and $d.sn -eq '図 1') '差分に旧・新の画像と図形の名前'
    Assert-Match $data.img.($d.ha) '^data:image/png;base64,iVBOR'
    Assert-Match $data.img.($d.hb) '^data:image/png;base64,iVBOR'
    $screen = @($data.files[0].sheets | Where-Object name -eq '画面')[0]
    Assert-Equal $d.hb (@($screen.new.sh | Where-Object k -eq 'pic')[0].img) '図形の一覧の画像'
    $grp = @($screen.new.sh | Where-Object k -eq 'grpSp')[0]
    Assert-Equal '図 8|pic|0|1 / 楕円 9|sp|0.5|0.1' ((@($grp.ch | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.n, $_.k, $_.fx, $_.fw })) -join ' / ') 'グループの中の図形・画像と、グループの中での位置の割合'
    Assert-Match $data.img.(@($grp.ch)[0].img) '^data:image/png;base64,' 'グループの中の画像も入れる'
    Assert-Equal '楕円 9' @($data.files[0].diffs | Where-Object k -eq '図形')[0].sn
    $logo = @(@($data.files[0].sheets | Where-Object name -eq '説明')[0].new.sh)[0]
    Assert-True ($logo.img -and $null -eq $data.img.PSObject.Properties[$logo.img]) '図形・画像の差分の無いシートの画像は入れない'
    Assert-Equal 0 $data.imgSkipped
}

Test-Case 'Compare-Excel: -CheckHistory は、図形・画像の変更もシートごとに改訂履歴と突き合わせる' {
    $dir = New-TestDir
    $old = Join-Path $dir 'old.xlsx'; $new = Join-Path $dir 'new.xlsx'
    $sheets = { param($history) [ordered]@{ '画面レイアウト' = @(@('画面名', '受注登録'), @('画面ID', 'SCR002')); '改訂履歴' = $history } }
    New-SheetsBook $old (& $sheets @(@('版数', '内容'), @('1.0', '新規作成')))
    New-SheetsBook $new (& $sheets @(@('版数', '内容'), @('1.0', '新規作成'), @('1.1', '誤記の修正')))
    Add-TestDrawing $old @(@{ Kind = 'pic'; Name = '図 1'; Png = 'Old'; From = @(1, 3); To = @(8, 20) })
    Add-TestDrawing $new @(@{ Kind = 'pic'; Name = '図 2'; Png = 'New'; From = @(1, 3); To = @(8, 20) })
    $diffs = Invoke-Compare @{ Old = $old; New = $new; CheckHistory = $true }
    Assert-Equal '画面レイアウト: 画像を変更' @($diffs | Where-Object Kind -eq '改訂履歴')[0].New '改訂履歴に書かれていない画面レイアウトの変更'
    New-SheetsBook $new (& $sheets @(@('版数', '内容'), @('1.0', '新規作成'), @('1.1', '画面レイアウトの受注明細を変更')))
    Add-TestDrawing $new @(@{ Kind = 'pic'; Name = '図 2'; Png = 'New'; From = @(1, 3); To = @(8, 20) })
    Assert-Equal 0 @(Invoke-Compare @{ Old = $old; New = $new; CheckHistory = $true } | Where-Object Kind -eq '改訂履歴').Count '改訂履歴にシート名があれば知らせない'
}

function New-TaggedBooks {
    #     表紙の版数・更新日、改訂履歴の追記、表記だけの変更（全角・空白）、同じ置き換え（受注 → 注文）のある旧・新のブック
    param([string] $Dir)
    $old = Join-Path $Dir 'old.xlsx'; $new = Join-Path $Dir 'new.xlsx'
    New-SheetsBook $old ([ordered]@{
            '表紙' = @(@('版数', '1.0'), @('更新日', '2026/10/01'))
            '画面' = @(@('No', '名称', 'ID', '区分'), @('1', '受注一覧', 'LIST', '画面'), @('2', '受注日', 'DATE', '項目'), @('3', '受注番号を入力', 'NO', '項目'), @('4', '顧客', 'ＡＢＣ　コード', '項目'))
            '改訂履歴' = @(@('版数', '内容'), @('1.0', '新規作成')) })
    New-SheetsBook $new ([ordered]@{
            '表紙' = @(@('版数', '1.1'), @('更新日', '2026/10/20'))
            '画面' = @(@('No', '名称', 'ID', '区分'), @('1', '注文一覧', 'LIST', '画面'), @('2', '注文日', 'DATE', '項目'), @('3', '注文番号を入力', 'NO', '項目'), @('4', '顧客', 'ABC コード', '項目'))
            '改訂履歴' = @(@('版数', '内容'), @('1.0', '新規作成'), @('1.1', '受注を注文に変更')) })
    return [pscustomobject]@{ Old = $old; New = $new }
}

Test-Case 'Compare-Excel: 表記だけの変更と、版数・更新日・改訂履歴の変更に分類を付け、-Ignore で外す' {
    $dir = New-TestDir
    $b = New-TaggedBooks $dir
    $out = Join-Path $dir 'diff.xlsx'
    $text = Get-HostText { $script:d = @(& $CompareExcel $b.Old $b.New -OutXlsx $out -OutHtml (Join-Path $dir 'diff.html')) }
    Assert-Equal @('表紙!B1|値|版情報', '表紙!B2|値|版情報', '画面!B2|値|', '画面!B3|値|', '画面!B4|値|', '画面!C5|値|表記', '改訂履歴!A3|行|版情報') @($script:d | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Tag })
    Assert-Match ($script:d[5].Detail) '（表記のみ）$'
    Assert-Match $text '差分 7 件（うち 表記のみ 1 件・版情報 3 件）'
    $sheet = Read-XlsxSheet -Path $out -Index 1
    Assert-Equal '分類' $sheet.Rows[1]['I']
    $html = [System.IO.File]::ReadAllText((Join-Path $dir 'diff.html'))
    $data = [regex]::Match($html, 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    Assert-Equal @('版情報', '版情報', '', '', '', '表記', '版情報') @($data.files[0].diffs | ForEach-Object { [string]$_.t }) 'HTML の差分にも分類（t）'
    Assert-True ($html.Contains('id="nextOpen"') -and $html.Contains('id="onlyOpen"')) '未確認の差分へ移る・未確認だけを出す'
    Assert-True ($html.Contains('id="find"')) 'ファイル・シートをまたいで文字を探す'

    # -Ignore で外す。改訂履歴の突き合わせには、外した改訂履歴の変更も使う
    $text = Get-HostText { $script:d = @(& $CompareExcel $b.Old $b.New -Ignore 表記, 版情報 -CheckHistory) }
    Assert-Equal @('画面!B2|値', '画面!B3|値', '画面!B4|値') @($script:d | Where-Object Kind -ne '改訂履歴' | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Kind })
    Assert-Equal 0 @($script:d | Where-Object { $_.Kind -eq '改訂履歴' -and $_.Detail -match '追記' }).Count '改訂履歴に追記したことはわかる'
    Assert-Match $text '除いた差分: 表記のみ 1 件・版情報 3 件'
}

Test-Case 'Compare-Excel: Word（.docx）の段落と表の行を、行の挿入を考えて比べ、HTML では折り返して見せる' {
    $dir = New-TestDir
    New-WordDoc (Join-Path $dir 'v1/画面仕様書.docx') @('1. 概要', '受注を登録する画面である。受注番号は自動で採番する。', @(@('項目', '桁数'), @('受注番号', '10'), @('受注日', '8')), 'ＡＢＣ　の補足', '以上')
    New-WordDoc (Join-Path $dir 'v2/画面仕様書.docx') @('1. 概要', '受注を登録・更新する画面である。受注番号は自動で採番する。', @(@('項目', '桁数'), @('受注番号', '12'), @('受注日', '8'), @('顧客', '20')), 'ABC の補足', '以上')
    $out = Join-Path $dir 'diff.html'
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2'); OutHtml = $out }
    Assert-Equal @('本文!A2|値|変更|', '本文!B4|値|変更|', '本文!A6|行|追加|', '本文!A7|値|変更|表記') @($d | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Change, $_.Tag })
    Assert-Match $d[0].Detail '登録{\+・更新\+}する'
    Assert-Equal '本文!A6' $d[3].OldLocation '挿入した表の行より下の段落も対応付ける'
    $html = [System.IO.File]::ReadAllText($out)
    $data = [regex]::Match($html, 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    $sheet = $data.files[0].sheets[0]
    Assert-Equal '本文|1|480' ('{0}|{1}|{2}' -f $sheet.name, $sheet.new.wrap, $sheet.new.w.'1') '段落の列は読める幅で、折り返して表示する'
}

function New-SettingsBook {
    #     設定（入力規則・ヘッダーとフッター・リンク先・結合・名前の定義など）のあるブック。Insert: 項目を 1 行挿入し、範囲も一緒に動かす。
    #     Sheet: 一覧のシートの名前、Changed: 設定だけを変える
    param([string] $Path, [int] $Insert = 0, [string] $Sheet = '一覧', [switch] $Changed)
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Path) | Out-Null
    $items = @('受注番号', '受注日', '顧客名', '支払方法', '配送先', '備考')
    if ($Insert) { $items = @('受注番号', '受注日', '受付区分', '顧客名', '支払方法', '配送先', '備考') }
    $n = 0
    $rows = @(, @('項目一覧', '', '', '')) + @(, @('No', '項目名', '状態', '説明')) + @($items | ForEach-Object { $n++; , @([string]$n, $_, '未着手', ($_ + 'の説明')) })
    $last = $rows.Count
    New-SheetsBook $Path ([ordered]@{ '目次' = @(, @('目次')) + @(, @('一覧へ')); $Sheet = $rows; 'マスタ' = @(, @('区分')) + @(, @('通常')) + @(, @('至急')) })
    $name = $Sheet
    $list = '未着手,完了'; $header = '&amp;L受注管理システム&amp;R第1.0版'; $place = "'$name'!B$(5 + $Insert)"; $url = 'https://example.com/a'
    $merges = @(3..$last | ForEach-Object { "D${_}:F$_" }); $area = "`$A`$1:`$F`$$last"; $defined = 'マスタ!$A$2:$A$3'; $state = ''
    if ($Changed) {
        $list = '未着手,完了,保留'; $header = '&amp;L販売管理システム&amp;R第1.1版'; $place = 'マスタ!A1'; $url = 'https://example.com/b'
        $merges = @("D3:E3") + @(5..$last | ForEach-Object { "D${_}:F$_" }) + @('A20:B20', 'A21:B21', 'A22:B22'); $area = "`$A`$1:`$F`$30"; $defined = 'マスタ!$A$2:$A$9'; $state = ' state="hidden"'
    }
    $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $put = { param([string] $Part, [string] $From, [string] $To) Set-TestZipParts $Path @{ $Part = (Read-ZipEntryText $Path $Part).Replace($From, $To) } }
    & $put 'xl/worksheets/sheet1.xml' '</worksheet>' ('<hyperlinks><hyperlink ref="A2" location="' + $place.Replace("'", '&apos;') + '"/></hyperlinks></worksheet>')
    & $put 'xl/worksheets/sheet2.xml' '</worksheet>' ('<mergeCells>' + (@($merges | ForEach-Object { '<mergeCell ref="' + $_ + '"/>' }) -join '') + '</mergeCells>' +
        '<dataValidations><dataValidation type="list" showErrorMessage="1" sqref="C3:C' + $last + '"><formula1>"' + $list + '"</formula1></dataValidation></dataValidations>' +
        '<hyperlinks><hyperlink xmlns:r="' + $rel + '" ref="B' + (5 + $Insert) + '" r:id="rId90"/></hyperlinks><headerFooter><oddHeader>' + $header + '</oddHeader></headerFooter></worksheet>')
    Set-TestZipParts $Path @{ 'xl/worksheets/_rels/sheet2.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId90" Type="' + $rel + '/hyperlink" Target="' + $url + '" TargetMode="External"/></Relationships>' }
    & $put 'xl/workbook.xml' '</sheets>' ('</sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="1">''' + $name + '''!' + $area + '</definedName><definedName name="区分">' + $defined + '</definedName></definedNames>')
    if ($state) { & $put 'xl/workbook.xml' '<sheet name="マスタ"' ('<sheet name="マスタ"' + $state) }
}

Test-Case 'Compare-Excel: 並べ替えたシートを、動かしたものだけ「シートの順番」として出す（追加・削除・名前変更でずれただけなら出さない）' {
    $dir = New-TestDir
    # 名前の最後に「改」の付いたシートは、名前を変えたもの（中身は「改」の無い名前のシートと同じ）
    $new = {
        param([string] $Path, [string[]] $Names)
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Path) | Out-Null
        $sheets = [ordered]@{}
        foreach ($n in $Names) { $base = $n.TrimEnd('改'); $sheets[$n] = @(foreach ($i in 1..5) { , @("$base の項目 $i", "$base の説明 $i") }) }
        New-SheetsBook $Path $sheets
    }
    $all = @('表紙', '一覧', '詳細', 'マスタ')
    $cases = [ordered]@{
        '先頭へ'       = @(@($all), @('マスタ', '表紙', '一覧', '詳細'), @('マスタ|シートの順番|変更|シートの順番: 4 番目（「詳細」の次） → 1 番目（先頭）'))
        '追加と移動'   = @(@($all), @('目次', '表紙', '詳細', 'マスタ', '一覧'), @('目次|シート|追加|シートを追加: 5 行', '一覧|シートの順番|変更|シートの順番: 2 番目（「表紙」の次） → 5 番目（「マスタ」の次）'))
        '名前と移動'   = @(@($all), @('表紙', '詳細', 'マスタ', '一覧改'), @('一覧改|シート|名前変更|シート名を変更: 一覧 → 一覧改', '一覧改|シートの順番|変更|シートの順番: 2 番目（「表紙」の次） → 4 番目（「マスタ」の次）'))
        '追加と削除'   = @(@($all), @('目次', '表紙', '詳細', 'マスタ'), @('目次|シート|追加|シートを追加: 5 行', '一覧|シート|削除|シートを削除: 5 行'))
        '名前だけ'     = @(@($all), @('表紙', '一覧改', '詳細', 'マスタ'), @('一覧改|シート|名前変更|シート名を変更: 一覧 → 一覧改'))
        '同じ順番'     = @(@($all), @($all), @())
    }
    foreach ($name in $cases.Keys) { & $new (Join-Path $dir "v1/$name.xlsx") $cases[$name][0]; & $new (Join-Path $dir "v2/$name.xlsx") $cases[$name][1] }
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2') }
    foreach ($name in $cases.Keys) {
        Assert-Equal @($cases[$name][2]) @($d | Where-Object File -eq "$name.xlsx" | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Change, $_.Detail }) $name
    }
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2'); Ignore = '設定' }
    Assert-Equal 0 @($d | Where-Object Kind -eq 'シートの順番').Count '-Ignore 設定 で外す'

    # Word の文書のヘッダー・脚注は、並びを比べない
    New-WordDoc (Join-Path $dir 'a.docx') @('本文')
    New-WordDoc (Join-Path $dir 'b.docx') @('本文', '足した')
    Assert-Equal @('行') @(Invoke-Compare @{ Old = (Join-Path $dir 'a.docx'); New = (Join-Path $dir 'b.docx') } | ForEach-Object { $_.Kind })
}

Test-Case 'Compare-Excel: 入力規則・ヘッダー・リンク先・結合・シートの非表示・印刷範囲・名前の定義の変更も出し、-Ignore 設定 で外す' {
    $dir = New-TestDir
    New-SettingsBook (Join-Path $dir 'v1/設計書.xlsx')
    New-SettingsBook (Join-Path $dir 'v2/設計書.xlsx') -Changed
    $html = Join-Path $dir 'diff.html'; $csv = Join-Path $dir 'history.csv'; $out = Join-Path $dir 'diff.xlsx'
    $text = Get-HostText { $script:d = @(& $CompareExcel (Join-Path $dir 'v1') (Join-Path $dir 'v2') -OutHtml $html -OutHistory $csv -OutXlsx $out -OutMarkedDir (Join-Path $dir 'mark')) }
    Assert-Equal @(
        "目次!A2|リンク先|変更||リンク先: '一覧'!B5 → マスタ!A1"
        '一覧|ヘッダー・フッター|変更||ヘッダー（左）: 受注管理システム → 販売管理システム'
        '一覧|ヘッダー・フッター|変更|版情報|ヘッダー（右）: 第1.0版 → 第1.1版（版情報）'
        '一覧|印刷範囲|変更||印刷範囲: A1:F8 → A1:F30'
        '一覧!C3:C8|入力規則|変更||入力規則: リスト: 未着手,完了 → リスト: 未着手,完了,保留'
        '一覧!D3:E3|セルの結合|変更||セルの結合: D3:F3 → D3:E3'
        '一覧!D4:F4|セルの結合|削除||セルの結合を削除: D4:F4'
        '一覧!B5|リンク先|変更||'
        '一覧!A20:B22|セルの結合|追加||セルの結合を追加: A20:B20 ～ A22:B22（3 か所）'
        'マスタ|シートの表示|変更||シートの表示: 表示 → 非表示'
        'マスタ|名前の定義|変更||名前「区分」: =マスタ!$A$2:$A$3 → =マスタ!$A$2:$A$9'
    ) @($script:d | ForEach-Object { '{0}|{1}|{2}|{3}|{4}' -f $_.Location, $_.Kind, $_.Change, $_.Tag, $(if ($_.New -like 'https*') { '' } else { $_.Detail }) }) 'シートの順・セルの順に出す'
    Assert-Equal 'https://example.com/b' @($script:d | Where-Object Location -eq '一覧!B5')[0].New
    Assert-Match $text '差分 11 件（うち 版情報 1 件）'
    Assert-Equal @('目次|リンク先を変更', '一覧|ヘッダー・フッターを変更、入力規則を変更、リンク先を変更', 'マスタ|シートを非表示に変更') @(Import-Csv -LiteralPath $csv -Encoding UTF8 | ForEach-Object { '{0}|{1}' -f $_.'改訂箇所', $_.'改訂内容' }) '改訂履歴の下書き（結合・印刷範囲・名前の定義は書かない）'
    Assert-True ([regex]::Match([System.IO.File]::ReadAllText($html), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value.Contains('入力規則')) '画面にも出す'
    Assert-Equal '一覧!C3:C8' (Read-XlsxSheet -Path $out -Index 1).Rows[6]['C'] '一覧にも出す'

    $text = Get-HostText { $script:d = @(& $CompareExcel (Join-Path $dir 'v1') (Join-Path $dir 'v2') -Ignore 設定) }
    Assert-Equal 0 $script:d.Count
    Assert-Match $text '同じ 1 / 差分 0 件 / 除いた差分: 設定 11 件'
}

Test-Case 'Compare-Excel: 行の挿入やシート名の変更で、セルと一緒に動いただけの設定は差分にしない' {
    $dir = New-TestDir
    New-SettingsBook (Join-Path $dir 'v1/行.xlsx'); New-SettingsBook (Join-Path $dir 'v2/行.xlsx') -Insert 1
    New-SettingsBook (Join-Path $dir 'v1/シート名.xlsx'); New-SettingsBook (Join-Path $dir 'v2/シート名.xlsx') -Sheet '項目の 一覧'
    New-SettingsBook (Join-Path $dir 'v1/削除.xlsx') -Insert 1; New-SettingsBook (Join-Path $dir 'v2/削除.xlsx')
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2') }
    Assert-Equal @(@('行.xlsx|一覧!A5|行|追加', '行.xlsx|一覧!A6:A9|連番|変更', 'シート名.xlsx|項目の 一覧|シート|名前変更', '削除.xlsx|一覧!A5|行|削除', '削除.xlsx|一覧!A5:A8|連番|変更') | Sort-Object) (Get-DiffKeys $d)
}

function New-ViewBook {
    #     見え方の設定（条件付き書式・フィルター・行と列の非表示・保護）のあるブック。シート「一覧」は、見出しが 1 行目、項目が 2 行目から。
    #     Head: 列の設定（cols）、Rows: 非表示にする行、Filter・Format: セルより後ろに入れる XML（保護・フィルター / 条件付き書式など）、Dxfs: 書式の XML、Insert: 3 行目に 1 行足す
    param([string] $Path, [string] $Head, [int[]] $Rows, [string] $Filter, [string] $Format, [string] $Dxfs, [string] $Workbook, [switch] $Insert, [string] $Table)
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Path) | Out-Null
    $items = @('受注番号', '受注日', '顧客名', '支払方法', '配送先', '備考', '合計', '担当')
    if ($Insert) { $items = @('受注番号', '受付区分') + $items[1..7] }
    New-SheetsBook $Path ([ordered]@{ '一覧' = @(, @('項目名', '状態', '桁', '説明')) + @($items | ForEach-Object { , @($_, '未', "$($_.Length)", ($_ + 'の説明')) }) })
    $xml = Read-ZipEntryText $Path 'xl/worksheets/sheet1.xml'
    if ($Head) { $xml = [regex]::Replace($xml, '<cols>.*?</cols>', $Head) }
    foreach ($r in $Rows) { $xml = $xml.Replace(('<row r="{0}"' -f $r), ('<row r="{0}" hidden="1"' -f $r)) }
    $xml = [regex]::Replace($xml, '<autoFilter[^>]*/>', '').Replace('</sheetData>', '</sheetData>' + $Filter + $Format)
    if ($Table) { $xml = $xml.Replace('</worksheet>', '<tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></tableParts></worksheet>') }
    Set-TestZipParts $Path @{ 'xl/worksheets/sheet1.xml' = $xml; 'xl/styles.xml' = [regex]::Replace((Read-ZipEntryText $Path 'xl/styles.xml'), '<dxfs.*?</dxfs>|<dxfs[^>]*/>|(?=</styleSheet>)', ('<dxfs>' + $Dxfs + '</dxfs>')) }
    if ($Workbook) { Set-TestZipParts $Path @{ 'xl/workbook.xml' = (Read-ZipEntryText $Path 'xl/workbook.xml').Replace('<sheets>', $Workbook + '<sheets>') } }
    if ($Table) {
        Set-TestZipParts $Path @{
            'xl/worksheets/_rels/sheet1.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>'
            'xl/tables/table1.xml' = '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="項目表" ref="A1:D9">' + $Table + '</table>'
        }
    }
}

$redFill = '<dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf>'
$boldFont = '<dxf><font><b/><color rgb="FF0070C0"/></font></dxf>'

function New-EdgeRows {
    #     項目の表の行（見出し + Count 行）。Columns: 列の見出し。Every: 右端の列に値を入れる間隔
    param([string[]] $Columns, [int] $Count = 10, [int] $Every = 1)
    , $Columns
    foreach ($i in 1..$Count) {
        $row = @($Columns | ForEach-Object { if ($_ -eq 'No') { "$i" } else { "$_$i" } })
        if ($i % $Every -ne 0) { $row[-1] = $null }
        , $row
    }
}

Test-Case 'Compare-Excel: 表の右端に足した列・消した列は 1 件にまとめ、見出しが前からある列に書き足した値や、まばらな値は 1 つずつ出す' {
    $dir = New-TestDir
    $base = @('No', '項目名', '型', '備考'); $more = $base + '初期値'
    $top = @(@('システム名', '受注管理', '', '', '作成者', '山田'), @('文書名', '画面設計書', '', '', '承認者', '佐藤'), @($null, $null))
    $pairs = [ordered]@{
        '足す'     = @(@(New-EdgeRows $base), @(New-EdgeRows $more))
        '消す'     = @(@(New-EdgeRows $more), @(New-EdgeRows $base))
        '上に欄'   = @(($top + @(New-EdgeRows $base)), ($top + @(New-EdgeRows $more)))
        '下の表'   = @(($top + @(New-EdgeRows $base 4) + @(, @($null, $null)) + @(New-EdgeRows $base 6)), ($top + @(New-EdgeRows $base 4) + @(, @($null, $null)) + @(New-EdgeRows $more 6)))
        '行も足す' = @(@(New-EdgeRows $base 6), (@(New-EdgeRows $more 6) + @(, @('7', '項目名7', '型7', '備考7', '初期値7'))))
        '書き足し' = @((@(, $more) + @(New-EdgeRows $base 4 | Select-Object -Skip 1)), @(New-EdgeRows $more 4))
        'まばら'   = @(@(New-EdgeRows $base 10), @(New-EdgeRows $more 10 -Every 5))
        '記入欄'   = @(@(@('システム名', '受注管理', '作成者', ''), @('文書名', '画面設計書', '更新日', ''), @('分類', '設計', '版数', '')), @(@('システム名', '受注管理', '作成者', '山田'), @('文書名', '画面設計書', '更新日', '2026/12/01'), @('分類', '設計', '版数', '1.1')))
    }
    New-Item -ItemType Directory -Path (Join-Path $dir 'v1'), (Join-Path $dir 'v2') | Out-Null
    foreach ($name in $pairs.Keys) {
        New-SheetsBook (Join-Path $dir "v1/$name.xlsx") ([ordered]@{ '一覧' = $pairs[$name][0] })
        New-SheetsBook (Join-Path $dir "v2/$name.xlsx") ([ordered]@{ '一覧' = $pairs[$name][1] })
    }
    $html = Join-Path $dir 'diff.html'; $csv = Join-Path $dir 'history.csv'; $mark = Join-Path $dir 'mark'
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2'); Ignore = '設定'; OutHtml = $html; OutHistory = $csv; OutMarkedDir = $mark }
    $of = { param([string] $Name) @($d | Where-Object File -eq "$Name.xlsx" | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Change }) }
    Assert-Equal @('一覧!E1:E11|列|追加') (& $of '足す') '足した列'
    Assert-Equal @('一覧!E1:E11|列|削除') (& $of '消す') '消した列'
    Assert-Equal @('一覧!E4:E14|列|追加') (& $of '上に欄') '上の欄がその列まであっても、表の列とわかる'
    Assert-Equal @('一覧!E10:E16|列|追加') (& $of '下の表') '上下に並ぶ表の片方だけ'
    Assert-Equal @('一覧!E1:E7|列|追加', '一覧!A8|行|追加') (& $of '行も足す') '一緒に足した行は、行の追加'
    Assert-Equal @('一覧!E2|値|追加', '一覧!E3|値|追加', '一覧!E4|値|追加', '一覧!E5|値|追加') (& $of '書き足し') '見出しが前からある列'
    Assert-Equal @('一覧!E1|値|追加', '一覧!E6|値|追加', '一覧!E11|値|追加') (& $of 'まばら') '値の少ない列'
    Assert-Equal @('版情報', '版情報', '版情報') @($d | Where-Object File -eq '記入欄.xlsx' | ForEach-Object { $_.Tag }) '作成者・更新日・版数の欄は、版情報のまま'

    $added = @($d | Where-Object File -eq '足す.xlsx')[0]
    Assert-Equal '列を追加: E1:E11（11 個: 初期値, 初期値1, 初期値2）' $added.Detail
    Assert-Equal 11 @($added.Cells).Count 'セルごとの差分'
    Assert-Equal '一覧!E11|値|追加|初期値10' ('{0}|{1}|{2}|{3}' -f $added.Cells[10].Location, $added.Cells[10].Kind, $added.Cells[10].Change, $added.Cells[10].New)
    Assert-Equal @('初期値: 列を追加') @(Import-Csv -LiteralPath $csv -Encoding UTF8 | Where-Object { $_.'ファイル' -eq '上に欄.xlsx' } | ForEach-Object { $_.'改訂内容' }) '改訂履歴の下書きは、表の見出しで書く'

    $data = [regex]::Match([System.IO.File]::ReadAllText($html), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    $cells = @{}
    foreach ($f in $data.files) { foreach ($x in @($f.diffs)) { if ($x.k -eq '列') { $cells[$f.name] = '{0}|{1}' -f $x.nc, $x.oc } } }
    Assert-Equal 'E4:E14|' $cells['上に欄.xlsx'] 'HTML は、その範囲に色を付ける'
    Assert-Equal '|E1:E11' $cells['消す.xlsx'] 'HTML の旧の側'
    $marked = @(Get-ChildItem -LiteralPath $mark -Recurse -File -Filter '上に欄*.xlsx')[0].FullName
    $xml = Read-ZipEntryText $marked 'xl/worksheets/sheet1.xml'
    $style = { param([string] $Cell) [regex]::Match($xml, ('<c r="{0}"[^>]*? s="(\d+)"' -f $Cell)).Groups[1].Value }
    Assert-True ((& $style 'E5') -ne (& $style 'D5')) '印を付けた写し: 足した列'
    Assert-Equal (& $style 'D1') (& $style 'E1') '印を付けた写し: 上の欄には付けない'

    # 列や行を対応付けないときは、1 つずつ
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1/足す.xlsx'); New = (Join-Path $dir 'v2/足す.xlsx'); Ignore = '設定'; NoColumnAlign = $true }
    Assert-Equal 11 $d.Count '-NoColumnAlign'
    # 改訂履歴に足した列に書いた変更は、記載ありとみなす（値が多くて省いたものも）
    $rows = @(, @('版数', '日付')) + @(1..8 | ForEach-Object { , @("1.$_", '12/01') }); $n = 0
    $wide = @($rows | ForEach-Object { , ($_ + $(if ($n++) { "変更$n" } else { '改訂内容' })) }); $wide[8][2] = '出荷日の型を変更'
    New-SheetsBook (Join-Path $dir 'h1.xlsx') ([ordered]@{ '一覧' = @(@('No', '項目名', '型'), @('1', '出荷日', '文字')); '改訂履歴' = $rows })
    New-SheetsBook (Join-Path $dir 'h2.xlsx') ([ordered]@{ '一覧' = @(@('No', '項目名', '型'), @('1', '出荷日', '日付')); '改訂履歴' = $wide })
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'h1.xlsx'); New = (Join-Path $dir 'h2.xlsx'); Ignore = '設定'; CheckHistory = $true }
    Assert-Equal @('一覧!C2|値|', '改訂履歴!C1:C9|列|版情報') @($d | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Tag })
}

Test-Case 'Compare-Excel: 右端に足した列・消した列の分だけ広がった・縮んだ条件付き書式やフィルターの範囲は、差分にしない' {
    $dir = New-TestDir
    New-Item -ItemType Directory -Path (Join-Path $dir 'v1'), (Join-Path $dir 'v2') | Out-Null
    $base = @('No', '項目名', '型', '備考'); $more = $base + '初期値'
    $save = {
        #     Last: 表の右端の列、Hide: この列から右をすべて隠す（0 は隠さず、上の欄を足した列まで書く）、Extra: 足した列だけの条件付き書式
        param([string] $Name, $Columns, [string] $Last, [int] $Hide, [string] $Extra)
        $path = Join-Path $dir $Name
        $top = @(@('システム名', '受注管理', '', '', '作成者', '山田'), @($null, $null))
        if ($Hide) { $top[0][4] = ''; $top[0][5] = '' }
        New-SheetsBook $path ([ordered]@{ '一覧' = $top + @(New-EdgeRows $Columns) })
        $xml = [regex]::Replace((Read-ZipEntryText $path 'xl/worksheets/sheet1.xml'), '<autoFilter[^>]*/>|<cols>.*?</cols>', '')
        if ($Hide) { $xml = $xml.Replace('<sheetData>', ('<cols><col min="{0}" max="16384" width="0" hidden="1" customWidth="1"/></cols><sheetData>' -f $Hide)) }
        $rule = { param([string] $Ref, [string] $Text) '<conditionalFormatting sqref="{0}"><cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>"{1}"</formula></cfRule></conditionalFormatting>' -f $Ref, $Text }
        $xml = $xml.Replace('</sheetData>', '</sheetData><autoFilter ref="A3:' + $Last + '13"/>' + (& $rule ('A4:' + $Last + '13') '型1') + (& $rule 'E1:F1' '山田') + $Extra)
        Set-TestZipParts $path @{ 'xl/worksheets/sheet1.xml' = $xml; 'xl/styles.xml' = [regex]::Replace((Read-ZipEntryText $path 'xl/styles.xml'), '<dxfs.*?</dxfs>|<dxfs[^>]*/>|(?=</styleSheet>)', ('<dxfs>' + $redFill + '</dxfs>')) }
    }
    $only = '<conditionalFormatting sqref="E4:E13"><cfRule type="cellIs" dxfId="0" priority="2" operator="equal"><formula>"済"</formula></cfRule></conditionalFormatting>'
    & $save 'v1/足す.xlsx' $base 'D' 7; & $save 'v2/足す.xlsx' $more 'E' 8 $only
    & $save 'v1/消す.xlsx' $more 'E' 8 $only; & $save 'v2/消す.xlsx' $base 'D' 7
    & $save 'v1/ずれない.xlsx' $base 'D' 7; & $save 'v2/ずれない.xlsx' $more 'E' 7
    & $save 'v1/上に欄.xlsx' $base 'D' 0; & $save 'v2/上に欄.xlsx' $more 'E' 0
    & $save 'v1/広げない.xlsx' $base 'D' 0 $only; & $save 'v2/広げない.xlsx' $more 'D' 0 $only
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2') }
    Assert-Equal @(@('足す.xlsx|一覧!E3:E13|列|追加', '消す.xlsx|一覧!E3:E13|列|削除', 'ずれない.xlsx|一覧!E3:E13|列|追加', '上に欄.xlsx|一覧!E3:E13|列|追加', '広げない.xlsx|一覧!E3:E13|列|追加') | Sort-Object) (Get-DiffKeys $d) '列の差分だけ'

    & $save 'v2/足す.xlsx' $more 'C' 0
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1/足す.xlsx'); New = (Join-Path $dir 'v2/足す.xlsx') }
    Assert-Equal @('条件付き書式', 'フィルター', '列の表示') @('条件付き書式', 'フィルター', '列の表示' | Where-Object { @($d | ForEach-Object { $_.Kind }) -contains $_ }) 'ほかに変えた範囲・非表示は出す'
}

Test-Case 'Compare-Excel: 条件付き書式・フィルター・行と列の非表示・保護の変更も出し、-Ignore 設定 で外す' {
    $dir = New-TestDir
    $rule = { param([string] $Ref, [string] $Attributes, [string] $Body) '<conditionalFormatting sqref="{0}"><cfRule {1}>{2}</cfRule></conditionalFormatting>' -f $Ref, $Attributes, $Body }
    $same = & $rule 'D2:D9' 'type="containsText" dxfId="0" priority="9" operator="containsText" text="A1"' '<formula>NOT(ISERROR(SEARCH("A1",D2)))</formula>'
    New-ViewBook (Join-Path $dir 'v1/設計書.xlsx') -Dxfs ($redFill + $boldFont) -Rows 9 -Filter '<autoFilter ref="A1:D9"/>' -Format ($same +
        (& $rule 'B2:B9' 'type="cellIs" dxfId="0" priority="1" operator="equal"' '<formula>"未"</formula>') +
        (& $rule 'A2:A9' 'type="expression" dxfId="1" priority="2"' '<formula>$C2&gt;3</formula>') +
        (& $rule 'C2:C9' 'type="colorScale" priority="3"' '<colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FFFF0000"/></colorScale>'))
    New-ViewBook (Join-Path $dir 'v2/設計書.xlsx') -Dxfs ($redFill + $boldFont) -Rows 4, 5 -Head '<cols><col min="3" max="4" width="0" hidden="1" customWidth="1"/></cols>' -Workbook '<workbookProtection lockStructure="1"/>' `
        -Filter ('<sheetProtection algorithmName="SHA-512" hashValue="x" saltValue="y" spinCount="1" sheet="1" objects="1" scenarios="1" formatCells="0" sort="0"/><autoFilter ref="A1:D9"><filterColumn colId="1"><filters blank="1"><filter val="済"/></filters></filterColumn>' +
            '<filterColumn colId="2"><customFilters and="1"><customFilter operator="greaterThan" val="1"/><customFilter operator="lessThan" val="5"/></customFilters></filterColumn></autoFilter>') -Format ($same +
        (& $rule 'B2:B9' 'type="cellIs" dxfId="1" priority="1" operator="equal"' '<formula>"未"</formula>') +
        (& $rule 'A2:A6' 'type="expression" dxfId="1" priority="2"' '<formula>$C2&gt;3</formula>') +
        (& $rule 'D2:D9' 'type="duplicateValues" dxfId="0" priority="4" stopIfTrue="1"' ''))
    $html = Join-Path $dir 'diff.html'
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2'); OutHtml = $html }
    Assert-Equal @(
        '一覧|シートの保護|変更|シートの保護: なし → あり（パスワードあり。できること: セルの書式、並べ替え）'
        '一覧|シートの保護|変更|ブックの構成（シートの追加・名前など）の保護: なし → あり'
        '一覧!B1|フィルター|追加|B 列の絞り込みを追加: 「済」（空白）'
        '一覧!C1:D1|列の表示|変更|C ～ D 列: 表示 → 非表示'
        '一覧!C1|フィルター|追加|C 列の絞り込みを追加: >「1」 かつ <「5」'
        '一覧!A2:A6|条件付き書式|変更|条件付き書式の範囲: A2:A9 → A2:A6（数式 =$C2>3（文字色 青・太字））'
        '一覧!B2:B9|条件付き書式|変更|条件付き書式: セルの値 = "未"（塗りつぶし 赤） → セルの値 = "未"（文字色 青・太字）'
        '一覧!C2:C9|条件付き書式|削除|条件付き書式を削除: カラースケール: 最小値 白 ～ 最大値 赤'
        '一覧!D2:D9|条件付き書式|追加|条件付き書式を追加: 重複する値（塗りつぶし 赤）、条件を満たせば停止'
        '一覧!A9|行の表示|変更|9 行目: 非表示 → 表示'
    ) @($d | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Change, $_.Detail }) 'フィルターで隠れた 4・5 行目は、行の表示には出さない'
    $data = [regex]::Match([System.IO.File]::ReadAllText($html), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value
    foreach ($kind in '条件付き書式', 'フィルター', '列の表示') { Assert-True ($data.Contains('"' + $kind + '"')) "画面にも出す: $kind" }

    $text = Get-HostText { $script:d = @(& $CompareExcel (Join-Path $dir 'v1') (Join-Path $dir 'v2') -Ignore 設定) }
    Assert-Equal 0 $script:d.Count
    Assert-Match $text '除いた差分: 設定 10 件'

    # 値の無い行をすべて隠した、テーブルの絞り込み、色での絞り込み、アイコン
    $fill = '<sheetFormatPr defaultRowHeight="18"'
    foreach ($v in 'v1', 'v2') {
        $path = Join-Path $dir "$v/表.xlsx"
        $cond = '<filterColumn colId="1"><filters><filter val="済"/></filters></filterColumn>'; $icon = '3Arrows'
        if ($v -eq 'v2') { $cond = '<filterColumn colId="1"><colorFilter dxfId="0"/></filterColumn><filterColumn colId="3"><top10 val="5"/></filterColumn>'; $icon = '3Flags' }
        New-ViewBook $path -Dxfs $redFill -Table ('<autoFilter ref="A1:D9">' + $cond + '</autoFilter><tableColumns count="4"/>') -Format (& $rule 'C2:C9' 'type="iconSet" priority="1"' ('<iconSet iconSet="' + $icon + '"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="num" val="6" gte="0"/></iconSet>'))
        if ($v -eq 'v2') { Set-TestZipParts $path @{ 'xl/worksheets/sheet1.xml' = (Read-ZipEntryText $path 'xl/worksheets/sheet1.xml').Replace($fill, $fill + ' zeroHeight="1"') } }
    }
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1/表.xlsx'); New = (Join-Path $dir 'v2/表.xlsx') }
    Assert-Equal @(
        '一覧|値や設定の無い行: 表示 → 非表示'
        '一覧!B1|テーブル「項目表」の B 列の絞り込み: 「済」 → 塗りつぶし 赤'
        '一覧!D1|テーブル「項目表」の D 列の絞り込みを追加: 上位 5 個'
        '一覧!C2:C9|条件付き書式: アイコン [-3Arrows-]{+3Flags+}: 0% / 33%…'
    ) @($d | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Detail })
}

Test-Case 'Compare-Excel: 行の挿入や、コピーで範囲が分かれただけの条件付き書式・非表示の行・フィルターは差分にしない' {
    $dir = New-TestDir
    $rule = { param([string] $Ref, [string] $Attributes, [string] $Body) '<conditionalFormatting sqref="{0}"><cfRule {1}>{2}</cfRule></conditionalFormatting>' -f $Ref, $Attributes, $Body }
    $filter = '<autoFilter ref="A1:D{0}"/>'
    $list = '<dataValidations><dataValidation type="list" showErrorMessage="1" sqref="{0}"><formula1>"未,済"</formula1>{1}</dataValidation></dataValidations>'
    $bar = '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>'
    $twin = '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{0F6AD0E2-0000-0000-0000-000000000001}</x14:id></ext></extLst>'
    $ext = '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{0F6AD0E2-0000-0000-0000-000000000001}"><x14:dataBar minLength="0" maxLength="100"/></x14:cfRule><xm:sqref>C2:C9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>'
    $hidden = '<cols><col min="2" max="2" width="9" hidden="1"/><col min="6" max="16384" width="9" hidden="1"/></cols>'
    New-ViewBook (Join-Path $dir 'v1.xlsx') -Head $hidden -Dxfs ($redFill + $boldFont) -Rows 5, 6 -Filter ($filter -f 9) -Format (
        (& $rule 'A2:D9' 'type="expression" dxfId="0" priority="1"' '<formula>$B2="済"</formula>') + (& $rule 'C2:C9' 'type="cellIs" dxfId="1" priority="2" operator="greaterThan"' '<formula>$C$9</formula>') +
        (& $rule 'C2:C9' 'type="dataBar" priority="3"' $bar) + ($list -f 'B2:B9', ''))
    # 1 行足し、範囲が分かれ、書式の番号が入れ替わり、データバーの細かい指定が付いた（書き方だけの違い）
    New-ViewBook (Join-Path $dir 'v2.xlsx') -Insert -Head $hidden -Dxfs ($boldFont + $redFill) -Rows 6, 7 -Filter ($filter -f 10) -Format (
        (& $rule 'A2:D5 A7:B10' 'type="expression" dxfId="1" priority="5"' '<formula>$B2="済"</formula>') + (& $rule 'A6:D6' 'type="expression" dxfId="1" priority="6"' '<formula>$B6="済"</formula>') +
        (& $rule 'C7:D10' 'type="expression" dxfId="1" priority="7"' '<formula>$B7="済"</formula>') + (& $rule 'C2:C10' 'type="cellIs" dxfId="0" priority="2" operator="greaterThan"' '<formula>$C$10</formula>') +
        (& $rule 'C2:C10' 'type="dataBar" priority="3"' ($bar + $twin)) + ($list -f 'B2:B4 B5:B10', '<formula2>0</formula2>') + $ext)
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1.xlsx'); New = (Join-Path $dir 'v2.xlsx') }
    Assert-Equal @('v2.xlsx|一覧!A3|行|追加') (Get-DiffKeys $d)

    # 非表示の行の番号が同じでも、行を足したので、別の行が隠れている
    New-ViewBook (Join-Path $dir 'v3.xlsx') -Rows 5; New-ViewBook (Join-Path $dir 'v4.xlsx') -Rows 5 -Insert
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v3.xlsx'); New = (Join-Path $dir 'v4.xlsx') }
    Assert-Equal @('一覧!A3|A3 ～ D3 の行を追加', '一覧!A5|5 行目: 表示 → 非表示', '一覧!A6|6 行目: 非表示 → 表示') @($d | ForEach-Object { '{0}|{1}' -f $_.Location, $(if ($_.Kind -eq '行') { 'A3 ～ D3 の行を追加' } else { $_.Detail }) })
}

Test-Case 'Compare-Excel: 図形のリンク先の変更を出し、版のフォルダが変わって書き方だけ変わった相対パスは出さない' {
    $dir = New-TestDir
    foreach ($v in 'v1', 'v2') {
        New-SettingsBook (Join-Path $dir "$v/設計書.xlsx")
        # v1 からは ../共通/規約.xlsx、v2 からは絶対パスで、同じファイルを指す
        $target = '../共通/規約.xlsx'
        if ($v -eq 'v2') { $target = 'file:///' + (Join-Path $dir '共通/規約.xlsx').Replace('\', '/').TrimStart('/') }
        $path = Join-Path $dir "$v/設計書.xlsx"; $part = 'xl/worksheets/_rels/sheet2.xml.rels'
        Set-TestZipParts $path @{ $part = (Read-ZipEntryText $path $part).Replace('https://example.com/a', $target) }
    }
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2') }
    Assert-Equal @() (Get-DiffKeys $d)
    $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    foreach ($v in 'v1', 'v2') {
        $path = Join-Path $dir "$v/図形.xlsx"
        New-SheetsBook $path ([ordered]@{ '画面' = @(, @('画面')) })
        Set-TestZipParts $path @{
            'xl/worksheets/sheet1.xml' = (Read-ZipEntryText $path 'xl/worksheets/sheet1.xml').Replace('</worksheet>', '<drawing xmlns:r="' + $rel + '" r:id="rId1"/></worksheet>')
            'xl/worksheets/_rels/sheet1.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $rel + '/drawing" Target="../drawings/drawing1.xml"/></Relationships>'
            'xl/drawings/_rels/drawing1.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $rel + '/hyperlink" Target="https://example.com/' + $v + '" TargetMode="External"/></Relationships>'
            'xl/drawings/drawing1.xml' = '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="ボタン 1"><a:hlinkClick xmlns:r="' + $rel + '" r:id="rId1"/></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>戻る</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>'
        }
    }
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1/図形.xlsx'); New = (Join-Path $dir 'v2/図形.xlsx') }
    Assert-Equal @('図形.xlsx|画面!B3|リンク先|変更') (Get-DiffKeys $d)
    Assert-Match $d[0].Detail '^図形「ボタン 1」のリンク先: '
}

function New-WordSettingsDoc {
    #     ヘッダー・フッター（ページ番号の欄つき）・脚注・リンクのある Word 文書
    param([string] $Path, [string] $Header, [string] $Page, [string] $Footer, [string] $Note, [string] $Url, [switch] $Insert)
    $body = @('1. 目的', '資料を見る', '以上')
    if ($Insert) { $body = @('1. 目的', '挿入した段落', '資料を見る', '以上') }
    New-WordDoc $Path $body
    $w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $p = { param([string] $Text) '<w:p><w:r><w:t>' + $Text + '</w:t></w:r></w:p>' }
    $parts = @{
        'word/header1.xml' = "<w:hdr $w>" + (& $p $Header) + '</w:hdr>'
        'word/footer1.xml' = "<w:ftr $w>" + '<w:p><w:r><w:t xml:space="preserve">- </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>' + $Page + '</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> -</w:t></w:r></w:p>' + $(if ($Footer) { & $p $Footer }) + '</w:ftr>'
        'word/footnotes.xml' = "<w:footnotes $w>" + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1">' + (& $p $Note) + '</w:footnote></w:footnotes>'
        'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId71" Type="' + $rel + '/header" Target="header1.xml"/><Relationship Id="rId72" Type="' + $rel + '/footer" Target="footer1.xml"/><Relationship Id="rId73" Type="' + $rel + '/footnotes" Target="footnotes.xml"/><Relationship Id="rId74" Type="' + $rel + '/hyperlink" Target="' + $Url + '" TargetMode="External"/></Relationships>'
    }
    $xml = Read-ZipEntryText $Path 'word/document.xml'
    $xml = $xml.Replace('<w:r><w:t xml:space="preserve">資料を見る', '<w:hyperlink xmlns:r="' + $rel + '" r:id="rId74"><w:r><w:t>資料を見る')
    $xml = [regex]::Replace($xml, '(<w:hyperlink [^>]*>.*?</w:r>)', '$1</w:hyperlink>')
    $xml = $xml.Replace('</w:body>', '<w:sectPr xmlns:r="' + $rel + '"><w:headerReference w:type="default" r:id="rId71"/><w:footerReference w:type="default" r:id="rId72"/></w:sectPr></w:body>')
    $parts['word/document.xml'] = $xml
    Set-TestZipParts $Path $parts
}

Test-Case 'Compare-Excel: Word のヘッダー・フッター・脚注・コメント・リンク先も比べ、ページ番号の欄の値は比べない' {
    $dir = New-TestDir
    New-WordSettingsDoc (Join-Path $dir 'v1/手順書.docx') '受注管理システム' '1' '社外秘' '初版の注' 'https://example.com/a'
    New-WordSettingsDoc (Join-Path $dir 'v2/手順書.docx') '販売管理システム' '7' '' '改訂した注' 'https://example.com/b' -Insert
    New-WordSettingsDoc (Join-Path $dir 'v1/同じ.docx') '受注管理システム' '1' '社外秘' '注' 'https://example.com/a'
    New-WordSettingsDoc (Join-Path $dir 'v2/同じ.docx') '受注管理システム' '7' '社外秘' '注' 'https://example.com/a'
    New-WordSettingsDoc (Join-Path $dir 'v1/版だけ.docx') '手順書 第1.0版 2026/12/01' '1' '' '注' 'https://example.com/a'
    New-WordSettingsDoc (Join-Path $dir 'v2/版だけ.docx') '手順書 第1.1版 2026/12/20' '1' '' '注' 'https://example.com/a'
    # ヘッダーの無い文書に足しても、シートの追加ではなく行の追加にする
    New-WordDoc (Join-Path $dir 'v1/足す.docx') @('1. 目的', '資料を見る', '以上')
    New-WordSettingsDoc (Join-Path $dir 'v2/足す.docx') '受注管理システム' '1' '' '' 'https://example.com/a'
    foreach ($v in 'v1', 'v2') {
        $path = Join-Path $dir "$v/コメント.docx"
        New-WordDoc $path @('本文')
        $w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        Set-TestZipParts $path @{
            'word/document.xml' = "<w:document $w>" + '<w:body><w:p><w:commentRangeStart w:id="0"/><w:r><w:t>本文</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p></w:body></w:document>'
            'word/comments.xml' = "<w:comments $w>" + '<w:comment w:id="0" w:author="佐藤"><w:p><w:r><w:t>' + $(if ($v -eq 'v1') { '確認中' } else { '確認しました' }) + '</w:t></w:r></w:p></w:comment></w:comments>'
        }
    }
    $html = Join-Path $dir 'diff.html'
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2'); OutHtml = $html }
    $of = { param([string] $Name) @($d | Where-Object File -eq $Name | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Change, $_.Tag }) }
    Assert-Equal @('本文!A2|行|追加|', '本文!A3|リンク先|変更|', 'ヘッダー!A1|値|変更|', 'フッター!A2|行|削除|', '脚注!A1|値|変更|') (& $of '手順書.docx')
    Assert-Equal @() (& $of '同じ.docx')
    Assert-Equal @('ヘッダー!A1|値|変更|版情報') (& $of '版だけ.docx')
    Assert-Equal @('本文!A2|リンク先|追加|', 'ヘッダー!A1|行|追加|', 'フッター!A1|行|追加|') (& $of '足す.docx')
    Assert-Equal @('コメント|変更') @($d | Where-Object File -eq 'コメント.docx' | ForEach-Object { '{0}|{1}' -f $_.Kind, $_.Change })
}

Test-Case 'Compare-Excel: マクロ付きの Word（.docm）も比べ、中身を読めないファイル（PowerPoint・PDF など）は、違うものだけを「未比較」と知らせる' {
    $dir = New-TestDir
    foreach ($v in 'v1', 'v2') {
        New-WordDoc (Join-Path $dir "$v/手順書.docm") @('手順', $(if ($v -eq 'v1') { '受注を登録する' } else { '受注を更新する' }))
        [System.IO.File]::WriteAllText((Join-Path $dir "$v/同じ.pdf"), 'same')
        [System.IO.File]::WriteAllText((Join-Path $dir "$v/説明.pptx"), $v)
        [System.IO.File]::WriteAllText((Join-Path $dir "$v/写真.png"), $v)
        [System.IO.File]::WriteAllText((Join-Path $dir "$v/取込.csv"), $v)
        [System.IO.File]::WriteAllText((Join-Path $dir "$v/同じ.txt"), 'same')
    }
    [System.IO.File]::WriteAllText((Join-Path $dir 'v1/消した.pdf'), 'x')
    [System.IO.File]::WriteAllText((Join-Path $dir 'v2/足した.vsdx'), 'x')
    $out = Join-Path $dir '結果.xlsx'
    $html = Join-Path (Join-Path $dir 'v2') 'diff.html'
    [System.IO.File]::WriteAllText($html, '前回の結果')
    $text = Get-HostText { $script:d = @(& $CompareExcel -Old (Join-Path $dir 'v1') -New (Join-Path $dir 'v2') -OutXlsx $out -OutHtml $html 3>&1 | ForEach-Object { if ($_ -is [System.Management.Automation.WarningRecord]) { Write-Host $_.Message } else { $_ } }) }
    Assert-Equal @('手順書.docm|本文!A2|変更') @($script:d | ForEach-Object { '{0}|{1}|{2}' -f $_.File, $_.Location, $_.Change })
    Assert-Match $text '中身を比べられないファイル（PowerPoint・PDF・CSV など）に、旧と新で違うものが 4 件あります。開いて確かめてください: '
    foreach ($n in '説明.pptx（変更）', '消した.pdf（削除）', '足した.vsdx（追加）', '取込.csv（変更）') { Assert-Match $text ([regex]::Escape($n)) }
    Assert-NotMatch $text '同じ\.pdf|同じ\.txt|写真|diff\.html（'
    Assert-Match $text '5 ファイル: 差分あり 1 / 未比較 4 / 差分 1 件'
    $data = [regex]::Match([System.IO.File]::ReadAllText($html), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    Assert-Equal @('差分あり', '未比較', '未比較', '未比較', '未比較') @($data.files | ForEach-Object { $_.state } | Sort-Object)
}

Test-Case 'Compare-Excel: Word のテキストボックスは、互換用の写しを二重に読まず、それのある段落の下の行として比べる' {
    $dir = New-TestDir
    $make = {
        param([string] $Path, [string] $BoxText)
        $ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml"'
        $box = '<w:txbxContent><w:p><w:r><w:t>' + $BoxText + '</w:t></w:r></w:p></w:txbxContent>'
        $body = '<w:p><w:r><w:t>画面のイメージ</w:t></w:r><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>' + $box + '</w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>' + $box + '</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>' +
            '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>項目</w:t></w:r></w:p><w:p><w:r><w:t>（必須）</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>桁数</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>以上</w:t></w:r></w:p>'
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Path) | Out-Null
        $fs = [System.IO.File]::Create($Path)
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        $sw = New-Object System.IO.StreamWriter($zip.CreateEntry('word/document.xml').Open(), (New-Object System.Text.UTF8Encoding($false)))
        $sw.Write('<w:document ' + $ns + '><w:body>' + $body + '</w:body></w:document>')
        $sw.Dispose(); $zip.Dispose(); $fs.Dispose()
    }
    & $make (Join-Path $dir 'v1/画面.docx') '検索ボタンを押す'
    & $make (Join-Path $dir 'v2/画面.docx') '検索ボタンを押すと一覧を表示する'
    $out = Join-Path $dir 'diff.html'
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2'); OutHtml = $out }
    Assert-Equal @('本文!A2|値|変更|検索ボタンを押す|検索ボタンを押すと一覧を表示する') @($d | ForEach-Object { '{0}|{1}|{2}|{3}|{4}' -f $_.Location, $_.Kind, $_.Change, $_.Old, $_.New }) '段落（A1）にテキストボックスの文字は入らない'
    $html = [System.IO.File]::ReadAllText($out)
    $data = [regex]::Match($html, 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    $cells = $data.files[0].sheets[0].new.c
    Assert-Equal '画面のイメージ|検索ボタンを押すと一覧を表示する' ('{0}|{1}' -f $cells.'1,1', $cells.'2,1')
    Assert-Equal "項目`n（必須）|桁数|以上" ('{0}|{1}|{2}' -f $cells.'3,1', $cells.'3,2', $cells.'4,1') 'セルの中の段落は改行でつなぐ'
}

Test-Case 'Compare-Excel: グラフ・SmartArt の文字の違いも出し、セルを参照する文字と、保存し直して変わる番号は差分にしない' {
    $dir = New-TestDir
    foreach ($v in 'v1', 'v2') { foreach ($n in '文字', '番号', '足す', '消す') { New-Item -ItemType Directory -Force -Path (Join-Path $dir $v) | Out-Null; New-ChartSearchBook (Join-Path $dir "$v/$n.xlsx") } }
    $path = Join-Path $dir 'v2/文字.xlsx'
    Edit-ZipText $path 'xl/diagrams/data1.xml' { param($x) $x.Replace('承認', '部長の承認') }
    Edit-ZipText $path 'xl/charts/chart1.xml' { param($x) $x.Replace('売上の推移', '販売の推移').Replace('>目標<', '>計画<') }
    Edit-ZipText $path 'xl/charts/chart2.xml' { param($x) $x.Replace('グラフシートのタイトル', '全社の売上') }
    # 参照の番号と、セルから写した系列名（元のセルの差分に出る）
    $path = Join-Path $dir 'v2/番号.xlsx'
    foreach ($part in 'xl/drawings/drawing1.xml', 'xl/drawings/_rels/drawing1.xml.rels') { Edit-ZipText $path $part { param($x) $x.Replace('"rIdCh"', '"rId91"').Replace('"rIdDm"', '"rId92"') } }
    Edit-ZipText $path 'xl/charts/chart1.xml' { param($x) $x.Replace('>実績<', '>実績値<') }
    # SmartArt を足す・消す
    foreach ($p in 'v1/足す.xlsx', 'v2/消す.xlsx') { Edit-ZipText (Join-Path $dir $p) 'xl/drawings/drawing1.xml' { param($x) [regex]::Replace($x, '<xdr:twoCellAnchor>(?:(?!</xdr:twoCellAnchor>).)*name="図表 1".*?</xdr:twoCellAnchor>', '') } }

    $html = Join-Path $dir 'diff.html'
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2'); OutHtml = $html }
    $of = { param([string] $Name) @($d | Where-Object File -eq $Name | ForEach-Object { '{0}|{1}|{2}|{3}|{4}' -f ($_.Location -replace '!.*'), $_.Kind, $_.Change, ($_.Old -replace "`n", '↵'), ($_.New -replace "`n", '↵') }) }
    $text = @(& $of '文字.xlsx')
    Assert-Equal 3 $text.Count ($text -join ' // ')
    Assert-Equal @('S|図形|変更|受付↵審査↵（2 日以内）↵承認|受付↵審査↵（2 日以内）↵部長の承認', 'グラフ1|図形|変更|グラフシートのタイトル|全社の売上') @($text | Where-Object { $_ -notmatch '推移' })
    $change = @($d | Where-Object { $_.File -eq '文字.xlsx' -and $_.Old -match '推移' })[0]
    Assert-Match $change.Old '売上の推移'; Assert-Match $change.Old '目標'
    Assert-Match $change.New '販売の推移'; Assert-Match $change.New '計画'
    Assert-Equal $false ($change.Old -match '実績') 'セルを参照する系列名は、セルの差分に出るので除く'
    Assert-Equal @() (& $of '番号.xlsx')
    Assert-Equal @('S|図形|追加||（図表 1）受付↵審査↵（2 日以内）↵承認') (& $of '足す.xlsx')
    Assert-Equal @('S|図形|削除|（図表 1）受付↵審査↵（2 日以内）↵承認|') (& $of '消す.xlsx')
    $data = [regex]::Match([System.IO.File]::ReadAllText($html), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    $sheet = @(@($data.files | Where-Object name -eq '文字.xlsx')[0].sheets | Where-Object name -eq 'S')[0]
    Assert-Match (@($sheet.new.sh | Where-Object n -eq '図表 1')[0].t) '部長の承認' '差分の画面の図にも、中の文字を出す'
}

Test-Case 'Compare-Excel: Word のグラフ・SmartArt の文字とグラフの数値を、それのある段落の下の行として比べる' {
    $dir = New-TestDir
    foreach ($v in 'v1', 'v2') { New-Item -ItemType Directory -Force -Path (Join-Path $dir $v) | Out-Null; foreach ($n in '文字', '数値', '同じ', '消す') { New-ChartWordDoc (Join-Path $dir "$v/$n.docx") } }
    Edit-ZipText (Join-Path $dir 'v2/文字.docx') 'word/diagrams/data1.xml' { param($x) $x.Replace('承認', '部長の承認') }
    Edit-ZipText (Join-Path $dir 'v2/文字.docx') 'word/charts/chart1.xml' { param($x) $x.Replace('東京支店', '大阪支店') }
    Edit-ZipText (Join-Path $dir 'v2/数値.docx') 'word/charts/chart1.xml' { param($x) $x.Replace('>777<', '>888<') }
    # 保存し直すと、参照の番号や、数値の最後の桁が変わることがある
    foreach ($part in 'word/document.xml', 'word/_rels/document.xml.rels') { Edit-ZipText (Join-Path $dir 'v2/同じ.docx') $part { param($x) $x.Replace('"rIdCh"', '"rId91"').Replace('"rIdDm"', '"rId92"') } }
    foreach ($v in @('v1', '0.1'), @('v2', '0.10000000000000001')) { Edit-ZipText (Join-Path $dir "$($v[0])/同じ.docx") 'word/charts/chart1.xml' { param($x) $x.Replace('>777<', '>' + $v[1] + '<') } }
    Edit-ZipText (Join-Path $dir 'v2/消す.docx') 'word/document.xml' { param($x) [regex]::Replace($x, '<w:drawing>(?:(?!</w:drawing>).)*relIds.*?</w:drawing>', '') }

    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2') }
    $of = { param([string] $Name) @($d | Where-Object File -eq $Name) }
    $text = @(& $of '文字.docx')
    Assert-Equal @('本文!A2|値|変更', '本文!A3|値|変更') @($text | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Change })
    Assert-Match $text[0].Old '^（グラフ）売上の推移'
    Assert-Match $text[0].Old '東京支店'; Assert-Match $text[0].New '大阪支店'
    Assert-Equal '（SmartArt）受付↵審査↵（2 日以内）↵部長の承認' ($text[1].New -replace "`n", '↵')
    $number = @(& $of '数値.docx')
    Assert-Equal 1 $number.Count
    Assert-Match $number[0].Old '777'; Assert-Match $number[0].New '888'
    Assert-Equal @() (& $of '同じ.docx')
    Assert-Equal @('本文!A3|行|削除') @((& $of '消す.docx') | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Change })
}

$script:picKeys = @{ A = 'Old'; B = 'New'; C = 'Logo' }
function New-PictureDoc {
    #     画像のある Word 文書。Body は New-WordDoc と同じで、「@A」「@B:300」（:幅。ピクセル）は、画像 A〜C だけの段落・セル。
    #     Vml: 古い書き方の絵（v:imagedata）にする。Header: ヘッダーに置く画像。Id: 画像の番号の始まり
    param([string] $Path, [object[]] $Body, [switch] $Vml, [string] $Header, [int] $Id = 1)
    New-WordDoc $Path $Body
    $relNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $script:picParts = @{}; $script:picRels = ''; $script:picNo = $Id
    $add = {
        param([string] $Key)
        $script:picRels += '<Relationship Id="rId{0}" Type="{1}/image" Target="media/image{0}.png"/>' -f $script:picNo, $relNs
        $script:picParts["word/media/image$($script:picNo).png"] = [Convert]::FromBase64String($script:TestPng[$script:picKeys[$Key]])
        $script:picNo++
        return 'rId' + ($script:picNo - 1)
    }
    $xml = [regex]::Replace((Read-ZipEntryText $Path 'word/document.xml'), '<w:t xml:space="preserve">@(\w)(?::(\d+))?</w:t>', {
            param($m)
            $width = 100
            if ($m.Groups[2].Success) { $width = [int]$m.Groups[2].Value }
            $rid = & $add $m.Groups[1].Value
            if ($Vml) { return '<w:object><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:75pt;height:37.5pt"><v:imagedata xmlns:r="' + $relNs + '" r:id="' + $rid + '"/></v:shape></w:object>' }
            $pic = '<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="{0}" cy="{1}"/><wp:docPr id="1" name="図 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip xmlns:r="{2}" r:embed="{3}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
            return $pic -f ($width * 9525), (50 * 9525), $relNs, $rid
        })
    if ($Header) {
        $script:picParts['word/header1.xml'] = '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:75pt;height:37.5pt"><v:imagedata xmlns:r="' + $relNs + '" r:id="rId1"/></v:shape></w:pict></w:r></w:p></w:hdr>'
        $script:picParts['word/_rels/header1.xml.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + $relNs + '/image" Target="media/logo.png"/></Relationships>'
        $script:picParts['word/media/logo.png'] = [Convert]::FromBase64String($script:TestPng[$script:picKeys[$Header]])
        $script:picRels += '<Relationship Id="rIdH" Type="' + $relNs + '/header" Target="header1.xml"/>'
        $xml = $xml.Replace('</w:body>', '<w:sectPr><w:headerReference xmlns:r="' + $relNs + '" w:type="default" r:id="rIdH"/></w:sectPr></w:body>')
    }
    $script:picParts['word/document.xml'] = $xml
    $script:picParts['word/_rels/document.xml.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $script:picRels + '</Relationships>'
    Set-TestZipParts $Path $script:picParts
}

Test-Case 'Compare-Excel: Word の画像の貼り替え・追加・削除・移動・大きさを出し、手前に段落を足しただけなら出さない' {
    $dir = New-TestDir
    $pair = {
        param([string] $Name, [object[]] $Old, [object[]] $New, [hashtable] $OldArgs = @{}, [hashtable] $NewArgs = @{})
        New-PictureDoc (Join-Path $dir "v1/$Name.docx") $Old @OldArgs
        New-PictureDoc (Join-Path $dir "v2/$Name.docx") $New @NewArgs
    }
    $base = @('1. 検索', '@A', '2. 登録', '@B', '3. 削除', '削除の画面')
    & $pair '貼り替え' $base @('1. 検索', '@A', '2. 登録', '@C', '3. 削除', '削除の画面')
    & $pair '段落' $base @('はじめに', '1. 検索', '説明の文', '@A', '2. 登録', '@B', '3. 削除', '削除の画面')
    & $pair '追加' $base @('1. 検索', '@A', '2. 登録', '@B', '3. 削除', '削除の画面', '@C')
    & $pair '削除' $base @('1. 検索', '2. 登録', '@B', '3. 削除', '削除の画面')
    & $pair '移動' $base @('1. 検索', '2. 登録', '@B', '3. 削除', '削除の画面', '@A')
    & $pair '大きさ' $base @('1. 検索', '@A', '2. 登録', '@B:200', '3. 削除', '削除の画面')
    # 同じ印を何度も使う文書の途中に足しても、後ろの印は動いたことにならない
    & $pair '同じ印' @('a', '@A', 'b', '@A') @('a', '@A', '新しい行', '@A', 'b', '@A')
    & $pair '表' @('一覧', @(@('名前', '画面'), @('検索', '@A'))) @('一覧', @(@('名前', '画面'), @('検索', '@B')))
    & $pair 'オブジェクト' @('表', '@A', '以上') @('表', '@B', '以上') @{ Vml = $true } @{ Vml = $true }
    # 保存し直すと、画像の番号とファイル名が変わることがある
    & $pair '同じ' $base $base @{ Header = 'A' } @{ Header = 'A'; Id = 41 }
    & $pair 'ロゴ' @('本文') @('本文') @{ Header = 'A' } @{ Header = 'B' }
    & $pair 'ロゴを足す' @('本文') @('本文') @{} @{ Header = 'B' }
    & $pair '画像だけ' @('@A') @('@B')

    $html = Join-Path $dir 'diff.html'
    $d = Invoke-Compare @{ Old = (Join-Path $dir 'v1'); New = (Join-Path $dir 'v2'); OutHtml = $html }
    $of = { param([string] $Name) @($d | Where-Object File -eq "$Name.docx" | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Change }) }
    Assert-Equal @('本文!A2|画像|変更') (& $of '貼り替え')
    Assert-Equal @('本文!A1|行|追加', '本文!A3|行|追加') (& $of '段落')
    Assert-Equal @('本文!A4|画像|追加') (& $of '追加')
    Assert-Equal @('本文!A1|画像|削除') (& $of '削除')
    Assert-Equal @('本文!A4|画像|移動') (& $of '移動')
    Assert-Equal @('本文!A2|画像|移動') (& $of '大きさ')
    Assert-Match @($d | Where-Object File -eq '大きさ.docx')[0].Detail '^画像の大きさを変更: '
    Assert-Equal @('本文!A2|画像|追加', '本文!A2|行|追加') @(& $of '同じ印' | Sort-Object)
    Assert-Equal @('本文!B3|画像|変更') (& $of '表')
    Assert-Equal @('本文!A1|画像|変更') (& $of 'オブジェクト')
    Assert-Equal @() (& $of '同じ')
    Assert-Equal @('ヘッダー!A1|画像|変更') (& $of 'ロゴ')
    Assert-Equal @('ヘッダー!A1|画像|追加') (& $of 'ロゴを足す')
    Assert-Equal @('本文!A1|画像|変更') (& $of '画像だけ')

    # 差分の画面では、段落の文字の下に、行を高くして画像を置く。名前が同じ画像も区別できる
    $data = [regex]::Match([System.IO.File]::ReadAllText($html), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    $sheet = @(@($data.files | Where-Object name -eq '貼り替え.docx')[0].sheets | Where-Object name -eq '本文')[0]
    Assert-Equal @('図 1|1', '図 1（2 つ目）|2') @($sheet.new.sh | ForEach-Object { '{0}|{1}' -f $_.n, $_.r1 })
    Assert-Equal $true ($sheet.new.h.'2' -ge $sheet.new.sh[1].oy + $sheet.new.sh[1].h) '画像が次の行に重ならない'
}

Test-Case 'Compare-Excel: -Versions で、版数だけが違うファイル・版のフォルダを版数の順に続けて比べる' {
    $dir = New-TestDir
    $hist = Join-Path $dir '履歴'
    New-Item -ItemType Directory -Path $hist | Out-Null
    New-TableBook (Join-Path $hist '画面設計書_v1.1.xlsx') @('項目', '桁数') @(@('受注番号', '12'), @('受注日', '8'))
    New-TableBook (Join-Path $hist '画面設計書_v1.0.xlsx') @('項目', '桁数') @(@('受注番号', '10'), @('受注日', '8'))
    New-TableBook (Join-Path $hist '画面設計書_v1.2.xlsx') @('項目', '桁数') @(@('受注番号', '12'), @('受注日', '8'), @('顧客', '40'))
    New-TableBook (Join-Path $hist 'メモ.xlsx') @('メモ') @(, @('版数の無いファイルは比べない'))
    $out = Join-Path $dir 'history.html'
    $d = Invoke-Compare @{ Versions = @($hist); OutHtml = $out }
    Assert-Equal @('画面設計書_v1.1.xlsx（v1.0 → v1.1）|Data!B2|値|変更', '画面設計書_v1.2.xlsx（v1.1 → v1.2）|Data!A4|行|追加') @($d | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.File, $_.Location, $_.Kind, $_.Change })
    $data = [regex]::Match([System.IO.File]::ReadAllText($out), 'var DATA = (\{.*?\});\r?\n').Groups[1].Value | ConvertFrom-Json
    Assert-Equal @('画面設計書_v1.1.xlsx（v1.0 → v1.1）', '画面設計書_v1.2.xlsx（v1.1 → v1.2）') @($data.files | ForEach-Object { $_.name }) '版ごとに 1 つずつ並べる'

    # 版のフォルダを並べる（順が逆でも版数の順にする）
    foreach ($v in @('v1.0', 'v1.1', 'v1.2')) {
        New-Item -ItemType Directory -Path (Join-Path $dir $v) | Out-Null
        Copy-Item -LiteralPath (Join-Path $hist ('画面設計書_{0}.xlsx' -f $v)) -Destination (Join-Path $dir ('{0}/画面設計書.xlsx' -f $v))
    }
    $d = Invoke-Compare @{ Versions = @((Join-Path $dir 'v1.2'), (Join-Path $dir 'v1.0'), (Join-Path $dir 'v1.1')) }
    Assert-Equal @('画面設計書.xlsx（v1.0 → v1.1）|Data!B2', '画面設計書.xlsx（v1.1 → v1.2）|Data!A4') @($d | ForEach-Object { '{0}|{1}' -f $_.File, $_.Location })

    Assert-Throws { & $CompareExcel -Versions (Join-Path $hist '画面設計書_v1.0.xlsx') 6>$null } '2 つ以上'
    Assert-Throws { & $CompareExcel -Versions (Join-Path $dir 'v1.0') 6>$null } '版数'
}

Test-Case 'Compare-Excel: ファイルとフォルダを混ぜて指定するとエラー' {
    Assert-Throws { & $CompareExcel -Old (Join-Path $cmpDir 'v1') -New (Join-Path $cmpDir 'v2/同じ.xlsx') 6>$null } '両方とも'
}

Test-Case 'Compare-Excel: -OutMarkedDir の入力規則は、ワークシート直下のスキーマの順の位置に入れる（ユーザー設定のビュー・データバーの中には入れない）' {
    $dir = New-TestDir
    $null = New-Item -ItemType Directory -Path (Join-Path $dir 'old'), (Join-Path $dir 'new')
    $sheets = { param($v) [ordered]@{ 'ビュー' = @(@('No', '値'), @('1', $v)); 'データバー' = @(@('No', '値'), @('1', $v)) } }
    New-SheetsBook (Join-Path $dir 'old/a.xlsx') (& $sheets '10')
    $new = Join-Path $dir 'new/a.xlsx'
    New-SheetsBook $new (& $sheets '15')
    # ユーザー設定のビュー（中に pageMargins・pageSetup がある）と、データバー（Excel 2010 以降は cfRule の中に extLst を書く）
    $view = '<customSheetViews><customSheetView guid="{8C3A1F2B-5D4E-4F6A-9B7C-0D1E2F3A4B5C}"><selection activeCell="A1" sqref="A1"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait"/></customSheetView></customSheetViews>'
    $bar = '<conditionalFormatting sqref="B2"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{78C0D931-6437-407D-A8EE-F0AAD7539E65}</x14:id></ext></extLst></cfRule></conditionalFormatting>'
    Edit-ZipText $new 'xl/worksheets/sheet1.xml' { param($t) $t.Replace('<pageMargins', $view + '<pageMargins') }
    Edit-ZipText $new 'xl/worksheets/sheet2.xml' { param($t) $t.Replace('<pageMargins', $bar + '<pageMargins') }
    $outDir = Join-Path $dir 'marked'
    $null = Invoke-Compare @{ Old = (Join-Path $dir 'old'); New = (Join-Path $dir 'new'); OutMarkedDir = $outDir }
    $marked = Join-Path $outDir 'a.xlsx'
    Test-XlsxWellFormed $marked
    foreach ($s in @(@('sheet1', 'customSheetViews'), @('sheet2', 'conditionalFormatting'))) {
        $doc = [xml](Read-ZipEntryText $marked "xl/worksheets/$($s[0]).xml")
        Assert-Equal @('dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'autoFilter', $s[1], 'dataValidations', 'pageMargins', 'pageSetup') @($doc.DocumentElement.ChildNodes | ForEach-Object { $_.LocalName }) "$($s[0]) のワークシート直下の要素"
        Assert-Equal 1 $doc.GetElementsByTagName('dataValidations').Count "$($s[0]) の入力規則は 1 か所だけ"
    }
}

Test-Case 'Compare-Excel: -Versions で -OutMarkedDir を付けると、写しは拡張子の前に版の組を付けた名前で保存する' {
    $dir = New-TestDir
    $hist = Join-Path $dir '履歴'
    New-Item -ItemType Directory -Path $hist | Out-Null
    foreach ($v in @(@('1.0', '10'), @('1.1', '11'), @('1.2', '12'))) { New-TableBook (Join-Path $hist "画面設計書_v$($v[0]).xlsx") @('項目', '桁数') @(, @('受注番号', $v[1])) }
    $outDir = Join-Path $dir 'marked'
    $null = Invoke-Compare @{ Versions = @($hist); OutMarkedDir = $outDir }
    Assert-Equal @('画面設計書_v1.1（v1.0 → v1.1）.xlsx', '画面設計書_v1.2（v1.1 → v1.2）.xlsx') @(Get-ChildItem -LiteralPath $outDir -File | ForEach-Object { $_.Name } | Sort-Object)
    Test-XlsxWellFormed (Join-Path $outDir '画面設計書_v1.1（v1.0 → v1.1）.xlsx')

    # 版のフォルダを並べたとき（どの版も同じ名前）も、写しが重ならない
    foreach ($v in @('v1.0', 'v1.1', 'v1.2')) {
        New-Item -ItemType Directory -Path (Join-Path $dir $v) | Out-Null
        Copy-Item -LiteralPath (Join-Path $hist ('画面設計書_{0}.xlsx' -f $v)) -Destination (Join-Path $dir ('{0}/画面設計書.xlsx' -f $v))
    }
    $outDir = Join-Path $dir 'marked2'
    $null = Invoke-Compare @{ Versions = @((Join-Path $dir 'v1.0'), (Join-Path $dir 'v1.1'), (Join-Path $dir 'v1.2')); OutMarkedDir = $outDir }
    Assert-Equal @('画面設計書（v1.0 → v1.1）.xlsx', '画面設計書（v1.1 → v1.2）.xlsx') @(Get-ChildItem -LiteralPath $outDir -File | ForEach-Object { $_.Name } | Sort-Object)
}

Test-Case 'Compare-Excel: -CheckHistory の改訂履歴のシートが無い・追記が無いという差分は、-OutXlsx の差分一覧の「変更後」に内容を書く' {
    foreach ($case in @(@('改訂履歴', '改訂履歴に追記がありません（ほかのシートの変更: 2 件）'), @('履歴', '改訂履歴のシートが見つかりません（-HistorySheet の「改訂履歴|変更履歴|改版履歴|更新履歴|改訂記録」に一致する名前のシート）'))) {
        $dir = New-TestDir
        New-HistoryBooks $dir @() -HistoryName $case[0]
        $out = Join-Path $dir 'diff.xlsx'
        $null = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx'); CheckHistory = $true; OutXlsx = $out }
        $sheet = Read-XlsxSheet -Path $out -Index 1
        $row = @(2..$sheet.Rows.Count | Where-Object { $sheet.Rows[$_]['E'] -eq '改訂履歴' } | ForEach-Object { $sheet.Rows[$_] })
        Assert-Equal 1 $row.Count $case[0]
        Assert-Equal '記載なし' $row[0]['F']
        Assert-Equal $case[1] $row[0]['H'] '変更前・変更後が無いので、変更後に内容'
    }
}

Test-Case 'Compare-Excel: -OutXlsx のリンク先は、ファイル名の #・%・空白を %xx にする（日本語はそのまま。別のファイルを開かない）' {
    $dir = New-TestDir
    $name = '設計 #1 %41.xlsx'
    $null = New-Item -ItemType Directory -Path (Join-Path $dir 'old'), (Join-Path $dir 'new')
    New-TableBook (Join-Path $dir "old/$name") @('項目', '桁数') @(, @('受注番号', '10'))
    New-TableBook (Join-Path $dir "new/$name") @('項目', '桁数') @(, @('受注番号', '12'))
    $out = Join-Path $dir 'diff.xlsx'
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old'); New = (Join-Path $dir 'new'); OutXlsx = $out }
    $link = @((Read-XlsxSheet -Path $out -Index 1).Links)[0]
    Assert-Match $link.Target '^file:///.*[\\/]設計%20%231%20%2541\.xlsx$'
    Assert-Equal "'Data'!B2" $link.Location
    # %xx を戻すと、比べたファイルのパスになる（「#1」から後ろをブックの中の場所と読んだり、「%41」を「A」と読んだりしない）
    Assert-Equal $diffs[0].Path.TrimStart('/') ([System.Uri]::UnescapeDataString($link.Target.Substring('file:///'.Length)))
    Assert-Match @((Read-XlsxSheet -Path $out -Index 2).Links)[0].Target '設計%20%231%20%2541\.xlsx$' 'ファイル別のリンクも'
}

Test-Case 'Compare-Excel: 行を削除して番号を振り直しても、似た別の行と取り違えず、削除した行と番号の変更だけを出す' {
    $dir = New-TestDir
    # 画面項目定義: 5 番目の希望納品日を削除し、下の No を振り直す（同じ列に値のある行どうしは、値がすべて違っても似ている度合いが 0.5 以上）
    $items = @(
        @('受注日', 'orderDate', '日付', '日付', '10', '○'), @('顧客コード', 'customerCd', 'テキスト', '半角英数', '8', '○'),
        @('顧客名', 'customerName', 'ラベル', '文字', '100', ''), @('支払方法', 'paymentMethod', '選択', '－', '1', '○'),
        @('希望納品日', 'deliveryDate', '日付', '日付', '10', ''), @('配送時間帯', 'deliveryTimeKbn', '選択', '－', '2', ''),
        @('備考', 'remarks', 'テキストエリア', '文字', '500', ''), @('受注明細', 'detailList', '一覧', '－', '', ''),
        @('明細番号', 'detail.lineNo', 'ラベル', '数値', '3', ''), @('商品コード', 'detail.productCd', 'テキスト', '半角英数', '10', '○'))
    $numbered = { param($list) $no = 0; @(, @('No', '項目名', '項目ID', '区分', '型', '桁数', '必須')) + @($list | ForEach-Object { $no++; , (@("$no") + $_) }) }
    # コード一覧: 支払方法のクレジットカードを削除し、代金引換の表示順を 3 → 2 にする
    $codes = @(@('コード区分ID', 'コード区分名', 'コード値', '表示名', '表示順'),
        @('C001', '受注ステータス', '10', '受付', '1'), @('C001', '受注ステータス', '20', '出荷指示済', '2'),
        @('C002', '支払方法', '1', '銀行振込', '1'), @('C002', '支払方法', '2', 'クレジットカード', '2'), @('C002', '支払方法', '3', '代金引換', '3'),
        @('C003', '顧客区分', '1', '法人', '1'), @('C003', '顧客区分', '2', '個人', '2'))
    $newCodes = @($codes[0..3]) + @(, @('C002', '支払方法', '3', '代金引換', '2')) + @($codes[6..7])
    New-SheetsBook (Join-Path $dir 'old.xlsx') ([ordered]@{ '画面項目定義' = (& $numbered $items); 'コード一覧' = $codes })
    New-SheetsBook (Join-Path $dir 'new.xlsx') ([ordered]@{ '画面項目定義' = (& $numbered @($items[0..3] + $items[5..9])); 'コード一覧' = $newCodes })
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal @(
        '画面項目定義!A6:A10|画面項目定義!A7:A11|連番の振り直し: 6～10 → 5～9（5 個）',
        '画面項目定義!A6|画面項目定義!A6|行を削除: A:5 | B:希望納品日 | C:deliveryDate | D:日付 | E:日付 | F:10',
        'コード一覧!A5|コード一覧!A5|行を削除: A:C002 | B:支払方法 | C:2 | D:クレジットカード | E:2',
        'コード一覧!E5|コード一覧!E6|値: 3 → 2（旧 E6）') @($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.OldLocation, $_.Detail })
}

Test-Case 'Compare-Excel: 番号付きの表で行を移動しても、ほかの行を追加・削除にしない。内容が同じ行の移動は「移動」のまま' {
    $dir = New-TestDir
    $old = @(1..10 | ForEach-Object { , @("$_", "項目$_", "説明$_") })
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in $old) { $list.Add(@($r[0], $r[1], $r[2])) }
    $m = $list[1]; $list.RemoveAt(1); $list.Insert(7, $m)          # 項目2 を 8 番目に移し、No を振り直す
    for ($i = 0; $i -lt $list.Count; $i++) { $list[$i][0] = "$($i + 1)" }
    New-TableBook -Path (Join-Path $dir 'old.xlsx') -Header @('No', '項目', '説明') -Rows $old
    New-TableBook -Path (Join-Path $dir 'new.xlsx') -Header @('No', '項目', '説明') -Rows $list
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    # 項目2 は番号が変わっても「移動」（削除と追加にしない）。番号の変更は、ほかの行と同じく連番の振り直し
    Assert-Equal @('new.xlsx|Data!A3:A8|連番|変更', 'new.xlsx|Data!A9|行|移動', 'new.xlsx|Data!A9|連番|変更') @($diffs | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.File, $_.Location, $_.Kind, $_.Change })
    Assert-Equal @('行を移動: A:8 | B:項目2 | C:説明2（旧 A3）', '連番の振り直し: 2 → 8（1 個）') @($diffs[1].Detail, $diffs[2].Detail)

    # 番号の無い表で、項目2 を後ろへ移し、項目3 を変更する（項目2 を、すぐ下の変更した項目3 と組にしない）
    $plain = @(1..8 | ForEach-Object { , @("項目$_", "説明$_", '文字') })
    $moved = @($plain[0], @('項目3', '説明3（改）', '文字'), $plain[3], $plain[4], $plain[1]) + @($plain[5..7])
    New-TableBook -Path (Join-Path $dir 'old2.xlsx') -Header @('項目', '説明', '型') -Rows $plain
    New-TableBook -Path (Join-Path $dir 'new2.xlsx') -Header @('項目', '説明', '型') -Rows $moved
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old2.xlsx'); New = (Join-Path $dir 'new2.xlsx') }
    Assert-Equal @('Data!B3|値|変更|Data!B4', 'Data!A6|行|移動|Data!A3') @($diffs | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Change, $_.OldLocation })
}

Test-Case 'Compare-Excel: 移動して No を振り直した行は「移動」とし、番号の変更は連番の振り直し、ほかに変えたセルは「変更」として出す' {
    $dir = New-TestDir
    # 画面項目定義: 顧客名を先頭へ移し、No を振り直す（new2 は、顧客名の桁数も 10 → 12 に変える）
    $items = @{
        '受注番号' = @('orderNo', 'テキスト', '12', '○'); '受注日' = @('orderDate', '日付', '10', '○'); '顧客名' = @('customerName', 'テキスト', '10', '')
        '金額' = @('amount', '数値', '9', '○'); '備考' = @('remarks', 'テキストエリア', '500', '') }
    $numbered = {
        param([string[]] $Order, [hashtable] $Change = @{})
        $no = 0
        @(, @('No', '項目名', '項目ID', '型', '桁数', '必須')) + @($Order | ForEach-Object { $no++; $v = $items[$_]; if ($Change.ContainsKey($_)) { $v = $Change[$_] }; , (@("$no", $_) + $v) })
    }
    $moved = @('顧客名', '受注番号', '受注日', '金額', '備考')
    New-SheetsBook (Join-Path $dir 'old.xlsx') ([ordered]@{ '画面項目定義' = (& $numbered @('受注番号', '受注日', '顧客名', '金額', '備考')) })
    New-SheetsBook (Join-Path $dir 'new.xlsx') ([ordered]@{ '画面項目定義' = (& $numbered $moved) })
    New-SheetsBook (Join-Path $dir 'new2.xlsx') ([ordered]@{ '画面項目定義' = (& $numbered $moved @{ '顧客名' = @('customerName', 'テキスト', '12', '') }) })

    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal @(
        '画面項目定義!A2|画面項目定義!A4|行|移動|行を移動: A:1 | B:顧客名 | C:customerName | D:テキスト | E:10（旧 A4）',
        '画面項目定義!A2|画面項目定義!A4|連番|変更|連番の振り直し: 3 → 1（1 個）',
        '画面項目定義!A3:A4|画面項目定義!A2:A3|連番|変更|連番の振り直し: 1～2 → 2～3（2 個）') @($diffs | ForEach-Object { '{0}|{1}|{2}|{3}|{4}' -f $_.Location, $_.OldLocation, $_.Kind, $_.Change, $_.Detail })

    # 桁数も変えた行も、項目名・項目 ID が同じなら「移動」。桁数の変更はセルの変更。新の写しには、移動した行の番号にも連番の印を付ける
    $outDir = Join-Path $dir 'marked'
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new2.xlsx'); OutMarkedDir = $outDir }
    Assert-Equal @(
        '画面項目定義!A2|画面項目定義!A4|行|移動|行を移動: A:1 | B:顧客名 | C:customerName | D:テキスト | E:12（旧 A4）',
        '画面項目定義!A2|画面項目定義!A4|連番|変更|連番の振り直し: 3 → 1（1 個）',
        '画面項目定義!E2|画面項目定義!E4|値|変更|値: 10 → 12（旧 E4）',
        '画面項目定義!A3:A4|画面項目定義!A2:A3|連番|変更|連番の振り直し: 1～2 → 2～3（2 個）') @($diffs | ForEach-Object { '{0}|{1}|{2}|{3}|{4}' -f $_.Location, $_.OldLocation, $_.Kind, $_.Change, $_.Detail })
    $sheet = Read-ZipEntryText (Join-Path $outDir 'new2.xlsx') 'xl/worksheets/sheet1.xml'
    Assert-Match $sheet '<dataValidation [^>]*prompt="連番の振り直し: 3 → 1（1 個）" sqref="A2"/>'
}

Test-Case 'Compare-Excel: 番号だけの行や、項目名の違う別の行は、番号を振り直した表の端から端へ移動したように見えても、削除と追加のまま' {
    $dir = New-TestDir
    $numbered = { param($Header, $List) $no = 0; @(, $Header) + @($List | ForEach-Object { $no++; , (@("$no") + $_) }) }
    $h = @('No', '項目名', '項目ID', '型', '桁数', '必須')
    $order = @('受注番号', 'orderNo', 'テキスト', '12', '○'); $date = @('受注日', 'orderDate', '日付', '10', '○')
    $customer = @('顧客名', 'customerName', 'テキスト', '10', ''); $amount = @('金額', 'amount', '数値', '9', '○')
    # 試験項目: ログインを消し、確認項目のほかは同じ値のログアウトを末尾に足す（期待結果の「成功する」は、旧・新のどちらでも 1 行だけ）
    $t = @('No', '確認項目', '期待結果', '結果', '確認者')
    $login = @('ログイン', '成功する', 'OK', '山田'); $search = @('検索', '一覧が出る', 'OK', '山田'); $entry = @('登録', '登録される', 'OK', '佐藤')
    New-SheetsBook (Join-Path $dir 'old.xlsx') ([ordered]@{
            # 画面項目定義: 顧客名を消し、型・桁数・必須の同じ担当者を先頭に足す
            '画面項目定義' = (& $numbered $h @($order, $date, $customer, $amount))
            # 番号だけの行（ほかは空）を、末尾の近くから先頭へ
            '番号だけの行' = (& $numbered $h @($order, $date, $customer, @(), $amount))
            '試験項目'     = (& $numbered $t @($login, $search, $entry)) })
    New-SheetsBook (Join-Path $dir 'new.xlsx') ([ordered]@{
            '画面項目定義' = (& $numbered $h @(@('担当者', 'staffName', 'テキスト', '10', ''), $order, $date, $amount))
            '番号だけの行' = (& $numbered $h @(@(), $order, $date, $customer, $amount))
            '試験項目'     = (& $numbered $t @($search, $entry, @('ログアウト', '成功する', 'OK', '山田'))) })
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal 0 @($diffs | Where-Object Change -eq '移動').Count ((Get-DiffKeys $diffs) -join ', ')
    Assert-Equal @(
        '画面項目定義!A2|行|追加', '画面項目定義!A3:A4|連番|変更', '画面項目定義!A4|行|削除',
        '番号だけの行!A2|行|追加', '番号だけの行!A3:A5|連番|変更', '番号だけの行!A5|行|削除',
        '試験項目!A2:A3|連番|変更', '試験項目!A2|行|削除', '試験項目!A4|行|追加') @($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Change })
}

Test-Case 'Compare-Excel: 表の中の「更新者」などの行の変更は版情報にしない（-Ignore 版情報 でも外さず、改訂履歴の下書き・記載漏れの対象）' {
    $dir = New-TestDir
    # シートの上部の作成者・更新者・作成日・更新日の欄と、カラム定義の表（監査用のカラム 更新日・更新者）
    $table = {
        param([string] $Updater, [string] $Updated, [string] $DateName, [string] $UserName)
        @(@('テーブル定義書', '', '作成者', '山田', '作成日', '2026/10/01'),
            @('T_ORDER', '', '更新者', $Updater, '更新日', $Updated),
            @('No', '論理名', '物理名', 'データ型', '桁数'),
            @('1', '受注番号', 'ORDER_NO', 'CHAR', '12'),
            @('2', '更新日', $DateName, 'TIMESTAMP', ''),
            @('3', '更新者', $UserName, 'VARCHAR', '20'))
    }
    $old = Join-Path $dir 'old.xlsx'; $new = Join-Path $dir 'new.xlsx'
    New-SheetsBook $old ([ordered]@{ 'T_ORDER' = (& $table '佐藤' '2026/10/01' 'UPDATED_AT' 'UPDATED_BY'); '改訂履歴' = @(@('版数', '内容'), @('1.0', '新規作成')) })
    New-SheetsBook $new ([ordered]@{ 'T_ORDER' = (& $table '鈴木' '2026/10/20' 'UPDATE_DATE' 'UPDATE_USER_ID'); '改訂履歴' = @(@('版数', '内容'), @('1.0', '新規作成'), @('1.1', '受注番号の桁数を変更')) })
    $diffs = Invoke-Compare @{ Old = $old; New = $new }
    Assert-Equal @('T_ORDER!D2|版情報', 'T_ORDER!F2|版情報', 'T_ORDER!C5|', 'T_ORDER!C6|', '改訂履歴!A3|版情報') @($diffs | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Tag }) 'シートの上部の欄だけが版情報'
    $diffs = Invoke-Compare @{ Old = $old; New = $new; Ignore = '版情報' }
    Assert-Equal @('T_ORDER!C5', 'T_ORDER!C6') @($diffs | ForEach-Object { $_.Location }) '-Ignore 版情報 でも表の中の変更は残す'

    $csv = Join-Path $dir 'history.csv'
    $diffs = Invoke-Compare @{ Old = $old; New = $new; OutHistory = $csv; CheckHistory = $true }
    Assert-Equal @('T_ORDER|更新日: 物理名を UPDATED_AT → UPDATE_DATE に変更', 'T_ORDER|更新者: 物理名を UPDATED_BY → UPDATE_USER_ID に変更') @(Import-Csv -LiteralPath $csv -Encoding UTF8 | ForEach-Object { '{0}|{1}' -f $_.'改訂箇所', $_.'改訂内容' })
    Assert-Equal @('T_ORDER!C5', 'T_ORDER!C6') @($diffs | Where-Object Kind -eq '改訂履歴' | ForEach-Object { $_.Location }) '改訂履歴に書かれていない変更として知らせる'
}

Test-Case 'Compare-Excel: 全角の数字や桁の多い数字の変更で止まらず、ほかのシートも比べる' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir 'old.xlsx') ([ordered]@{
            '画面項目定義' = @(@('項目名', '桁数', 'コード'), @('受注番号', '１０', '12345678901234567890'), @('受注日', '８', '1'))
            'イベント定義' = @(@('イベント', '処理概要'), @('登録', '受注を登録する')) })
    New-SheetsBook (Join-Path $dir 'new.xlsx') ([ordered]@{
            '画面項目定義' = @(@('項目名', '桁数', 'コード'), @('受注番号', '２０', '12345678901234567899'), @('受注日', '９', '1'))
            'イベント定義' = @(@('イベント', '処理概要'), @('登録', '受注を登録・更新する')) })
    $diffs = @(& $CompareExcel -Old (Join-Path $dir 'old.xlsx') -New (Join-Path $dir 'new.xlsx') 6>$null -WarningVariable script:numberWarnings -WarningAction SilentlyContinue)
    Assert-Equal 0 @($script:numberWarnings).Count ('警告: ' + (@($script:numberWarnings) -join ' | '))
    Assert-Equal @('画面項目定義!B2|値|変更', '画面項目定義!C2|値|変更', '画面項目定義!B3|値|変更', 'イベント定義!B2|値|変更') @($diffs | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Kind, $_.Change })
}

function Add-TestComments {
    #     ブックの Sheet 番目のシートにコメントを付ける（テスト用）。Comments: セル番地 → 文言 の順序付き辞書
    param([string] $Path, $Comments, [int] $Sheet = 1)
    $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $list = (@($Comments.Keys | ForEach-Object { '<comment ref="{0}" authorId="0"><text><r><t xml:space="preserve">{1}</t></r></text></comment>' -f $_, [System.Security.SecurityElement]::Escape($Comments[$_]) })) -join ''
    $xml = $head + '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>テスト</author></authors><commentList>' + $list + '</commentList></comments>'
    $rels = $head + ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdCmt1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments{0}.xml"/></Relationships>' -f $Sheet)
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $fs = [System.IO.File]::Open($Path, 'Open', 'ReadWrite')
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Update)
        $put = { param([string] $Name, [string] $Text) $e = $zip.GetEntry($Name); if ($e) { $e.Delete() }; $sw = New-Object System.IO.StreamWriter($zip.CreateEntry($Name).Open(), $utf8); $sw.Write($Text); $sw.Dispose() }
        & $put ('xl/comments{0}.xml' -f $Sheet) $xml
        & $put ('xl/worksheets/_rels/sheet{0}.xml.rels' -f $Sheet) $rels
        $sr = New-Object System.IO.StreamReader($zip.GetEntry('[Content_Types].xml').Open())
        $types = $sr.ReadToEnd(); $sr.Dispose()
        & $put '[Content_Types].xml' $types.Replace('</Types>', ('<Override PartName="/xl/comments{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/></Types>' -f $Sheet))
        $zip.Dispose()
    }
    finally { $fs.Dispose() }
}

Test-Case 'Compare-Excel: 削除した行のコメントは「削除」とし、上に詰めた行のコメントと取り違えない' {
    $dir = New-TestDir
    $items = @(@('受注番号', '自動採番'), @('受注日', 'システム日付'), @('顧客コード', '必須'), @('支払方法', '選択'))
    $old = Join-Path $dir 'old.xlsx'; $new = Join-Path $dir 'new.xlsx'
    New-TableBook -Path $old -Header @('項目', '説明') -Rows $items
    New-TableBook -Path $new -Header @('項目', '説明') -Rows @($items[0], $items[2], $items[3])   # 受注日の行を削除
    Add-TestComments $old ([ordered]@{ 'B3' = '日付の形式を確認'; 'B4' = '桁数を確認' })
    Add-TestComments $new ([ordered]@{ 'B3' = '桁数を確認' })
    $diffs = Invoke-Compare @{ Old = $old; New = $new }
    Assert-Equal @('Data!A3|行|削除|A:受注日 | B:システム日付', 'Data!B3|コメント|削除|日付の形式を確認') @($diffs | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Change, $_.Old })
}

Test-Case 'Compare-Excel: 行を挿入しても、ずれただけの相対参照の数式（=B3*C3 → =B4*C4）は「変更」にしない' {
    $dir = New-TestDir
    $make = {
        param([string] $Path, $Items)
        $rows = @(, @('項目', '数量', '単価', '金額'))
        $total = 0
        foreach ($it in $Items) { $rows += , @($it[0], $it[1], $it[2], ($it[1] * $it[2])); $total += $it[1] * $it[2] }
        $rows += , @('合計', '', '', $total)
        New-SheetsBook $Path ([ordered]@{ '見積' = $rows })
        # 金額は 数量 × 単価、合計は金額の SUM の数式にする
        $last = $Items.Count + 1
        Edit-ZipText $Path 'xl/worksheets/sheet1.xml' {
            param($t)
            for ($r = 2; $r -le $last + 1; $r++) {
                $f = 'B{0}*C{0}' -f $r
                if ($r -gt $last) { $f = 'SUM(D2:D{0})' -f $last }
                $t = $t -replace ('(<c r="D{0}"[^>]*>)<v>' -f $r), ('$1<f>{0}</f><v>' -f $f)
            }
            $t
        }
    }
    $items = @(@('設計', 10, 5000), @('製造', 20, 4000), @('単体テスト', 8, 4000), @('結合テスト', 6, 5000), @('総合テスト', 4, 6000))
    & $make (Join-Path $dir 'old.xlsx') $items
    & $make (Join-Path $dir 'new.xlsx') (@($items[0], @('レビュー', 3, 5000)) + @($items[1..4]))   # 2 行目の下に 1 行挿入
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal @('見積!A3|行|追加|', '見積!D8|値|変更|見積!D7', '見積!D8|数式|変更|見積!D7') @($diffs | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Change, $_.OldLocation })
    Assert-Equal '数式: =SUM(D2:D6) → =SUM(D2:D7)（旧 D7）' @($diffs | Where-Object Kind -eq '数式')[0].Detail
}

Test-Case 'Compare-Excel: ゼロ幅スペースなどの見えない文字だけの変更も見落とさず、表記にもしない' {
    $dir = New-TestDir
    $sheet = { param($no, $date) [ordered]@{ 'T_ORDER' = @(@('論理名', '物理名'), @('受注番号', $no), @('受注日', $date), @('顧客コード', 'CUSTOMER_CD')) } }
    New-SheetsBook (Join-Path $dir 'old.xlsx') (& $sheet 'ORDER_NO' 'ORDER_DATE')
    New-SheetsBook (Join-Path $dir 'new.xlsx') (& $sheet "ORDER$([char]0x200B)_NO" "ORDER_$([char]0xAD)DATE")
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx'); Ignore = '表記' }
    Assert-Equal @('T_ORDER!B2|値|変更|', 'T_ORDER!B3|値|変更|') @($diffs | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Location, $_.Kind, $_.Change, $_.Tag })
    Assert-Equal "ORDER$([char]0x200B)_NO" $diffs[0].New
}

Test-Case 'Compare-Excel: -NoExcel で読めないブック（.xls など）は「同じ」にせず「失敗」にする' {
    $dir = New-TestDir
    $old = Join-Path $dir 'v1'; $new = Join-Path $dir 'v2'
    $null = New-Item -ItemType Directory -Path $old, $new
    [System.IO.File]::WriteAllBytes((Join-Path $old '画面設計書.xls'), [byte[]](@(0xD0, 0xCF, 0x11, 0xE0) + @(1..200)))
    [System.IO.File]::WriteAllBytes((Join-Path $new '画面設計書.xls'), [byte[]](@(0xD0, 0xCF, 0x11, 0xE0) + @(50..250)))
    $out = Join-Path $dir 'diff.xlsx'
    $null = @(& $CompareExcel -Old $old -New $new -NoExcel -OutXlsx $out 6>$null -WarningVariable script:noExcelWarnings -WarningAction SilentlyContinue)
    Assert-Match (@($script:noExcelWarnings) -join ' / ') '画面設計書\.xls: 比較できませんでした: .*-NoExcel'
    Assert-Equal '失敗' (Read-XlsxSheet -Path $out -Index 2).Rows[2]['B']
}

Test-Case 'Compare-Excel: セルの中の改行だけの変更と、英字の大文字・小文字だけの変更も「表記」にする' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir 'old.xlsx') ([ordered]@{ '画面' = @(@('項目', '説明'), @('受注番号', '受注を登録する。登録時に受注番号を採番する。'), @('顧客コード', 'customer code')) })
    New-SheetsBook (Join-Path $dir 'new.xlsx') ([ordered]@{ '画面' = @(@('項目', '説明'), @("受注`n番号", "受注を登録する。`n登録時に受注番号を採番する。"), @('顧客コード', 'Customer Code')) })
    $diffs = Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx') }
    Assert-Equal @('画面!A2|表記', '画面!B2|表記', '画面!B3|表記') @($diffs | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Tag })
    Assert-Equal 0 (Invoke-Compare @{ Old = (Join-Path $dir 'old.xlsx'); New = (Join-Path $dir 'new.xlsx'); Ignore = '表記' }).Count '-Ignore 表記 で外す'
}

Test-Case 'Compare-Excel: 画面ID などの行の下に「作成者 | 山田 | 作成日 | …」と並べたシートの上部の欄は、表の中の行とみなさず版情報にする' {
    $dir = New-TestDir
    $sheet = {
        param([string] $Updater, [string] $Updated)
        @(@('画面ID', 'SCR001', '画面名', '受注登録', 'システム名', '受注管理'), @('作成者', '山田', '作成日', '2026/10/01'), @('更新者', $Updater, '更新日', $Updated),
            @(''), @('No', '項目名', '型', '桁数'), @('1', '受注番号', '文字', '10'))
    }
    $old = Join-Path $dir 'old.xlsx'; $new = Join-Path $dir 'new.xlsx'
    New-SheetsBook $old ([ordered]@{ '画面' = (& $sheet '佐藤' '2026/10/01') })
    New-SheetsBook $new ([ordered]@{ '画面' = (& $sheet '鈴木' '2026/10/20') })
    $diffs = Invoke-Compare @{ Old = $old; New = $new }
    Assert-Equal @('画面!B3|版情報', '画面!D3|版情報') @($diffs | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Tag })
}

Test-Case 'Compare-Excel: Get-Help でヘルプが表示される' {
    $h = Get-Help $CompareExcel
    Assert-Match $h.Synopsis '差分'
    Assert-True (@($h.parameters.parameter | Where-Object { -not $_.description }).Count -eq 0) '説明のないパラメーター'
}

Test-Case 'Compare-Excel: 組が多くて同時に比べるときも、差分・順番・知らせ・一覧・改訂履歴の下書き・HTML は、1 組ずつ比べたときと同じ' {
    $together = Join-Path (New-TogetherTools) 'Compare-Excel.ps1'
    $old = New-TestDir; $new = New-TestDir
    foreach ($i in 1..6) {
        $rows = @(1..12 | ForEach-Object { , @($_, "項目$_", (10 * $_)) })
        New-SheetsBook (Join-Path $old "設計書$i.xlsx") ([ordered]@{ '一覧' = @(@('No', '項目名', '桁数')) + $rows; '説明' = @(@('説明'), @("説明$i")) })
        $changed = @($rows | Where-Object { $_[0] -ne $i } | ForEach-Object { , @($_[0], $_[1], $(if ($_[0] -eq 12) { 999 } else { $_[2] })) })
        New-SheetsBook (Join-Path $new "設計書$i.xlsx") ([ordered]@{ '一覧' = @(@('No', '項目名', '桁数')) + $changed; '説明' = @(@('説明'), @("説明$i")); '改訂履歴' = @(@('版数', '改訂内容'), @('1.1', "項目$i を削除")) })
    }
    foreach ($d in $old, $new) {
        New-SheetsBook (Join-Path $d '設計書4の同じ.xlsx') ([ordered]@{ 'S' = @(@('項目'), @('値')) })
        [System.IO.File]::WriteAllText((Join-Path $d '設計書3の写し.xlsx'), 'PK こわれたファイル')
        [System.IO.File]::WriteAllBytes((Join-Path $d '設計書2の古い形式.xls'), [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1))
        New-WordDoc (Join-Path $d '設計書5の説明.docx') @('受注の説明', $(if ($d -eq $old) { '出荷の説明' } else { '出荷と返品の説明' }))
    }
    New-SheetsBook (Join-Path $old '削除.xlsx') ([ordered]@{ 'S' = @(@('項目'), @('値')) })

    foreach ($o in @{ CheckHistory = $true; Ignore = @('版情報') }, @{ KeyColumn = @('項目名'); CompareFormat = $true }) {
        $global:TestAhead = 0
        $lists = foreach ($tool in $CompareExcel, $together) {
            $out = New-TestDir
            $save = @{ OutXlsx = (Join-Path $out '差分.xlsx'); OutHtml = (Join-Path $out '差分.html'); OutHistory = (Join-Path $out '下書き.csv') }
            $list = @(& $tool $old $new @o @save -NoExcel 6>$null 3>&1 | ForEach-Object {
                    if ($_ -is [System.Management.Automation.WarningRecord]) { "警告: $_" }
                    else { ($_.File, $_.Sheet, $_.Location, $_.OldLocation, $_.Kind, $_.Change, $_.Old, $_.New, $_.Detail, $_.Tag) -join '|' }
                })
            foreach ($n in 1, 2) {
                $rows = (Read-XlsxSheet $save.OutXlsx $n).Rows
                $list += @($rows.Keys | Sort-Object { [int]$_ } | ForEach-Object { $row = $rows[$_]; @($row.Keys | Sort-Object | ForEach-Object { '{0}={1}' -f $_, $row[$_] }) -join '|' })
            }
            $list += [System.IO.File]::ReadAllText($save.OutHistory)
            $list += [regex]::Replace([System.IO.File]::ReadAllText($save.OutHtml), '"created":"[^"]*"', '')
            , $list
        }
        Assert-Equal 2 @($lists[0] -match '^警告: .*比較できませんでした').Count '比べられなかったファイル'
        Assert-Equal $lists[0].Count $lists[1].Count '行の数'
        for ($i = 0; $i -lt $lists[0].Count; $i++) { Assert-True ($lists[0][$i] -ceq $lists[1][$i]) ("{0} 行目: {1}" -f $i, $lists[0][$i].Substring(0, [math]::Min(80, $lists[0][$i].Length))) }
        if ([Environment]::ProcessorCount -ge 2) { Assert-True ($global:TestAhead -ge 1) '同時に比べている' }
    }
    Remove-Variable -Name TestAhead -Scope Global
}

Test-Case 'Compare-Excel: 中身がまったく同じファイルは読まずに「同じ」とし、開けないファイル・キーの重複は、同じ中身でも今までどおり知らせる' {
    $old = New-TestDir; $new = New-TestDir
    New-SheetsBook (Join-Path $old '同じ.xlsx') ([ordered]@{ 'S' = @(@('No', '項目'), @(1, '重複'), @(2, '重複')) })
    [System.IO.File]::WriteAllText((Join-Path $old 'こわれた.xlsx'), 'PK こわれたファイル')
    Copy-Item -Path (Join-Path $old '*') -Destination $new
    $out = Join-Path (New-TestDir) '差分.xlsx'
    $result = @(& $CompareExcel $old $new -OutXlsx $out 6>$null 3>&1)
    Assert-Equal 1 $result.Count '開けないファイルの知らせだけ'
    Assert-Match "$($result[0])" 'こわれた.xlsx: 比較できませんでした' '開けないファイル'
    $rows = (Read-XlsxSheet $out 2).Rows
    Assert-Equal @('こわれた.xlsx 失敗', '同じ.xlsx 同じ') @($rows.Keys | Where-Object { [int]$_ -gt 1 } | ForEach-Object { '{0} {1}' -f $rows[$_]['A'], $rows[$_]['B'] } | Sort-Object) 'ファイル別'
    Assert-Match (@(& $CompareExcel (Join-Path $old '同じ.xlsx') (Join-Path $new '同じ.xlsx') -KeyColumn '項目' 6>$null 3>&1) -join '') '重複' 'キーの重複'
}
