#     Update-DuplicateId.ps1（重複した ID を見つけて振り直す）のテスト。Get-Texts・New-ReplaceDocx は Replace-Excel.Tests.ps1、New-DuplicateSample は Invoke-Tests.ps1 のもの

$UpdateDuplicateId = Join-Path $script:ToolsDir 'Update-DuplicateId.ps1'

function Find-Duplicate {
    #     1 回目を実行して、結果・出した文・知らせを返す
    param([string[]] $Path, [string[]] $DesignPath, [string] $Header, [string] $OutXlsx)
    $more = @{}
    foreach ($k in @('DesignPath', 'Header', 'OutXlsx')) { $v = Get-Variable -Name $k -ValueOnly; if ($v) { $more[$k] = $v } }
    $w = $null; $i = $null
    $r = @(& $UpdateDuplicateId -Path $Path @more -WarningVariable w -WarningAction SilentlyContinue -InformationVariable i 6>$null)
    return [pscustomobject]@{ List = @($r | Where-Object Usage -eq '一覧'); Uses = @($r | Where-Object Usage -eq '使っている所'); Strays = @($r | Where-Object Usage -eq '一覧に無い ID'); Notice = (@($w | ForEach-Object { $_.Message }) -join "`n"); Text = (@($i | ForEach-Object { [string]$_.MessageData }) -join "`n") }
}

function Use-Plan {
    #     2 回目を実行して、結果と知らせを返す
    param([string] $Plan, [hashtable] $More = @{})
    $w = $null; $i = $null
    $r = @(& $UpdateDuplicateId -Plan $Plan -Force @More -WarningVariable w -WarningAction SilentlyContinue -InformationVariable i 6>$null)
    return [pscustomobject]@{ Rows = $r; Notice = (@($w | ForEach-Object { $_.Message }) -join "`n"); Text = (@($i | ForEach-Object { [string]$_.MessageData }) -join "`n") }
}

function Set-PlanCell {
    #     1 回目の Excel に書き込む（Excel で選んだときと同じく、セルを文字にする）。Sheet: 1 = 新しい番号、2 = 使っている所。Cells: 番地 → 文字
    param([string] $Plan, [int] $Sheet, [hashtable] $Cells)
    Edit-ZipText $Plan "xl/worksheets/sheet$Sheet.xml" {
        param($t)
        foreach ($ref in $Cells.Keys) {
            $rx = [regex]('<c r="{0}" s="5"(?:\s*/>| t="inlineStr">.*?</c>)' -f $ref)
            if (-not $rx.IsMatch($t)) { throw "書き込むセルがありません: $ref" }
            $new = '<c r="{0}" s="5" t="inlineStr"><is><t>{1}</t></is></c>' -f $ref, $Cells[$ref]
            $t = $rx.Replace($t, $new.Replace('$', '$$'), 1)
        }
        $t
    }
}

function Get-PlanUse {
    #     「使っている所」のシートの行を「行番号|場所|選んだもの|手がかり|前後」で返す
    param([string] $Plan)
    $rows = (Read-XlsxSheet $Plan 2).Rows
    foreach ($n in @($rows.Keys | Where-Object { $_ -gt 1 } | Sort-Object)) { '{0}|{1}|{2}|{3}|{4}' -f $n, $rows[$n]['G'], $rows[$n]['B'], $rows[$n]['D'], $rows[$n]['C'] }
}

Test-Case 'Update-DuplicateId: 重複した 2 つ目からの行に、設計書でも使っていない番号を付け、使っている所がどの行のことかを、書いてある内容から選ぶ' {
    $s = New-DuplicateSample
    $r = Find-Duplicate $s.List $s.Design
    Assert-Equal @('メッセージ一覧!B2|E001|', 'メッセージ一覧!B4|E001|E010', 'メッセージ一覧!B3|E002|', 'メッセージ一覧!B6|E002|E011') @($r.List | ForEach-Object { '{0}|{1}|{2}' -f $_.Location, $_.Id, $_.NewId }) '設計書にだけある E009 の次から'
    $use = @{}
    foreach ($u in $r.Uses) { $use[('{0}|{1}' -f $u.Location, $u.Text)] = $u }
    Assert-Equal 'E001' $use['チェック!B2|【E001】 同じ行: 受注番号 | 受注番号を入力してください'].NewId
    Assert-Equal 'E010' $use['チェック!B3|【Ｅ００１】 同じ行: 画面 | 権限がありません'].NewId '全角で書いた ID'
    Assert-Equal 'E010' $use['本文!段落 1|権限がありません（【E001】）を出す。'].NewId
    # 決められない所は選ばず、近くの言葉からの手がかりだけを出す。1 つの文に 2 回出てくれば、別々に見る
    $a = $use['チェック!B4|日付形式（【E002】）、受注日以降（E002）']; $b = $use['チェック!B4|日付形式（E002）、受注日以降（【E002】）']
    Assert-Equal '|「日付形式」とあるので、E002 かもしれません' ('{0}|{1}' -f $a.NewId, $a.Note)
    Assert-Equal '|「受注日以降」とあるので、E011 かもしれません' ('{0}|{1}' -f $b.NewId, $b.Note)
    Assert-Equal @('', '') @($r.Uses | Where-Object { $_.Location -eq 'チェック!B5' } | ForEach-Object { $_.NewId + $_.Note })
    Assert-Equal 0 @($r.Uses | Where-Object { $_.Location -eq 'チェック!B6' }).Count 'E0010・SE001 は別の ID'
    Assert-Equal @('チェック!B6|E009') @($r.Strays | ForEach-Object { '{0}|{1}' -f $_.Location, $_.Id }) '設計書にだけある ID'
    Assert-Match $r.Notice '^一覧に無い ID を使っている所があります（1 種類・1 か所）: E009（[^\n]+$' '欠番の行は知らせない'
    Assert-Match $r.Text '重複した ID: 2 種類・4 行（新しい番号を付ける行 2）'
}

Test-Case 'Update-DuplicateId: 1 回目の Excel で選んだとおりに、一覧と設計書（Excel・Word）を書き換え、選んでいない所は知らせる。選び足して、もう一度実行できる' {
    $s = New-DuplicateSample
    $null = Find-Duplicate $s.List $s.Design $null $s.Plan
    $before = Get-Texts $s.Screen
    Assert-Equal @('新しい番号', '使っている所', '使用中の番号') (Read-XlsxSheet $s.Plan).Sheets
    $xml = Read-PartText $s.Plan 'xl/worksheets/sheet2.xml'
    Assert-Match $xml '<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="B2[^"]*"><formula1>&apos;新しい番号&apos;!\$H\$2:\$H\$3</formula1>' 'その ID の行だけから選べる'
    $rows = @(Get-PlanUse $s.Plan)
    $row = { param($Like) $m = @($rows | Where-Object { $_ -like $Like }); if ($m.Count -ne 1) { throw "行が 1 つに決まりません: $Like（$($m.Count)）`n$($rows -join "`n")" }; $m[0].Split('|')[0] }

    # 試しに実行では変えない
    $t = Use-Plan $s.Plan @{ WhatIf = $true }
    Assert-Equal @('置換予定') @($t.Rows | ForEach-Object { $_.Result } | Select-Object -Unique)
    Assert-Equal $before (Get-Texts $s.Screen)

    # 1 つの文の片方だけを選んでも、その文は変えない
    Set-PlanCell $s.Plan 2 @{ ('B' + (& $row '*|チェック!B4|*受注日以降（【E002】）')) = 'E011: 受注日以降の日付を入力してください' }
    $backup = Join-Path $s.Dir '控え'
    $r = Use-Plan $s.Plan @{ BackupDir = $backup }
    Assert-Match $r.Notice 'どの ID のことか選んでいない所があります（\d+ か所）[\s\S]*チェック!B4「E002」'
    Assert-Match $r.Text '手がかりがあります。手がかりのとおりでよければ、-UseHint'
    Assert-Match $r.Text 'ID を振り直しました: 一覧 2 行・使っている所 2 か所'
    Assert-Equal @('E001', 'E002', 'E010', 'E003', 'E011', '欠番') @(2..7 | ForEach-Object { (Read-XlsxSheet $s.List).Rows[$_]['B'] })
    $texts = Get-Texts $s.Screen
    foreach ($x in @('チェック!B2=E001', 'チェック!B3=E010', 'チェック!B4=日付形式（E002）、受注日以降（E002）', 'チェック!B5=E001, E002', 'チェック!B6=E0010・SE001・E009')) { Assert-True ($texts -contains $x) $x }
    Assert-Match (Read-PartText $s.Word 'word/document.xml') '権限がありません（E010）を出す。[\s\S]+エラーは E002 とする。'
    Assert-True (Test-Path -LiteralPath (Join-Path $backup '元の場所.csv')) '元に戻せるように残す'

    # 残りを選んで、もう一度（手がかりの所は -UseHint）
    Set-PlanCell $s.Plan 2 @{
        ('B' + (& $row '*|チェック!B5|*【E001】*')) = 'E010: 権限がありません'; ('B' + (& $row '*|チェック!B5|*【E002】*')) = 'E011: 受注日以降の日付を入力してください'
        ('B' + (& $row '*|本文!段落 2|*')) = 'E011: 受注日以降の日付を入力してください'
    }
    $r = Use-Plan $s.Plan @{ UseHint = $true }
    Assert-True ($r.Notice -notmatch '開いて|変わっ|Excel や Word で直して') $r.Notice
    $texts = Get-Texts $s.Screen
    Assert-True ($texts -contains 'チェック!B4=日付形式（E002）、受注日以降（E011）') ($texts -join "`n")
    Assert-True ($texts -contains 'チェック!B5=E010, E011')
    Assert-Match (Read-PartText $s.Word 'word/document.xml') 'エラーは E011 とする。'
    Assert-Match (Find-Duplicate $s.List $s.Design).Text '重複した ID はありません'
    # 残したファイルで、2 回とも元に戻せる
    $null = & (Join-Path $script:ToolsDir 'Restore-ExcelBackup.ps1') -Path $backup -Force 6>$null 3>$null
    Assert-Equal @('E001', 'E002', 'E001', 'E003', 'E002', '欠番') @(2..7 | ForEach-Object { (Read-XlsxSheet $s.List).Rows[$_]['B'] })
}

Test-Case 'Update-DuplicateId: 一覧に無い ID を使っている所も、使っている所のシートの下に全部出す。正しい ID を書けば、2 回目に一緒に直る' {
    $dir = New-TestDir
    $list = Join-Path $dir 'メッセージ一覧.xlsx'; $screen = Join-Path $dir '画面設計書.xlsx'; $word = Join-Path $dir '手順書.docx'; $plan = Join-Path $dir '重複ID.xlsx'
    New-SheetsBook $list ([ordered]@{ 'メッセージ一覧' = @(@('メッセージID', 'メッセージ'), @('E001', '受注番号を入力してください'), @('E001', '権限がありません'), @('E002', '登録しました'), @('W001', '取り消しますか')) })
    New-SheetsBook $screen ([ordered]@{
            '改訂履歴' = @(@('版', '内容'), @('1.1', 'E050 を削除した'))
            'チェック' = @(@('処理', '内容'), @('検索', 'E099'), @('登録', '「権限がありません」（E001）か E098'), @('仮', 'E0xx と E001xx'), @('警告', 'W099'), @('ほか', 'E1000・SE099・E09・E002'))
        })
    New-ReplaceDocx $word '@P{検索では E099 を出す。}'
    $r = Find-Duplicate $list $dir -OutXlsx $plan
    Assert-Equal @('E001XX|チェック!B4|後ろの x を除いた E001 は、一覧に 2 つあります（E001・E100）。▼ から選べます', 'E098|チェック!B3|', 'E099|チェック!B2|', 'E099|本文!段落 1|', 'E0XX|チェック!B4|', 'W099|チェック!B5|') `
        @($r.Strays | ForEach-Object { '{0}|{1}|{2}' -f $_.Id.ToUpperInvariant(), $_.Location, ($_.Note -replace '^書き間違いなら、黄色の欄に.*', '') } | Sort-Object -Culture '') '番号が x の仮の ID も。改訂履歴・形の違うものは出さない'
    Assert-Match $r.Notice '一覧に無い ID を使っている所があります（5 種類・6 か所）'
    Assert-Match $r.Text '使っている所: 1 か所（どの ID のことか、自動で選んだ所 1・選んでほしい所 0' '選んでほしい所には数えない'
    $rows = @(Get-PlanUse $plan)
    Assert-Equal 7 $rows.Count
    Assert-True ($rows[0] -like '2|チェック!B3|E100: 権限がありません|*') "選ぶ所が先: $($rows[0])"
    Assert-Equal 6 @($rows | Select-Object -Skip 1 | Where-Object { $_ -like '*|（一覧に無い ID）||*' }).Count
    $row = { param($Like) 'B' + @($rows | Where-Object { $_ -like $Like })[0].Split('|')[0] }

    # 一覧に無い ID を書くと、何も変えずに止まる
    $before = Get-Texts $screen
    Set-PlanCell $plan 2 @{ (& $row '*|チェック!B2|*') = 'E777' }
    Assert-Throws { Use-Plan $plan } '「E777」は、ID の一覧にありません。E099 の正しい ID を書くか'
    Assert-Equal $before (Get-Texts $screen)

    # 正しい ID と、新しく付けた ID を書いた所だけが変わる。書いていない所があっても、同じ文の選んだ ID は変わる
    Set-PlanCell $plan 2 @{ (& $row '*|チェック!B2|*') = 'E002'; (& $row '*|本文!段落 1|*') = 'e100' }
    $r = Use-Plan $plan
    Assert-Equal '' $r.Notice
    $texts = Get-Texts $screen
    foreach ($x in @('チェック!B2=E002', 'チェック!B3=「権限がありません」（E100）か E098', 'チェック!B4=E0xx と E001xx', 'チェック!B5=W099', '改訂履歴!B2=E050 を削除した')) { Assert-True ($texts -contains $x) $x }
    Assert-Match (Read-PartText $word 'word/document.xml') '検索では e100 を出す'
}

Test-Case 'Update-DuplicateId: 一覧に無い ID（E0xx・E001xx など）にも、どの ID のことかの手がかりと、▼ の候補を出す。新しく付ける番号も候補にする' {
    $dir = New-TestDir
    $list = Join-Path $dir 'メッセージ一覧.xlsx'; $screen = Join-Path $dir '画面設計書.xlsx'; $word = Join-Path $dir '手順書.docx'; $plan = Join-Path $dir '重複ID.xlsx'
    New-SheetsBook $list ([ordered]@{ 'メッセージ一覧' = @(@('メッセージID', 'メッセージ', '備考'), @('E001', '受注番号を入力してください', ''), @('E001', '権限がありません', ''), @('E002', '登録しました', ''), @('E003', '在庫が不足しています', ''),
                @('E004', '在庫の引き当てに失敗しました', ''), @('E005', '得意先が見つかりません', '旧 E055'), @('W001', '取り消しますか', '')) })
    New-SheetsBook $screen ([ordered]@{ 'チェック' = @(@('項目', 'メッセージID', '内容'), @('権限', 'E0xx', '権限がありません'), @('権限', '', '権限が無いとき（E0xx）'), @('登録', '', 'E001xx を表示する'), @('登録', '', '権限が無ければ E001xx を表示する'),
                @('登録', '', 'E002xx を表示する'), @('在庫', '', '在庫エラー（E0xx）'), @('ほか', '', 'エラーのとき E0xx を表示する'), @('複数', '', '「得意先が見つかりません」（E099）か E098'), @('在庫', 'E003', '在庫が不足しています'), @('在庫', 'E003', 'E098')) })
    New-ReplaceDocx $word '@P{権限が無い利用者には E0xx を出す。}'
    $r = Find-Duplicate $list $dir -OutXlsx $plan
    Assert-Match $r.Notice 'そのうち 8 か所には、どの ID のことかの手がかりがあります'
    $sheet = (Read-XlsxSheet $plan 2).Rows
    $got = @(foreach ($n in @($sheet.Keys | Where-Object { $_ -gt 1 } | Sort-Object)) { $c = $sheet[$n]; '{0}|{1}|{2}|{3}' -f $c['G'], $c['B'], ($c['D'] -replace ':.*$', ''), (@($c['N'], $c['O'], $c['P'], $c['Q'] | Where-Object { $_ } | ForEach-Object { $_ -replace ':.*$', '' }) -join '・') })
    $none = '（一覧に無い ID）'
    Assert-Equal @("メッセージ一覧!C7|$none||", "チェック!C2|$none|E100|E100・$none", "チェック!C3|$none|E100|E100・$none", "チェック!C4|$none||E001・E100・$none", "チェック!C5|$none|E100|E100・E001・$none", "チェック!C6|$none|E002|E002・$none",
        "チェック!C7|$none||E003・E004・$none", "チェック!C8|$none||", "チェック!C9|$none||", "チェック!C9|$none|E005|E005・$none", "チェック!C11|$none||", "本文!段落 1|$none|E100|E100・$none" | ForEach-Object { $_ -replace '^チェック!C2\|', 'チェック!B2|' } | Sort-Object -Culture '') ($got | Sort-Object -Culture '') '同じくらい似たものは候補だけ。どの文にもある言葉・同じ行の別の ID の文・一覧の行の備考からは出さない'
    $why = @{}
    foreach ($x in $r.Strays) { $why[$x.Location + $x.Id] = $x.Note }
    Assert-Equal '同じ行に「権限がありません」があるので、E100 と思われます' $why['チェック!B2E0xx']
    Assert-Equal '近くに「権限」とあるので、E100 かもしれません' $why['チェック!C3E0xx']
    Assert-Equal '後ろの x を除いた E002 は、一覧にあります' $why['チェック!C6E002xx']
    Assert-Equal '近くに「在庫」とあるので、E003・E004 のどれかかもしれません。▼ から選べます' $why['チェック!C7E0xx']
    # 候補を見せるだけで、ほかの ID も書ける（入力を止めない）
    $xml = Read-PartText $plan 'xl/worksheets/sheet2.xml'
    Assert-Match $xml '<dataValidation type="list" allowBlank="1" sqref="B\d+"><formula1>(?:''|&apos;)使っている所(?:''|&apos;)!\$N\$(\d+):\$O\$\1</formula1>'

    # ▼ から選んだ所（新しい番号を書き直していれば、その番号）と、空欄にして手がかりのとおりにした所だけが変わる
    $cell = { param($Place, $Id) 'B' + @($sheet.Keys | Where-Object { $sheet[$_]['G'] -eq $Place -and $sheet[$_]['A'] -eq $Id })[0] }
    Set-PlanCell $plan 1 @{ B3 = 'E010' }
    Set-PlanCell $plan 2 @{ (& $cell 'チェック!C4' 'E001xx') = 'E100: 権限がありません'; (& $cell 'チェック!C7' 'E0xx') = 'E004: 在庫の引き当てに失敗しました'; (& $cell 'チェック!C9' 'E098') = 'E002'; (& $cell '本文!段落 1' 'E0xx') = '' }
    $r = Use-Plan $plan @{ UseHint = $true }
    Assert-Match $r.Text '一覧に無い ID のうち 5 か所には、手がかりがあります。いまの ID のままにするので、合っているものは ▼ から選んでください'
    $texts = Get-Texts $screen
    foreach ($x in @('チェック!B2=E0xx', 'チェック!C3=権限が無いとき（E0xx）', 'チェック!C4=E010 を表示する', 'チェック!C5=権限が無ければ E001xx を表示する', 'チェック!C7=在庫エラー（E004）', 'チェック!C9=「得意先が見つかりません」（E099）か E002')) { Assert-True ($texts -contains $x) $x }
    Assert-Match (Read-PartText $word 'word/document.xml') '権限が無い利用者には E010 を出す'
}

Test-Case 'Update-DuplicateId: 内容がクラス名のような英字の名前なら、同じ名前の所だけを自動で選ぶ。ID の英字は手がかりにせず、DTO-xx-xx のような仮の ID も見つける' {
    $dir = New-TestDir
    $list = Join-Path $dir 'クラス一覧.xlsx'; $design = Join-Path $dir '処理設計書.xlsx'; $plan = Join-Path $dir '重複ID.xlsx'
    New-SheetsBook $list ([ordered]@{ 'クラス一覧' = @(@('クラスID', 'クラス名'), @('DTO-01-01', 'OrderSearch'), @('DTO-01-01', 'OrderSearchDto'), @('DTO-01-02', 'StockListRequ'), @('DTO-01-02', 'StockListRequest'), @('DTO-01-03', 'CustomerEntryRequestDto'),
                @('DTO-01-04', 'CustomerEntryDto'), @('DTO-02-01', 'ShipmentPlanShous'), @('DTO-02-02', 'InvoiceDto')) })
    New-SheetsBook $design ([ordered]@{ '処理' = @(@('No', 'クラスID', 'クラス名', '説明'), @([double]1, 'DTO-01-01', 'OrderSearchDto', '同じ名前'), @([double]2, 'DTO-01-01', 'OrderSearch', '同じ名前'), @([double]3, 'DTO-01-01', '', 'DTO-01-01 を返す'),
                @([double]4, 'DTO-01-02', 'StockListRequestDto', '一覧の名前が短い'), @([double]5, 'DTO-01-xx', 'customerEntryDto', '変数名'), @([double]6, 'DTO-xx-xx', 'ShipmentPlanShousaiDto', '途中で切れた名前'),
                @([double]7, '', '', 'Invoice の DTO-02-xx を返す'), @([double]8, '', '', 'Order の DTO-02-xx を返す'), @([double]9, '', '', 'DTO-0x・DTO-01-0・ADTO-01-xx')) })
    $r = Find-Duplicate $list $dir -OutXlsx $plan
    $pick = @($r.Uses | ForEach-Object { '{0}|{1}|{2}' -f ($_.Location -replace '^.*!'), $_.NewId, $_.Note } | Sort-Object -Culture '')
    Assert-Equal @('B2|DTO-01-05|同じ行に「OrderSearchDto」がある', 'B3|DTO-01-01|同じ行に「OrderSearch」がある', 'B4||', 'B5||名前の始めが同じ行がいくつもあるので、決められません。一覧の名前が途中で切れていないかも確かめてください', 'D4||') $pick
    $stray = @($r.Strays | ForEach-Object { '{0}|{1}|{2}' -f ($_.Location -replace '^.*!'), $_.Id, ($_.Note -replace '^書き間違いなら、.*', '') } | Sort-Object -Culture '')
    Assert-Equal @('B6|DTO-01-xx|同じ行に「CustomerEntryDto」があるので、DTO-01-04 と思われます', 'B7|DTO-xx-xx|名前の始めが「ShipmentPlanShous」と同じなので、DTO-02-01 かもしれません', 'D8|DTO-02-xx|近くに「Invoice」とあるので、DTO-02-02 かもしれません', 'D9|DTO-02-xx|') $stray '番号の前が違う ID（DTO-01）は候補にしない'
}

Test-Case 'Update-DuplicateId: 重複が無いときも、一覧に無い ID に手がかりを出し、選んだ所だけを直す。ID の列がいくつもあれば、同じ種類の ID だけを手がかりにする' {
    $dir = New-TestDir
    $list = Join-Path $dir 'ID の一覧.xlsx'; $design = Join-Path $dir '画面設計書.xlsx'; $plan = Join-Path $dir '重複ID.xlsx'
    New-SheetsBook $list ([ordered]@{ '画面一覧' = @(@('画面ID', '画面名'), @('SCR001', '受注一覧'), @('SCR002', '在庫照会')); 'メッセージ一覧' = @(@('メッセージID', 'メッセージ'), @('E001', '受注一覧を表示できません'), @('E002', '在庫が不足しています'))
            '画面項目' = @(@('項目ID', '項目名'), @('I01', '受注番号'), @('I02', '得意先')); 'コード' = @(@('区分コード', '区分名'), @('1', '新規'), @('2', '変更')) })
    New-SheetsBook $design ([ordered]@{ '処理' = @(@('No', '画面', '説明'), @([double]1, 'SCRxxx', '受注一覧'), @([double]2, '', '在庫が不足しているとき E0xx を出す'), @([double]3, 'SCR001', 'E001 と I99 を見る'), @([double]4, '', 'E099 を出す')) })
    $r = Find-Duplicate $list $design -OutXlsx $plan
    Assert-Equal 0 ($r.List.Count + $r.Uses.Count)
    Assert-Equal @('B2|SCRxxx|同じ行に「受注一覧」があるので、SCR001 と思われます', 'C3|E0xx|近くに「在庫」とあるので、E002 かもしれません', 'C5|E099|') @($r.Strays | ForEach-Object { '{0}|{1}|{2}' -f ($_.Location -replace '^.*!'), $_.Id, ($_.Note -replace '^書き間違いなら、.*', '') } | Sort-Object -Culture '') '項目ID（I99）と、数だけの ID は調べない'
    Assert-Match $r.Text '(?m)^重複した ID はありません$'
    Assert-Match $r.Text '次にすること: この Excel の「使っている所」のシートの黄色の欄で、直したい所だけ'
    Assert-Match $r.Notice '^一覧に無い ID を使っている所があります（3 種類・3 か所）: [^\n]+「使っている所」のシートに、全部の場所を出しています。そのうち 2 か所には、[^\n]+$'
    Assert-Equal @('使っている所', '使用中の番号') (Read-XlsxSheet $plan).Sheets

    # 選ばなければ、何も変えない
    $before = Get-Texts $design
    Assert-Throws { Use-Plan $plan @{ UseHint = $true } } '「使っている所」のシートの黄色の欄が、どの行も空欄か、「（一覧に無い ID）」のまま'
    Assert-Equal $before (Get-Texts $design)
    # 並びは E099・E0xx・SCRxxx。1 つは正しい ID を書き、1 つは空欄にして手がかりのとおりにする
    $rows = (Read-XlsxSheet $plan 1).Rows
    Assert-Equal @('E099', 'E0xx', 'SCRxxx') @(2..4 | ForEach-Object { $rows[$_]['A'] })
    Set-PlanCell $plan 1 @{ B3 = 'E002: 在庫が不足しています'; B4 = '' }
    $r = Use-Plan $plan @{ UseHint = $true }
    Assert-Match $r.Text 'ID を直しました: 使っている所 2 か所'
    $texts = Get-Texts $design
    Assert-True ($texts -contains '処理!B2=SCR001') ($texts -join "`n")
    Assert-True ($texts -contains '処理!C3=在庫が不足しているとき E002 を出す')
    Assert-True ($texts -contains '処理!C5=E099 を出す') '選んでいない所は、そのまま'

    # 一覧に無い ID も無ければ、Excel は作らない。Word だけを調べても、関係の無い知らせは出さない
    $word = New-ReplaceDocx (Join-Path $dir '手順書.docx') '@P{E001 を出す}'
    $none = Join-Path $dir '無し.xlsx'
    $r = Find-Duplicate $list $word -OutXlsx $none
    Assert-Match $r.Text '重複した ID はありません。一覧と同じ形の、一覧に無い ID を使っている所もありません'
    Assert-Equal 'False||0' ('{0}|{1}|{2}' -f (Test-Path -LiteralPath $none), $r.Notice, $r.Strays.Count)
    Assert-Match (Find-Duplicate $list).Text '設計書を指定していないので、一覧に無い ID は、一覧のファイルの中だけを探しました'
}

Test-Case 'Update-DuplicateId: Word の表は、その行に書いてある内容から選ぶ。数式は " " の中だけを見て、数式で入れた ID は変えない' {
    $dir = New-TestDir
    $list = Join-Path $dir 'メッセージ一覧.xlsx'; $word = Join-Path $dir '手順書.docx'; $plan = Join-Path $dir '重複.xlsx'
    New-SheetsBook $list ([ordered]@{ '一覧' = @(@('メッセージID', 'メッセージ'), @('C2', '受注番号を入力してください'), @('C2', '権限がありません')); '計算' = @(@('式', '文'), @('x', '権限がありません')) })
    Edit-ZipText $list 'xl/worksheets/sheet2.xml' { param($t) $t.Replace('</sheetData>', '<row r="4"><c r="A4" t="str"><f>C2&amp;"C2"</f><v>C2</v></c><c r="B4" t="inlineStr"><is><t>権限がありません</t></is></c></row></sheetData>') }
    New-ReplaceDocx $word '<w:tbl><w:tr><w:tc>@P{C2}</w:tc><w:tc>@P{権限がありません}</w:tc></w:tr><w:tr><w:tc>@P{C2}</w:tc><w:tc>@P{受注番号を入力してください}</w:tc></w:tr></w:tbl>'
    $r = Find-Duplicate $list $word $null $plan
    Assert-Equal @('計算!A4|C3', '本文!表 1 の 1 行目|C3', '本文!表 1 の 2 行目|C2') @($r.Uses | ForEach-Object { '{0}|{1}' -f $_.Location, $_.NewId } | Sort-Object { -[int]($_ -match '計算') }, { $_ })
    $null = Use-Plan $plan
    Assert-Match (Read-PartText $list 'xl/worksheets/sheet2.xml') '<f>C2&amp;"C3"</f>' 'セルの番地の C2 は変えない'
    Assert-Match (Read-PartText $word 'word/document.xml') '>C3<[\s\S]+権限がありません[\s\S]+>C2<[\s\S]+受注番号'
    Edit-ZipText $list 'xl/worksheets/sheet1.xml' { param($t) [regex]::Replace($t, '<c r="A3"([^>]*) t="inlineStr">.*?</c>', '<c r="A3"$1 t="str"><f>A2</f><v>C2</v></c>') }
    $r = Find-Duplicate $list
    Assert-Equal @('', '') @($r.List | ForEach-Object { $_.NewId })
    Assert-Match $r.List[1].Note '数式で入れた ID'
}

Test-Case 'Update-DuplicateId: 画面のように、コンソールの無い所で実行しても、最後まで進む（文字の色が決まっていない）' {
    $s = New-DuplicateSample
    $null = Find-Duplicate $s.List $s.Design $null $s.Plan
    $ps = [powershell]::Create()
    try {
        $null = $ps.AddScript({ param($Tool, $Plan) & $Tool -Plan $Plan -Force 3>&1 6>&1 | Out-String }).AddArgument($UpdateDuplicateId).AddArgument($s.Plan)
        $text = (@($ps.Invoke()) -join '') + (@($ps.Streams.Error) -join "`n")
    }
    finally { $ps.Dispose() }
    Assert-Match $text 'ID を振り直しました: 一覧 2 行・使っている所 2 か所'
}

Test-Case 'Update-DuplicateId: 新しい ID がもう使われている・2 回書いてある・選んだものが無いときは、何も書き換えずに、行を知らせて止まる' {
    $s = New-DuplicateSample
    $null = Find-Duplicate $s.List $s.Design $null $s.Plan
    $hash = (Get-FileHash -LiteralPath $s.List).Hash
    $copy = Join-Path $s.Dir '写し.xlsx'
    foreach ($c in @(@(1, @{ B3 = 'E003' }, '3 行目: 新しい ID「E003」は、もう使われています（メッセージ一覧\.xlsx メッセージ一覧!B5）'), @(1, @{ B3 = 'E009' }, 'E009」は、もう使われています（[\s\S]*画面設計書\.xlsx チェック!B6）'),
            @(1, @{ B3 = 'E020'; B5 = 'e020' }, '5 行目: 新しい ID「e020」は、3 行目にも書いてあります'), @(1, @{ B3 = 'E 20' }, '空白か改行'), @(1, @{ B3 = ' '; B5 = 'E002' }, 'どの行も空欄か、いまの ID のまま'), @(2, @{ B2 = 'E999: ない' }, '2 行目: 「E999: ない」は、E00\d の選ぶ名前にありません'))) {
        Copy-Item -LiteralPath $s.Plan -Destination $copy -Force
        Set-PlanCell $copy $c[0] $c[1]
        Assert-Throws { Use-Plan $copy } $c[2]
    }
    Assert-Throws { Use-Plan $s.List } '重複した ID の一覧ではないようです'
    Assert-Equal $hash (Get-FileHash -LiteralPath $s.List).Hash
}

Test-Case 'Update-DuplicateId: 二重に登録した行は番号を付けずに知らせ、1 つの ID を続きの行に分けて書いた表は重複とみなさない' {
    $dir = New-TestDir
    $a = Join-Path $dir 'メッセージ.xlsx'; $b = Join-Path $dir 'コード.xlsx'; $c = Join-Path $dir '桁.xlsx'
    New-SheetsBook $a ([ordered]@{ '一覧' = @(@('No', 'メッセージID', 'メッセージ'), @([double]1, 'E001', '在庫がありません'), @([double]2, 'E001', '在庫がありません'), @([double]3, 'E001', '権限がありません')) })
    $r = Find-Duplicate $a
    Assert-Equal @('', '', 'E002') @($r.List | ForEach-Object { $_.NewId })
    Assert-Match $r.List[1].Note '^一覧!B2 と内容も同じです。要らなければ行を消し'
    Assert-Match $r.Notice '設計書を指定していないので'
    New-SheetsBook $b ([ordered]@{ 'コード' = @(@('コードID', 'コード名', '値', '意味'), @('CD01', '受注区分', '1', '通常'), @('CD01', '受注区分', '2', '特急'), @('CD02', '出荷区分', '1', '済')) })
    Assert-Match (Find-Duplicate $b).Text '重複した ID はありません'
    # 桁が足りなければ、空いている番号。番号の無い ID は、人が決める
    New-SheetsBook $c ([ordered]@{ '機能' = @(@('機能ID', '機能名'), @('F98', '甲'), @('F99', '乙'), @('F99', '丙'), @('T_X', '丁'), @('T_X', '戊')) })
    $r = Find-Duplicate $c
    Assert-Equal @('', 'F100', '', '') @($r.List | ForEach-Object { $_.NewId })
    Assert-Match $r.List[1].Note '桁を増やしました'
    Assert-Match $r.List[3].Note '番号の無い ID'
}

Test-Case 'Update-DuplicateId: 項目ID は画面ごとに重複を見る。どの列の ID か決められないときは、列の名前を出して止まる' {
    $dir = New-TestDir
    $a = Join-Path $dir '画面1.xlsx'; $b = Join-Path $dir '画面2.xlsx'; $c = Join-Path $dir '項目一覧.xlsx'; $d = Join-Path $dir '二つ.xlsx'
    New-SheetsBook $a ([ordered]@{ '項目' = @(@('項目ID', '項目名'), @('IT01', '受注番号'), @('IT02', '得意先'), @('IT02', '担当者')); '説明' = @(@('内容', '備考'), @('担当者は IT02 を参照', '')) })
    New-SheetsBook $b ([ordered]@{ '項目' = @(@('項目ID', '項目名'), @('IT01', '出荷番号'), @('IT02', '倉庫'))})
    $r = Find-Duplicate $a, $b
    Assert-Equal @('項目!A3|', '項目!A4|IT03') @($r.List | ForEach-Object { '{0}|{1}' -f $_.Location, $_.NewId })
    # 内容が短い（3 文字まで）ときは、ほかの言葉の一部かもしれないので、手がかりにとどめる
    Assert-Equal @('画面1.xlsx|説明!A2||「担当者」とあるので、IT03 かもしれません') @($r.Uses | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.File, $_.Location, $_.NewId, $_.Note }) 'ほかの画面の IT02 は、別のもの'
    # 別の画面で使っている番号は、避けなくてよい。同じ重複がほかの画面にもあれば、選ぶときの名前を分ける
    $f = Join-Path $dir '画面3.xlsx'; $plan = Join-Path $dir '重複.xlsx'
    New-SheetsBook $f ([ordered]@{ '項目' = @(@('項目ID', '項目名'), @('IT02', '得意先'), @('IT09', '倉庫')) })
    Assert-Equal @('', 'IT03') @((Find-Duplicate $a, $f).List | ForEach-Object { $_.NewId })
    New-SheetsBook $f ([ordered]@{ '項目' = @(@('項目ID', '項目名'), @('IT02', '得意先'), @('IT02', '担当者')); '説明' = @(@('内容', '備考'), @('IT02 の担当者', '')) })
    $r = Find-Duplicate $a, $f $null $null $plan
    Assert-Equal @('', 'IT03', '', 'IT04') @($r.List | ForEach-Object { $_.NewId })
    Assert-Match (@($r.Uses | Where-Object File -eq '画面3.xlsx')[0].Note) 'IT04 かもしれません' 'そのファイルの行の中から選ぶ'
    Assert-Equal @('IT02: 得意先', 'IT03: 担当者', 'IT02: 得意先（画面3.xlsx 項目!A2）', 'IT04: 担当者') @(2..5 | ForEach-Object { (Read-XlsxSheet $plan).Rows[$_]['H'] })
    New-SheetsBook $c ([ordered]@{ '項目' = @(@('画面ID', '画面名', '項目ID', '項目名'), @('S01', '一覧', 'IT01', '甲'), @('S01', '一覧', 'IT02', '乙'), @('S02', '登録', 'IT01', '丙'), @('', '', 'IT01', '丁')) })
    foreach ($h in @('', '項目ＩＤ')) { Assert-Equal @('項目!C4', '項目!C5') @((Find-Duplicate $c -Header $h).List | ForEach-Object { $_.Location }) "別の画面の IT01 は、重複ではない（$h）" }
    $e = Join-Path $dir '使う表.xlsx'
    New-SheetsBook $e ([ordered]@{ '表' = @(@('画面ID', 'メッセージID', '条件'), @('S01', 'M01', '甲'), @('S01', 'M02', '乙'), @('S02', 'M01', '丙'), @('S02', 'M02', '丁')) })
    Assert-Throws { Find-Duplicate $e } 'どの列の ID を調べるか決められません（画面ID・メッセージID）。-Header'
    New-SheetsBook $d ([ordered]@{ '画面' = @(@('画面ID', '画面名'), @('S01', '甲'), @('S01', '乙')); 'メッセージ' = @(@('メッセージID', '文'), @('M01', 'あ'), @('M01', 'い')) })
    Assert-Throws { Find-Duplicate $d } '重複のある ID の列がいくつもあります（画面ID: 1 種類、メッセージID: 1 種類）'
    Assert-Equal @('S01', 'S01') @((Find-Duplicate $d -Header '画面ID').List | ForEach-Object { $_.Id })
    Assert-Throws { Find-Duplicate $d -Header '帳票ID' } '見出しが「帳票ID」で、ID の並ぶ列が見つかりません'
}

Test-Case 'Update-DuplicateId: 数だけの ID は、数のセルのまま振り直す（使っている所は探さずに知らせる）' {
    $dir = New-TestDir
    $file = Join-Path $dir '社員.xlsx'; $plan = Join-Path $dir '重複.xlsx'
    New-SheetsBook $file ([ordered]@{ '社員' = @(@('社員番号', '氏名'), @([double]1001, '佐藤'), @([double]1002, '鈴木'), @([double]1002, '高橋')) })
    $r = Find-Duplicate $file $null $null $plan
    Assert-Match $r.Notice '数だけの ID（1002）は、ほかの数と見分けられないので'
    $null = Use-Plan $plan
    Assert-Match (Read-PartText $file 'xl/worksheets/sheet1.xml') '<c r="A4"(?: s="\d+")?><v>1003</v></c>'
    Assert-Equal @('1001', '1002', '1003') @(2..4 | ForEach-Object { (Read-XlsxSheet $file).Rows[$_]['A'] })
}

Test-Case 'Update-DuplicateId: 設計書のサンプルには重複が無い。わざと重複させると、自動で選んだ所と手がかりは、どれも元の ID のとおりになる' {
    $dir = New-TestDir
    Copy-Item -Path (Join-Path (Split-Path -Parent $script:ToolsDir) 'docs/design-sample/*') -Destination $dir -Recurse
    $r = Find-Duplicate $dir
    Assert-Match $r.Text '重複した ID はありません'
    Assert-Equal 0 $r.List.Count
    # E0007 を E0004 とまちがえて付けたことにすると、E0007 だった所の手がかりは、どれも 2 つ目の E0004 になる
    $before = @{}
    foreach ($h in @(& $SearchExcel -Pattern 'E000[47]' -Path $dir 6>$null 3>$null)) { $before[('{0}|{1}|{2}' -f $h.File, $h.Location, $h.Kind)] = @([regex]::Matches($h.Text, 'E000[47]') | ForEach-Object { $_.Value }) }
    $null = & $ReplaceExcel -Pattern 'E0007' -Replacement 'E0004' -SimpleMatch -Path $dir -Force 6>$null
    $r = Find-Duplicate $dir
    Assert-Equal @('', 'E0011') @($r.List | ForEach-Object { $_.NewId })
    Assert-Equal (@($before.Values | ForEach-Object { $_ }).Count - 2) $r.Uses.Count '一覧の 2 行のほかの所'
    $chosen = 0
    foreach ($g in @($r.Uses | Group-Object { '{0}|{1}' -f $_.File, $_.Location })) {
        $was = @($before[@($before.Keys | Where-Object { $_.StartsWith($g.Name + '|') })[0]])
        for ($i = 0; $i -lt $g.Count; $i++) {
            $id = $g.Group[$i].NewId
            if (-not $id) { $id = [regex]::Match($g.Group[$i].Note, 'E\d{4}(?= かもしれません)').Value }
            if ($id) { $chosen++; Assert-Equal $was[$i].Replace('E0007', 'E0011') $id ('{0} の {1} 番目' -f $g.Name, ($i + 1)) }
        }
    }
    Assert-True ($chosen -ge 10) "自動か手がかりで決まった所: $chosen"
}
