#     Select-RequirementImpact.ps1 のテスト。要件一覧・設計書・テスト仕様書はテストの中で作る

$ImpactTool = Join-Path $script:ToolsDir 'Select-RequirementImpact.ps1'

function New-ImpactBook {
    #     ツールの出力の印の無いブック（人が書いた設計書と同じ）を作る。Sheets: 名前 → @(行の配列...)
    param([string] $Path, $Sheets)
    $dir = Split-Path $Path -Parent
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
    New-SheetsBook $Path $Sheets
}

function New-ImpactScreen {
    param([string] $Path, [string] $Id, [string] $Name)
    New-ImpactBook $Path ([ordered]@{ '画面概要' = @(@('画面ID', $Id), @('画面名', $Name)); 'イベント定義' = @(@('イベントID', 'イベント名'), @('EV01', '初期表示')) })
}

function New-ImpactData {
    #     要件: REQ-001 の内容を変更、REQ-003 を削除、REQ-005 を追加。REQ-002（空白・全角だけの違い）と REQ-004 は変わらない
    param([string] $Dir)
    $header = @('No', '要件ID', '要件名', '内容', '更新日')
    New-ImpactBook (Join-Path $Dir '要件一覧_v1.0.xlsx') ([ordered]@{ '要件一覧' = @($header, @('1', 'REQ-001', '受注を検索する', '受注日で絞り込む', '10/1'), @('2', 'REQ-002', '受注を登録する', '1 件ずつ登録する', '10/1'), @('3', 'REQ-003', '出荷指示を送る', '日次で送る', '10/1'), @('4', 'REQ-004', '受注の詳細を見る', '参照だけ', '10/1')) })
    New-ImpactBook (Join-Path $Dir '要件一覧_v1.1.xlsx') ([ordered]@{ '要件一覧' = @($header, @('1', 'REQ-001', '受注を検索する', '受注日と得意先で絞り込む', '12/1'), @('2', 'REQ-002', '受注を登録する', '１件ずつ登録する', '12/1'), @('3', 'REQ-004', '受注の詳細を見る', '参照だけ', '10/1'), @('4', 'REQ-005', '受注を取り消す', '理由を残す', '12/1')) })
    $design = Join-Path $Dir '設計書'
    New-ImpactBook (Join-Path $design 'DD00_要件対応表.xlsx') ([ordered]@{ '対応表' = @(@('要件ID', '画面ID'), @('REQ-001', 'SCR001'), @('REQ-002', 'SCR002'), @('REQ-003', 'IF001'), @('REQ-004', 'SCR003')) })
    New-ImpactScreen (Join-Path $design 'DD02_画面設計書_SCR001.xlsx') 'SCR001' '受注一覧'
    New-ImpactScreen (Join-Path $design 'DD02_画面設計書_SCR002.xlsx') 'SCR002' '受注登録'
    New-ImpactScreen (Join-Path $design 'DD02_画面設計書_SCR003.xlsx') 'SCR003' '受注詳細'
    New-ImpactBook (Join-Path $design 'DD06_IF定義書_IF001.xlsx') ([ordered]@{ 'IF概要' = @(@('IF ID', 'IF001'), @('IF名', '出荷指示データ')) })
    New-ImpactBook (Join-Path $Dir 'テスト/UT_受注.xlsx') ([ordered]@{ 'ケース' = @(@('No', '画面ID', '確認内容', '期待結果', '結果'), @('1', 'SCR001', '初期表示', '初期値が出る', 'OK'), @('2', '', '検索', '一覧に出る', 'OK'), @('3', 'SCR002', '登録', '登録できる', 'OK'), @('4', '', 'REQ-003 の確認', '送れる', 'OK'), @('5', '', 'REQ-003 の再送', '送れる', '対象外')) })
    return @{ Old = (Join-Path $Dir '要件一覧_v1.0.xlsx'); New = (Join-Path $Dir '要件一覧_v1.1.xlsx'); DesignPath = $design; TestPath = (Join-Path $Dir 'テスト') }
}

function Format-Impact {
    param($Items)
    return @($Items | ForEach-Object { '{0}|{1}|{2}|{3}|{4}' -f $_.Kind, $_.Priority, $_.RequirementId, $_.File, $_.Location })
}

Test-Case 'Select-RequirementImpact: 要件一覧の旧版と新版の違いから、要件 ID を書いた設計書・テスト（高）と、同じ行の ID の設計書・テスト（中）を選ぶ' {
    $dir = New-TestDir
    $a = New-ImpactData $dir
    $out = Join-Path $dir 'out.xlsx'
    $script:impact = $null
    $text = Get-HostText { $script:impact = @(& $ImpactTool @a -OutXlsx $out) }
    Assert-Equal @(
        '設計書|高|REQ-001|DD00_要件対応表.xlsx|対応表!A2', '設計書|高|REQ-003|DD00_要件対応表.xlsx|対応表!A4',
        '設計書|中|REQ-001|DD02_画面設計書_SCR001.xlsx|画面概要!B1', '設計書|中|REQ-003|DD06_IF定義書_IF001.xlsx|IF概要!B1',
        'テスト|高|REQ-003|UT_受注.xlsx|ケース!A5', 'テスト|中|REQ-001|UT_受注.xlsx|ケース!A2', 'テスト|中|REQ-001|UT_受注.xlsx|ケース!A3') (Format-Impact $script:impact)
    Assert-Equal 'SCR001 の設計書（DD00_要件対応表.xlsx 対応表!A2 でつながる）' $script:impact[2].Reason
    Assert-Match $text '要件の変更 3 件（変更 1・追加 1・削除 1）'
    Assert-Match $text '見直す設計書 3 ファイル（高 1・中 2）/ 読んだ設計書 5 ファイル'
    Assert-Match $text '見直すテスト 3 件（高 1・中 2）/ テストケース 4 件'
    Assert-Match $text '\[変更\] REQ-001 受注を検索する: 内容「受注日で絞り込む」→「受注日と得意先で絞り込む」'
    Assert-Match $text '\[追加\] REQ-005 受注を取り消す（設計書にまだ出てきません（これから書くものです）。テストがまだありません）'
    Assert-Match $text '\[削除\] REQ-003 出荷指示を送る（設計書に残っています。消すところを確かめてください）'
    $book = Read-XlsxSheet -Path $out
    Assert-Equal @('要件の変更', '見直す設計書', '見直すテスト', '読み取り結果') $book.Sheets
    Assert-Equal '変更|REQ-001|受注を検索する|内容|受注日で絞り込む|受注日と得意先で絞り込む|2|2' ((@('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H') | ForEach-Object { $book.Rows[2][$_] }) -join '|')
    Assert-Equal 1 @($book.Links | Where-Object { $_.Location -eq "'要件一覧'!B2" }).Count '要件一覧の該当セルへのリンク'
}

Test-Case 'Select-RequirementImpact: 変更が無ければ何も選ばない。要件を読めない一覧は、すべて追加・削除とみなさずに止まる' {
    $dir = New-TestDir
    $a = New-ImpactData $dir
    $a.New = $a.Old
    $script:impact = $null
    $text = Get-HostText { $script:impact = @(& $ImpactTool @a) }
    Assert-Equal 0 $script:impact.Count
    Assert-Match $text '要件に変更はありません（旧版 4 件・新版 4 件'
    $memo = Join-Path $dir 'メモ.xlsx'
    New-ImpactBook $memo ([ordered]@{ 'メモ' = @(@('日付', '内容'), @('10/1', '打ち合わせ')) })
    $a.New = $memo
    Assert-Throws { & $ImpactTool @a 3>$null 6>$null } '新版の要件一覧から要件を読めませんでした'
}

Test-Case 'Select-RequirementImpact: 一覧の書き方の違い（状態の列の「削除」・片方だけの列・ID の付け替え・何行かに分けた要件・CSV）を読み分ける' {
    $dir = New-TestDir
    $old = Join-Path $dir '旧.csv'
    @('要件ID,要件名,内容,状態', 'REQ-001,検索,日付で探す,', 'REQ-002,登録,登録する,', 'REQ-003,印刷,紙に出す,欠番', 'REQ-004,通知,メールする,', 'REQ-005,集計,月ごと,') | Set-Content -LiteralPath $old -Encoding UTF8
    # 新版は Excel。REQ-001 は 2 行に分けて書き、続きの行だけが違う。優先度は新版だけの列
    $new = Join-Path $dir '新.xlsx'
    New-ImpactBook $new ([ordered]@{ '要件' = @(@('要件ID', '要件名', '内容', '状態', '優先度'), @('REQ-001', '検索', '日付で探す', '', '高'), @('', '', '得意先でも探す', '', ''), @('REQ-002', '登録', '登録する', '廃止', '高'), @('REQ-003', '印刷', '帳票に出す', '欠番', '低'), @('REQ-014', '通知', 'メールする', '', '中'), @('REQ-005', '集計', '月ごと', '', '中')) })
    $design = Join-Path $dir '設計書'
    New-ImpactBook (Join-Path $design 'メモ.xlsx') ([ordered]@{ 'メモ' = @(@('対応', '備考'), @('REQ-005', 'なし')) })
    $text = Get-HostText { & $ImpactTool -Old $old -New $new -DesignPath $design 3>&1 | ForEach-Object { if ($_ -is [System.Management.Automation.WarningRecord]) { Write-Host "$_" } } }
    Assert-Match $text '要件の変更 4 件（変更 1・追加 1・削除 2）'
    Assert-Match $text '\[変更\] REQ-001 検索: 内容「日付で探す」→「日付で探す 得意先でも探す」'
    Assert-Match $text '\[削除\] REQ-002 登録' '状態を「廃止」にした要件'
    Assert-NotMatch $text 'REQ-003' '前から欠番の要件'
    Assert-Match $text '\[追加\] REQ-014 通知（名前が同じ REQ-004 が削除されています'
    Assert-Match $text '片方の版にしか値の無い列は、比べていません: 優先度（新版だけ）'
    Assert-NotMatch $text 'テスト' '-TestPath が無ければ、テストのことは言わない'
}

Test-Case 'Select-RequirementImpact: 範囲（REQ-001〜REQ-003）・マトリクスの ○・機能 ID を通したつながり・Word の段落と表も読む' {
    $dir = New-TestDir
    $old = Join-Path $dir '旧.csv'; $new = Join-Path $dir '新.csv'
    $list = { param($Two, $Five, $Six, $Seven) @('要件ID,要件名,内容', 'REQ-001,あ,1', "REQ-002,い,$Two", 'REQ-003,う,1', 'REQ-004,え,1', "REQ-005,お,$Five", "REQ-006,か,$Six", "REQ-007,き,$Seven", 'REQ-002-1,く,1') }
    & $list 1 1 1 1 | Set-Content -LiteralPath $old -Encoding UTF8
    & $list 2 2 2 2 | Set-Content -LiteralPath $new -Encoding UTF8
    $design = Join-Path $dir '設計書'
    foreach ($n in 1..6) { New-ImpactScreen (Join-Path $design "画面設計書_SCR00$n.xlsx") "SCR00$n" "画面$n" }
    # REQ-002: 範囲の間。REQ-002-1 は別の要件
    New-ImpactBook (Join-Path $design '範囲.xlsx') ([ordered]@{ '対応' = @(@('要件', '画面ID'), @('ＲＥＱ－００１ ～ REQ-003', 'SCR001'), @('REQ-002-1', 'SCR006')) })
    # REQ-005: 要件が行、画面が列のマトリクス。REQ-006: 要件が列、画面が行のマトリクス
    New-ImpactBook (Join-Path $design 'マトリクス.xlsx') ([ordered]@{
            '要件×画面' = @(@('要件', '名前', 'SCR002', 'SCR003', 'SCR004'), @('REQ-004', 'え', '○', '', ''), @('REQ-005', 'お', '', '○', '－'))
            '画面×要件' = @(@('画面ID', 'REQ-005', 'REQ-006'), @('SCR003', '○', ''), @('SCR004', '', '●'), @('SCR005', '', '')) })
    # REQ-007: 機能一覧の機能 ID → 画面一覧の機能 ID → 画面
    New-ImpactBook (Join-Path $design '機能一覧.xlsx') ([ordered]@{ '機能一覧' = @(@('機能ID', '機能名', '要件ID'), @('F01', '検索', 'REQ-004'), @('F07', '集計', 'REQ-007')) })
    New-ImpactBook (Join-Path $design '画面一覧.xlsx') ([ordered]@{ '画面一覧' = @(@('画面ID', '画面名', '機能ID'), @('SCR002', '画面2', 'F01'), @('SCR005', '画面5', 'F07')) })
    New-WordDoc (Join-Path $design '方針.docx') @('REQ-005 と REQ-006 は次のとおりとする', @(@('要件', '画面'), @('REQ-006', 'SCR002')))
    $r = @(& $ImpactTool -Old $old -New $new -DesignPath $design 6>$null)
    $of = { param($Id) @($r | Where-Object { $_.RequirementId -eq $Id } | ForEach-Object { '{0}|{1}' -f $_.Priority, $_.File } | Sort-Object) }
    Assert-Equal @('中|画面設計書_SCR001.xlsx', '高|範囲.xlsx') (& $of 'REQ-002')
    Assert-Equal @('中|画面設計書_SCR003.xlsx', '高|マトリクス.xlsx', '高|方針.docx') (& $of 'REQ-005')
    Assert-Equal @('中|画面設計書_SCR002.xlsx', '中|画面設計書_SCR004.xlsx', '高|マトリクス.xlsx', '高|方針.docx') (& $of 'REQ-006') 'SCR002 は Word の表の行'
    Assert-Equal @('中|画面設計書_SCR005.xlsx', '高|機能一覧.xlsx') (& $of 'REQ-007')
    Assert-Equal @() @($r | Where-Object { $_.File -match 'SCR006' }) 'REQ-002-1 は変わっていない'
}

Test-Case 'Select-RequirementImpact: テスト仕様書の見出し（表の上の画面ID・要件）と、画面設計書に直接書いた要件 ID からも選ぶ。設計書のフォルダにある要件一覧とテスト仕様書は、設計書としない' {
    $dir = New-TestDir
    $a = New-ImpactData $dir
    # 画面設計書に要件 ID を書いている（SCR003 → REQ-001）
    New-ImpactBook (Join-Path $a.DesignPath 'DD02_画面設計書_SCR003.xlsx') ([ordered]@{ '画面概要' = @(@('画面ID', 'SCR003'), @('関連要件', 'REQ-001')) })
    New-ImpactBook (Join-Path $dir 'テスト/UT_詳細.xlsx') ([ordered]@{ 'ケース' = @(@('対象画面', 'SCR003'), @('No', '確認内容', '期待結果', '結果'), @('1', '表示', '出る', 'OK')) })
    New-ImpactBook (Join-Path $dir 'テスト/IT_出荷.xlsx') ([ordered]@{ 'ケース' = @(@('対象要件', 'REQ-003'), @('No', '確認内容', '期待結果', '結果'), @('1', '送信', '届く', 'OK')) })
    # 要件一覧・テスト仕様書・設計書を、同じフォルダの下に置く
    $a.DesignPath = $dir; $a.TestPath = $dir
    $r = @(& $ImpactTool @a 3>$null 6>$null)
    Assert-Equal @('REQ-001|設計書/DD00_要件対応表.xlsx', 'REQ-003|設計書/DD00_要件対応表.xlsx', 'REQ-001|設計書/DD02_画面設計書_SCR003.xlsx') @($r | Where-Object { $_.Kind -eq '設計書' -and $_.Priority -eq '高' } | ForEach-Object { '{0}|{1}' -f $_.RequirementId, ($_.File -replace '\\', '/') })
    Assert-Equal @('高|REQ-003|IT_出荷.xlsx|1', '高|REQ-003|UT_受注.xlsx|4', '中|REQ-001|UT_受注.xlsx|1', '中|REQ-001|UT_受注.xlsx|2', '中|REQ-001|UT_詳細.xlsx|1') @($r | Where-Object { $_.Kind -eq 'テスト' } | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.Priority, $_.RequirementId, (Split-Path $_.File -Leaf), $_.Id })
}

Test-Case 'Select-RequirementImpact: Get-Help でヘルプが表示される' {
    Assert-Match (Get-Help $ImpactTool).Synopsis '見直す設計書とテストケースを選びます'
}
