#     New-IntegrationTestDraft.ps1 のテスト（詳細設計サンプルと、帳票・バッチ・受信の IF から、結合テスト仕様書の下書きを作る）

$IntegrationDraft = Join-Path $script:ToolsDir 'New-IntegrationTestDraft.ps1'
$designSample = Join-Path $script:RepoRoot 'docs/design-sample'

Test-Case 'New-IntegrationTestDraft: 画面遷移・業務の流れ・データのつながり・同時の操作・IF のケースを、設計書の内容で作る' {
    $out = Join-Path (New-TestDir) 'IT_下書き.xlsx'
    $cases = @(& $IntegrationDraft $designSample -OutXlsx $out 6>$null)
    $of = { param($view) @($cases | Where-Object { $_.Viewpoint -eq $view }) }
    $find = { param($content) $c = @($cases | Where-Object { $_.Content -eq $content }); Assert-Equal 1 $c.Count $content; $c[0] }

    # 画面遷移: イベント定義・画面概要・画面一覧の 3 か所に書いてある遷移を 1 件にし、引き渡し項目と備考の条件を入れる
    Assert-Equal 6 @(& $of '画面遷移').Count
    $link = & $find '受注一覧（SCR001） → 受注詳細（SCR003）: 受注番号リンク'
    Assert-Equal "1. 受注一覧（SCR001）を開く`n2. 「受注番号リンク」（一覧の受注番号押下）を行う" $link.Steps
    Assert-Equal "受注詳細（SCR003）が開く`n元の画面で選んだ・入力した「受注番号」が、開いた画面に引き継がれる" $link.Expected
    Assert-Equal 'SCR001 受注一覧' $link.Function
    Assert-Equal '異常' (& $find '受注詳細（SCR003） → 受注一覧（SCR001）: 初期表示（受注が存在しない場合）').Kind

    # 業務の流れ: 入口の画面から登録まで
    $flow = & $find '受注一覧（SCR001） → 受注登録（SCR002） → 「登録」 → 受注詳細（SCR003）'
    Assert-Equal "1. 受注一覧（SCR001）を開く`n2. 「新規登録」（新規登録ボタン押下）で、受注登録（SCR002）を開く`n3. 「登録」（登録ボタン押下）を行う" $flow.Steps
    Assert-Equal "受注（T_ORDER）・受注明細（T_ORDER_DETAIL）が登録される`n商品マスタ（M_PRODUCT）が更新される`n受注詳細（SCR003）が開く" $flow.Expected

    # データのつながり: 確かめる側は、参照するだけのイベント
    $toIf = & $find '受注登録（SCR002）「登録」 → 出荷指示データ（IF001）: 受注（T_ORDER）・受注明細（T_ORDER_DETAIL）'
    Assert-Equal "1. 受注登録（SCR002）の「登録」を行う`n2. 出荷指示データ（IF001）を送信する" $toIf.Steps
    Assert-Match (& $find '受注詳細（SCR003）「キャンセル」 → 受注登録（SCR002）: 商品マスタ（M_PRODUCT）').Steps '「商品コード入力」を行う$'
    Assert-Match (& $find '受注詳細（SCR003）「キャンセル」 → 出荷指示データ（IF001）: 受注（T_ORDER）').Expected '抽出条件（受注ステータス＝.+）に合わなくなったデータは出ない$'
    Assert-True (@(& $of 'データのつながり' | Where-Object { $_.Content -match '^受注一覧' }).Count -eq 0) '参照だけの画面は、書き込む側にしない'

    # 同時の操作: 「他のユーザーにより更新されています」を出す 2 つのイベント
    Assert-Equal @('受注詳細（SCR003）「更新」: ほかの人が先に更新したとき', '受注詳細（SCR003）「キャンセル」: ほかの人が先に更新したとき') @(& $of '同時の操作' | ForEach-Object { $_.Content })
    Assert-Match @(& $of '同時の操作')[0].Expected '^2 人目に E0006「他のユーザーにより更新されています。'

    # IF: 設計書の 0 件・エラー・後処理を期待結果にする
    Assert-Equal '0バイトのファイルを送信する' (& $find '出荷指示データ（IF001）: 対象のデータが 0 件').Expected
    Assert-Match (& $find '出荷指示データ（IF001）: 送信に失敗する').Expected '^送信に失敗した場合は後処理を行わず'
    Assert-Equal '郵便番号、住所、電話番号、希望納品日' (& $find '出荷指示データ（IF001）: 任意の項目がすべて空').InputValue

    # シートと、既存のツールでの読み取り。IF のテストがあるとみなされる
    $book = Read-XlsxSheet -Path $out -Index 1
    Assert-Equal @('一覧', '画面遷移', '業務の流れ', 'データのつながり', '同時の操作', 'IF', '設計書で確かめること') $book.Sheets
    $spec = @(& (Join-Path $script:ToolsDir 'Test-TestSpec.ps1') $out 6>$null 3>$null | Where-Object { $_.Item -ne '異常系が少ない' })
    Assert-Equal 0 $spec.Count (@($spec | ForEach-Object { $_.Detail }) -join ' / ')
    $trace = @(& (Join-Path $script:ToolsDir 'Test-Traceability.ps1') -DesignPath $designSample -TestPath $out 6>$null 3>$null)
    Assert-Equal 0 @($trace | Where-Object { $_.Kind -eq 'IF' -or $_.Kind -eq '画面' }).Count '画面と IF のテストの抜けは無い'

    Assert-Throws { & $IntegrationDraft $designSample -OutXlsx $out 6>$null } '-Force を付けたときだけ上書き'
}

Test-Case 'New-IntegrationTestDraft: 帳票・バッチ・受信の IF と、論理名の使用テーブルをつなげ、設計書に無いことを知らせる' {
    $dir = New-TestDir
    $screen = { param($id, $name) @('画面ID', $id, '画面名', $name, '', '') }
    $head = @('イベントID', 'イベント名', 'トリガー', '使用テーブル', 'メッセージ', '遷移先')
    New-SheetsBook (Join-Path $dir '画面設計書_SCR001_顧客一覧.xlsx') ([ordered]@{ 'イベント定義' = @((& $screen 'SCR001' '顧客一覧'), @(), $head,
                @('EV01', '検索', '検索ボタン', '顧客(R)', '', ''), @('EV02', '編集', '編集ボタン', '', '', '顧客編集画面'), @('EV03', '印刷', '印刷ボタン', 'M_CUSTOMER', '', 'SCR009')) })
    New-SheetsBook (Join-Path $dir '画面設計書_SCR002_顧客編集.xlsx') ([ordered]@{ 'イベント定義' = @((& $screen 'SCR002' '顧客編集'), @(), $head,
                @('EV01', '保存', '保存ボタン', '顧客（R、U）', '', '-'), @('EV02', '削除', '削除ボタン', 'M_CUSTOMER(D)', '', 'どこか')) })
    New-SheetsBook (Join-Path $dir 'テーブル定義書.xlsx') ([ordered]@{ 'M_CUSTOMER' = @(@('テーブルID', 'M_CUSTOMER', 'テーブル名', '顧客'), @(), @('論理名', '物理名', 'データ型'), @('顧客コード', 'CUSTOMER_CD', 'CHAR')) })
    New-SheetsBook (Join-Path $dir '帳票設計書_RPT001.xlsx') ([ordered]@{ '帳票概要' = @(@('帳票ID', 'RPT001', '帳票名', '顧客台帳'), @('使用テーブル', 'M_CUSTOMER')) })
    New-SheetsBook (Join-Path $dir 'バッチ設計書_BAT001.xlsx') ([ordered]@{ '処理' = @(@('バッチID', 'BAT001', 'バッチ名', '集計'), @(), @('No', '処理', '使用テーブル'), @('1', '顧客を読む', 'M_CUSTOMER(R)'), @('2', '集計を書く', 'T_SUMMARY(C)')) })
    New-SheetsBook (Join-Path $dir 'IF定義書_IF002.xlsx') ([ordered]@{ 'IF概要' = @(@('IF ID', 'IF002', 'IF名', '顧客データ'), @('連携区分', '受信'), @('送信元', '会員システム'))
            'レコード定義' = @(@('IF ID', 'IF002', 'IF名', '顧客データ', ''), @(), @('項目名', '属性', '桁数', '必須', '登録先'), @('顧客コード', '文字', '8', '○', 'M_CUSTOMER.CUSTOMER_CD'), @('登録日', '日付', '8', '', 'M_CUSTOMER.CREATED')) })
    $out = Join-Path (New-TestDir) 'IT.xlsx'
    $cases = @(& $IntegrationDraft $dir -OutXlsx $out 6>$null)
    $data = @($cases | Where-Object { $_.Viewpoint -eq 'データのつながり' })
    $pair = { param($pattern) @($data | Where-Object { $_.Content -match $pattern }) }
    foreach ($to in @('顧客一覧（SCR001）', '顧客台帳（RPT001）', '集計（BAT001）')) {
        Assert-Equal 1 @(& $pair ('^顧客編集（SCR002）「保存」 → ' + [regex]::Escape($to))).Count "保存 → $to"
        Assert-Equal 1 @(& $pair ('^顧客データ（IF002） → ' + [regex]::Escape($to))).Count "受信 → $to"
    }
    Assert-Equal "更新した 顧客（M_CUSTOMER）の内容が、顧客台帳（RPT001）に出る" @(& $pair '「保存」 → 顧客台帳')[0].Expected
    Assert-Equal "削除した 顧客（M_CUSTOMER）のデータが、顧客台帳（RPT001）に出ない" @(& $pair '「削除」 → 顧客台帳')[0].Expected
    Assert-Equal "1. 顧客データ（IF002）を受信して取り込む`n2. 集計（BAT001）を実行する" @(& $pair '顧客データ（IF002） → 集計')[0].Steps

    # 遷移先を画面名で書いたもの・一覧に無い画面・分からない書き方
    Assert-Equal 1 @($cases | Where-Object { $_.Content -eq '顧客一覧（SCR001） → 顧客編集（SCR002）: 編集' }).Count
    $rows = (Read-XlsxSheet -Path $out -Index 6).Rows
    $findings = @($rows.Keys | Sort-Object | ForEach-Object { '{0}|{1}|{2}' -f $rows[$_]['A'], $rows[$_]['B'], $rows[$_]['C'] }) -join "`n"
    Assert-Match $findings '「印刷」の遷移先 SCR009 が、画面一覧にも画面設計書にもありません'
    Assert-Match $findings '「削除」の遷移先「どこか」が、どの画面か分かりません'
    Assert-Match $findings '「印刷」の使用テーブル M_CUSTOMER に、登録・更新などの操作'
    Assert-Match $findings 'T_SUMMARY\|集計（BAT001）だけが使っています'
    Assert-Match $findings '顧客データ（IF002）\|0 件のときの動きが、設計書に見つかりません'

    # 受信の IF のケース
    $if = @($cases | Where-Object { $_.Viewpoint -eq 'IF' } | ForEach-Object { $_.Content -replace '^.+?: ', '' })
    foreach ($c in @('受信したデータを取り込む', '対象のデータが 0 件', 'すべての項目が最大の桁数', '任意の項目がすべて空', '必須の項目が空', '桁数を超えた項目', '数字・日付でない値', '同じデータを 2 回受信する')) { Assert-True ($if -contains $c) $c }

    # -Target: 関係するケースだけ
    $only = @(& $IntegrationDraft $dir -OutXlsx $out -Force -Target 'BAT*' 6>$null)
    Assert-Equal @('顧客編集（SCR002）「保存」 → 集計（BAT001）: 顧客（M_CUSTOMER）', '顧客編集（SCR002）「削除」 → 集計（BAT001）: 顧客（M_CUSTOMER）', '顧客データ（IF002） → 集計（BAT001）: 顧客（M_CUSTOMER）') @($only | ForEach-Object { $_.Content })
    Assert-Equal 'IT-001' $only[0].Id
    Assert-Throws { & $IntegrationDraft $dir -OutXlsx $out -Force -Target 'ZZZ' 6>$null 3>$null } 'に合う画面・帳票・バッチ・IF がありません: ZZZ'
}

Test-Case 'New-IntegrationTestDraft: 使用テーブルを右の欄に書いた帳票と、1 つのブックの送信・受信の IF を読む' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir '帳票設計書_RPT001.xlsx') ([ordered]@{ '帳票概要' = @(@('帳票ID', 'RPT001', '帳票名', '受注伝票'), @('使用テーブル', 'T_ORDER(R)、T_LOG(C)', '備考', 'なし'), @('出力', 'PDF', '', '')) })
    New-SheetsBook (Join-Path $dir 'IF定義書.xlsx') ([ordered]@{
            '受注受信' = @(@('IF ID', 'IF001', 'IF名', '受注データ'), @('連携区分', '受信'), @(), @('項目名', '桁数', '登録先'), @('受注番号', '12', 'T_ORDER.ORDER_NO'))
            '実績送信' = @(@('IF ID', 'IF002', 'IF名', '実績データ'), @('連携区分', '送信'), @(), @('項目名', '桁数', '設定元'), @('受注番号', '12', 'T_ORDER.ORDER_NO')) })
    $cases = @(& $IntegrationDraft $dir -OutXlsx (Join-Path (New-TestDir) 'IT.xlsx') 6>$null)
    Assert-Equal @('受注データ（IF001） → 受注伝票（RPT001）: T_ORDER', '受注データ（IF001） → 実績データ（IF002）: T_ORDER') @($cases | Where-Object { $_.Viewpoint -eq 'データのつながり' } | ForEach-Object { $_.Content } | Sort-Object)
    Assert-Equal 1 @($cases | Where-Object { $_.Content -eq '受注データ（IF001）: 受信したデータを取り込む' }).Count
    Assert-Equal 1 @($cases | Where-Object { $_.Content -eq '実績データ（IF002）: 対象のデータを送信する' }).Count
}

Test-Case 'New-IntegrationTestDraft: 設計書が無いときと、拡張子の誤りを知らせる・Get-Help でヘルプが表示される' {
    $dir = New-TestDir
    New-SheetsBook (Join-Path $dir 'メモ.xlsx') ([ordered]@{ 'メモ' = @(, @('a', 'b')) })
    Assert-Throws { & $IntegrationDraft $dir -OutXlsx (Join-Path $dir 'x.xlsx') 6>$null } 'が見つかりません'
    Assert-Throws { & $IntegrationDraft $dir -OutXlsx (Join-Path $dir 'x.csv') 6>$null } '拡張子は .xlsx'
    $help = Get-Help $IntegrationDraft -Full
    Assert-Match $help.Synopsis '結合テスト仕様書の下書き'
    Assert-Equal @('DesignPath', 'Force', 'NoExcel', 'NoRecurse', 'OutXlsx', 'Target') @($help.parameters.parameter | ForEach-Object { $_.name } | Sort-Object)
}
