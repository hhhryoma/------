# Excel 業務ツール

Excel の設計書・成果物を、**まとめて調べる・直す・比べる・集計する**ためのツール集です。

- **PowerShell を知らなくても使えます**。やりたいことを選んで「実行」を押す画面（Start-ExcelTools）があります
- **多くは Excel が無くても動きます**。ファイルを直接読むので、Excel を開いて閉じる待ち時間もありません
- **ファイルを書き換える前に確かめられます**。置換や版を上げる処理は、「試しに実行」で書き換える箇所を先に見られます

[ツールの画面](#ツールの画面start-exceltools) ・ [よく使うもの](#よく使うもの) ・ [ツールの一覧](#ツールの一覧) ・ [ほかの使い方](#ほかの使い方送る配る) ・ [PowerShell から使う](#powershell-から使う) ・ [困ったとき](#困ったとき) ・ [工程別ガイド](docs/工程別ガイド.md)

## ツールの画面（Start-ExcelTools）

まずはこの画面から使ってください。左でやりたいことを選び、ファイルを入れて「実行」を押すと、結果が開きます。

![ツールの画面。左の一覧で選び、入力欄に入れて、実行を押すと、記録と結果が出る](tools/gui/screens/start-exceltools.png)

### 開き方

| 開き方 | すること |
| --- | --- |
| **ダブルクリック** | `tools` フォルダの `Start-ExcelTools.cmd` をダブルクリックする |
| **スタートメニュー** | 「Excel ツール」を選ぶ（[Install-ExcelTools](tools/README.md#install-exceltoolsps1) で入れた PC） |
| **右クリックの「送る」** | ファイルやフォルダを右クリック →「送る」→「Excel ツールの画面で開く」。選んだファイルが入った状態で開く（[登録のしかた](#ほかの使い方送る配る)） |

`tools` フォルダは**まるごと**置いてください。`Start-ExcelTools.cmd` だけを別の場所に写すと動きません。デスクトップに置きたいときは、ショートカットを作ってください。

### 使い方

番号は、上の図の番号です。

1. **やりたいことを選ぶ**（①）: 左の一覧から選びます。いちばん上の欄に「差分」「提出」などと入れると、絞り込めます
2. **ファイルやフォルダを入れる**（②）: エクスプローラーからドラッグ＆ドロップするか、「ファイル…」「フォルダ…」で選びます。`*` の付いた欄は必ず入れます
3. **「実行」を押す**（③）: 進み具合と見つかったものが、下の記録の欄に出ます（④）
4. **結果を見る**（⑤）: 終わると結果が開きます。「結果を開く」で、もう一度開けます

どうなるか分からないときは、先に「イメージ図」を押してください（⑥）。実行する前と後を並べた図が出ます。

### 試してみる: 文字を探す

ファイルは変わらないので、最初に試すのに向いています。

1. 左の一覧で「文字を探す（検索）」を選ぶ
2. 「探す文字」に `顧客コード` などと入れ、「探すファイル・フォルダ」に設計書のフォルダをドラッグ＆ドロップする
3. 「実行」を押す

見つかった場所の一覧が Excel で開きます。「場所」の列をクリックすると、そのファイルのそのセルが開きます。

### 試してみる: 文字をまとめて置き換える

ファイルを書き換える処理は、**「試しに実行」で確かめてから、本番**の順に進めます。

![置換の画面。試しに実行にチェックを入れて実行すると、置き換える箇所の一覧が出る](tools/gui/screens/start-exceltools-try.png)

1. 「文字を置き換える（置換）」を選び、置き換える文字・置き換えた後の文字・対象のフォルダを入れる
2. 「試しに実行（ファイルを書き換えない）」にチェックが入っていることを確かめて（①）、「実行」を押す（②）
3. 「置換予定」の一覧で、置き換わる箇所を確かめる（③）。この時点では、ファイルは変わっていません
4. よければ「試しに実行」のチェックを外して、もう一度「実行」を押す。確認が出るので「はい」を選ぶ

元のファイルを残したいときは、「書き換える前のファイルの保存先」にフォルダを入れておきます。

### ボタンと欄

| 名前 | できること |
| --- | --- |
| やりたいことを探す | 言葉で一覧を絞り込む。名前だけでなく、説明の言葉でも見つかる（例: 納品・WBS・個人情報） |
| 最近使ったもの | 実行したものが 5 つまで、一覧の先頭に出る |
| 詳細な設定も表示する | ふだん使わない欄も出す（除くファイル・読まないシートなど。処理によって違う） |
| 試しに実行 | ファイルを書き換えずに、書き換える箇所だけを出す。置換・表示を整える・版を上げる・雛形から作る・シートを足す、で出る |
| 終わったら結果を開く | チェックを外すと、結果を開かずに終わる |
| イメージ図 | 実行する前と後を並べた図を見る |
| ツールの説明 | すべての欄の説明と、使い方の例を見る |
| コマンドをコピー | 同じことをする PowerShell のコマンドを写す（[PowerShell から使う](#powershell-から使う)とき、ほかの人に伝えるときに） |
| 中止 | 実行を途中で止める |

### 知っておくと便利なこと

- **結果の保存先は、`*` が付いていなければ空欄でかまいません**。「ドキュメント\Excel ツールの結果」に、日時の付いた名前で保存します。もう一度実行しても、前の結果は消えません
- **入れた内容は、次に開いたときも残っています**（結果の保存先と日付を除く）。毎週同じフォルダを調べるときは、開いて「実行」を押すだけです
- **ファイルは画面のどこに落としてもかまいません**。空いている欄に入ります。差分では、2 つ一緒に落とすと、版数（無ければ更新日時）で旧と新に分けて入れます
- **コピーしたファイルは Ctrl+V でも入れられます**。入れたファイルを外すときは、選んで Delete を押します
- **AI のレビューと定性分析**は、「実行」を押すと PowerShell の画面が開きます。開いた画面の案内に沿って進めてください

画面のくわしい説明は [Start-ExcelTools.ps1](tools/README.md#start-exceltoolsps1画面) にあります。

## よく使うもの

「画面で選ぶもの」は、画面の左の一覧に出る名前です。クリックすると、くわしい説明に移れます。

| こんなとき | 画面で選ぶもの | 入れるもの | できるもの |
| --- | --- | --- | --- |
| たくさんの Excel から、文字を探したい | [文字を探す（検索）](tools/README.md#search-excelps1) | 探す文字、フォルダ | 見つかった場所の一覧。クリックでそのセルが開く |
| システム名などを、まとめて書き換えたい | [文字を置き換える（置換）](tools/README.md#replace-excelps1) | 前と後の文字、フォルダ | 書き換えたファイルと、置き換えた箇所の一覧 |
| 前の版から、どこが変わったか知りたい | [2 つを比べる（差分）](#変わったところに色を付けて見る) | 旧と新のファイル（フォルダも可） | 変わったところに色の付いた画面と、差分の一覧 |
| ばらばらのファイルを、1 つにまとめて渡したい | [1 つの Excel にまとめる](#複数の-excel-を-1-つのブックにまとめる) | ファイル、フォルダ | 目次の付いた 1 つのブック |
| 担当者ごとの課題一覧を、まとめて集計したい | [同じ形の一覧を 1 つの表につなげる](#分かれた一覧を-1-つの表につなげる) | ファイル、フォルダ | 元のファイル・シート・行が分かる 1 つの表 |
| 「ユーザ」と「ユーザー」などの揺れを直したい | [表記ゆれを見つける](tools/README.md#test-exceltermsps1) | フォルダ | 揺れの一覧と置換リスト。置換リストは、置換の画面でそのまま使える |
| 設計書どうしの食い違いを見つけたい | [設計書の整合性チェック](tools/README.md#test-designconsistencyps1) | 設計書のフォルダ | 定義の無いテーブル・画面や、桁数の違いなどの一覧 |
| 提出の前に、体裁や消し忘れを確かめたい | [提出前チェック](tools/README.md#test-exceldeliverableps1) | 提出するフォルダ | 直すところの一覧。機械で直せるものは直すこともできる |
| 設計書を AI にレビューさせたい | [AI（Copilot）にレビューさせる](tools/README.md#invoke-designreviewps1) | 設計書、保存先のフォルダ | 観点ごとの指摘一覧 |

どの工程でどのツールを使うかは、[工程別ガイド](docs/工程別ガイド.md) にまとめています。

### 複数の Excel を 1 つのブックにまとめる

シートを書式・図形ごと集め、先頭に「目次」を付けます。どのシートが、どのファイルのどのシートだったかが残ります（[Merge-Excel.ps1](tools/README.md#merge-excelps1)）。

![3 つのブックの 5 シートが、目次の付いた 1 つのブックになる](tools/gui/images/merge-excel.png)

### 分かれた一覧を 1 つの表につなげる

担当者ごと・月ごとに分かれた一覧の行を、フィルターや集計のできる 1 つの表にします。列の順番が違っても、見出しでそろえます（[Join-ExcelTable.ps1](tools/README.md#join-exceltableps1)）。

![2 人の課題一覧の行が、元ファイル・元シート・元の行の列が付いた 1 つの表になる](tools/gui/images/join-exceltable.png)

### 変わったところに色を付けて見る

2 つの版を比べ、変わったセル・増えた行をブラウザーの画面で見せます。確認したかどうかと指摘も、その場で書けます（[Compare-Excel.ps1](tools/README.md#compare-excelps1)）。

![差分の画面。変わったセルは黄色、増えた行は緑になる](tools/gui/images/compare-excel.png)

## ツールの一覧

「画面の名前」は、画面の左の一覧に出る名前です。「送る」は、右クリックの「送る」に出る名前（「Excel ○○」の○○）です。スクリプトの名前から、くわしい説明に移れます。

担当者向け・管理者向けは目安です。どのツールも、誰が使ってもかまいません。

### 画面と導入

| スクリプト | できること |
| --- | --- |
| [Start-ExcelTools.ps1](tools/README.md#start-exceltoolsps1画面) | **ツールの画面を開く**。下の一覧のツールは、すべてこの画面から使える（`Start-ExcelTools.cmd` のダブルクリックと同じ。[使い方](#ツールの画面start-exceltools)） |
| [Install-ExcelTools.ps1](tools/README.md#install-exceltoolsps1) | 共有フォルダに置いたツールを担当者の PC に入れ、「送る」とスタートメニューに登録する。自動で新しい版にする |
| [Install-SendTo.ps1](tools/README.md#install-sendtops1) | 右クリックの「送る」に登録する（自分の PC だけで使うとき） |

### 担当者向け

設計書・テスト仕様書を作る人、直す人、レビューする人が、毎日の作業で使います。

#### 設計書を作る・直す

| 画面の名前 | できること | 「送る」 | スクリプト |
| --- | --- | --- | --- |
| 文字を探す（検索） | フォルダの中の Excel（Word も）をまとめて探す。図形・グラフ・コメントの文字も。結果から該当セルを開ける | 検索 | [Search-Excel.ps1](tools/README.md#search-excelps1) |
| 文字を置き換える（置換） | 確かめてから、まとめて置き換える。図形・グラフの文字も。置換リスト（CSV）で何組でも | － | [Replace-Excel.ps1](tools/README.md#replace-excelps1) |
| 表記ゆれを見つける | ユーザ／ユーザー、ＩＤ／ID などを見つけ、置換リストを作る。Word も調べられる | 表記ゆれ | [Test-ExcelTerms.ps1](tools/README.md#test-exceltermsps1) |
| 用語集の下書きを作る | 設計書から、カタカナ語・略語・よく出る用語を集める | － | [New-GlossaryDraft.ps1](tools/README.md#new-glossarydraftps1) |
| 設計書の整合性チェック | 設計書どうしの食い違い（定義の無いテーブル・メッセージ・画面、桁数の違いなど）を見つける。CRUD 図も作る | 設計書の整合性チェック | [Test-DesignConsistency.ps1](tools/README.md#test-designconsistencyps1) |
| 画面の丸数字を確かめる | スクリーンショットの丸数字と、画面項目定義の No のずれを見つける | － | [Test-ScreenNumbers.ps1](tools/README.md#test-screennumbersps1) |
| 古いスクリーンショットを見つける | 貼った画面が、元のワイヤーフレームより古くなっていないかを確かめる | － | [Test-Screenshots.ps1](tools/README.md#test-screenshotsps1) |
| 雛形から設計書を作る<br>雛形のシートからシートを足す<br>版を上げる | 一覧の値を雛形に差し込んで、設計書をまとめて作る。版数・更新日・改訂履歴もまとめて上げる | － | [New-DesignDocument.ps1](tools/README.md#new-designdocumentps1) |
| テーブル定義書から DDL を作る | CREATE TABLE などを作る（Oracle・PostgreSQL・SQL Server・MySQL）。DB との食い違いも確かめる | － | [Export-TableDdl.ps1](tools/README.md#export-tableddlps1) |
| 画面遷移図・ER 図を作る | 設計書の遷移先・外部キーから図を作る（Mermaid と Excel の図形） | － | [Export-DesignDiagram.ps1](tools/README.md#export-designdiagramps1) |

#### 変わったところを見る

| 画面の名前 | できること | 「送る」 | スクリプト |
| --- | --- | --- | --- |
| 2 つを比べる（差分）<br>版を続けて比べる | 変わったセルに色を付けて見せる。行・列の挿入や移動も見分ける。フォルダどうしも比べられる | 差分（2 つ選ぶ） | [Compare-Excel.ps1](tools/README.md#compare-excelps1) |
| SharePoint の版と比べる | バージョン履歴の版を取り出して、差分の画面を開く | SharePoint の版と比べる | [Compare-SharePointVersion.ps1](tools/README.md#compare-sharepointversionps1) |
| Markdown（文字）にする | Excel と Word を文字にする（表は Markdown の表に）。AI に渡すとき、`git diff` で変更を見るときに | － | [Export-ExcelToMarkdown.ps1](tools/README.md#export-exceltomarkdownps1) |

#### レビュー・提出

| 画面の名前 | できること | 「送る」 | スクリプト |
| --- | --- | --- | --- |
| 提出前チェック | 体裁の乱れ・消し忘れ・個人名などの情報漏れ・印刷のはみ出しを見つける。Word も調べられる | 提出前チェック | [Test-ExcelDeliverable.ps1](tools/README.md#test-exceldeliverableps1) |
| 表示を整える（A1・倍率 100%） | 開いたときに、先頭シートの A1 が表示される状態にそろえる | 表示を整える | [Reset-ExcelView.ps1](tools/README.md#reset-excelviewps1) |
| AI（Copilot）にレビューさせる | 観点表に沿って設計書をレビューさせ、指摘一覧にまとめる | － | [Invoke-DesignReview.ps1](tools/README.md#invoke-designreviewps1) |
| 1 つの Excel にまとめる | シートを書式・図形ごと 1 つのブックに集め、元のファイルが分かる目次を付ける | 1 つにまとめる | [Merge-Excel.ps1](tools/README.md#merge-excelps1) |
| 同じ形の一覧を 1 つの表につなげる | 分かれた課題一覧などの行を、元のファイル・シート・行の列を付けて 1 つの表にする | 一覧を 1 つの表につなげる | [Join-ExcelTable.ps1](tools/README.md#join-exceltableps1) |
| PDF にする | フォルダの中の Excel をまとめて PDF にする。ページ数も数える | PDF にする | [Export-ExcelToPdf.ps1](tools/README.md#export-exceltopdfps1) |
| 成果物一覧を作る | 表紙と改訂履歴から一覧を作り、古い版・版数の食い違い・未提出を見つける | － | [New-DocumentRegister.ps1](tools/README.md#new-documentregisterps1) |

#### テスト

| 画面の名前 | できること | 「送る」 | スクリプト |
| --- | --- | --- | --- |
| テスト仕様書の下書きを作る | 画面設計書の必須・桁数・入力チェック・イベントから、単体テストのケースを作る | テスト仕様書の下書き | [New-TestSpecDraft.ps1](tools/README.md#new-testspecdraftps1) |
| テスト仕様書を確かめる | 期待結果の空欄・あいまいさ、異常系や境界値のケースの不足を見つける | － | [Test-TestSpec.ps1](tools/README.md#test-testspecps1) |
| テストのエビデンスを確かめる | 画面のハードコピーなどの抜け・使い回し、結果の書き忘れを見つける | － | [Test-TestEvidence.ps1](tools/README.md#test-testevidenceps1) |
| テストデータを作る | テーブル定義書から CSV と INSERT 文を作る（桁数の最大・最小・NULL の行も） | － | [New-TestData.ps1](tools/README.md#new-testdataps1) |
| 要件・設計・テストのつながりを見る | 要件 → 設計書 → テストをたどり、テストの無い要件・画面・メッセージなどを見つける | － | [Test-Traceability.ps1](tools/README.md#test-traceabilityps1) |
| 設計書とソースの ID を突き合わせる | 設計書とソースコードの、片方にしか無い ID を見つける | － | [Test-CodeTrace.ps1](tools/README.md#test-codetraceps1) |
| 再テストするケースを選ぶ | 設計書の旧版と新版の差分から、影響のあるテストケースを選ぶ | － | [Select-RegressionTests.ps1](tools/README.md#select-regressiontestsps1) |
| 障害の横展開の候補を探す | 障害の箇所と同じ作りの箇所を、設計書から集める | － | [Find-SimilarDefects.ps1](tools/README.md#find-similardefectsps1) |

### 管理者向け

PL・PM・品質管理の担当が、見積もり・進捗・品質を数字で見るときに使います。

#### 見積もり・進捗

| 画面の名前 | できること | 「送る」 | スクリプト |
| --- | --- | --- | --- |
| 規模を見積もる | 設計書の画面・テーブル・IF などを数え、工数の目安と FP を出す | 規模の見積もり | [Measure-DesignSize.ps1](tools/README.md#measure-designsizeps1) |
| 見積書を検算する | 合計の範囲漏れ・手入力の合計・周りと違う数式を見つける | 見積書の検算 | [Test-ExcelEstimate.ps1](tools/README.md#test-excelestimateps1) |
| WBS の下書きを作る | 見積もりの工数を、工程・担当者・予定日に割り振る | － | [New-WbsDraft.ps1](tools/README.md#new-wbsdraftps1) |
| 進捗を見る（遅延・EVM）<br>ガントチャートの進捗管理票を作る | WBS から、遅れているタスクと SPI を出す。ガントチャート付きの進捗管理票も作る | － | [Measure-Progress.ps1](tools/README.md#measure-progressps1) |
| 工数の実績を集計する | 日報などの工数を WBS の予定と比べ、予定超過のタスクと CPI を出す | － | [Measure-Effort.ps1](tools/README.md#measure-effortps1) |
| 議事録から宿題を抜き出す | 担当・期限付きの宿題と、決定事項を一覧にする | 議事録の宿題 | [Export-ActionItems.ps1](tools/README.md#export-actionitemsps1) |
| 週次報告を作る | 今週の完了・遅れ・来週の予定と、指摘・障害・課題の状況をまとめる。メールに貼る文章も作る | 週次報告 | [New-WeeklyReport.ps1](tools/README.md#new-weeklyreportps1) |

#### 品質の集計・分析

| 画面の名前 | できること | 「送る」 | スクリプト |
| --- | --- | --- | --- |
| レビューの指摘を集計する | 設計書ごとの指摘件数・指摘密度・未完了・期限切れを出す | － | [Measure-ReviewQuality.ps1](tools/README.md#measure-reviewqualityps1) |
| テストの品質を見る（密度・収束） | 機能ごとのテスト密度・バグ密度と、バグの収束を見る | － | [Measure-TestQuality.ps1](tools/README.md#measure-testqualityps1) |
| 工程ごとの摘出を見る | バグが入った工程と見つけた工程を突き合わせ、摘出率と流出を出す | － | [Measure-DefectRemoval.ps1](tools/README.md#measure-defectremovalps1) |
| レビューの効き目を見る | レビューで見逃した設計書を、あとで見つかったバグから探す | － | [Measure-ReviewEffectiveness.ps1](tools/README.md#measure-revieweffectivenessps1) |
| AI と人の指摘を突き合わせる | 一致・AI だけ・人だけに分け、観点表への反映案を出す | － | [Compare-ReviewFindings.ps1](tools/README.md#compare-reviewfindingsps1) |
| ソースコードの規模を数える | ステップ数（KLOC）を機能ごとに数える。前の版からの増減も | － | [Measure-CodeSize.ps1](tools/README.md#measure-codesizeps1) |

#### 品質会議・基準値

| 画面の名前 | できること | 「送る」 | スクリプト |
| --- | --- | --- | --- |
| 品質評価を作る | 各ツールをまとめて動かし、工程完了判定に使うブック（指標と ○△× の判定）を作る | 品質評価 | [New-QualityReport.ps1](tools/README.md#new-qualityreportps1) |
| 品質評価の定性分析を書く（Copilot） | × と △ の指標について、原因と対策の下書きを書かせる | 品質評価の定性分析 | [Invoke-QualityAnalysis.ps1](tools/README.md#invoke-qualityanalysisps1) |
| 品質の基準値を作る | 過去のプロジェクトの実績から、下限・上限を計算する | － | [New-QualityLimits.ps1](tools/README.md#new-qualitylimitsps1) |

## ほかの使い方（送る・配る）

| 使い方 | すること |
| --- | --- |
| **右クリックの「送る」から** | `.\tools\Install-SendTo.ps1` を 1 回実行する。そのあとは、ファイルやフォルダを右クリック →「送る」→「Excel 提出前チェック」などを選ぶと、画面を開かずに実行できる（[くわしく](tools/README.md#install-sendtops1)） |
| **チームに配る**（管理者） | `tools` フォルダを共有フォルダに置き、担当者に、その中の `Install-ExcelTools.cmd` をダブルクリックしてもらう。スタートメニューの「Excel ツール」と「送る」が使えるようになり、共有フォルダを更新すると担当者の PC も自動で新しくなる（[くわしく](tools/README.md#install-exceltoolsps1)） |

## PowerShell から使う

```powershell
.\tools\Search-Excel.ps1 'TODO' D:\Docs
.\tools\Test-ExcelDeliverable.ps1 D:\提出物 -OutXlsx D:\提出前チェック.xlsx
.\tools\Merge-Excel.ps1 D:\設計書 D:\まとめ.xlsx
```

- すべてのパラメーターと例は [tools/README.md](tools/README.md) と、`Get-Help .\tools\Search-Excel.ps1 -Full` で見られます
- 画面の「コマンドをコピー」を押すと、画面で入れた内容と同じことをするコマンドが手に入ります
- 実行ポリシーで止まるときは、[困ったとき](#困ったとき) を見てください

## 動作環境

- Windows PowerShell 5.1 以降（PowerShell 7 でも動きます）
- 次のときだけ、デスクトップ版の Excel が必要です
  - .xls・.xlsb を読むとき（置換など、.xls・.xlsb を扱えないツールもあります）
  - PDF にするとき（ページ数を数えるだけなら不要）
  - SharePoint の版と比べるとき（Excel が無いか、Excel で開けないときは、ブラウザーでダウンロードします）

## 困ったとき

| こんなとき | 原因と直し方 |
| --- | --- |
| `Start-ExcelTools.cmd` をダブルクリックしても、画面が開かない | `Start-ExcelTools.cmd` だけを別の場所に写していないか、zip を展開せずに中から開いていないかを確かめてください。`tools` フォルダをまるごと置いて、その中の `Start-ExcelTools.cmd` を開きます |
| 「実行」を押しても始まらず、欄が赤くなる | 必ず入れる欄が空か、入れた値が読めません。メッセージに出た欄を直してから、もう一度押してください |
| 置換したのに、ファイルが変わっていない | 「試しに実行」にチェックが入ったままです。チェックを外して、もう一度実行してください |
| PowerShell で実行すると「このシステムではスクリプトの実行が無効になっている」と出る | 実行ポリシーで止まっています。`powershell -ExecutionPolicy Bypass -File .\tools\Search-Excel.ps1 ...` のように実行してください。画面（`Start-ExcelTools.cmd`）・スタートメニュー・「送る」からは、そのまま動きます |
| 「デジタル署名されていません」と出る。ダブルクリックするとセキュリティの警告が出る | インターネットからダウンロードした zip を展開したファイルには、「ブロック」の印が付きます。展開する前に zip のプロパティで「許可する」にチェックを入れるか、展開したあとに PowerShell で `Get-ChildItem D:\tools -Recurse \| Unblock-File` を実行してください。Install-ExcelTools で入れたツールは、ブロックを外してあります |
| 結果を保存できない（「同名のファイルを Excel で開いていませんか」） | 前に作った結果のファイルを Excel で開いたままです。閉じてから実行し直すか、保存先の名前を変えてください |
| 置換・表示を整える・提出前チェックの `-Fix` で、「失敗」になるファイルがある | Excel で開いているファイルと、読み取り専用のファイルは書き換えません。閉じて（読み取り専用を外して）から実行し直してください |
| .xls・.xlsb のファイルが調べられない | .xls・.xlsb は Excel を使って読みます。Excel の入った PC で実行するか、.xlsx で保存し直してください |
| 指摘管理表・テスト仕様書・障害管理表の項目が読まれない（件数が 0、指標が出ない） | 見出しの文字で表を探して読むので、自社のひな形の見出しが候補に無いと読めません。画面に出る「読み取り」の行や、結果の「読み取り結果」のシートで確かめ、見出しの候補の CSV（`-Headers`）に自社の見出しを足してください（[読み取り結果の確認](tools/README.md#読み取り結果の確認)）。WBS・工数実績も、見出しの CSV で足せます |
| 自分で作った CSV（用語集・見出しの候補・設定など）が読めない、文字化けする | UTF-8（BOM の有無は問わない）と、Excel で保存した Shift_JIS の CSV を読めます。メモ帳で保存するときは UTF-8 を選んでください。ツールが書く CSV は BOM 付きの UTF-8 なので、Excel でそのまま開けます |
| 結果のファイルがどこにあるか分からない | 画面と「送る」の既定の保存先は「ドキュメント\Excel ツールの結果」です（品質評価・週次報告は、設定ファイルの出力先） |
| 新しい版にしたい | Install-ExcelTools で入れた PC は、配布元（共有フォルダ）が更新されていれば、「送る」や画面で使ったあとに自動で新しい版になります（確かめるのは 12 時間に 1 回まで。画面は次に開いたときから）。すぐに新しくするときは `Install-ExcelTools.ps1 -Update` を実行してください（[Install-ExcelTools.ps1](tools/README.md#install-exceltoolsps1)） |

## フォルダ構成

| フォルダ | 内容 |
| --- | --- |
| `tools/` | ツール本体と共通部品（`ExcelTools.psm1`）、設計レビューの観点表と Copilot プロンプト集（`review-checklists/`）、画面の一覧・イメージ図・画面の写真（`gui/`） |
| `tests/` | ツールのテスト（[tests/README.md](tests/README.md)）。GitHub Actions で Windows PowerShell 5.1・PowerShell 7 の両方で実行 |
| `docs/工程別ガイド.md` | 設計・レビュー・提出・見積もり・テスト・改修・品質会議の工程ごとに、使うツールと順番 |
| `docs/WBSと進捗管理の手順.md` | WBS の下書き → ガントチャートの進捗管理票 → 毎日の記入 → 毎週の進捗・完了見込み・週次報告 → 遅れたとき、の流れ |
| `docs/design-sample/` | 設計ツールの検証用の詳細設計サンプル（架空の受注管理システム） |
| `docs/schedule-recovery/` | スケジュール遅延リカバリ計画のテンプレートと記入例 |
| `vba-files/`・`Book1.xlsm` | Excel マクロ（XVBA で管理）。「体裁整える」マクロは `Reset-ExcelView.ps1` で置き換え可能 |
