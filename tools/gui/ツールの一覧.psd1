#     Excel ツールの画面（Start-ExcelTools.ps1）に並べる処理の一覧。
#     画面の入力欄は、各ツールの引数とヘルプから作る。ここには、画面の名前・分類・説明と、最初から見せる入力欄（Main）の順番・名前だけを書く。
#     Main に無い引数は「詳細な設定」に出る。
#
#       Id           処理の名前（設定の保存・-Tool での指定に使う）
#       Label        画面に出す名前（やりたいこと）
#       Group        分類（Groups の Name）
#       Tool         ツールのファイル名
#       Set          引数のセット（ツールに複数あるとき）
#       Summary      説明
#       Main         最初から見せる入力欄（引数の名前。この順に並べる）
#       Labels       入力欄の名前（省略時はヘルプの最初の文）
#       Notes        入力欄の下に出す短い説明（省略時はヘルプ。空の文字なら出さない）。PowerShell を知らない人に向けて、引数の名前や専門の言葉を使わずに書く
#       Details      「詳細な設定」の欄の名前と短い説明（引数の名前 = '名前', '短い説明'）。書き方は Labels・Notes と同じ
#       Kinds        入力欄の種類（省略時は引数の型とヘルプから決める）。Text・File・Folder・Path・SaveFile・SaveFolder・Number・Date・Switch・Choice
#       Required     画面では必ず入れてもらう引数（ツールでは省略できても、既定がカレントフォルダなどで画面に合わないもの）
#       Hide         画面に出さない引数
#       Defaults     入力欄の最初の値
#       Fixed        いつも付ける引数
#       Verbatim     入力のまま渡す文字の引数（探す文字・置き換える文字。前後の空白・引用符を除かず、空白だけの入力も渡す）
#       AllowEmpty   空欄なら空の文字を渡す引数（置き換えた後の文字。空欄なら文字を消す）
#       Output       空欄なら「ドキュメント\Excel ツールの結果\OutputName_日時.拡張子」を入れる引数（結果のファイル）
#       Open         終わったら開く引数（ファイルかフォルダ。先に書いたものから、あるものを開く）。省略時は Output
#       WhatIf       「試しに実行（ファイルを書き換えない）」を出す（最初は選んだ状態）
#       Confirm      実際に書き換える前に出す確認の文。ConfirmWhen があれば、そのスイッチを選んだときだけ
#       ConfirmArguments  確認で「はい」を選んだときに付ける引数（ツールの確認を省くため）
#       Console      PowerShell の画面で実行する（Copilot とのやり取りなど、途中で入力が要るもの）
#       NoticeSheet  $false なら、結果の Excel に「知らせ」のシートを足さない（下書き・管理票・報告など、できた Excel をそのまま資料に使う処理）
#       Image        イメージ図（gui\images の PNG のファイル名）。書くと「イメージ図」のボタンを出し、「ツールの説明」でも見られる
#       Once         次に開いたときに残さない入力（その回の一覧など、残すと別の実行で間違いのもとになる引数）
#       BackupName   書き換える前のファイルを自動で残すフォルダの名前の先頭（省略時は「書き換える前」）
#       LatestBackup いちばん新しい「書き換える前_日時」のフォルダを、最初から入れておく引数（元に戻す処理）
#       LatestResult ほかの処理のいちばん新しい結果の Excel を、最初から入れておく引数（引数の名前 = その処理の Id）
#       NextHint     LatestResult の処理を実行した後に出す、次にすることの案内（{0} はこの処理の名前）
#       Keywords     探すときの言葉
#
#     いくつもの処理にある同じ意味の欄は、Common に 1 回だけ書く（書き方は Details と同じ）。処理の Labels・Notes・Details に書いたものがあれば、そちらを使う

@{
    Groups = @(
        @{ Name = '設計書を作る・直す'; For = '担当者' }
        @{ Name = '変わったところを見る'; For = '担当者' }
        @{ Name = 'レビュー・提出'; For = '担当者' }
        @{ Name = 'テスト'; For = '担当者' }
        @{ Name = '見積もり・進捗'; For = '管理者' }
        @{ Name = '品質の集計・分析'; For = '管理者' }
        @{ Name = '品質会議・基準値'; For = '管理者' }
    )

    Common = @{
        NoRecurse = '中のフォルダは見ない', 'チェックを入れると、入れたフォルダのすぐ下のファイルだけを見ます。'
        NoExcel = 'Excel を使わずに読む', 'ふだんは外したままにします。チェックを入れると、古い形式（.xls・.xlsb）のファイルを読みません。'
        CaseSensitive = '大文字と小文字を区別する', 'ふだんは区別しません。'
        SheetNamePattern = '対象のシートの名前', '入れると、その名前のシートだけを対象にします。名前の一部でもかまいません（正規表現）。例: 画面|帳票'
        SheetNameExclude = '除くシートの名前', '名前の一部でもかまいません。いくつもあるときは | で区切ります（正規表現）。例: 表紙|改訂履歴'
        SkipHiddenSheets = '非表示のシートを除く', 'チェックを入れないと、非表示のシートも対象にします。'
        HistorySheet = '改訂履歴のシートの名前', 'ふだんは空欄のままにします。「改訂履歴」「変更履歴」などではない名前のときに入れます（正規表現）。'
        OutCsv = '結果の保存先（CSV）', '入れると、結果を CSV にも保存します。'
        Extensions = '対象の拡張子', 'ふだんは空欄のままにします。Excel の中でも、決まった種類だけを対象にするときに入れます（例: .xlsx, .xlsm）。'
        ListSheet = '一覧のシートの名前', '空欄なら、一覧の Excel のどのシートからも、見出しのそろった表を読みます。1 つに絞るときに入れます（正規表現）。'
        Author = '作成者・改訂者の名前', '空欄なら、パソコンのユーザー名を入れます。'
        Date = '作成日・改訂日', '日付の左にチェックを入れないと、今日の日付を入れます。'
        KeyColumn = '行を見分ける列の見出し', 'ふだんは空欄のままにします。行を並べ替えたときに、値の重ならない列の見出しを入れます（例: 物理名, 項目ID）。'
        NoRowAlign = '同じ番地のセルどうしで比べる', 'ふだんは外したままにします。チェックを入れると、行や列を足したときに、ずれた分も違いとして出ます。'
        NoColumnAlign = '列のずれを合わせずに比べる', 'ふだんは外したままにします。チェックを入れると、列を足したときに、ずれた列も違いとして出ます。'
        CompareFormat = 'セルの書式も比べる', '太字・文字の色・塗りつぶしなどの違いも出します（取り消し線の違いは、いつも出します）。罫線や、文字の大きさ・種類などは比べません。'
        CheckHistory = '改訂履歴の書き忘れも確かめる', '変えたのに改訂履歴に書いていない箇所を知らせます。'
        Ignore = '結果から除く違い', '選ばなければ、全部出します。「表記」は全角・半角や空白だけの違い、「版情報」は改訂履歴と版数・更新日などの違い、「設定」は入力規則・条件付き書式・ヘッダー・シートの順番・非表示・保護などの違いです。'
        OutHistory = '改訂履歴の下書きの保存先', '入れると、改訂履歴に書く文の下書きを CSV に保存します。'
        OutMarkedDir = '色を付けた新版の保存先', '入れると、新版の写しを作り、変わったセルに色を付けます。元のファイルは変えません。'
        BugList = '障害管理表', '障害管理表がテスト仕様書と同じフォルダにあるときに入れます。テスト仕様書とまちがえて読まないようにします。'
        Phases = '工程の一覧（CSV）', 'ふだんは空欄のままにします。工程の名前が違うときに、ツールの test-quality フォルダの「工程.csv」を写して直したものを入れます。'
        FunctionMap = '機能の名前の対応表（CSV）', '同じ機能の名前が、設計書やテスト仕様書で違うときに入れます。「機能」「別名」「設計書」の列を読みます。'
        Rules = '規模の数え方（CSV）', 'ふだんは空欄のままにします。設計書の書き方が違って数えられないときに、ツールの estimate フォルダの「規模の数え方.csv」を写して直したものを入れます。'
        Coefficients = '工数の係数表（CSV）', '空欄なら、例の係数で計算します。ツールの estimate フォルダの「係数表_サンプル.csv」を写し、自社の実績に直して入れてください。'
        GanttUnit = '日付の列の単位', 'Day は 1 日ごと、Week は 1 週間ごとの列にします。Auto か空欄なら、期間の長さで決めます。'
        Holidays = '休日の CSV', '無くてもかまいません。1 列目に日付を書いた CSV です。内閣府の「国民の祝日」の CSV も、そのまま使えます。'
        HoursPerDay = '1 人日の時間', '空欄なら、8 時間で計算します。'
        AsOf = '集計する日', 'この日の時点で集計します。日付の左にチェックを入れないと、今日です。'
    }

    Tools = @(
        # ---------------------------------------------------------------- 設計書を作る・直す
        @{
            Id = 'Search'; Label = '文字を探す（検索）'; Group = '設計書を作る・直す'; Tool = 'Search-Excel.ps1'
            Summary = 'フォルダの中の Excel と Word から、文字をまとめて探します。結果の一覧で場所をクリックすると、そのセルが開きます。'
            Image = 'search-excel.png'
            Main = @('Pattern', 'Path', 'SimpleMatch', 'IncludeWord', 'OutXlsx')
            Labels = @{ Pattern = '探す文字'; Path = '探すファイル・フォルダ'; SimpleMatch = '入れた文字をそのまま探す'; IncludeWord = 'Word の文書も探す'; OutXlsx = '結果の保存先' }
            Notes = @{ Pattern = '大文字と小文字は区別しません。'; Path = 'フォルダを入れると、中のフォルダも全部探します。いくつでも入れられます。'; SimpleMatch = 'ふだんはチェックを入れたままにします。外すと、正規表現で探します。'; IncludeWord = 'チェックを外すと、Excel だけを探します。'; OutXlsx = '' }
            Required = @('Path'); Hide = @('Open'); Defaults = @{ SimpleMatch = $true; IncludeWord = $true }; Verbatim = @('Pattern')
            Output = @('OutXlsx'); OutputName = '検索'; Keywords = 'grep 検索 探す セル 数式 コメント 図形 グラフ 横断'
            Details = @{
                IgnoreWidth = '全角と半角を区別しない', 'チェックを入れると、「ＡＢＣ」と「ABC」、「ｶﾅ」と「カナ」を同じ文字として探します。'
                Target = '探すところ', '選ばなければ、全部探します。Value はセルの値、Formula は数式、Comment はコメント、Shape は図形やグラフの文字、SheetName はシート名、HeaderFooter はヘッダーとフッター、DefinedName は名前の定義、Validation は入力規則です。'
                FillMerged = '結合したセルを行ごとに出す', 'ふだんは外したままにします。チェックを入れると、縦に結合したセルの値を、結合したどの行にも出します。'
            }
        }
        @{
            Id = 'Replace'; Label = '文字を置き換える（置換）'; Group = '設計書を作る・直す'; Tool = 'Replace-Excel.ps1'
            Summary = '複数の Excel と Word の文字を、まとめて置き換えます。最初は「試しに実行」で、変わる箇所を確かめてください。'
            Image = 'replace-excel.png'
            Main = @('Pattern', 'Replacement', 'Path', 'SimpleMatch', 'PreserveCase', 'IncludeWord', 'IncludeName', 'IncludeFileName', 'Selection', 'ListPath', 'BackupDir', 'OutXlsx')
            Labels = @{ Pattern = '置き換える文字'; Replacement = '置き換えた後の文字'; Path = '対象のファイル・フォルダ'; SimpleMatch = '入れた文字をそのまま置き換える'; PreserveCase = '元の文字の大文字・小文字に合わせる'; IncludeWord = 'Word の文書も置き換える'; IncludeName = 'シートの名前も置き換える'; IncludeFileName = 'ファイルの名前も置き換える'; Selection = '置き換える箇所を選んだ一覧'; ListPath = '置換リスト（CSV）'; BackupDir = '書き換える前のファイルの保存先'; OutXlsx = '置き換えた箇所の一覧の保存先' }
            Notes = @{
                Pattern = '大文字と小文字は区別しません。置換リストを使うときは、空欄にします。'; Replacement = '空欄にすると、文字を消します。'
                Path = 'フォルダを入れると、中のフォルダも全部置き換えます。いくつでも入れられます。'
                SimpleMatch = 'ふだんはチェックを入れたままにします。外すと、正規表現で置き換えます（置き換えた後の文字を \L$0 にすると小文字、\U$0 にすると大文字になります）。'
                PreserveCase = 'チェックを入れると、ORDER を SALES に変えるとき、order は sales に、Order は Sales になります。'
                IncludeWord = 'チェックを外すと、Excel だけを置き換えます。'
                IncludeName = 'チェックを入れると、シートの名前と名前の定義も置き換えて、それを使っている数式やリンクも直します。'
                IncludeFileName = 'チェックを入れると、ファイル名も変えて、中のリンクも直します。Teams やメールに貼ったリンクは切れることがあります。'
                Selection = 'ふだんは空欄です。残したい箇所があるときは、「試しに実行」でできた Excel の「置換する」を × にして保存し、閉じてから入れます。ほかの欄は、試したときのままにします。'
                ListPath = 'いくつもの言葉を一度に置き換えるときに使います。「置換前」「置換後」の列がある CSV です。'
                BackupDir = '空欄なら「ドキュメント\Excel ツールの結果」に自動で残します。間違えたら、「書き換えたファイルを元に戻す」で戻せます。'; OutXlsx = ''
            }
            Required = @('Path'); Hide = @('Force', 'SearchResult'); Once = @('Selection'); Defaults = @{ SimpleMatch = $true; IncludeWord = $true }; Verbatim = @('Pattern', 'Replacement'); AllowEmpty = @('Replacement')
            Output = @('OutXlsx'); OutputName = '置換'
            WhatIf = $true; Confirm = 'ファイルの文字を置き換えます。よろしいですか？'; ConfirmArguments = @{ Force = $true }
            Keywords = '置換 一括 選ぶ 除外 一部だけ 残す シート名 ファイル名 リネーム 名前の定義 Word ワード docx 小文字 大文字 グラフ 図形 SmartArt コメント ヘッダー フッター 正規表現'
            Details = @{
                Target = '置き換えるところ', '選ばなければ、数式のほかを全部置き換えます。Value はセルの文字、Formula は数式、Comment はコメント、Shape は図形やグラフの文字、HeaderFooter はヘッダーとフッター、Validation は入力規則です。Word では、Value が本文と表、Shape がテキストボックスです。'
            }
        }
        @{
            Id = 'ReplaceFound'; Label = '検索の結果から置き換える'; Group = '設計書を作る・直す'; Tool = 'Replace-Excel.ps1'
            Summary = '検索の結果の Excel に、変えた後の文を書いておくと、そのとおりに書き換えます。場所ごとに違う文にできます。最初は「試しに実行」で確かめてください。'
            Image = 'replace-excel-found.png'
            Main = @('SearchResult', 'BackupDir', 'OutXlsx')
            Labels = @{ SearchResult = '「置換後」に書いた検索の結果'; BackupDir = '書き換える前のファイルの保存先'; OutXlsx = '置き換えた箇所の一覧の保存先' }
            Notes = @{
                SearchResult = '先に「文字を探す（検索）」を実行し、できた Excel の「置換後」に、変えたい行だけ、変えた後の文の全体を書きます。保存して閉じてください。最後の検索の結果が、最初から入っています。'
                BackupDir = '空欄なら「ドキュメント\Excel ツールの結果」に自動で残します。間違えたら、「書き換えたファイルを元に戻す」で戻せます。'; OutXlsx = ''
            }
            Required = @('SearchResult'); Once = @('SearchResult'); LatestResult = @{ SearchResult = 'Search' }
            NextHint = '見つかった文を書き換えるときは、この結果の「置換後」に書いて保存し、「{0}」を選んでください。'
            Hide = @('Force', 'Pattern', 'Replacement', 'ListPath', 'Path', 'SimpleMatch', 'CaseSensitive', 'PreserveCase', 'Target', 'IncludeWord', 'IncludeName', 'IncludeFileName', 'NoRecurse', 'SkipHiddenSheets', 'SheetNamePattern', 'SheetNameExclude', 'Selection')
            Output = @('OutXlsx'); OutputName = '置換'
            WhatIf = $true; Confirm = '検索の結果に書いたとおりに、ファイルを書き換えます。よろしいですか？'; ConfirmArguments = @{ Force = $true }
            Keywords = '置換 書き換え 直す 一覧 リスト 場所ごと 1 つずつ 別々 個別 選んで 一部だけ 検索結果'
        }
        @{
            Id = 'DupFind'; Label = '重複した ID を見つける'; Group = '設計書を作る・直す'; Tool = 'Update-DuplicateId.ps1'; Set = 'Find'
            Summary = '同じ ID を 2 回付けた行と、一覧に無い ID（E0xx など）を見つけ、使っている所と直す案を Excel に出します。ここでは、設計書は変わりません。'
            Image = 'update-duplicateid.png'
            Main = @('Path', 'DesignPath', 'Header', 'OutXlsx')
            Labels = @{ Path = 'ID の一覧'; DesignPath = 'この ID を使っている設計書'; Header = 'ID の列の見出し'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'メッセージ一覧・画面一覧など、ID を付けた一覧のファイルを入れます。'
                DesignPath = '設計書のフォルダを入れます。Excel と Word の中の、その ID を使っている所と、一覧に無い ID を探します。'
                Header = 'ふだんは空欄のままにします。ID の列がいくつもあるときに、振り直す列の見出しを入れます（例: メッセージID）。'; OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '重複ID'
            Keywords = '重複 ダブり かぶり 採番 番号 振り直し 振り直す 付け直し 連番 仮 未定 xx 一覧に無い 登録漏れ メッセージID 画面ID 項目ID'
        }
        @{
            Id = 'DupApply'; Label = '選んだとおりに ID を振り直す'; Group = '設計書を作る・直す'; Tool = 'Update-DuplicateId.ps1'; Set = 'Apply'
            Summary = '「重複した ID を見つける」の結果で選んだとおりに、ID の一覧と、使っている設計書を書き換えます。最初は「試しに実行」で確かめてください。'
            Image = 'update-duplicateid.png'
            Main = @('Plan', 'UseHint', 'BackupDir', 'OutXlsx')
            Labels = @{ Plan = '選び終えた「重複 ID」の Excel'; UseHint = '空欄の所は、手がかりのとおりにする'; BackupDir = '書き換える前のファイルの保存先'; OutXlsx = '書き換えた箇所の一覧の保存先' }
            Notes = @{
                Plan = '先に「重複した ID を見つける」を実行し、できた Excel の「どの ID のことか」を ▼ から選びます。保存して閉じてください。最後の結果が、最初から入っています。'
                UseHint = '先に、Excel の「手がかり」の列が合っているかを確かめてください。違う所は ▼ から選ぶと、そちらになります。「（一覧に無い ID）」の所は、その文字を消して空欄にした所だけが変わります。'
                BackupDir = '空欄なら「ドキュメント\Excel ツールの結果」に自動で残します。間違えたら、「書き換えたファイルを元に戻す」で戻せます。'; OutXlsx = ''
            }
            Required = @('Plan'); Once = @('Plan', 'UseHint'); LatestResult = @{ Plan = 'DupFind' }
            NextHint = '次は、できた Excel の「使っている所」のシートの黄色の欄を ▼ から選んで保存し、閉じてから「{0}」を選んでください。'
            Hide = @('Force'); Output = @('OutXlsx'); OutputName = 'ID の振り直し'
            WhatIf = $true; Confirm = '選んだとおりに ID を振り直し、ファイルを書き換えます。よろしいですか？'; ConfirmArguments = @{ Force = $true }
            Keywords = '重複 採番 番号 振り直し 付け直し 書き換え 直す メッセージID 画面ID 項目ID'
        }
        @{
            Id = 'Restore'; Label = '書き換えたファイルを元に戻す'; Group = '設計書を作る・直す'; Tool = 'Restore-ExcelBackup.ps1'
            Summary = '間違えて置き換えたときなどに、書き換える前のファイルを元の場所に戻します。変えたファイル名も戻ります。最初は「試しに実行」で、戻るファイルを確かめてください。'
            Image = 'restore-excelbackup.png'
            Main = @('Path', 'File', 'IncludeChanged', 'BackupDir')
            Labels = @{ Path = '書き換える前のファイルのあるフォルダ'; File = '戻すファイルの名前'; IncludeChanged = 'あとから直したファイルも戻す'; BackupDir = '元に戻す前のファイルの保存先' }
            Notes = @{
                Path = '最後に書き換えたときのフォルダが、最初から入っています。その前に戻すときは「ドキュメント\Excel ツールの結果」の「書き換える前_日時」を選びます。'
                File = '空欄なら、全部戻します。一部だけ戻すときに、「画面設計書.xlsx, *一覧*」のように入れます。'
                IncludeChanged = 'ふだんは外したままにします。書き換えたあとに直したファイルは戻さずに知らせます。チェックを入れると、直した内容も消えます。'
                BackupDir = '空欄なら「ドキュメント\Excel ツールの結果」に自動で残します。'
            }
            Kinds = @{ Path = 'Folder'; File = 'Text' }; Hide = @('Force'); BackupName = '元に戻す前'; LatestBackup = 'Path'
            WhatIf = $true; Confirm = 'ファイルを、書き換える前の中身に戻します。よろしいですか？'; ConfirmArguments = @{ Force = $true }
            Keywords = '元に戻す 取り消し 取り消す やり直す 復元 間違えた 失敗 バックアップ 控え 置換 アンドゥ Undo'
        }
        @{
            Id = 'ConvertOld'; Label = '古い形式（.xls・.doc）を新しい形式にする'; Group = '設計書を作る・直す'; Tool = 'Convert-OldFormat.ps1'
            Summary = '.xls・.xlsb・.doc から、.xlsx・.docx のファイルをまとめて作ります。元のファイルは変えません。Excel と Word が必要です。'
            Image = 'convert-oldformat.png'
            Main = @('Path', 'OutDir', 'OutXlsx')
            Labels = @{ Path = '古い形式のファイル・フォルダ'; OutDir = '新しいファイルの保存先'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部探します。いくつでも入れられます。'
                OutDir = '空欄なら、元のファイルと同じ場所に保存します。同じ名前の新しいファイルが先にあれば、上書きせずに残します。'
                OutXlsx = ''
            }
            Output = @('OutXlsx'); OutputName = '新しい形式にした結果'; Open = @('OutDir', 'Path')
            Keywords = 'xls xlsb doc xlsx docx 変換 旧形式 互換モード 保存し直す 一括 まとめて 97-2003 読めない 扱えない'
        }
        @{
            Id = 'Terms'; Label = '表記ゆれを見つける'; Group = '設計書を作る・直す'; Tool = 'Test-ExcelTerms.ps1'; Set = 'Find'
            Summary = '「ユーザ」と「ユーザー」、「申込」と「申し込み」のような表記ゆれを見つけます。ここでは、設計書は変わりません。'
            Image = 'test-excelterms.png'
            Main = @('Path', 'Glossary', 'IncludeWord', 'OutXlsx')
            Labels = @{ Path = '調べるファイル・フォルダ'; Glossary = '用語集（CSV）'; IncludeWord = 'Word の文書も調べる'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部調べます。いくつでも入れられます。'; Glossary = '無くてもかまいません。「ログイン」と「サインイン」のような言い換えも調べるときに、「正しい表記」「揺れ」の列がある CSV を入れます。'
                IncludeWord = 'チェックを外すと、Excel だけを調べます。'; OutXlsx = ''
            }
            Required = @('Path'); Defaults = @{ IncludeWord = $true }
            Output = @('OutXlsx'); OutputName = '表記ゆれ'; Keywords = '用語 表記 用語集 CSV 自動 検出 送り仮名 ひらがな カタカナ 大文字 小文字 全角 半角 長音'
            Details = @{
                NoAuto = '用語集だけで確かめる', 'チェックを入れると、「ー」の有無・全角と半角・送り仮名などの違いを自動では探しません。'
                Target = '確かめるところ', '選ばなければ、シート名のほかを全部確かめます。Value はセルの値、Comment はコメント、Shape は図形の文字、SheetName はシート名です。'
                OutCsv = '置換リストの保存先（CSV）', 'ふだんは空欄のままにします。入れると、「文字を置き換える」の「置換リスト」に使える CSV を作ります。'
            }
        }
        @{
            Id = 'TermsApply'; Label = '選んだとおりに表記をそろえる'; Group = '設計書を作る・直す'; Tool = 'Test-ExcelTerms.ps1'; Set = 'Apply'
            Summary = '「表記ゆれを見つける」の結果で選んだとおりに、設計書の表記をまとめて直します。最初は「試しに実行」で確かめてください。'
            Image = 'test-excelterms.png'
            Main = @('Plan', 'BackupDir', 'OutXlsx')
            Labels = @{ Plan = '選び終えた「表記ゆれ」の Excel'; BackupDir = '書き換える前のファイルの保存先'; OutXlsx = '書き換えた箇所の一覧の保存先' }
            Notes = @{
                Plan = '「表記ゆれを見つける」でできた Excel の「直す」を、○（直す）か × にします。「そろえる表記」も書き換えられます。保存して閉じてください。最後の結果が最初から入っています。'
                BackupDir = '空欄なら「ドキュメント\Excel ツールの結果」に自動で残します。間違えたら、「書き換えたファイルを元に戻す」で戻せます。'; OutXlsx = ''
            }
            Required = @('Plan'); Once = @('Plan'); LatestResult = @{ Plan = 'Terms' }
            NextHint = 'まとめて直すときは、できた Excel の「直す」を、直す語は ○、変えない語は × にして保存し、閉じてから「{0}」を選んでください。'
            Hide = @('Force'); Output = @('OutXlsx'); OutputName = '表記の統一'
            WhatIf = $true; Confirm = '選んだとおりに表記をそろえ、ファイルを書き換えます。よろしいですか？'; ConfirmArguments = @{ Force = $true }
            Keywords = '用語 表記 統一 そろえる 直す 置換 一括 書き換え ユーザ ユーザー 全角 半角 長音 送り仮名 大文字 小文字'
        }
        @{
            Id = 'Glossary'; Label = '用語集の下書きを作る'; Group = '設計書を作る・直す'; Tool = 'New-GlossaryDraft.ps1'; NoticeSheet = $false
            Summary = '設計書に出てくるカタカナ語や略語、よく使う言葉を集めて、用語集の下書きを作ります。'
            Image = 'new-glossarydraft.png'
            Main = @('Path', 'IncludeWord', 'OutXlsx', 'OutCsv')
            Labels = @{ Path = '設計書のファイル・フォルダ'; IncludeWord = 'Word の文書も読む'; OutXlsx = '用語集の下書きの保存先'; OutCsv = '表記ゆれの用語集の保存先（CSV）' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部読みます。いくつでも入れられます。'
                IncludeWord = 'チェックを外すと、Excel だけを読みます。'
                OutXlsx = ''
                OutCsv = '入れると、表記ゆれのある言葉を CSV にします。「表記ゆれを見つける」の「用語集」に入れて使えます。'
            }
            Required = @('Path'); Defaults = @{ IncludeWord = $true }
            Output = @('OutXlsx'); OutputName = '用語集の下書き'; Keywords = '用語集 用語 表記ゆれ カタカナ 略語 CSV'
            Details = @{
                Kind = '集める言葉の種類', '選ばなければ、全部集めます。Katakana はカタカナ語、Abbreviation は略語、Word は用語です。'
                MinCount = '集める言葉の出てくる回数', '空欄なら、3 回以上出てくる言葉を集めます。'
                Exclude = '集めない言葉', 'カンマで区切って、いくつでも入れられます（例: データ, システム）。'
            }
        }
        @{
            Id = 'Consistency'; Label = '設計書の整合性チェック'; Group = '設計書を作る・直す'; Tool = 'Test-DesignConsistency.ps1'
            Summary = '設計書どうしの食い違い（定義の無いテーブル・画面・メッセージ、桁数の違いなど）を見つけます。CRUD 図も作ります。'
            Image = 'test-designconsistency.png'
            Main = @('Path', 'BasicDesign', 'Where', 'OutXlsx')
            Labels = @{ Path = '設計書のフォルダ'; BasicDesign = '基本設計書のフォルダ'; Where = '影響を調べる ID'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = '画面設計書だけでなく、テーブル定義書やメッセージ一覧なども一緒に入れてください。基本設計書も入れると、基本設計書との違いも確かめます。'
                BasicDesign = 'ふだんは空欄のままにします。ファイルの名前から基本設計書と分からないときに入れます。'
                Where = 'ふだんは空欄のままにします。入れると、食い違いは調べず、その ID を使っている場所を一覧にします（例: T_ORDER, E0001）。'; OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '整合性チェック'; Keywords = 'CRUD 影響調査 参照 基本設計 詳細設計 カラム コード 画面遷移 ID 一覧 基本設計書 画面項目 項目 過不足 名前 場所 クラス クラス一覧 番号 食い違い'
            Details = @{
                Rules = '参照のルール（CSV）', 'ふだんは空欄のままにします。設計書の書き方が違って確かめられないときに、ツールの consistency フォルダの「参照のルール.csv」を写して直したものを入れます。'
                Exclude = '確かめない ID', 'ほかのシステムのテーブルなど、手元に定義の無い ID を入れます（正規表現）。例: ^EXT_'
            }
        }
        @{
            Id = 'ScreenNumbers'; Label = '画面の丸数字を確かめる'; Group = '設計書を作る・直す'; Tool = 'Test-ScreenNumbers.ps1'
            Summary = '画面の画像に重ねた丸数字（①など）を、画面項目定義の No と比べて、無い番号や重なった番号を見つけます。'
            Image = 'test-screennumbers.png'
            Main = @('Path', 'Baseline', 'OutXlsx')
            Labels = @{ Path = '画面設計書のフォルダ'; Baseline = '前の版の画面設計書'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = '画面項目定義が別のファイルにあるときは、そのファイルも一緒に入れてください。'
                Baseline = '無くてもかまいません。入れると、項目を足して No がずれたのに、直していない丸数字も見つけます。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '画面の番号'; Keywords = '丸数字 番号 画面項目 スクリーンショット ワイヤーフレーム レイアウト'
        }
        @{
            Id = 'Screenshots'; Label = '古いスクリーンショットを見つける'; Group = '設計書を作る・直す'; Tool = 'Test-Screenshots.ps1'
            Summary = '設計書に貼った画面の画像が、元のワイヤーフレーム（Excel）より古くなっていないかを確かめます。'
            Image = 'test-screenshots.png'
            Main = @('Path', 'Wireframe', 'Record', 'OutXlsx')
            Labels = @{ Path = '設計書のフォルダ'; Wireframe = '元のワイヤーフレームのフォルダ'; Record = '貼り替えた画面を記録する'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = '画面の画像を貼った設計書を入れます。いくつでも入れられます。'
                Wireframe = 'ワイヤーフレームの Excel を入れます。シートの名前は、画面の名前にしておきます。'
                Record = '初めて使うときと、画像を貼り替えたあとに、チェックを入れて実行します。設計書は変えません。'
                OutXlsx = ''
            }
            Kinds = @{ RecordFile = 'SaveFile' }; Extensions = @{ RecordFile = '.csv' }
            Required = @('Path', 'Wireframe'); Output = @('OutXlsx'); OutputName = 'スクリーンショットの状態'; Keywords = 'スクリーンショット 貼り替え ワイヤーフレーム 古い 記録'
            Details = @{
                Screen = '貼り替えなくてよい画面', '「貼り替えた画面を記録する」と一緒に使います。元は直したけれど、画像はそのままでよい画面の名前を入れます。'
                RecordFile = '記録の保存先', '空欄なら、元のワイヤーフレームのフォルダの「スクリーンショットの記録.csv」に保存します。'
            }
        }
        @{
            Id = 'NewDoc'; Label = '雛形から設計書を作る'; Group = '設計書を作る・直す'; Tool = 'New-DesignDocument.ps1'; NoticeSheet = $false; Set = 'Create'
            Summary = '画面一覧などの 1 行ごとに、雛形の {{画面ID}} のような欄を埋めて、設計書をまとめて作ります。'
            Image = 'new-designdocument.png'
            Main = @('Template', 'List', 'FileName', 'OutDir')
            Labels = @{ Template = '雛形'; List = '一覧'; FileName = '作るファイルの名前'; OutDir = '保存先のフォルダ' }
            Notes = @{
                Template = '埋めたいところに {{画面ID}} のように書いた Excel です。'; List = '画面一覧などの Excel か CSV です。{{ }} の中と同じ見出しの列を読みます。'
                FileName = '例: DD02_画面設計書_{{画面ID}}.xlsx。空欄なら、雛形のファイル名を使います。どちらにも {{画面ID}} のような欄が要ります。'
                OutDir = '作った設計書を、ここに保存します。'
            }
            Required = @('OutDir'); Open = @('OutDir'); WhatIf = $true; Keywords = '雛形 テンプレート 作成 Excel CSV 名前'
        }
        @{
            Id = 'AddSheet'; Label = '雛形のシートからシートを足す'; Group = '設計書を作る・直す'; Tool = 'New-DesignDocument.ps1'; NoticeSheet = $false; Set = 'AddSheet'
            Summary = '一覧の 1 行ごとに、雛形のシートをコピーして、ブックにシートを足します。最初は「試しに実行」で確かめてください。'
            Image = 'new-designdocument-addsheet.png'
            Main = @('Book', 'TemplateSheet', 'List', 'SheetName', 'BackupDir')
            Labels = @{ Book = 'シートを足すブック'; TemplateSheet = '雛形のシートの名前'; List = '一覧'; SheetName = '足すシートの名前'; BackupDir = '書き換える前のファイルの保存先' }
            Notes = @{
                Book = '雛形のシートが入っているブックです。このブックを書き換えます。'
                TemplateSheet = 'コピーするシートの名前です。埋めたいところに {{テーブルID}} のように書いておきます。非表示のシートでもかまいません。'
                List = 'テーブル一覧などの Excel か CSV です。{{ }} の中と同じ見出しの列を読みます。'
                SheetName = '例: {{テーブルID}}。一覧の見出しを {{ }} で囲んで入れます。'
                BackupDir = '空欄なら「ドキュメント\Excel ツールの結果」に自動で残します。間違えたら、「書き換えたファイルを元に戻す」で戻せます。'
            }
            Open = @('Book'); WhatIf = $true; Confirm = 'ブックにシートを足して上書きします。よろしいですか？'; Keywords = '雛形 シート'
        }
        @{
            Id = 'Bump'; Label = '版を上げる'; Group = '設計書を作る・直す'; Tool = 'New-DesignDocument.ps1'; NoticeSheet = $false; Set = 'Bump'
            Summary = '設計書の表紙の版数・更新日と、改訂履歴、ファイル名を、まとめて新しい版にします。最初は「試しに実行」で、変わるところを確かめてください。'
            Image = 'new-designdocument-bump.png'
            Main = @('Path', 'CompareWith', 'Description', 'Version')
            Labels = @{ Path = '版を上げる設計書'; CompareWith = '前の版'; Description = '改訂内容'; Version = '新しい版数' }
            Notes = @{
                Path = 'フォルダも入れられます。いくつでも入れられます。'; CompareWith = '前の版のファイルかフォルダを入れると、変わったところを調べて、改訂内容を自動で書きます。'
                Description = '「前の版」を入れないときは、必ず入れます。'; Version = '空欄なら、1 つ上げます（1.0 → 1.1）。'
            }
            Fixed = @{ Bump = $true }; Hide = @('Bump'); WhatIf = $true; Confirm = '設計書の版を上げます。名前に版数があれば新しい名前で保存し（前の版も残ります）、無ければ上書きします。よろしいですか？'; Keywords = '版数 改訂履歴 差分 改訂内容 指定'
            Details = @{
                Section = '改訂箇所', '改訂履歴の「改訂箇所」に書く文字です。空欄なら「全体」と書きます。'
                BackupDir = '書き換える前のファイルの保存先', '名前に版数が無い設計書を上書きするときに使います。空欄なら「ドキュメント\Excel ツールの結果」に自動で残します。'
            }
        }
        @{
            Id = 'Ddl'; Label = 'テーブル定義書から DDL を作る'; Group = '設計書を作る・直す'; Tool = 'Export-TableDdl.ps1'
            Summary = 'テーブル定義書から、テーブルを作る SQL（CREATE TABLE）を作ります。実際の DB との違いも確かめられます。'
            Image = 'export-tableddl.png'
            Main = @('Path', 'Database', 'OutFile', 'CompareCatalog', 'OutXlsx')
            Labels = @{ Path = 'テーブル定義書のファイル・フォルダ'; Database = 'DB の種類'; OutFile = 'DDL の保存先'; CompareCatalog = 'DB の列の一覧（CSV）'; OutXlsx = 'チェック結果の保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部読みます。いくつでも入れられます。'
                Database = '選ばなければ、Oracle 用に作ります。'
                OutFile = ''
                CompareCatalog = 'ふだんは空欄のままにします。DB から出した列の一覧を入れると、型や桁数などの違いを見つけます。'
                OutXlsx = ''
            }
            Kinds = @{ OutFile = 'SaveFile' }; Extensions = @{ OutFile = '.sql' }
            Required = @('Path'); Output = @('OutFile', 'OutXlsx'); OutputName = 'DDL'; Open = @('OutXlsx'); Keywords = 'SQL テーブル CSV NULL 一覧 桁数'
            Details = @{
                Table = '作るテーブル', '空欄なら、全部のテーブルの分を作ります。選ぶときは、テーブル ID を入れます（例: T_ORDER, M_*）。'
                IncludeDrop = '先に DROP TABLE を書く', 'チェックを入れると、今あるテーブルを消してから作る SQL になります。実行すると、中のデータも消えます。'
                Encoding = 'SQL の文字コード', '選ばなければ UTF8 です。UTF8BOM は、先頭に BOM の付いた UTF-8 です。'
                TypeMap = '型の対応表（CSV）', 'ふだんは空欄のままにします。定義書の型の書き方が違うときに、ツールの ddl フォルダの「型の対応.csv」を写して直したものを入れます。'
                Headers = 'テーブル定義書の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの ddl フォルダの「テーブル定義書の見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'Diagram'; Label = '画面遷移図・ER 図を作る'; Group = '設計書を作る・直す'; Tool = 'Export-DesignDiagram.ps1'; NoticeSheet = $false
            Summary = '設計書から、画面遷移図と ER 図を作ります。遷移先や参照先の書き間違いも見つけます。'
            Image = 'export-designdiagram.png'
            Main = @('Path', 'Kind', 'OutXlsx', 'OutMarkdown')
            Labels = @{ Path = '設計書のフォルダ'; Kind = '作る図'; OutXlsx = 'Excel の図の保存先'; OutMarkdown = 'Mermaid（Markdown）の保存先' }
            Notes = @{
                Path = '画面一覧・画面設計書・テーブル定義書を入れます。いくつでも入れられます。'
                Kind = '選ばなければ、両方作ります。ScreenFlow は画面遷移図、ER は ER 図です。'
                OutXlsx = 'Excel の図形（四角と矢印）で描きます。'
                OutMarkdown = 'GitHub など、Mermaid の図を表示できるところで使います。'
            }
            Extensions = @{ OutMarkdown = '.md' }
            Required = @('Path'); Output = @('OutXlsx', 'OutMarkdown'); OutputName = '画面遷移図とER図'; Open = @('OutXlsx'); Keywords = '画面遷移図 ER図 図 Mermaid 外部キー 遷移 Excel Markdown イベント テーブル 図形'
            Details = @{
                Columns = 'ER 図に書くカラム', '選ばなければ Key（主キーと外部キーだけ）です。All は全部のカラムを書き、None はカラムを書きません。'
                Headers = 'テーブル定義書の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの ddl フォルダの「テーブル定義書の見出し.csv」を写して直したものを入れます。'
            }
        }

        # ---------------------------------------------------------------- 変わったところを見る
        @{
            Id = 'Compare'; Label = '2 つを比べる（差分）'; Group = '変わったところを見る'; Tool = 'Compare-Excel.ps1'; Set = 'Pair'
            Summary = '2 つの Excel や Word を比べ、変わったところに色を付けた画面を開きます。差分の一覧も作ります。フォルダどうしも比べられます。'
            Image = 'compare-excel.png'
            Main = @('Old', 'New', 'OutHtml', 'OutXlsx')
            Labels = @{ Old = '旧（変更前）のファイル・フォルダ'; New = '新（変更後）のファイル・フォルダ'; OutHtml = '差分の画面の保存先'; OutXlsx = '差分の一覧の保存先' }
            Notes = @{ Old = '前の版を入れます。'; New = '新しい版を入れます。フォルダどうしなら、同じ名前のファイルを比べます（名前や場所が変わったファイルも、中身が似ていれば組にして比べます）。'; OutHtml = 'ブラウザーで開きます。'; OutXlsx = '' }
            Output = @('OutHtml', 'OutXlsx'); OutputName = '差分'; Keywords = '差分 比較 diff ブック スクリーンショット 図形 ブラウザー HTML 文書 シート 方眼 色付け 画面レイアウト 移動 保存 名前変更 版数 ファイル名 入力規則 プルダウン 条件付き書式 フィルター 保護 ヘッダー フッター リンク先 結合 非表示 印刷範囲 コメント'
        }
        @{
            Id = 'CompareVersions'; Label = '版を続けて比べる'; Group = '変わったところを見る'; Tool = 'Compare-Excel.ps1'; Set = 'Versions'
            Summary = 'v1.0・v1.1・v1.2 のような続きの版を、順番に比べます。'
            Image = 'compare-excel-versions.png'
            Main = @('Versions', 'OutHtml', 'OutXlsx')
            Labels = @{ Versions = '版のファイル・フォルダ'; OutHtml = '差分の画面の保存先'; OutXlsx = '差分の一覧の保存先' }
            Notes = @{
                Versions = '比べる版を 3 つ以上入れます。版のファイルをまとめて置いたフォルダを、1 つだけ入れてもかまいません。'
                OutHtml = 'ブラウザーで開きます。'
                OutXlsx = ''
            }
            Kinds = @{ Versions = 'Path' }; Output = @('OutHtml', 'OutXlsx'); OutputName = '版の差分'; Keywords = '差分 比較 版 版数'
        }
        @{
            Id = 'SpVersion'; Label = 'SharePoint の版と比べる'; Group = '変わったところを見る'; Tool = 'Compare-SharePointVersion.ps1'
            Summary = 'SharePoint にあるファイルの前の版を取り出して、今の版と比べます。変わったところに色を付けた差分の画面が開きます。'
            Image = 'compare-sharepointversion.png'
            Main = @('Path', 'Version', 'NewVersion')
            Labels = @{ Path = '比べるファイル'; Version = '旧の版の番号'; NewVersion = '新の版の番号' }
            Notes = @{
                Path = 'OneDrive で同期しているファイルか、SharePoint の URL（Excel の「ファイル」→「情報」→「パスのコピー」）を入れます。共有リンクは使えません。'
                Version = '例: 3.0。SharePoint の「バージョン履歴」に出る番号です。'
                NewVersion = '空欄なら、今の版と比べます。'
            }
            Kinds = @{ Path = 'File' }; Required = @('Version'); Keywords = 'SharePoint バージョン履歴 OneDrive Microsoft 現在'
            Details = @{
                SiteUrl = 'サイトの URL', 'ふだんは空欄のままにします。サブサイトにあるファイルのときに入れます。'
                Method = '版の取り出し方', '選ばなければ Auto です（Excel で開けなければ、ブラウザーで取り出します）。Excel と Browser は、どちらかだけを使います。'
                OutDir = '取り出した版の保存先', '空欄なら「ドキュメント\Excel ツールの結果\SharePoint の版」に保存します。'
                OutHtml = '差分の画面の保存先', '空欄なら、取り出した版と同じフォルダに保存します。'
                OutXlsx = '差分の一覧の保存先', '入れると、差分の一覧を Excel にも保存します。'
                NoOpen = '差分の画面を開かない', 'ふだんは、終わると差分の画面が開きます。'
            }
        }
        @{
            Id = 'Markdown'; Label = 'Markdown（文字）にする'; Group = '変わったところを見る'; Tool = 'Export-ExcelToMarkdown.ps1'
            Summary = 'Excel と Word を、AI が読みやすい文字のファイル（Markdown）にします。表は表のまま残ります。'
            Image = 'export-exceltomarkdown.png'
            Main = @('Path', 'OutDir', 'CellAddress')
            Labels = @{ Path = 'Excel・Word のファイル・フォルダ'; OutDir = 'Markdown の保存先のフォルダ'; CellAddress = 'セル番地・段落の番号を付ける' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部変換します。いくつでも入れられます。'
                OutDir = '画像があれば、画像のファイルも一緒に保存します。'
                CellAddress = 'AI に「どこに書いてあるか」も答えさせたいときに、チェックを入れます。'
            }
            Required = @('Path', 'OutDir'); Hide = @('TextConv', 'OutFile'); Open = @('OutDir'); Keywords = 'Markdown テキスト git Word ワード Copilot AI 差分'
            Details = @{
                Force = '前に作った分も作り直す', 'チェックを入れないと、前に作ったあとで変わっていないファイルは飛ばします。'
            }
        }

        # ---------------------------------------------------------------- レビュー・提出
        @{
            Id = 'Check'; Label = '提出前チェック'; Group = 'レビュー・提出'; Tool = 'Test-ExcelDeliverable.ps1'
            Summary = '体裁の乱れ・消し忘れ・個人名・リンク切れなど、出す前に直すところを見つけます。「直す」を選ばなければ、ファイルは変えません。'
            Image = 'test-exceldeliverable.png'
            Main = @('Path', 'Fix', 'BackupDir', 'OutXlsx')
            Labels = @{ Path = 'チェックするファイル・フォルダ'; Fix = '機械で直せる指摘を直す（ファイルを書き換える）'; BackupDir = '書き換える前のファイルの保存先'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部調べます。いくつでも入れられます。'
                Fix = 'ファイルに残った作成者の名前や、開いたときの表示などを直します。先にチェックを外したまま実行して、指摘を見てください。'
                BackupDir = '「直す」を選んだときに使います。空欄なら「ドキュメント\Excel ツールの結果」に自動で残します。'; OutXlsx = ''
            }
            Output = @('OutXlsx'); OutputName = '提出前チェック'
            Confirm = '機械で直せる指摘を直します（ファイルを書き換えます）。よろしいですか？'; ConfirmWhen = 'Fix'; Keywords = '提出 納品 チェック 個人情報 情報漏れ リンク切れ 開けない リンク 目次 印刷 はみ出し 版数 スクリーンショット 変更履歴 コメント 隠し文字 プロパティ Word 機械 指摘 縦横比 拡大 表示 状態'
            Details = @{
                Check = '確かめる項目', '選ばなければ、全部です。View は体裁、Hidden は隠れた内容、Comment はコメント、Revision は Word の変更履歴、Word は消し忘れの言葉、Property は作成者など、Link は外部リンクとリンク切れ、Error はエラー値、Macro はマクロ、Print は印刷、Version は版数、Picture は画像です。'
                Words = '消し忘れとして探す言葉', 'ふだんは空欄のままにします（TODO・未定・あとで書く・E0xx・2026/xx/xx などを探します）。入れると、入れた言葉だけを探します（正規表現）。例: TODO|要確認'
                AllowedNames = '残っていてもよい名前', 'ファイルの作成者などに残っていてもよい、自社名や部署名です。いくつもあるときは | で区切ります（正規表現）。'
                Zoom = '表示倍率（%）', '空欄なら、100% でないシートを知らせます。'
                FileNamePattern = 'ファイル名の決まり', '入れると、決まりに合わない名前のファイルを知らせます（正規表現）。例: ^DD\d{2}_'
                RequirePageNumber = 'ページ番号の無いシートを知らせる', 'ヘッダーとフッターに、ページ番号があるかを見ます。'
                HeaderFooterText = 'ヘッダー・フッターに要る文字', '入れると、ヘッダーにもフッターにもその文字が無いシートを知らせます（正規表現）。例: 社外秘'
            }
        }
        @{
            Id = 'ResetView'; Label = '表示を整える（A1・倍率 100%）'; Group = 'レビュー・提出'; Tool = 'Reset-ExcelView.ps1'
            Summary = 'ファイルを開いたときに、先頭のシートの A1 が倍率 100% で表示されるようにします。最初は「試しに実行」で確かめてください。'
            Image = 'reset-excelview.png'
            Main = @('Path', 'Zoom', 'NormalView', 'BackupDir')
            Labels = @{ Path = '直すファイル・フォルダ'; Zoom = '倍率（%）'; NormalView = '改ページプレビューを標準の表示に戻す'; BackupDir = '書き換える前のファイルの保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部直します。いくつでも入れられます。'
                Zoom = '空欄なら、100% にします。'
                NormalView = 'チェックを入れないと、改ページプレビューのまま残します。'
                BackupDir = '空欄なら「ドキュメント\Excel ツールの結果」に自動で残します。間違えたら、「書き換えたファイルを元に戻す」で戻せます。'
            }
            WhatIf = $true; Confirm = 'ファイルの表示の状態を書き換えます。よろしいですか？'; Keywords = '体裁 A1 倍率'
            Details = @{
                KeepTimestamp = 'ファイルの更新日時を変えない', '表示を直しただけのファイルが、更新されたように見えないようにします。'
                Force = '直す所の無いファイルも書き直す', 'ふだんは外したままにします。'
            }
        }
        @{
            Id = 'Review'; Label = 'AI（Copilot）にレビューさせる'; Group = 'レビュー・提出'; Tool = 'Invoke-DesignReview.ps1'
            Summary = '設計書を Copilot にレビューさせ、指摘を一覧にまとめます。「PowerShell の画面で実行」を押し、開いた画面の案内に沿って進めてください。'
            Image = 'invoke-designreview.png'
            Main = @('Path', 'Checklist', 'OutDir', 'Baseline', 'Recheck')
            Labels = @{ Path = 'レビューする設計書'; Checklist = '観点表'; OutDir = '結果の保存先のフォルダ'; Baseline = '前の版の設計書'; Recheck = '前のレビュー結果' }
            Notes = @{
                Path = 'Excel と Word の設計書を入れます。いくつでも入れられます。'; Checklist = '空欄なら、用意してある詳細設計の観点でレビューします。'
                OutDir = 'レビューの結果と、Copilot とのやり取りを保存します。'; Baseline = '入れると、前の版から変わった部分だけをレビューします。'
                Recheck = '入れると、前の指摘が直ったかを確かめます。保存先は、前とは別のフォルダにします。「前の版の設計書」とは一緒に使えません。'
            }
            Required = @('Path', 'OutDir'); Open = @('OutDir'); Console = $true; Keywords = 'AI Copilot レビュー 観点表 前の版 再確認 Word Microsoft 365 Excel 指摘一覧 結果 部分'
            Details = @{
                MaxChars = '1 回に送る文字の数', '空欄なら、8000 文字までに分けて送ります。お使いの Copilot に入る文字の数に合わせます。'
                PromptOnly = '依頼の文のファイルだけを作る', 'ふだんは外したままにします。コピーと貼り付けを自動でできないパソコンで使います。'
                ImportOnly = '保存した回答から結果を作り直す', 'Copilot には送らず、保存先の answers フォルダにある回答を読みます。'
                CheckOnly = '観点表だけを確かめる', '観点表を直したあとに、書き方のまちがいが無いかを確かめます。レビューはしません。'
                SheetNameExclude = '送らないシートの名前', '表紙などを除くと、送る文字が減ります。いくつもあるときは | で区切ります（正規表現）。例: 表紙|改訂履歴'
                Glossary = '用語集（CSV）', '無くてもかまいません。入れると、用語集を使って書き方の違う言葉も見つけます。'
                TextFormat = '設計書の送り方', '選ばなければ Rows（1 行ずつの文字）です。Markdown は表の形で送るので伝わりやすくなりますが、文字が 1 割ほど増えます。'
                AnswerMode = '回答の受け取り方', 'Auto か空欄なら、画面に合う方法を使います。Watch は、回答をコピーすると自動で次へ進みます。Enter は、コピーしてから Enter キーを押します。'
            }
        }
        @{
            Id = 'MarkdownOne'; Label = 'Copilot に渡す 1 つのファイルにまとめる'; Group = 'レビュー・提出'; Tool = 'Export-ExcelToMarkdown.ps1'
            Summary = 'いくつもの Excel と Word を、1 つの文字のファイル（.txt）にまとめます。添付できるファイルの数が少ないときに使います。'
            Image = 'export-exceltomarkdown-one.png'
            Main = @('Path', 'OutFile', 'CellAddress')
            Labels = @{ Path = 'Excel・Word のファイル・フォルダ'; OutFile = 'まとめたファイルの保存先'; CellAddress = 'セル番地・段落の番号を付ける' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部まとめます。いくつでも入れられます。'
                OutFile = '最後の行に「確認の番号」が付きます。Copilot に番号を聞くと、最後まで読んだかが分かります。'
                CellAddress = 'Copilot に「どこに書いてあるか」も答えさせたいときに、チェックを入れます。'
            }
            Hide = @('TextConv', 'OutDir', 'Force')
            Required = @('Path'); Output = @('OutFile'); OutputName = '設計書のまとめ'; Keywords = 'Copilot AI 添付 1 ファイル まとめる 結合 テキスト txt 文字 Word ワード Markdown 複数'
        }
        @{
            Id = 'Merge'; Label = '1 つの Excel にまとめる'; Group = 'レビュー・提出'; Tool = 'Merge-Excel.ps1'; NoticeSheet = $false
            Summary = 'いくつもの Excel を、1 つのブックにまとめます。先頭の「目次」で、どのファイルのどのシートだったかが分かります。元のファイルは変えません。'
            Image = 'merge-excel.png'
            Main = @('Path', 'OutXlsx', 'SheetNameExclude', 'SkipHiddenSheets')
            Labels = @{ Path = 'まとめるファイル・フォルダ'; OutXlsx = 'まとめたブックの保存先'; SheetNameExclude = 'まとめないシートの名前'; SkipHiddenSheets = '非表示のシートをまとめない' }
            Notes = @{
                Path = '入れた順にまとめます。いくつでも入れられます。'; OutXlsx = '同じ名前のファイルがあれば、上書きします。'
                SheetNameExclude = 'ふだんは空欄のままにします。表紙と改訂履歴を除くなら、^(表紙|改訂履歴)$ と入れます（正規表現）。'
                SkipHiddenSheets = 'チェックを入れないと、非表示のままブックに入ります。'
            }
            Output = @('OutXlsx'); OutputName = 'まとめ'; Keywords = '結合 マージ 集約 まとめる 1 ファイル Copilot 添付 書式 図形 画像 複数 更新日時 場所'
        }
        @{
            Id = 'JoinTable'; Label = '同じ形の一覧を 1 つの表につなげる'; Group = 'レビュー・提出'; Tool = 'Join-ExcelTable.ps1'
            Summary = '担当者ごとなどに分かれた課題一覧・指摘一覧の行を、1 つの表につなげます。どのファイルのどの行だったかも分かります。元のファイルは変えません。'
            Image = 'join-exceltable.png'
            Main = @('Path', 'OutXlsx', 'Header', 'SheetNameExclude')
            Labels = @{ Path = 'つなげるファイル・フォルダ'; OutXlsx = 'つなげた表の保存先'; Header = 'つなげる表の見出し'; SheetNameExclude = '読まないシートの名前' }
            Notes = @{
                Path = '入れた順につなげます。いくつでも入れられます。'; OutXlsx = ''
                Header = 'ふだんは空欄のままにします。違う表がつながったときに、つなげたい表の見出しを入れます（例: No, 指摘内容）。'
                SheetNameExclude = 'ふだんは空欄のままにします。表紙と改訂履歴を除くなら、^(表紙|改訂履歴)$ と入れます（正規表現）。'
            }
            Output = @('OutXlsx'); OutputName = '一覧のまとめ'; Keywords = '結合 マージ 集約 統合 縦 連結 課題 一覧 まとめる 集計 フィルター 機能 シート'
        }
        @{
            Id = 'CopyListed'; Label = '一覧のファイルをまとめて取り出す'; Group = 'レビュー・提出'; Tool = 'Copy-ListedFile.ps1'
            Summary = 'ファイル名の一覧にあるファイルを探して、1 つのフォルダにコピーします。SharePoint からも取り出せます。元のファイルは変えません。'
            Image = 'copy-listedfile.png'
            Main = @('ListPath', 'Path', 'OutDir', 'KeepFolder', 'Overwrite', 'OutXlsx')
            Labels = @{ ListPath = 'ファイル名の一覧'; Path = '探すフォルダ'; OutDir = '取り出したファイルの保存先'; KeepFolder = 'フォルダの分け方を残す'; Overwrite = '同じ名前のファイルを上書きする'; OutXlsx = '結果の保存先' }
            Notes = @{
                ListPath = '「ファイル名」の列がある Excel か CSV です。1 行に 1 つ書いたテキストでもかまいません。'
                Path = 'SharePoint は、「同期」を押してエクスプローラーにできたフォルダを入れます。中のフォルダも全部探します。'
                OutDir = '探すフォルダとは別のフォルダにします。'
                KeepFolder = '同じ名前のファイルが別々のフォルダにあるときに、チェックを入れると全部取り出します。'
                Overwrite = 'チェックを入れないと、保存先にある違う中身のファイルは残します。'
                OutXlsx = ''
            }
            Kinds = @{ ListPath = 'File'; Path = 'Folder' }
            Required = @('ListPath', 'Path', 'OutDir'); Output = @('OutXlsx'); OutputName = '取り出した結果'; Open = @('OutDir')
            Confirm = '保存先に同じ名前のファイルがあれば、上書きします。よろしいですか？'; ConfirmWhen = 'Overwrite'
            Keywords = 'ダウンロード SharePoint OneDrive 共有フォルダ ファイル名 リスト 一括 まとめて 集める 抜き出す コピー 納品'
            Details = @{
                Column = 'ファイル名の列の見出し', 'ふだんは空欄のままにします。「ファイル名」「名前」などではない列を読むときに入れます。'
                NoExcel = 'Excel を使わずに読む', 'ふだんは外したままにします。チェックを入れると、古い形式（.xls・.xlsb）の一覧を読めません。'
            }
        }
        @{
            Id = 'Pdf'; Label = 'PDF にする'; Group = 'レビュー・提出'; Tool = 'Export-ExcelToPdf.ps1'
            Summary = 'フォルダの中の Excel と Word を、まとめて PDF にします。Excel と Word の入ったパソコンで使います。'
            Image = 'export-exceltopdf.png'
            Main = @('Path', 'IncludeWord', 'OutputRoot', 'PerSheet', 'FitToWidth')
            Labels = @{ Path = 'Excel・Word のファイル・フォルダ'; IncludeWord = 'Word も PDF にする'; OutputRoot = 'PDF の保存先のフォルダ'; PerSheet = 'シートごとに PDF にする'; FitToWidth = '横 1 ページに収める' }
            Notes = @{
                Path = 'ファイルかフォルダを、1 つだけ入れます。フォルダなら、中のフォルダも全部 PDF にします。'
                IncludeWord = 'チェックを外すと、フォルダの中の Excel だけを PDF にします。変更履歴とコメントは PDF に出しません。'
                OutputRoot = '空欄なら、元のファイルと同じ場所に保存します。'
                PerSheet = 'チェックを入れないと、1 つのブックを 1 つの PDF にします。'
                FitToWidth = '横にはみ出して、ページが分かれるときにチェックを入れます。少し時間がかかります。'
            }
            Defaults = @{ IncludeWord = $true }
            Open = @('OutputRoot', 'Path'); Keywords = 'PDF 印刷 Word ワード'
            Details = @{
                SkipExisting = '変わっていないファイルは飛ばす', '元のファイルより新しい PDF があれば、作り直しません。'
                IncludeHiddenSheets = '非表示のシートも PDF にする', '「シートごとに PDF にする」にチェックを入れたときだけ効きます。'
                CountOnly = 'PDF のページ数だけを数える', 'PDF は作りません。フォルダにある PDF のページ数を数えます。'
                IgnoreSmallPages = '小さすぎるページを数えない', '用紙の設定がずれてできた小さいページを、ページ数から除きます。PDF は変えません。'
                SmallPageRatio = '小さすぎるとみなす割合', '空欄なら 0.2 です（いちばん大きいページの 20% より小さいページを除きます）。'
                OpenMode = 'Excel での開き方', 'ふだんは選びません（Auto が Full か Simple に決めます）。「Open プロパティを取得できません」と出て失敗するときに、Simple を選びます。'
                LogPath = '結果の保存先（CSV）', '入れると、ファイルごとのページ数などを CSV に保存します。'
            }
        }
        @{
            Id = 'Register'; Label = '成果物一覧を作る'; Group = 'レビュー・提出'; Tool = 'New-DocumentRegister.ps1'; NoticeSheet = $false
            Summary = '成果物の表紙と改訂履歴から、文書番号・版数・更新日などの一覧を作ります。古い版や、版数の食い違いも見つけます。'
            Image = 'new-documentregister.png'
            Main = @('Path', 'Planned', 'OutXlsx')
            Labels = @{ Path = '成果物のフォルダ'; Planned = '成果物の予定'; OutXlsx = '成果物一覧の保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部読みます。いくつでも入れられます。'
                Planned = '無くてもかまいません。成果物の名前と予定日を書いた Excel か CSV を入れると、まだ出していないものも見つけます。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '成果物一覧'; Keywords = '納品物 納品 成果物 一覧 台帳 版数 未提出 前回 変化 指摘 予定 文書名 未完了'
            Details = @{
                Previous = '前回の成果物一覧', '入れると、前回から増えた・変わった・無くなった成果物が分かります。この画面で前に作った一覧を入れます。'
                Findings = '指摘管理表', '入れると、まだ終わっていない指摘の数を、成果物ごとに出します。'
                AsOf = '基準日', '予定日や指摘の期限を過ぎたかを、この日で決めます。日付の左にチェックを入れないと、今日です。'
                AllVersions = '古い版も一覧に載せる', 'チェックを入れないと、いちばん新しい版だけを載せます。'
            }
        }

        # ---------------------------------------------------------------- テスト
        @{
            Id = 'TestDraft'; Label = 'テスト仕様書の下書きを作る'; Group = 'テスト'; Tool = 'New-TestSpecDraft.ps1'; NoticeSheet = $false
            Summary = '画面設計書の必須・桁数・入力チェック・イベントから、単体テストの仕様書の下書きを作ります。'
            Image = 'new-testspecdraft.png'
            Main = @('DesignPath', 'Screen', 'OutXlsx')
            Labels = @{ DesignPath = '設計書のファイル・フォルダ'; Screen = '画面 ID'; OutXlsx = '下書きの保存先' }
            Notes = @{
                DesignPath = '画面設計書を入れます。コード定義書とメッセージ一覧も一緒に入れると、期待結果にメッセージの文言まで書きます。'
                Screen = '空欄なら、すべての画面の分を作ります。選ぶときは、カンマで区切って入れます（例: SCR001, SCR002）。'; OutXlsx = '同じ名前のファイルがあると、作らずに止まります。'
            }
            Output = @('OutXlsx'); OutputName = 'テスト仕様書の下書き'; Keywords = 'テストケース 単体テスト コード値 メッセージ 期待結果 文言'
            Details = @{
                Force = '同じ名前の下書きを上書きする', 'チェックを入れると、前の下書きに書き足した内容も消えます。'
            }
        }
        @{
            Id = 'ITDraft'; Label = '結合テスト仕様書の下書きを作る'; Group = 'テスト'; Tool = 'New-IntegrationTestDraft.ps1'; NoticeSheet = $false
            Summary = '画面の遷移先・使うテーブル・IF 定義書から、画面や IF のつながりを確かめるテストケースの下書きを作ります。'
            Image = 'new-integrationtestdraft.png'
            Main = @('DesignPath', 'Target', 'OutXlsx')
            Labels = @{ DesignPath = '設計書のファイル・フォルダ'; Target = '画面 ID・IF ID など'; OutXlsx = '下書きの保存先' }
            Notes = @{
                DesignPath = '画面設計書・画面一覧・テーブル定義書・メッセージ一覧・IF 定義書などを、フォルダごと入れます。'
                Target = '空欄なら、すべて作ります。入れると、その画面や IF に関係するケースだけを作ります（例: SCR002, IF001）。'
                OutXlsx = '同じ名前のファイルがあると、作らずに止まります。'
            }
            Output = @('OutXlsx'); OutputName = '結合テスト仕様書の下書き'; Keywords = 'テストケース 画面遷移 インターフェース 連携 シナリオ 業務の流れ 排他 バッチ 帳票 期待結果'
            Details = @{
                Force = '同じ名前の下書きを上書きする', 'チェックを入れると、前の下書きに書き足した内容も消えます。'
            }
        }
        @{
            Id = 'TestSpec'; Label = 'テスト仕様書を確かめる'; Group = 'テスト'; Tool = 'Test-TestSpec.ps1'
            Summary = 'テスト仕様書から、期待結果の空欄やあいまいな書き方、重複したケース、足りないケースを見つけます。'
            Image = 'test-testspec.png'
            Main = @('Path', 'DesignPath', 'OutXlsx')
            Labels = @{ Path = 'テスト仕様書のファイル・フォルダ'; DesignPath = '設計書のフォルダ'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'Excel か CSV のテスト仕様書を入れます。いくつでも入れられます。'
                DesignPath = '無くてもかまいません。入れると、入力項目の必須や桁数などと比べて、足りないケースも見つけます。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = 'テスト仕様書のチェック'; Keywords = 'テストケース コード値 レビュー 不足 境界値 必須 異常系'
            Details = @{
                MinErrorRatio = '異常系のケースの割合', '空欄なら 0.2 です。ケースが 5 件以上あるのに、異常系が 2 割より少ない機能を知らせます。'
                VagueWords = 'あいまいとみなす言葉', 'ふだんは空欄のままにします（「正しく」「正常に」などを探します）。入れると、期待結果から、入れた言葉だけを探します。'
                Headers = 'テスト仕様書の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの test-quality フォルダの「見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'Evidence'; Label = 'テストのエビデンスを確かめる'; Group = 'テスト'; Tool = 'Test-TestEvidence.ps1'
            Summary = 'テスト仕様書の結果とエビデンス（画面のハードコピーなど）を比べて、抜けや、同じ画像の使い回しを見つけます。'
            Image = 'test-testevidence.png'
            Main = @('Path', 'EvidencePath', 'OutXlsx')
            Labels = @{ Path = 'テスト仕様書のファイル・フォルダ'; EvidencePath = 'エビデンスのフォルダ'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'Excel か CSV のテスト仕様書を入れます。いくつでも入れられます。'
                EvidencePath = '空欄なら、テスト仕様書と同じ場所を見ます。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = 'エビデンスのチェック'; Keywords = 'エビデンス 証跡 ハードコピー キャプチャ 使い回し'
            Details = @{
                Headers = 'テスト仕様書の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの test-quality フォルダの「見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'TestData'; Label = 'テストデータを作る'; Group = 'テスト'; Tool = 'New-TestData.ps1'
            Summary = 'テーブル定義書から、テストデータの CSV と INSERT 文を作ります。桁数が最大・最小の行や、NULL の行も作ります。'
            Image = 'new-testdata.png'
            Main = @('Path', 'OutDir', 'Database', 'Table', 'OutXlsx')
            Labels = @{ Path = 'テーブル定義書のファイル・フォルダ'; OutDir = 'テストデータの保存先のフォルダ'; Database = 'DB の種類'; Table = '作るテーブル'; OutXlsx = '一覧の保存先' }
            Notes = @{
                Path = 'コード定義書も一緒に入れると、コード値に合ったデータを作ります。'
                OutDir = 'テーブルごとの CSV と、INSERT 文のファイルを保存します。'
                Database = 'INSERT 文の書き方を合わせます。選ばなければ、Oracle 用に作ります。'
                Table = '空欄なら、すべてのテーブルを作ります。選ぶときは、カンマで区切って入れます（例: T_ORDER, M_CUSTOMER）。'
                OutXlsx = ''
            }
            Required = @('Path', 'OutDir'); Output = @('OutXlsx'); OutputName = 'テストデータの一覧'; Open = @('OutDir'); Keywords = 'テストデータ INSERT CSV SQL 境界値 コード値 外部キー'
            Details = @{
                Rows = 'テーブルごとの行の数', '空欄なら、3 行です。最大や最小を試す行は、これとは別に作ります。'
                BaseDate = '日付の始まり', '1 行目に入れる日付です。2 行目からは 1 日ずつ進めます。日付の左にチェックを入れないと、今日からです。'
                NoBoundary = '最大・最小・空の行を作らない', 'チェックを入れると、ふつうの値の行だけを作ります。'
                IncludeDelete = '先に DELETE 文を書く', 'チェックを入れると、テーブルの中身を消してから入れる SQL になります。'
                Encoding = 'ファイルの文字コード', '選ばなければ、Excel でそのまま開ける UTF8BOM です。'
                Headers = 'テーブル定義書の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの ddl フォルダの「テーブル定義書の見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'Trace'; Label = '要件・設計・テストのつながりを見る'; Group = 'テスト'; Tool = 'Test-Traceability.ps1'
            Summary = '要件 → 設計書 → テスト仕様書のつながりをたどって、設計やテストの抜けを見つけます。'
            Image = 'test-traceability.png'
            Main = @('DesignPath', 'TestPath', 'Requirement', 'BasicDesign', 'OutXlsx')
            Labels = @{ DesignPath = '設計書のフォルダ'; TestPath = 'テスト仕様書のフォルダ'; Requirement = '要件一覧'; BasicDesign = '基本設計書のフォルダ'; OutXlsx = '結果の保存先' }
            Notes = @{
                DesignPath = '画面設計書など、設計書をまとめて入れます。いくつでも入れられます。'
                TestPath = 'テスト仕様書をまとめて入れます。いくつでも入れられます。'
                Requirement = '無くてもかまいません。「要件ID」「要件名」の列がある Excel か CSV を入れると、要件ごとに抜けを確かめます。'
                BasicDesign = 'ふだんは空欄のままにします。ファイルの名前から基本設計書と分からないときに入れます。'
                OutXlsx = ''
            }
            Output = @('OutXlsx'); OutputName = '網羅'; Keywords = 'トレーサビリティ 網羅 抜け IF イベント バッチ メッセージ 基本設計書 帳票 画面 要件一覧 詳細設計書'
            Details = @{
                Rules = '網羅のルール（CSV）', 'ふだんは空欄のままにします。設計書の書き方が違って確かめられないときに、ツールの traceability フォルダの「網羅のルール.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'CodeTrace'; Label = '設計書とソースの ID を突き合わせる'; Group = 'テスト'; Tool = 'Test-CodeTrace.ps1'
            Summary = '設計書にあるメッセージ・画面・テーブルの ID をソースコードから探して、片方にしか無い ID を見つけます。'
            Image = 'test-codetrace.png'
            Main = @('DesignPath', 'SourcePath', 'OutXlsx')
            Labels = @{ DesignPath = '設計書のフォルダ'; SourcePath = 'ソースコードのフォルダ'; OutXlsx = '結果の保存先' }
            Notes = @{
                DesignPath = 'メッセージ一覧・画面一覧・画面設計書・テーブル定義書などを入れます。いくつでも入れられます。'
                SourcePath = 'フォルダを入れると、中のフォルダも全部読みます。設定ファイルも読みます。'
                OutXlsx = ''
            }
            Required = @('DesignPath', 'SourcePath'); Output = @('OutXlsx'); OutputName = '設計とソースの突き合わせ'; Keywords = 'ソース 実装 製造 メッセージ ID 未使用 トレーサビリティ'
            Details = @{
                Kind = '確かめる ID の種類', '選ばなければ、Column のほかを全部確かめます。Message はメッセージ、Screen は画面、Table はテーブル、Column はカラムです。'
                Exclude = '除くフォルダの名前', 'ふだんは空欄のままにします（bin・obj・node_modules などを除きます）。入れると、入れた名前のフォルダだけを除きます。'
                Headers = 'テーブル定義書の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの ddl フォルダの「テーブル定義書の見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'ReqImpact'; Label = '要件の変更から、見直すものを選ぶ'; Group = 'テスト'; Tool = 'Select-RequirementImpact.ps1'
            Summary = '要件一覧の旧版と新版を比べて、直す設計書と見直すテストを選びます。'
            Image = 'select-requirementimpact.png'
            Main = @('Old', 'New', 'DesignPath', 'TestPath', 'OutXlsx')
            Labels = @{ Old = '旧版の要件一覧'; New = '新版の要件一覧'; DesignPath = '設計書のフォルダ'; TestPath = 'テスト仕様書のフォルダ'; OutXlsx = '結果の保存先' }
            Notes = @{
                Old = '「要件ID」「要件名」の列がある Excel か CSV を入れます。'
                New = '新しい版の要件一覧を入れます。'
                DesignPath = 'この中から、直す設計書を選びます。基本設計書も詳細設計書も、いくつでも入れられます。'
                TestPath = '無くてもかまいません。入れると、見直すテストケースも選びます。'
                OutXlsx = ''
            }
            Output = @('OutXlsx'); OutputName = '要件の変更の影響'; Keywords = '仕様変更 改修 影響調査 要件ID 変更管理 トレーサビリティ 基本設計書 詳細設計書 テストケース 差分'
            Details = @{
                Headers = 'テスト仕様書の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの test-quality フォルダの「見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'Regression'; Label = '再テストするケースを選ぶ'; Group = 'テスト'; Tool = 'Select-RegressionTests.ps1'
            Summary = '設計書の変わったところから、もう一度テストするケースを選びます。'
            Image = 'select-regressiontests.png'
            Main = @('Old', 'New', 'TestPath', 'OutXlsx')
            Labels = @{ Old = '旧版の設計書'; New = '新版の設計書'; TestPath = 'テスト仕様書のフォルダ'; OutXlsx = '結果の保存先' }
            Notes = @{
                Old = '前の版のファイルかフォルダを入れます。'
                New = '新しい版のファイルかフォルダを入れます。'
                TestPath = 'この中から、もう一度テストするケースを選びます。いくつでも入れられます。'
                OutXlsx = ''
            }
            Output = @('OutXlsx'); OutputName = '再テスト'; Keywords = '回帰テスト 改修 デグレ テストケース 差分'
            Details = @{
                Headers = 'テスト仕様書の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの test-quality フォルダの「見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'Similar'; Label = '障害の横展開の候補を探す'; Group = 'テスト'; Tool = 'Find-SimilarDefects.ps1'
            Summary = '障害と同じ作りのところを設計書から探して、ほかにも直すところが無いか調べるための一覧を作ります。'
            Image = 'find-similardefects.png'
            Main = @('BugList', 'DesignPath', 'Id', 'OutXlsx', 'OutPrompt', 'Answer')
            Labels = @{ BugList = '障害管理表のファイル・フォルダ'; DesignPath = '設計書のフォルダ'; Id = '障害番号'; OutXlsx = '結果の保存先'; OutPrompt = 'Copilot への依頼の保存先'; Answer = 'Copilot の回答' }
            Notes = @{
                BugList = 'Excel か CSV の障害管理表を入れます。いくつでも入れられます。'
                DesignPath = '画面設計書・テーブル定義書・メッセージ一覧などを入れます。いくつでも入れられます。'
                Id = '空欄なら、横展開が不要・済みのものを除いて、全部調べます。選ぶときは、カンマで区切って入れます。'
                OutXlsx = ''
                OutPrompt = '候補を絞り込ませるときに、Copilot に貼り付ける文章です。'
                Answer = 'ふだんは空欄のままにします。Copilot の回答を保存したテキストを入れると、その判定を一覧に入れます。'
            }
            Kinds = @{ Answer = 'File' }; Extensions = @{ OutPrompt = '.txt' }
            Required = @('BugList', 'DesignPath'); Output = @('OutXlsx', 'OutPrompt'); OutputName = '横展開の候補'; Keywords = '横展開 水平展開 類似 障害 バグ 不具合 Copilot AI カラム 依頼 判定 回答'
            Details = @{
                MaxCandidates = '障害 1 件に出す候補の数', '空欄なら、似ているものから 20 件までです。'
                Headers = '障害管理表の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの test-quality フォルダの「見出し.csv」を写して直したものを入れます。'
                TableHeaders = 'テーブル定義書の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの ddl フォルダの「テーブル定義書の見出し.csv」を写して直したものを入れます。'
            }
        }

        # ---------------------------------------------------------------- 見積もり・進捗
        @{
            Id = 'Size'; Label = '規模を見積もる'; Group = '見積もり・進捗'; Tool = 'Measure-DesignSize.ps1'
            Summary = '設計書から画面・テーブルなどの数を数えて、規模（FP）と工数の目安を出します。'
            Image = 'measure-designsize.png'
            Main = @('Path', 'Baseline', 'OutXlsx')
            Labels = @{ Path = '設計書のフォルダ'; Baseline = '前の版の設計書'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部読みます。いくつでも入れられます。'
                Baseline = '無くてもかまいません。入れると、前の版から変わった分の規模も出します。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '規模'; Keywords = '見積もり FP 工数 IF NESMA 係数表'
            Details = @{
                ExternalTables = 'ほかのシステムのテーブル', 'FP を数えるときに、ほかのシステムが管理するテーブルとして分けます。ID か名前を入れます（正規表現）。例: ^M_CUSTOMER'
                DaysPerMonth = '1 人月の日数', '空欄なら、20 日で計算します。'
                Summary = '画面には合計だけを出す', '画面や帳票ごとの一覧の代わりに、合計の工数や FP を出します。'
                Actuals = '実績の工数（CSV）', '入れると、係数表の難易度ごとに、実績の平均を出します。「ID」か「名前」の列と、「工数」の列が要ります。'
                OutCoefficients = '実績で直した係数表の保存先', '「実績の工数」と一緒に使います。次の見積もりで、係数表としてそのまま使えます。'
            }
        }
        @{
            Id = 'Estimate'; Label = '見積書を検算する'; Group = '見積もり・進捗'; Tool = 'Test-ExcelEstimate.ps1'
            Summary = '見積書の計算の間違い（合計に入っていない行、手で入れた合計、まわりと違う数式など）を見つけます。'
            Image = 'test-excelestimate.png'
            Main = @('Path', 'OutXlsx')
            Labels = @{ Path = '見積書のファイル・フォルダ'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部調べます。いくつでも入れられます。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '見積書の検算'; Keywords = '見積書 検算 合計 単価 手入力 換算 日数'
            Details = @{
                Check = '確かめる項目', '選ばなければ、全部です。Sum は合計の範囲、Total は手入力の合計、Formula は周りと違う数式、TextNumber は文字になった数字、Conversion は人日と人月の換算、UnitPrice は単価、Rounding は端数の処理、Error はエラー値です。'
                TotalLabel = '合計の行の見出し', 'ふだんは空欄のままにします。「合計」「小計」「計」などではない見出しのときに入れます（正規表現）。'
                RoleHeader = '要員の列の見出し', 'ふだんは空欄のままにします。「要員」「ランク」「担当」などではない見出しのときに入れます（正規表現）。'
            }
        }
        @{
            Id = 'WbsDraft'; Label = 'WBS の下書きを作る'; Group = '見積もり・進捗'; Tool = 'New-WbsDraft.ps1'; NoticeSheet = $false
            Summary = '設計書の規模から工数を見積もって、担当者と予定日まで入れた WBS の下書きを作ります。'
            Image = 'new-wbsdraft.png'
            Main = @('Path', 'Start', 'Members', 'Holidays', 'OutXlsx')
            Labels = @{ Path = '設計書のフォルダ'; Start = '開始日'; Members = '担当者'; Holidays = '休日の CSV'; OutXlsx = 'WBS の保存先' }
            Notes = @{
                Path = '設計書をまとめて入れます。いくつでも入れられます。'
                Start = '日付の左にチェックを入れないと、今日から始めます。土日・休日なら、次の営業日からにします。'
                Members = 'カンマで区切って入れます（例: 佐藤, 鈴木:50%）。ほかの仕事と兼ねる人には、:50% のように割合を付けます。空欄でもかまいません。'
                Holidays = '無くてもかまいません。1 列目に日付を書いた CSV です。内閣府の「国民の祝日」の CSV も、そのまま使えます。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = 'WBS'; Keywords = 'WBS 計画 スケジュール 日程 工数 見積もり 担当 テスト レビュー 休日 単体 土日 工程 製造 詳細設計 配分'
            Details = @{
                GroupBy = 'まとめ方', '選ばなければ Phase（工程ごと）です。Function は、機能ごとにまとめます。'
                Baseline = '前の版の設計書のフォルダ', '改修のときに入れます。新しい機能と変わった機能だけを WBS にします。'
                Phases = '工程の配分（CSV）', 'ふだんは空欄のままにします。工程や割合を変えるときに、ツールの wbs フォルダの「工程の配分.csv」を写して直したものを入れます。'
                BundleBelow = '小さいタスクをまとめる日数', '空欄なら、1 人日に満たない機能を、合わせて 1 人日以上になるようにまとめます。0 を入れると、まとめません。'
                CommonTasks = '共通のタスク（CSV）', '会議や環境の準備なども WBS に入れます。ツールの wbs フォルダの「共通のタスク_ひな形.csv」を写して書きます。'
                Gantt = 'ガントチャートを付ける', 'チェックを入れると、右に日付の列が並び、予定と実績のバーが出ます。'
            }
        }
        @{
            Id = 'Progress'; Label = '進捗を見る（遅延・EVM）'; Group = '見積もり・進捗'; Tool = 'Measure-Progress.ps1'
            Summary = 'WBS から、遅れているタスクと、進み具合の指標（PV・EV・SPI）を出します。'
            Image = 'measure-progress.png'
            Main = @('Path', 'AsOf', 'Holidays', 'OutXlsx')
            Labels = @{ Path = 'WBS のファイル・フォルダ'; AsOf = '基準日'; Holidays = '休日の CSV'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'Excel か CSV の WBS を入れます。いくつでも入れられます。'
                AsOf = 'この日の時点の遅れを見ます。日付の左にチェックを入れないと、今日で見ます。'
                Holidays = '無くてもかまいません。1 列目に日付を書いた CSV です。内閣府の「国民の祝日」の CSV も、そのまま使えます。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '進捗'; Keywords = 'WBS 遅延 EVM SPI ガントチャート 営業日'
            Details = @{
                SheetNamePattern = 'WBS のシートの名前', 'ブックに WBS の表がいくつもあるときに入れます（正規表現）。'
                Headers = 'WBS の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの progress フォルダの「WBSの見出し.csv」を写して直したものを入れます。'
                FillTemplate = '遅延リカバリ計画のひな形', 'docs の schedule-recovery フォルダのひな形を入れると、遅れの状況を書き込んだ計画書を作ります。'
                OutFile = '遅延リカバリ計画の保存先', '「遅延リカバリ計画のひな形」と一緒に入れます。すでにあるファイルには書きません。'
                OutGantt = '進捗管理票の保存先', '入れると、ガントチャートの付いた進捗管理票も作ります。すでにあるファイルには書きません。'
                Exclude = '読まないファイル・フォルダ', 'WBS のフォルダに、関係のないファイルもあるときに入れます。'
            }
        }
        @{
            Id = 'Gantt'; Label = 'ガントチャートの進捗管理票を作る'; Group = '見積もり・進捗'; Tool = 'Measure-Progress.ps1'; NoticeSheet = $false
            Summary = 'WBS から、ガントチャートの付いた進捗管理票（Excel）を作ります。実績を入れると、バーと状態がその場で変わります。'
            Image = 'measure-progress-gantt.png'
            Main = @('Path', 'Holidays', 'GanttUnit', 'OutGantt')
            Labels = @{ Path = 'WBS のファイル'; Holidays = '休日の CSV'; GanttUnit = '日付の列の単位'; OutGantt = '進捗管理票の保存先' }
            Notes = @{
                Path = 'Excel か CSV の WBS を入れます。'
                Holidays = '無くてもかまいません。1 列目に日付を書いた CSV です。内閣府の「国民の祝日」の CSV も、そのまま使えます。'
                GanttUnit = 'Day は 1 日ごと、Week は 1 週間ごとの列にします。Auto か空欄なら、期間の長さで決めます。'
                OutGantt = '入れた実績を消さないように、同じ名前のファイルがあると、作らずに止まります。'
            }
            Hide = @('OutXlsx', 'FillTemplate', 'OutFile')
            Required = @('Path'); Output = @('OutGantt'); OutputName = '進捗管理票'; Keywords = 'ガントチャート 進捗管理票 WBS バー 線表 スケジュール 予定 進捗率 遅延'
            Details = @{
                AsOf = '基準日', 'この日の時点の遅れを見ます。日付の左にチェックを入れないと、今日で見ます。'
                SheetNamePattern = 'WBS のシートの名前', 'ブックに WBS の表がいくつもあるときに入れます（正規表現）。'
                Headers = 'WBS の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの progress フォルダの「WBSの見出し.csv」を写して直したものを入れます。'
                Exclude = '読まないファイル・フォルダ', 'WBS のフォルダに、関係のないファイルもあるときに入れます。'
            }
        }
        @{
            Id = 'Effort'; Label = '工数の実績を集計する'; Group = '見積もり・進捗'; Tool = 'Measure-Effort.ps1'
            Summary = '日報や工数実績表の工数を、タスク・担当者・週ごとに集計します。予定より多くかかっているタスクも分かります。'
            Image = 'measure-effort.png'
            Main = @('Path', 'Wbs', 'AsOf', 'OutXlsx')
            Labels = @{ Path = '工数実績のファイル・フォルダ'; Wbs = 'WBS'; AsOf = '集計する日'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'Excel か CSV の日報・工数実績表を入れます。いくつでも入れられます。'
                Wbs = '無くてもかまいません。入れると、予定の工数と比べます。'
                AsOf = 'この日までの分を集計します。日付の左にチェックを入れないと、今日までです。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '工数'; Keywords = '工数 日報 CPI WBS 予定工数'
            Details = @{
                Unit = '工数の単位', '選ばなければ、人日です。WBS の予定工数も、この単位で読みます。'
                Tolerance = '知らせる超過の割合', '空欄なら 0.1 です（予定の工数を 1 割より多く超えそうなタスクを知らせます）。'
                Headers = '工数実績の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの progress フォルダの「工数実績の見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'Actions'; Label = '議事録から宿題を抜き出す'; Group = '見積もり・進捗'; Tool = 'Export-ActionItems.ps1'
            Summary = '議事録（Word・Excel・テキスト）から、宿題（担当・期限）と決定事項を抜き出して、一覧にします。'
            Image = 'export-actionitems.png'
            Main = @('Path', 'OutXlsx', 'OutCsv')
            Labels = @{ Path = '議事録のファイル・フォルダ'; OutXlsx = '結果の保存先'; OutCsv = '課題管理表の CSV の保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部読みます。いくつでも入れられます。'
                OutXlsx = ''
                OutCsv = '入れると、宿題を CSV にも保存します。「週次報告を作る」の課題管理表に使えます。'
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '議事録の宿題'; Keywords = '議事録 宿題 課題 課題管理表'
        }
        @{
            Id = 'Weekly'; Label = '週次報告を作る'; Group = '見積もり・進捗'; Tool = 'New-WeeklyReport.ps1'; NoticeSheet = $false
            Summary = 'WBS・指摘管理表・障害管理表などから、週次報告を作ります。メールに貼れる文章と Excel ができます。'
            Image = 'new-weeklyreport.png'
            Main = @('Config', 'Wbs', 'Findings', 'BugList', 'AsOf', 'OutDir')
            Labels = @{ Config = '週次報告の設定'; Wbs = 'WBS'; Findings = '指摘管理表'; BugList = '障害管理表'; AsOf = '報告の基準日'; OutDir = '報告の保存先のフォルダ' }
            Notes = @{
                Config = '設定ファイル（CSV）か、それを置いたフォルダを入れます。設定に書いてあるものは、下の欄に入れなくてかまいません。ひな形は、ツールの weekly-report フォルダにあります。'
                Wbs = '入れると、進み具合と遅れを報告に入れます。'
                Findings = '入れると、レビューの指摘の状況を報告に入れます。'
                BugList = '入れると、障害の状況を報告に入れます。'
                AsOf = '日付の左にチェックを入れないと、設定に書いた基準日か、今日で作ります。'
                OutDir = '報告の Excel と文章を保存します。空欄なら、設定に書いた出力先に保存します。'
            }
            Open = @('OutDir'); Keywords = '週報 報告 工数実績 担当者 課題管理表'
            Details = @{
                IssueList = '課題管理表', '入れると、課題や QA の状況を報告に入れます。'
                EffortLog = '工数実績', '入れると、今週と累計の工数や、予定を超えそうなタスクを報告に入れます。'
                Unit = 'WBS の予定工数の単位', '選ばなければ、人日です。'
                Since = '今週の始まりの日', '日付の左にチェックを入れないと、報告の基準日までの 7 日間を「今週」にします。'
                Title = '報告のタイトル', '空欄なら「週次報告」です。ファイルの名前にも使います。'
                HistoryCsv = '毎週の数字を残す CSV', '毎週同じファイルを入れると、前回との違いと、推移のグラフが出ます。無ければ、新しく作ります。'
            }
        }

        # ---------------------------------------------------------------- 品質の集計・分析
        @{
            Id = 'ReviewQuality'; Label = 'レビューの指摘を集計する'; Group = '品質の集計・分析'; Tool = 'Measure-ReviewQuality.ps1'
            Summary = 'レビューの指摘を設計書ごとに集計して、残っている指摘や期限切れ、指摘が多すぎる・少なすぎる設計書を見つけます。'
            Image = 'measure-reviewquality.png'
            Main = @('Path', 'DesignPath', 'ReviewLog', 'OutXlsx')
            Labels = @{ Path = '指摘管理表のファイル・フォルダ'; DesignPath = '設計書のフォルダ'; ReviewLog = 'レビュー記録'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'Excel か CSV の指摘管理表を入れます。いくつでも入れられます。'
                DesignPath = '無くてもかまいません。入れると、設計書の規模に対する指摘の多さ（指摘密度）も出します。'
                ReviewLog = '無くてもかまいません。レビューの時間と人数の記録を入れると、ゾーン分析もします。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = 'レビューの集計'; Keywords = '指摘 密度 ゾーン分析 基準値 指摘件数 指摘密度 指摘管理表 未完了'
            Details = @{
                SizeCsv = '設計書ごとの規模（CSV）', '入れると、ページ数などに対する指摘の多さを出します。「ファイル」と「ページ数」などの列を読みます。'
                Limits = '基準値（CSV）', '空欄なら、例の数値と比べます。自社の基準値の CSV があれば入れてください。'
                Headers = '指摘管理表の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの review-quality フォルダの「指摘管理表の見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'TestQuality'; Label = 'テストの品質を見る（密度・収束）'; Group = '品質の集計・分析'; Tool = 'Measure-TestQuality.ps1'
            Summary = '機能ごとのテストとバグの多さ、テストの進み具合、バグが出尽くしてきたか（収束）を見ます。'
            Image = 'measure-testquality.png'
            Main = @('Path', 'BugList', 'DesignPath', 'OutXlsx')
            Labels = @{ Path = 'テスト仕様書のファイル・フォルダ'; BugList = '障害管理表'; DesignPath = '設計書のフォルダ'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'Excel か CSV のテスト仕様書を入れます。いくつでも入れられます。'
                BugList = '無くてもかまいません。空欄なら、テストの進み具合だけを出します。'
                DesignPath = '無くてもかまいません。入れると、規模に対するテストとバグの多さ（密度）も出します。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = 'テストの品質'; Keywords = 'バグ 収束 密度 仕様書 信頼度成長曲線 消化 障害管理表'
            Details = @{
                SizeCsv = '機能ごとの規模（CSV）', '入れると、規模に対するテストとバグの多さを出します。「機能」と「ステップ数」などの列を読みます。'
                DesignUnit = '規模の単位', '「設計書のフォルダ」を入れたときに使います。選ばなければ FP です。'
                FunctionKinds = '機能とみなす設計書', '「設計書のフォルダ」を入れたときに使います。空欄なら、画面・IF・帳票・バッチの設計書を機能とみなします。'
                Limits = '基準値（CSV）', '空欄なら、例の数値と比べます。自社の基準値の CSV があれば入れてください。'
                Headers = '仕様書・障害管理表の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの test-quality フォルダの「見出し.csv」を写して直したものを入れます。'
                ConvergenceRate = '収束とみなす割合', '空欄なら 0.9 です。出そうなバグの 9 割が見つかったら、収束とみなします。'
                MinBugs = '収束を決めるのに要るバグの数', '空欄なら 10 件です。これより少ないうちは「まだ判定できない」とします。'
                MinProgress = '収束を決めるのに要る消化率', '空欄なら 0.5 です。テストが半分終わるまでは「まだ判定できない」とします。'
                RecentDays = '新しいバグを数える日数', '空欄なら、最近の 7 日間と、その前の 7 日間を比べます。'
            }
        }
        @{
            Id = 'DefectRemoval'; Label = '工程ごとの摘出を見る'; Group = '品質の集計・分析'; Tool = 'Measure-DefectRemoval.ps1'
            Summary = 'バグとレビューの指摘が、どの工程で入り、どの工程で見つかったかを表にします。工程ごとの摘出率も出します。'
            Image = 'measure-defectremoval.png'
            Main = @('BugList', 'Findings', 'OutXlsx')
            Labels = @{ BugList = '障害管理表'; Findings = '指摘管理表'; OutXlsx = '結果の保存先' }
            Notes = @{
                BugList = '「混入工程」「摘出工程」の列がある障害管理表を入れます。いくつでも入れられます。'
                Findings = '無くてもかまいません。入れると、レビューで見つけた分も数えます。'
                OutXlsx = ''
            }
            Required = @('BugList'); Output = @('OutXlsx'); OutputName = '工程別の摘出'; Keywords = '摘出率 流出 工程 摘出工程 混入工程'
            Details = @{
                Headers = '障害管理表の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの test-quality フォルダの「見出し.csv」を写して直したものを入れます。'
                FindingHeaders = '指摘管理表の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの review-quality フォルダの「指摘管理表の見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'ReviewEffect'; Label = 'レビューの効き目を見る'; Group = '品質の集計・分析'; Tool = 'Measure-ReviewEffectiveness.ps1'
            Summary = 'レビューの指摘と、あとで見つかったバグを設計書ごとに比べて、レビューで見逃した設計書を見つけます。'
            Image = 'measure-revieweffectiveness.png'
            Main = @('Findings', 'BugList', 'DesignPath', 'OutXlsx')
            Labels = @{ Findings = '指摘管理表'; BugList = '障害管理表'; DesignPath = '設計書のフォルダ'; OutXlsx = '結果の保存先' }
            Notes = @{
                Findings = 'レビューの指摘管理表を入れます。いくつでも入れられます。'
                BugList = '「障害内容」「混入工程」と、「機能」か「設計書」の列がある障害管理表を入れます。'
                DesignPath = '無くてもかまいません。入れると、設計書の規模に対する指摘とバグの多さも出します。'
                OutXlsx = ''
            }
            Kinds = @{ ReviewLog = 'Path' }; Output = @('OutXlsx'); OutputName = 'レビューの効き目'; Keywords = 'レビュー 見逃し 摘出率 設計工程'
            Details = @{
                SizeCsv = '設計書のページ数（CSV）', '「設計書のフォルダ」の代わりに使います。ページ数などに対する指摘とバグの多さを出します。'
                ReviewLog = 'レビュー記録', '入れると、レビューしていない設計書も分かります。'
                Limits = '指摘の多さの基準値（CSV）', '空欄なら、例の数値と比べます。自社の基準値の CSV があれば入れてください。'
                DesignPhases = '設計とみなす工程', '空欄なら、要件定義・基本設計・詳細設計です。'
                Headers = '障害管理表の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの test-quality フォルダの「見出し.csv」を写して直したものを入れます。'
            }
        }
        @{
            Id = 'AiVsHuman'; Label = 'AI と人の指摘を突き合わせる'; Group = '品質の集計・分析'; Tool = 'Compare-ReviewFindings.ps1'
            Summary = 'AI のレビューと人のレビューの指摘を比べて、同じ指摘と、片方だけの指摘を分けます。観点表の見直し案も出します。'
            Image = 'compare-reviewfindings.png'
            Main = @('AiPath', 'HumanPath', 'OutXlsx')
            Labels = @{ AiPath = 'AI のレビュー結果'; HumanPath = '人の指摘管理表'; OutXlsx = '結果の保存先' }
            Notes = @{
                AiPath = '「AI（Copilot）にレビューさせる」で作ったレビュー結果を入れます。'
                HumanPath = '人がレビューしたときの指摘管理表（Excel か CSV）を入れます。'
                OutXlsx = ''
            }
            Output = @('OutXlsx'); OutputName = 'AIと人の指摘'; Keywords = 'AI Copilot 一致率'
            Details = @{
                RowTolerance = '近い場所とみなす行の差', '空欄なら、2 行までの違いは近い場所とみなします。'
                MinSimilarity = '似ているとみなす度合い', '場所の違う指摘を比べるときに使います。空欄なら 0.35 です。1 に近いほど、よく似たものだけを同じとみなします。'
                Headers = '指摘管理表の見出し（CSV）', 'ふだんは空欄のままにします。見出しの名前が違って読めないときに、ツールの review-quality フォルダの「指摘管理表の見出し.csv」を写して直したものを入れます。'
                Checklist = 'AI レビューの観点表', '空欄なら、用意してある詳細設計の観点表を使います。'
                MinAiOnly = 'AI だけの指摘の数', 'AI だけの指摘がこの数以上ある観点を、見直す案として出します。空欄なら 2 件です。'
            }
        }
        @{
            Id = 'CodeSize'; Label = 'ソースコードの規模を数える'; Group = '品質の集計・分析'; Tool = 'Measure-CodeSize.ps1'
            Summary = 'ソースコードの行数（ステップ数）を、機能ごとに数えます。'
            Image = 'measure-codesize.png'
            Main = @('Path', 'Baseline', 'OutXlsx')
            Labels = @{ Path = 'ソースコードのフォルダ'; Baseline = '前の版のソースコード'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'このフォルダのすぐ下のフォルダを 1 つの機能とみなして、まとめて数えます。'
                Baseline = '無くてもかまいません。前の版のフォルダを入れると、足した行・直した行・消した行の数も出します。'
                OutXlsx = ''
            }
            Output = @('OutXlsx'); OutputName = 'ソースコードの規模'; Keywords = 'KLOC ステップ数 修正 削除 新規'
            Details = @{
                GroupBy = 'まとめ方', '選ばなければ Folder（フォルダごと）です。File は、ファイルごとに数えます。'
                Depth = 'まとめるフォルダの深さ', '空欄なら 1 です（すぐ下のフォルダごと）。2 にすると、もう 1 つ下のフォルダごとにまとめます。'
                Exclude = '除くフォルダの名前', 'ふだんは空欄のままにします（bin・obj・node_modules などを除きます）。入れると、入れた名前のフォルダだけを除きます。'
            }
        }

        # ---------------------------------------------------------------- 品質会議・基準値
        @{
            Id = 'Quality'; Label = '品質評価を作る'; Group = '品質会議・基準値'; Tool = 'New-QualityReport.ps1'; NoticeSheet = $false
            Summary = 'レビューやテストの集計をまとめて行い、工程の完了判定に使う品質評価のブックを作ります。指標ごとに ○△× が付きます。'
            Image = 'new-qualityreport.png'
            Main = @('Config', 'OutDir', 'AsOf')
            Labels = @{ Config = '品質評価の設定'; OutDir = '品質評価の保存先のフォルダ'; AsOf = '評価の時点' }
            Notes = @{
                Config = '設定ファイル（CSV）か、それを置いたフォルダを入れます。ひな形は、ツールの quality-report フォルダにあります。'
                OutDir = '空欄なら、設定に書いた出力先に保存します。'
                AsOf = '日付の左にチェックを入れないと、今日の時点で評価します。'
            }
            Open = @('OutDir'); Keywords = '品質評価 工程完了判定 実績 整合性 網羅'
            Details = @{
                DesignPath = '設計書のフォルダ', '設計書の食い違いやテストの漏れを確かめ、規模も数えます。'
                BasicDesign = '基本設計書のフォルダ', 'ふだんは空欄のままにします。ファイルの名前から基本設計書と分からないときに入れます。'
                Findings = '指摘管理表', 'レビューの指摘の数や多さを評価します。'
                AiReview = 'AI のレビュー結果', '「AI（Copilot）にレビューさせる」で作ったレビュー結果です。人の指摘と比べます。'
                ReviewLog = 'レビュー記録', 'レビューにかけた時間が足りているかも評価します。'
                PageCsv = '設計書のページ数（CSV）', '入れると、指摘の多さをページ数に対して出します。空欄なら、設計書から数えた規模に対して出します。'
                TestPath = 'テスト仕様書', 'テストの数や進み具合を評価します。'
                BugList = '障害管理表', 'バグの数や多さを評価します。'
                Requirement = '要件一覧', '設計とテストのある要件の割合を出します。設計書とテスト仕様書も入れてください。'
                SizeCsv = '機能ごとの規模（CSV）', '入れると、ステップ数などに対するテストとバグの多さを出します。「ソースコードの規模を数える」の CSV を使えます。'
                ReviewLimits = 'レビューの基準値（CSV）', '空欄なら、例の数値と比べます。自社の基準値の CSV があれば入れてください。'
                TestLimits = 'テストの基準値（CSV）', '空欄なら、例の数値と比べます。自社の基準値の CSV があれば入れてください。'
                Criteria = '○△× の決め方（CSV）', 'ふだんは空欄のままにします。○△× の決め方を変えるときに、ツールの quality-report フォルダの「判定基準.csv」を写して直したものを入れます。'
                HistoryCsv = '実績を残す CSV', '毎回同じファイルを入れると、前回との違いと推移が出ます。無ければ、新しく作ります。'
                Project = '案件の名前', '実績を残す CSV に書く名前です。空欄なら、保存先のフォルダの名前から決めます。'
                Title = '品質評価の名前', '空欄なら「品質評価」です。ファイルの名前に使います。'
            }
        }
        @{
            Id = 'Analysis'; Label = '品質評価の定性分析を書く（Copilot）'; Group = '品質会議・基準値'; Tool = 'Invoke-QualityAnalysis.ps1'; NoticeSheet = $false
            Summary = '品質評価の × と △ の原因と対策の下書きを、Copilot に書かせます。「PowerShell の画面で実行」を押し、案内に沿って進めてください。'
            Image = 'invoke-qualityanalysis.png'
            Main = @('Path')
            Labels = @{ Path = '品質評価のブック' }
            Notes = @{
                Path = '「品質評価を作る」で作ったブックを入れます。このブックに書き込みます。フォルダを入れると、いちばん新しいものを使います。'
            }
            Kinds = @{ Path = 'Path' }; Open = @('Path'); Console = $true; Keywords = 'Copilot 定性分析 ブック 指標'
            Details = @{
                PromptOnly = '依頼の文のファイルだけを作る', 'ふだんは外したままにします。コピーと貼り付けを自動でできないパソコンで使います。'
                ImportOnly = '保存した回答をブックに書き込む', 'Copilot には送らず、「定性分析の回答.txt」で終わる名前のファイルに保存した回答を読みます。'
                Force = '記入済みのところも書き直す', 'チェックを入れないと、分析と対策をもう書いてある指標は変えません。'
                Previous = '前回の品質評価', '空欄なら、同じフォルダから前回のものを探します。前回の対策が効いたかも、Copilot に書いてもらいます。'
            }
        }
        @{
            Id = 'Limits'; Label = '品質の基準値を作る'; Group = '品質会議・基準値'; Tool = 'New-QualityLimits.ps1'
            Summary = '過去のプロジェクトの品質の実績から、社内の基準値（下限・上限）を作ります。'
            Image = 'new-qualitylimits.png'
            Main = @('Path', 'Method', 'OutCsv')
            Labels = @{ Path = '実績のファイル・フォルダ（CSV）'; Method = '求め方'; OutCsv = '基準値の CSV の保存先' }
            Notes = @{
                Path = '「指標」「分母」「値」の列がある CSV を入れます。いくつでも入れられます。'
                Method = '選ばなければ、Sigma（平均と標準偏差で決める）を使います。Percentile は、外れた値に引きずられにくい決め方です。'
                OutCsv = ''
            }
            Output = @('OutCsv'); OutputName = '基準値'; Keywords = '基準値 実績 CSV'
            Details = @{
                Sigma = 'Sigma のときの幅', '平均から標準偏差の何倍までを基準値にするかです。空欄なら 1 倍です。'
                Percentiles = 'Percentile のときの下限と上限', '空欄なら 25, 75 です。低いほうから 25% と 75% のところを、下限と上限にします。'
                MinSamples = '基準値にするのに要る実績の数', '空欄なら 3 件です。これより少ないものは参考にとどめ、基準値の CSV には書きません。'
            }
        }
    )
}
