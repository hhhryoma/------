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
#       Image        イメージ図（gui\images の PNG のファイル名）。書くと「イメージ図」のボタンを出し、「ツールの説明」でも見られる
#       Keywords     探すときの言葉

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
        }
        @{
            Id = 'Replace'; Label = '文字を置き換える（置換）'; Group = '設計書を作る・直す'; Tool = 'Replace-Excel.ps1'
            Summary = '複数の Excel の文字を、まとめて置き換えます。最初は「試しに実行」で、変わる箇所を確かめてください。'
            Image = 'replace-excel.png'
            Main = @('Pattern', 'Replacement', 'Path', 'SimpleMatch', 'ListPath', 'BackupDir', 'OutXlsx')
            Labels = @{ Pattern = '置き換える文字'; Replacement = '置き換えた後の文字'; Path = '対象のファイル・フォルダ'; SimpleMatch = '入れた文字をそのまま置き換える'; ListPath = '置換リスト（CSV）'; BackupDir = '書き換える前のファイルの保存先'; OutXlsx = '置き換えた箇所の一覧の保存先' }
            Notes = @{
                Pattern = '大文字と小文字は区別しません。置換リストを使うときは、空欄にします。'; Replacement = '空欄にすると、文字を消します。'
                Path = 'フォルダを入れると、中のフォルダも全部置き換えます。いくつでも入れられます。'
                SimpleMatch = 'ふだんはチェックを入れたままにします。外すと、正規表現で置き換えます（置き換えた後の文字を \L$0 にすると小文字、\U$0 にすると大文字になります）。'
                ListPath = 'いくつもの言葉を一度に置き換えるときに使います。「置換前」「置換後」の列がある CSV です。'
                BackupDir = 'フォルダを入れると、書き換える前のファイルをそこに残します。'; OutXlsx = ''
            }
            Required = @('Path'); Hide = @('Force'); Defaults = @{ SimpleMatch = $true }; Verbatim = @('Pattern', 'Replacement'); AllowEmpty = @('Replacement')
            Output = @('OutXlsx'); OutputName = '置換'
            WhatIf = $true; Confirm = 'ファイルの文字を置き換えます（元に戻せません）。よろしいですか？'; ConfirmArguments = @{ Force = $true }
            Keywords = '置換 一括 小文字 大文字 グラフ 図形 SmartArt コメント ヘッダー フッター 正規表現'
        }
        @{
            Id = 'Terms'; Label = '表記ゆれを見つける'; Group = '設計書を作る・直す'; Tool = 'Test-ExcelTerms.ps1'
            Summary = '「ユーザ」と「ユーザー」、「ＩＤ」と「ID」のような表記ゆれを見つけます。置換リストも作れば、「文字を置き換える」でまとめて直せます。'
            Image = 'test-excelterms.png'
            Main = @('Path', 'Glossary', 'IncludeWord', 'OutXlsx', 'OutCsv')
            Labels = @{ Path = '調べるファイル・フォルダ'; Glossary = '用語集（CSV）'; IncludeWord = 'Word の文書も調べる'; OutXlsx = '結果の保存先'; OutCsv = '置換リストの保存先（CSV）' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部調べます。いくつでも入れられます。'; Glossary = '無くてもかまいません。「正しい表記」「揺れ」の列がある CSV を入れると、その言葉も調べます。'
                IncludeWord = 'Word で見つかったものは、Word の置換（Ctrl+H）で直してください。'; OutXlsx = ''
                OutCsv = '入れると、置換リストを作ります。「文字を置き換える」の「置換リスト」に入れて使います。'
            }
            Required = @('Path'); Defaults = @{ IncludeWord = $true }
            Output = @('OutXlsx'); OutputName = '表記ゆれ'; Keywords = '用語 表記 用語集 CSV 自動 検出'
        }
        @{
            Id = 'Glossary'; Label = '用語集の下書きを作る'; Group = '設計書を作る・直す'; Tool = 'New-GlossaryDraft.ps1'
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
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '整合性チェック'; Keywords = 'CRUD 影響調査 参照 基本設計 詳細設計 カラム コード 画面遷移 ID 一覧 基本設計書 画面項目 項目 過不足 名前 場所'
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
        }
        @{
            Id = 'NewDoc'; Label = '雛形から設計書を作る'; Group = '設計書を作る・直す'; Tool = 'New-DesignDocument.ps1'; Set = 'Create'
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
            Id = 'AddSheet'; Label = '雛形のシートからシートを足す'; Group = '設計書を作る・直す'; Tool = 'New-DesignDocument.ps1'; Set = 'AddSheet'
            Summary = '一覧の 1 行ごとに、雛形のシートをコピーして、ブックにシートを足します。最初は「試しに実行」で確かめてください。'
            Image = 'new-designdocument-addsheet.png'
            Main = @('Book', 'TemplateSheet', 'List', 'SheetName')
            Labels = @{ Book = 'シートを足すブック'; TemplateSheet = '雛形のシートの名前'; List = '一覧'; SheetName = '足すシートの名前' }
            Notes = @{
                Book = '雛形のシートが入っているブックです。このブックを書き換えます。'
                TemplateSheet = 'コピーするシートの名前です。埋めたいところに {{テーブルID}} のように書いておきます。非表示のシートでもかまいません。'
                List = 'テーブル一覧などの Excel か CSV です。{{ }} の中と同じ見出しの列を読みます。'
                SheetName = '例: {{テーブルID}}。一覧の見出しを {{ }} で囲んで入れます。'
            }
            Open = @('Book'); WhatIf = $true; Confirm = 'ブックにシートを足して上書きします。よろしいですか？'; Keywords = '雛形 シート'
        }
        @{
            Id = 'Bump'; Label = '版を上げる'; Group = '設計書を作る・直す'; Tool = 'New-DesignDocument.ps1'; Set = 'Bump'
            Summary = '設計書の表紙の版数・更新日と、改訂履歴、ファイル名を、まとめて新しい版にします。最初は「試しに実行」で、変わるところを確かめてください。'
            Image = 'new-designdocument-bump.png'
            Main = @('Path', 'CompareWith', 'Description', 'Version')
            Labels = @{ Path = '版を上げる設計書'; CompareWith = '前の版'; Description = '改訂内容'; Version = '新しい版数' }
            Notes = @{
                Path = 'フォルダも入れられます。いくつでも入れられます。'; CompareWith = '前の版のファイルかフォルダを入れると、変わったところを調べて、改訂内容を自動で書きます。'
                Description = '「前の版」を入れないときは、必ず入れます。'; Version = '空欄なら、1 つ上げます（1.0 → 1.1）。'
            }
            Fixed = @{ Bump = $true }; Hide = @('Bump'); WhatIf = $true; Confirm = '設計書の表紙・改訂履歴・ファイル名を書き換えます。よろしいですか？'; Keywords = '版数 改訂履歴 差分 改訂内容 指定'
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
        }
        @{
            Id = 'Diagram'; Label = '画面遷移図・ER 図を作る'; Group = '設計書を作る・直す'; Tool = 'Export-DesignDiagram.ps1'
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
        }

        # ---------------------------------------------------------------- 変わったところを見る
        @{
            Id = 'Compare'; Label = '2 つを比べる（差分）'; Group = '変わったところを見る'; Tool = 'Compare-Excel.ps1'; Set = 'Pair'
            Summary = '2 つの Excel や Word を比べ、変わったところに色を付けた画面を開きます。差分の一覧も作ります。フォルダどうしも比べられます。'
            Image = 'compare-excel.png'
            Main = @('Old', 'New', 'OutHtml', 'OutXlsx')
            Labels = @{ Old = '旧（変更前）のファイル・フォルダ'; New = '新（変更後）のファイル・フォルダ'; OutHtml = '差分の画面の保存先'; OutXlsx = '差分の一覧の保存先' }
            Notes = @{ Old = '前の版を入れます。'; New = '新しい版を入れます。フォルダどうしなら、同じ名前のファイルを比べます（版数だけが違う名前も、同じものとして比べます）。'; OutHtml = 'ブラウザーで開きます。'; OutXlsx = '' }
            Output = @('OutHtml', 'OutXlsx'); OutputName = '差分'; Keywords = '差分 比較 diff ブック スクリーンショット 図形 ブラウザー HTML 文書 シート 方眼 色付け 画面レイアウト 移動 保存'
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
            Required = @('Path', 'OutDir'); Hide = @('TextConv'); Open = @('OutDir'); Keywords = 'Markdown テキスト git Word ワード Copilot AI 差分'
        }

        # ---------------------------------------------------------------- レビュー・提出
        @{
            Id = 'Check'; Label = '提出前チェック'; Group = 'レビュー・提出'; Tool = 'Test-ExcelDeliverable.ps1'
            Summary = '体裁の乱れ・消し忘れ・個人名・印刷のはみ出しなど、出す前に直すところを見つけます。「直す」を選ばなければ、ファイルは変えません。'
            Image = 'test-exceldeliverable.png'
            Main = @('Path', 'Fix', 'BackupDir', 'OutXlsx')
            Labels = @{ Path = 'チェックするファイル・フォルダ'; Fix = '機械で直せる指摘を直す（ファイルを書き換える）'; BackupDir = '書き換える前のファイルの保存先'; OutXlsx = '結果の保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部調べます。いくつでも入れられます。'
                Fix = 'ファイルに残った作成者の名前や、開いたときの表示などを直します。先にチェックを外したまま実行して、指摘を見てください。'
                BackupDir = '「直す」を選んだときに、書き換える前のファイルをこのフォルダに残します。'; OutXlsx = ''
            }
            Output = @('OutXlsx'); OutputName = '提出前チェック'
            Confirm = '機械で直せる指摘を直します（ファイルを書き換えます）。よろしいですか？'; ConfirmWhen = 'Fix'; Keywords = '提出 納品 チェック 個人情報 情報漏れ 版数 スクリーンショット 変更履歴 コメント 隠し文字 プロパティ Word 機械 指摘 縦横比 拡大 表示 状態'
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
                BackupDir = 'フォルダを入れると、書き換える前のファイルをそこに残します。'
            }
            WhatIf = $true; Confirm = 'ファイルの表示の状態を書き換えます。よろしいですか？'; Keywords = '体裁 A1 倍率'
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
        }
        @{
            Id = 'Merge'; Label = '1 つの Excel にまとめる'; Group = 'レビュー・提出'; Tool = 'Merge-Excel.ps1'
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
            Labels = @{ Path = 'つなげるファイル・フォルダ'; OutXlsx = 'つなげた表の保存先'; Header = 'つなげる表の見出し'; SheetNameExclude = '読まないシートの名前'; SkipHiddenSheets = '非表示のシートを読まない' }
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
        }
        @{
            Id = 'Pdf'; Label = 'PDF にする'; Group = 'レビュー・提出'; Tool = 'Export-ExcelToPdf.ps1'
            Summary = 'フォルダの中の Excel を、まとめて PDF にします。Excel の入ったパソコンで使います。'
            Image = 'export-exceltopdf.png'
            Main = @('Path', 'OutputRoot', 'PerSheet', 'FitToWidth')
            Labels = @{ Path = 'Excel のファイル・フォルダ'; OutputRoot = 'PDF の保存先のフォルダ'; PerSheet = 'シートごとに PDF にする'; FitToWidth = '横 1 ページに収める' }
            Notes = @{
                Path = 'ファイルかフォルダを、1 つだけ入れます。フォルダなら、中のフォルダも全部 PDF にします。'
                OutputRoot = '空欄なら、元のファイルと同じ場所に保存します。'
                PerSheet = 'チェックを入れないと、1 つのブックを 1 つの PDF にします。'
                FitToWidth = '横にはみ出して、ページが分かれるときにチェックを入れます。少し時間がかかります。'
            }
            Open = @('OutputRoot', 'Path'); Keywords = 'PDF 印刷'
        }
        @{
            Id = 'Register'; Label = '成果物一覧を作る'; Group = 'レビュー・提出'; Tool = 'New-DocumentRegister.ps1'
            Summary = '成果物の表紙と改訂履歴から、文書番号・版数・更新日などの一覧を作ります。古い版や、版数の食い違いも見つけます。'
            Image = 'new-documentregister.png'
            Main = @('Path', 'Planned', 'OutXlsx')
            Labels = @{ Path = '成果物のフォルダ'; Planned = '成果物の予定'; Previous = '前回の成果物一覧（前回からの変化を見るとき）'; Findings = '指摘管理表（未完了の指摘を数えるとき）'; OutXlsx = '成果物一覧の保存先' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部読みます。いくつでも入れられます。'
                Planned = '無くてもかまいません。成果物の名前と予定日を書いた Excel か CSV を入れると、まだ出していないものも見つけます。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '成果物一覧'; Keywords = '納品物 納品 成果物 一覧 台帳 版数 未提出 前回 変化 指摘 予定 文書名 未完了'
        }

        # ---------------------------------------------------------------- テスト
        @{
            Id = 'TestDraft'; Label = 'テスト仕様書の下書きを作る'; Group = 'テスト'; Tool = 'New-TestSpecDraft.ps1'
            Summary = '画面設計書の必須・桁数・入力チェック・イベントから、テスト仕様書の下書きを作ります。'
            Image = 'new-testspecdraft.png'
            Main = @('DesignPath', 'Screen', 'OutXlsx')
            Labels = @{ DesignPath = '設計書のファイル・フォルダ'; Screen = '画面 ID'; OutXlsx = '下書きの保存先' }
            Notes = @{
                DesignPath = '画面設計書を入れます。コード定義書とメッセージ一覧も一緒に入れると、期待結果にメッセージの文言まで書きます。'
                Screen = '空欄なら、すべての画面の分を作ります。選ぶときは、カンマで区切って入れます（例: SCR001, SCR002）。'; OutXlsx = '同じ名前のファイルがあると、作らずに止まります。'
            }
            Output = @('OutXlsx'); OutputName = 'テスト仕様書の下書き'; Keywords = 'テストケース 単体テスト コード値 メッセージ 期待結果 文言'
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
        }

        # ---------------------------------------------------------------- 見積もり・進捗
        @{
            Id = 'Size'; Label = '規模を見積もる'; Group = '見積もり・進捗'; Tool = 'Measure-DesignSize.ps1'
            Summary = '設計書から画面・テーブルなどの数を数えて、規模（FP）と工数の目安を出します。'
            Image = 'measure-designsize.png'
            Main = @('Path', 'Baseline', 'OutXlsx')
            Labels = @{ Path = '設計書のフォルダ'; Baseline = '前の版の設計書'; OutXlsx = '結果の保存先'; OutCoefficients = '実績で直した係数表の保存先（CSV）' }
            Notes = @{
                Path = 'フォルダを入れると、中のフォルダも全部読みます。いくつでも入れられます。'
                Baseline = '無くてもかまいません。入れると、前の版から変わった分の規模も出します。'
                OutXlsx = ''
            }
            Required = @('Path'); Output = @('OutXlsx'); OutputName = '規模'; Keywords = '見積もり FP 工数 IF NESMA 係数表'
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
        }
        @{
            Id = 'WbsDraft'; Label = 'WBS の下書きを作る'; Group = '見積もり・進捗'; Tool = 'New-WbsDraft.ps1'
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
        }
        @{
            Id = 'Gantt'; Label = 'ガントチャートの進捗管理票を作る'; Group = '見積もり・進捗'; Tool = 'Measure-Progress.ps1'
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
            Id = 'Weekly'; Label = '週次報告を作る'; Group = '見積もり・進捗'; Tool = 'New-WeeklyReport.ps1'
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
        }

        # ---------------------------------------------------------------- 品質会議・基準値
        @{
            Id = 'Quality'; Label = '品質評価を作る'; Group = '品質会議・基準値'; Tool = 'New-QualityReport.ps1'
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
        }
        @{
            Id = 'Analysis'; Label = '品質評価の定性分析を書く（Copilot）'; Group = '品質会議・基準値'; Tool = 'Invoke-QualityAnalysis.ps1'
            Summary = '品質評価の × と △ の原因と対策の下書きを、Copilot に書かせます。「PowerShell の画面で実行」を押し、案内に沿って進めてください。'
            Image = 'invoke-qualityanalysis.png'
            Main = @('Path')
            Labels = @{ Path = '品質評価のブック' }
            Notes = @{
                Path = '「品質評価を作る」で作ったブックを入れます。このブックに書き込みます。フォルダを入れると、いちばん新しいものを使います。'
            }
            Kinds = @{ Path = 'Path' }; Open = @('Path'); Console = $true; Keywords = 'Copilot 定性分析 ブック 指標'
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
        }
    )
}
