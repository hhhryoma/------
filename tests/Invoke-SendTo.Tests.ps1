#     Invoke-SendTo.ps1・Install-SendTo.ps1 のテスト（右クリックの「送る」から使う）

$SendTo = Join-Path $script:ToolsDir 'Invoke-SendTo.ps1'
$InstallSendTo = Join-Path $script:ToolsDir 'Install-SendTo.ps1'

function Invoke-SendTo {
    param([hashtable] $Options, [string[]] $Paths)
    $null = & $SendTo @Options -NoOpen -NoPause @Paths 6>$null
}

function Get-ResultFiles {
    param([string] $Dir)
    return , @(Get-ChildItem -LiteralPath $Dir -Filter '*.xlsx' -File | ForEach-Object { $_.FullName })
}

function Get-SheetValues {
    #     結果のブックの 1 シート目の値を、行ごとに | でつないだ文字列の配列にする
    param([string] $Path)
    $sheet = Read-XlsxSheet $Path
    return , @($sheet.Rows.Keys | Sort-Object | ForEach-Object {
            $row = $sheet.Rows[$_]
            (@($row.Keys | Sort-Object { $_.Length }, { $_ } | ForEach-Object { $row[$_] }) -join '|')
        })
}

function New-VersionBook {
    param([string] $Path, [string] $Name)
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -Force -DisableNameChecking
    Export-Workbook -FilePath $Path -Sheets @(@{
        Name = 'Data'
        Columns = @(@{ Header = 'ID'; Width = 10 }, @{ Header = '名前'; Width = 20 })
        Rows = @(@{ Values = @('1', $Name) }, @{ Values = @('2', '顧客') })
    })
}

Test-Case 'Invoke-SendTo: -Action List で「送る」に登録する処理の一覧を返す' {
    $list = @(& $SendTo -Action List)
    Assert-Equal @('Gui', 'Check', 'ResetView', 'Compare', 'SpVersion', 'Search', 'Terms', 'Consistency', 'TestDraft', 'Size', 'Estimate', 'Quality', 'Analysis', 'Weekly', 'Actions', 'Merge', 'JoinTable', 'Pdf') @($list | ForEach-Object { $_.Action })
    Assert-True (@($list | Where-Object { -not $_.Label -or -not $_.Detail }).Count -eq 0) '名前・説明のない処理'
}

Test-Case 'Invoke-SendTo: 「ツールの画面で開く」は、選んだファイル・フォルダを入れた画面を別の PowerShell で開き、すぐに閉じる' {
    $dir = Join-Path (New-TestDir) '提出 物'
    New-Item -ItemType Directory -Path $dir | Out-Null
    $text = Get-HostText { & $SendTo -Action Gui -NoOpen ('"{0}"' -f $dir) | Out-Null }
    Assert-Match $text ('-STA .*-File "{0}" "{1}"' -f [regex]::Escape((Join-Path $script:ToolsDir 'Start-ExcelTools.ps1')), [regex]::Escape($dir))
    Assert-NotMatch $text 'Enter キー' '待たずに閉じる'
}

Test-Case 'Invoke-SendTo: 提出前チェックの結果を保存する（「送る」から届く引用符の残ったパスも読む）' {
    $dir = Join-Path (New-TestDir) '提出物 [最終]'
    New-Item -ItemType Directory -Path $dir | Out-Null
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'deliverable/good.xlsx') -Destination $dir
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'deliverable/bad.xlsx') -Destination $dir
    $outDir = Join-Path (New-TestDir) '結果'
    Invoke-SendTo @{ Action = 'Check'; OutDir = $outDir } @(($dir + '"'))
    $files = Get-ResultFiles $outDir
    Assert-Equal 1 $files.Count
    Assert-Match (Split-Path $files[0] -Leaf) '^提出前チェック_\d{8}_\d{6}\.xlsx$'
    Assert-True (@((Get-SheetValues $files[0]) | Where-Object { $_ -like 'bad.xlsx|*' }).Count -gt 0) 'bad.xlsx の指摘がない'
    Assert-True (@((Get-SheetValues $files[0]) | Where-Object { $_ -like 'good.xlsx|*' }).Count -eq 0) 'good.xlsx に指摘がある'

    # 同じ秒にもう一度実行しても、前の結果を上書きしない
    Invoke-SendTo @{ Action = 'Check'; OutDir = $outDir } @($dir)
    Assert-True ((Get-ResultFiles $outDir).Count -ge 2) '結果を上書きした'
}

Test-Case 'Invoke-SendTo: 飛ばしたファイルなどの知らせがあれば、最後に件数を出し、結果の Excel と差分の画面にも書く' {
    $dir = New-TestDir
    $books = Join-Path $dir '提出物'
    New-Item -ItemType Directory -Path $books | Out-Null
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'deliverable/good.xlsx') -Destination $books
    $outDir = Join-Path $dir '結果'
    $text = Get-HostText { $null = & $SendTo -Action Check -OutDir $outDir -NoOpen -NoPause $books }
    Assert-NotMatch $text '確かめてほしいこと' '知らせの無いとき'
    Assert-Equal @('指摘一覧', 'ファイル別', '条件') (Read-XlsxSheet (Get-ResultFiles $outDir)[0]).Sheets

    foreach ($n in '旧資料.doc', '説明.pptx') { [System.IO.File]::WriteAllText((Join-Path $books $n), 'x') }
    $outDir2 = Join-Path $dir '結果2'
    $text = Get-HostText { $null = & $SendTo -Action Check -OutDir $outDir2 -NoOpen -NoPause $books 3>$null }
    Assert-Match $text 'チェックしていないファイル 1 件（PowerPoint 1 件）: 説明\.pptx[\s\S]+確かめてほしいことが 2 件あります（上の黄色の行。結果のファイルにも書き足しました）'
    $sheet = Read-XlsxSheet (Get-ResultFiles $outDir2)[0] 4
    Assert-Equal @('指摘一覧', 'ファイル別', '条件', '知らせ') $sheet.Sheets
    Assert-Match $sheet.Rows[2]['B'] '^古い形式（\.doc）'

    # まとめたブックには「知らせ」のシートを足さない（目次に書く）
    $outDir3 = Join-Path $dir '結果3'
    $text = Get-HostText { $null = & $SendTo -Action Merge -OutDir $outDir3 -NoOpen -NoPause $books 3>$null }
    Assert-Match $text '確かめてほしいことが 1 件あります（上の黄色の行）'
    Assert-True ((Read-XlsxSheet (Get-ResultFiles $outDir3)[0]).Sheets -notcontains '知らせ')

    # 差分: 版数が無く更新日時で決めたことは、画面にも書く
    $a = Join-Path $dir 'a.xlsx'; $b = Join-Path $dir 'b.xlsx'
    New-VersionBook $a '受注'
    New-VersionBook $b '受注明細'
    (Get-Item -LiteralPath $a).LastWriteTime = (Get-Date).AddDays(-1)
    $outDir4 = Join-Path $dir '結果4'
    $null = Get-HostText { $null = & $SendTo -Action Compare -OutDir $outDir4 -NoOpen -NoPause $a $b 3>$null }
    Assert-Match ([System.IO.File]::ReadAllText(@(Get-ChildItem -LiteralPath $outDir4 -Filter '*.html')[0].FullName)) '確かめてほしいこと 1 件</summary><ul[^>]*><li>版数で旧・新を決められないため'
    Assert-Equal '知らせ' @((Read-XlsxSheet (Get-ResultFiles $outDir4)[0]).Sheets)[-1]
}

Test-Case 'Invoke-SendTo: 差分は 2 つを選び、版数（無ければ更新日時）の古い方を旧にする' {
    $dir = New-TestDir
    $v10 = Join-Path $dir '受注_v1.0.xlsx'
    $v11 = Join-Path $dir '受注_v1.1.xlsx'
    New-VersionBook $v10 '受注'
    New-VersionBook $v11 '受注明細'
    # 新しい版の方が更新日時が古くても、版数で決める
    (Get-Item -LiteralPath $v11).LastWriteTime = (Get-Date).AddDays(-1)
    $outDir = Join-Path $dir '結果'
    Invoke-SendTo @{ Action = 'Compare'; OutDir = $outDir } @($v11, $v10)
    $rows = Get-SheetValues (Get-ResultFiles $outDir)[0]
    Assert-Equal 1 @(Get-ChildItem -LiteralPath $outDir -Filter '差分_*.html').Count '差分を見る HTML も作る'
    Assert-True (@($rows | Where-Object { $_ -match '\|受注\|受注明細$' }).Count -eq 1) ($rows -join ' / ')

    # 版数が無ければ更新日時の古い方を旧にする
    $a = Join-Path $dir 'a.xlsx'; $b = Join-Path $dir 'b.xlsx'
    Copy-Item -LiteralPath $v10 -Destination $b
    Copy-Item -LiteralPath $v11 -Destination $a
    (Get-Item -LiteralPath $b).LastWriteTime = (Get-Date).AddDays(-2)
    $outDir2 = Join-Path $dir '結果2'
    Invoke-SendTo @{ Action = 'Compare'; OutDir = $outDir2 } @($a, $b)
    $rows = Get-SheetValues (Get-ResultFiles $outDir2)[0]
    Assert-True (@($rows | Where-Object { $_ -match '\|受注\|受注明細$' }).Count -eq 1) ($rows -join ' / ')

    Assert-Throws { Invoke-SendTo @{ Action = 'Compare'; OutDir = $outDir } @($v10) } '2 つ選んでください'
    # 3 つ選ぶと、版を続けて比べる
    $v12 = Join-Path $dir '受注_v1.2.xlsx'
    Copy-Item -LiteralPath $v11 -Destination $v12
    $outDir3 = Join-Path $dir '結果3'
    Invoke-SendTo @{ Action = 'Compare'; OutDir = $outDir3 } @($v12, $v10, $v11)
    $html = @(Get-ChildItem -LiteralPath $outDir3 -Filter '*.html')
    Assert-Equal 1 $html.Count '版を続けて比べた差分の画面'
    Assert-Match ([System.IO.File]::ReadAllText($html[0].FullName)) 'v1\.0 → v1\.1'
    Assert-Throws { Invoke-SendTo @{ Action = 'Compare'; OutDir = $outDir } @($v10, $dir) } 'ファイルどうし'

    # SharePoint の版と比べるのは、同期しているファイル 1 つ
    Assert-Throws { Invoke-SendTo @{ Action = 'SpVersion'; Text = '3.0' } @($dir) } 'ファイルを 1 つ選んでください'
    Assert-Throws { Invoke-SendTo @{ Action = 'SpVersion'; Text = '3.0' } @($v10) } '同期している SharePoint のフォルダのファイルではありません'
}

Test-Case 'Invoke-SendTo: 差分で 2 つのフォルダを選ぶと、フォルダの更新日時でなく中のファイルの版数で旧・新を決め、決め方を表示する' {
    $dir = New-TestDir
    $first = Join-Path $dir '提出/第1回'; $second = Join-Path $dir '提出/第2回'
    New-Item -ItemType Directory -Path $first, $second -Force | Out-Null
    New-VersionBook (Join-Path $first '受注_v1.0.xlsx') '受注'
    New-VersionBook (Join-Path $second '受注_v1.1.xlsx') '受注明細'
    # 旧のフォルダのファイルを Excel で開いた（~$ のファイルができて消え、旧のフォルダの更新日時が新しくなった）
    (Get-Item -LiteralPath $second).LastWriteTime = (Get-Date).AddMinutes(-10)
    $lock = Join-Path $first '~$受注_v1.0.xlsx'
    [System.IO.File]::WriteAllText($lock, 'x'); Remove-Item -LiteralPath $lock
    $outDir = Join-Path $dir '結果'
    $text = Get-HostText { & $SendTo -Action Compare -OutDir $outDir -NoOpen -NoPause $first $second | Out-Null }
    Assert-Match $text ('旧: {0}' -f [regex]::Escape($first))
    Assert-Match $text '旧・新はフォルダの中のファイルの版数（版数の違うファイル 1 組のうち 1 組）で決めました'
    Assert-NotMatch $text '更新日時で決めました'
    $rows = Get-SheetValues (Get-ResultFiles $outDir)[0]
    Assert-True (@($rows | Where-Object { $_ -match '\|受注\|受注明細$' }).Count -eq 1) ($rows -join ' / ')

    # 版数の無いファイルどうしは更新日時で決め、警告する
    $a = Join-Path $dir 'a.xlsx'; $b = Join-Path $dir 'b.xlsx'
    New-VersionBook $a '受注'
    New-VersionBook $b '受注明細'
    (Get-Item -LiteralPath $a).LastWriteTime = (Get-Date).AddDays(-1)
    $text = Get-HostText { & $SendTo -Action Compare -OutDir (Join-Path $dir '結果2') -NoOpen -NoPause $b $a | Out-Null }
    Assert-Match $text '旧・新は更新日時で決めました'
    Assert-Match $text '版数で旧・新を決められないため、更新日時で決めました'
}

Test-Case 'Invoke-SendTo: 検索は入力した文字そのものを探す。対象が無い・見つからないときはエラーを知らせる' {
    $dir = New-TestDir
    New-VersionBook (Join-Path $dir '受注 (1).xlsx') '受注.明細'
    New-VersionBook (Join-Path $dir '顧客.xlsx') '受注X明細'
    # Word の文書も探す
    $fs = [System.IO.File]::Create((Join-Path $dir '基本設計書.docx'))
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
    $sw = New-Object System.IO.StreamWriter($zip.CreateEntry('word/document.xml').Open(), (New-Object System.Text.UTF8Encoding($false)))
    $sw.Write('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>受注.明細の画面</w:t></w:r></w:p></w:body></w:document>')
    $sw.Dispose(); $zip.Dispose(); $fs.Dispose()
    $outDir = Join-Path $dir '結果'
    Invoke-SendTo @{ Action = 'Search'; OutDir = $outDir; Text = '受注.明細' } @($dir)
    $rows = Get-SheetValues (Get-ResultFiles $outDir)[0]
    Assert-True (@($rows | Where-Object { $_ -match '受注 \(1\)\.xlsx' }).Count -eq 1) ($rows -join ' / ')
    Assert-True (@($rows | Where-Object { $_ -match '基本設計書\.docx.*本文!段落 1' }).Count -eq 1) ($rows -join ' / ')
    Assert-True (@($rows | Where-Object { $_ -match '顧客\.xlsx' }).Count -eq 0) '正規表現として探した'

    Assert-Throws { Invoke-SendTo @{ Action = 'Check'; OutDir = $outDir } @() } '選んで'
    Assert-Throws { Invoke-SendTo @{ Action = 'Check'; OutDir = $outDir } @((Join-Path $dir 'none.xlsx')) } '見つかりません'
}

Test-Case 'Invoke-SendTo: 品質評価は、案件のフォルダの品質評価の設定.csv を読み、設定の出力先に保存する' {
    $dir = Join-Path (New-TestDir) '案件 A'
    New-Item -ItemType Directory -Path (Join-Path $dir 'レビュー') | Out-Null
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -Force -DisableNameChecking
    Export-Workbook -FilePath (Join-Path $dir 'レビュー/指摘管理表.xlsx') -Sheets @(@{ Name = '指摘'; Columns = @(@('設計書', '指摘内容', '状態') | ForEach-Object { @{ Header = $_; Width = 12 } }); Rows = @(@{ Values = @('DD02_画面設計書', '桁数が違う', '完了') }) })
    @('項目,値', '指摘管理表,レビュー') | Set-Content -LiteralPath (Join-Path $dir '品質評価の設定.csv') -Encoding UTF8
    Invoke-SendTo @{ Action = 'Quality' } @($dir)
    $files = Get-ResultFiles (Join-Path $dir '品質報告')
    Assert-Equal 1 $files.Count
    Assert-Match (Split-Path $files[0] -Leaf) ('^品質評価_{0}\.xlsx$' -f (Get-Date).ToString('yyyyMMdd'))
    Assert-Throws { & $SendTo -Action Quality -NoOpen -NoPause (Join-Path $dir 'レビュー') 6>$null } '設定ファイルが見つかりません'

    # 週次報告: 案件のフォルダの週次報告の設定.csv を読み、設定の出力先に Excel と文章を保存する
    @('項目,値', '指摘管理表,レビュー') | Set-Content -LiteralPath (Join-Path $dir '週次報告の設定.csv') -Encoding UTF8
    Invoke-SendTo @{ Action = 'Weekly' } @($dir)
    $files = @(Get-ChildItem -LiteralPath (Join-Path $dir '週次報告') -File | ForEach-Object { $_.Name } | Sort-Object)
    $day = (Get-Date).ToString('yyyyMMdd')
    Assert-Equal @("週次報告_$day.txt", "週次報告_$day.xlsx") $files
    # 設定の基準日（土日や翌週に作っても金曜日の報告にするときなど）の報告を作り、その日の名前の結果を開く
    @('項目,値', '指摘管理表,レビュー', '基準日,2026/10/23') | Set-Content -LiteralPath (Join-Path $dir '週次報告の設定.csv') -Encoding UTF8
    $text = Get-HostText { & $SendTo -Action Weekly -NoOpen -NoPause $dir | Out-Null }
    Assert-Match $text '結果: .*週次報告_20261023\.xlsx'
    Assert-True (Test-Path -LiteralPath (Join-Path $dir '週次報告/週次報告_20261023.txt')) '基準日の報告の文章'
    Assert-Throws { & $SendTo -Action Weekly -NoOpen -NoPause $dir (Join-Path $dir 'レビュー') 6>$null } '1 つ選んでください'

    # 品質評価の定性分析: × と △ の定性分析・対策が記入済みなら、依頼を作らずに知らせる（クリップボードを使わない）
    $analysisDir = Join-Path $dir '定性分析'
    New-Item -ItemType Directory -Path $analysisDir | Out-Null
    Export-Workbook -FilePath (Join-Path $analysisDir '品質評価_20261020.xlsx') -Sheets @(@{ Name = '品質評価'; Columns = @(@('区分', '指標', '実績', '判定', '判定の考え方', '定性分析（原因）', '対策') | ForEach-Object { @{ Header = $_; Width = 12 } }); Rows = @(@{ Values = @('テスト', '未完了のバグ', [double]5, '×', '0 件が ○', '割り当ての遅れ', '日次で確認する') }) })
    # 前の週のブックをあとで直して保存しても（更新日時は新しい）、名前の日付が一番新しいブックを結果にする
    Copy-Item -LiteralPath (Join-Path $analysisDir '品質評価_20261020.xlsx') -Destination (Join-Path $analysisDir '品質評価_20261013.xlsx')
    (Get-Item -LiteralPath (Join-Path $analysisDir '品質評価_20261013.xlsx')).LastWriteTime = (Get-Date).AddMinutes(5)
    $text = Get-HostText { & $SendTo -Action Analysis -NoOpen -NoPause $analysisDir | Out-Null }
    Assert-Match $text '品質評価の定性分析（1 件）'
    Assert-Match $text '定性分析・対策が記入済みです'
    Assert-Match $text '結果: .*品質評価_20261020\.xlsx'
    Assert-Throws { & $SendTo -Action Analysis -NoOpen -NoPause $dir (Join-Path $dir 'レビュー') 6>$null } '1 つ選んでください'
}

Test-Case 'Invoke-SendTo: 1 つにまとめる・一覧をつなげるは、選んだ順でなく名前の順にする' {
    $dir = New-TestDir
    $a = Join-Path $dir 'a.xlsx'; $b = Join-Path $dir 'b.xlsx'
    New-SheetsBook $a ([ordered]@{ '課題' = @(@('No', '件名', '状態'), @(1.0, '田中の課題', '完了')) })
    New-SheetsBook $b ([ordered]@{ '課題' = @(@('No', '件名', '状態'), @(1.0, '鈴木の課題', '対応中')) })
    Invoke-SendTo @{ Action = 'Merge'; OutDir = (Join-Path $dir 'まとめ') } @($b, $a)
    Assert-Equal @('目次', '1_課題', '2_課題') (Read-XlsxSheet (Get-ResultFiles (Join-Path $dir 'まとめ'))[0]).Sheets
    Assert-Equal '1|田中の課題|完了' (Get-SheetValues (Get-ResultFiles (Join-Path $dir 'まとめ'))[0])[1] '1_課題 は a.xlsx のシート'
    Invoke-SendTo @{ Action = 'JoinTable'; OutDir = (Join-Path $dir '一覧') } @($b, $a)
    Assert-Equal @('元ファイル|元シート|元の行|No|件名|状態', 'a.xlsx|課題|2|1|田中の課題|完了', 'b.xlsx|課題|2|1|鈴木の課題|対応中') (Get-SheetValues (Get-ResultFiles (Join-Path $dir '一覧'))[0])
}

Test-Case 'Invoke-SendTo: 表示を整えるは、選んだファイルを上書きする' {
    $path = Copy-Fixture 'deliverable/bad.xlsx'
    $before = (Get-FileHash -LiteralPath $path).Hash
    Invoke-SendTo @{ Action = 'ResetView' } @($path)
    Assert-True ($before -ne (Get-FileHash -LiteralPath $path).Hash) '書き換えていない'
    $issues = @(& (Join-Path $script:ToolsDir 'Test-ExcelDeliverable.ps1') -Path $path -Check View 6>$null | Where-Object { $_.Item -ne '表示モード' })
    Assert-Equal 0 $issues.Count ((@($issues | ForEach-Object { $_.Detail })) -join ' / ')
}

Test-Case 'Install-SendTo: Windows 以外では使えないと知らせる' -NonWindowsOnly {
    Assert-Throws { & $InstallSendTo -SendToDir (New-TestDir) } 'Windows でのみ'
}

Test-Case 'Install-SendTo: 「送る」にショートカットを作り、ほかのショートカットは置き換えない。-Uninstall で自分のものだけ消す' -WindowsOnly {
    $linkDir = New-TestDir
    # -WhatIf では作らない（ショートカットを読み書きする型もここで読み込まれる）
    $results = @(& $InstallSendTo -SendToDir $linkDir -WhatIf 6>$null)
    Assert-Equal 0 @(Get-ChildItem -LiteralPath $linkDir -Filter '*.lnk').Count '-WhatIf で作った'
    Assert-Equal @(& $SendTo -Action List).Count @($results | Where-Object Status -eq '作成予定').Count '「送る」の処理の全部'

    # 同じ名前のほかのショートカット
    $notepad = Join-Path $env:SystemRoot 'notepad.exe'
    [ExcelTools.ShellLink]::Save((Join-Path $linkDir 'Excel 差分（2 つ選ぶ）.lnk'), $notepad, '', '', '')

    $results = @(& $InstallSendTo -SendToDir $linkDir -Action Check, Compare, Search 6>$null)
    Assert-Equal @('Excel 提出前チェック|作成', 'Excel 差分（2 つ選ぶ）|スキップ', 'Excel 検索|作成') @($results | ForEach-Object { '{0}|{1}' -f $_.Name, $_.Status })
    $link = [ExcelTools.ShellLink]::Read((Join-Path $linkDir 'Excel 提出前チェック.lnk'))
    Assert-Match $link.TargetPath '\\WindowsPowerShell\\v1\.0\\powershell\.exe$'
    Assert-Equal ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -Action Check' -f $SendTo) $link.Arguments
    Assert-Equal $script:ToolsDir $link.WorkingDirectory
    Assert-Match $link.Description '^体裁・消し忘れ・情報漏れ'

    # もう一度実行すると更新、-Force でほかのショートカットも置き換える
    $results = @(& $InstallSendTo -SendToDir $linkDir -Action Check, Compare -Force -OutDir 'C:\結果\' 6>$null)
    Assert-Equal @('Excel 提出前チェック|更新', 'Excel 差分（2 つ選ぶ）|更新') @($results | ForEach-Object { '{0}|{1}' -f $_.Name, $_.Status })
    $link = [ExcelTools.ShellLink]::Read((Join-Path $linkDir 'Excel 差分（2 つ選ぶ）.lnk'))
    Assert-Equal ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -Action Compare -OutDir "C:\結果"' -f $SendTo) $link.Arguments

    # 自分のものだけを消す
    [ExcelTools.ShellLink]::Save((Join-Path $linkDir 'メモ帳.lnk'), $notepad, '', '', '')
    $results = @(& $InstallSendTo -SendToDir $linkDir -Uninstall 6>$null)
    Assert-Equal 3 $results.Count
    Assert-Equal @('メモ帳.lnk') @(Get-ChildItem -LiteralPath $linkDir -Filter '*.lnk' | ForEach-Object { $_.Name })

    Assert-Throws { & $InstallSendTo -SendToDir $linkDir -Action Nothing 6>$null } '登録できない -Action'
}

Test-Case 'Install-SendTo: 作ったショートカットのコマンドで、空白や日本語を含むパスのファイルをチェックできる' -WindowsOnly {
    $linkDir = New-TestDir
    $null = & $InstallSendTo -SendToDir $linkDir -Action Check 6>$null
    $link = [ExcelTools.ShellLink]::Read((Join-Path $linkDir 'Excel 提出前チェック.lnk'))
    $dir = Join-Path (New-TestDir) '提出 物'
    New-Item -ItemType Directory -Path $dir | Out-Null
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'deliverable/bad.xlsx') -Destination (Join-Path $dir '設計書 v1.0.xlsx')
    $outDir = Join-Path (New-TestDir) '結果'
    # 「送る」は、ショートカットの引数の後ろに、選んだファイルを引用符で囲んで付けて起動する
    $argLine = '{0} -OutDir "{1}" -NoOpen -NoPause "{2}"' -f $link.Arguments, $outDir, (Join-Path $dir '設計書 v1.0.xlsx')
    # エクスプローラーから起動したときと同じく、PowerShell 7 のモジュールのパスを引き継がないようにする
    $modulePath = $env:PSModulePath
    try {
        $env:PSModulePath = [Environment]::GetEnvironmentVariable('PSModulePath', 'Machine')
        $p = Start-Process -FilePath $link.TargetPath -ArgumentList $argLine -Wait -PassThru -WindowStyle Hidden
        $failed = Start-Process -FilePath $link.TargetPath -ArgumentList ('{0} -NoOpen -NoPause' -f $link.Arguments) -Wait -PassThru -WindowStyle Hidden
    }
    finally { $env:PSModulePath = $modulePath }
    Assert-Equal 0 $p.ExitCode
    $files = Get-ResultFiles $outDir
    Assert-Equal 1 $files.Count
    Assert-True (@((Get-SheetValues $files[0]) | Where-Object { $_ -like '設計書 v1.0.xlsx|*' }).Count -gt 0) '指摘がない'

    # ファイルを選ばずに起動したとき（失敗）は終了コードで知らせる
    Assert-Equal 1 $failed.ExitCode
}

Test-Case 'Invoke-SendTo / Install-SendTo: Get-Help でヘルプが表示される' {
    foreach ($tool in @($SendTo, $InstallSendTo)) {
        $h = Get-Help $tool
        Assert-Match $h.Synopsis '送る'
        Assert-True (@($h.parameters.parameter | Where-Object { -not $_.description -and $_.name -notin @('WhatIf', 'Confirm') }).Count -eq 0) "説明のないパラメーター: $tool"
    }
}
