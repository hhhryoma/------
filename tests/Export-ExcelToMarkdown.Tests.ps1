#     Export-ExcelToMarkdown.ps1 のテスト。Excel は docs\design-sample と tests\fixtures\grep

$MarkdownTool = Join-Path $script:ToolsDir 'Export-ExcelToMarkdown.ps1'
$scr001 = Join-Path $script:RepoRoot 'docs/design-sample/DD02_画面設計書_SCR001_受注一覧.xlsx'

function Invoke-Markdown {
    param([hashtable] $Options)
    return ((@(& $MarkdownTool @Options 6>$null) -join "`n").Replace("`r`n", "`n"))
}

Test-Case 'Export-ExcelToMarkdown: 設計書を Markdown にする（表・「■」の小見出し・箇条書き）' {
    $md = Invoke-Markdown @{ Path = $scr001 }
    Assert-Match $md '^# DD02_画面設計書_SCR001_受注一覧\.xlsx\n'
    Assert-Match $md '(?m)^## 画面項目定義$'
    Assert-Match $md '(?m)^### ■ 画面項目定義$'
    Assert-Match $md '(?m)^\| No \| 項目名 \| 項目ID \| 区分 \| 入出力 \| 型 \| 桁数 \| 必須 \| 初期値 \| 入力チェック \| 対応項目 \| 備考 \|$'
    Assert-Match $md '(?m)^\| 1 \| 受注番号 \| orderNo \| テキスト \| I \| 半角英数 \| 12 \|  \|  \| 半角英数（E0003） \| T_ORDER\.ORDER_NO \| 前方一致 \|$'
    Assert-Match $md '(?m)^- 画面ID \| SCR001$' '表でない行は箇条書き'
    Assert-Match $md '(?m)^\| EV02 \| 検索 \|' 'イベント定義の表'
    Assert-NotMatch $md '(?m)^\| 行 \|' '既定ではセル番地を付けない'
}

Test-Case 'Export-ExcelToMarkdown: -CellAddress で行番号・セル番地を付け、図形・コメント・セル内の改行も書く' {
    $md = Invoke-Markdown @{ Path = (Join-Path $script:Fixtures 'grep/sample.xlsx'); CellAddress = $true }
    Assert-Match $md '(?m)^\| 行 \| 顧客ID \| 会社名 \|'
    Assert-Match $md '(?m)^\| 4 \|  \| 複数行<br>の文字列 TODO \|'
    Assert-Match $md '(?m)^- テキスト ボックス 1（G3 付近）: 注意：TODO 図形内<br>2行目$'
    Assert-Match $md '(?m)^- A2: 要確認：住所が古い$'
    Assert-Match $md '(?m)^## 作業用（非表示のシート）\n\n- A1: 隠しTODO$'
    Assert-Match $md '(?m)^## 顧客一覧$'
}

Test-Case 'Export-ExcelToMarkdown: -OutDir にフォルダ構成のまま保存し、変わっていない Excel は変換しない' {
    $src = New-TestDir
    New-Item -ItemType Directory -Path (Join-Path $src 'sub') | Out-Null
    Copy-Item -LiteralPath $scr001 -Destination (Join-Path $src '画面設計書.xlsx')
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'grep/sub/inline.xlsx') -Destination (Join-Path $src 'sub/inline.xlsx')
    $out = Join-Path (New-TestDir) 'md'
    $text = Get-HostText { & $MarkdownTool -Path $src -OutDir $out }
    Assert-Match $text '2 ファイルを Markdown にしました（元のファイルより新しい \.md があり変換しなかったもの 0 ファイル）'
    $mdFile = Join-Path $out '画面設計書.md'
    Assert-True (Test-Path -LiteralPath (Join-Path (Join-Path $out 'sub') 'inline.md')) 'サブフォルダ'
    $md = [System.IO.File]::ReadAllText($mdFile, [System.Text.Encoding]::UTF8)
    Assert-Match $md '^# 画面設計書\.xlsx\n'
    $text = Get-HostText { & $MarkdownTool -Path $src -OutDir $out }
    Assert-Match $text '0 ファイルを Markdown にしました（元のファイルより新しい \.md があり変換しなかったもの 2 ファイル）'
    (Get-Item -LiteralPath (Join-Path $src '画面設計書.xlsx')).LastWriteTimeUtc = [DateTime]::UtcNow.AddMinutes(5)
    $text = Get-HostText { & $MarkdownTool -Path $src -OutDir $out }
    Assert-Match $text '1 ファイルを Markdown にしました（元のファイルより新しい \.md があり変換しなかったもの 1 ファイル）'
    $text = Get-HostText { & $MarkdownTool -Path $src -OutDir $out -Force }
    Assert-Match $text '2 ファイルを Markdown にしました'
}

Test-Case 'Export-ExcelToMarkdown: -OutFile で Excel と Word を 1 つの文字のファイルにまとめ、最後に確認の番号を書く' {
    $dir = New-TestDir
    foreach ($n in '受注', '出荷') { New-Item -ItemType Directory -Path (Join-Path $dir $n) | Out-Null }
    New-SheetsBook (Join-Path $dir '受注/一覧.xlsx') ([ordered]@{ '一覧' = @(, @('No', '項目名', '型')) + @(, @('1', '受注番号', '文字')) + @(, @('2', '受注日', '日付')) })
    New-SheetsBook (Join-Path $dir '出荷/一覧.xlsx') ([ordered]@{ '一覧' = @(, @('No', '項目名', '型')) + @(, @('1', '出荷番号', '文字')) + @(, @('2', '出荷日', '日付')) })
    New-WordDoc (Join-Path $dir '手順書.docx') @('手順', '受注を登録する')
    [System.IO.File]::WriteAllText((Join-Path $dir '壊れた.docx'), 'x')
    $out = Join-Path (New-TestDir) 'sub/まとめ.txt'
    $run = { param([hashtable] $Options) Get-HostText { $null = & $MarkdownTool @Options 3>$null } }
    $text = & $run @{ Path = $dir; OutFile = $out }
    $bytes = [System.IO.File]::ReadAllBytes($out)
    Assert-Equal '239,187,191' ($bytes[0..2] -join ',') 'メモ帳や Windows PowerShell でも文字化けしない（BOM 付きの UTF-8）'
    $all = [System.IO.File]::ReadAllText($out)
    Assert-NotMatch $all '(?<!\r)\n' '改行は CRLF'
    $md = $all.Replace("`r`n", "`n")
    $heads = [string[]]@([regex]::Matches($md, '(?m)^# .+$') | ForEach-Object { $_.Value })
    [array]::Sort($heads, [System.StringComparer]::Ordinal)
    Assert-Equal @('# 出荷/一覧.xlsx', '# 受注/一覧.xlsx', '# 手順書.docx') $heads '読めないファイルは入れない'
    Assert-Match $md '(?m)^\| 1 \| 受注番号 \| 文字 \|$'
    Assert-Match $md '(?m)^受注を登録する$'
    $m = [regex]::Match($md, '\n\n---\n\n（ここで終わりです。全部で 3 ファイル。確認の番号: (\d{4})）\n$')
    Assert-True $m.Success $md.Substring([math]::Max(0, $md.Length - 80))
    Assert-Match $text ('3 ファイルを 1 つのファイルにまとめました（[\d,]+ 文字）: .*まとめ\.txt')
    Assert-Match $text ('番号 ' + $m.Groups[1].Value)

    # 中身が同じなら同じファイルになる（上書き）。別々に入れたフォルダの同じ名前のファイルは、見出しをフルパスにする
    $null = & $run @{ Path = $dir; OutFile = $out }
    Assert-Equal $all ([System.IO.File]::ReadAllText($out))
    $null = & $run @{ Path = @((Join-Path $dir '受注'), (Join-Path $dir '出荷'), (Join-Path $dir '手順書.docx')); OutFile = $out; CellAddress = $true }
    $md = [System.IO.File]::ReadAllText($out)
    foreach ($n in '受注', '出荷') { Assert-Match $md ('(?m)^# ' + [regex]::Escape((Get-Item -LiteralPath (Join-Path $dir "$n/一覧.xlsx")).FullName) + '\r$') }
    Assert-Match $md '(?m)^# 手順書\.docx\r$'
    Assert-Match $md '\| 行 \| No \|'

    # 設計書は上書きしない。まとめるものが無ければ作らない
    $book = Join-Path $dir '受注/一覧.xlsx'
    $before = (Get-FileHash -LiteralPath $book).Hash
    Assert-Throws { & $MarkdownTool -Path $dir -OutFile $book } '\.txt か \.md'
    Assert-Equal $before (Get-FileHash -LiteralPath $book).Hash
    Assert-Throws { & $MarkdownTool -Path $dir -OutFile $out -OutDir $dir } '同時に指定できません'
    $none = Join-Path (New-TestDir) '無し.txt'
    $warn = @(& $MarkdownTool -Path (New-TestDir) -OutFile $none 6>$null 3>&1)
    Assert-Match ($warn -join ' ') 'ファイルを作っていません'
    Assert-True (-not (Test-Path -LiteralPath $none))
}

Test-Case 'Export-ExcelToMarkdown: [ ] を含む名前のファイルも Markdown にする（ワイルドカードとして読まない）' {
    $src = New-TestDir
    Copy-Item -LiteralPath $scr001 -Destination (Join-Path $src '画面設計書[旧].xlsx')
    $out = Join-Path (New-TestDir) 'md'
    $text = Get-HostText { & $MarkdownTool -Path (Join-Path $src '画面設計書[旧].xlsx') -OutDir $out 3>$null }
    Assert-Match $text '1 ファイルを Markdown にしました'
    Assert-True (Test-Path -LiteralPath (Join-Path $out '画面設計書[旧].md')) $text
}

Test-Case 'Export-ExcelToMarkdown: -TextConv は Markdown だけを UTF-8 で標準出力に書く（git の textconv 用）' {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = (Get-Process -Id $PID).Path
    $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -TextConv "{1}"' -f $MarkdownTool, $scr001
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $p = [System.Diagnostics.Process]::Start($psi)
    $ms = New-Object System.IO.MemoryStream
    $p.StandardOutput.BaseStream.CopyTo($ms)
    $err = $p.StandardError.ReadToEnd()
    $p.WaitForExit()
    Assert-Equal 0 $p.ExitCode $err
    $text = (New-Object System.Text.UTF8Encoding($false, $true)).GetString($ms.ToArray())
    Assert-Match $text '^## 表紙\n' 'ファイル名の見出しは付けない（git が渡す一時ファイルの名前は毎回変わるため）'
    $expected = (Invoke-Markdown @{ Path = $scr001 }) -replace '^# [^\n]*\n\n', ''
    Assert-Equal $expected.TrimEnd() $text.TrimEnd()
}

Test-Case 'Export-ExcelToMarkdown: -OutDir で、拡張子だけが違う同じ名前の Excel は .md の名前に拡張子も含めて別々に保存する' {
    $src = New-TestDir
    Copy-Item -LiteralPath $scr001 -Destination (Join-Path $src '設計書.xlsx')
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'grep/sub/inline.xlsx') -Destination (Join-Path $src '設計書.xlsm')
    Copy-Item -LiteralPath $scr001 -Destination (Join-Path $src '画面設計書.xlsx')
    $out = Join-Path (New-TestDir) 'md'
    $text = Get-HostText { & $MarkdownTool -Path $src -OutDir $out }
    Assert-Match $text '3 ファイルを Markdown にしました（元のファイルより新しい \.md があり変換しなかったもの 0 ファイル）'
    Assert-Equal 3 @(Get-ChildItem -LiteralPath $out -File).Count '.md の数'
    foreach ($name in @('設計書.xlsx', '設計書.xlsm')) {
        $md = [System.IO.File]::ReadAllText((Join-Path $out ($name + '.md')), [System.Text.Encoding]::UTF8)
        Assert-Match $md ('^# ' + [regex]::Escape($name) + '\n')
    }
    Assert-True (Test-Path -LiteralPath (Join-Path $out '画面設計書.md')) '重ならない名前はそのまま'
    $text = Get-HostText { & $MarkdownTool -Path $src -OutDir $out }
    Assert-Match $text '0 ファイルを Markdown にしました（元のファイルより新しい \.md があり変換しなかったもの 3 ファイル）'
}

Test-Case 'Export-ExcelToMarkdown: 2 行の見出し（「予定」の下に「開始」「終了」）、No が続く表の途中の空の行、見出しの列より右の備考も表にする' {
    $file = Join-Path (New-TestDir) '表.xlsx'
    New-SheetsBook $file ([ordered]@{
            'WBS' = @(@('No', 'タスク', '予定', '', '実績', ''), @('', '', '開始', '終了', '開始', '終了'), @('1', '設計', '10/1', '10/5', '10/1', '10/6'), @('2', '製造', '10/6', '10/20', '', ''))
            '項目' = @(@('No', '項目名', '桁数', ''), @('1', '受注番号', '12', ''), @('', '', '', ''), @('2', '受注日', '8', '※要確認'), @('3', '顧客名', '40', ''), @('', '', '', ''), @('※ 桁数はバイト数', '', '', ''))
            '帳票' = @(@('画面設計書', 'システム名', '受注管理', '', '', '作成者', '山田'), @('', '画面ID', 'SCR001', '画面名', '受注一覧', '更新者', '山田'))
        })
    $md = Invoke-Markdown @{ Path = $file }
    Assert-Match $md '(?m)^## WBS\n\n\| No \| タスク \| 予定 開始 \| 予定 終了 \| 実績 開始 \| 実績 終了 \|\n\| --- \| --- \| --- \| --- \| --- \| --- \|\n\| 1 \| 設計 \| 10/1 \| 10/5 \| 10/1 \| 10/6 \|\n\| 2 \| 製造 \| 10/6 \| 10/20 \|  \|  \|\n' '2 行の見出し'
    Assert-Match $md '(?m)^\| No \| 項目名 \| 桁数 \|  \|\n\| --- \| --- \| --- \| --- \|\n\| 1 \| 受注番号 \| 12 \|  \|\n\| 2 \| 受注日 \| 8 \| ※要確認 \|\n\| 3 \| 顧客名 \| 40 \|  \|\n\n- ※ 桁数はバイト数$' '空の行と右の備考。表の下の注記は表に入れない'
    # 帳票の上の欄（2 行目の値が見出しの列の間にある）は、表にしない
    Assert-Match $md '(?m)^- 画面設計書 \| システム名 \| 受注管理 \| 作成者 \| 山田\n- 画面ID \| SCR001 \| 画面名 \| 受注一覧 \| 更新者 \| 山田$'
    $addr = Invoke-Markdown @{ Path = $file; CellAddress = $true }
    Assert-Match $addr '(?m)^\| 2 \| 1 \| 受注番号 \| 12 \|  \|\n\| 4 \| 2 \| 受注日 \| 8 \| ※要確認 \|$' '空の行をはさんだ行も、行番号はそのまま'
}

Test-Case 'Export-ExcelToMarkdown: 画像を名前・代替テキスト・大きさ・中身の目印で書く。-OutDir では .assets フォルダに画像を書き出してリンクし、無くなった画像は消す' {
    $dir = New-TestDir
    $file = Join-Path $dir '画面設計書.xlsx'
    New-SheetsBook $file ([ordered]@{ '画面イメージ' = @(@('■ 画面イメージ'), @('以上')) })
    Add-TestDrawing $file @(@{ Kind = 'pic'; Name = '図 1'; Png = 'Screen'; Descr = '受注一覧の画面'; From = @(1, 2); To = @(6, 12) }, @{ Kind = 'pic'; Name = '図 2'; Png = 'Old'; From = @(7, 2); To = @(9, 4); Hidden = $true })
    $md = Invoke-Markdown @{ Path = $file }
    Assert-Match $md '(?m)^### 画像\n\n- 図 1: 受注一覧の画面（画像 400×300・[0-9a-f]{8}）\n- 図 2（画像 40×30・[0-9a-f]{8}・非表示）$'
    Assert-NotMatch $md '!\[' '-OutDir でなければ画像のファイルは書かない'
    Assert-Match (Invoke-Markdown @{ Path = $file; CellAddress = $true }) '(?m)^- 図 1（B3 付近）: 受注一覧の画面（画像 400×300・'

    # 画像を差し替えると、中身の目印が変わる（git diff に出る）
    $other = Join-Path $dir '差し替え.xlsx'
    New-SheetsBook $other ([ordered]@{ '画面イメージ' = @(@('■ 画面イメージ'), @('以上')) })
    Add-TestDrawing $other @(@{ Kind = 'pic'; Name = '図 1'; Png = 'Screen'; Descr = '受注一覧の画面'; From = @(1, 2); To = @(6, 12) }, @{ Kind = 'pic'; Name = '図 2'; Png = 'New'; From = @(7, 2); To = @(9, 4); Hidden = $true })
    $mark = { param($text) [regex]::Match($text, '図 2（画像 40×30・([0-9a-f]{8})').Groups[1].Value }
    Assert-True ((& $mark $md) -ne (& $mark (Invoke-Markdown @{ Path = $other }))) '差し替えた画像は目印が違う'

    $out = Join-Path $dir 'md'
    $null = & $MarkdownTool -Path $file -OutDir $out 6>$null
    $saved = [System.IO.File]::ReadAllText((Join-Path $out '画面設計書.md'))
    Assert-Match $saved '(?m)^- 図 1: 受注一覧の画面（画像 400×300・[0-9a-f]{8}）\n  !\[図 1\]\(<画面設計書\.assets/image1_1\.png>\)$'
    Assert-Equal @('image1_1.png', 'image1_2.png') @(Get-ChildItem -LiteralPath (Join-Path $out '画面設計書.assets') | ForEach-Object { $_.Name } | Sort-Object)
    # 画像を消したブックを変換し直すと、書き出した画像とフォルダも消す
    New-SheetsBook $file ([ordered]@{ '画面イメージ' = @(@('■ 画面イメージ'), @('以上')) })
    $null = & $MarkdownTool -Path $file -OutDir $out -Force 6>$null
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $out '画面設計書.assets'))) '.assets フォルダを消す'
    Assert-NotMatch ([System.IO.File]::ReadAllText((Join-Path $out '画面設計書.md'))) '### 画像'
}

function New-MarkdownDocx {
    #     見出し（番号はスタイルに結び付いた定義）・目次・箇条書き・段落番号・2 行の見出しの表・囲み・脚注・コメント・テキストボックス・画像・
    #     削除した行のある Word 文書。Image が 0 なら画像を入れない
    param([string] $Path, [int] $Image = 1)
    $ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"'
    # 段落（Props は w:pPr の中、Extra は文字の後ろに足す XML）
    $p = { param($Text, $Props, $Extra) '<w:p><w:pPr>' + $Props + '</w:pPr><w:r><w:t xml:space="preserve">' + $Text + '</w:t></w:r>' + $Extra + '</w:p>' }
    $style = { param($Id) '<w:pStyle w:val="' + $Id + '"/>' }
    $num = { param($Id, $Level) '<w:numPr><w:ilvl w:val="' + $Level + '"/><w:numId w:val="' + $Id + '"/></w:numPr>' }
    $tc = { param($Text, $Props) '<w:tc><w:tcPr>' + $Props + '</w:tcPr>' + (& $p $Text) + '</w:tc>' }
    $box = '<w:txbxContent>' + (& $p '在庫が無いときは') + (& $p '保留にする') + '</w:txbxContent>'
    $drawing = ''
    if ($Image) { $drawing = '<w:r><w:drawing><wp:inline><wp:extent cx="3810000" cy="2857500"/><wp:docPr id="1" name="図 1" descr="画面の流れ"/><a:graphic><a:graphicData><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="flow.png"/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>' }
    $body = (& $p '目次' (& $style 'TOC')) + (& $p '1 概要 3' (& $style 'T1')) +
        (& $p '概要' (& $style 'H1')) +
        (& $p '本書は受注管理の設計を示す。' '' '<w:r><w:footnoteReference w:id="7"/></w:r><w:r><w:t>対象は国内。</w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>') +
        (& $p '対象範囲' (& $style 'H2')) +
        (& $p '受注' (& $num 2 0)) + (& $p '登録' (& $num 2 1)) + (& $p '出荷' (& $num 2 0)) +
        (& $p '用語' (& $style 'H2')) +
        (& $p '画面' (& $style 'H1')) +
        (& $p '一覧' (& $style 'H2')) +
        (& $p '検索する' (& $num 3 0)) + (& $p '条件を入れる' (& $num 3 1)) + (& $p '押す' (& $num 3 1)) + (& $p '選ぶ' (& $num 3 0)) +
        (& $p '別の手順' (& $num 4 0)) +
        '<w:tbl><w:tr>' + (& $tc '画面') + (& $tc '予定' '<w:gridSpan w:val="2"/>') + (& $tc '担当') + '</w:tr><w:tr>' + (& $tc '' '<w:vMerge/>') + (& $tc '開始') + (& $tc '終了') + (& $tc '' '<w:vMerge/>') + '</w:tr>' +
        '<w:tr><w:trPr><w:del w:id="9" w:author="山田"/></w:trPr>' + (& $tc '') + (& $tc '') + (& $tc '') + (& $tc '') + '</w:tr>' +
        '<w:tr>' + (& $tc '受注一覧') + (& $tc '10/1') + (& $tc '10/5') + ('<w:tc>' + (& $p '山田|佐藤') + (& $p '鈴木') + '</w:tc>') + '</w:tr></w:tbl>' +
        (& $p '■ 補足') +
        '<w:tbl><w:tr>' + (& $tc '受注番号は変更できない') + '</w:tr></w:tbl>' +
        (& $p '流れ' '' ('<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:txbx>' + $box + '</wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict><v:textbox>' + $box + '</v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:r>' + $drawing)) +
        (& $p '以上')
    $level = { param($No, $Format, $Text, $Style) '<w:lvl w:ilvl="' + $No + '"><w:start w:val="1"/><w:numFmt w:val="' + $Format + '"/>' + $(if ($Style) { '<w:pStyle w:val="' + $Style + '"/><w:isLgl/>' }) + '<w:lvlText w:val="' + $Text + '"/></w:lvl>' }
    $parts = [ordered]@{
        'word/document.xml' = '<w:document ' + $ns + '><w:body>' + $body + '</w:body></w:document>'
        'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>'
        'word/styles.xml' = '<w:styles ' + $ns + '><w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>' +
            '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:basedOn w:val="a"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>' +
            '<w:style w:type="paragraph" w:styleId="H2"><w:name w:val="heading 2"/><w:basedOn w:val="H1"/><w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr><w:outlineLvl w:val="1"/></w:pPr></w:style>' +
            '<w:style w:type="paragraph" w:styleId="T1"><w:name w:val="toc 1"/></w:style><w:style w:type="paragraph" w:styleId="TOC"><w:name w:val="TOC Heading"/><w:basedOn w:val="H1"/><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style></w:styles>'
        'word/numbering.xml' = '<w:numbering ' + $ns + '>' +
            '<w:abstractNum w:abstractNumId="0">' + (& $level 0 'japaneseCounting' '第%1章' 'H1').Replace('<w:isLgl/>', '') + (& $level 1 'decimal' '%1.%2' 'H2') + '</w:abstractNum>' +
            '<w:abstractNum w:abstractNumId="1">' + (& $level 0 'bullet' '●') + (& $level 1 'bullet' '－') + '</w:abstractNum>' +
            '<w:abstractNum w:abstractNumId="2">' + (& $level 0 'decimal' '(%1)') + (& $level 1 'aiueoFullWidth' '%2') + '</w:abstractNum>' +
            '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>' +
            '<w:num w:numId="4"><w:abstractNumId w:val="2"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num></w:numbering>'
        'word/footnotes.xml' = '<w:footnotes ' + $ns + '><w:footnote w:type="separator" w:id="-1"><w:p/></w:footnote><w:footnote w:id="7">' + (& $p '海外は別冊') + '</w:footnote></w:footnotes>'
        'word/comments.xml' = '<w:comments ' + $ns + '><w:comment w:id="0" w:author="佐藤">' + (& $p '範囲を確認') + '</w:comment></w:comments>'
        'word/header1.xml' = '<w:hdr ' + $ns + '>' + (& $p 'ヘッダーの文字') + '</w:hdr>'
    }
    $fs = [System.IO.File]::Create($Path)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($k in $parts.Keys) {
            $sw = New-Object System.IO.StreamWriter($zip.CreateEntry($k).Open(), (New-Object System.Text.UTF8Encoding($false)))
            $sw.Write('<?xml version="1.0" encoding="UTF-8"?>' + $parts[$k]); $sw.Dispose()
        }
        if ($Image) { $st = $zip.CreateEntry('word/media/image1.png').Open(); $st.Write([byte[]](1, 2, 3), 0, 3); $st.Dispose() }
        $zip.Dispose()
    }
    finally { $fs.Dispose() }
}

Test-Case 'Export-ExcelToMarkdown: Word の見出し・段落番号・箇条書き・表・脚注・コメント・テキストボックス・画像を、文書の順に Markdown にする' {
    $file = Join-Path (New-TestDir) '基本設計書.docx'
    New-MarkdownDocx $file
    $expected = @(
        '# 基本設計書.docx', '',
        '## 第一章 概要', '', '本書は受注管理の設計を示す。[^1]対象は国内。', '',
        '### 1.1 対象範囲', '', '- 受注', '  - 登録', '- 出荷', '',
        '### 1.2 用語', '', '## 第二章 画面', '', '### 2.1 一覧', '',
        '- (1) 検索する', '  - ア 条件を入れる', '  - イ 押す', '- (2) 選ぶ', '- (1) 別の手順', '',
        '| 画面 | 予定 開始 | 予定 終了 | 担当 |', '| --- | --- | --- | --- |', '| 受注一覧 | 10/1 | 10/5 | 山田\|佐藤<br>鈴木 |', '',
        '#### ■ 補足', '', '受注番号は変更できない', '',
        '流れ', '', '- テキストボックス 1: 在庫が無いときは<br>保留にする', '- 図 1: 画面の流れ（画像 400×300・039058c6）', '', '以上', '',
        '## 脚注', '', '[^1]: 海外は別冊', '', '## コメント', '', '- 段落 4（佐藤）: 範囲を確認') -join "`n"
    Assert-Equal $expected (Invoke-Markdown @{ Path = $file }).TrimEnd() '目次・ヘッダー・削除した行は書かない'

    $md = Invoke-Markdown @{ Path = $file; CellAddress = $true }
    Assert-Match $md '(?m)^### 1\.1 対象範囲（段落 5）$' '場所は検索（Search-Excel）と同じ数え方'
    Assert-Match $md '(?m)^  - 段落 7: 登録$'
    Assert-Match $md '(?m)^表 1\n\n\| 行 \| 画面 \| 予定 開始 \| 予定 終了 \| 担当 \|\n\| --- \| --- \| --- \| --- \| --- \|\n\| 4 \| 受注一覧 \|' '行番号は削除した行も数える'
    Assert-Match $md '(?m)^表 2: 受注番号は変更できない$'
}

Test-Case 'Export-ExcelToMarkdown: Word のグラフと SmartArt の文字を、それのある段落・表のすぐ下に書く' {
    $file = Join-Path (New-TestDir) '流れ.docx'
    New-ChartWordDoc $file
    $chart = '- グラフ 1: 売上の推移<br>目標<br>東京支店<br>実績<br>月<br>金額<br>（千円）<br>4月は見込み'
    $smart = '- SmartArt 1: 受付<br>審査<br>（2 日以内）<br>承認'
    $expected = @('# 流れ.docx', '', '売上の説明', '', $chart, '', $smart, '', '- グラフ 2: 利益の増減<br>実績') -join "`n"
    Assert-Equal $expected (Invoke-Markdown @{ Path = $file }).TrimEnd() '名前の番号は検索の結果と同じ。数値と互換用の写しは書かない'

    # 図を表のセルの中に置いた文書と、中身を読めない（部品の無い）グラフ
    Edit-ZipText $file 'word/document.xml' {
        param($x)
        $p = [regex]::Match($x, '<w:p\b(?:(?!</w:p>).)*<dgm:relIds.*?</w:p>', 'Singleline').Value
        $x.Replace($p, '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>工程</w:t></w:r></w:p></w:tc><w:tc>' + $p + '</w:tc></w:tr></w:tbl>').Replace('r:id="rIdCh"', 'r:id="rIdNone"')
    }
    $md = (Invoke-Markdown @{ Path = $file }).TrimEnd()
    Assert-Equal @('- SmartArt 1: 受付<br>審査<br>（2 日以内）<br>承認', '- グラフ 2: 利益の増減<br>実績') @($md -split "`n" | Where-Object { $_ -match '^- ' })
    Assert-Match $md '工程'
}

Test-Case 'Export-ExcelToMarkdown: フォルダの Excel と Word を一緒に変換する（-OutDir の画像・同じ名前・読めない Word・-TextConv）' {
    $src = New-TestDir
    Copy-Item -LiteralPath $scr001 -Destination (Join-Path $src '設計書.xlsx')
    New-MarkdownDocx (Join-Path $src '設計書.docx')
    New-MarkdownDocx (Join-Path $src '概要.docx')
    [System.IO.File]::WriteAllBytes((Join-Path $src '保護.docx'), [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1))
    $warnings = $null
    $md = (@(& $MarkdownTool -Path $src -WarningVariable warnings 3>$null 6>$null) -join "`n").Replace("`r`n", "`n")
    Assert-Equal @('# 概要.docx', '# 設計書.docx', '# 設計書.xlsx') @([regex]::Matches($md, '(?m)^# .*$') | ForEach-Object { $_.Value } | Sort-Object) '1 つの文字列にまとめられる'
    Assert-Equal 1 @($warnings).Count
    Assert-Match ([string]$warnings[0]) '^保護\.docx: パスワードで保護されているか、ファイルが壊れているため読めません$'

    $out = Join-Path (New-TestDir) 'md'
    $text = Get-HostText { & $MarkdownTool -Path $src -OutDir $out 3>$null }
    Assert-Match $text '3 ファイルを Markdown にしました'
    Assert-Equal @('概要.md', '設計書.docx.md', '設計書.xlsx.md') @(Get-ChildItem -LiteralPath $out -File | ForEach-Object { $_.Name } | Sort-Object)
    $saved = [System.IO.File]::ReadAllText((Join-Path $out '概要.md'), [System.Text.Encoding]::UTF8)
    Assert-Match $saved '(?m)^- 図 1: 画面の流れ（画像 400×300・039058c6）\n  !\[図 1\]\(<概要\.assets/image1\.png>\)$'
    Assert-Equal @([byte]1, [byte]2, [byte]3) @([System.IO.File]::ReadAllBytes((Join-Path (Join-Path $out '概要.assets') 'image1.png')))
    New-MarkdownDocx (Join-Path $src '概要.docx') -Image 0
    $null = Get-HostText { & $MarkdownTool -Path (Join-Path $src '概要.docx') -OutDir $out -Force }
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $out '概要.assets'))) '無くなった画像は消す'

    $text = (& (Get-Process -Id $PID).Path -NoProfile -ExecutionPolicy Bypass -Command "[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding(`$false); & '$MarkdownTool' -TextConv '$(Join-Path $src '概要.docx')'") | Select-Object -First 1
    Assert-Match $text '^## ' '-TextConv はファイル名の見出しを付けない'
}

Test-Case 'Export-ExcelToMarkdown: 取り消し線の付いた文字を ~~ で囲む（Excel のセル全体・一部と、Word）' {
    $dir = New-TestDir
    $path = Join-Path $dir '項目.xlsx'
    New-SheetsBook $path ([ordered]@{ '項目' = @(@('No', '項目名', '型', '備考'), @('1', '受注番号', '文字', ''), @('2', '旧コード', '文字', ''), @('3', '数量', '数値', '')) })
    $styles = Read-ZipEntryText $path 'xl/styles.xml'
    $font = [regex]::Matches([regex]::Match($styles, '(?s)<fonts.*?</fonts>').Value, '<font>|<font ').Count
    $xf = [regex]::Matches([regex]::Match($styles, '(?s)<cellXfs.*?</cellXfs>').Value, '<xf ').Count
    $styles = $styles -replace '</fonts>', '<font><strike/><sz val="11"/></font><font><strike val="0"/><sz val="11"/></font></fonts>' -replace '(<fonts[^>]*?) count="\d+"', '$1' -replace '(<cellXfs[^>]*?) count="\d+"', '$1'
    $styles = $styles -replace '</cellXfs>', ('<xf numFmtId="0" fontId="{0}" fillId="0" borderId="0" applyFont="1"/><xf numFmtId="0" fontId="{1}" fillId="0" borderId="0" applyFont="1"/></cellXfs>' -f $font, ($font + 1))
    $xml = Read-ZipEntryText $path 'xl/worksheets/sheet1.xml'
    foreach ($ref in 'A3', 'B3', 'C3') { $xml = [regex]::Replace($xml, ('<c r="{0}"( s="\d+")?' -f $ref), ('<c r="{0}" s="{1}"' -f $ref, $xf)) }
    $xml = [regex]::Replace($xml, '<c r="C4"( s="\d+")?', ('<c r="C4" s="{0}"' -f ($xf + 1)))   # 取り消し線を外した書式（val="0"）
    $rich = '<is><r><rPr><strike/></rPr><t xml:space="preserve">5桁 </t></r><r><rPr><b/></rPr><t>10桁</t></r></is>'
    $xml = $xml -replace '</sheetData>', ('<row r="6"><c r="A6" t="inlineStr">{0}</c></row><row r="7"><c r="A7" s="{1}" t="inlineStr"><is><t>一行目&#10;二行目</t></is></c></row><row r="8"><c r="A8" s="{1}" t="inlineStr"><is><r><t>消した</t></r><r><rPr><b/></rPr><t>残す</t></r></is></c></row></sheetData>' -f $rich, $xf)
    Set-TestZipParts $path @{ 'xl/styles.xml' = $styles; 'xl/worksheets/sheet1.xml' = $xml }
    $expected = @('# 項目.xlsx', '', '## 項目', '', '| No | 項目名 | 型 | 備考 |', '| --- | --- | --- | --- |', '| 1 | 受注番号 | 文字 |  |', '| ~~2~~ | ~~旧コード~~ | ~~文字~~ |  |', '| 3 | 数量 | 数値 |  |', '',
        '- ~~5桁~~ 10桁', '- ~~一行目<br>二行目~~', '- ~~消した~~残す') -join "`n"
    Assert-Equal $expected (Invoke-Markdown @{ Path = $path }).TrimEnd()

    $doc = Join-Path $dir '手順.docx'
    New-WordDoc $doc @('受注は電話で受け付ける', '■ 旧の手順', 'ふつうの文')
    $xml = Read-ZipEntryText $doc 'word/document.xml'
    $run = '<w:r><w:rPr>{0}</w:rPr><w:t xml:space="preserve">{1}</w:t></w:r>'
    $xml = [regex]::Replace($xml, '<w:r>(?:(?!</w:r>).)*受注は電話で受け付ける.*?</w:r>', ('<w:r><w:t>受注は</w:t></w:r>' + ($run -f '<w:strike/>', '電話') + ($run -f '<w:dstrike w:val="true"/>', 'と FAX ') + ($run -f '<w:strike w:val="0"/>', 'で受け付ける')))
    $xml = [regex]::Replace($xml, '<w:r>(?:(?!</w:r>).)*■ 旧の手順.*?</w:r>', ($run -f '<w:strike/>', '■ 旧の手順'))
    Set-TestZipParts $doc @{ 'word/document.xml' = $xml }
    $md = Invoke-Markdown @{ Path = $doc }
    Assert-Match $md '(?m)^受注は~~電話と FAX~~ で受け付ける$'
    Assert-Match $md '(?m)^#+ ~~■ 旧の手順~~$' '小見出しのまま'
    Assert-Match $md '(?m)^ふつうの文$'

    $out = Join-Path (New-TestDir) 'まとめ.txt'
    $text = Get-HostText { & $MarkdownTool -Path $dir -OutFile $out }
    Assert-Match $text '取り消し線の付いた文字が 8 か所あります'
    Assert-Match ([System.IO.File]::ReadAllText($out)) '^（~~ で囲んだ文字には、元のファイルで取り消し線が付いています）\r\n\r\n# '
    $text = Get-HostText { & $MarkdownTool -Path $scr001 -OutFile $out }
    Assert-NotMatch $text '取り消し線'
    Assert-Match ([System.IO.File]::ReadAllText($out)) '^# DD02'
}

Test-Case 'Export-ExcelToMarkdown: Get-Help でヘルプが表示される' {
    $h = Get-Help $MarkdownTool
    Assert-Match $h.Synopsis 'Markdown'
    Assert-True (@($h.parameters.parameter | Where-Object { -not $_.description }).Count -eq 0) '説明のないパラメーター'
}
