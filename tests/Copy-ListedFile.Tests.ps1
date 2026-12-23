#     Copy-ListedFile.ps1 のテスト（ファイル名の一覧にあるファイルを探して、まとめてコピーする）

$CopyTool = Join-Path $script:ToolsDir 'Copy-ListedFile.ps1'

function New-SourceTree {
    #     探すフォルダを作る。中身は、フォルダからの場所と同じ文字
    param([string] $Root, [string[]] $Files)
    foreach ($f in $Files) {
        $path = Join-Path $Root $f
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path))
        [System.IO.File]::WriteAllText($path, $f)
        [System.IO.File]::SetLastWriteTime($path, [datetime]'2026-10-01T10:00:00')
    }
}

function New-ListFile {
    param([string] $Path, [string[]] $Lines)
    [System.IO.File]::WriteAllText($Path, ($Lines -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
}

function Invoke-Copy {
    #     実行して、結果（Rows）・「結果|一覧の名前|フォルダ/ファイル」（Lines）・画面の表示と警告（Text）を返す
    param([hashtable] $Options)
    $output = @(& $CopyTool @Options 6>&1 3>&1)
    $isText = { $args[0] -is [System.Management.Automation.InformationRecord] -or $args[0] -is [System.Management.Automation.WarningRecord] }
    $rows = @($output | Where-Object { -not (& $isText $_) })
    return [pscustomobject]@{
        Rows = $rows
        Lines = @($rows | ForEach-Object { '{0}|{1}|{2}' -f $_.Status, $_.Name, (ConvertTo-Slash ((@($_.Folder, $_.File) | Where-Object { $_ }) -join '/')) })
        Text = (@($output | Where-Object { & $isText $_ } | ForEach-Object { "$_" }) -join "`n")
    }
}

function Get-TreeFiles {
    param([string] $Root)
    return @(Get-ChildItem -LiteralPath $Root -Recurse -File -Force | ForEach-Object { ConvertTo-Slash $_.FullName.Substring($Root.Length).TrimStart('\', '/') } | Sort-Object { $_ } -Culture 'ja-JP')
}

Test-Case 'Copy-ListedFile: 名前・拡張子の無い名前・* の付いた名前・フォルダ付きの名前・URL で探してコピーし、更新日時も元と同じにする' {
    $dir = New-TestDir
    $src = Join-Path $dir 'src'; $out = Join-Path $dir 'out'; $list = Join-Path $dir 'list.txt'
    New-SourceTree $src @('設計/画面_SCR001.xlsx', '設計/画面_SCR002.xlsx', '設計/一覧.xlsx', 'old/一覧.xlsx', '報告/週次.docx', '報告/週次.pdf', '版[1].txt', '~$一覧.xlsx', '使わない.xlsx')
    New-ListFile $list @('画面_*.xlsx', '設計\一覧.xlsx', '週次', '※ ここまで', '', 'https://contoso.sharepoint.com/:t:/r/sites/juchu/Shared%20Documents/%E7%89%88%5B1%5D.txt?d=w1&csf=1')
    $r = Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out }
    Assert-Equal @('コピーした|画面_*.xlsx|設計/画面_SCR001.xlsx', 'コピーした|画面_*.xlsx|設計/画面_SCR002.xlsx', 'コピーした|設計\一覧.xlsx|設計/一覧.xlsx', 'コピーした|週次|報告/週次.docx', 'コピーした|週次|報告/週次.pdf',
        'コピーした|https://contoso.sharepoint.com/:t:/r/sites/juchu/Shared%20Documents/%E7%89%88%5B1%5D.txt?d=w1&csf=1|版[1].txt') $r.Lines
    Assert-Equal @('一覧.xlsx', '画面_SCR001.xlsx', '画面_SCR002.xlsx', '週次.docx', '週次.pdf', '版[1].txt') @((Get-ChildItem -LiteralPath $out -File -Force).Name | Sort-Object { [array]::IndexOf(@('一覧.xlsx', '画面_SCR001.xlsx', '画面_SCR002.xlsx', '週次.docx', '週次.pdf', '版[1].txt'), $_) }) 'コピーしたファイル（一覧に無いもの・作業用のファイルは残らない）'
    Assert-Equal '設計/一覧.xlsx' ([System.IO.File]::ReadAllText((Join-Path $out '一覧.xlsx'))) '一覧に書いたフォルダのほう'
    Assert-Equal ([datetime]'2026-10-01T10:00:00') ([System.IO.File]::GetLastWriteTime((Join-Path $out '一覧.xlsx'))) '更新日時'
    Assert-Match $r.Text '結果: コピーした 6'
    # ブラウザーのアドレス（file= がファイル名）と、大文字・小文字の違い
    New-ListFile $list @('https://contoso.sharepoint.com/sites/juchu/_layouts/15/Doc.aspx?sourcedoc=%7B1%7D&file=%E7%94%BB%E9%9D%A2_SCR001.xlsx&action=default', '画面_scr002.XLSX')
    Assert-Equal @('設計/画面_SCR001.xlsx', '設計/画面_SCR002.xlsx') @((Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = (Join-Path $dir 'out2') }).Rows | ForEach-Object { ConvertTo-Slash (Join-Path $_.Folder $_.File) })
}

Test-Case 'Copy-ListedFile: 見つからない・同じ名前が複数あるものはコピーせず、似た名前と場所を知らせる' {
    $dir = New-TestDir
    $src = Join-Path $dir 'src'; $out = Join-Path $dir 'out'; $list = Join-Path $dir 'list.txt'
    New-SourceTree $src @('設計/テーブル定義書_v1.1.xlsx', '設計/一覧.xlsx', 'old/一覧.xlsx', '設計/ＤＤ０４ コード.xlsx', '報告/まとめ.xlsx')
    New-ListFile $list @('テーブル定義書.xlsx', '一覧.xlsx', 'DD04_コード.xlsx', '無い|<名前>.xlsx', '設計', 'https://contoso.sharepoint.com/:x:/s/juchu/EaBcDeF', '別\まとめ.xlsx', '報告\まとめ.xlsx')
    $r = Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out }
    Assert-Equal @('見つからない', '同じ名前が複数ある', '見つからない', '見つからない', '見つからない', '見つからない', 'コピーした', 'ほかの行と同じ') @($r.Rows.Status)
    $notes = @($r.Rows | ForEach-Object { ConvertTo-Slash $_.Note })
    Assert-Equal '似た名前: 設計/テーブル定義書_v1.1.xlsx' $notes[0]
    Assert-Match $notes[1] 'old/一覧\.xlsx、設計/一覧\.xlsx'
    Assert-Equal '似た名前: 設計/ＤＤ０４ コード.xlsx' $notes[2] '全角・半角と空白の違い'
    Assert-Equal '' $notes[3] 'ファイル名に使えない文字があっても止まらない'
    Assert-Match $notes[4] 'フォルダの名前です'
    Assert-Match $notes[5] '共有リンク'
    Assert-Match $notes[6] '違う場所' '1 つだけなら、フォルダが違ってもコピーして知らせる'
    Assert-Equal @('まとめ.xlsx') @((Get-ChildItem -LiteralPath $out).Name)
    Assert-Match $r.Text '見つからない: テーブル定義書\.xlsx（似た名前'
}

Test-Case 'Copy-ListedFile: もう一度実行すると同じファイルは飛ばし、中身の違うファイルは -Overwrite のときだけ上書きする' {
    $dir = New-TestDir
    $src = Join-Path $dir 'src'; $out = Join-Path $dir 'out'; $list = Join-Path $dir 'list.csv'
    New-SourceTree $src @('a.xlsx', 'b.xlsx')
    New-ListFile $list @('ファイル名', 'a.xlsx', 'b.xlsx')
    $options = @{ ListPath = $list; Path = $src; OutDir = $out }
    [void](Invoke-Copy $options)
    [System.IO.File]::WriteAllText((Join-Path $out 'b.xlsx'), '手で直した')
    Set-ItemProperty -LiteralPath (Join-Path $out 'b.xlsx') -Name IsReadOnly -Value $true
    $r = Invoke-Copy $options
    Assert-Equal @('保存済み', '上書きしていない') @($r.Rows.Status)
    Assert-Match $r.Rows[1].Note '保存先のファイルのほうが新しい'
    Assert-Equal '手で直した' ([System.IO.File]::ReadAllText((Join-Path $out 'b.xlsx')))
    $r = Invoke-Copy ($options + @{ Overwrite = $true })
    Assert-Equal @('保存済み', '上書きした') @($r.Rows.Status)
    Assert-Equal 'b.xlsx' ([System.IO.File]::ReadAllText((Join-Path $out 'b.xlsx'))) '読み取り専用でも上書きする'
    Assert-Equal 2 @(Get-ChildItem -LiteralPath $out -Force).Count '作業用のファイルを残さない'
}

Test-Case 'Copy-ListedFile: -KeepFolder は分け方を残して同じ名前も全部コピーし、付けなければ別の場所の同じ名前に番号を付ける' {
    $dir = New-TestDir
    $src = Join-Path $dir 'src'; $list = Join-Path $dir 'list.txt'
    New-SourceTree $src @('A/一覧.xlsx', 'B/一覧.xlsx', 'C/子/一覧.xlsx')
    New-ListFile $list @('一覧.xlsx')
    $out = Join-Path $dir 'keep'
    $r = Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out; KeepFolder = $true }
    Assert-Equal @('コピーした', 'コピーした', 'コピーした') @($r.Rows.Status)
    Assert-Equal 'A/一覧.xlsx,B/一覧.xlsx,C/子/一覧.xlsx' ((Get-TreeFiles $out) -join ',')
    New-ListFile $list @('A/一覧.xlsx', '子/一覧.xlsx')
    $out = Join-Path $dir 'flat'
    $r = Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out }
    Assert-Equal @('一覧.xlsx', '一覧 (2).xlsx') @($r.Rows | ForEach-Object { [System.IO.Path]::GetFileName($_.Destination) })
    Assert-Equal 'C/子/一覧.xlsx' ([System.IO.File]::ReadAllText((Join-Path $out '一覧 (2).xlsx')))
    Assert-Equal @('保存済み', '保存済み') @((Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out }).Rows.Status) '番号も毎回同じ'
    Assert-Equal @('見つからない', '見つからない') @((Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out; NoRecurse = $true }).Rows.Status) '-NoRecurse'
}

Test-Case 'Copy-ListedFile: 一覧のファイル名の列を、見出し・-Column・拡張子から決める（SharePoint の書き出し・表紙のある一覧・見出しの無い CSV）' {
    $dir = New-TestDir
    $src = Join-Path $dir 'src'; $out = Join-Path $dir 'out'
    New-SourceTree $src @('設計/a.xlsx', 'old/a.xlsx', '設計/b.xlsx', '設計/c.docx')
    # SharePoint の「Excel にエクスポート」（名前とパスの列。種類の列に「ファイル」とあっても見出しとまちがえない）
    $list = Join-Path $dir 'sp.xlsx'
    New-SheetsBook $list ([ordered]@{ 'query' = @(@('名前', '種類', 'パス'), @('a.xlsx', 'ファイル', 'sites/juchu/Shared Documents/設計'), @('b.xlsx', 'ファイル', 'sites/juchu/Shared Documents/設計/b.xlsx'), @('設計', 'フォルダー', 'sites/juchu/Shared Documents')) })
    $r = Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out; WhatIf = $true }
    Assert-Equal @('コピーする|a.xlsx|設計/a.xlsx', 'コピーする|b.xlsx|設計/b.xlsx', '見つからない|設計|') $r.Lines
    Assert-True (-not (Test-Path -LiteralPath $out)) '-WhatIf ではコピーせず、フォルダも作らない'
    Assert-Match $r.Text '試しに実行したので、コピーしていません'
    # 表紙（文書名）のシートと、表の上の行より、「ファイル名」の列を読む。セルの中の改行は 1 つずつ
    $list = Join-Path $dir 'cover.xlsx'
    New-SheetsBook $list ([ordered]@{ '表紙' = @(@('文書名', '納品一覧'), @('作成者', '山田')); '一覧' = @(@('文書名', '納品一覧', ''), @('', '', ''), @('No', '文書名', 'ファイル名'), @('1', 'A', 'b.xlsx'), @('2', 'C', "c.docx`na")) })
    $r = Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out }
    Assert-Equal @('コピーした|b.xlsx|設計/b.xlsx', 'コピーした|c.docx|設計/c.docx', '同じ名前が複数ある|a|a.xlsx') $r.Lines
    Assert-Match $r.Text '一覧: cover\.xlsx（3 件。シート「一覧」の「ファイル名」の列）'
    Assert-Equal @('コピーした|C|設計/c.docx') @((Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = (Join-Path $dir 'out3'); Column = '文書名' }).Lines | Where-Object { $_ -like 'コピー*' }) '-Column'
    # 見出しの無い CSV は、拡張子の付いた名前の列
    $list = Join-Path $dir 'plain.csv'
    New-ListFile $list @('1,b.xlsx,済', '2,c.docx,未')
    Assert-Equal @('b.xlsx', 'c.docx') @((Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out }).Rows.Name)
    New-ListFile $list @('1,b,済', '2,c,未')
    Assert-Throws { & $CopyTool $list $src $out 6>$null } 'どの列がファイル名か分かりません'
    Assert-Throws { & $CopyTool $list $src $out -Column '納品物' 6>$null } '「納品物」の見出しがありません'
}

Test-Case 'Copy-ListedFile: 保存先と探すフォルダの誤りを知らせ、探すフォルダの中の保存先は探さない。コピーできないファイルがあっても続ける' {
    $dir = New-TestDir
    $src = Join-Path $dir 'src'; $out = Join-Path $src '取り出し'; $list = Join-Path $dir 'list.txt'
    New-SourceTree $src @('a.xlsx', 'b.xlsx')
    New-ListFile $list @('a.xlsx', 'b.xlsx')
    Assert-Throws { & $CopyTool $list 'https://contoso.sharepoint.com/sites/juchu' $out 6>$null } '「同期」を押し'
    Assert-Throws { & $CopyTool $list $src $src 6>$null } '別のフォルダにしてください'
    Assert-Throws { & $CopyTool $list (Join-Path $dir '無い') $out 6>$null } '探すフォルダが見つかりません'
    Assert-Throws { & $CopyTool (Join-Path $dir '無い.txt') $src $out 6>$null } 'ファイル名の一覧が見つかりません'
    $xlsx = Join-Path $dir '結果.xlsx'
    $lock = [System.IO.File]::Open((Join-Path $src 'a.xlsx'), 'Open', 'ReadWrite', 'None')
    try { $r = Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out; OutXlsx = $xlsx } }
    finally { $lock.Dispose() }
    Assert-Equal @('コピーできない', 'コピーした') @($r.Rows.Status)
    Assert-True ([bool]$r.Rows[0].Note) '理由'
    Assert-Match $r.Text '保存先が、探すフォルダの中にあります'
    $sheet = Read-XlsxSheet -Path $xlsx
    Assert-Equal @('結果', '一覧に書いてある名前', 'ファイル', '元のフォルダ') @('A', 'B', 'C', 'D' | ForEach-Object { $sheet.Rows[1][$_] })
    Assert-Equal 1 @($sheet.Links).Count 'コピーしたファイルだけにリンクを付ける'
    $r = Invoke-Copy @{ ListPath = $list; Path = $src; OutDir = $out }
    Assert-Equal @('コピーした', '保存済み') @($r.Rows.Status) '保存先のファイルを、探すファイルに数えない'
}
