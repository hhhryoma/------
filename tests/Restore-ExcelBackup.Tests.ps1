#     Restore-ExcelBackup.ps1 のテスト（ツールが書き換えたファイルを、残しておいた書き換える前の中身に戻す）

$RestoreTool = Join-Path $script:ToolsDir 'Restore-ExcelBackup.ps1'
$RestoreReplace = Join-Path $script:ToolsDir 'Replace-Excel.ps1'

function Invoke-Restore {
    #     実行して、「結果|ファイル」（Lines）・結果（Rows）・画面の表示と警告（Text）を返す
    param([hashtable] $Options)
    $output = @(& $RestoreTool -Force @Options 6>&1 3>&1)
    $isText = { $args[0] -is [System.Management.Automation.InformationRecord] -or $args[0] -is [System.Management.Automation.WarningRecord] }
    $rows = @($output | Where-Object { -not (& $isText $_) })
    return [pscustomobject]@{
        Rows = $rows
        Lines = @($rows | ForEach-Object { '{0}|{1}' -f $_.Status, (ConvertTo-Slash $_.File) } | Sort-Object)
        Text = (@($output | Where-Object { & $isText $_ } | ForEach-Object { "$_" }) -join "`n")
    }
}

function Set-RestoreText {
    #     ブックの文字を置き換える（BackupDir を付けなければ、人が直したのと同じ）
    param([string[]] $Path, [string] $From, [string] $To, [string] $BackupDir)
    $a = @{ Pattern = $From; Replacement = $To; Path = $Path; SimpleMatch = $true; Force = $true }
    if ($BackupDir) { $a['BackupDir'] = $BackupDir }
    $null = & $RestoreReplace @a 6>$null
}

function Get-RestoreHash {
    param([string[]] $Path)
    return @($Path | ForEach-Object { (Get-FileHash -LiteralPath $_).Hash })
}

function New-RestoreBook {
    param([string] $Path, [string] $Text = '受注管理')
    [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($Path))
    New-SheetsBook $Path ([ordered]@{ 'S' = @(@('項目'), @($Text)) })
}

Test-Case 'Restore-ExcelBackup: 置換・表示を整える・提出前チェックの「直す」・シートを足す・版を上げる、で書き換えたファイルを、中身も更新日時も元のとおりに戻す' {
    $root = New-TestDir
    $old = [datetime]::new(2026, 1, 2, 3, 4, 5, [System.DateTimeKind]::Utc)
    $sample = Join-Path (Join-Path (Split-Path $script:ToolsDir -Parent) 'docs') 'design-sample'
    $table = 'DD03_テーブル定義書.xlsx'
    $list = Join-Path $root 'list.csv'
    @('テーブルID', 'T_SHIPMENT') | Set-Content -LiteralPath $list -Encoding UTF8
    $tool = { param($Name) Join-Path $script:ToolsDir $Name }
    $runs = [ordered]@{
        '置換'     = @($table, { param($f, $b) & $RestoreReplace -Pattern '受注' -Replacement '販売' -Path $f -Force -BackupDir $b })
        '表示'     = @('bad.xlsx', { param($f, $b) & (& $tool 'Reset-ExcelView.ps1') -Path $f -BackupDir $b })
        '直す'     = @('bad.xlsx', { param($f, $b) & (& $tool 'Test-ExcelDeliverable.ps1') -Path $f -Fix -BackupDir $b })
        'シート'   = @($table, { param($f, $b) & (& $tool 'New-DesignDocument.ps1') -Book $f -TemplateSheet 'T_ORDER_DETAIL' -List $list -SheetName '{{テーブルID}}' -BackupDir $b })
        '版'       = @($table, { param($f, $b) & (& $tool 'New-DesignDocument.ps1') -Bump -Path $f -Description 'x' -BackupDir $b })
    }
    foreach ($name in $runs.Keys) {
        $from = Join-Path $script:Fixtures ('deliverable/' + $runs[$name][0])
        if ($runs[$name][0] -eq $table) { $from = Join-Path $sample $table }
        $file = Join-Path (New-Item -ItemType Directory -Path (Join-Path $root $name)).FullName $runs[$name][0]
        Copy-Item -LiteralPath $from -Destination $file
        [System.IO.File]::SetLastWriteTimeUtc($file, $old)
        $before = Get-RestoreHash $file
        $backup = Join-Path $root ($name + '_控え')
        $null = & $runs[$name][1] $file $backup 6>$null 3>$null
        $written = Get-RestoreHash $file
        Assert-True ($before -ne $written) "${name}: 書き換えた"

        $r = Invoke-Restore @{ Path = $backup; WhatIf = $true }
        Assert-Equal @('戻す予定|' + $runs[$name][0]) $r.Lines "${name}: 試しに実行"
        Assert-Equal $written (Get-RestoreHash $file) "${name}: 試しに実行では書き換えない"
        $r = Invoke-Restore @{ Path = $backup }
        Assert-Equal @('戻した|' + $runs[$name][0]) $r.Lines $name
        Assert-Equal $before (Get-RestoreHash $file) "${name}: 中身"
        Assert-Equal $old (Get-Item -LiteralPath $file).LastWriteTimeUtc "${name}: 更新日時"
        Assert-Equal @('変更なし|' + $runs[$name][0]) (Invoke-Restore @{ Path = $backup }).Lines "${name}: もう一度"
    }
}

Test-Case 'Restore-ExcelBackup: 別々のフォルダのファイルを、それぞれの元の場所に戻す。-File で一部だけを選べる（名前・ワイルドカード・フルパス・[ ] を含む名前）' {
    $root = New-TestDir
    $files = @('第1回/仕様書.xlsx', '第1回/画面/一覧[改].xlsx', '第2回/仕様書.xlsx') | ForEach-Object { Join-Path $root $_ }
    foreach ($f in $files) { New-RestoreBook $f }
    $before = Get-RestoreHash $files
    $backup = Join-Path $root '控え'
    Set-RestoreText @((Join-Path $root '第1回'), (Join-Path $root '第2回')) '受注' '販売' $backup
    $written = Get-RestoreHash $files

    $r = Invoke-Restore @{ Path = $backup; File = '一覧[改].xlsx' }
    Assert-Equal @('戻した|第1回/画面/一覧[改].xlsx') $r.Lines
    Assert-Match $r.Text '-File に合わない 2 ファイルは、見ていません'
    Assert-Equal @($written[0], $before[1], $written[2]) (Get-RestoreHash $files)
    $r = Invoke-Restore @{ Path = $backup; File = @($files[2], '[だめ', '一覧*') }
    Assert-Equal @('戻した|第2回/仕様書.xlsx', '変更なし|第1回/画面/一覧[改].xlsx') @($r.Lines | Sort-Object { $_ -notlike '戻した*' })
    Assert-Throws { Invoke-Restore @{ Path = $backup; File = '無い.xlsx' } } '-File に合うファイルがありません: 無い.xlsx'
    $r = Invoke-Restore @{ Path = $backup }
    Assert-Equal 1 @($r.Rows | Where-Object Status -eq '戻した').Count
    Assert-Equal $before (Get-RestoreHash $files) '全部戻った'
    Assert-Match $r.Text 'に Replace-Excel\.ps1 が書き換えた 3 ファイル'
}

Test-Case 'Restore-ExcelBackup: 書き換えたあとに直したファイルは戻さずに知らせ、-IncludeChanged で戻す。戻す前のファイルを残し、戻したのも取り消せる' {
    $root = New-TestDir
    $a = Join-Path $root '設計書/A.xlsx'
    $b = Join-Path $root '設計書/B.xlsx'
    New-RestoreBook $a
    New-RestoreBook $b
    $before = Get-RestoreHash @($a, $b)
    $backup = Join-Path $root '控え'
    Set-RestoreText (Join-Path $root '設計書') '受注' '販売' $backup
    Set-RestoreText $b '管理' '統括'   # 人が直した
    $edited = Get-RestoreHash $b

    $r = Invoke-Restore @{ Path = $backup }
    Assert-Equal @('あとから変更|B.xlsx', '戻した|A.xlsx') $r.Lines
    Assert-Match @($r.Rows | Where-Object File -eq 'B.xlsx')[0].Detail '書き換えたあとに直されています（更新: \d{4}/\d\d/\d\d \d\d:\d\d）'
    Assert-Match $r.Text '新しいほうのフォルダから順に戻してください'
    Assert-Equal @($before[0], $edited) (Get-RestoreHash @($a, $b)) '直したファイルは変えない'

    $undo = Join-Path $root '戻す前'
    Assert-Throws { Invoke-Restore @{ Path = $backup; BackupDir = $backup } } '別のフォルダを指定してください'
    $r = Invoke-Restore @{ Path = $backup; IncludeChanged = $true; BackupDir = $undo }
    Assert-Equal @('変更なし|A.xlsx', '戻した|B.xlsx') @($r.Lines | Sort-Object { $_ -like '戻した*' })
    Assert-Match $r.Text '戻す前のファイル: .*戻す前'
    Assert-Equal $before (Get-RestoreHash @($a, $b))
    Assert-Equal $edited (Get-RestoreHash (Join-Path $undo 'B.xlsx')) '戻す前のファイル'
    Assert-Equal @('戻した|B.xlsx') (Invoke-Restore @{ Path = $undo }).Lines '戻したのを取り消す'
    Assert-Equal $edited (Get-RestoreHash $b)
}

Test-Case 'Restore-ExcelBackup: SharePoint がプロパティ（docProps・customXml）を書き足しただけのファイルは、直されたとみなさない' {
    $root = New-TestDir
    $file = Join-Path $root 'A.xlsx'
    New-RestoreBook $file
    $before = Get-RestoreHash $file
    $stamp = {
        param($Path)
        Edit-ZipText $Path '[Content_Types].xml' { param($t) $t.Replace('</Types>', '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>') }
        Edit-ZipText $Path 'xl/_rels/workbook.xml.rels' { param($t) $t.Replace('</Relationships>', '<Relationship Id="rIdSP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/></Relationships>') }
        Set-TestZipParts $Path @{ 'customXml/item1.xml' = '<p:properties xmlns:p="http://schemas.microsoft.com/office/2006/metadata/properties"/>'; 'docProps/custom.xml' = '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"/>' }
    }
    $backup = Join-Path $root '控え'
    Set-RestoreText $file '受注' '販売' $backup
    $written = Get-RestoreHash $file
    & $stamp $file
    Assert-True ($written -ne (Get-RestoreHash $file)) 'バイト列は変わった'
    Assert-Equal @('戻した|A.xlsx') (Invoke-Restore @{ Path = $backup }).Lines
    Assert-Equal $before (Get-RestoreHash $file)
    & $stamp $file
    Assert-Equal @('変更なし|A.xlsx') (Invoke-Restore @{ Path = $backup }).Lines '戻したあとに書き足された'
    # シートの中身が変わっていれば、直されたとみなす
    Set-RestoreText $file '受注' '購買'
    Assert-Equal @('あとから変更|A.xlsx') (Invoke-Restore @{ Path = $backup }).Lines
}

Test-Case 'Restore-ExcelBackup: プロパティだけを書き換えたファイル（提出前チェックの「直す」）も戻す' {
    $root = New-TestDir
    $file = Join-Path $root 'A.xlsx'
    New-RestoreBook $file
    Set-TestZipParts $file @{ 'docProps/core.xml' = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>山田 太郎</dc:creator><cp:lastModifiedBy>山田 太郎</cp:lastModifiedBy></cp:coreProperties>' }
    $before = Get-RestoreHash $file
    $backup = Join-Path $root '控え'
    $null = & (Join-Path $script:ToolsDir 'Test-ExcelDeliverable.ps1') -Path $file -Fix -Check Property -BackupDir $backup 6>$null 3>$null
    Assert-True ($before -ne (Get-RestoreHash $file)) '直した'
    Assert-Equal (Get-FileFingerprint (Join-Path $backup 'A.xlsx')) (Get-FileFingerprint $file) 'シートの中身は同じ'
    Assert-Equal @('戻した|A.xlsx') (Invoke-Restore @{ Path = $backup }).Lines
    Assert-Equal $before (Get-RestoreHash $file)
}

Test-Case 'Restore-ExcelBackup: 同じフォルダに 2 回残したファイルは、最初の前の中身に戻す。2 回の間に人が直していれば戻さない' {
    $root = New-TestDir
    $a = Join-Path $root '設計書/A.xlsx'
    $b = Join-Path $root '設計書/B.xlsx'
    New-RestoreBook $a
    New-RestoreBook $b '受注一覧'
    $before = Get-RestoreHash @($a, $b)
    $backup = Join-Path $root '控え'
    Set-RestoreText (Join-Path $root '設計書') '受注' '販売' $backup
    Set-RestoreText $b '一覧' '明細'       # B だけ、間に人が直した
    Set-RestoreText (Join-Path $root '設計書') '販売' '購買' $backup
    $r = Invoke-Restore @{ Path = $backup }
    Assert-Equal @('あとから変更|B.xlsx', '戻した|A.xlsx') $r.Lines
    Assert-Match @($r.Rows | Where-Object File -eq 'A.xlsx')[0].Detail '2 回書き換えたうちの、最初の前の中身'
    Assert-Equal $before[0] (Get-RestoreHash $a)
}

Test-Case 'Restore-ExcelBackup: 書き換えが途中で終わったファイルは、書き換わっていなければ「変更なし」、中身が違えば戻さずに知らせる。次の記録は新しい行に足す' {
    $root = New-TestDir
    $a = Join-Path $root '設計書/A.xlsx'
    $b = Join-Path $root '設計書/B.xlsx'
    New-RestoreBook $a
    New-RestoreBook $b
    $before = Get-RestoreHash @($a, $b)
    $backup = Join-Path $root '控え'
    # 残したところで止まった: A は書き換える前、B は書き換えた後
    foreach ($f in @($a, $b)) { $null = Save-BackupFile ([pscustomobject]@{ Info = (Get-Item -LiteralPath $f); Root = (Split-Path $f); Relative = (Split-Path $f -Leaf) }) $backup @{} 'Replace-Excel.ps1' }
    Set-RestoreText $b '受注' '販売'
    $csv = [System.IO.File]::ReadAllText((Join-Path $backup '元の場所.csv'))
    Assert-Equal 3 @($csv -split "`r`n").Count '1 ファイル 1 行'
    $r = Invoke-Restore @{ Path = $backup }
    Assert-Equal @('あとから変更|B.xlsx', '変更なし|A.xlsx') $r.Lines
    Assert-Match @($r.Rows | Where-Object File -eq 'B.xlsx')[0].Detail '途中で終わっていて'
    $r = Invoke-Restore @{ Path = $backup; IncludeChanged = $true }
    Assert-Equal @('変更なし|A.xlsx', '戻した|B.xlsx') @($r.Lines | Sort-Object { $_ -like '戻した*' })
    Assert-Equal $before (Get-RestoreHash @($a, $b))
}

Test-Case 'Restore-ExcelBackup: 元の場所に無い・残したファイルが無い・読み取り専用・記録の無いファイルは、戻さずに理由を知らせる' {
    $root = New-TestDir
    $files = @('A', 'B', 'C', 'D') | ForEach-Object { Join-Path $root "設計書/$_.xlsx" }
    foreach ($f in $files) { New-RestoreBook $f }
    $backup = Join-Path $root '控え'
    Set-RestoreText (Join-Path $root '設計書') '受注' '販売' $backup
    Move-Item -LiteralPath $files[0] -Destination (Join-Path $root '設計書/A_改名.xlsx')
    Remove-Item -LiteralPath (Join-Path $backup 'B.xlsx')
    Set-ItemProperty -LiteralPath $files[2] -Name IsReadOnly -Value $true
    [System.IO.File]::WriteAllText((Join-Path $backup 'メモ.txt'), 'x')
    try {
        $r = Invoke-Restore @{ Path = $backup }
        Assert-Equal @('戻した|D.xlsx', '戻せない|A.xlsx', '戻せない|B.xlsx', '戻せない|C.xlsx') @($r.Lines | Sort-Object { $_ -notlike '戻した*' }, { $_ })
        $detail = { param($n) @($r.Rows | Where-Object File -eq $n)[0].Detail }
        Assert-Match (& $detail 'A.xlsx') '元の場所にファイルがありません'
        Assert-Match (& $detail 'B.xlsx') '残したファイルが、このフォルダにありません'
        Assert-Match (& $detail 'C.xlsx') '読み取り専用'
        Assert-Match $r.Text '元の場所の記録が無いファイルが 1 件あります.*メモ\.txt'
        $hint = @($r.Text -split "`n" | Where-Object { $_ -match '書き換える前の中身は残っています' })
        Assert-Equal 1 $hint.Count
        Assert-Match $hint[0] '控え[\\/]A\.xlsx、.*控え[\\/]C\.xlsx' '残したファイルの場所'
        Assert-NotMatch $hint[0] 'B\.xlsx' '残っていないファイルは書かない'
        Assert-True (-not (Test-Path -LiteralPath $files[0])) '名前を変えたファイルを、元の名前で作らない'
    }
    finally { Set-ItemProperty -LiteralPath $files[2] -Name IsReadOnly -Value $false }
}

Test-Case 'Restore-ExcelBackup: 開いているファイルは書き換えずに失敗として知らせ、ほかのファイルは戻す' {
    $root = New-TestDir
    $a = Join-Path $root '設計書/A.xlsx'
    $b = Join-Path $root '設計書/B.xlsx'
    New-RestoreBook $a
    New-RestoreBook $b
    $before = Get-RestoreHash @($a, $b)
    $backup = Join-Path $root '控え'
    Set-RestoreText (Join-Path $root '設計書') '受注' '販売' $backup
    $written = Get-RestoreHash $a
    $fs = [System.IO.File]::Open($a, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
    try { $r = Invoke-Restore @{ Path = $backup } } finally { $fs.Dispose() }
    Assert-Equal @('失敗|A.xlsx', '戻した|B.xlsx') @($r.Lines | Sort-Object { $_ -like '戻した*' })
    Assert-Match $r.Text 'ファイルを開いているため戻せません'
    Assert-Equal @($written, $before[1]) (Get-RestoreHash @($a, $b))
}

Test-Case 'Restore-ExcelBackup: フォルダの選び間違いを知らせる（無い・残したフォルダでない・親のフォルダ・記録の無い古い控え・フォルダの外を指す記録）' {
    $root = New-TestDir
    Assert-Throws { Invoke-Restore @{ Path = (Join-Path $root '無い') } } 'フォルダが見つかりません'
    Assert-Throws { Invoke-Restore @{ Path = $root } } '書き換える前のファイルを残したフォルダではありません'
    $file = Join-Path $root '設計書/A.xlsx'
    New-RestoreBook $file
    Set-RestoreText $file '受注' '販売' (Join-Path $root '結果/書き換える前_1')
    Assert-Throws { Invoke-Restore @{ Path = (Join-Path $root '結果') } } 'このフォルダの中には 1 個あります（いちばん新しいもの: .*書き換える前_1）'
    $csv = Join-Path $root '結果/書き換える前_1/元の場所.csv'
    $text = [System.IO.File]::ReadAllText($csv)
    [System.IO.File]::WriteAllText($csv, $text.Replace('"A.xlsx"', '"../../設計書/A.xlsx"'))
    Assert-Throws { Invoke-Restore @{ Path = (Join-Path $root '結果/書き換える前_1') } } '元の場所の記録に、ファイルがありません'
    Remove-Item -LiteralPath $csv
    Assert-Throws { Invoke-Restore @{ Path = (Join-Path $root '結果/書き換える前_1') } } '元の場所の記録（元の場所.csv）がありません'
}

Test-Case 'Restore-ExcelBackup: Get-Help でヘルプが表示される' {
    $h = Get-Help $RestoreTool -Full
    Assert-Match $h.Synopsis '書き換える前の中身に戻します'
    Assert-Equal @('BackupDir', 'File', 'Force', 'IncludeChanged', 'Path') @($h.parameters.parameter | Where-Object { @('WhatIf', 'Confirm') -notcontains $_.name } | ForEach-Object { $_.name } | Sort-Object)
}

Test-Case 'Restore-ExcelBackup: 置換でファイルの名前も変えていれば、名前とリンクも元に戻す。続けて 2 回変えたときも、戻したのを取り消すときも同じ' {
    $dir = New-TestDir
    New-RestoreBook (Join-Path $dir '受注一覧.xlsx')
    New-RestoreBook (Join-Path $dir 'sub/受注.xlsx') '名前だけ'
    New-RestoreBook (Join-Path $dir '目次.xlsx') '目次'
    Edit-ZipText (Join-Path $dir '目次.xlsx') 'xl/worksheets/sheet1.xml' { param($x) $x -replace '</sheetData>', '<row r="8"><c r="A8"><f>HYPERLINK("受注一覧.xlsx","x")</f><v>0</v></c></row></sheetData>' }
    $paths = @('受注一覧.xlsx', 'sub/受注.xlsx', '目次.xlsx' | ForEach-Object { Join-Path $dir $_ })
    $before = Get-RestoreHash $paths
    $backup = Join-Path (New-TestDir) '置換前'
    $null = & $RestoreReplace 受注 販売 $dir -SimpleMatch -IncludeFileName -Force -BackupDir $backup 6>$null
    $null = & $RestoreReplace 販売 発注 $dir -SimpleMatch -IncludeFileName -Force -BackupDir $backup 6>$null
    $names = { @(Get-ChildItem -LiteralPath $dir -Recurse -File -Name | ForEach-Object { ConvertTo-Slash $_ } | Sort-Object) }
    Assert-Equal @('sub/発注.xlsx', '発注一覧.xlsx', '目次.xlsx' | Sort-Object) (& $names)

    $r = Invoke-Restore @{ Path = $backup; WhatIf = $true }
    Assert-Equal @('sub/発注.xlsx', '発注一覧.xlsx', '目次.xlsx' | Sort-Object) (& $names) '試しに実行では変えない'
    Assert-Match (@($r.Rows | ForEach-Object { $_.Detail }) -join "`n") '名前だけを「発注\.xlsx」から「受注\.xlsx」に戻します'

    $undo = Join-Path (New-TestDir) '戻す前'
    $r = Invoke-Restore @{ Path = $backup; BackupDir = $undo }
    Assert-Equal @('戻した|sub/受注.xlsx', '戻した|受注一覧.xlsx', '戻した|目次.xlsx' | Sort-Object) $r.Lines
    Assert-Equal $before (Get-RestoreHash $paths) '名前も中身も元のとおり'
    Assert-Equal 3 (& $names).Count
    Assert-NotMatch $r.Text 'リンクは切れる'
    Assert-Equal @('変更なし') @((Invoke-Restore @{ Path = $backup }).Rows | ForEach-Object { $_.Status } | Select-Object -Unique) 'もう一度戻しても何も変わらない'

    # 戻したのを取り消す
    $r = Invoke-Restore @{ Path = $undo }
    Assert-Equal @('戻した') @($r.Rows | ForEach-Object { $_.Status } | Select-Object -Unique)
    Assert-Equal @('sub/発注.xlsx', '発注一覧.xlsx', '目次.xlsx' | Sort-Object) (& $names)

    # 一部だけを戻すと、リンクが切れることを知らせる（変えた後の名前でも選べる）
    $r = Invoke-Restore @{ Path = $backup; File = '発注一覧.xlsx' }
    Assert-Equal @('戻した|受注一覧.xlsx') $r.Lines
    Assert-Match $r.Text '1 ファイルの名前を元に戻しました。戻していないファイルから、このファイルへのリンクは切れることがあります'
}

Test-Case 'Restore-ExcelBackup: 元の名前のファイルがもうあれば、名前を変えたファイルは戻さない。人が元の名前に戻したファイルは中身だけを戻す。前の版の記録にも名前を足せる' {
    $dir = New-TestDir
    New-RestoreBook (Join-Path $dir '受注1.xlsx')
    New-RestoreBook (Join-Path $dir '受注2.xlsx')
    $backup = Join-Path (New-TestDir) '置換前'
    # 変えた後の名前の列が無い、前の版の記録
    [void][System.IO.Directory]::CreateDirectory($backup)
    [System.IO.File]::WriteAllText((Join-Path $backup '元の場所.csv'), "残したファイル,元の場所,ツール,残した日時,書き換えた後の中身`r`n", (New-Object System.Text.UTF8Encoding($true)))
    $before = Get-RestoreHash (Join-Path $dir '受注2.xlsx')
    $null = & $RestoreReplace 受注 販売 $dir -SimpleMatch -IncludeFileName -Force -BackupDir $backup 6>$null
    New-RestoreBook (Join-Path $dir '受注1.xlsx') '新しく作った'
    [System.IO.File]::Move((Join-Path $dir '販売2.xlsx'), (Join-Path $dir '受注2.xlsx'))
    $r = Invoke-Restore @{ Path = $backup }
    Assert-Equal @('戻した|受注2.xlsx', '戻せない|受注1.xlsx' | Sort-Object) $r.Lines
    Assert-Match (@($r.Rows | ForEach-Object { $_.Detail }) -join "`n") '元の名前のファイルがもうあるため、「販売1\.xlsx」を元の名前に戻せません'
    Assert-Equal $before (Get-RestoreHash (Join-Path $dir '受注2.xlsx'))
    Assert-True (Test-Path -LiteralPath (Join-Path $dir '販売1.xlsx'))
}
