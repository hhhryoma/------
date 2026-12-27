#     Convert-OldFormat.ps1 のテスト。実際の変換は Excel・Word が必要なため、代わりの部品（New-FakeOffice）を使って、
#     呼び出し方・後始末・保存したあとの処理（リンクの付け替えなど）を確かめる（実際の Excel・Word での変換は確かめていない）

$ConvertOld = Join-Path $script:ToolsDir 'Convert-OldFormat.ps1'

function New-OldFile {
    #     中身が元のままかを確かめるための、古い形式のファイル（代わりの部品は、中身を読まない）
    param([string] $Dir, [string[]] $Names)
    foreach ($n in $Names) {
        $path = Join-Path $Dir $n
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path))
        [System.IO.File]::WriteAllText($path, "元の中身 $n")
    }
}

function New-FakeOffice {
    #     Excel・Word の代わり。呼ばれたことを Calls に記録し、保存は New に渡したファイル（元のファイル名 → 新しい形式の中身のファイル）を写して行う。
    #     名前に「保護」を含むファイルは開けず、「書けない」を含むファイルは途中まで書いて失敗し、「マクロ」を含むファイルにはマクロがあるものとする。
    #     Missing: 入っていないソフト（Excel・Word）、LeftOpen: 使う人が開いたままのファイルの数
    param([hashtable] $New = @{}, [string] $Missing, [int] $LeftOpen)
    $calls = New-Object System.Collections.Generic.List[string]
    $sample = Join-Path $script:Fixtures 'grep/sample.xlsx'
    $save = {
        $calls.Add(('Save {0},{1}' -f [System.IO.Path]::GetFileName([string]$args[0]), $args[1]))
        if ($this.Name -like '*書けない*') { [System.IO.File]::WriteAllText($args[0], '途中'); throw 'ディスクの空き領域が不足しています' }
        $from = $sample
        if ($New.ContainsKey($this.Name)) { $from = $New[$this.Name] }
        [System.IO.File]::Copy($from, $args[0])
        return '戻り値'
    }.GetNewClosure()
    $close = { $calls.Add("Close $($args[0])"); return '戻り値' }.GetNewClosure()
    $open = {
        $name = [System.IO.Path]::GetFileName([string]$args[0])
        $calls.Add("Open $name 読み取り専用 $($args[2])")
        if ($name -like '*保護*') { throw 'パスワードが正しくありません' }
        $file = [pscustomobject]@{ Name = $name; HasVBProject = ($name -like '*マクロ*'); Excel4MacroSheets = [pscustomobject]@{ Count = [int]($name -like '*4.0*') } }
        $file | Add-Member -MemberType ScriptMethod -Name SaveAs -Value $save
        $file | Add-Member -MemberType ScriptMethod -Name SaveAs2 -Value $save
        $file | Add-Member -MemberType ScriptMethod -Name Close -Value $close
        return $file
    }.GetNewClosure()
    $quit = { $calls.Add("Quit $($this.Kind) マクロ $($this.AutomationSecurity)") }.GetNewClosure()
    $files = [pscustomobject]@{ Count = $LeftOpen }
    $files | Add-Member -MemberType ScriptMethod -Name Open -Value $open
    $apps = @{}
    foreach ($kind in 'Excel', 'Word') {
        $apps[$kind] = [pscustomobject]@{ Kind = $kind; Visible = $true; DisplayAlerts = $null; AutomationSecurity = 1; AskToUpdateLinks = $true; EnableEvents = $true; ScreenUpdating = $true; UserControl = $false; Workbooks = $files; Documents = $files }
        $apps[$kind] | Add-Member -MemberType ScriptMethod -Name Quit -Value $quit
    }
    return [pscustomobject]@{ Calls = $calls; Apps = $apps; Missing = $Missing }
}

function Invoke-ConvertOld {
    #     代わりの部品で実行し、結果の行を元のファイル名ごとに返す。画面の表示と警告は $script:ConvertHost に入れる
    param($Office, [hashtable] $Options)
    $replaced = {
        if ($args[0] -eq '-ComObject') {
            $kind = ([string]$args[1]).Split('.')[0]
            $Office.Calls.Add("Start $kind")
            if ($Office.Missing -eq $kind) { throw 'クラスが登録されていません' }
            return $Office.Apps[$kind]
        }
        Microsoft.PowerShell.Utility\New-Object @args
    }.GetNewClosure()
    $rows = New-Object System.Collections.Generic.List[object]
    Set-Item -Path 'function:global:New-Object' -Value $replaced
    try { $script:ConvertHost = Get-HostText { & $ConvertOld @Options 3>&1 | ForEach-Object { if ($_ -is [System.Management.Automation.WarningRecord]) { Write-Host "警告: $_" } else { $rows.Add($_) } } } }
    finally { Remove-Item -Path 'function:global:New-Object' }
    $byName = @{}
    foreach ($r in $rows) { $byName[$r.Name.Replace('\', '/')] = $r }
    return $byName
}

function New-LinkedBook {
    #     リンクのあるブック（Book: ほかのブックを参照する数式のリンク先、Link: ハイパーリンクのリンク先、Formula: 数式）
    param([string[]] $Link, [string] $Book, [string] $Formula)
    $path = Join-Path (New-TestDir) 'book.xlsx'
    New-SheetsBook $path ([ordered]@{ 一覧 = @(@('番号'), @('1')) })
    $rels = { param($Targets) '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ((@($Targets | ForEach-Object { '<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{1}" TargetMode="External"/>' -f [guid]::NewGuid().ToString('N').Substring(0, 6), [System.Security.SecurityElement]::Escape($_) })) -join '') + '</Relationships>' }
    $parts = @{ 'xl/worksheets/_rels/sheet1.xml.rels' = (& $rels $Link) }
    if ($Book) { $parts['xl/externalLinks/_rels/externalLink1.xml.rels'] = (& $rels @($Book)) }
    Set-TestZipParts $path $parts
    if ($Formula) { Edit-ZipText $path 'xl/worksheets/sheet1.xml' { param($t) $t.Replace('</sheetData>', '<row r="9"><c r="A9"><f>' + [System.Security.SecurityElement]::Escape($Formula) + '</f></c></row></sheetData>') } }
    return $path
}

function Get-LinkTargets {
    param([string] $Path, [string] $Part)
    return @([regex]::Matches((Read-ZipEntryText $Path $Part), ' Target="([^"]*)"') | ForEach-Object { $_.Groups[1].Value }) -join '|'
}

Test-Case 'Convert-OldFormat: フォルダの中の .xls・.xlsb・.doc を、同じフォルダに新しい形式で保存する。元のファイルは変えず、マクロのあるものは .xlsm・.docm にする' {
    $src = New-TestDir
    New-OldFile $src '一覧.xls', '基本設計/画面.XLSB', '基本設計/マクロ付き.xls', '基本設計/4.0 の表.xls', '手順.doc', 'マクロの手順.doc', '~$手順.doc', '説明.ppt', '雛形.xlt', 'メモ.txt'
    Copy-Item -LiteralPath (Join-Path $script:Fixtures 'grep/sample.xlsx') -Destination (Join-Path $src '新しい表.xlsx')
    $before = @(Get-ChildItem -LiteralPath $src -Recurse -File | Sort-Object FullName | ForEach-Object { '{0}|{1}|{2}' -f $_.FullName, $_.Length, $_.LastWriteTimeUtc.Ticks }) -join "`n"
    $office = New-FakeOffice
    $xlsx = Join-Path (New-TestDir) '結果.xlsx'
    $r = Invoke-ConvertOld $office @{ Path = $src; OutXlsx = $xlsx }
    foreach ($e in @(@('一覧.xls', '一覧.xlsx'), @('基本設計/画面.XLSB', '画面.xlsx'), @('基本設計/マクロ付き.xls', 'マクロ付き.xlsm'), @('基本設計/4.0 の表.xls', '4.0 の表.xlsm'), @('手順.doc', '手順.docx'), @('マクロの手順.doc', 'マクロの手順.docm'))) {
        Assert-Equal "変えた|$($e[1])" ('{0}|{1}' -f $r[$e[0]].Status, $r[$e[0]].NewName) $e[0]
        Assert-Equal ([System.IO.Path]::GetDirectoryName($r[$e[0]].Source)) ([System.IO.Path]::GetDirectoryName($r[$e[0]].Destination)) $e[0]
        Assert-True (Test-Path -LiteralPath $r[$e[0]].Destination) $e[0]
    }
    Assert-Equal 6 $r.Count
    Assert-Match $r['基本設計/マクロ付き.xls'].Note 'マクロがあるので、\.xlsm にした'
    $after = @(Get-ChildItem -LiteralPath $src -Recurse -File | Where-Object { $before.Contains($_.FullName + '|') } | Sort-Object FullName | ForEach-Object { '{0}|{1}|{2}' -f $_.FullName, $_.Length, $_.LastWriteTimeUtc.Ticks }) -join "`n"
    Assert-Equal $before $after '元のファイルは変わらない'
    # 読み取り専用で開き、保存せずに閉じる。Excel・Word は 1 回ずつ起動して、終わらせる
    $calls = $office.Calls.ToArray()
    Assert-Equal 'Start Excel|Start Word' (@($calls -like 'Start *' | Sort-Object) -join '|')
    Assert-Equal 6 @($calls -match '^Open .* 読み取り専用 True$').Count
    foreach ($c in 'Save 一覧.xlsx,51', 'Save マクロ付き.xlsm,52', 'Save 手順.docx,12', 'Save マクロの手順.docm,13') { Assert-True ($calls -contains $c) $c }
    Assert-Equal '4|2' ('{0}|{1}' -f @($calls -eq 'Close False').Count, @($calls -eq 'Close 0').Count)
    Assert-Equal 'Quit Excel マクロ 3|Quit Word マクロ 3' (@($calls -like 'Quit *' | Sort-Object) -join '|')
    Assert-Match $script:ConvertHost '結果: 変えた 6'
    Assert-Match $script:ConvertHost '警告: 古い形式でも、PowerPoint・テンプレート・アドインは変えていません（2 件: (雛形\.xlt、説明\.ppt|説明\.ppt、雛形\.xlt)）'
    Assert-Match $script:ConvertHost '元のファイルも残しています。両方あると、検索などで同じ内容が 2 回出ます'
    $sheet = Read-XlsxSheet -Path $xlsx -Index 1
    Assert-Equal '結果|元のファイル|新しい形式のファイル' ('{0}|{1}|{2}' -f $sheet.Rows[1]['A'], $sheet.Rows[1]['B'], $sheet.Rows[1]['C'])
    Assert-Equal 7 $sheet.Rows.Count
}

Test-Case 'Convert-OldFormat: もう一度実行すると、新しい形式のファイルがあるものは上書きせずに残し、残りだけを変える。元のファイルのほうが新しいときは知らせる' {
    $src = New-TestDir
    New-OldFile $src '一覧.xls', '一覧.xlsb', '画面.xls', '帳票.xls'
    foreach ($n in '画面.xlsm', '帳票.xlsx') { [System.IO.File]::WriteAllText((Join-Path $src $n), '人が直した中身') }
    (Get-Item -LiteralPath (Join-Path $src '画面.xls')).LastWriteTime = (Get-Date).AddDays(1)
    (Get-Item -LiteralPath (Join-Path $src '帳票.xls')).LastWriteTime = (Get-Date).AddDays(-1)
    $r = Invoke-ConvertOld (New-FakeOffice) @{ Path = $src }
    # 変えると同じ名前になるファイルが一緒にあるときは、2 つめに番号を付ける
    Assert-Equal '変えた 一覧.xlsx|変えた 一覧 (2).xlsx|もうある 画面.xlsm|もうある 帳票.xlsx' (@('一覧.xls', '一覧.xlsb', '画面.xls', '帳票.xls' | ForEach-Object { '{0} {1}' -f $r[$_].Status, $r[$_].NewName }) -join '|')
    Assert-Equal '人が直した中身' ([System.IO.File]::ReadAllText((Join-Path $src '画面.xlsm')))
    Assert-Match $script:ConvertHost '警告: 同じ名前の新しい形式のファイルが先にあるので変えていませんが、元のファイルのほうが新しいものが 1 件あります: 画面\.xls。'
    $office = New-FakeOffice
    $r = Invoke-ConvertOld $office @{ Path = $src }
    Assert-Equal 4 @($r.Values | Where-Object { $_.Status -eq 'もうある' }).Count
    Assert-Equal 0 $office.Calls.Count '変えるファイルが無ければ、Excel を起動しない'
    Assert-Equal 8 @(Get-ChildItem -LiteralPath $src -File).Count '「一覧 (3)」のようなファイルを増やさない'
}

Test-Case 'Convert-OldFormat: 開けない・保存できないファイルがあっても残りを続け、理由を知らせる（結果の一覧も保存する）。書きかけのファイルは残さない' {
    $src = New-TestDir
    New-OldFile $src '保護された表.xls', '書けない表.xls', '一覧.xls', '手順.doc', '議事録.doc'
    $office = New-FakeOffice -Missing Word
    $xlsx = Join-Path (New-TestDir) '結果.xlsx'
    $r = Invoke-ConvertOld $office @{ Path = $src; OutXlsx = $xlsx }
    Assert-Equal '変えられない|変えられない|変えた|変えられない|変えられない' (@('保護された表.xls', '書けない表.xls', '一覧.xls', '手順.doc', '議事録.doc' | ForEach-Object { $r[$_].Status }) -join '|')
    Assert-Equal 4 @((Read-XlsxSheet -Path $xlsx -Index 1).Rows.Values | Where-Object { $_['A'] -eq '変えられない' }).Count
    Assert-Match $r['保護された表.xls'].Note 'パスワードを外してから、もう一度実行してください'
    Assert-Match $r['書けない表.xls'].Note 'ディスクの空き領域が不足しています'
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $src '書けない表.xlsx'))) '書きかけのファイルを残さない'
    Assert-Equal 1 @($office.Calls -eq 'Start Word').Count '起動できなかった Word を、何度も起動しようとしない'
    Assert-Match $script:ConvertHost '警告: 変えられなかったファイルが 2 件あります: (議事録\.doc、手順\.doc|手順\.doc、議事録\.doc)。Word を起動できません'
    Assert-Match $script:ConvertHost '警告: 変えられなかったファイルが 1 件あります: 保護された表\.xls。'
}

Test-Case 'Convert-OldFormat: -WhatIf は保存せず Excel・Word も起動しない。古い形式の無いフォルダ・無いパス・新しい形式のファイルを指定したときは、そのことを知らせる' {
    $src = New-TestDir
    New-OldFile $src '一覧.xls', '中/手順.doc'
    $office = New-FakeOffice
    $r = Invoke-ConvertOld $office @{ Path = $src; WhatIf = $true }
    Assert-Equal '変える 一覧.xlsx|変える 手順.docx' (@('一覧.xls', '中/手順.doc' | ForEach-Object { '{0} {1}' -f $r[$_].Status, $r[$_].NewName }) -join '|')
    Assert-Equal 0 $office.Calls.Count
    Assert-Equal 2 @(Get-ChildItem -LiteralPath $src -Recurse -File).Count
    Assert-Match $script:ConvertHost '試しに実行したので、保存していません'
    Assert-NotMatch $script:ConvertHost 'What if'
    $r = Invoke-ConvertOld $office @{ Path = $src; NoRecurse = $true; WhatIf = $true }
    Assert-Equal 1 $r.Count
    $new = Join-Path $script:Fixtures 'grep/sample.xlsx'
    $r = Invoke-ConvertOld $office @{ Path = $new }
    Assert-Equal 0 $r.Count
    Assert-Match $script:ConvertHost '警告: 古い形式（\.xls・\.xlsb・\.doc）ではないので、変えません: .*sample\.xlsx'
    Assert-Match $script:ConvertHost '古い形式（\.xls・\.xlsb・\.doc）のファイルはありませんでした'
    Assert-Throws { Invoke-ConvertOld $office @{ Path = (Join-Path $src '無い') } } '見つかりません'
}

Test-Case 'Convert-OldFormat: 変えたファイルどうしのリンクは新しいファイルに付け替える。付け替えないリンク（HYPERLINK の数式・変えていないファイルのもの）は、ファイルの名前を知らせる' {
    $src = New-TestDir
    New-OldFile $src '画面 一覧.xls', '帳票&印刷.xlsb', '下/手順.doc', '下/目次.doc'
    New-WordDoc (Join-Path $src '残っている.docx') @('本文')
    $abs = 'file:///' + (Join-Path $src '画面 一覧.xls').TrimStart('/')
    $book = New-LinkedBook -Link '%E5%B8%B3%E7%A5%A8&%E5%8D%B0%E5%88%B7.xlsb#明細!A1', $abs, 'https://example.com/画面 一覧.xls', '下/手順.doc', '一覧でない.xls', 'mailto:a@example.com' -Book '帳票&印刷.xlsb'
    $byFormula = New-LinkedBook -Link '../ほか.xls' -Formula 'HYPERLINK("下\手順.doc","手順")'
    $doc = Join-Path (New-TestDir) 'doc.docx'
    New-WordDoc $doc @('本文')
    Set-TestZipParts $doc @{ 'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x/styles" Target="styles.xml"/><Relationship TargetMode="External" Target="../画面%20一覧.xls#一覧!B2" Id="rId2" Type="x/hyperlink"/></Relationships>' }
    # 変えていない文書から、変えたファイルへのリンク
    $other = New-LinkedBook -Link '画面%20一覧.xls'
    Copy-Item -LiteralPath $other -Destination (Join-Path $src '案内.xlsx')
    $otherBefore = [System.IO.File]::ReadAllBytes((Join-Path $src '案内.xlsx')).Length
    $new = @{ '画面 一覧.xls' = $book; '帳票&印刷.xlsb' = $byFormula; '手順.doc' = $doc; '目次.doc' = (Join-Path $src '残っている.docx') }
    $r = Invoke-ConvertOld (New-FakeOffice -New $new) @{ Path = $src }
    $expected = '%E5%B8%B3%E7%A5%A8&amp;%E5%8D%B0%E5%88%B7.xlsx#明細!A1|' + ($abs -replace '\.xls$', '.xlsx') + '|https://example.com/画面 一覧.xls|下/手順.docx|一覧でない.xls|mailto:a@example.com'
    Assert-Equal $expected (Get-LinkTargets $r['画面 一覧.xls'].Destination 'xl/worksheets/_rels/sheet1.xml.rels')
    Assert-Equal '帳票&amp;印刷.xlsx' (Get-LinkTargets $r['画面 一覧.xls'].Destination 'xl/externalLinks/_rels/externalLink1.xml.rels')
    Assert-Equal 'styles.xml|../画面%20一覧.xlsx#一覧!B2' (Get-LinkTargets $r['下/手順.doc'].Destination 'word/_rels/document.xml.rels')
    Assert-Equal 'リンク 4 件を、新しい形式のファイルに付け替えた' $r['画面 一覧.xls'].Note
    Assert-Equal '' $r['下/目次.doc'].Note
    Assert-Match $script:ConvertHost '変えたファイルどうしのリンク 5 件は、新しい形式のファイルを開くように付け替えました'
    Assert-Match $script:ConvertHost '警告: 元の古いファイルを開くリンクが残っているかもしれないファイルが 2 件あります: (案内\.xlsx、帳票&印刷\.xlsx|帳票&印刷\.xlsx、案内\.xlsx)。'
    Assert-Equal $otherBefore ([System.IO.File]::ReadAllBytes((Join-Path $src '案内.xlsx')).Length) '変えていないファイルは書き換えない'
}

Test-Case 'Convert-OldFormat: -OutDir は、フォルダの分け方のまま別のフォルダに保存し、その中のファイルどうしのリンクにする' {
    $src = New-TestDir
    New-OldFile $src '画面/一覧.xls', '共通/手順 1.doc', '共通/一覧.xls', '共通/一覧.xlsb'
    $out = Join-Path (New-TestDir) '新 形式'
    # Excel は保存先からの相対パスか絶対パスにし、Word は元の相対パスのまま残すことがある
    $abs = 'file:///' + (Join-Path $src '共通/手順 1.doc').TrimStart('/')
    $book = New-LinkedBook -Link ($abs + '#目次'), '../共通/一覧.xlsb'
    $r = Invoke-ConvertOld (New-FakeOffice -New @{ '一覧.xls' = $book }) @{ Path = $src; OutDir = $out }
    Assert-Equal (Join-Path $out (Join-Path '画面' '一覧.xlsx')) $r['画面/一覧.xls'].Destination
    Assert-Equal '一覧.xlsx|一覧 (2).xlsx' (@(@('共通/一覧.xls', '共通/一覧.xlsb') | ForEach-Object { $r[$_].NewName } | Sort-Object -Descending) -join '|')
    $links = @((Get-LinkTargets $r['画面/一覧.xls'].Destination 'xl/worksheets/_rels/sheet1.xml.rels') -split '\|' | ForEach-Object { [uri]::UnescapeDataString($_) })
    Assert-Equal "../共通/手順 1.docx#目次|../共通/$($r['共通/一覧.xlsb'].NewName)" ($links -join '|')
    Assert-Equal 4 @(Get-ChildItem -LiteralPath $src -Recurse -File).Count '元のフォルダには何も足さない'
    Assert-Match $script:ConvertHost '保存先: '
    Assert-NotMatch $script:ConvertHost '元のファイルも残しています'
}

Test-Case 'Convert-OldFormat: 実行中に使う人が Excel・Word で開いたファイルがあれば、終わらせずに表示する' {
    $src = New-TestDir
    New-OldFile $src '一覧.xls', '手順.doc'
    $office = New-FakeOffice -LeftOpen 1
    $r = Invoke-ConvertOld $office @{ Path = $src }
    Assert-Equal 2 @($r.Values | Where-Object { $_.Status -eq '変えた' }).Count
    Assert-Equal 0 @($office.Calls -like 'Quit *').Count
    Assert-Equal 'True|True|True|-1' ('{0}|{1}|{2}|{3}' -f $office.Apps.Excel.Visible, $office.Apps.Excel.ScreenUpdating, $office.Apps.Word.Visible, $office.Apps.Word.DisplayAlerts)
}

Test-Case 'Convert-OldFormat: 古い形式を扱えないという知らせに書いた処理の名前は、画面に出る名前と同じ' {
    $data = Import-PowerShellDataFile -LiteralPath (Join-Path $script:ToolsDir 'gui/ツールの一覧.psd1')
    $label = @($data.Tools | Where-Object { $_.Id -eq 'ConvertOld' })[0].Label
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -Force -DisableNameChecking
    Assert-True ((Get-OldFormatHint '.xlsx').StartsWith("「$label」（Convert-OldFormat.ps1）で .xlsx にすると")) (Get-OldFormatHint '.xlsx')
    $dir = New-TestDir
    New-OldFile $dir '手順.doc', '一覧.xls'
    $text = Get-HostText { & (Join-Path $script:ToolsDir 'Replace-Excel.ps1') 'あ' 'い' $dir -IncludeWord -WhatIf }
    foreach ($e in '.xlsx', '.docx') { Assert-Match $text ([regex]::Escape("「$label」（Convert-OldFormat.ps1）で $e にすると扱えます")) }
}
