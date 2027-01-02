#     Start-ExcelTools.ps1（画面）と ExcelToolsGui.psm1 のテスト。
#     入力欄・引数・実行は画面を使わずにどの OS でも、画面（Windows Forms）は Windows で、表示せずに操作して確かめる

$GuiModule = Join-Path $script:ToolsDir 'ExcelToolsGui.psm1'
$StartTool = Join-Path $script:ToolsDir 'Start-ExcelTools.ps1'
Import-Module $GuiModule -Force -DisableNameChecking

function Get-TestEntry {
    param([string] $Id)
    return @((Get-GuiCatalog).Tools | Where-Object Id -eq $Id)[0]
}

function Get-FieldKeys {
    #     入力欄を「名前:種類（[] は複数・* は必須）」の並びにする
    param($Fields)
    return @($Fields | ForEach-Object { '{0}:{1}{2}{3}' -f $_.Name, $_.Kind, $(if ($_.Multiple) { '[]' } else { '' }), $(if ($_.Required) { '*' } else { '' }) })
}

Test-Case 'Start-ExcelTools: ツールの一覧のすべての処理で入力欄を作れ、導入と「送る」のほかのツールはすべて一覧にある' {
    $catalog = Get-GuiCatalog
    $listed = @($catalog.Tools | ForEach-Object { $_.Tool } | Sort-Object -Unique)
    $tools = @(Get-ChildItem -LiteralPath $script:ToolsDir -Filter '*.ps1' | Where-Object { $_.Name -notmatch '^(Install-|Invoke-SendTo|Start-ExcelTools)' } | ForEach-Object { $_.Name })
    Assert-Equal @() @($tools | Where-Object { $listed -notcontains $_ }) '一覧に無いツール（gui\ツールの一覧.psd1 に足してください）'
    $kinds = @('Text', 'File', 'Folder', 'Path', 'SaveFile', 'SaveFolder', 'Number', 'Date', 'Switch', 'Choice')
    foreach ($t in $catalog.Tools) {
        $fields = Get-GuiFields $t
        Assert-Equal @($t.Main) @($fields | Where-Object Main | ForEach-Object { $_.Name }) "$($t.Id) の最初の入力欄"
        Assert-Equal @() @($fields | Where-Object { $kinds -notcontains $_.Kind -or -not $_.Label } | ForEach-Object { $_.Name }) "$($t.Id) の入力欄の種類と名前"
        foreach ($o in $t.Output) { Assert-Equal 'SaveFile' (@($fields | Where-Object Name -eq $o)[0].Kind) "$($t.Id) の結果の欄 $o" }
        foreach ($o in $t.Open) { Assert-True (@($fields | Where-Object Name -eq $o).Count -eq 1) "$($t.Id) の開く欄 $o" }
        Assert-True ($catalog.Groups.Name -contains $t.Group) "$($t.Id) の分類"
    }
}

Test-Case 'Start-ExcelTools: イメージ図のある処理は、図のファイルがそろっている。無い図は飛ばす' {
    $data = Import-PowerShellDataFile -LiteralPath (Join-Path $script:ToolsDir 'gui/ツールの一覧.psd1')
    $named = @($data.Tools | Where-Object { $_.ContainsKey('Image') } | ForEach-Object { $_.Image } | Sort-Object -Unique)
    $files = @(Get-ChildItem -LiteralPath (Join-Path $script:ToolsDir 'gui/images') -File | ForEach-Object { $_.Name } | Sort-Object)
    Assert-Equal $files $named 'gui\images の図と、ツールの一覧の Image'
    $catalog = Get-GuiCatalog
    foreach ($t in @($data.Tools | Where-Object { $_.ContainsKey('Image') })) {
        $entry = @($catalog.Tools | Where-Object Id -eq $t.Id)[0]
        Assert-Equal $t.Image (Split-Path -Leaf $entry.ImagePath) "$($t.Id) の図"
    }

    # 図の無い処理（Image を書いていない）も一覧に出せる
    $path = Join-Path (New-TestDir) '一覧.psd1'
    [System.IO.File]::WriteAllText($path, "@{ Groups = @(@{ Name = '分類'; For = '担当者' }); Tools = @(@{ Id = 'A'; Label = '図の無い処理'; Group = '分類'; Tool = 'Search-Excel.ps1' }) }", (New-Object System.Text.UTF8Encoding($true)))
    Assert-Equal '' (Get-GuiCatalog $path).Tools[0].ImagePath '図の無い処理'
    Assert-Equal '' (Get-GuiImagePath '無い図.png') '図のファイルが無くても止まらない'
}

Test-Case 'Start-ExcelTools: イメージ図のある処理だけに「イメージ図」のボタンを出し、「ツールの説明」でも図を見られる' -WindowsOnly {
    $dir = New-TestDir
    $form = New-GuiWindow -SettingsPath (Join-Path $dir '画面の設定.json') -Tool 'Merge' -Quiet
    try {
        $s = Get-GuiState
        Assert-True $s.ImageShown '図のある処理'
        Assert-Match (Show-GuiToolHelp -Image) 'Merge-Excel'

        # イメージ図のボタンでは図を、ツールの説明のボタンでは説明を、先に見せる
        $help = New-GuiHelpForm $s.Entry '説明の文' -Image
        try {
            $tabs = $help.Controls[0]
            Assert-Equal '説明|イメージ図' (@($tabs.TabPages | ForEach-Object { $_.Text }) -join '|')
            Assert-Equal 'イメージ図' $tabs.SelectedTab.Text
            # 図は画面の幅に合わせて縮める（縦横の比は変えない）
            $panel = $tabs.TabPages[1].Controls[0]
            foreach ($width in 900, 500) {
                $panel.Dock = [System.Windows.Forms.DockStyle]::None
                $panel.Size = New-Object System.Drawing.Size($width, 400)
                Update-GuiPicture $panel
                $image = $panel.Controls[0].Image
                Assert-True ($image.Width -le $width -and $image.Width -gt $width - 60) "図の幅 $($image.Width)（画面 $width）"
                Assert-True ([Math]::Abs($image.Height / $image.Width - $panel.Tag.Height / $panel.Tag.Width) -lt 0.01) '縦横の比'
            }
        }
        finally { $help.Dispose() }
        $help = New-GuiHelpForm $s.Entry '説明の文'
        try { Assert-Equal '説明' $help.Controls[0].SelectedTab.Text } finally { $help.Dispose() }

        # 図の無い処理では、ボタンを出さず、説明だけを見せる
        @($s.Catalog.Tools | Where-Object Id -eq 'Check')[0].ImagePath = ''
        Select-GuiTool 'Check'
        Assert-True (-not $s.ImageShown) '図の無い処理'
        $help = New-GuiHelpForm $s.Entry '説明の文'
        try { Assert-Equal '説明の文' $help.Controls[0].Text } finally { $help.Dispose() }
    }
    finally { $form.Dispose() }
}

Test-Case 'Start-ExcelTools: 入力欄の種類・名前・必須は、ツールの引数とヘルプとツールの一覧から決まる' {
    $search = Get-GuiFields (Get-TestEntry 'Search')
    Assert-Equal @('Pattern:Text*', 'Path:Path[]*', 'SimpleMatch:Switch', 'IncludeWord:Switch', 'OutXlsx:SaveFile') (Get-FieldKeys @($search | Where-Object Main))
    Assert-Equal '探す文字' $search[0].Label 'ツールの一覧の名前'
    $target = @($search | Where-Object Name -eq 'Target')[0]
    Assert-Equal 'Choice|True|Value' ('{0}|{1}|{2}' -f $target.Kind, $target.Multiple, $target.Choices[0]) '選択肢（ValidateSet）は選ぶ欄'
    Assert-Equal '.xlsx' @($search | Where-Object Name -eq 'OutXlsx')[0].Extension
    Assert-True (@($search | Where-Object Name -eq 'Open').Count -eq 0) '画面で使えない引数（-Open）は出さない'
    Assert-Equal $true (@($search | Where-Object Name -eq 'SimpleMatch')[0].Default) '最初の値'

    # 引数のセットごとの処理（差分は旧・新、版を続けて比べるは版の一覧）
    Assert-Equal @('Old:Path*', 'New:Path*', 'OutHtml:SaveFile', 'OutXlsx:SaveFile') (Get-FieldKeys @(Get-GuiFields (Get-TestEntry 'Compare') | Where-Object Main))
    Assert-Equal @('Versions:Path[]*', 'OutHtml:SaveFile', 'OutXlsx:SaveFile') (Get-FieldKeys @(Get-GuiFields (Get-TestEntry 'CompareVersions') | Where-Object Main))
    $bump = Get-GuiFields (Get-TestEntry 'Bump')
    Assert-True (@($bump | Where-Object { @('Bump', 'Template', 'Book') -contains $_.Name }).Count -eq 0) '版を上げるは -Bump を付けて渡し、ほかのセットの引数は出さない'

    # ヘルプから: 日付・数・名前（ファイルを選ぶ欄にしない）・保存先のフォルダ・ファイルとフォルダ
    $progress = Get-GuiFields (Get-TestEntry 'Progress')
    Assert-Equal 'Date' @($progress | Where-Object Name -eq 'AsOf')[0].Kind
    Assert-Equal 'File' @($progress | Where-Object Name -eq 'FillTemplate')[0].Kind 'テンプレートのファイル'
    $newDoc = Get-GuiFields (Get-TestEntry 'NewDoc')
    Assert-Equal 'Text|Text' ('{0}|{1}' -f @($newDoc | Where-Object Name -eq 'FileName')[0].Kind, @($newDoc | Where-Object Name -eq 'ListSheet')[0].Kind) 'ファイル名・シートの名前は文字'
    Assert-Equal 'SaveFolder' @($newDoc | Where-Object Name -eq 'OutDir')[0].Kind
    Assert-Equal 'Number' @(Get-GuiFields (Get-TestEntry 'Effort') | Where-Object Name -eq 'HoursPerDay')[0].Kind
    Assert-Equal 'Path' @(Get-GuiFields (Get-TestEntry 'Quality') | Where-Object Name -eq 'Config')[0].Kind '括弧の中の「。」で文を切らない（設定ファイルか、それを置いたフォルダ）'
    Assert-Equal 'SaveFile' @(Get-GuiFields (Get-TestEntry 'Pdf') | Where-Object Name -eq 'LogPath')[0].Kind '「保存します」の CSV は保存先'
    Assert-Equal @('Path:Path[]*', 'Checklist:File', 'OutDir:SaveFolder*', 'Baseline:Path', 'Recheck:Path') (Get-FieldKeys @(Get-GuiFields (Get-TestEntry 'Review') | Where-Object Main)) 'AI レビューは前の版・前のレビュー結果（ファイルかフォルダ）も最初から出す'
    $help = { param($Id, $Name) @(Get-GuiFields (Get-TestEntry $Id) | Where-Object Name -eq $Name)[0].Help }
    Assert-Equal '改訂履歴のシート名の正規表現' (Get-GuiLabel -Help (& $help 'Compare' 'HistorySheet') -Name 'HistorySheet') 'ヘルプからの名前（長いときは最後の「、」のあと）'
    Assert-Equal '結果を CSV に保存します' (Get-GuiLabel -Help (& $help 'Search' 'OutCsv') -Name 'OutCsv') '括弧を除いても、英数字と日本語の間の空白は残す（CSV（UTF-8・BOM 付き）に保存）'
    Assert-Equal '設計書の一覧を Excel に保存します' (Get-GuiLabel -Help '設計書（Word を含む）の一覧を Excel（xlsx）に保存します。続きの文。' -Name 'OutXlsx') '日本語の間の括弧は詰める'
    Assert-Match (Get-GuiFileFilter ([pscustomobject]@{ Kind = 'Paths'; Extension = ''; Help = 'Excel・Word のフォルダまたはファイル。' })) '^Excel・Word \([^|]*\)\|[^|]*\*\.docx' 'Word も選べる引数では、Word のファイルも一覧に出す'
    Assert-NotMatch (Get-GuiFileFilter ([pscustomobject]@{ Kind = 'Paths'; Extension = ''; Help = 'Excel のフォルダまたはファイル。' })) 'docx'
}

Test-Case 'Start-ExcelTools: すべての処理で、すべての入力欄に、短く分かりやすい説明がある' {
    $catalog = Get-GuiCatalog
    $usedCommon = @{}
    foreach ($t in $catalog.Tools) {
        $fields = @(Get-GuiFields $t)
        $names = @($fields | ForEach-Object { $_.Name })
        foreach ($part in 'Labels', 'Notes', 'Details') { Assert-Equal @() @($t.$part.Keys | Where-Object { $names -notcontains $_ }) "$($t.Id) の $part にある、入力欄に無い名前" }
        foreach ($f in @($fields | Where-Object { -not $_.Main })) {
            Assert-True (-not $t.Labels.ContainsKey($f.Name) -and -not $t.Notes.ContainsKey($f.Name)) "$($t.Id): 「詳細な設定」の欄は Details に書く（$($f.Name)）"
            if (-not $t.Details.ContainsKey($f.Name)) { $usedCommon[$f.Name] = 1 + [int]$usedCommon[$f.Name] }
        }
        Assert-Equal @() @($fields | Where-Object { $_.Main -and $t.Details.ContainsKey($_.Name) } | ForEach-Object { $_.Name }) "$($t.Id) の Details にある、最初から見せる欄"
    }
    $common = $catalog.Tools[0].Common
    Assert-Equal @() @($common.Keys | Where-Object { [int]$usedCommon[$_] -lt 2 }) 'Common にある、2 つ以上の処理で使っていない名前'
    foreach ($pair in @(@($common.Values) + @($catalog.Tools | ForEach-Object { @($_.Details.Values) }) | Where-Object { $_ -is [string] })) { throw "「名前, 短い説明」の 2 つを書いていない: $pair" }

    # PowerShell を知らない人には分からない言葉（引数の名前・スクリプトの名前など）
    $jargon = '(?<![A-Za-z0-9])-[A-Za-z]{2,}|\.ps1|\.NET|ワイルドカード|カレントフォルダ|文字列|オブジェクト'
    foreach ($entry in $catalog.Tools) {
        $label = $entry.Label
        Assert-True ($entry.Summary.Length -le 80) "${label}: 説明が長い（$($entry.Summary.Length) 文字）"
        Assert-NotMatch $entry.Summary $jargon "${label}: 説明"
        $fields = @(Get-GuiFields $entry)
        Assert-Equal @() @($fields | Group-Object Label | Where-Object Count -gt 1 | ForEach-Object { $_.Name }) "${label}: 同じ名前の欄"
        foreach ($f in $fields) {
            Assert-True ($f.Note -ne $f.Help) "${label}: 「$($f.Label)」（$($f.Name)）の短い説明が無い（最初から見せる欄は Notes、ほかは Details に書く）"
            Assert-True ($f.Note -or $entry.Output -contains $f.Name) "${label}: 「$($f.Label)」の説明が空"
            # 選択肢の欄は、選択肢（英語の名前）の意味も書くので長くてよい。画面では 220 文字まで出る
            $max = $(if ($f.Kind -eq 'Choice') { 180 } else { 100 })
            Assert-True ($f.Note.Length -le $max) "${label}: 「$($f.Label)」の説明が長い（$($f.Note.Length) 文字）"
            # DB の名前と文字コードは、選択肢の名前だけで分かる
            if ($f.Kind -eq 'Choice' -and @('Database', 'Encoding') -notcontains $f.Name) {
                $silent = @($f.Choices | Where-Object { $_ -match '^[A-Za-z]+$' -and $f.Note.IndexOf($_) -lt 0 })
                Assert-Equal @() $silent "${label}: 「$($f.Label)」の説明に、意味を書いていない選択肢"
            }
            Assert-True ($f.Label.Length -le 25) "${label}: 「$($f.Label)」の名前が長い"
            Assert-NotMatch ($f.Label + $f.Note) $jargon "${label}: 「$($f.Label)」"
            Assert-True ($f.Help.Length -gt 0 -and $f.Help -ne $f.Note) "${label}: ヘルプはそのまま残す（$($f.Name)）"
        }
    }

    # 短い説明を書いていない欄は、ツールのヘルプを出す
    $bare = Join-Path (New-TestDir) '一覧.psd1'
    [System.IO.File]::WriteAllText($bare, "@{ Groups = @(@{ Name = 'A'; For = '担当者' }); Tools = @(@{ Id = 'BareSearch'; Label = '探す'; Group = 'A'; Tool = 'Search-Excel.ps1'; Main = @('Pattern') }) }", (New-Object System.Text.UTF8Encoding($true)))
    $target = @(Get-GuiFields @((Get-GuiCatalog $bare).Tools)[0] | Where-Object Name -eq 'Target')[0]
    Assert-Equal $target.Help $target.Note
    Assert-True ($target.Help.Length -gt 0)
}

Test-Case 'Start-ExcelTools: 入力から引数を作る（空は渡さず、必須の欠け・数と日付の誤りを知らせ、ワイルドカードのパスは逃がす）' {
    $search = Get-TestEntry 'Search'
    $fields = Get-GuiFields $search
    $r = ConvertTo-GuiArguments $search $fields @{ Pattern = '受注'; Path = @('D:\設計書[旧]', ' "D:\b" ', ''); SimpleMatch = $true; IncludeWord = $false; Target = [string[]]@('Value', 'Comment'); OutXlsx = '' }
    Assert-Equal 0 $r.Errors.Count ($r.Errors -join ' / ')
    Assert-Equal @('Pattern', 'Path', 'SimpleMatch', 'Target') @($r.Arguments.Keys) '空・選ばないスイッチは渡さない'
    Assert-Equal @('D:\設計書`[旧`]', 'D:\b') $r.Arguments['Path'] 'ワイルドカードを使える引数のパスは逃がし、前後の空白と引用符は除く'
    Assert-Equal @('Value', 'Comment') $r.Arguments['Target']

    $r = ConvertTo-GuiArguments $search $fields @{ Pattern = ''; Path = @() }
    Assert-Equal @('「探す文字」を入れてください', '「探すファイル・フォルダ」を入れてください') $r.Errors
    Assert-Equal @('Pattern', 'Path') $r.ErrorFields '誤りのある欄'
    $r = ConvertTo-GuiArguments $search $fields @{ Pattern = ' "OK" '; Path = @('D:') }
    Assert-Equal ' "OK" ' $r.Arguments['Pattern'] '探す文字は入力のまま（前後の空白と引用符を除かない）'

    # 置換: 全角の空白を半角に・空欄なら消す
    $replace = Get-TestEntry 'Replace'
    $replaceFields = Get-GuiFields $replace
    $r = ConvertTo-GuiArguments $replace $replaceFields @{ Pattern = '　'; Replacement = ' '; Path = @('D:') }
    Assert-Equal '[　]→[ ]' ('[{0}]→[{1}]' -f $r.Arguments['Pattern'], $r.Arguments['Replacement']) '空白だけの入力も渡す'
    $r = ConvertTo-GuiArguments $replace $replaceFields @{ Pattern = '(仮)'; Replacement = ''; Path = @('D:') }
    Assert-True ($r.Arguments.Contains('Replacement') -and $r.Arguments['Replacement'] -eq '') '置き換えた後の文字が空欄なら、空の文字を渡す（消す）'
    Assert-Match (Format-GuiCommandLine 'Replace-Excel.ps1' $r.Arguments) "-Replacement ''"

    $effort = Get-TestEntry 'Effort'
    $r = ConvertTo-GuiArguments $effort (Get-GuiFields $effort) @{ Path = @('a.xlsx'); HoursPerDay = '７.５'; Tolerance = 'たくさん'; AsOf = '2026/10/20' }
    Assert-Equal @('「知らせる超過の割合」は数で入れてください') $r.Errors
    Assert-Equal @('Tolerance') $r.ErrorFields
    Assert-Equal '7.5' ([string]$r.Arguments['HoursPerDay']) '全角の数字も読む'
    Assert-True ($r.Arguments['AsOf'] -is [datetime] -and $r.Arguments['AsOf'].Day -eq 20) '日付の引数には日付を渡す'
    $wareki = Invoke-InWareki { ConvertTo-GuiArguments $effort (Get-GuiFields $effort) @{ Path = @('a.xlsx'); AsOf = '2026/10/20' } }
    Assert-Equal '2026-10-20' $wareki.Arguments['AsOf'].ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture) '和暦の設定でも、入れた日付は西暦として読む'

    $consistency = Get-TestEntry 'Consistency'
    $r = ConvertTo-GuiArguments $consistency (Get-GuiFields $consistency) @{ Path = @('x'); Where = 'T_ORDER, E0001、C005' }
    Assert-Equal @('T_ORDER', 'E0001', 'C005') $r.Arguments['Where'] '複数の文字はカンマ・読点で区切る'

    $bump = Get-TestEntry 'Bump'
    $r = ConvertTo-GuiArguments $bump (Get-GuiFields $bump) @{ Path = @('a_v1.0.xlsx'); Description = '誤記の修正' }
    Assert-Equal $true $r.Arguments['Bump'] 'いつも付ける引数（Fixed）'
}

Test-Case 'Start-ExcelTools: 2 つのフォルダの旧・新は、フォルダの更新日時でなく、中のファイルの版数（無ければ中のファイルの更新日時）で決める' {
    $dir = New-TestDir
    $first = Join-Path $dir '提出/第1回'; $second = Join-Path $dir '提出/第2回'
    New-Item -ItemType Directory -Path $first, $second -Force | Out-Null
    foreach ($f in @('受注一覧_v1.0.xlsx', '受注登録_v1.0.xlsx', '共通_v1.0.xlsx')) { [System.IO.File]::WriteAllText((Join-Path $first $f), 'x') }
    foreach ($f in @('受注一覧_v1.1.xlsx', '受注登録_v1.0.xlsx', '共通_v1.0.xlsx')) { [System.IO.File]::WriteAllText((Join-Path $second $f), 'x') }
    # 旧のフォルダのファイルを Excel で開くと、~$ のファイルができて消え、フォルダの更新日時が新しくなる
    (Get-Item -LiteralPath $second).LastWriteTime = (Get-Date).AddDays(-1)
    (Get-Item -LiteralPath $first).LastWriteTime = Get-Date
    $order = Get-GuiOldNewOrder @($second, $first) -Detail
    Assert-Equal @($first, $second) $order.Paths
    Assert-Match $order.Rule 'フォルダの中のファイルの版数'
    Assert-Equal $false $order.ByTime
    Assert-Equal @($first, $second) (Get-GuiOldNewOrder @($first, $second)) '-Detail が無ければパスだけ'

    # 版数の無いフォルダは、中でいちばん新しいファイル（~$ のファイルは見ない）の更新日時
    $a = Join-Path $dir 'A'; $b = Join-Path $dir 'B'
    New-Item -ItemType Directory -Path $a, $b | Out-Null
    foreach ($p in @((Join-Path $a '設計書.xlsx'), (Join-Path $b '設計書.xlsx'), (Join-Path $a '~$設計書.xlsx'))) { [System.IO.File]::WriteAllText($p, 'x') }
    (Get-Item -LiteralPath (Join-Path $a '設計書.xlsx')).LastWriteTime = (Get-Date).AddDays(-2)
    (Get-Item -LiteralPath (Join-Path $b '設計書.xlsx')).LastWriteTime = (Get-Date).AddDays(-1)
    (Get-Item -LiteralPath $b).LastWriteTime = (Get-Date).AddDays(-3)
    $order = Get-GuiOldNewOrder @($b, $a) -Detail
    Assert-Equal @($a, $b) $order.Paths
    Assert-Match $order.Rule 'いちばん新しいファイルの更新日時'
    Assert-Equal $true $order.ByTime
}

Test-Case 'Start-ExcelTools: 結果の既定の保存先（名前_日時。同じ名前があれば連番）と、同じことをするコマンド・PowerShell の画面で実行するスクリプト' {
    $dir = New-TestDir
    $compare = Get-TestEntry 'Compare'
    $fields = Get-GuiFields $compare
    $now = Get-Date '2026-10-23 10:15:00'
    [System.IO.File]::WriteAllText((Join-Path $dir '差分_20261023_101500.html'), '')
    $outs = Get-GuiDefaultOutputs $compare $fields @{ OutXlsx = 'D:\自分で決めた.xlsx' } -Dir $dir -Now $now
    Assert-Equal @('OutHtml') @($outs.Keys) '入れてある欄はそのまま'
    Assert-Equal '差分_20261023_101500(2).html' (Split-Path -Leaf $outs['OutHtml'])

    $arguments = [ordered]@{ Old = "D:\旧'版"; New = 'D:\新'; KeyColumn = [string[]]@('物理名', '項目ID'); NoRecurse = $true; AsOf = (Get-Date '2026-10-20'); MinBugs = 5 }
    Assert-Equal "& 'C:\tools\Compare-Excel.ps1' -Old 'D:\旧''版' -New 'D:\新' -KeyColumn '物理名', '項目ID' -NoRecurse -AsOf ([datetime]'2026-10-20') -MinBugs 5" (Format-GuiCommandLine 'C:\tools\Compare-Excel.ps1' $arguments)
    Assert-Equal "([datetime]'2026-10-20')" (Invoke-InWareki { ConvertTo-GuiLiteral ([datetime]'2026-10-20') }) '和暦の設定でも、日付は西暦で書く'
    Assert-Equal "([datetime]'2026-10-20')|09:05:03" (Invoke-InDashDate { '{0}|{1}' -f (ConvertTo-GuiLiteral ([datetime]'2026-10-20')), (Format-GuiTime ([datetime]'2026-10-20 09:05:03')) }) '日付・時刻の区切りを変えた設定でも、- と : で書く'

    # フォルダに保存する処理の結果: 実行を始めてから書いた Excel を、文字や古いファイルより先にする
    $results = Join-Path $dir '報告'
    New-Item -ItemType Directory -Path (Join-Path $results 'sub') -Force | Out-Null
    $start = Get-Date
    foreach ($n in @('古い.xlsx', '報告.txt', '報告.xlsx', 'メモ.docx', 'sub/中.xlsx')) { [System.IO.File]::WriteAllText((Join-Path $results $n), 'x') }
    (Get-Item -LiteralPath (Join-Path $results '古い.xlsx')).LastWriteTime = $start.AddDays(-1)
    Assert-Equal '報告.xlsx' (Split-Path -Leaf (Find-GuiNewResult $results $start.AddSeconds(-2)))
    Remove-Item -LiteralPath (Join-Path $results '報告.xlsx')
    Assert-Equal '報告.txt' (Split-Path -Leaf (Find-GuiNewResult $results $start.AddSeconds(-2))) 'Excel が無ければ文字'
    Assert-Equal $null (Find-GuiNewResult $results $start.AddMinutes(1)) '実行のあとに書いたものが無い'

    # 旧・新の順（版数があれば版数、無ければ更新日時）
    $v10 = Join-Path $dir '画面設計書_v1.10.xlsx'
    $v9 = Join-Path $dir '画面設計書_v1.9.xlsx'
    foreach ($p in @($v10, $v9)) { [System.IO.File]::WriteAllText($p, 'x') }
    Assert-Equal @($v9, $v10) (Get-GuiOldNewOrder @($v10, $v9)) '版数は数で比べる（1.9 → 1.10）'
    $a = Join-Path $dir 'a.xlsx'
    $b = Join-Path $dir 'b.xlsx'
    foreach ($p in @($a, $b)) { [System.IO.File]::WriteAllText($p, 'x') }
    (Get-Item -LiteralPath $a).LastWriteTime = (Get-Date).AddDays(-1)
    Assert-Equal @($a, $b) (Get-GuiOldNewOrder @($b, $a)) '版数が無ければ更新日時の古い方が旧'

    $old = Join-Path $dir '実行_old.ps1'
    [System.IO.File]::WriteAllText($old, '')
    (Get-Item -LiteralPath $old).LastWriteTime = (Get-Date).AddDays(-2)
    $script = New-GuiConsoleScript 'C:\tools\Invoke-QualityAnalysis.ps1' $arguments '定性分析' -Dir $dir
    Assert-True (-not (Test-Path -LiteralPath $old)) '前に作った古いスクリプトは消す'
    $text = [System.IO.File]::ReadAllText($script)
    Assert-Match $text ([regex]::Escape("`$arguments['KeyColumn'] = @('物理名', '項目ID')"))
    Assert-Match $text 'Enter キーを押すと閉じます'
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($script, [ref]$null, [ref]$errors)
    Assert-Equal 0 @($errors).Count 'PowerShell のスクリプトとして読める'
}

Test-Case 'Start-ExcelTools: 書き換える前のファイルの保存先が空欄なら、既定の保存先を使う（入れてあるとき・直さないとき・欄の無い処理では使わない）' {
    $dir = New-TestDir
    $now = Get-Date '2026-10-23 10:15:00'
    $get = { param($Id, $Values) $e = Get-TestEntry $Id; $f = Get-GuiFields $e; Get-GuiDefaultBackupDir $e $f (ConvertTo-GuiArguments $e $f $Values).Arguments -Dir $dir -Now $now }
    $expected = Join-Path $dir '書き換える前_20261023_101500'
    Assert-Equal $expected (& $get 'Replace' @{ Pattern = 'a'; Replacement = 'b'; Path = @('D:'); BackupDir = '' })
    Assert-Equal $expected (& $get 'ResetView' @{ Path = @('D:') })
    Assert-Equal $expected (& $get 'Check' @{ Path = @('D:'); Fix = $true })
    Assert-Equal $expected (& $get 'AddSheet' @{ Book = 'D:\a.xlsx'; TemplateSheet = '雛形'; List = 'D:\b.csv'; SheetName = '{{ID}}' }) 'シートを足す'
    Assert-Equal $expected (& $get 'Bump' @{ Path = @('D:') }) '版を上げる'
    Assert-Equal '' (& $get 'NewDoc' @{ Template = 'D:\a.xlsx'; List = 'D:\b.csv'; OutDir = 'D:' }) '新しく作るだけの処理'
    Assert-Equal '' (& $get 'Check' @{ Path = @('D:') }) 'チェックだけのとき'
    Assert-Equal '' (& $get 'Replace' @{ Pattern = 'a'; Path = @('D:'); BackupDir = 'D:\控え' }) '入れてあるとき'
    Assert-Equal '' (& $get 'Search' @{ Pattern = 'a'; Path = @('D:') }) '欄の無い処理'
    New-Item -ItemType Directory -Path $expected | Out-Null
    Assert-Equal ($expected + '(2)') (& $get 'ResetView' @{ Path = @('D:') }) '同じ名前があれば連番'
    Assert-Equal (Join-Path $dir '元に戻す前_20261023_101500') (& $get 'Restore' @{ Path = 'D:\控え' }) '元に戻す処理は、名前を分ける'
    # 書き換える前のファイルを残せるツールは、どれも実行の前に確認を出す（確認のときに保存先を決めて見せるため）
    foreach ($t in (Get-GuiCatalog).Tools) {
        if (@(Get-GuiFields $t | Where-Object Name -eq 'BackupDir').Count -gt 0) { Assert-True ([bool]$t.Confirm) "$($t.Id): 確認の文が無い" }
    }
}

Test-Case 'Start-ExcelTools: 元に戻す処理には、最後に書き換えたときのフォルダ、無ければいちばん新しい「書き換える前_日時」を最初から入れる' {
    $dir = New-TestDir
    Assert-Equal '' (Get-GuiLatestBackup '' (Join-Path $dir '無い')) '保存先がまだ無い'
    Assert-Equal '' (Get-GuiLatestBackup '' $dir) '残したものが無い'
    foreach ($name in @('書き換える前_20261023_101500', '書き換える前_20261024_090000', '書き換える前_20261025_090000', '元に戻す前_20261026_090000', '別の控え')) {
        New-Item -ItemType Directory -Path (Join-Path $dir $name) | Out-Null
        # 25 日のものは、記録を付けるようになる前のツールが残した（どこに戻すか分からない）
        if ($name -notlike '*20261025*') { [System.IO.File]::WriteAllText((Join-Path (Join-Path $dir $name) '元の場所.csv'), 'x') }
    }
    Assert-Equal (Join-Path $dir '書き換える前_20261024_090000') (Get-GuiLatestBackup '' $dir) '記録のある、いちばん新しいもの。「元に戻す前」は選ばない'
    Assert-Equal (Join-Path $dir '別の控え') (Get-GuiLatestBackup (Join-Path $dir '別の控え') $dir) '最後に書き換えたときのフォルダ'
    Assert-Equal (Join-Path $dir '書き換える前_20261024_090000') (Get-GuiLatestBackup (Join-Path $dir '消した控え') $dir) '最後のフォルダを消したとき'
    $entry = @((Get-GuiCatalog).Tools | Where-Object { $_.LatestBackup })
    Assert-Equal @('Restore|Path') @($entry | ForEach-Object { '{0}|{1}' -f $_.Id, $_.LatestBackup })
}

Test-Case 'Start-ExcelTools: 検索の結果から置き換える処理には、最後の検索の結果、無ければいちばん新しい「検索_日時.xlsx」を最初から入れる' {
    $dir = New-TestDir
    Assert-Equal '' (Get-GuiLatestResult '' '検索' (Join-Path $dir '無い')) '保存先がまだ無い'
    Assert-Equal '' (Get-GuiLatestResult '' '検索' $dir) '検索していない'
    foreach ($name in @('検索_20261227_235959.xlsx', '検索_20261228_090000.xlsx', '検索_20261228_090000(2).xlsx', '検索_メモ.xlsx', '~$検索_20261229_090000.xlsx', '置換_20261230_090000.xlsx', '別名.xlsx')) { [System.IO.File]::WriteAllText((Join-Path $dir $name), 'x') }
    Assert-Equal (Join-Path $dir '検索_20261228_090000(2).xlsx') (Get-GuiLatestResult '' '検索' $dir)
    Assert-Equal (Join-Path $dir '別名.xlsx') (Get-GuiLatestResult (Join-Path $dir '別名.xlsx') '検索' $dir) 'この画面で最後に作った結果'
    Assert-Equal (Join-Path $dir '検索_20261228_090000(2).xlsx') (Get-GuiLatestResult (Join-Path $dir '消した.xlsx') '検索' $dir) '最後の結果を消したとき'
    $catalog = Get-GuiCatalog
    $entry = @($catalog.Tools | Where-Object { $_.LatestResult.Count -gt 0 })
    Assert-Equal @('ReplaceFound|SearchResult=Search', 'DupApply|Plan=DupFind', 'TermsApply|Plan=Terms') @($entry | ForEach-Object { $e = $_; $e.LatestResult.Keys | ForEach-Object { '{0}|{1}={2}' -f $e.Id, $_, $e.LatestResult[$_] } })
    Assert-Equal @('SearchResult', 'BackupDir', 'OutXlsx') @(Get-GuiFields $entry[0] | ForEach-Object { $_.Name }) 'ほかの欄は出さない'
    Assert-Equal '検索' @($catalog.Tools | Where-Object Id -eq $entry[0].LatestResult['SearchResult'])[0].OutputName
    Assert-True (@(Get-GuiFields (Get-TestEntry 'Replace') | ForEach-Object { $_.Name }) -notcontains 'SearchResult')
}

Test-Case 'Start-ExcelTools: 画面で検索すると、「検索の結果から置き換える」にその結果が最初から入り、書いた行だけを置き換える' -WindowsOnly {
    $dir = New-TestDir
    $file = Join-Path $dir '一覧.xlsx'
    New-SheetsBook $file ([ordered]@{ '一覧' = @(@('項目'), @('得意先名'), @('得意先名')) })
    $list = Join-Path (New-TestDir) '見つけた一覧.xlsx'
    $form = New-GuiWindow -SettingsPath (Join-Path $dir '画面の設定.json') -Tool 'Search' -Quiet
    try {
        $s = Get-GuiState
        Set-GuiValue 'Pattern' '得意先'; Set-GuiValue 'Path' @($file); Set-GuiValue 'OutXlsx' $list
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Equal '終わりました' $s.Status.Text
        Assert-Match $s.Log.Text 'この結果の「置換後」に書いて保存し、「検索の結果から置き換える」を選んでください'
        # 何も見つからなかった検索では案内せず、前の結果を覚えておく
        Set-GuiValue 'Pattern' '無い語'; Set-GuiValue 'OutXlsx' (Join-Path $dir '0件.xlsx')
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '0 件ヒット'
        Assert-Equal 1 ([regex]::Matches($s.Log.Text, 'この結果の「置換後」に書いて').Count) '案内は、見つかったときだけ'
        Set-WrittenText $list @{ '一覧!A3|値' = '請求先名' }
        Select-GuiTool 'ReplaceFound'
        Assert-Equal $list ([string](Get-GuiValues)['SearchResult']) '最初から入っている検索の結果'
        Assert-True $s.WhatIf.Checked '最初は「試しに実行」'
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '1 ファイル・1 か所を置換します。[\s\S]+一覧!A3  値: 得意先名 → 請求先名'
        Assert-True ((Get-Texts $file) -contains '一覧!A3=得意先名') '試しに実行では変えない'
        $s.WhatIf.Checked = $false
        $s.QuietAnswer = $true
        Set-GuiValue 'BackupDir' (Join-Path $dir '控え')
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Equal @('一覧!A1=項目', '一覧!A2=得意先名', '一覧!A3=請求先名') (Get-Texts $file)
    }
    finally { $form.Dispose() }
}

Test-Case 'Start-ExcelTools: 画面で重複した ID を見つけると、「選んだとおりに ID を振り直す」にその結果が最初から入り、選んだとおりに書き換える' -WindowsOnly {
    $s1 = New-DuplicateSample
    $form = New-GuiWindow -SettingsPath (Join-Path $s1.Dir '画面の設定.json') -Tool 'DupFind' -Quiet
    try {
        $s = Get-GuiState
        Assert-True (-not $s.WhatIfShown) '1 回目は何も書き換えない'
        Set-GuiValue 'Path' @($s1.List); Set-GuiValue 'DesignPath' @($s1.Design); Set-GuiValue 'OutXlsx' $s1.Plan
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Equal '終わりました。確かめてほしいこと 1 件' $s.Status.Text
        Assert-Match $s.Log.Text '次は、できた Excel の「使っている所」のシートの黄色の欄を ▼ から選んで保存し、閉じてから「選んだとおりに ID を振り直す」を選んでください。\s+確かめてほしいこと 1 件:\s+[^\r\n]*一覧に無い ID を使っている所があります（1 種類・1 か所）: E009（' '表の後にもう一度出す'
        Select-GuiTool 'DupApply'
        Assert-Equal $s1.Plan ([string](Get-GuiValues)['Plan']) '最初から入っている 1 回目の結果'
        Assert-True $s.WhatIf.Checked '最初は「試しに実行」'
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text 'ID を振り直す予定です（まだ書き換えていません）: 一覧 2 行'
        Assert-Equal 'E001' (Read-XlsxSheet $s1.List).Rows[4]['B']
        Set-GuiValue 'UseHint' $true
        $s.WhatIf.Checked = $false
        $s.QuietAnswer = $true
        Set-GuiValue 'BackupDir' (Join-Path $s1.Dir '控え')
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Equal 'E010' (Read-XlsxSheet $s1.List).Rows[4]['B']
        Assert-True ((Get-Texts $s1.Screen) -contains 'チェック!B4=日付形式（E002）、受注日以降（E011）') '手がかりのとおり'
        Assert-Match $s.Log.Text '確かめてほしいこと 1 件[\s\S]+どの ID のことか選んでいない所があります'
    }
    finally { $form.Dispose() }
}

Test-Case 'Start-ExcelTools: 画面で表記ゆれを見つけると、「選んだとおりに表記をそろえる」にその結果が最初から入り、選んだとおりに書き換える' -WindowsOnly {
    $dir = New-TestDir
    $book = Join-Path $dir '仕様書.xlsx'
    New-SheetsBook $book ([ordered]@{ 'S' = @(@('サーバー'), @('サーバー'), @('サーバの設定'), @('ID'), @('ID'), @('ＩＤを入力')) })
    $plan = Join-Path $dir '表記ゆれ.xlsx'
    $form = New-GuiWindow -SettingsPath (Join-Path $dir '画面の設定.json') -Tool 'Terms' -Quiet
    try {
        $s = Get-GuiState
        Assert-True (-not $s.WhatIfShown) '1 回目は何も書き換えない'
        Set-GuiValue 'Path' @($book); Set-GuiValue 'OutXlsx' $plan
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '「直す」を、直す語は ○、変えない語は × にして保存し、閉じてから「選んだとおりに表記をそろえる」を選んでください'
        Set-CellValues $plan '表記ゆれ' @{ A3 = '×' }
        $kept = (Read-XlsxSheet $plan).Rows[3]['B']
        Select-GuiTool 'TermsApply'
        Assert-Equal $plan ([string](Get-GuiValues)['Plan']) '最初から入っている 1 回目の結果'
        Assert-True $s.WhatIf.Checked '最初は「試しに実行」'
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '表記をそろえる予定です（まだ書き換えていません）: 1 か所'
        Assert-Equal @('サーバの設定', 'ＩＤを入力') @(3, 6 | ForEach-Object { (Read-XlsxSheet $book).Rows[$_]['A'] })
        $s.WhatIf.Checked = $false
        $s.QuietAnswer = $true
        Set-GuiValue 'BackupDir' (Join-Path $dir '控え')
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '表記をそろえました: 1 か所'
        $expected = @('サーバーの設定', 'ＩＤを入力')
        if ($kept -eq 'サーバ') { $expected = @('サーバの設定', 'IDを入力') }
        Assert-Equal $expected @(3, 6 | ForEach-Object { (Read-XlsxSheet $book).Rows[$_]['A'] })
    }
    finally { $form.Dispose() }
}

Test-Case 'Start-ExcelTools: 書き換える処理を実行すると、保存先が空欄でも書き換える前のファイルを残し、確認で場所を見せる' -WindowsOnly {
    $dir = New-TestDir
    $results = Join-Path $dir '結果'
    # 利用者の「ドキュメント」に書かないように、既定の保存先を一時フォルダに替える
    $module = Get-Module ExcelToolsGui
    $original = & $module { ${function:Get-GuiResultDir} }
    & $module { param($d) $script:TestResultDir = $d; Set-Item -Path function:script:Get-GuiResultDir -Value { $script:TestResultDir } } $results
    $form = New-GuiWindow -SettingsPath (Join-Path $dir '画面の設定.json') -Tool 'Replace' -Quiet
    try {
        $s = Get-GuiState
        $book = Join-Path $dir '仕様書.xlsx'
        New-SheetsBook $book ([ordered]@{ 'S' = @(@('項目'), @('受注管理')) })
        $before = (Get-FileHash -LiteralPath $book).Hash
        Set-GuiValue 'Pattern' '受注'
        Set-GuiValue 'Replacement' '販売'
        Set-GuiValue 'Path' @($book)

        # 試しに実行: 何も残さない
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-True (-not $s.RunArguments.Contains('BackupDir')) '試しに実行'
        Assert-Equal 0 @(Get-ChildItem -LiteralPath $results -Directory).Count '試しに実行では残さない'

        # 確認で「いいえ」なら書き換えない
        $s.WhatIf.Checked = $false
        $s.QuietAnswer = $false
        Invoke-GuiRun
        Assert-Match $s.LastMessage ('よろしいですか？\s+上書きするファイルは、書き換える前のものを、次のフォルダに残します。\s+' + [regex]::Escape((Join-Path $results '書き換える前_')))
        Assert-True ($null -eq $s.Run) '取りやめ'
        Assert-Equal $before (Get-FileHash -LiteralPath $book).Hash

        $s.QuietAnswer = $true
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        $backup = $s.RunArguments['BackupDir']
        Assert-Equal $results (Split-Path -Parent $backup)
        Assert-Equal $before (Get-FileHash -LiteralPath (Join-Path $backup '仕様書.xlsx')).Hash '書き換える前のファイル'
        Assert-True ($before -ne (Get-FileHash -LiteralPath $book).Hash) '書き換えた'
        Assert-Match $s.Log.Text ('置換前のファイル: ' + [regex]::Escape($backup))
        Assert-Equal '' @($s.Bindings | Where-Object { $_.Field.Name -eq 'BackupDir' })[0].Input.Text '欄は空のまま（次は新しいフォルダに残す）'

        # 保存先を入れたときは、そこに残す
        $own = Join-Path $dir '控え'
        Set-GuiValue 'Pattern' '販売'
        Set-GuiValue 'Replacement' '購買'
        Set-GuiValue 'BackupDir' $own
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.LastMessage ([regex]::Escape($own))
        Assert-True (Test-Path -LiteralPath (Join-Path $own '仕様書.xlsx')) '入れた保存先'
        $restoreLabel = (Get-TestEntry 'Restore').Label
        Assert-Match $s.Log.Text ('間違えたときは、「' + [regex]::Escape($restoreLabel) + '」で、書き換える前に戻せます')

        # 元に戻す: 最後に書き換えたときのフォルダが最初から入っている
        $changed = (Get-FileHash -LiteralPath $book).Hash
        Select-GuiTool 'Restore'
        Assert-Equal $own ([string](Get-GuiValues)['Path']) '最初から入っているフォルダ'
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '戻す予定'
        Assert-Equal $changed (Get-FileHash -LiteralPath $book).Hash '試しに実行'
        $s.WhatIf.Checked = $false
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.LastMessage ('元に戻す前のものを、次のフォルダに残します。\s+' + [regex]::Escape((Join-Path $results '元に戻す前_')))
        Assert-Equal (Get-FileHash -LiteralPath (Join-Path $own '仕様書.xlsx')).Hash (Get-FileHash -LiteralPath $book).Hash '1 つ前の中身に戻った'
        Assert-Equal $own $s.LastBackupDir '元に戻した記録では、覚えたフォルダを変えない'

        # その前の置換も、残したフォルダを選べば戻せる
        Set-GuiValue 'Path' $backup
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Equal $before (Get-FileHash -LiteralPath $book).Hash '最初の中身に戻った'
    }
    finally {
        $form.Dispose()
        & $module { param($b) Set-Item -Path function:script:Get-GuiResultDir -Value $b } $original
    }
}

Test-Case 'Start-ExcelTools: 品質評価・週次報告を設定ファイルだけで作ったときは、設定ファイルの出力先にできたブックを開く（「送る」と同じ）' {
    $dir = Join-Path (New-TestDir) '受注システム'
    New-Item -ItemType Directory -Path (Join-Path $dir '品質報告'), (Join-Path $dir '報告') | Out-Null
    @('項目,値', '指摘管理表,レビュー') | Set-Content -LiteralPath (Join-Path $dir '品質評価の設定.csv') -Encoding UTF8
    @('項目,値', '出力先,報告') | Set-Content -LiteralPath (Join-Path $dir '週次報告の設定.csv') -Encoding UTF8
    $since = (Get-Date).AddSeconds(-2)
    foreach ($f in @('品質報告/品質評価_20261020.xlsx', '報告/週次報告_20261020.txt', '報告/週次報告_20261020.xlsx')) { [System.IO.File]::WriteAllText((Join-Path $dir $f), 'x') }
    $quality = Get-GuiResultTarget (Get-TestEntry 'Quality') @{ Config = $dir } $since
    Assert-Equal ('{0}|{1}' -f (Join-Path $dir '品質報告/品質評価_20261020.xlsx'), (Join-Path $dir '品質報告')) ('{0}|{1}' -f $quality.Path, $quality.Dir) '設定ファイルの既定の出力先（品質報告）'
    $weekly = Get-GuiResultTarget (Get-TestEntry 'Weekly') @{ Config = (Join-Path $dir '週次報告の設定.csv') } $since
    Assert-Equal (Join-Path $dir '報告/週次報告_20261020.xlsx') $weekly.Path '設定ファイルの出力先'
    # 出力先の欄があれば、その出力先
    $other = Join-Path $dir '別'
    New-Item -ItemType Directory -Path $other | Out-Null
    $t = Get-GuiResultTarget (Get-TestEntry 'Quality') @{ Config = $dir; OutDir = $other } $since
    Assert-Equal "|$other" ('{0}|{1}' -f $t.Path, $t.Dir)
    # 設定ファイルを読めなければ、開くものは無い
    $t = Get-GuiResultTarget (Get-TestEntry 'Quality') @{ Config = (Join-Path $dir '無い') } $since
    Assert-Equal '|' ('{0}|{1}' -f $t.Path, $t.Dir)
}

Test-Case 'Start-ExcelTools: ツールを別の実行空間で動かし、Write-Host・警告・出力の件数と表を受け取り、中止・エラーも知らせる' {
    $dir = New-TestDir
    $search = Get-TestEntry 'Search'
    $out = Join-Path $dir '検索.xlsx'
    $built = ConvertTo-GuiArguments $search (Get-GuiFields $search) @{ Pattern = 'TODO'; Path = @((Join-Path $script:Fixtures 'grep/sample.xlsx')); SimpleMatch = $true; OutXlsx = $out }
    $r = Wait-GuiToolRun (Start-GuiToolRun $search.ToolPath $built.Arguments) -TimeoutSeconds 120
    Assert-True $r.Succeeded $r.Error
    Assert-True (@($r.Messages | Where-Object { $_.Text -match '1 ファイル中 1 ファイルで \d+ 件ヒット' }).Count -eq 1) (($r.Messages | ForEach-Object { $_.Text }) -join ' / ')
    Assert-True ($r.Summary.Count -gt 0) '出力の件数'
    Assert-Match $r.Summary.Text 'Location'
    Assert-True (Test-Path -LiteralPath $out) '結果のファイル'

    $script = Join-Path $dir 'tool.ps1'
    [System.IO.File]::WriteAllText($script, "param([string] `$Name)`r`nWrite-Host ""始めます: `$Name"" -ForegroundColor Cyan`r`nWrite-Warning '注意'`r`nthrow '読めません'`r`n", (New-Object System.Text.UTF8Encoding($true)))
    $r = Wait-GuiToolRun (Start-GuiToolRun $script @{ Name = '設計書' }) -TimeoutSeconds 60
    Assert-Equal 'False|読めません' ('{0}|{1}' -f $r.Succeeded, $r.Error)
    Assert-Equal @('始めます: 設計書|Cyan', '警告: 注意|DarkYellow') @($r.Messages | ForEach-Object { '{0}|{1}' -f $_.Text, $_.Color })

    # 失敗を exit で知らせるツールは失敗にする
    $exit = Join-Path $dir 'exit.ps1'
    [System.IO.File]::WriteAllText($exit, "Write-Host '1 件失敗'`r`nexit 1`r`n")
    $r = Wait-GuiToolRun (Start-GuiToolRun $exit @{}) -TimeoutSeconds 60
    Assert-Equal 'False|1' ('{0}|{1}' -f $r.Succeeded, $r.Summary.ExitCode)
    Assert-Match $r.Error '終了コード 1'

    $slow = Join-Path $dir 'slow.ps1'
    [System.IO.File]::WriteAllText($slow, "Start-Sleep -Seconds 60`r`n")
    $run = Start-GuiToolRun $slow @{}
    Start-Sleep -Milliseconds 500
    $null = Stop-GuiToolRun $run
    $r = Wait-GuiToolRun $run -TimeoutSeconds 30
    Assert-Equal 'True|中止しました' ('{0}|{1}' -f $r.Stopped, $r.Error)

    # 画面を閉じるときは、ツールの後片付け（finally で Excel を閉じるなど）が終わるまで待つ
    $marker = Join-Path $dir '片付けた.txt'
    $cleanup = Join-Path $dir 'cleanup.ps1'
    [System.IO.File]::WriteAllText($cleanup, ("try {{ Start-Sleep -Seconds 60 }}`r`nfinally {{ [System.Threading.Thread]::Sleep(800); [System.IO.File]::WriteAllText('{0}', 'x') }}`r`n" -f $marker.Replace("'", "''")), (New-Object System.Text.UTF8Encoding($true)))
    $run = Start-GuiToolRun $cleanup @{}
    Start-Sleep -Milliseconds 500
    Assert-True (Stop-GuiToolRun $run -WaitSeconds 30) '止まるまで待つ'
    Assert-True (Test-Path -LiteralPath $marker) '後片付けが終わっている'
    Assert-True (Wait-GuiToolRun $run -TimeoutSeconds 10).Stopped '中止'
}

Test-Case 'Start-ExcelTools: 知らせ（警告と黄色の行）を集め、結果の Excel の「知らせ」のシートと差分の画面に書き足す。資料に使う Excel には足さない' {
    $dir = New-TestDir
    $books = Join-Path $dir '設計書'
    New-Item -ItemType Directory -Path $books | Out-Null
    New-SheetsBook (Join-Path $books '一覧.xlsx') ([ordered]@{ '一覧' = @(, @('受注')) + @(, @("受`n注")) })
    foreach ($n in '旧資料.doc', 'メモ.csv', '説明.pptx') { [System.IO.File]::WriteAllText((Join-Path $books $n), 'x') }
    $run = {
        param([string] $Id, [string] $Out)
        $entry = Get-TestEntry $Id
        $values = @{ Path = @($books); OutXlsx = $Out }
        if ($Id -eq 'Search') { $values += @{ Pattern = '受注'; SimpleMatch = $true; IncludeWord = $true } }
        $built = ConvertTo-GuiArguments $entry (Get-GuiFields $entry) $values
        $since = (Get-Date).AddSeconds(-2)
        $r = Wait-GuiToolRun (Start-GuiToolRun $entry.ToolPath $built.Arguments) -TimeoutSeconds 120
        Assert-True $r.Succeeded $r.Error
        $notices = New-Object System.Collections.Generic.List[string]
        Add-GuiNotice $notices $r.Messages
        @{ Notices = $notices; Targets = @(Get-GuiNoticeTarget $entry $built.Arguments $Out $since); Late = @(Get-GuiNoticeTarget $entry $built.Arguments $Out (Get-Date).AddMinutes(1)) }
    }
    $out = Join-Path $dir '検索.xlsx'
    $r = & $run 'Search' $out
    Assert-Equal @('古い形式（.doc）は扱えないため', 'Excel・Word ではないため、探していないファイル', 'セルの中で、途中に改行や空白が入った') @($r.Notices | ForEach-Object { ($_ -replace '(、探していない文書| 2 件|文字は見つけて).*$', '') })
    Assert-Equal @($out) $r.Targets
    Assert-Equal 0 $r.Late.Count '今回の実行で書いていないファイルには足さない'

    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -DisableNameChecking
    Assert-True (Add-ResultNotice $out $r.Notices)
    $sheet = Read-XlsxSheet $out 3
    Assert-Equal @('検索結果', '条件', '知らせ') $sheet.Sheets
    Assert-Equal 'No|確かめてほしいこと' ('{0}|{1}' -f $sheet.Rows[1]['A'], $sheet.Rows[1]['B'])
    Assert-Equal $r.Notices.ToArray() @(2..4 | ForEach-Object { $sheet.Rows[$_]['B'] -replace '\r', '' })
    Assert-True ((Read-XlsxSheet $out 1).Rows[2].Values -contains '一覧.xlsx') '結果のシートは変わらない'
    Assert-True (-not (Add-ResultNotice $out $r.Notices)) '2 回は足さない'
    Assert-True (-not (Add-ResultNotice (Join-Path $books '一覧.xlsx') $r.Notices)) 'ツールが書いた結果ではないブックには足さない'
    Assert-True (-not (Add-ResultNotice (Join-Path $books 'メモ.csv') $r.Notices))

    # できた Excel をそのまま資料に使う処理には足さない
    Assert-Equal @('AddSheet', 'Analysis', 'Bump', 'Diagram', 'Gantt', 'Glossary', 'ITDraft', 'Merge', 'NewDoc', 'Quality', 'Register', 'TestDraft', 'WbsDraft', 'Weekly') @((Get-GuiCatalog).Tools | Where-Object { -not $_.NoticeSheet } | ForEach-Object { $_.Id } | Sort-Object)
    Assert-Equal 0 (& $run 'Merge' (Join-Path $dir 'まとめ.xlsx')).Targets.Count

    # 差分の画面は、見出しの下に出す。データの中の同じ文字には触らない
    $old = Join-Path $dir '旧.xlsx'; $new = Join-Path $dir '新.xlsx'; $html = Join-Path $dir '差分.html'
    New-SheetsBook $old ([ordered]@{ '一覧' = @(, @('</header>')) + @(, @('a')) })
    New-SheetsBook $new ([ordered]@{ '一覧' = @(, @('</header>')) + @(, @('b')) })
    $null = & (Join-Path $script:ToolsDir 'Compare-Excel.ps1') $old $new -OutHtml $html 6>$null 3>$null
    $before = [System.IO.File]::ReadAllText($html)
    Assert-True (Add-ResultNotice $html @('古い形式 <.doc> は比べていません'))
    $after = [System.IO.File]::ReadAllText($html)
    Assert-Match $after '</header>\s*<details class="notices" open [^>]*><summary[^>]*>確かめてほしいこと 1 件</summary><ul[^>]*><li>古い形式 &lt;\.doc&gt; は比べていません</li></ul></details>'
    Assert-Equal $before ($after -replace '\n<details class="notices".*?</details>', '')
}

Test-Case 'Start-ExcelTools: 知らせは同じものを 1 回だけ数え、字下げの行は前の知らせの続きにする。記録の欄では長い文を区切り、多ければ 10 件までにする' {
    Import-Module (Join-Path $script:ToolsDir 'ExcelTools.psm1') -DisableNameChecking
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($m in @(@('残っています', 'Yellow'), @('  一覧.xlsx', 'Yellow'), @('終わり', ''), @('失敗', 'Red'), @(' ', 'Yellow'), @('注意', 'DarkYellow'), @('注意', 'DarkYellow'))) { Add-RunNotice $list $m[0] $m[1] }
    Assert-Equal @("残っています`n  一覧.xlsx", '注意') $list.ToArray()
    Assert-Equal @('・残っています', '    一覧.xlsx', '・注意') @(Format-GuiNotice $list)
    Assert-Equal @('・あいうえお', '  かき') @(Format-GuiNotice @('あいうえおかき') 10)
    Assert-Equal @('・保存は ', '  Word で') @(Format-GuiNotice @('保存は Word で') 10) '英語の単語の途中で区切らない'
    Assert-Equal @('・ABCDEFGHIJ', '  KLMN。') @(Format-GuiNotice @('ABCDEFGHIJKLMN。') 10) '長い英数字の続きは、幅で区切る'
    $many = @(1..12 | ForEach-Object { "知らせ $_" })
    Assert-Equal '11|・ほか 2 件（上の黄色の行を見てください）' ('{0}|{1}' -f @(Format-GuiNotice $many).Count, @(Format-GuiNotice $many)[-1])
}

Test-Case 'Start-ExcelTools: ツールが中で呼んだツールの、6>$null・3>$null で捨てた Write-Host・警告は記録の欄に出さない' {
    $dir = New-TestDir
    $utf8 = New-Object System.Text.UTF8Encoding($true)
    $inner = Join-Path $dir 'inner.ps1'
    [System.IO.File]::WriteAllText($inner, "Write-Host '中のツール'`r`nWrite-Information '中の情報'`r`nWrite-Warning '中の警告'`r`n'中の出力'`r`n", $utf8)
    $outer = Join-Path $dir 'outer.ps1'
    [System.IO.File]::WriteAllText($outer, ("Write-Host '始めます' -ForegroundColor Cyan`r`n`$x = @(& '{0}' 6>`$null 3>`$null)`r`nWrite-Warning ('受け取った ' + `$x.Count)`r`nWrite-Host '終わり'`r`n'結果'`r`n" -f $inner.Replace("'", "''")), $utf8)
    $r = Wait-GuiToolRun (Start-GuiToolRun $outer @{}) -TimeoutSeconds 60
    Assert-True $r.Succeeded $r.Error
    Assert-Equal @('始めます|Cyan', '警告: 受け取った 1|DarkYellow', '終わり|') @($r.Messages | ForEach-Object { '{0}|{1}' -f $_.Text, $_.Color })
    Assert-Equal 1 $r.Summary.Count '出力の件数'
}

Test-Case 'Start-ExcelTools: ファイル・フォルダを選ぶ画面を開く場所（名前だけ・使えない文字でも止まらない）' {
    $dir = New-TestDir
    $file = Join-Path $dir '設計書.xlsx'
    [System.IO.File]::WriteAllText($file, 'x')
    $r = Get-GuiBrowseStart $dir
    Assert-Equal "$dir|" ('{0}|{1}' -f $r.Dir, $r.Name) 'フォルダはそのフォルダから'
    $r = Get-GuiBrowseStart $file
    Assert-Equal "$dir|設計書.xlsx" ('{0}|{1}' -f $r.Dir, $r.Name) 'ファイルはそのフォルダから、名前を入れて'
    $r = Get-GuiBrowseStart (Join-Path $dir '新しい結果.xlsx')
    Assert-Equal "$dir|新しい結果.xlsx" ('{0}|{1}' -f $r.Dir, $r.Name) 'まだ無いファイルも、あるフォルダから'
    $r = Get-GuiBrowseStart '結果.xlsx'
    Assert-Equal '|結果.xlsx' ('{0}|{1}' -f $r.Dir, $r.Name) '名前だけ（フォルダがわからない）'
    $r = Get-GuiBrowseStart (Join-Path (Join-Path $dir '無いフォルダ') 'a.xlsx')
    Assert-Equal '|a.xlsx' ('{0}|{1}' -f $r.Dir, $r.Name) '無いフォルダ'
    $r = Get-GuiBrowseStart 'a<b>|c'
    Assert-True ($null -eq $r.Dir) '使えない文字'
    Assert-Equal '|' ('{0}|{1}' -f (Get-GuiBrowseStart '').Dir, (Get-GuiBrowseStart ' ').Name) '空'
}

Test-Case 'Start-ExcelTools: 入力を保存して次に読む（結果の保存先と日付は保存しない）。やりたいことを言葉で探す' {
    $dir = New-TestDir
    $path = Join-Path $dir '画面の設定.json'
    $effort = Get-TestEntry 'Effort'
    $keep = Get-GuiValuesToSave $effort (Get-GuiFields $effort) @{ Path = [string[]]@('D:\工数', 'D:\日報'); Wbs = [string[]]@(); AsOf = (Get-Date); NoRecurse = $true; Unit = '時間'; OutXlsx = 'D:\r.xlsx' }
    $replace = Get-TestEntry 'Replace'
    $once = Get-GuiValuesToSave $replace (Get-GuiFields $replace) @{ Pattern = '受注'; Selection = 'D:\置換_1.xlsx'; ListPath = 'D:\list.csv' }
    Assert-Equal @('ListPath', 'Pattern') @($once.Keys | Sort-Object) 'その回だけの一覧は残さない'
    $settings = Read-GuiSettings $path
    Assert-Equal 'True|False' ('{0}|{1}' -f $settings.OpenResult, $settings.ShowAdvanced) '保存が無いときの既定'
    $settings.Tools['Effort'] = $keep
    $settings.LastTool = 'Effort'
    $settings.ShowAdvanced = $true
    $settings.Window = '-8,20,1200,900,max'
    $settings.Splitter = 340
    Save-GuiSettings $settings $path
    $back = Read-GuiSettings $path
    Assert-Equal 'Effort|True|-8,20,1200,900,max|340' ('{0}|{1}|{2}|{3}' -f $back.LastTool, $back.ShowAdvanced, $back.Window, $back.Splitter) '画面の位置・大きさ・左の一覧の幅も覚える'
    $v = $back.Tools['Effort']
    Assert-Equal @('D:\工数', 'D:\日報') $v['Path']
    Assert-Equal '時間|True' ('{0}|{1}' -f $v['Unit'], $v['NoRecurse'])
    Assert-True (-not $v.ContainsKey('OutXlsx') -and -not $v.ContainsKey('AsOf')) '結果の保存先と日付は保存しない'

    # 最近実行した処理（新しい順・同じものは 1 つ・5 つまで）
    foreach ($id in @('Search', 'Check', 'Compare', 'Search', 'Terms', 'Size', 'Progress')) { Add-GuiRecent $back $id }
    Assert-Equal @('Progress', 'Size', 'Terms', 'Search', 'Compare') $back.Recent
    Save-GuiSettings $back $path
    Assert-Equal @('Progress', 'Size', 'Terms', 'Search', 'Compare') (Read-GuiSettings $path).Recent

    $catalog = Get-GuiCatalog
    Assert-Equal @('Compare', 'SpVersion') @(Find-GuiTool $catalog '差分 画面' | ForEach-Object { $_.Id }) '空白で区切った言葉のすべてを含むもの'
    Assert-Equal @('Check') @(Find-GuiTool $catalog '提出前' | ForEach-Object { $_.Id })
}

Test-Case 'Start-ExcelTools: ファイル・フォルダの一覧でチェックを外したものは、ツールに渡さず、一覧に残して保存する' {
    $search = Get-TestEntry 'Search'
    $fields = Get-GuiFields $search
    $all = [string[]]@('D:\A', 'D:\B', 'D:\C')
    $values = @{ Pattern = '受注'; Path = [string[]]@('D:\A', 'D:\C'); 'Path#一覧' = $all }
    $r = ConvertTo-GuiArguments $search $fields $values
    Assert-Equal @() $r.Errors
    Assert-Equal 'Path,Pattern' (@($r.Arguments.Keys | Sort-Object) -join ',')
    Assert-Equal @('D:\A', 'D:\C') $r.Arguments['Path']
    # 全部外したとき: 必ず入れる欄は知らせて実行しない。入れなくてよい欄は、空と同じ
    $r = ConvertTo-GuiArguments $search $fields @{ Pattern = '受注'; Path = [string[]]@(); 'Path#一覧' = $all }
    Assert-Equal @('「探すファイル・フォルダ」は、1 つ以上にチェックを付けてください') $r.Errors
    Assert-Equal @('Path') $r.ErrorFields
    $dup = Get-TestEntry 'DupFind'
    $r = ConvertTo-GuiArguments $dup (Get-GuiFields $dup) @{ Path = [string[]]@('D:\A'); DesignPath = [string[]]@(); 'DesignPath#一覧' = $all }
    Assert-Equal '0|False' ('{0}|{1}' -f $r.Errors.Count, $r.Arguments.Contains('DesignPath'))

    # 保存: チェックの付いたものと、一覧の全部を分けて書く（この仕組みの無い前の版で開いても、外したものを使わない）
    $path = Join-Path (New-TestDir) '画面の設定.json'
    $settings = Read-GuiSettings $path
    $settings.Tools['Search'] = Get-GuiValuesToSave $search $fields $values
    $settings.Tools['Terms'] = Get-GuiValuesToSave (Get-TestEntry 'Terms') (Get-GuiFields (Get-TestEntry 'Terms')) @{ Path = [string[]]@(); 'Path#一覧' = [string[]]@('D:\A') }
    Save-GuiSettings $settings $path
    $back = (Read-GuiSettings $path).Tools
    Assert-Equal 'D:\A,D:\C|D:\A,D:\B,D:\C' ('{0}|{1}' -f ($back['Search']['Path'] -join ','), ($back['Search']['Path#一覧'] -join ','))
    Assert-Equal '0|D:\A' ('{0}|{1}' -f @($back['Terms']['Path']).Count, ($back['Terms']['Path#一覧'] -join ','))

    # 問い合わせ用の内容には、外したものの数を書く
    Assert-Equal @('・探す文字: 受注', '・探すファイル・フォルダ: D:\A、D:\C（ほかに、チェックを外したもの 1 件）') @(Format-GuiInputLines @($fields | Where-Object { @('Pattern', 'Path') -contains $_.Name }) $values)
    Assert-Equal @('・探すファイル・フォルダ: なし（ほかに、チェックを外したもの 3 件）') @(Format-GuiInputLines @($fields | Where-Object { $_.Name -eq 'Path' }) @{ Path = [string[]]@(); 'Path#一覧' = $all })
}

Test-Case 'Start-ExcelTools: 画面の一覧でチェックを外すと、残したまま使わない。まとめて付ける・外す・消すことができ、次に開いたときも並びとチェックが残る' -WindowsOnly {
    $dir = New-TestDir
    $path = Join-Path $dir '画面の設定.json'
    $files = @(foreach ($n in 'a', 'b', 'c') {
            $f = Join-Path $dir "$n.xlsx"
            New-SheetsBook $f ([ordered]@{ 'S' = @(, @("受注$n")) })
            $f
        })
    $show = { $list = @((Get-GuiState).Bindings | Where-Object { $_.Field.Name -eq 'Path' })[0].Input; (@($list.Items | ForEach-Object { '{0}{1}' -f $(if ($_.Checked) { '○' } else { '×' }), [System.IO.Path]::GetFileNameWithoutExtension($_.Text) }) -join ' ') }
    $press = { param($Key) $e = New-Object System.Windows.Forms.KeyEventArgs($Key); Invoke-GuiListKey $list $e }
    $form = New-GuiWindow -SettingsPath $path -Tool 'Search' -Quiet
    try {
        $form.Show(); [System.Windows.Forms.Application]::DoEvents()
        $s = Get-GuiState
        $binding = @($s.Bindings | Where-Object { $_.Field.Name -eq 'Path' })[0]
        $list = $binding.Input
        Add-GuiPaths $files
        Assert-Equal '○a ○b ○c' (& $show) '足したものは、チェックが付く'
        $list.Items[1].Checked = $false
        Assert-Equal @($files[0], $files[2]) @((Get-GuiValues)['Path'])

        # チェックの付いたものだけを調べる
        Set-GuiValue 'Pattern' '受注'
        Set-GuiValue 'OutXlsx' (Join-Path $dir '検索.xlsx')
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '2 ファイル中 2 ファイルで 2 件ヒット'
        Assert-Match $s.Log.Text '受注a'
        Assert-NotMatch $s.Log.Text '受注b'

        # もう一度落とすとチェックが付く。選んだ行は、Space でまとめて切り替え、Delete で消す
        Add-GuiPaths @($files[1].ToUpperInvariant()) $binding
        Assert-Equal '○a ○b ○c' (& $show) '同じものは増やさない'
        $list.Items[0].Selected = $true; $list.Items[1].Selected = $true
        & $press ([System.Windows.Forms.Keys]::Space)
        Assert-Equal '×a ×b ○c' (& $show)
        $list.Items[0].Checked = $true
        & $press ([System.Windows.Forms.Keys]::Space)
        Assert-Equal '○a ○b ○c' (& $show) '1 つでも外れていれば、全部に付ける'
        & $press ([System.Windows.Forms.Keys]'Control, A')
        & $press ([System.Windows.Forms.Keys]::Space)
        Assert-Equal '×a ×b ×c' (& $show)
        Invoke-GuiRun
        Assert-Equal @('「探すファイル・フォルダ」は、1 つ以上にチェックを付けてください') $s.LastErrors
        Assert-True ($null -eq $s.Run) '全部外したら実行しない'

        # ほかの処理を選んで戻っても、並びとチェックは同じ
        $list.Items[2].Checked = $true
        Select-GuiTool 'Replace'
        Select-GuiTool 'Search'
        Assert-Equal '×a ×b ○c' (& $show)
        $form.Close()
    }
    finally { $form.Dispose() }

    # 次に開いたとき
    $form = New-GuiWindow -SettingsPath $path -Tool 'Search' -Quiet
    try {
        $form.Show(); [System.Windows.Forms.Application]::DoEvents()
        Assert-Equal '×a ×b ○c' (& $show)
        $list = @((Get-GuiState).Bindings | Where-Object { $_.Field.Name -eq 'Path' })[0].Input
        $list.Items[0].Selected = $true
        & $press ([System.Windows.Forms.Keys]::Delete)
        Assert-Equal '×b ○c' (& $show)
        $list.Items[1].Selected = $true
        Invoke-GuiBrowse $list.Tag '一覧から消す'
        Assert-Equal '×b' (& $show)
        $form.Close()
    }
    finally { $form.Dispose() }
    $form = New-GuiWindow -SettingsPath $path -Tool 'Search' -Quiet
    try {
        $form.Show(); [System.Windows.Forms.Application]::DoEvents()
        Assert-Equal '×b' (& $show) 'チェックの付いたものが無くても残る'
        # たくさん入れても待たせない
        $many = @(1..500 | ForEach-Object { Join-Path $dir "多い\設計書_$_.xlsx" })
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        Add-GuiPaths $many
        Assert-Equal 501 (Get-GuiState).Bindings[1].Input.Items.Count
        Assert-Equal 500 @((Get-GuiValues)['Path']).Count
        Assert-True ($watch.Elapsed.TotalSeconds -lt 5) "$($watch.Elapsed.TotalSeconds) 秒"
        Set-GuiValue 'Path' @($files[0])
        Assert-Equal '○a' (& $show) '値を入れ直すと、一覧も入れ直す'
        $form.Close()
    }
    finally { $form.Dispose() }
}

function New-PickFolder {
    #     「中を選ぶ…」のテスト用のフォルダ。「受注」の入った Excel が、フォルダの中に 6 冊
    $dir = (Get-Item -LiteralPath (New-TestDir)).FullName
    foreach ($n in '1一覧.xlsx', '3画面/受注1.xlsx', '3画面/受注2.xlsx', '2旧版/受注1.xlsx', '2旧版/2025/受注1.xlsx', '2旧版_資料/説明.xlsx') {
        $f = Join-Path $dir $n
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $f) | Out-Null
        New-SheetsBook $f ([ordered]@{ 'S' = @(, @('受注')) })
    }
    return $dir
}

Test-Case 'Start-ExcelTools: フォルダの中を選ぶ画面の行は、フォルダの下に中のファイルが並び、フォルダのチェックと中のチェックがそろう' {
    $dir = New-PickFolder
    $s = [string][System.IO.Path]::DirectorySeparatorChar
    $files = @(Get-ChildItem -LiteralPath $dir -Recurse -File)
    $show = { @($rows | ForEach-Object { '{0}{1}{2}' -f $(if ($_.Checked) { '○' } else { '×' }), $_.Path.Replace($s, '/'), $(if ($_.IsFolder) { $_.Count } else { '' }) }) -join ' ' }
    $find = { param([string] $Path) for ($i = 0; $i -lt $rows.Count; $i++) { if ($rows[$i].Path.Replace($s, '/') -eq $Path) { return $i } }; throw "行がありません: $Path" }
    $skips = { @(Get-GuiPickSkips $rows | ForEach-Object { $_.Replace($s, '/') }) -join ',' }
    $rows = @(Get-GuiPickRows -Root $dir -Files $files -Skips $null)
    Assert-Equal '○1一覧.xlsx ○2旧版/2 ○2旧版/受注1.xlsx ○2旧版/2025/1 ○2旧版/2025/受注1.xlsx ○2旧版_資料/1 ○2旧版_資料/説明.xlsx ○3画面/2 ○3画面/受注1.xlsx ○3画面/受注2.xlsx' (& $show)
    Assert-Equal '' (& $skips)

    # フォルダを外すと、中も全部外れ、フォルダ 1 つで表す。中の 1 つに付けると、入っているフォルダにも付く
    [void](Set-GuiPickChecked $rows (& $find '2旧版/') $false)
    Assert-Equal '○1一覧.xlsx ×2旧版/2 ×2旧版/受注1.xlsx ×2旧版/2025/1 ×2旧版/2025/受注1.xlsx ○2旧版_資料/1 ○2旧版_資料/説明.xlsx ○3画面/2 ○3画面/受注1.xlsx ○3画面/受注2.xlsx' (& $show)
    Assert-Equal '2旧版/' (& $skips)
    Assert-Equal 3 @(Set-GuiPickChecked $rows (& $find '2旧版/2025/受注1.xlsx') $true).Count
    Assert-Equal '2旧版/受注1.xlsx' (& $skips)
    # ファイルを 1 つずつ全部外しても、フォルダのチェックは残る（あとで足したファイルは使う）
    [void](Set-GuiPickChecked $rows (& $find '3画面/受注1.xlsx') $false)
    [void](Set-GuiPickChecked $rows (& $find '3画面/受注2.xlsx') $false)
    Assert-Equal '2旧版/受注1.xlsx,3画面/受注1.xlsx,3画面/受注2.xlsx' (& $skips)
    Assert-True $rows[(& $find '3画面/')].Checked
    [void](Set-GuiPickChecked $rows (& $find '3画面/') $false)
    [void](Set-GuiPickChecked $rows (& $find '3画面/') $true)
    Assert-Equal '2旧版/受注1.xlsx' (& $skips)

    # 前に選んだとおりに出す。もう無いものは忘れ、中が空になったフォルダは残す
    New-Item -ItemType Directory -Path (Join-Path $dir '空') | Out-Null
    $rows = @(Get-GuiPickRows -Root $dir -Files $files -Skips @("2旧版$s", "3画面${s}受注2.xlsx", "空$s", '無い.xlsx', "無い$s"))
    Assert-Equal "2旧版/,3画面/受注2.xlsx,空/" ((@((& $skips) -split ',') | Sort-Object) -join ',')
    Assert-Equal 0 $rows[(& $find '空/')].Count
}

Test-Case 'Start-ExcelTools: フォルダの中で使わないことにしたものを、ツールに渡し、コマンド・保存・問い合わせ用の内容にも入れる' {
    $dir = New-PickFolder
    $s = [string][System.IO.Path]::DirectorySeparatorChar
    $search = Get-TestEntry 'Search'
    $fields = Get-GuiFields $search
    $skip = [string[]]@("$dir|2旧版$s", "$dir|3画面${s}受注2.xlsx", 'D:\ほか|a.xlsx')
    $values = @{ Pattern = '受注'; Path = [string[]]@($dir); 'Path#使わない' = $skip }
    $r = ConvertTo-GuiArguments $search $fields $values
    Assert-Equal @() $r.Errors
    Assert-Equal 'Path,Pattern' (@($r.Arguments.Keys | Sort-Object) -join ',') '引数は増やさない'
    Assert-Equal "$dir=2旧版$s,3画面${s}受注2.xlsx" (@($r.Exclude.Keys | ForEach-Object { '{0}={1}' -f $_, ($r.Exclude[$_] -join ',') }) -join ';') '一覧に無いフォルダの分は使わない'

    # 実行: ほかのファイルだけを調べる。ファイルの名前は、フォルダのまま渡したときと同じ（フォルダからの相対パス）
    $run = Wait-GuiToolRun (Start-GuiToolRun $search.ToolPath $r.Arguments $r.Exclude) -TimeoutSeconds 120
    Assert-Match (($run.Messages | ForEach-Object { $_.Text }) -join "`n") '3 ファイル中 3 ファイルで 3 件ヒット'
    Assert-NotMatch $run.Text '受注2|2旧版(?!_)'
    # 次の実行には残らない
    $run = Wait-GuiToolRun (Start-GuiToolRun $search.ToolPath $r.Arguments) -TimeoutSeconds 120
    Assert-Match (($run.Messages | ForEach-Object { $_.Text }) -join "`n") '6 ファイル中 6 ファイルで 6 件ヒット'

    # コマンドと、PowerShell の画面で実行するスクリプトでも、同じものを除く。コマンドは、終わったら元に戻す
    $line = Format-GuiCommandLine $search.ToolPath $r.Arguments $r.Exclude
    $files = @(& ([scriptblock]::Create($line)) 6>$null | ForEach-Object { $_.File.Replace($s, '/') } | Sort-Object)
    Assert-Equal '1一覧.xlsx,3画面/受注1.xlsx' (@($files | Where-Object { $_ -notlike '2旧版_資料*' }) -join ',')
    Assert-Equal 3 $files.Count
    Assert-True ($null -eq $global:ExcelToolsExclude)
    Assert-Equal (Format-GuiCommandLine 'a.ps1' $r.Arguments) (Format-GuiCommandLine 'a.ps1' $r.Arguments ([ordered]@{})) '使わないものが無ければ、前と同じコマンド'
    $script = New-GuiConsoleScript $search.ToolPath $r.Arguments '検索' -Dir (New-TestDir) -Exclude $r.Exclude
    Assert-Match ([System.IO.File]::ReadAllText($script)) ([regex]::Escape('$global:ExcelToolsExclude = @{ ' + (ConvertTo-GuiLiteral $dir) + " = @('2旧版$s', '3画面${s}受注2.xlsx') }"))

    # 保存して読んでも同じ。問い合わせ用の内容と、欄の下の文
    $path = Join-Path (New-TestDir) '画面の設定.json'
    $settings = Read-GuiSettings $path
    $settings.Tools['Search'] = Get-GuiValuesToSave $search $fields $values
    Save-GuiSettings $settings $path
    Assert-Equal ($skip -join ',') ((Read-GuiSettings $path).Tools['Search']['Path#使わない'] -join ',')
    $name = Split-Path -Leaf $dir
    Assert-Equal @("・探すファイル・フォルダ: $dir", "　「$name」の中で使わないもの: 2旧版（フォルダごと）、3画面${s}受注2.xlsx") @(Format-GuiInputLines @($fields | Where-Object { $_.Name -eq 'Path' }) @{ Path = [string[]]@($dir); 'Path#使わない' = [string[]]@($skip | Select-Object -First 2) })
    Assert-Equal '「A」の中で使わないもの: 1.xlsx、2.xlsx、3.xlsx、4.xlsx、5.xlsx、ほか 2 件' (Format-GuiSkipLines @(1..7 | ForEach-Object { "D:\資料\A\|$_.xlsx" }))

    # 同じフォルダを 2 つの欄で違う選び方にすると、実行する前に知らせる。同じ選び方なら、そのまま使う
    $dup = Get-TestEntry 'DupFind'
    $dupFields = Get-GuiFields $dup
    $r = ConvertTo-GuiArguments $dup $dupFields @{ Path = [string[]]@($dir); 'Path#使わない' = $skip; DesignPath = [string[]]@($dir + $s) }
    Assert-Equal 'DesignPath' ($r.ErrorFields -join ',')
    Assert-Match $r.Errors[0] '^「ID の一覧」と「この ID を使っている設計書」に同じフォルダがあり、「中を選ぶ…」の選び方が違います'
    $r = ConvertTo-GuiArguments $dup $dupFields @{ Path = [string[]]@($dir); 'Path#使わない' = $skip; DesignPath = [string[]]@($dir); 'DesignPath#使わない' = $skip }
    Assert-Equal '0|1' ('{0}|{1}' -f $r.Errors.Count, $r.Exclude.Count)
}

Test-Case 'Start-ExcelTools: 画面の「中を選ぶ…」で、フォルダの中の使わないものを外すと、欄の下に出て、次に開いたときも残る' -WindowsOnly {
    $dir = New-PickFolder
    $settings = Join-Path (New-TestDir) '画面の設定.json'
    $form = New-GuiWindow -SettingsPath $settings -Tool 'Search' -Quiet
    try {
        $form.Show(); [System.Windows.Forms.Application]::DoEvents()
        $s = Get-GuiState
        $binding = @($s.Bindings | Where-Object { $_.Field.Name -eq 'Path' })[0]
        $list = $binding.Input
        $note = $binding.Help.Text
        # ボタンは、フォルダを入れられる欄だけに出す
        $buttons = { param($Id, $Name) Select-GuiTool $Id; $b = @($s.Bindings | Where-Object { $_.Field.Name -eq $Name })[0]; @(@($b.Rows[1].Controls)[1].Controls | ForEach-Object { $_.Text }) -join ',' }
        Assert-Equal 'ファイル…,フォルダ…,一覧から消す' (& $buttons 'Progress' 'Exclude')
        Assert-Equal 'ファイルを選ぶ…,一覧から消す' (& $buttons 'Trace' 'Requirement')
        Assert-Equal 'ファイル…,フォルダ…,中を選ぶ…,一覧から消す' (& $buttons 'Search' 'Path')
        $binding = @($s.Bindings | Where-Object { $_.Field.Name -eq 'Path' })[0]
        $list = $binding.Input

        Invoke-GuiBrowse $binding '中を選ぶ…'
        Assert-Match $s.LastMessage '^フォルダを入れてから押してください'
        Add-GuiPaths @($dir, (Join-Path $dir '3画面'), (Join-Path $dir '1一覧.xlsx')) $binding
        Invoke-GuiBrowse $binding '中を選ぶ…'
        Assert-Match $s.LastMessage 'フォルダの行を 1 つ選んでから'
        # 使うフォルダが 1 つだけなら、選ばなくてもそのフォルダを開く
        $list.Items[0].Checked = $false
        Invoke-GuiBrowse $binding '中を選ぶ…'
        Assert-Equal 2 $s.LastPick.Rows.Count '「3画面」の中の 2 冊'
        $s.LastPick.Form.Dispose()
        $list.Items[0].Checked = $true
        $list.Items[2].Selected = $true; $list.Items[1].Selected = $true
        Invoke-GuiBrowse $binding '一覧から消す'
        Assert-Equal 1 $list.Items.Count

        # 選ぶ画面: 表示しても、チェックは変わらない
        Invoke-GuiBrowse $binding '中を選ぶ…'
        $pick = $s.LastPick
        $pick.Form.Show(); [System.Windows.Forms.Application]::DoEvents()
        try {
            $state = { @($pick.List.Items | ForEach-Object { if ($_.Checked) { '○' } else { '×' } }) -join '' }
            Assert-Equal '○○○○○○○○○○' (& $state)
            Assert-Equal '6 件のうち 6 件にチェック' $pick.CountLabel.Text
            Assert-Equal '2旧版（フォルダ。2 件）' $pick.List.Items[1].Text
            # 「2旧版」を外すと中も外れる。行を選んで Space で、まとめて付け外しできる
            $pick.List.Items[1].Checked = $false
            Assert-Equal '○××××○○○○○' (& $state)
            Assert-Equal '6 件のうち 4 件にチェック' $pick.CountLabel.Text
            $pick.List.Items[9].Selected = $true
            Invoke-GuiPickKey $pick (New-Object System.Windows.Forms.KeyEventArgs([System.Windows.Forms.Keys]::Space))
            Assert-Equal '○××××○○○○×' (& $state)
            $pick.List.Items[4].Checked = $true
            Assert-Equal '○○×○○○○○○×' (& $state) '中の 1 つに付けると、入っているフォルダにも付く'
            $pick.List.Items[1].Checked = $false
            Assert-Equal '○××××○○○○×' (& $state)
            # 全部外して OK を押すと、知らせて閉じない
            $all = @($pick.Form.Controls[0].Controls | Where-Object { $_ -is [System.Windows.Forms.FlowLayoutPanel] })[0].Controls
            $all[1].PerformClick()
            Assert-Equal '××××××××××' (& $state)
            Complete-GuiPick $pick
            Assert-Match $s.LastMessage '^1 つ以上にチェックを付けてください'
            Assert-Equal ([System.Windows.Forms.DialogResult]::None) $pick.Form.DialogResult
            $all[0].PerformClick()
            Assert-Equal '○○○○○○○○○○' (& $state)
            $pick.List.Items[1].Checked = $false
            $pick.List.Items[9].Checked = $false
            Set-GuiFolderSkips $list $list.Items[0] $pick.Rows
        }
        finally { $pick.Form.Dispose() }
        $line = '「{0}」の中で使わないもの: 2旧版（フォルダごと）、3画面\受注2.xlsx' -f (Split-Path -Leaf $dir)
        Assert-Equal ($line + "`n" + $note) $binding.Help.Text

        # 実行すると、外したものは調べない。結果の「条件」にも残る
        Set-GuiValue 'Pattern' '受注'
        $out = Join-Path (New-TestDir) '検索.xlsx'
        Set-GuiValue 'OutXlsx' $out
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '3 ファイル中 3 ファイルで 3 件ヒット'
        Assert-Match $s.Log.Text ([regex]::Escape($line))
        Assert-Equal ('探した場所={0}（使わないもの: 2旧版\、3画面\受注2.xlsx）' -f $dir) (@(Read-ConditionSheet $out | Where-Object { $_ -like '探した場所=*' }) -join ';')

        # ほかの処理から戻っても、次に開いても残る
        Select-GuiTool 'Replace'
        Select-GuiTool 'Search'
        Assert-Equal ($line + "`n" + $note) @($s.Bindings | Where-Object { $_.Field.Name -eq 'Path' })[0].Help.Text
        $form.Close()
    }
    finally { $form.Dispose() }
    $form = New-GuiWindow -SettingsPath $settings -Tool 'Search' -Quiet
    try {
        $form.Show(); [System.Windows.Forms.Application]::DoEvents()
        $binding = @((Get-GuiState).Bindings | Where-Object { $_.Field.Name -eq 'Path' })[0]
        Assert-Equal "$dir|2旧版\,$dir|3画面\受注2.xlsx" ((Get-GuiValues)['Path#使わない'] -join ',')
        Invoke-GuiBrowse $binding '中を選ぶ…'
        $pick = (Get-GuiState).LastPick
        $pick.Form.Show(); [System.Windows.Forms.Application]::DoEvents()
        Assert-Equal '○××××○○○○×' (@($pick.List.Items | ForEach-Object { if ($_.Checked) { '○' } else { '×' } }) -join '') '前に選んだとおりに出る'
        $pick.Form.Dispose()
        # 一覧から消すと、選んだ内容も消える
        $binding.Input.Items[0].Selected = $true
        Invoke-GuiBrowse $binding '一覧から消す'
        Assert-Equal $note $binding.Help.Text
        Add-GuiPaths @($dir) $binding
        Assert-True (-not (Get-GuiValues).ContainsKey('Path#使わない'))
        $form.Close()
    }
    finally { $form.Dispose() }
}

Test-Case 'Start-ExcelTools: 画面を 2 つ開いても、それぞれの画面で変えた入力が両方とも残る' {
    $path = Join-Path (New-TestDir) '画面の設定.json'
    $first = Read-GuiSettings $path
    $first.Tools['Search'] = @{ Pattern = '最初'; Path = [string[]]@('D:\設計書') }
    $first.Tools['Replace'] = @{ Pattern = '最初' }
    $first.LastTool = 'Search'; $first.Splitter = 300
    Add-GuiRecent $first 'Check'
    Save-GuiSettings $first $path
    $show = { $r = Read-GuiSettings $path; '{0}|{1}|{2}|{3}|{4}|{5}' -f $r.Tools['Search'].Pattern, $r.Tools['Replace'].Pattern, $r.LastTool, $r.Splitter, $r.ShowAdvanced, ($r.Recent -join ',') }

    # 2 つの画面が同じ設定を読んで開き、A は検索、B は置換を変える
    $a = Read-GuiSettings $path; $b = Read-GuiSettings $path
    $a.Tools['Search'] = @{ Pattern = 'A'; Path = [string[]]@('D:\設計書') }; $a.ShowAdvanced = $true; Add-GuiRecent $a 'Search'
    Save-GuiSettings $a $path
    $b.Tools['Replace'] = @{ Pattern = 'B' }; $b.LastTool = 'Replace'; $b.Splitter = 340; Add-GuiRecent $b 'Replace'
    Save-GuiSettings $b $path
    Assert-Equal 'A|B|Replace|340|True|Replace,Search,Check' (& $show) '両方の変更が残る'
    Assert-Equal 'A' $b.Tools['Search'].Pattern 'まだ変えていない処理は、ほかの画面の入力にそろえる'

    # 何も変えずに閉じた画面は、ほかの画面の保存を戻さない
    Save-GuiSettings $a $path
    Assert-Equal 'A|B|Replace|340|True|Replace,Search,Check' (& $show)

    # 同じ処理なら、後から変えたほう。変えた画面の中では、自分の入力のまま
    $b.Tools['Search'] = @{ Pattern = 'B2' }; Save-GuiSettings $b $path
    $a.Tools['Compare'] = @{ Old = 'x' }; Save-GuiSettings $a $path
    Assert-Equal 'B2|B|Replace|340|True|Replace,Search,Check' (& $show)
    Assert-Equal 'A|B' ('{0}|{1}' -f $a.Tools['Search'].Pattern, $a.Tools['Replace'].Pattern)

    # 知らせた「変わったこと」の番号は大きいほう
    $b.SeenChange = 9; Save-GuiSettings $b $path
    $a.SeenChange = 7; Save-GuiSettings $a $path
    Assert-Equal 9 (Read-GuiSettings $path).SeenChange

    # 設定のファイルが消えた・壊れたときは、この画面の内容で作り直す
    foreach ($text in @($null, '{ こわれた')) {
        if ($null -eq $text) { Remove-Item -LiteralPath $path } else { [System.IO.File]::WriteAllText($path, $text) }
        Save-GuiSettings $b $path
        Assert-Equal 'B2|B|Replace|340|False|Replace,Search,Check' (& $show)
    }
}

Test-Case 'Start-ExcelTools: 見ただけの処理では、ほかの画面が保存した入力を消さない。別の処理を選ぶと、ほかの画面の新しい入力が出る' -WindowsOnly {
    $path = Join-Path (New-TestDir) '画面の設定.json'
    $form = New-GuiWindow -SettingsPath $path -Tool 'Search' -Quiet
    try {
        $form.Show(); [System.Windows.Forms.Application]::DoEvents()
        $s = Get-GuiState
        $value = { param($Name) (Get-GuiValues)[$Name] }
        # 開いている間に、ほかの画面が検索と置換の入力を保存した
        $other = Read-GuiSettings $path
        $other.Tools['Search'] = @{ Pattern = 'ほかの画面' }; $other.Tools['Replace'] = @{ Pattern = 'ほかの画面の置換' }
        Save-GuiSettings $other $path
        Select-GuiTool 'Replace'
        Assert-Equal 'ほかの画面の置換' (& $value 'Pattern')
        Assert-Equal 'ほかの画面' (Read-GuiSettings $path).Tools['Search'].Pattern '見ただけの検索は書かない'
        Select-GuiTool 'Search'
        Assert-Equal 'ほかの画面' (& $value 'Pattern')
        # この画面で変えたものは書く
        Set-GuiControlValue @($s.Bindings | Where-Object { $_.Field.Name -eq 'Pattern' })[0] 'この画面'
        $form.Close()
    }
    finally { $form.Dispose() }
    $r = Read-GuiSettings $path
    Assert-Equal 'この画面|ほかの画面の置換' ('{0}|{1}' -f $r.Tools['Search'].Pattern, $r.Tools['Replace'].Pattern)
}

Test-Case 'Start-ExcelTools: 変わったことの一覧は番号・日付・処理が正しく、初めて使う人には知らせず、前に知らせたものより新しいものだけを知らせる' {
    $dir = New-TestDir
    $catalog = Get-GuiCatalog
    $data = (Import-PowerShellDataFile -LiteralPath (Join-Path $script:ToolsDir 'gui/変わったこと.psd1')).Changes
    $nos = @($data | ForEach-Object { $_.No })
    Assert-Equal @($nos | Sort-Object -Unique -Descending) $nos '番号は重ならず、新しいものが上'
    Assert-Equal @($data | ForEach-Object { $_.Date } | Sort-Object -Descending) @($data | ForEach-Object { $_.Date }) '日付も新しいものが上'
    foreach ($c in $data) {
        Assert-Match $c.Date '^20\d\d/(0[1-9]|1[0-2])/(0[1-9]|[12]\d|3[01])$' "No $($c.No)"
        Assert-True ($c.Text.EndsWith('。') -and $c.Text.Length -le 90) "No $($c.No): 90 文字以内で「。」で終わる（$($c.Text.Length) 文字）"
        Assert-True (-not $c.Tool -or @($catalog.Tools | Where-Object Id -eq $c.Tool).Count -eq 1) "No $($c.No): Tool は処理の Id"
    }
    $shipped = @(Get-GuiChanges $catalog)
    Assert-Equal $data.Count $shipped.Count
    Assert-Match (@($shipped | Where-Object No -eq 3)[0].Text) '^「文字を置き換える（置換）」: '

    # 読めない・無いファイルでも、画面が開けなくならない。形の違う行は飛ばす
    $path = Join-Path $dir '変わったこと.psd1'
    Assert-Equal 0 @(Get-GuiChanges $catalog $path).Count '無い'
    [System.IO.File]::WriteAllText($path, '@{ Changes = @(', (New-Object System.Text.UTF8Encoding($true)))
    Assert-Equal 0 @(Get-GuiChanges $catalog $path).Count '壊れている'
    [System.IO.File]::WriteAllText($path, "@{ Changes = @( @{ No = 9; Date = '2027/01/02'; Text = 'う。' }; @{ No = 'x'; Text = 'だめ。' }; @{ No = 10; Date = '2027/01/02'; Tool = 'Search'; Text = 'え。' }; @{ No = 7; Date = '2027/01/01'; Text = 'あ。' }; @{ No = 8; Date = '2027/01/01'; Tool = 'なし'; Text = 'い。' } ) }", (New-Object System.Text.UTF8Encoding($true)))
    $changes = @(Get-GuiChanges $catalog $path)
    Assert-Equal @(10, 9, 8, 7) @($changes | ForEach-Object { $_.No })
    $new = { param($Seen) @(Select-GuiNewChanges $changes $Seen | ForEach-Object { $_.No }) }
    Assert-Equal 0 (& $new $null).Count '初めて使う人'
    Assert-Equal @(10, 9, 8, 7) (& $new 0) '番号を覚える前の版から新しくなった人'
    Assert-Equal @(10, 9) (& $new 8)
    Assert-Equal 0 (& $new 10).Count '見たあと'
    Assert-Equal 0 (& $new 99).Count
    Assert-Equal "・「文字を探す（検索）」: え。`n・う。`n・い。`nほか 1 件は、左下の「変わったこと」で見られます。" (Format-GuiNews $changes)
    Assert-Equal "・い。" (Format-GuiNews $changes[2])
    Assert-Equal "2027/01/02`n・「文字を探す（検索）」: え。`n・う。`n`n2027/01/01`n・い。`n・あ。" (Format-GuiChanges $changes)

    # 知らせた番号は設定に残る
    $file = Join-Path $dir '画面の設定.json'
    $settings = Read-GuiSettings $file
    Assert-Equal $null $settings.SeenChange '初めて使うとき'
    $settings.SeenChange = 8
    Save-GuiSettings $settings $file
    Assert-Equal 8 (Read-GuiSettings $file).SeenChange
    [System.IO.File]::WriteAllText($file, '{ "LastTool": "Search" }')
    Assert-Equal 0 (Read-GuiSettings $file).SeenChange '番号を覚える前の版で保存した設定'
}

Test-Case 'Start-ExcelTools: 新しい版で開くと、変わったことを画面の上に 1 回だけ出す。左下の「変わったこと」でいつでも見られる' -WindowsOnly {
    $settings = Join-Path (New-TestDir) '画面の設定.json'
    $latest = @(Get-GuiChanges (Get-GuiCatalog))[0].No
    $open = {
        param([scriptblock] $Check)
        $form = New-GuiWindow -SettingsPath $settings -Tool 'Search' -Quiet
        try { $form.Show(); [System.Windows.Forms.Application]::DoEvents(); & $Check $form (Get-GuiState); $form.Close() } finally { $form.Dispose() }
    }
    & $open { param($form, $s) Assert-True (-not $s.NewsShown) '初めて使うとき'; Assert-Equal '変わったこと' $s.ChangesLink.Text }
    Assert-Equal $latest (Read-GuiSettings $settings).SeenChange

    # 前の版で保存した設定（番号が無い）。窓をいちばん小さくしても、知らせの文が切れず、入力欄と重ならない
    [System.IO.File]::WriteAllText($settings, '{ "LastTool": "Search" }')
    & $open {
        param($form, $s)
        Assert-True $s.NewsShown '新しくなったとき'
        Assert-Match $s.NewsText.Text '^・'
        foreach ($size in $form.Size, $form.MinimumSize) {
            $form.Size = $size
            [System.Windows.Forms.Application]::DoEvents()
            $need = [System.Windows.Forms.TextRenderer]::MeasureText($s.NewsText.Text, $s.NewsText.Font, (New-Object System.Drawing.Size($s.NewsText.Width, 0)), [System.Windows.Forms.TextFormatFlags]::WordBreak).Height
            Assert-True ($s.NewsText.Height -ge $need -and $s.NewsText.Bottom -le $s.NewsBar.Height) ('知らせの文 {0} / 要る高さ {1} / 帯 {2}' -f $s.NewsText.Bounds, $need, $s.NewsBar.Bounds)
            Assert-True ($s.NewsClose.Right -le $s.NewsBar.Width) '「閉じる」が切れない'
            Assert-Equal $s.NewsBar.Bottom $s.Split.Top '一覧と入力欄は、知らせの下'
            Assert-True ($s.FieldsHost.Height -ge 60) "入力欄の高さ $($s.FieldsHost.Height)"
        }
        $s.NewsClose.PerformClick()
        [System.Windows.Forms.Application]::DoEvents()
        Assert-True (-not $s.NewsBar.Visible -and $s.Split.Top -eq 0) '「閉じる」で消え、場所が戻る'
        Assert-Equal 190 ([int]$s.Right.RowStyles[5].Height) '記録の欄の高さも戻る'
        Assert-Match (Show-GuiChanges) '^20\d\d/\d\d/\d\d\n・'
        $f = New-GuiChangesForm
        try { Assert-Match $f.Controls[0].Text '変わったこと' } finally { $f.Dispose() }
    }
    & $open { param($form, $s) Assert-True (-not $s.NewsShown) '2 回目は出さない' }

    # 最後に見たときより新しいものだけ
    [System.IO.File]::WriteAllText($settings, ('{{ "LastTool": "Search", "SeenChange": {0} }}' -f ($latest - 1)))
    & $open { param($form, $s) Assert-Equal 1 $s.News.Count; Assert-True $s.NewsShown; Invoke-GuiRun; Assert-True (-not $s.NewsShown -and -not $s.NewsBar.Visible) '「実行」を押すと消える' }
}

Test-Case 'Start-ExcelTools: 画面で処理を選び、入力して実行すると、記録と結果が出る。入力の誤り・試しに実行・ドロップ・PowerShell の画面での実行' -WindowsOnly {
    $dir = New-TestDir
    $form = New-GuiWindow -SettingsPath (Join-Path $dir '画面の設定.json') -Tool 'Search' -Quiet
    try {
        $s = Get-GuiState
        Assert-Equal '文字を探す（検索）' $s.Title.Text
        Assert-Equal @('Pattern', 'Path', 'SimpleMatch', 'IncludeWord', 'OutXlsx') @($s.Bindings | Where-Object { $_.Field.Main } | ForEach-Object { $_.Field.Name })
        Assert-Equal $true $s.Bindings[2].Input.Checked '最初の値（入れた文字をそのまま探す）'
        # 欄の下には短い説明を出し、必ず入れる欄に印を付ける
        $texts = @($s.WrapLabels | ForEach-Object { $_.Text })
        Assert-True ($texts -contains '大文字と小文字は区別しません。') ($texts -join ' / ')
        Assert-True ($texts -contains '空欄なら「ドキュメント\Excel ツールの結果」に保存します。') ($texts -join ' / ')
        Assert-Equal @('探す文字 *', '探すファイル・フォルダ *', '結果の保存先') @($s.Bindings | Where-Object { $_.Field.Main -and $_.Field.Kind -ne 'Switch' } | ForEach-Object { $_.Rows[0].Text })
        # 表示していない画面では Visible が false になるので、画面が覚えている状態で確かめる
        Assert-True (-not $s.WhatIfShown) '書き換えない処理には「試しに実行」を出さない'
        Assert-True (@($s.Tree.Nodes | ForEach-Object { $_.Text }) -contains '担当者向け') '一覧'

        # 実行: 結果の欄が空なら既定の保存先を入れ、記録に出力が出て、結果を開けるようになる
        Set-GuiValue 'Pattern' 'TODO'
        Set-GuiValue 'Path' @((Join-Path $script:Fixtures 'grep/sample.xlsx'))
        $out = Join-Path $dir '検索.xlsx'
        Set-GuiValue 'OutXlsx' $out
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '件ヒット'
        Assert-Match $s.Log.Text '終わりました'
        Assert-Equal $out $s.ResultPath
        Assert-True $s.OpenButton.Enabled '結果を開く'
        Assert-Equal '最近使ったもの|文字を探す（検索）' ('{0}|{1}' -f $s.Tree.Nodes[0].Text, $s.Tree.Nodes[0].Nodes[0].Text) '実行した処理は一覧の先頭の「最近使ったもの」に出る'

        # 問い合わせ用にコピー: 入れた内容と、最後の実行の記録が入る
        Copy-GuiSupport
        foreach ($p in '選んでいる処理: 文字を探す（検索）', '最後の実行: 文字を探す（検索）.+ → 終わりました', '・探す文字: TODO', 'ツールの版: \d{4}/', '記録:\r\n■ 文字を探す（検索）[\s\S]+件ヒット') { Assert-Match $s.LastSupport $p }
        if ($s.CanDrop) { Assert-Equal $s.LastSupport ([System.Windows.Forms.Clipboard]::GetText()) 'クリップボード' }

        # 知らせがあれば、緑の「終わりました」だけにしないで、件数と中身を最後に黄色で出し、結果の Excel にも書き足す
        Assert-NotMatch $s.Log.Text '確かめてほしいこと' '知らせの無いとき'
        Assert-Equal '終わりました|True' ('{0}|{1}' -f $s.Status.Text, ($s.Status.BackColor -eq $s.Status.Parent.BackColor))
        $books = Join-Path $dir '設計書'
        New-Item -ItemType Directory -Path $books | Out-Null
        Copy-Item -LiteralPath (Join-Path $script:Fixtures 'grep/sample.xlsx') -Destination $books
        foreach ($n in '旧資料.doc', 'メモ.csv') { [System.IO.File]::WriteAllText((Join-Path $books $n), 'x') }
        Set-GuiValue 'Path' @($books)
        $noted = Join-Path $dir '検索_知らせ.xlsx'
        Set-GuiValue 'OutXlsx' $noted
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '出力 \d+ 件:[\s\S]+確かめてほしいこと 2 件:\s+・古い形式（\.doc）[\s\S]+・Excel・Word ではないため、[\s\S]+結果のファイルにも書き足しました。\s+終わりました（[\d.]+ 秒）。確かめてほしいこと 2 件\s*$'
        Assert-Equal '終わりました。確かめてほしいこと 2 件|False' ('{0}|{1}' -f $s.Status.Text, ($s.Status.BackColor -eq $s.Status.Parent.BackColor))
        Assert-Equal @('検索結果', '条件', '知らせ') (Read-XlsxSheet $noted 1).Sheets
        Copy-GuiSupport
        Assert-Match $s.LastSupport '終わりました（[\d.]+ 秒）。確かめてほしいこと 2 件'
        Set-GuiValue 'Path' @((Join-Path $script:Fixtures 'grep/sample.xlsx'))
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Equal '終わりました|True' ('{0}|{1}' -f $s.Status.Text, ($s.Status.BackColor -eq $s.Status.Parent.BackColor)) '次の実行には残さない'

        # 結果の保存先は空欄でよいので、ツールでは必ず要る引数でも、必ず入れる印を付けない
        Select-GuiTool 'Merge'
        Assert-Equal @('まとめるファイル・フォルダ *', 'まとめたブックの保存先') @($s.Bindings | Where-Object { @('Path', 'OutXlsx') -contains $_.Field.Name } | ForEach-Object { $_.Rows[0].Text })

        # 入力の誤りは実行しない
        Select-GuiTool 'Compare'
        Invoke-GuiRun
        Assert-Equal @('「旧（変更前）のファイル・フォルダ」を入れてください', '「新（変更後）のファイル・フォルダ」を入れてください') $s.LastErrors
        Assert-True ($null -eq $s.Run) '実行していない'
        Copy-GuiSupport
        Assert-Match $s.LastSupport '入力の誤り: 「旧（変更前）のファイル・フォルダ」を入れてください'
        Assert-Equal 'MistyRose|Window' ('{0}|{1}' -f $s.Bindings[0].Input.BackColor.Name, $s.Bindings[2].Input.BackColor.Name) '誤りのある欄の色を変える'
        Assert-Equal '' $s.Bindings[2].Input.Text '誤りがあるときは、結果の欄に既定の保存先を入れない'

        # 前の入力を戻す
        Select-GuiTool 'Search'
        Assert-Equal 'TODO' $s.Bindings[0].Input.Text

        # 書き換える処理は、最初は「試しに実行」（ファイルは変わらない）
        Select-GuiTool 'ResetView'
        Assert-True ($s.WhatIfShown -and $s.WhatIf.Checked) '試しに実行'
        $book = Copy-Fixture 'deliverable/bad.xlsx'
        $before = (Get-FileHash -LiteralPath $book).Hash
        Add-GuiPaths @($book)
        Assert-Equal @($book) @((Get-GuiValues)['Path']) 'ドロップしたファイルは空いているパスの欄に入る'
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.Log.Text '試しに実行'
        Assert-Equal $before (Get-FileHash -LiteralPath $book).Hash 'ファイルは書き換えない'

        # 詳細な設定
        $s.ShowAdvanced.Checked = $false
        Assert-True (-not $s.AdvancedShown) '詳細な設定は隠す'
        $s.ShowAdvanced.Checked = $true
        Assert-True $s.AdvancedShown '詳細な設定を出す'
        # 隠した詳細な設定に入れてある欄の数を出す
        Select-GuiTool 'Search'
        Set-GuiValue 'Target' @('Value')
        $s.ShowAdvanced.Checked = $false
        Assert-Equal '1|詳細な設定も表示する（1 件入れています）' ('{0}|{1}' -f $s.AdvancedCount, $s.ShowAdvanced.Text)
        Set-GuiValue 'Target' @()
        $s.ShowAdvanced.Checked = $true
        Assert-Equal '0|詳細な設定も表示する' ('{0}|{1}' -f $s.AdvancedCount, $s.ShowAdvanced.Text)

        # 2 つ落とすと旧・新に分けて入れる（版数の古い方が旧）
        Select-GuiTool 'Compare'
        $v1 = Join-Path $dir '設計書_v1.0.xlsx'
        $v2 = Join-Path $dir '設計書_v1.1.xlsx'
        foreach ($p in @($v1, $v2)) { Copy-Item -LiteralPath (Join-Path $script:Fixtures 'grep/sample.xlsx') -Destination $p }
        Add-GuiPaths @($v2, $v1)
        Assert-Equal "$v1|$v2" ('{0}|{1}' -f $s.Bindings[0].Input.Text, $s.Bindings[1].Input.Text)

        # フォルダに保存する処理は、そのフォルダに書いた結果のファイルを開けるようにする
        Select-GuiTool 'Markdown'
        Set-GuiValue 'Path' @((Join-Path $script:Fixtures 'grep/sample.xlsx'))
        $mdDir = Join-Path $dir 'md'
        Set-GuiValue 'OutDir' $mdDir
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Equal (Join-Path $mdDir 'sample.md') $s.ResultPath ($s.Log.Text)
        Assert-Equal $mdDir $s.ResultDir

        # 1 つのファイルにまとめる処理は、空欄なら、.txt の名前を入れて実行する
        Select-GuiTool 'MarkdownOne'
        Set-GuiValue 'Path' @((Join-Path $script:Fixtures 'grep/sample.xlsx'))
        Invoke-GuiRun
        Wait-GuiRun -TimeoutSeconds 120
        Assert-Match $s.ResultPath '設計書のまとめ_[\d_]+\.txt$' ($s.Log.Text)
        Assert-True (Test-Path -LiteralPath $s.ResultPath) $s.Log.Text
        Assert-Match $s.Log.Text '確認の番号'

        # 途中で入力が要るツールは PowerShell の画面で実行する（テストでは起動しない）
        Select-GuiTool 'Analysis'
        Assert-Equal 'PowerShell の画面で実行' $s.RunButton.Text
        Set-GuiValue 'Path' $dir
        Invoke-GuiRun
        Assert-True (Test-Path -LiteralPath $s.LastConsoleScript) 'PowerShell の画面で実行するスクリプト'

        # 閉じるときに画面の大きさを覚える
        Save-GuiWindowBounds
        # 画面より大きい大きさは Windows が縮めるので、いまの大きさと比べる
        Assert-Equal ('{0},{1},{2},{3}' -f $form.Bounds.X, $form.Bounds.Y, $form.Bounds.Width, $form.Bounds.Height) $s.Settings.Window

        # やりたいことを言葉で探す
        Update-GuiTree '検索'
        $labels = @($s.Tree.Nodes | ForEach-Object { $_.Nodes } | ForEach-Object { $_.Nodes } | ForEach-Object { $_.Text })
        Assert-True ($labels -contains '文字を探す（検索）') ($labels -join ', ')

        # 探す欄の Enter は実行せず、見つかった処理を選ぶ
        $s.Find.Text = '提出前'
        $key = New-Object System.Windows.Forms.KeyEventArgs([System.Windows.Forms.Keys]::Enter)
        Invoke-GuiFindKey $key
        Assert-Equal 'Check|True' ('{0}|{1}' -f $s.Entry.Id, $key.SuppressKeyPress)
        Assert-True ($null -eq $s.Run) '実行しない'
        $s.Find.Text = '見つからない言葉'
        Assert-True (-not (Select-GuiFound)) '見つからなければ選び直さない'
        Assert-Equal 'Check' $s.Entry.Id
    }
    finally { $form.Dispose() }
}

Test-Case 'Start-ExcelTools: 問い合わせ用の内容に、処理・入れた内容・ツールの版・最後の実行の記録をまとめる' {
    # 入れた内容: 空の欄は書かず、最初からチェックの付いた欄は外したときだけ書く。多いファイルは 5 つまで
    $entry = Get-TestEntry 'Search'
    $lines = @(Format-GuiInputLines (Get-GuiFields $entry) @{ Pattern = ' 顧客コード '; Path = @(1..7 | ForEach-Object { "D:\設計書\$_.xlsx" }); SimpleMatch = $false; IncludeWord = $true; OutXlsx = ''; CaseSensitive = $true; NoRecurse = $false; In = @() })
    Assert-Equal @('・探す文字: 顧客コード', '・探すファイル・フォルダ: D:\設計書\1.xlsx、D:\設計書\2.xlsx、D:\設計書\3.xlsx、D:\設計書\4.xlsx、D:\設計書\5.xlsx、ほか 2 件',
        '・入れた文字をそのまま探す: チェックなし', '・大文字と小文字を区別する: チェックあり') $lines
    $date = [pscustomobject]@{ Name = 'AsOf'; Label = '基準日'; Kind = 'Date'; Default = $null }
    Assert-Equal @('・基準日: 2026/12/01') @(Format-GuiInputLines @($date) @{ AsOf = [datetime]'2026-12-01' }) '日付'

    # 記録: 最後の実行の分だけ。ツールが出した「■」の行では切らない。長いときは 1 行目と後ろを残す
    $head = '■ 文字を探す（検索）　10:01:00'
    $log = "$head`n前の実行`n`n$head`n& 'x'`n■ ツールの見出し`n" + ((1..200 | ForEach-Object { "行 $_" }) -join "`n") + "`nエラー: 開けません`n`n"
    Assert-Equal @($head, '（途中の 200 行は省きました）', '行 199', '行 200', 'エラー: 開けません') @((Select-GuiLogTail $log $head -MaxLines 4) -split '\r?\n')
    Assert-Equal @($head, "& 'x'", '■ ツールの見出し', '行 1') @(@((Select-GuiLogTail $log $head -MaxLines 500) -split '\r?\n') | Select-Object -First 4)
    Assert-True ((Select-GuiLogTail $log $head -MaxLength 100).Length -le 140) '長さ'
    Assert-Match (Select-GuiLogTail (('あ' * 5000) + "`nエラー: 止まりました")) '^あ{300}…\r\nエラー: 止まりました$'
    Assert-Equal '' (Select-GuiLogTail "`n`n")

    # 版: 中身が同じなら、置き場所が違っても同じ目印。スクリプトが変わると変わり、結果などのほかのファイルでは変わらない
    $dir = New-TestDir
    foreach ($d in 'a', 'b') {
        $tools = Join-Path (Join-Path $dir $d) 'tools'
        New-Item -ItemType Directory -Force (Join-Path $tools 'gui') | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $tools 'x.ps1'), 'x')
        [System.IO.File]::WriteAllText((Join-Path $tools 'gui/一覧.psd1'), '@{}')
        foreach ($f in 'x.ps1', 'gui/一覧.psd1') { (Get-Item -LiteralPath (Join-Path $tools $f)).LastWriteTime = [datetime]'2026-12-01 09:05' }
    }
    $a = Join-Path $dir 'a/tools'; $b = Join-Path $dir 'b/tools'
    $version = Get-GuiToolsVersion $a
    Assert-Match $version '^2026/12/01 09:05（[0-9a-f]{8}）$'
    [System.IO.File]::WriteAllText((Join-Path $b 'メモ.csv'), 'y')
    Assert-Equal $version (Get-GuiToolsVersion $b)
    [System.IO.File]::WriteAllText((Join-Path $b 'x.ps1'), 'y')
    (Get-Item -LiteralPath (Join-Path $b 'x.ps1')).LastWriteTime = [datetime]'2026-12-02 10:00'
    Assert-Match (Get-GuiToolsVersion $b) '^2026/12/02 10:00（'
    Assert-True ((Get-GuiToolsVersion $b).Substring(16) -ne $version.Substring(16)) '中身が変わると、目印も変わる'
    Assert-Match (Get-GuiToolsVersion) '^\d{4}/\d\d/\d\d \d\d:\d\d（[0-9a-f]{8}）$'

    # 置き場所: 入れたものなら配布元と、更新を確かめた日時（配布元には触らない）
    Assert-Equal ('フォルダから直接（{0}）' -f $a) (Get-GuiInstallText $a)
    $json = Join-Path $dir 'a/install.json'
    [System.IO.File]::WriteAllText($json, '{"Source":"\\\\server\\share\\tools","Fingerprint":"abc","LastCheck":"2026-12-20T08:30:00"}')
    Assert-Equal 'この PC に入れたもの（配布元: \\server\share\tools、更新を確かめた日時: 2026/12/20 08:30）' (Get-GuiInstallText $a)
    [System.IO.File]::WriteAllText($json, '{"Source":"\\\\server\\share\\tools","Fingerprint":"","LastCheck":"0001-01-01T00:00:00"}')
    Assert-Equal 'この PC に入れたもの（配布元: \\server\share\tools、写せていないファイルあり）' (Get-GuiInstallText $a)

    $text = Format-GuiSupportText @{ Label = '文字を探す（検索）'; Id = 'Search'; LastRun = 'まだ実行していません'; Errors = @('「探す文字」を入れてください'); Inputs = @(); Version = $version; Install = '場所'; Environment = (Get-GuiEnvironmentText); Time = [datetime]'2026-12-23 17:05'; Log = '' }
    foreach ($p in '選んでいる処理: 文字を探す（検索）（Search）', '最後の実行: まだ実行していません', '入力の誤り: 「探す文字」を入れてください', '（空のまま）', "ツールの版: $version", 'PowerShell \d', 'コピーした日時: 2026/12/23 17:05', '（ありません）') { Assert-Match $text $p }
}

Test-Case 'Start-ExcelTools: どの処理でも、詳細な設定を出しても、いちばん下の欄までスクロールできる。窓を小さくしても右端が切れない' -WindowsOnly {
    $form = New-GuiWindow -SettingsPath (Join-Path (New-TestDir) '画面の設定.json') -Tool 'Search' -Quiet
    try {
        $form.Show()
        $s = Get-GuiState
        $short = New-Object System.Collections.Generic.List[string]
        $form.Size = New-Object System.Drawing.Size(1000, 760)
        foreach ($t in $s.Catalog.Tools) {
            $s.ShowAdvanced.Checked = $false
            Select-GuiTool $t.Id
            foreach ($advanced in $false, $true) {
                $s.ShowAdvanced.Checked = $advanced
                [System.Windows.Forms.Application]::DoEvents()
                $range = $s.FieldsHost.DisplayRectangle.Height
                if ($range -lt $s.Fields.Height) { $short.Add(('{0}（詳細 {1}）: {2} < {3}' -f $t.Id, $advanced, $range, $s.Fields.Height)) }
            }
        }
        Assert-Equal '' ($short -join ' / ')

        # 説明の長い処理を選んだまま、窓を大きいところからいちばん小さくする
        $s.ShowAdvanced.Checked = $false
        Select-GuiTool 'Search'
        $form.Size = New-Object System.Drawing.Size(1180, 860)
        [System.Windows.Forms.Application]::DoEvents()
        $form.Size = $form.MinimumSize
        [System.Windows.Forms.Application]::DoEvents()
        $width = $s.Split.Panel2.ClientSize.Width
        $need = [System.Windows.Forms.TextRenderer]::MeasureText($s.Summary.Text, $s.Summary.Font, (New-Object System.Drawing.Size($s.Summary.Width, 0)), [System.Windows.Forms.TextFormatFlags]::WordBreak).Height
        Assert-True ($s.Summary.Right -le $width -and $s.Summary.Height -ge $need) ('処理の説明 {0} / 要る高さ {1}・幅 {2}' -f $s.Summary.Bounds, $need, $width)
        Assert-True ($s.FieldsHost.Right -le $width) ('入力欄の右端 {0} / 幅 {1}' -f $s.FieldsHost.Right, $width)
    }
    finally { $form.Dispose() }
}

Test-Case 'Start-ExcelTools: 1 つの数の欄は区切らずに読み（8,000 は 8000）、ほかのカンマ（7,5）は誤りとして知らせる。複数の数の欄は区切って読む' {
    $review = Get-TestEntry 'Review'
    $r = ConvertTo-GuiArguments $review (Get-GuiFields $review) @{ Path = @('a.xlsx'); OutDir = 'out'; MaxChars = '8,000' }
    Assert-Equal 0 $r.Errors.Count ($r.Errors -join ' / ')
    Assert-Equal '8000|Int32' ('{0}|{1}' -f $r.Arguments['MaxChars'], $r.Arguments['MaxChars'].GetType().Name) '3 桁ごとのカンマを除いて読む'
    $r = ConvertTo-GuiArguments $review (Get-GuiFields $review) @{ Path = @('a.xlsx'); OutDir = 'out'; MaxChars = '１２，０００' }
    Assert-Equal '12000' ([string]$r.Arguments['MaxChars']) '全角の数字とカンマも読む'
    $data = Get-TestEntry 'TestData'
    $r = ConvertTo-GuiArguments $data (Get-GuiFields $data) @{ Path = @('a.xlsx'); OutDir = 'out'; Rows = '1,000' }
    Assert-Equal '1000' ([string]$r.Arguments['Rows'])

    $effort = Get-TestEntry 'Effort'
    $r = ConvertTo-GuiArguments $effort (Get-GuiFields $effort) @{ Path = @('a.xlsx'); HoursPerDay = '7,5' }
    Assert-Equal @('「1 人日の時間」は数で入れてください') $r.Errors '小数点のつもりのカンマは、黙って 7 にしない'
    Assert-Equal @('HoursPerDay') $r.ErrorFields
    $r = ConvertTo-GuiArguments $effort (Get-GuiFields $effort) @{ Path = @('a.xlsx'); HoursPerDay = '1,234.5'; Tolerance = '8 000' }
    Assert-Equal '1234.5' ([string]$r.Arguments['HoursPerDay'])
    Assert-Equal @('Tolerance') $r.ErrorFields '空白で区切った 1 つの数の欄も誤り'

    $limits = Get-TestEntry 'Limits'
    $r = ConvertTo-GuiArguments $limits (Get-GuiFields $limits) @{ Path = @('a.csv'); Percentiles = '10, 90' }
    Assert-Equal @('10', '90') @($r.Arguments['Percentiles'] | ForEach-Object { [string]$_ }) '複数の数の欄は、カンマ・読点・空白で区切る'
}

Test-Case 'Start-ExcelTools: 画面が入れた結果の保存先のまま、もう一度実行すると、新しい名前にする（前の結果を上書きしない）' {
    $dir = New-TestDir
    $search = Get-TestEntry 'Search'
    $fields = Get-GuiFields $search
    $now = Get-Date '2026-10-23 10:15:00'
    $first = Get-GuiDefaultOutputs $search $fields @{ OutXlsx = '' } -Dir $dir -Now $now
    Assert-Equal '検索_20261023_101500.xlsx' (Split-Path -Leaf $first['OutXlsx'])
    [System.IO.File]::WriteAllText($first['OutXlsx'], 'x')
    # 1 回目のあと、結果の欄には画面が入れた名前が出ている
    $again = Get-GuiDefaultOutputs $search $fields @{ OutXlsx = $first['OutXlsx'] } -Dir $dir -Now $now -AutoFilled $first
    Assert-Equal '検索_20261023_101500(2).xlsx' (Split-Path -Leaf $again['OutXlsx'])
    $later = Get-GuiDefaultOutputs $search $fields @{ OutXlsx = $first['OutXlsx'] } -Dir $dir -Now $now.AddMinutes(5) -AutoFilled $first
    Assert-Equal '検索_20261023_102000.xlsx' (Split-Path -Leaf $later['OutXlsx'])
    # 自分で入れ直した保存先はそのまま
    $typed = Get-GuiDefaultOutputs $search $fields @{ OutXlsx = (Join-Path $dir '自分で決めた.xlsx') } -Dir $dir -Now $now -AutoFilled $first
    Assert-Equal 0 $typed.Count '入れ直した保存先'
}

Test-Case 'Start-ExcelTools: 同じことをするコマンド・スクリプトは、日付の引数と、Word などが書く右の引用符（U+2019）を含む文字でも、そのまま動く' {
    $dir = New-TestDir
    $tool = Join-Path $dir "Customer$([char]0x2019)s tool.ps1"
    [System.IO.File]::WriteAllText($tool, "param([datetime] `$AsOf, [string] `$Path, [string[]] `$Names)`r`n'{0}|{1}|{2}' -f `$AsOf.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture), `$Path, (`$Names -join '+')`r`n", (New-Object System.Text.UTF8Encoding($true)))
    $path = "D:\資料\Customer$([char]0x2019)s 要件$([char]0x2018)案$([char]0x201A)$([char]0x201B).xlsx"
    $arguments = [ordered]@{ AsOf = (Get-Date '2026-10-20'); Path = $path; Names = [string[]]@("O'Brien", 'x') }
    $command = Format-GuiCommandLine $tool $arguments
    Assert-Equal "2026-10-20|$path|O'Brien+x" (Invoke-Expression $command) "コマンドをコピーで写すコマンド: $command"
    Assert-Equal '2026-10-20' (Invoke-Expression (ConvertTo-GuiLiteral ([datetime]'2026-10-20'))).ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture) '式でも日付'

    # PowerShell の画面で実行するスクリプト（AI レビュー・品質評価の定性分析）
    $script = New-GuiConsoleScript $tool $arguments '定性分析' -Dir $dir
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($script, [ref]$null, [ref]$errors)
    Assert-Equal 0 @($errors).Count (@($errors | ForEach-Object { $_.Message }) -join ' / ')
    # スクリプトの引数の行を実行すると、元と同じ値になる
    $arguments = @{}
    foreach ($line in @([System.IO.File]::ReadAllLines($script) | Where-Object { $_ -like '$arguments`[*' })) { Invoke-Expression $line }
    Assert-Equal "2026-10-20|$path|O'Brien+x" ('{0}|{1}|{2}' -f $arguments['AsOf'].ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture), $arguments['Path'], ($arguments['Names'] -join '+'))
}

Test-Case 'Start-ExcelTools: 試しに実行（-WhatIf）では、雛形から作るファイルを記録の欄で確かめられる（ファイルは作らない）' {
    $dir = New-TestDir
    $tpl = Join-Path $dir '画面設計書_雛形.xlsx'
    New-SheetsBook $tpl ([ordered]@{ '画面概要' = @(@('項目', '値'), @('画面ID', '{{画面ID}}')) })
    $list = Join-Path $dir 'list.csv'
    @('画面ID', 'SCR001', 'SCR002') | Set-Content -LiteralPath $list -Encoding UTF8
    $out = Join-Path $dir 'out'
    $entry = Get-TestEntry 'NewDoc'
    $built = ConvertTo-GuiArguments $entry (Get-GuiFields $entry) @{ Template = $tpl; List = $list; FileName = '{{画面ID}}.xlsx'; OutDir = $out }
    Assert-Equal 0 $built.Errors.Count ($built.Errors -join ' / ')
    # 「試しに実行」を選んでいるときに画面が付ける引数
    $built.Arguments['WhatIf'] = $true
    $r = Wait-GuiToolRun (Start-GuiToolRun $entry.ToolPath $built.Arguments) -TimeoutSeconds 120
    Assert-True $r.Succeeded $r.Error
    Assert-Match ([string]$r.Summary.Text) 'SCR001\.xlsx\s+作成予定' '作るファイル'
    Assert-Match ([string]$r.Summary.Text) 'SCR002\.xlsx\s+作成予定'
    Assert-True (@($r.Messages | Where-Object { $_.Text -match '^2 ファイルを作る予定です' }).Count -eq 1) (($r.Messages | ForEach-Object { $_.Text }) -join ' / ')
    Assert-True (@($r.Messages | Where-Object { $_.Text -match '件ヒット' }).Count -eq 0) ('中で呼んだ検索の行は出さない: ' + (($r.Messages | ForEach-Object { $_.Text }) -join ' / '))
    Assert-True (-not (Test-Path -LiteralPath $out)) 'ファイルは作らない'
}

Test-Case 'Start-ExcelTools: Get-Help でヘルプが表示される' {
    $h = Get-Help $StartTool
    Assert-Match $h.Synopsis '画面'
    Assert-Equal 3 @($h.parameters.parameter | Where-Object { $_.description }).Count
}
