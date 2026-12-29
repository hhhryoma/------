[CmdletBinding(PositionalBinding = $false)]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('List', 'Gui', 'Check', 'ResetView', 'Compare', 'SpVersion', 'Search', 'Terms', 'Consistency', 'TestDraft', 'Size', 'Estimate', 'Quality', 'Analysis', 'Weekly', 'Actions', 'Merge', 'JoinTable', 'Pdf')]
    [string] $Action,

    # 「送る」は選んだファイルを引数の最後に並べるため、名前の無い引数はすべてここに入れる（PositionalBinding = $false）
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]] $Path,

    [string] $OutDir,

    [string] $Text,

    [switch] $NoOpen,

    [switch] $NoPause
)

$ErrorActionPreference = 'Stop'

#     「送る」メニューの項目。Label はショートカットの名前（Install-SendTo.ps1 が使う）、File は結果のファイル名。
#     Literal はツールが -Path をワイルドカードとして扱わない（そのまま渡す）もの、Document はできた Excel をそのまま資料に使うもの（「知らせ」のシートを足さない）
$actions = [ordered]@{
    Gui         = @{ Label = 'ツールの画面で開く'; Tool = 'Start-ExcelTools.ps1'; Literal = $true; Detail = '選んだファイル・フォルダを入れた状態で、ツールの画面を開きます（やりたいことは画面で選びます）' }
    Check       = @{ Label = '提出前チェック'; File = '提出前チェック'; Tool = 'Test-ExcelDeliverable.ps1'; Detail = '体裁・消し忘れ・情報漏れ・印刷のはみ出し（Word は変更履歴・コメント・隠し文字の残り）などを確かめ、結果の Excel を開きます' }
    ResetView   = @{ Label = '表示を整える'; Tool = 'Reset-ExcelView.ps1'; Detail = '開いたときに先頭シートの A1 が倍率 100% で表示される状態に直します（上書きします）' }
    Compare     = @{ Label = '差分（2 つ選ぶ）'; File = '差分'; Tool = 'Compare-Excel.ps1'; Literal = $true; Detail = '2 つのブック・Word 文書（またはフォルダ）を比べ、差分をシートの方眼のまま色付けした画面（ブラウザー）を開きます（一覧の Excel も保存）。版数（ファイル名。フォルダは中のファイルの版数）か更新日時の古い方を旧にします。3 つ以上か、版数の付いたファイルを置いたフォルダを 1 つ選ぶと、版を続けて比べます' }
    SpVersion   = @{ Label = 'SharePoint の版と比べる'; Tool = 'Compare-SharePointVersion.ps1'; Literal = $true; Detail = 'OneDrive で同期している SharePoint のファイルを 1 つ選び、バージョン履歴の番号（3.0 など）を入力すると、その版と現在の版の差分の画面（ブラウザー）を開きます（版は Excel で取り出します）' }
    Search      = @{ Label = '検索'; File = '検索'; Tool = 'Search-Excel.ps1'; Detail = '入力した文字を、値・数式・コメント・図形など（Word の文書も）から探し、結果の Excel を開きます' }
    Terms       = @{ Label = '表記ゆれ'; File = '表記ゆれ'; Tool = 'Test-ExcelTerms.ps1'; Detail = '表記ゆれ（ユーザ／ユーザー など）を Excel・Word の文書から見つけ、結果の Excel を開きます' }
    Consistency = @{ Label = '設計書の整合性チェック'; File = '整合性チェック'; Tool = 'Test-DesignConsistency.ps1'; Detail = '設計書どうしの参照の食い違いを見つけ、結果の Excel を開きます' }
    TestDraft   = @{ Label = 'テスト仕様書の下書き'; Document = $true; File = 'テスト仕様書の下書き'; Tool = 'New-TestSpecDraft.ps1'; Literal = $true; Detail = '画面設計書（とコード定義書・メッセージ一覧）のフォルダかファイルを選ぶと、必須・桁数・型・コード値・イベントのテストケースの下書きを作り、Excel を開きます' }
    Size        = @{ Label = '規模の見積もり'; File = '規模'; Tool = 'Measure-DesignSize.ps1'; Detail = '設計書の規模を数えて工数の目安を出し、結果の Excel を開きます' }
    Estimate    = @{ Label = '見積書の検算'; File = '見積書の検算'; Tool = 'Test-ExcelEstimate.ps1'; Detail = '見積書の合計の範囲漏れ・手入力の合計などを見つけ、結果の Excel を開きます' }
    Quality     = @{ Label = '品質評価'; Document = $true; Tool = 'New-QualityReport.ps1'; Literal = $true; Detail = '案件のフォルダ（品質評価の設定.csv を置いたもの）を選ぶと、品質の各ツールを実行して品質評価のブックを作り、開きます' }
    Analysis    = @{ Label = '品質評価の定性分析'; Document = $true; Tool = 'Invoke-QualityAnalysis.ps1'; Literal = $true; Detail = '品質評価のブック（またはそのフォルダ）を選ぶと、× と △ の指標の定性分析・対策の下書きを Copilot とクリップボードでやり取りして書き込み、開きます' }
    Weekly      = @{ Label = '週次報告'; Document = $true; Tool = 'New-WeeklyReport.ps1'; Literal = $true; Detail = '案件のフォルダ（週次報告の設定.csv を置いたもの）を選ぶと、WBS・指摘管理表・障害管理表から週次報告（進捗・指摘・障害と担当者ごとのやること）を作って開き、報告の文章をクリップボードに写します' }
    Actions     = @{ Label = '議事録の宿題'; File = '議事録の宿題'; Tool = 'Export-ActionItems.ps1'; Detail = '議事録（Word・Excel・テキスト）かそのフォルダを選ぶと、宿題（担当・期限付き）と決定事項を抜き出し、課題管理表の形の Excel を開きます' }
    Merge       = @{ Label = '1 つにまとめる'; Document = $true; File = 'まとめ'; Tool = 'Merge-Excel.ps1'; Detail = '選んだ Excel（またはフォルダの中の Excel）のシートを、元のファイルとシートが分かる目次を付けて 1 つのブックにまとめ、開きます' }
    JoinTable   = @{ Label = '一覧を 1 つの表につなげる'; File = '一覧のまとめ'; Tool = 'Join-ExcelTable.ps1'; Detail = '選んだ Excel（またはフォルダの中の Excel）にある同じ形の一覧の行を、元のファイル・シート・行の列を付けて 1 つの表につなげ、開きます' }
    Pdf         = @{ Label = 'PDF にする'; Tool = 'Export-ExcelToPdf.ps1'; Literal = $true; Detail = 'Excel・Word を PDF にして、元のファイルと同じフォルダに保存します（Excel・Word が必要）' }
}

if ($Action -eq 'List') {
    foreach ($key in $actions.Keys) {
        [pscustomobject]@{ Action = $key; Label = $actions[$key].Label; Detail = $actions[$key].Detail }
    }
    return
}

# ---------------------------------------------------------------- ヘルパー


function ConvertFrom-SendToArgument {
    #     「送る」から渡されたパスを直す。ドライブの直下（"D:\"）は、コマンドラインの解釈で D:" になって届く
    param([string] $Value)
    $v = $Value.Trim().Trim('"')
    if ($v -match '^[A-Za-z]:$') { $v += '\' }
    return $v
}

function Get-OldNew {
    #     2 つのパスを旧・新の順に並べる（ExcelTools.psm1 の Get-OldNewOrder）。ファイルは、両方に版数があり違えば版数で、そうでなければ更新日時で決める。
    #     フォルダは、名前の版数、中のファイルの版数、中でいちばん新しいファイルの更新日時の順に決める（フォルダそのものの更新日時は、
    #     旧のフォルダのファイルを Excel で開くだけで新しくなるので使わない）。戻り値: Old・New・Rule・ByTime
    param([string[]] $Pair)
    Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
    $a = Get-Item -LiteralPath $Pair[0]
    $b = Get-Item -LiteralPath $Pair[1]
    if ($a.PSIsContainer -ne $b.PSIsContainer) { throw 'ファイルどうし、またはフォルダどうしを選んでください' }
    return Get-OldNewOrder $a.FullName $b.FullName
}

function Get-ResultPath {
    #     結果のファイル名（名前_日時.xlsx）。同じ名前があれば連番を付ける
    param([string] $Dir, [string] $Name)
    $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss', [System.Globalization.CultureInfo]::InvariantCulture)
    $candidate = Join-Path $Dir ('{0}_{1}.xlsx' -f $Name, $stamp)
    for ($n = 2; Test-Path -LiteralPath $candidate; $n++) { $candidate = Join-Path $Dir ('{0}_{1}({2}).xlsx' -f $Name, $stamp, $n) }
    return $candidate
}

function Invoke-ActionTool {
    #     ツールを実行し、出力と文字の色はそのまま、知らせ（警告と黄色の行）を $notices に集める
    param([string] $ToolPath, [hashtable] $Arguments)
    # 色を付けない Write-Host の記録には、その画面のふだんの文字の色が入る（色の決まっていない画面では -1）
    $base = -1
    try { $base = [int]$Host.UI.RawUI.ForegroundColor } catch { }
    & $ToolPath @Arguments 3>&1 6>&1 | ForEach-Object {
        if ($_ -is [System.Management.Automation.WarningRecord]) { Write-Warning $_.Message; Add-RunNotice $notices $_.Message 'DarkYellow' }
        elseif ($_ -is [System.Management.Automation.InformationRecord]) {
            $data = $_.MessageData
            if ($data -isnot [System.Management.Automation.HostInformationMessage]) { Write-Host $data; return }
            $color = @{}
            if ($null -ne $data.ForegroundColor -and [int]$data.ForegroundColor -ge 0 -and [int]$data.ForegroundColor -ne $base) { $color['ForegroundColor'] = $data.ForegroundColor }
            Write-Host $data.Message -NoNewline:([bool]$data.NoNewLine) @color
            Add-RunNotice $notices $data.Message ([string]$color['ForegroundColor'])
        }
        else { $_ }
    }
}

# ---------------------------------------------------------------- 実行


$def = $actions[$Action]
$notices = New-Object System.Collections.Generic.List[string]
try { $Host.UI.RawUI.WindowTitle = 'Excel ツール - ' + $def.Label } catch { }

# 動いている間は、ほかで更新してもツールを入れ替えないようにする（「ツールの画面で開く」は、開いた画面が自分で印を付ける）
$inUse = $null
if ($Action -ne 'Gui') {
    Import-Module (Join-Path $PSScriptRoot 'ToolsInUse.psm1') -Force -DisableNameChecking
    $inUse = Enter-ToolsUse $PSScriptRoot
}

$failure = $null
try {
    $targets = @($Path | Where-Object { $_ -and $_.Trim() } | ForEach-Object { ConvertFrom-SendToArgument $_ })
    if ($targets.Count -eq 0) { throw 'ファイルまたはフォルダを選んで、右クリックの「送る」から実行してください' }
    foreach ($t in $targets) { if (-not (Test-Path -LiteralPath $t)) { throw "見つかりません: $t" } }
    $targets = @($targets | ForEach-Object { (Resolve-Path -LiteralPath $_).ProviderPath })

    if ($Action -eq 'Gui') {
        # 画面は別の PowerShell で開き、この画面はすぐに閉じる（ドラッグ＆ドロップのため STA で）
        $NoPause = [switch]$true
        $guiArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', ('"{0}"' -f (Join-Path $PSScriptRoot $def.Tool)))
        # 引数の最後が \" だと引用符の終わりと解釈されないため、末尾の区切りは外す（ドライブの直下は画面の側で直す）
        $guiArgs += @($targets | ForEach-Object { $t = $_.TrimEnd('\', '/'); if (-not $t) { $t = $_ }; '"{0}"' -f $t })
        if ($NoOpen) { Write-Host ('画面を開くコマンド: ' + ($guiArgs -join ' ')) }
        else { Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $guiArgs -WindowStyle Hidden }
        return
    }

    Write-Host ('{0}（{1} 件）' -f $def.Label, $targets.Count)
    foreach ($t in $targets) { Write-Host "  $t" }
    Write-Host ''

    Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
    $tool = Join-Path $PSScriptRoot $def.Tool
    # ほとんどのツールは -Path にワイルドカードを使えるため、[ ] を含む名前がそのまま通るようにする
    $toolPaths = $targets
    if (-not $def.Literal) { $toolPaths = @($targets | ForEach-Object { [System.Management.Automation.WildcardPattern]::Escape($_) }) }

    $out = $null
    if ($def.File) {
        if (-not $OutDir) {
            $docs = [Environment]::GetFolderPath('MyDocuments')
            if (-not $docs) { $docs = [System.IO.Path]::GetTempPath() }
            $OutDir = Join-Path $docs 'Excel ツールの結果'
        }
        $OutDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir)
        New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
        $out = Get-ResultPath $OutDir $def.File
    }

    switch ($Action) {
        'Compare' {
            # 差分はシートの方眼のまま色付けした HTML で開く（一覧の Excel も同じ名前で保存する）
            $html = [System.IO.Path]::ChangeExtension($out, '.html')
            if ($targets.Count -ge 3 -or ($targets.Count -eq 1 -and (Test-Path -LiteralPath $targets[0] -PathType Container))) {
                # 3 つ以上か、版数の付いたファイルを置いたフォルダ 1 つなら、版を続けて比べる（v1.0 → v1.1 → v1.2）
                Write-Host '版を続けて比べます（版数の順。版数が無ければ選んだ順）'
                Write-Host ''
                $null = Invoke-ActionTool $tool @{ Versions = $targets; OutXlsx = $out; OutHtml = $html }
            }
            else {
                if ($targets.Count -ne 2) { throw "比べるファイル（またはフォルダ）を 2 つ選んでください（$($targets.Count) 件選ばれています。版を続けて比べるときは 3 つ以上か、版数の付いたファイルを置いたフォルダを 1 つ）" }
                $pair = Get-OldNew $targets
                Write-Host "旧: $($pair.Old)"
                Write-Host "新: $($pair.New)"
                Write-Host ('（旧・新は{0}で決めました）' -f $pair.Rule)
                if ($pair.ByTime) {
                    $byTime = '版数で旧・新を決められないため、更新日時で決めました。逆のときは、ツールの画面（「ツールの画面で開く」）で旧と新を入れ替えて比べてください'
                    Write-Warning $byTime
                    Add-RunNotice $notices $byTime 'DarkYellow'
                }
                Write-Host ''
                $null = Invoke-ActionTool $tool @{ Old = $pair.Old; New = $pair.New; OutXlsx = $out; OutHtml = $html }
            }
            Write-Host "差分の一覧（Excel）: $out"
            $out = $html
        }
        'SpVersion' {
            if ($targets.Count -ne 1 -or (Test-Path -LiteralPath $targets[0] -PathType Container)) { throw "OneDrive で同期している SharePoint のファイルを 1 つ選んでください（$($targets.Count) 件選ばれています）" }
            # 版の番号は、-Text が無ければツールが入力を求める。差分の画面はツールが開く
            $spArgs = @{ Path = $targets[0]; NoOpen = [bool]$NoOpen }
            if ($Text) { $spArgs['Version'] = $Text }
            if ($OutDir) { $spArgs['OutDir'] = $OutDir }
            $null = Invoke-ActionTool $tool $spArgs
        }
        'TestDraft' {
            $null = Invoke-ActionTool $tool @{ DesignPath = $targets; OutXlsx = $out }
        }
        'Search' {
            if (-not $Text) { $Text = Read-Host '探す文字を入力してください' }
            if (-not $Text) { throw '探す文字が入力されていません' }
            $null = Invoke-ActionTool $tool @{ Pattern = $Text; SimpleMatch = $true; Path = $toolPaths; IncludeWord = $true; OutXlsx = $out }
        }
        'ResetView' {
            $results = @(Invoke-ActionTool $tool @{ Path = $toolPaths })
            $changed = @($results | Where-Object { $_.Result -ne '変更なし' })
            if ($changed.Count -gt 0) { $changed | Format-Table File, Result, Detail -AutoSize -Wrap | Out-Host }
        }
        'Pdf' {
            foreach ($t in $toolPaths) { Invoke-ActionTool $tool @{ Path = $t; IncludeWord = $true } | Out-Host }
        }
        'Quality' {
            if ($targets.Count -ne 1) { throw "案件のフォルダ（品質評価の設定.csv を置いたフォルダ）か、設定ファイルを 1 つ選んでください（$($targets.Count) 件選ばれています）" }
            Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
            $settings = Read-QualityReportConfig $targets[0]
            $reportArgs = @{ Config = $targets[0] }
            $dir = $settings.OutDir
            if ($OutDir) { $reportArgs['OutDir'] = $OutDir; $dir = $OutDir }
            $title = '品質評価'
            if ($settings.Contains('Title')) { $title = $settings.Title }
            $null = Invoke-ActionTool $tool $reportArgs
            $out = Join-Path $dir ('{0}_{1}.xlsx' -f $title, (Get-Date).ToString('yyyyMMdd', [System.Globalization.CultureInfo]::InvariantCulture))
        }
        'Weekly' {
            if ($targets.Count -ne 1) { throw "案件のフォルダ（週次報告の設定.csv を置いたフォルダ）か、設定ファイルを 1 つ選んでください（$($targets.Count) 件選ばれています）" }
            Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
            $settings = Read-WeeklyReportConfig $targets[0]
            $reportArgs = @{ Config = $targets[0] }
            $dir = $settings.OutDir
            if ($OutDir) { $reportArgs['OutDir'] = $OutDir; $dir = $OutDir }
            $title = '週次報告'
            if ($settings.Contains('Title')) { $title = $settings.Title }
            # 報告の日: 設定の基準日（金曜日のような曜日なら、今日か、その前のいちばん近いその曜日）。無ければ今日
            $asOf = Get-Date
            if ($settings.Contains('AsOf')) { $asOf = $settings.AsOf }
            $null = Invoke-ActionTool $tool $reportArgs
            $name = '{0}_{1}' -f $title, $asOf.ToString('yyyyMMdd', [System.Globalization.CultureInfo]::InvariantCulture)
            $out = Join-Path $dir ($name + '.xlsx')
            # 報告の文章は、メールやチャットにそのまま貼れるようにクリップボードに写す
            $textFile = Join-Path $dir ($name + '.txt')
            if (-not $NoOpen -and (Test-Path -LiteralPath $textFile)) {
                try {
                    Set-Clipboard -Value ([System.IO.File]::ReadAllText($textFile))
                    Write-Host ''
                    Write-Host '報告の文章をクリップボードに写しました（メールやチャットに貼り付けられます）'
                }
                catch { Write-Host ('報告の文章をクリップボードに写せませんでした: ' + $_.Exception.Message) }
            }
        }
        'Analysis' {
            if ($targets.Count -ne 1) { throw "品質評価のブックか、それを置いたフォルダを 1 つ選んでください（$($targets.Count) 件選ばれています）" }
            Invoke-ActionTool $tool @{ Path = $targets[0] } | Format-Table No, Judgement, Name, Cause -AutoSize -Wrap | Out-Host
            # 書き込んだブック（フォルダなら、Invoke-QualityAnalysis.ps1 と同じく、品質評価のブックのうち名前の日付が一番新しいもの）
            $out = $targets[0]
            if (Test-Path -LiteralPath $out -PathType Container) {
                Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
                $out = Find-QualityBook $targets[0]
            }
        }
        { $_ -in 'Merge', 'JoinTable' } {
            # 「送る」は、右クリックしたファイルを先頭にして渡すため、名前の順に並べ直す
            $null = Invoke-ActionTool $tool @{ Path = @($toolPaths | Sort-Object); OutXlsx = $out }
        }
        'Terms' {
            $null = Invoke-ActionTool $tool @{ Path = $toolPaths; IncludeWord = $true; OutXlsx = $out }
        }
        default {
            $null = Invoke-ActionTool $tool @{ Path = $toolPaths; OutXlsx = $out }
        }
    }

    if ($out) {
        if (-not (Test-Path -LiteralPath $out)) { throw "結果のファイルを保存できませんでした: $out" }
        # 結果だけを見ても気づけるように書き足す。差分は、画面（HTML）と一覧（Excel）の両方
        $noted = $false
        if (-not $def.Document) { foreach ($f in @($out, [System.IO.Path]::ChangeExtension($out, '.xlsx') | Select-Object -Unique)) { if (Add-ResultNotice $f $notices) { $noted = $true } } }
        Write-Host ''
        Write-Host "結果: $out"
        if ($notices.Count -gt 0) { Write-Host ('確かめてほしいことが {0} 件あります（上の黄色の行{1}）' -f $notices.Count, $(if ($noted) { '。結果のファイルにも書き足しました' })) -ForegroundColor Yellow }
        if (-not $NoOpen) { Invoke-Item -LiteralPath $out }
    }
    elseif ($notices.Count -gt 0) { Write-Host ''; Write-Host ('確かめてほしいことが {0} 件あります（上の黄色の行）' -f $notices.Count) -ForegroundColor Yellow }
}
catch {
    $failure = $_
    Write-Host ''
    Write-Host ('エラー: ' + $_.Exception.Message) -ForegroundColor Red
}
finally {
    # Install-ExcelTools.ps1 で入れたツールなら、配布元が更新されていないかを確かめる（12 時間に 1 回まで。次の実行から新しい版になる）。
    # 画面（Gui）は、開いた画面が読んでいるファイルを書き換えないよう、画面を閉じたあとに Start-ExcelTools.ps1 が確かめる
    if ($inUse) { Exit-ToolsLock $inUse }
    $installDir = Split-Path -Parent $PSScriptRoot
    if ($Action -ne 'Gui' -and (Test-Path -LiteralPath (Join-Path $installDir 'install.json'))) {
        try {
            $u = & (Join-Path $PSScriptRoot 'Install-ExcelTools.ps1') -InstallDir $installDir -CheckOnly 6>$null 3>$null
            if ($u -and $u.Result -eq '更新') { Write-Host ''; Write-Host ('Excel ツールを新しい版に更新しました（次の実行から使います）: {0} ファイル' -f $u.Copied) }
            elseif ($u -and $u.Result -eq '使用中') { Write-Host ''; Write-Host 'Excel ツールの新しい版があります。開いているツールの画面をすべて閉じると、新しい版になります' }
            elseif ($u -and $u.Result -eq '一部を更新') {
                Write-Host ''
                Write-Host ('Excel ツールを新しい版に更新しましたが、写せなかったファイルがあります（ほかのアプリで開いていれば閉じてください。次の実行のあとに写し直します）: {0}' -f ($u.Failed -join '、')) -ForegroundColor DarkYellow
            }
        }
        catch { Write-Host ''; Write-Host ('Excel ツールの更新を確かめられませんでした: ' + $_.Exception.Message) }
    }
    if (-not $NoPause) {
        Write-Host ''
        $null = Read-Host 'Enter キーを押すと閉じます'
    }
}
if ($failure) { throw $failure }

# .SYNOPSIS
#     エクスプローラーの右クリック →「送る」から、選んだファイル・フォルダに各ツールを実行します（Excel 不要）。
#
# .DESCRIPTION
#     Install-SendTo.ps1 で「送る」メニューに登録したショートカットから呼ばれます。PowerShell に慣れていなくても、
#     ファイルやフォルダを選んで「送る」を選ぶだけでツールを使えます。
#
#       ・結果のある処理（提出前チェック・差分・検索など）は、結果を Excel のファイルに保存して開きます
#         （既定の保存先は「ドキュメント\Excel ツールの結果」）
#       ・終わったら Enter キーを押すまでウィンドウを閉じません（エラーのときも、内容を読めるように）
#       ・差分は 2 つ選びます。ファイル名の版数（_v1.1 など）、無ければ更新日時の古い方を旧にします
#       ・検索は、探す文字を入力します（正規表現ではなく、入力した文字そのものを探します）
#
#     使える処理は -Action List で確かめられます。
#
# .PARAMETER Action
#     実行する処理。Gui（ツールの画面で開く）・Check（提出前チェック）・ResetView（表示を整える）・Compare（差分）・SpVersion（SharePoint の版と比べる）・Search（検索）・
#     Terms（表記ゆれ）・Consistency（設計書の整合性チェック）・TestDraft（テスト仕様書の下書き）・Size（規模の見積もり）・Estimate（見積書の検算）・
#     Quality（品質評価。案件のフォルダの「品質評価の設定.csv」を読む）・Analysis（品質評価の定性分析の下書き）・
#     Weekly（週次報告。案件のフォルダの「週次報告の設定.csv」を読む）・Actions（議事録の宿題）・Merge（1 つにまとめる）・JoinTable（一覧を 1 つの表につなげる）・Pdf（PDF にする）。
#     List は処理の一覧を返します。
#
# .PARAMETER Path
#     対象のファイル・フォルダ（「送る」から渡されます）。
#
# .PARAMETER OutDir
#     結果のファイルを保存するフォルダ。既定は「ドキュメント\Excel ツールの結果」（品質評価・週次報告は設定ファイルの出力先）。
#
# .PARAMETER Text
#     検索（Search）で探す文字、SharePoint の版と比べる（SpVersion）ときの旧の版の番号。指定しなければ入力を求めます。
#
# .PARAMETER NoOpen
#     結果のファイルを開きません（週次報告の文章もクリップボードに写しません）。
#
# .PARAMETER NoPause
#     終わったときに Enter キーを待ちません。
#
# .EXAMPLE
#     # 「送る」と同じことを PowerShell から行う
#     .\Invoke-SendTo.ps1 -Action Check D:\提出物
#
# .EXAMPLE
#     # 使える処理の一覧
#     .\Invoke-SendTo.ps1 -Action List
#
# .NOTES
#     要件: PowerShell 5.1 以降。PDF にする（Pdf）だけは Excel（Word の文書は Word）が必要です。同じフォルダに各ツールと ExcelTools.psm1 が必要です。
