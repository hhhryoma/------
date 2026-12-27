[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string] $Path,

    [Parameter(Position = 1)]
    [string[]] $File,

    [switch] $IncludeChanged,

    [string] $BackupDir,

    [switch] $Force
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking

$markerName = '書き換える前のファイル.txt'
$recordName = '元の場所.csv'
$toolName = 'Restore-ExcelBackup.ps1'

$Path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
if ($BackupDir) { $BackupDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($BackupDir) }
if (-not (Test-Path -LiteralPath $Path -PathType Container)) { throw "フォルダが見つかりません: $Path" }
$Path = $Path.TrimEnd('\', '/')
if ($BackupDir -and [string]::Equals($BackupDir.TrimEnd('\', '/'), $Path, [System.StringComparison]::OrdinalIgnoreCase)) { throw "-BackupDir には、戻すファイルのあるフォルダとは別のフォルダを指定してください: $BackupDir" }

Update-TypeData -TypeName 'RestoredFile.Result' -DefaultDisplayPropertySet File, Status, Detail -Force -WhatIf:$false

# ---------------------------------------------------------------- 残したファイルの記録を読む


$recordPath = Join-Path $Path $recordName
if (-not (Test-Path -LiteralPath $recordPath)) {
    if (Test-Path -LiteralPath (Join-Path $Path $markerName)) {
        throw "このフォルダには、元の場所の記録（$recordName）がありません。記録を付けるようになる前のツールが残したものです。ファイルを、元の場所に手でコピーしてください: $Path"
    }
    # 「Excel ツールの結果」など、残したフォルダの親を選んだとき
    $inside = @(Get-ChildItem -LiteralPath $Path -Directory | Where-Object { Test-Path -LiteralPath (Join-Path $_.FullName $recordName) } | Sort-Object LastWriteTime -Descending)
    if ($inside.Count -gt 0) {
        throw ('書き換える前のファイルを残したフォルダを選んでください。このフォルダの中には {0} 個あります（いちばん新しいもの: {1}）' -f $inside.Count, $inside[0].FullName)
    }
    throw "書き換える前のファイルを残したフォルダではありません: $Path"
}

$prefix = $Path + [System.IO.Path]::DirectorySeparatorChar
$targets = New-Object System.Collections.Generic.List[object]   # @{ FilePath（元の場所）; Current（ツールが名前を変えた後の場所）; Records（残した順） }
$byPlace = @{}   # いまの場所（大文字にそろえたもの）→ targets の 1 つ。名前を変えたあとにもう一度書き換えたファイルを、同じファイルとしてまとめる
$known = @{}
$when = New-Object System.Collections.Generic.List[string]
$by = New-Object System.Collections.Generic.List[string]
foreach ($row in (Read-CsvFile $recordPath @('残したファイル', '元の場所', '書き換えた後の中身') '元の場所の記録')) {
    $relative = [string]$row.'残したファイル'
    $original = [string]$row.'元の場所'
    if (-not $relative -or -not $original) { continue }
    $kept = [System.IO.Path]::GetFullPath((Join-Path $Path $relative))
    if (-not $kept.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) { Write-Warning "このフォルダの中のファイルではないため、読みません: $relative"; continue }
    $known[$kept.ToUpperInvariant()] = $true
    $target = $byPlace[$original.ToUpperInvariant()]
    if ($null -eq $target) {
        $target = [pscustomobject]@{ FilePath = $original; Current = $original; Records = (New-Object System.Collections.Generic.List[object]) }
        $targets.Add($target)
        $byPlace[$original.ToUpperInvariant()] = $target
    }
    $target.Records.Add([pscustomobject]@{ Relative = $relative; Kept = $kept; After = [string]$row.'書き換えた後の中身' })
    $renamed = [string]$row.'変えた後の名前'
    if ($renamed -and $renamed -notmatch '[\\/]') {
        $byPlace.Remove($original.ToUpperInvariant())
        $target.Current = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($original), $renamed)
        $byPlace[$target.Current.ToUpperInvariant()] = $target
    }
    $t = [string]$row.'残した日時'
    if ($t.Length -ge 16) { $when.Add($t.Substring(0, 16)) }
    $tool = [string]$row.'ツール'
    if ($tool -and -not $by.Contains($tool)) { $by.Add($tool) }
}
if ($targets.Count -eq 0) { throw "元の場所の記録に、ファイルがありません: $recordPath" }

$unrecorded = @(Get-ChildItem -LiteralPath $Path -File -Recurse | Where-Object { @($markerName, $recordName) -notcontains $_.Name -and -not $known.ContainsKey($_.FullName.ToUpperInvariant()) -and -not $_.Name.StartsWith('~$') })
if ($unrecorded.Count -gt 0) {
    Write-Warning ('元の場所の記録が無いファイルが {0} 件あります。戻すときは、手でコピーしてください: {1}' -f $unrecorded.Count, (@($unrecorded | Select-Object -First 3 | ForEach-Object { $_.FullName.Substring($prefix.Length) }) -join '、'))
}

# ---------------------------------------------------------------- 戻せるかを確かめる


function Test-RequestedFile {
    #     -File で選んだファイルか（名前・残したフォルダの中の相対パス・元の場所のどれかと比べる。ワイルドカード可。名前を変えたファイルは、変えた後の名前でもよい）
    param([string] $Relative, [string] $FilePath, [string] $Current)
    if (-not $File) { return $true }
    $names = @([System.IO.Path]::GetFileName($FilePath), $Relative, $FilePath, [System.IO.Path]::GetFileName($Current), $Current)
    foreach ($pattern in $File) {
        $p = ([string]$pattern).Trim()
        if (-not $p) { continue }
        if ($names -contains $p) { return $true }
        # [ ] を含む名前がワイルドカードとして正しくない形でも、止まらないようにする
        try { if (@($names | Where-Object { $_ -like $p }).Count -gt 0) { return $true } } catch { Write-Verbose $_.Exception.Message }
    }
    return $false
}

function Get-FileStampText {
    param([string] $FilePath)
    $info = New-Object System.IO.FileInfo($FilePath)
    return '{0}|{1}' -f $info.LastWriteTimeUtc.Ticks, $info.Length
}

function Get-RestoreState {
    #     元の場所のファイルが、ツールの書き換えたままか。戻り値: 'ツールのまま'・'書き換える前'（もう元の中身）・'あとから変更'・'不明'（書き換えが途中で終わった）
    #     同じフォルダに 2 回以上残したファイルは、間に人が直していないことも確かめる
    #     （前の回の「書き換えた後」と、次の回に残した中身が同じ）
    param([string] $FilePath, $Records)
    $first = $Records[0]
    if ((Get-FileFingerprint $FilePath -Exact) -eq (Get-FileFingerprint $first.Kept -Exact)) { return '書き換える前' }
    $now = Get-FileFingerprint $FilePath
    $before = Get-FileFingerprint $first.Kept
    # プロパティだけを書き換えたファイルは、前と後で中身（Get-FileFingerprint）が同じになるので、ここでは決めない
    if ($now -eq $before -and $before -ne $first.After) { return '書き換える前' }
    for ($i = 0; $i -lt $Records.Count; $i++) {
        $after = $Records[$i].After
        if (-not $after) { return '不明' }
        if ($now -eq $after) { return 'ツールのまま' }
        if ($i + 1 -lt $Records.Count) {
            $next = $Records[$i + 1].Kept
            if (-not (Test-Path -LiteralPath $next) -or (Get-FileFingerprint $next) -ne $after) { break }
        }
    }
    return 'あとから変更'
}

function Restore-FileContent {
    #     残したファイルの中身を、元の場所のファイルに書き込む（アクセス権などを保つため、ファイルを置き換えずに中身だけを書く）。更新日時も戻す
    param([string] $Kept, [string] $FilePath)
    $written = $false
    try {
        $in = [System.IO.File]::OpenRead($Kept)
        try {
            $out = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
            try { $out.SetLength(0); $in.CopyTo($out); $written = $true } finally { $out.Dispose() }
        }
        finally { $in.Dispose() }
    }
    catch {
        $reason = $_.Exception.Message
        # 途中で失敗したときに、壊れた状態を残さない
        if (-not $written) { try { [System.IO.File]::Copy($Kept, $FilePath, $true); $written = $true } catch { } }
        if (-not $written) { throw ('書き込めませんでした: {0}' -f $reason) }
    }
    if ((Get-FileFingerprint $Kept -Exact) -ne (Get-FileFingerprint $FilePath -Exact)) { throw '書き込んだ中身が、残したファイルと違います' }
    try { [System.IO.File]::SetLastWriteTimeUtc($FilePath, [System.IO.File]::GetLastWriteTimeUtc($Kept)) } catch { Write-Verbose $_.Exception.Message }
}

$results = New-Object System.Collections.Generic.List[object]
$todo = New-Object System.Collections.Generic.List[object]
$n = 0
$skipped = 0
foreach ($t in $targets) {
    $n++
    $first = $t.Records[0]
    if (-not (Test-RequestedFile $first.Relative $t.FilePath $t.Current)) { $skipped++; continue }
    Write-Progress -Activity '元に戻せるかを確かめています' -Status ('{0} / {1}: {2}' -f $n, $targets.Count, $first.Relative) -PercentComplete ([int](100 * $n / $targets.Count))
    $status = '戻す予定'
    $detail = ''
    $stamp = ''
    $oldName = [System.IO.Path]::GetFileName($t.FilePath)
    # ツールが名前を変えたファイルは、変えた後の場所にある（人が元の名前に戻していれば、元の場所にある）
    $place = $t.Current
    if (-not (Test-Path -LiteralPath $place -PathType Leaf) -and (Test-Path -LiteralPath $t.FilePath -PathType Leaf)) { $place = $t.FilePath }
    $rename = $place -cne $t.FilePath
    $content = $true   # 中身も戻すか（名前だけを変えたファイルは、名前だけを戻す）
    try {
        if (-not (Test-Path -LiteralPath $first.Kept -PathType Leaf)) { $status = '戻せない'; $detail = '残したファイルが、このフォルダにありません' }
        elseif (-not (Test-Path -LiteralPath $place -PathType Leaf)) { $status = '戻せない'; $detail = '元の場所にファイルがありません（名前を変えた・動かした・消した、または共有フォルダにつながっていないため）' }
        elseif ($rename -and -not [string]::Equals($place, $t.FilePath, [System.StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $t.FilePath)) { $status = '戻せない'; $detail = '元の名前のファイルがもうあるため、「{0}」を元の名前に戻せません' -f [System.IO.Path]::GetFileName($place) }
        else {
            $stamp = Get-FileStampText $place
            $state = Get-RestoreState $place $t.Records
            if ($state -eq '書き換える前' -and -not $rename) { $status = '変更なし'; $detail = 'もう書き換える前の中身です' }
            elseif ((Get-Item -LiteralPath $place -Force).IsReadOnly) { $status = '戻せない'; $detail = '読み取り専用のファイルです' }
            elseif ($state -eq '書き換える前') { $content = $false }
            elseif ($state -ne 'ツールのまま') {
                $changed = (Get-Item -LiteralPath $place -Force).LastWriteTime.ToString('yyyy/MM/dd HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
                $why = '書き換えたあとに直されています（更新: {0}）' -f $changed
                if ($state -eq '不明') { $why = '書き換えが途中で終わっていて、そのあとに直されたかどうかが分かりません（更新: {0}）' -f $changed }
                $detail = $why
                if (-not $IncludeChanged) { $status = 'あとから変更' }
            }
            elseif ($t.Records.Count -gt 1) { $detail = '{0} 回書き換えたうちの、最初の前の中身に戻します' -f $t.Records.Count }
        }
    }
    catch { $status = '失敗'; $detail = $_.Exception.Message }
    if ($status -eq '戻す予定' -and $rename) {
        $note = '名前{0}「{1}」から「{2}」に戻します' -f $(if ($content) { 'も' } else { 'だけを' }), [System.IO.Path]::GetFileName($place), $oldName
        $detail = $(if ($detail) { $detail + '。' + $note } else { $note })
    }
    $r = [pscustomobject]@{ PSTypeName = 'RestoredFile.Result'; File = $first.Relative; Status = $status; Detail = $detail; Path = $(if ($status -eq '戻せない') { $t.FilePath } else { $place }); Kept = $first.Kept }
    $results.Add($r)
    if ($status -eq '戻す予定') { $todo.Add([pscustomobject]@{ Result = $r; Stamp = $stamp; Original = $t.FilePath; Rename = $rename; Content = $content }) }
}
Write-Progress -Activity '元に戻せるかを確かめています' -Completed
if ($results.Count -eq 0) { throw ('-File に合うファイルがありません: {0}' -f ($File -join '、')) }

$span = ''
if ($when.Count -gt 0) {
    $sorted = @($when | Sort-Object)
    $span = $sorted[0]
    if ($sorted[-1] -ne $sorted[0]) { $span += ' 〜 ' + $sorted[-1] }
}
Write-Host ('{0} に {1} が書き換えた {2} ファイル（{3}）' -f $span, ($by -join '・'), $targets.Count, $Path)

# ---------------------------------------------------------------- 戻す


$go = $true
if ($todo.Count -gt 0 -and -not $WhatIfPreference -and -not $Force) {
    foreach ($x in @($todo | Select-Object -First 20)) {
        $note = ''
        if ($x.Result.Detail) { $note = '　※' + $x.Result.Detail }
        Write-Host ('  {0}{1}' -f $x.Result.Path, $note)
    }
    if ($todo.Count -gt 20) { Write-Host ('  …ほか {0} ファイル' -f ($todo.Count - 20)) }
    $go = $PSCmdlet.ShouldContinue(('{0} ファイルを、書き換える前の中身に戻します。よろしいですか？' -f $todo.Count), '元に戻す確認')
}

$n = 0
$namesBack = 0   # 名前も元に戻したファイルの数
foreach ($x in $todo) {
    $n++
    $r = $x.Result
    if (-not $go) { $r.Status = '中止'; continue }
    if (-not $PSCmdlet.ShouldProcess($r.Path, '書き換える前の中身に戻す')) { continue }
    Write-Progress -Activity '元に戻しています' -Status ('{0} / {1}: {2}' -f $n, $todo.Count, $r.File) -PercentComplete ([int](100 * $n / $todo.Count))
    try {
        if (Test-FileLocked $r.Path) { throw 'ファイルを開いているため戻せません（Excel や Word で閉じてから実行してください）' }
        if ((Get-FileStampText $r.Path) -ne $x.Stamp) { throw '確かめたあとにファイルが更新されたため、戻していません。もう一度実行してください' }
        if ($BackupDir) {
            $relative = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($r.File), [System.IO.Path]::GetFileName($r.Path))
            $null = Save-BackupFile ([pscustomobject]@{ Info = (Get-Item -LiteralPath $r.Path -Force); Root = $Path; Relative = $relative }) $BackupDir @{} $toolName
        }
        if ($x.Content) { Restore-FileContent $r.Kept $r.Path }
        if ($x.Rename) {
            try { [System.IO.File]::Move($r.Path, $x.Original) }
            catch {
                if ($BackupDir) { Complete-BackupRecord $BackupDir $r.Path }
                throw ('{0}元の名前に戻せませんでした: {1}' -f $(if ($x.Content) { '中身は戻しましたが、' }), $_.Exception.GetBaseException().Message)
            }
            $r.Path = $x.Original
            $namesBack++
        }
        if ($BackupDir) { Complete-BackupRecord $BackupDir $r.Path -Renamed:$x.Rename }
        $r.Status = '戻した'
    }
    catch {
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        $r.Status = '失敗'
        $r.Detail = $ex.Message
        Write-Warning ('{0}: {1}' -f $r.File, $ex.Message)
    }
}
Write-Progress -Activity '元に戻しています' -Completed

$results
Write-Host ''
Write-Host ('{0} ファイル: {1}' -f $results.Count, (@($results | Group-InOrder Status | ForEach-Object { '{0} {1}' -f $_.Name, $_.Count }) -join ' / '))
if ($skipped -gt 0) { Write-Host ('-File に合わない {0} ファイルは、見ていません' -f $skipped) }
if (@($results | Where-Object Status -eq 'あとから変更').Count -gt 0) { Write-Host '「あとから変更」のファイルは、直した内容が消えないように、戻していません。あとで別の置換などもしたときは、新しいほうのフォルダから順に戻してください。直した内容が消えてもよいときは、「あとから直したファイルも戻す」（-IncludeChanged）で戻せます' -ForegroundColor Yellow }
if ($namesBack -gt 0 -and ($skipped -gt 0 -or @($results | Where-Object { @('戻した', '変更なし') -notcontains $_.Status }).Count -gt 0)) { Write-Warning ('{0} ファイルの名前を元に戻しました。戻していないファイルから、このファイルへのリンクは切れることがあります。全部のファイルを一緒に戻すと、リンクも元に戻ります' -f $namesBack) }
$left = @($results | Where-Object { $_.Status -eq '戻せない' -and (Test-Path -LiteralPath $_.Kept -PathType Leaf) })
if ($left.Count -gt 0) { Write-Host ('「戻せない」のファイルも、書き換える前の中身は残っています。要るものは、次のファイルを手でコピーしてください: {0}' -f (Join-FileName @($left | ForEach-Object { $_.Kept }))) -ForegroundColor Yellow }
if ($BackupDir -and @($results | Where-Object Status -eq '戻した').Count -gt 0) { Write-Host "戻す前のファイル: $BackupDir" }

# .SYNOPSIS
#     ツールが書き換えたファイルを、書き換える前の中身に戻します（Excel 不要）。
#
# .DESCRIPTION
#     Replace-Excel.ps1・Test-ExcelDeliverable.ps1 -Fix・Reset-ExcelView.ps1・New-DesignDocument.ps1 が -BackupDir に残した
#     「書き換える前のファイル」を、記録（元の場所.csv）を見て、それぞれの元の場所に戻します。
#
#     Replace-Excel.ps1 -IncludeFileName で名前も変えたファイルは、名前も元に戻します。
#
#     書き換えたあとに人が直したファイルは、直した内容が消えないように、戻さずに知らせます。
#     元の場所に無いファイル（人が名前を変えた・動かした・消した）と、読み取り専用のファイルも戻しません。
#
#     同じフォルダに 2 回以上残したファイルは、最初に残したときの中身に戻します。
#
# .PARAMETER Path
#     書き換える前のファイルを残したフォルダ。画面から書き換えたときは「ドキュメント\Excel ツールの結果」の「書き換える前_日時」です。
#
# .PARAMETER File
#     戻すファイル。ファイル名・残したフォルダの中のパス・元の場所のフルパスで選びます。ワイルドカード（*）を使えます。省略すると全部を戻します。
#
# .PARAMETER IncludeChanged
#     書き換えたあとに直したファイルも戻します。あとから直した内容は消えるので、-BackupDir も付けてください。
#
# .PARAMETER BackupDir
#     戻す前のファイル（ツールが書き換えたもの）を残すフォルダ。このフォルダを -Path に指定して実行すると、戻したのを取り消せます。
#
# .PARAMETER Force
#     確認せずに戻します。
#
# .EXAMPLE
#     .\Restore-ExcelBackup.ps1 "D:\置換前" -WhatIf
#     戻さずに、どのファイルが戻るかを確かめます。
#
# .EXAMPLE
#     .\Restore-ExcelBackup.ps1 "D:\置換前" -BackupDir D:\戻す前
#     D:\置換前 に残したファイルを、全部元の場所に戻します。戻す前のファイルを D:\戻す前 に残します。
#
# .EXAMPLE
#     .\Restore-ExcelBackup.ps1 "D:\置換前" 画面設計書_SCR001.xlsx, *テーブル*
#     一部のファイルだけを戻します。
#
# .OUTPUTS
#     ファイルごとに 1 件。File（残したフォルダの中のパス）・Status（戻した・戻す予定・変更なし・あとから変更・戻せない・失敗・中止）・Detail・Path（元の場所）・Kept（残したファイル）
#
# .NOTES
#     要件: PowerShell 5.1 以降。同じフォルダに ExcelTools.psm1 が必要です。
