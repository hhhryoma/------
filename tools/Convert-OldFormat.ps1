[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $Path,

    [Parameter(Position = 1)]
    [string] $OutDir,

    [string] $OutXlsx,

    [switch] $NoRecurse
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking

foreach ($name in @('OutDir', 'OutXlsx')) {
    $value = Get-Variable -Name $name -ValueOnly
    if ($value) { Set-Variable -Name $name -Value $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($value) }
}

# 変える形式 → 使うソフトと、変えたあとの拡張子（マクロの無いもの・あるもの）
$formats = @{
    '.xls'  = @{ Kind = 'Excel'; Plain = '.xlsx'; Macro = '.xlsm' }
    '.xlsb' = @{ Kind = 'Excel'; Plain = '.xlsx'; Macro = '.xlsm' }
    '.doc'  = @{ Kind = 'Word'; Plain = '.docx'; Macro = '.docm' }
}
# SaveAs に渡す形式の番号（xlOpenXMLWorkbook・xlOpenXMLWorkbookMacroEnabled・wdFormatXMLDocument・wdFormatXMLDocumentMacroEnabled）
$saveFormats = @{ '.xlsx' = 51; '.xlsm' = 52; '.docx' = 12; '.docm' = 13 }
# 古い形式だが、変えないもの（PowerPoint・テンプレート・アドイン）
$otherOldFormats = @('.ppt', '.pps', '.pot', '.xlt', '.dot', '.xla')
$ignoreCase = [System.StringComparison]::OrdinalIgnoreCase
$maxExcelPath = 218

Update-TypeData -TypeName 'OldFormat.Result' -DefaultDisplayPropertySet Status, Name, NewName, Note -Force -WhatIf:$false -Confirm:$false

# ---------------------------------------------------------------- 変えるファイルを集める


function Read-OldFiles {
    #     戻り値: @{ Items = @{ File; Name（フォルダからの場所）; Folder（同じく、フォルダだけ） } の一覧; Others = 変えない古い形式の名前; Linking = リンクを確かめる新しい形式のファイル }
    param([string[]] $Paths)
    $items = New-Object System.Collections.Generic.List[object]
    $others = New-Object System.Collections.Generic.List[string]
    $linking = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($p in $Paths) {
        $found = @(Get-PathItem $p)
        if ($found.Count -eq 0) { throw "見つかりません: $p" }
        foreach ($item in $found) {
            $files = @($item)
            $root = [string][System.IO.Path]::GetDirectoryName($item.FullName)
            if ($item.PSIsContainer) {
                $root = $item.FullName
                $files = @(Get-FolderFile $root -NoRecurse:$NoRecurse | Sort-Object FullName)
            }
            foreach ($f in $files) {
                if ($f.Name.StartsWith('~$') -or -not $seen.Add($f.FullName)) { continue }
                $name = $f.FullName.Substring($root.TrimEnd('\', '/').Length).TrimStart('\', '/')
                $extension = $f.Extension.ToLowerInvariant()
                if ($formats.ContainsKey($extension)) { $items.Add([pscustomobject]@{ File = $f; Name = $name; Folder = [string][System.IO.Path]::GetDirectoryName($name) }) }
                elseif ($otherOldFormats -contains $extension) { $others.Add($name) }
                elseif (-not $item.PSIsContainer) { Write-Warning "古い形式（.xls・.xlsb・.doc）ではないので、変えません: $($f.FullName)" }
                elseif ($saveFormats.ContainsKey($extension)) { $linking.Add([pscustomobject]@{ Path = $f.FullName; Name = $name }) }
            }
        }
    }
    return [pscustomobject]@{ Items = $items; Others = $others; Linking = $linking }
}

function Get-NewBase {
    #     変えたあとのファイルの、拡張子を除いたパス。設計書.xls と 設計書.xlsb のように、変えると同じ名前になるファイルが
    #     一緒にあるときは、2 つめを「設計書 (2)」にする
    param($Item, $Claimed)
    $folder = [System.IO.Path]::GetDirectoryName($Item.File.FullName)
    if ($OutDir) { $folder = $OutDir; if ($Item.Folder) { $folder = Join-Path $OutDir $Item.Folder } }
    $plain = $formats[$Item.File.Extension].Plain
    $base = Join-Path $folder ([System.IO.Path]::GetFileNameWithoutExtension($Item.File.Name))
    $candidate = $base
    $n = 1
    while (-not $Claimed.Add($candidate + $plain)) { $n++; $candidate = '{0} ({1})' -f $base, $n }
    return $candidate
}

# ---------------------------------------------------------------- 新しい形式で保存する


$sessions = @{}        # Excel・Word → 起動したもの
$sessionErrors = @{}   # Excel・Word → 起動できなかった理由

function Get-OfficeSession {
    #     Excel・Word は、変えるファイルが初めて出てきたときに起動する。起動できなかったときは覚えておき、2 つめからは起動し直さない
    param([string] $Kind)
    if ($sessionErrors.ContainsKey($Kind)) { throw $sessionErrors[$Kind] }
    if (-not $sessions.ContainsKey($Kind)) {
        try { $sessions[$Kind] = Start-OfficeApplication $Kind }
        catch { $sessionErrors[$Kind] = $_.Exception.Message; throw }
    }
    return $sessions[$Kind]
}

function Test-HasMacro {
    #     マクロがあるか（.xlsx・.docx で保存すると消えるもの）。Excel 4.0 マクロとダイアログのシートも含む
    param([string] $Kind, $File)
    if ($File.HasVBProject) { return $true }
    if ($Kind -ne 'Excel') { return $false }
    foreach ($sheets in 'Excel4MacroSheets', 'Excel4IntlMacroSheets', 'DialogSheets') { try { if ([int]$File.$sheets.Count -gt 0) { return $true } } catch { } }
    return $false
}

function Save-NewFormat {
    #     元のファイルを読み取り専用で開き、新しい形式で別のファイルに保存する。戻り値: 保存したパス
    param($Item, [string] $NewBase)
    $format = $formats[$Item.File.Extension]
    $session = Get-OfficeSession $format.Kind
    $file = Open-OfficeFile $session $Item.File.FullName
    try {
        $extension = $(if (Test-HasMacro $format.Kind $file) { $format.Macro } else { $format.Plain })
        $target = $NewBase + $extension
        if ($format.Kind -eq 'Excel' -and $target.Length -gt $maxExcelPath) { throw ('保存先のパスが長すぎます（{0} 文字）。Excel はフルパス {1} 文字までしか保存できません。' -f $target.Length, $maxExcelPath) }
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($target))
        try {
            if ($format.Kind -eq 'Excel') { $null = $file.SaveAs($target, $saveFormats[$extension]) }
            else {
                try { $null = $file.SaveAs2($target, $saveFormats[$extension]) }
                catch {
                    # Office の相互運用アセンブリが入った環境では、参照（[ref]）で渡さないと受け取らないことがある
                    if ($_.Exception.Message -notmatch 'PSReference') { throw }
                    $null = $file.SaveAs2([ref]$target, [ref]$saveFormats[$extension])
                }
            }
        }
        catch {
            # 途中まで書いたファイルを残さない（保存する前には無かったことを確かめてある）
            $reason = $_
            Close-OfficeFile $session $file
            $file = $null
            if ([System.IO.File]::Exists($target)) { try { [System.IO.File]::Delete($target) } catch { } }
            throw $reason
        }
    }
    finally { Close-OfficeFile $session $file }
    if (-not [System.IO.File]::Exists($target)) { throw "$($format.Kind) で保存できませんでした" }
    return $target
}

function Get-FailureNote {
    param($ErrorRecord)
    $note = $ErrorRecord.Exception.GetBaseException().Message
    if ($note -match 'パスワード|password') { $note += '（パスワードの付いたファイルは変えられません。パスワードを外してから、もう一度実行してください）' }
    return $note
}

# ---------------------------------------------------------------- ファイルどうしのリンク


function Get-NewLinkTarget {
    #     リンク先（リレーションの Target）を、新しい形式のファイルに付け替えたもの。変えたファイルへのリンクでなければ空
    #     Folders: 相対パスのリンクの起点（保存したファイルのフォルダと、元のファイルのフォルダ）
    param([string] $Target, [string[]] $Folders, $Converted)
    foreach ($folder in $Folders) {
        $old = Get-LinkedFile $Target $folder
        if (-not $old -or -not $Converted.ContainsKey($old)) { continue }
        $new = $Converted[$old]
        $m = [regex]::Match($Target, '^(?<path>[^#]*?)\.[^.#\\/]+(?<rest>#.*)?$')
        if (-not $OutDir) {
            # 同じフォルダの中で、名前の終わりだけが変わる（書き方はそのまま残す）
            $added = [System.IO.Path]::GetFileNameWithoutExtension($new).Substring([System.IO.Path]::GetFileNameWithoutExtension($old).Length)
            return $m.Groups['path'].Value + $added.Replace(' ', '%20') + [System.IO.Path]::GetExtension($new) + $m.Groups['rest'].Value
        }
        # 保存先のフォルダの中の、相対パスにする
        $from = @($Folders[0].TrimEnd('\', '/') -split '[\\/]')
        $to = @($new -split '[\\/]')
        $same = 0
        while ($same -lt $from.Count -and $same -lt $to.Count - 1 -and [string]::Equals($from[$same], $to[$same], $ignoreCase)) { $same++ }
        $parts = @(for ($i = $same; $i -lt $from.Count; $i++) { '..' }) + @($to | Select-Object -Skip $same | ForEach-Object { [uri]::EscapeDataString($_) })
        return ($parts -join '/') + $m.Groups['rest'].Value
    }
    return ''
}

function Update-FileLinks {
    #     ブック・文書の中の、変えたファイルへのリンク（ハイパーリンク・ほかのブックを参照する数式）を、新しい形式のファイルに付け替える。
    #     戻り値: @{ Count = 変えたファイルへのリンクの数; Formulas = HYPERLINK の数式・フィールドに、元のファイルの名前がある（付け替えない） }
    #     -CheckOnly: 数えるだけで書き換えない
    param([string] $FilePath, [string[]] $Folders, $Converted, [switch] $CheckOnly)
    $result = [pscustomobject]@{ Count = 0; Formulas = $false }
    $changes = @{}
    $names = @($Converted.Keys | ForEach-Object { [regex]::Escape([System.Security.SecurityElement]::Escape([System.IO.Path]::GetFileName($_))) }) -join '|'
    $namePattern = New-Object regex("(?:^|[\\/\[""';]|\s)(?:$names)(?![^\s""'#&\]\)])", ([System.Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant'))
    $package = Open-ZipPackage $FilePath
    try {
        foreach ($key in @($package.Entries.Keys)) {
            $isLinks = $key.EndsWith('.rels')
            if (-not $isLinks -and ($result.Formulas -or $key -notmatch '^(?:xl/worksheets/[^/]+|word/[^/]+)\.xml$')) { continue }
            $reader = New-Object System.IO.StreamReader($package.Entries[$key].Open(), [System.Text.Encoding]::UTF8)
            try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
            if (-not $isLinks) {
                $code = ''
                if ($key.StartsWith('xl/')) { $code = @([regex]::Matches($text, '<(?:\w+:)?f\b[^>]*>([^<]*HYPERLINK[^<]*)<') | ForEach-Object { $_.Groups[1].Value }) -join "`n" }
                else { $code = @([regex]::Matches($text, '<w:instrText\b[^>]*>([^<]*)<') | ForEach-Object { $_.Groups[1].Value }) -join '' }
                if ($code -and $namePattern.IsMatch($code)) { $result.Formulas = $true }
                continue
            }
            if ($text -notmatch 'TargetMode="External"') { continue }
            $sb = New-Object System.Text.StringBuilder
            $at = 0
            foreach ($m in [regex]::Matches($text, '<(?:\w+:)?Relationship\b[^>]*>')) {
                if ($m.Value -notmatch 'TargetMode="External"') { continue }
                $t = [regex]::Match($m.Value, '\bTarget="([^"]*)"')
                if (-not $t.Success) { continue }
                $new = Get-NewLinkTarget ([System.Net.WebUtility]::HtmlDecode($t.Groups[1].Value)) $Folders $Converted
                if (-not $new) { continue }
                $result.Count++
                $start = $m.Index + $t.Groups[1].Index
                [void]$sb.Append($text, $at, $start - $at).Append([System.Security.SecurityElement]::Escape($new))
                $at = $start + $t.Groups[1].Length
            }
            if ($at -gt 0) { $changes[$key] = $sb.Append($text, $at, $text.Length - $at).ToString() }
        }
    }
    finally { $package.Zip.Dispose() }
    if ($changes.Count -gt 0 -and -not $CheckOnly) { Save-ZipPackage -FilePath $FilePath -Changes $changes }
    return $result
}

# ---------------------------------------------------------------- 本体

$source = Read-OldFiles $Path
$claimed = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$converted = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)   # 元のファイル → 新しい形式のファイル
$results = New-Object System.Collections.Generic.List[object]
$linksLeft = New-Object System.Collections.Generic.List[string]
$linkCount = 0

try {
    $index = 0
    foreach ($item in $source.Items) {
        $index++
        $r = [pscustomobject]@{ Status = ''; Name = $item.Name; NewName = ''; Note = ''; Source = $item.File.FullName; Destination = ''; Folder = $item.Folder }
        $r.PSObject.TypeNames.Insert(0, 'OldFormat.Result')
        $results.Add($r)
        $format = $formats[$item.File.Extension]
        $newBase = Get-NewBase $item $claimed
        $existing = @(@($format.Plain, $format.Macro) | ForEach-Object { $newBase + $_ } | Where-Object { Test-Path -LiteralPath $_ })
        if ($existing.Count -gt 0) {
            $r.Status = 'もうある'
            $r.Destination = $existing[0]
            $r.NewName = [System.IO.Path]::GetFileName($existing[0])
            $converted[$r.Source] = $r.Destination
            if ($item.File.LastWriteTimeUtc -gt (Get-Item -LiteralPath $existing[0] -Force).LastWriteTimeUtc) { $r.Note = '元のファイルのほうが新しい' }
            continue
        }
        if ($WhatIfPreference) { $r.Status = '変える'; $r.Destination = $newBase + $format.Plain; $r.NewName = [System.IO.Path]::GetFileName($r.Destination); continue }
        if (-not $PSCmdlet.ShouldProcess($r.Source, "新しい形式（$($format.Plain)）で保存する")) { $r.Status = '取りやめた'; continue }
        Write-Progress -Activity '新しい形式で保存しています' -Status ('{0}/{1}  {2}' -f $index, $source.Items.Count, $r.Name) -PercentComplete ([int](100 * ($index - 1) / $source.Items.Count))
        try {
            $r.Destination = Save-NewFormat $item $newBase
            $r.NewName = [System.IO.Path]::GetFileName($r.Destination)
            $r.Status = '変えた'
            if ($r.Destination.EndsWith($format.Macro, $ignoreCase)) { $r.Note = "マクロがあるので、$($format.Macro) にした" }
            $converted[$r.Source] = $r.Destination
        }
        catch { $r.Status = '変えられない'; $r.Note = Get-FailureNote $_ }
    }
}
finally {
    if ($source.Items.Count -gt 0) { Write-Progress -Activity '新しい形式で保存しています' -Completed }
    foreach ($s in @($sessions.Values)) { Stop-OfficeApplication $s }
}

# 変えたファイルどうしのリンクは、新しい形式のファイルを開くように付け替える（元のままだと、直していない古いファイルが開く）
$done = @($results | Where-Object { $_.Status -eq '変えた' })
foreach ($r in $done) {
    try {
        $links = Update-FileLinks $r.Destination @([System.IO.Path]::GetDirectoryName($r.Destination), [System.IO.Path]::GetDirectoryName($r.Source)) $converted
        $linkCount += $links.Count
        if ($links.Count -gt 0) { $r.Note = (@($r.Note, "リンク $($links.Count) 件を、新しい形式のファイルに付け替えた") | Where-Object { $_ }) -join '。' }
        if ($links.Formulas) { $linksLeft.Add($r.NewName) }
    }
    catch { $r.Note = (@($r.Note, "リンクを確かめられない（$($_.Exception.GetBaseException().Message)）") | Where-Object { $_ }) -join '。'; $linksLeft.Add($r.NewName) }
}
# 変えていないファイルのリンクは書き換えず、元のファイルを開くままになることを知らせる
if ($done.Count -gt 0 -and -not $OutDir) {
    foreach ($f in $source.Linking) {
        try { $links = Update-FileLinks $f.Path @([System.IO.Path]::GetDirectoryName($f.Path)) $converted -CheckOnly } catch { continue }
        if ($links.Count -gt 0 -or $links.Formulas) { $linksLeft.Add($f.Name) }
    }
}

$results

# ---------------------------------------------------------------- 結果

if ($OutXlsx) {
    $rows = @($results | ForEach-Object {
            $row = @{ Values = @($_.Status, $_.Name, $_.NewName, $(if ($_.Destination) { [System.IO.Path]::GetDirectoryName($_.Destination) }), $_.Note) }
            if ($_.Destination -and (Test-Path -LiteralPath $_.Destination)) { $row.Link = @{ Column = 2; Path = $_.Destination } }
            $row
        })
    try {
        Export-Workbook -FilePath $OutXlsx -Sheets @(@{ Name = '結果'; Rows = $rows; Columns = @(
                    @{ Header = '結果'; Width = 14 }, @{ Header = '元のファイル'; Width = 46 }, @{ Header = '新しい形式のファイル'; Width = 40 }, @{ Header = '保存したフォルダ'; Width = 50 }, @{ Header = '備考'; Width = 60 }) })
    }
    catch {
        Write-Warning ("結果を保存できませんでした（同名のファイルを Excel で開いていませんか）: {0} : {1}" -f $OutXlsx, $_.Exception.Message)
        $OutXlsx = $null
    }
}

Write-Host ''
if ($results.Count -eq 0) { Write-Host '古い形式（.xls・.xlsb・.doc）のファイルはありませんでした' }
else { Write-Host ('結果: ' + (@($results | Group-Object Status | ForEach-Object { '{0} {1}' -f $_.Name, $_.Count }) -join '・')) }
if ($linkCount -gt 0) { Write-Host ('変えたファイルどうしのリンク {0} 件は、新しい形式のファイルを開くように付け替えました' -f $linkCount) }

$failed = @($results | Where-Object { $_.Status -eq '変えられない' })
foreach ($g in @($failed | Group-Object Note)) { Write-Warning ('変えられなかったファイルが {0} 件あります: {1}。{2}' -f $g.Count, (Join-FileName @($g.Group | ForEach-Object { $_.Name })), $g.Name) }
$stale = @($results | Where-Object { $_.Status -eq 'もうある' -and $_.Note } | ForEach-Object { $_.Name })
if ($stale.Count -gt 0) { Write-Warning ('同じ名前の新しい形式のファイルが先にあるので変えていませんが、元のファイルのほうが新しいものが {0} 件あります: {1}。作り直すときは、先にある .xlsx・.docx の名前を変えてから、もう一度実行してください' -f $stale.Count, (Join-FileName $stale)) }
if ($linksLeft.Count -gt 0) { Write-Warning ('元の古いファイルを開くリンクが残っているかもしれないファイルが {0} 件あります: {1}。リンクを開いて確かめ、新しいファイルに直してください' -f $linksLeft.Count, (Join-FileName $linksLeft)) }
if ($source.Others.Count -gt 0) { Write-Warning ('古い形式でも、PowerPoint・テンプレート・アドインは変えていません（{0} 件: {1}）' -f $source.Others.Count, (Join-FileName $source.Others)) }

if ($WhatIfPreference -and $results.Count -gt 0) { Write-Host '試しに実行したので、保存していません（マクロのあるファイルは、.xlsm・.docm になります）' }
elseif ($done.Count -gt 0) {
    if ($OutDir) { Write-Host "保存先: $OutDir" }
    else { Write-Host '元のファイルも残しています。両方あると、検索などで同じ内容が 2 回出ます。新しいファイルを開いて確かめたら、元のファイルは別のフォルダに移してください' }
}
if ($OutXlsx) { Write-Host "結果を保存しました: $OutXlsx" }
if ($failed.Count -gt 0) { exit 1 }

# .SYNOPSIS
#     古い形式の Excel（.xls・.xlsb）と Word（.doc）を、まとめて新しい形式（.xlsx・.docx）で保存し直します。元のファイルは残します。
#
# .DESCRIPTION
#     置換・提出前チェックなどのツールは、古い形式のファイルを扱えません。フォルダを指定すると、中の古い形式のファイルを Excel と Word で開き、
#     同じ名前の新しい形式のファイルを、同じフォルダ（-OutDir を指定したときは、そのフォルダ）に作ります。
#
#     - 元のファイルは、読み取り専用で開き、書き換えも削除もしません
#     - マクロのあるファイルは、マクロが消えないように .xlsm・.docm にします。マクロは実行しません
#     - 同じ名前の新しい形式のファイルが先にあれば、上書きせずに残します（もう一度実行すると、残りのファイルだけを変えます）
#     - 設計書.xls と 設計書.xlsb のように、変えると同じ名前になるファイルが一緒にあるときは、2 つめを「設計書 (2).xlsx」にします
#     - 変えたファイルどうしのリンク（ハイパーリンク・ほかのブックを参照する数式）は、新しい形式のファイルを開くように付け替えます。
#       HYPERLINK の数式と、変えていないファイルからのリンクは付け替えずに、ファイルの名前を知らせます
#     - パスワードの付いたファイルは、入力待ちで止まらず、「変えられない」とします
#     - 使う人が開いている Excel・Word とは別に起動します。実行中にその Excel・Word で開かれたファイルがあれば、閉じずに表示します
#
#     PowerPoint（.ppt）・テンプレート（.xlt・.dot）・アドイン（.xla）は変えません。
#
# .PARAMETER Path
#     古い形式のファイルのあるフォルダ、またはファイル（複数可・ワイルドカード可）。フォルダは、サブフォルダも探します。
#
# .PARAMETER OutDir
#     新しい形式のファイルの保存先のフォルダ。元のフォルダの分け方のまま保存します。省略すると、元のファイルと同じフォルダに保存します。
#
# .PARAMETER OutXlsx
#     結果の一覧を xlsx に保存します（新しい形式のファイルへのリンク付き）。
#
# .PARAMETER NoRecurse
#     サブフォルダを探しません。
#
# .EXAMPLE
#     .\Convert-OldFormat.ps1 D:\設計書
#     フォルダの中の .xls・.xlsb・.doc を、同じフォルダに .xlsx・.docx で保存します。
#
# .EXAMPLE
#     .\Convert-OldFormat.ps1 D:\設計書 -WhatIf
#     保存せずに、どのファイルを変えるかだけを確かめます（Excel・Word は起動しません）。
#
# .EXAMPLE
#     .\Convert-OldFormat.ps1 D:\設計書 D:\設計書_新形式 -OutXlsx D:\変換の結果.xlsx
#     フォルダの分け方のまま別のフォルダに保存し、結果の一覧も保存します。
#
# .OUTPUTS
#     ファイルごとに 1 件。Status（変えた・もうある・変えられない・変える・取りやめた）・Name・NewName・Note・Source・Destination・Folder。
#     変えられないファイルがあれば、終了コードは 1
#
# .NOTES
#     要件: PowerShell 5.1 以降。同じフォルダに ExcelTools.psm1 が必要です。
#           .xls・.xlsb を変えるにはデスクトップ版の Excel、.doc を変えるにはデスクトップ版の Word が必要です。
