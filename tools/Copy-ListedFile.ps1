[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string] $ListPath,

    [Parameter(Mandatory = $true, Position = 1)]
    [string[]] $Path,

    [Parameter(Mandatory = $true, Position = 2)]
    [string] $OutDir,

    [string] $Column,

    [switch] $KeepFolder,

    [switch] $Overwrite,

    [string] $OutXlsx,

    [switch] $NoRecurse,

    [switch] $NoExcel
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -Force -DisableNameChecking
$searchScript = Join-Path $PSScriptRoot 'Search-Excel.ps1'

foreach ($name in @('OutDir', 'OutXlsx')) {
    $v = Get-Variable -Name $name -ValueOnly
    if ($v) { Set-Variable -Name $name -Value $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($v) -WhatIf:$false }
}
if ($OutXlsx -and [System.IO.Path]::GetExtension($OutXlsx) -ne '.xlsx') { throw "-OutXlsx の拡張子は .xlsx にしてください: $OutXlsx" }
if (Test-Path -LiteralPath $OutDir -PathType Leaf) { throw "保存先にはフォルダを指定してください（同じ名前のファイルがあります）: $OutDir" }

Update-TypeData -TypeName 'ListedFile.Result' -DefaultDisplayPropertySet Name, Status, Folder, Destination, Note -Force -WhatIf:$false

$nfkc = [System.Text.NormalizationForm]::FormKC
$invariant = [System.Globalization.CultureInfo]::InvariantCulture
$ignoreCase = [System.StringComparison]::OrdinalIgnoreCase

# ファイル名の列の見出し。前にあるものを先に使う（「文書名」などは、拡張子の無い名前として探す）
$nameLabels = @('ファイル名', 'ファイル名称', 'ファイル', 'FileName', 'File', '名前', 'Name', '成果物ファイル名', '成果物名', '成果物', '文書名', 'ドキュメント名', '資料名', '設計書名', '設計書', '名称', 'タイトル')
# フォルダの列の見出し（同じ名前のファイルが複数あるときに、どれかを決めるために使う）
$folderLabels = @('パス', 'ファイルパス', 'フォルダ', 'フォルダー', 'フォルダ名', 'フォルダー名', 'フォルダパス', '格納先', '格納場所', '格納フォルダ', '保存場所', '場所', 'ディレクトリ', 'Path', 'Folder', 'URL', 'リンク')
# コピーの対象にしないファイル
$skipPattern = '^~\$|^(Thumbs\.db|desktop\.ini|\.DS_Store)$'
# OneDrive の雲のマークのファイル（まだパソコンに無いもの）の属性: Offline・RecallOnOpen・RecallOnDataAccess
$cloudAttributes = 0x1000 -bor 0x40000 -bor 0x400000

# ---------------------------------------------------------------- 一覧を読む


function ConvertTo-NameKey {
    #     名前を比べる形（Mac で付けた名前の濁点の持ち方をそろえる。大文字・小文字は、比べるときに区別しない）
    param([string] $Text)
    try { return $Text.Normalize([System.Text.NormalizationForm]::FormC) } catch { return $Text }
}

function Read-ListGrids {
    #     一覧のファイルを、シートごとの行にする（CSV・テキストは 1 シート）。
    #     戻り値: @{ Sheet; Rows = @(@{ No; Cells = 列番号 → 文字 }) } の一覧
    param([string] $FilePath)
    $grids = New-Object System.Collections.Generic.List[object]
    $extension = [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
    if ($extension -match '^\.xl(s|sx|sm|sb|tx|tm)$') {
        $searchArgs = @{ Pattern = '\S'; Path = @([System.Management.Automation.WildcardPattern]::Escape($FilePath)); Target = 'Value'; FillMerged = $true }
        if ($NoExcel) { $searchArgs['NoExcel'] = $true }
        $books = ConvertTo-DesignBooks @(& $searchScript @searchArgs 6>$null)
        foreach ($book in $books.Values) {
            foreach ($sheet in $book.Sheets.Keys) {
                $grid = $book.Sheets[$sheet]
                $grids.Add([pscustomobject]@{ Sheet = $sheet; Rows = @($grid.Rows | ForEach-Object { [pscustomobject]@{ No = $_; Cells = $grid.Cells[$_] } }) })
            }
        }
        return , $grids
    }
    $rows = New-Object System.Collections.Generic.List[object]
    $text = Read-TextFile $FilePath
    if ($extension -eq '.csv') {
        # 見出しの無い CSV も読めるよう、列の番号を見出しにして、1 行目から読む
        $no = 0
        foreach ($r in @($text | ConvertFrom-Csv -Header (1..60 | ForEach-Object { "$_" }))) {
            $no++
            $cells = @{}
            foreach ($p in $r.PSObject.Properties) { if ($p.Value -and $p.Value.Trim()) { $cells[[int]$p.Name] = $p.Value } }
            if ($cells.Count -gt 0) { $rows.Add([pscustomobject]@{ No = $no; Cells = $cells }) }
        }
    }
    else {
        # テキストは 1 行に 1 つ（Excel から貼り付けたものは、タブで列に分ける）
        $no = 0
        foreach ($line in ($text -split '\r\n|\r|\n')) {
            $no++
            $cells = @{}
            $col = 0
            foreach ($t in ($line -split "`t")) { $col++; if ($t.Trim()) { $cells[$col] = $t } }
            if ($cells.Count -gt 0) { $rows.Add([pscustomobject]@{ No = $no; Cells = $cells }) }
        }
    }
    $grids.Add([pscustomobject]@{ Sheet = ''; Rows = $rows.ToArray() })
    return , $grids
}

function Find-ListColumn {
    #     シートから、ファイル名の列を見出しで探す。戻り値: @{ Grid; Header（見出しの行の位置。無ければ -1）; Name; Folder（列番号。無ければ 0）; Rank; Count（見出しの行のセルの数）; Label（見出し） }。無ければ $null
    #     見出しは、はじめのほうの行から探す。表の上の「文書名 | …」のような行より、あとの「ファイル名」の行を使い、
    #     同じ見出しの行がいくつもあれば、値のセルの多い行（表の見出しの行）を使う
    #     （「種類」の列に書いた「ファイル」を見出しとまちがえないよう、「ファイル」では置き換えない）
    param($Grid, [string[]] $Labels)
    $best = $null
    $last = [Math]::Min($Grid.Rows.Count, 50)
    for ($i = 0; $i -lt $last; $i++) {
        $cells = $Grid.Rows[$i].Cells
        $byLabel = @{}
        foreach ($c in @($cells.Keys | Sort-Object)) {
            $label = (ConvertTo-Label $cells[$c]).TrimEnd('*', ':')
            if ($label -and -not $byLabel.ContainsKey($label)) { $byLabel[$label] = $c }
        }
        for ($rank = 0; $rank -lt $Labels.Count; $rank++) {
            if ($best -and ($rank -gt $best.Rank -or ($rank -eq $best.Rank -and $cells.Count -le $best.Count))) { break }
            if (-not $byLabel.ContainsKey($Labels[$rank]) -or ($best -and @('ファイル', 'File') -contains $Labels[$rank])) { continue }
            $folder = 0
            foreach ($l in $folderLabels) { if (-not $folder -and $byLabel.ContainsKey($l) -and $byLabel[$l] -ne $byLabel[$Labels[$rank]]) { $folder = $byLabel[$l] } }
            $best = [pscustomobject]@{ Grid = $Grid; Header = $i; Name = $byLabel[$Labels[$rank]]; Folder = $folder; Rank = $rank; Count = $cells.Count; Label = $cells[$byLabel[$Labels[$rank]]] }
            break
        }
    }
    return $best
}

function Find-PlainColumn {
    #     見出しの無い一覧の、ファイル名の列。値のある列が 1 つならその列、いくつもあれば、拡張子の付いた名前が並ぶ列が 1 つだけのときにその列。
    #     戻り値は Find-ListColumn と同じ。決められなければ $null
    param($Grid)
    $columns = @($Grid.Rows | ForEach-Object { $_.Cells.Keys } | Sort-Object -Unique)
    if ($columns.Count -gt 1) {
        $columns = @($columns | Where-Object { $c = $_; @($Grid.Rows | Where-Object { [string]$_.Cells[$c] -match '\.[A-Za-z][A-Za-z0-9]{1,4}"?\s*$' }).Count -gt 0 })
    }
    if ($columns.Count -ne 1) { return $null }
    return [pscustomobject]@{ Grid = $Grid; Header = -1; Name = $columns[0]; Folder = 0; Rank = 0; Count = 0; Label = '' }
}

function Split-ListPath {
    #     フォルダとファイル名の文字（D:\設計\a.xlsx・設計/a.xlsx・SharePoint の URL）を、フォルダ名とファイル名の並びにする
    param([string] $Text)
    $t = $Text.Trim().Trim('"', [char]0x201C, [char]0x201D).Trim()
    if ($t -match '^https?://') {
        # ブラウザーのアドレス（…/_layouts/15/Doc.aspx?sourcedoc=…&file=a.xlsx&…）は、file= がファイル名
        $m = [regex]::Match($t, '[?&]file=([^&#]+)')
        if ($m.Success) { return @([uri]::UnescapeDataString($m.Groups[1].Value)) }
        $t = [uri]::UnescapeDataString(($t -replace '[?#].*$', '')) -replace '^https?://[^/]*', ''
    }
    return @($t -split '[\\/]+' | Where-Object { $_ -and $_ -ne '.' -and $_ -notmatch '^[A-Za-z]:$' })
}

function ConvertTo-ListEntry {
    #     一覧の 1 行を、探すファイル名とフォルダにする。戻り値: @{ Text; Name; Folders; Shared（名前の分からない共有リンク）; Sheet; Row }。名前が無ければ $null
    param([string] $Text, [string] $FolderText, [string] $Sheet, [int] $Row)
    $parts = @(Split-ListPath $Text)
    if ($parts.Count -eq 0) { return $null }
    $name = $parts[-1].Trim()
    $folders = @($parts | Select-Object -First ($parts.Count - 1))
    if ($FolderText.Trim()) {
        $f = @(Split-ListPath $FolderText)
        # パスの列に、ファイル名まで書いてあるもの
        if ($f.Count -gt 0 -and [string]::Equals((ConvertTo-NameKey $f[-1]), (ConvertTo-NameKey $name), $ignoreCase)) { $f = @($f | Select-Object -First ($f.Count - 1)) }
        $folders = @($f) + $folders
    }
    return [pscustomobject]@{ Text = $Text.Trim(); Name = $name; Folders = @($folders | ForEach-Object { ConvertTo-NameKey $_ }); Shared = ($Text -match '^\s*"?https?://[^/]+/:[a-z]:/s/'); Sheet = $Sheet; Row = $Row }
}

function Read-ListEntries {
    #     一覧から、探すファイルの一覧（ConvertTo-ListEntry）を作る。同じ行のくり返しは 1 つにする
    param([string] $FilePath)
    $grids = @((Read-ListGrids $FilePath) | Where-Object { $_.Rows.Count -gt 0 })
    if ($grids.Count -eq 0) { throw "一覧を読めないか、中身がありません: $FilePath" }
    if ($Column) {
        $label = (ConvertTo-Label $Column).TrimEnd('*', ':')
        $found = @($grids | ForEach-Object { Find-ListColumn $_ @($label) } | Where-Object { $_ })
        if ($found.Count -eq 0) { throw "一覧に「$Column」の見出しがありません: $FilePath" }
    }
    else {
        $found = @($grids | ForEach-Object { Find-ListColumn $_ $nameLabels } | Where-Object { $_ })
        # 「ファイル名」の見出しのあるシートがあれば、「文書名」などの見出しのシート（表紙など）は読まない
        $rank = ($found | Measure-Object -Property Rank -Minimum).Minimum
        $found = @($found | Where-Object { $_.Rank -eq $rank })
        if ($found.Count -eq 0) { $found = @(Find-PlainColumn $grids[0] | Where-Object { $_ }) }
        if ($found.Count -eq 0) { throw "一覧のどの列がファイル名か分かりません。列の見出しを「ファイル名」にするか、-Column で見出しを指定してください: $FilePath" }
    }
    $entries = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($f in $found) {
        for ($i = $f.Header + 1; $i -lt $f.Grid.Rows.Count; $i++) {
            $row = $f.Grid.Rows[$i]
            $folderText = ''
            if ($f.Folder) { $folderText = [string]$row.Cells[$f.Folder] }
            # セルの中の改行（↵）で並べた名前は、1 つずつにする。「※」の注記は読まない
            foreach ($t in ([string]$row.Cells[$f.Name] -split '↵|\r?\n')) {
                if (-not $t.Trim() -or $t.Trim().StartsWith('※')) { continue }
                $e = ConvertTo-ListEntry $t $folderText $f.Grid.Sheet $row.No
                if ($e -and $seen.Add((ConvertTo-NameKey ((@($e.Folders) + $e.Name) -join '/')))) { $entries.Add($e) }
            }
        }
    }
    if ($entries.Count -eq 0) { throw "一覧にファイル名がありません: $FilePath" }
    $places = @($found | Where-Object { $_.Label } | ForEach-Object { if ($_.Grid.Sheet) { 'シート「{0}」の「{1}」の列' -f $_.Grid.Sheet, $_.Label.Trim() } else { '「{0}」の列' -f $_.Label.Trim() } })
    if ($places.Count -eq 0) { $places = @('見出しの無い一覧') }
    Write-Host ('一覧: {0}（{1} 件。{2}）' -f [System.IO.Path]::GetFileName($FilePath), $entries.Count, ($places -join '・'))
    return , $entries
}

# ---------------------------------------------------------------- ファイルを探す


function Read-SourceFiles {
    #     探す場所のファイル。戻り値: @{ Files = @{ File; Name; Relative; Folders（探す場所からのフォルダ名の並び） } の一覧;
    #             ByName・ByBase = 名前・拡張子を除いた名前 → 一覧; FolderNames = ファイルのあるフォルダの名前 }
    param([string[]] $Folders, [string] $Exclude)
    $files = New-Object System.Collections.Generic.List[object]
    $byName = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
    $byBase = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $folderNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($folder in $Folders) {
        $root = $folder.TrimEnd('\', '/')
        $problems = @()
        $exclusion = Get-FolderExclusion $folder
        if ($exclusion) { Write-MissingExclusion $exclusion }
        foreach ($f in @(Get-ChildItem -LiteralPath $folder -File -Recurse:(-not $NoRecurse) -ErrorAction SilentlyContinue -ErrorVariable problems | Sort-Object FullName)) {
            if ($f.Name -match $skipPattern) { continue }
            if ($exclusion -and (Test-ExcludedFile $exclusion $f.FullName)) { continue }
            if (Test-UnderFolder $f.FullName $Exclude) { continue }
            if (-not $seen.Add($f.FullName)) { continue }
            $relative = $f.FullName.Substring($root.Length).TrimStart('\', '/')
            $parts = @($relative -split '[\\/]')
            $item = [pscustomobject]@{ File = $f; Name = (ConvertTo-NameKey $f.Name); Relative = $relative; Folders = @($parts | Select-Object -First ($parts.Count - 1) | ForEach-Object { ConvertTo-NameKey $_ }) }
            $files.Add($item)
            foreach ($n in $item.Folders) { [void]$folderNames.Add($n) }
            foreach ($entry in @(@($byName, $item.Name), @($byBase, [System.IO.Path]::GetFileNameWithoutExtension($item.Name)))) {
                if (-not $entry[0].ContainsKey($entry[1])) { $entry[0][$entry[1]] = New-Object System.Collections.Generic.List[object] }
                $entry[0][$entry[1]].Add($item)
            }
        }
        if ($problems.Count -gt 0) { Write-Warning ('読めないフォルダがあります（{0} か所）: {1}' -f $problems.Count, $problems[0].Exception.Message) }
    }
    return [pscustomobject]@{ Files = $files; ByName = $byName; ByBase = $byBase; FolderNames = $folderNames }
}

function Test-UnderFolder {
    #     ファイル（フォルダ）が、フォルダの中にあるか
    param([string] $FilePath, [string] $Folder)
    if (-not $Folder) { return $false }
    $root = $Folder.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar
    return ($FilePath.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar).StartsWith($root, $ignoreCase)
}

function Get-FolderScore {
    #     一覧のフォルダと、見つけたファイルのフォルダを、ファイルに近いほうから比べる。同じ名前が続く数。途中で違えば -1
    param([string[]] $Wanted, [string[]] $Actual)
    $n = [Math]::Min($Wanted.Count, $Actual.Count)
    for ($i = 1; $i -le $n; $i++) { if (-not [string]::Equals($Wanted[$Wanted.Count - $i], $Actual[$Actual.Count - $i], $ignoreCase)) { return -1 } }
    return $n
}

function Find-ListedFiles {
    #     一覧の 1 件に当てはまるファイル。戻り値: 名前ごとの @{ Items（候補）; Elsewhere（一覧のフォルダと違う場所にある） } の一覧（見つからなければ空）
    param($Entry, $Source)
    $key = ConvertTo-NameKey $Entry.Name
    $items = @()
    if ($key -match '[*?]') {
        $pattern = '^' + [regex]::Escape($key).Replace('\*', '.*').Replace('\?', '.') + '$'
        $items = @($Source.Files | Where-Object { $_.Name -match $pattern })
    }
    elseif ($Source.ByName.ContainsKey($key)) { $items = $Source.ByName[$key].ToArray() }
    elseif ($Source.ByBase.ContainsKey($key)) { $items = $Source.ByBase[$key].ToArray() }   # 拡張子の無い名前
    $groups = New-Object System.Collections.Generic.List[object]
    foreach ($g in @($items | Group-Object { $_.Name.ToLowerInvariant() })) {
        $candidates = @($g.Group)
        $elsewhere = $false
        if ($Entry.Folders.Count -gt 0) {
            $scored = @($candidates | ForEach-Object { [pscustomobject]@{ Item = $_; Score = (Get-FolderScore $Entry.Folders $_.Folders) } })
            $max = ($scored | Measure-Object -Property Score -Maximum).Maximum
            if ($max -lt 0) { $elsewhere = $true }
            else { $candidates = @($scored | Where-Object { $_.Score -eq $max } | ForEach-Object { $_.Item }) }
        }
        $groups.Add([pscustomobject]@{ Items = $candidates; Elsewhere = $elsewhere })
    }
    return , $groups
}

function ConvertTo-LooseKey {
    #     似た名前を見つけるための形（全角・半角・空白・大文字・小文字・拡張子の違いを除く）
    param([string] $Name)
    $base = ConvertTo-NameKey ($Name -replace '\.[^.\s]{1,5}$', '')
    try { $base = $base.Normalize($nfkc) } catch { }
    return ($base -replace '[\s_\-]', '').ToLowerInvariant()
}

function Find-SimilarNames {
    #     見つからない名前に似たファイル（全角・半角や、後ろに付いた版数などの違い）の場所。3 つまで
    param([string] $Name, $Source)
    $key = ConvertTo-LooseKey $Name
    if ($key.Length -lt 4 -or $Name -match '[*?]') { return @() }
    if ($null -eq $script:looseKeys) { $script:looseKeys = @($Source.Files | ForEach-Object { [pscustomobject]@{ Key = (ConvertTo-LooseKey $_.Name); Relative = $_.Relative } }) }
    $similar = @($script:looseKeys | Where-Object { $_.Key -ceq $key })
    if ($similar.Count -eq 0) { $similar = @($script:looseKeys | Where-Object { $_.Key.Length -ge 4 -and ($_.Key.StartsWith($key, [System.StringComparison]::Ordinal) -or $key.StartsWith($_.Key, [System.StringComparison]::Ordinal)) }) }
    return @($similar | Select-Object -First 3 | ForEach-Object { $_.Relative })
}

# ---------------------------------------------------------------- コピーする


function Copy-SourceFile {
    #     ファイルをコピーする。途中で止まっても半端なファイルを残さないよう、別の名前でコピーしてから名前を変える。
    #     雲のマークのファイルは、読むときに OneDrive がダウンロードする
    param([System.IO.FileInfo] $File, [string] $Target)
    $folder = [System.IO.Path]::GetDirectoryName($Target)
    [void][System.IO.Directory]::CreateDirectory($folder)
    $temp = Join-Path $folder ('~{0}.copying' -f [guid]::NewGuid().ToString('N'))
    try {
        [System.IO.File]::Copy($File.FullName, $temp, $true)
        [System.IO.File]::SetAttributes($temp, [System.IO.FileAttributes]::Normal)
        [System.IO.File]::SetLastWriteTimeUtc($temp, $File.LastWriteTimeUtc)
        if ([System.IO.File]::Exists($Target)) {
            [System.IO.File]::SetAttributes($Target, [System.IO.FileAttributes]::Normal)
            [System.IO.File]::Delete($Target)
        }
        [System.IO.File]::Move($temp, $Target)
    }
    finally { if ([System.IO.File]::Exists($temp)) { [System.IO.File]::Delete($temp) } }
}

function Get-CopyTarget {
    #     コピー先のパス。同じ実行で、別の場所の同じ名前のファイルをコピーするときは、「見積書 (2).xlsx」のように番号を付ける
    param($Item)
    $relative = $Item.File.Name
    if ($KeepFolder) { $relative = $Item.Relative }
    $target = Join-Path $OutDir $relative
    $n = 1
    while ($targets.ContainsKey($target)) {
        $n++
        $target = Join-Path (Join-Path $OutDir ([System.IO.Path]::GetDirectoryName($relative))) ('{0} ({1}){2}' -f [System.IO.Path]::GetFileNameWithoutExtension($relative), $n, [System.IO.Path]::GetExtension($relative))
    }
    $targets[$target] = $true
    return $target
}

function New-Result {
    param($Entry, [string] $Status, $Item, [string] $Destination, [string] $Note)
    $r = [pscustomobject]@{ Name = $Entry.Text; Status = $Status; File = ''; Folder = ''; Destination = $Destination; Modified = $null; Length = $null; Note = $Note; Source = ''; Sheet = $Entry.Sheet; Row = $Entry.Row }
    if ($Item) {
        $r.File = $Item.File.Name; $r.Source = $Item.File.FullName; $r.Modified = $Item.File.LastWriteTime; $r.Length = $Item.File.Length
        $r.Folder = [string][System.IO.Path]::GetDirectoryName($Item.Relative)
    }
    $r.PSObject.TypeNames.Insert(0, 'ListedFile.Result')
    return $r
}

# ---------------------------------------------------------------- 本体

$listFile = @(Get-PathItem $ListPath | Where-Object { -not $_.PSIsContainer })
if ($listFile.Count -ne 1) { throw "ファイル名の一覧が見つかりません（ファイルを 1 つ指定してください）: $ListPath" }
$listFile = $listFile[0]

$folders = New-Object System.Collections.Generic.List[string]
foreach ($p in $Path) {
    if ($p -match '^\s*https?://') { throw "SharePoint の URL からは探せません。SharePoint で「同期」を押し、エクスプローラーにできたフォルダを指定してください: $p" }
    $found = @(Get-PathItem $p | Where-Object { $_.PSIsContainer })
    if ($found.Count -eq 0) { throw "探すフォルダが見つかりません: $p" }
    foreach ($f in $found) {
        if ([string]::Equals($f.FullName.TrimEnd('\', '/'), $OutDir.TrimEnd('\', '/'), $ignoreCase)) { throw "保存先は、探すフォルダと別のフォルダにしてください: $OutDir" }
        if (Test-UnderFolder $OutDir $f.FullName) { Write-Warning "保存先が、探すフォルダの中にあります。OneDrive で同期しているフォルダなら、コピーしたファイルも SharePoint に上がります: $OutDir" }
        $folders.Add($f.FullName)
    }
}

$entries = Read-ListEntries $listFile.FullName
$source = Read-SourceFiles $folders.ToArray() $OutDir
Write-Host ('探す場所のファイル: {0} 件' -f $source.Files.Count)
$script:looseKeys = $null

# 先にすべての行のコピー元を決める
$plan = New-Object System.Collections.Generic.List[object]
foreach ($e in $entries) {
    $groups = Find-ListedFiles $e $source
    if ($groups.Count -eq 0) {
        $note = ''
        if ($e.Shared) { $note = '共有リンクからは、ファイルの名前が分かりません。ファイル名を書いてください' }
        elseif ($source.FolderNames.Contains((ConvertTo-NameKey $e.Name))) { $note = 'フォルダの名前です（コピーするのはファイルだけです）' }
        else {
            $similar = @(Find-SimilarNames $e.Name $source)
            if ($similar.Count -gt 0) { $note = '似た名前: ' + ($similar -join '、') }
        }
        $plan.Add((New-Result $e '見つからない' $null '' $note))
        continue
    }
    foreach ($g in $groups) {
        if ($g.Items.Count -gt 1 -and -not $KeepFolder) {
            $places = @($g.Items | ForEach-Object { $_.Relative })
            $note = '一覧にフォルダも書くと決められます: ' + (@($places | Select-Object -First 5) -join '、')
            if ($places.Count -gt 5) { $note += (' ほか {0} 件' -f ($places.Count - 5)) }
            $r = New-Result $e '同じ名前が複数ある' $null '' $note
            $r.File = $g.Items[0].File.Name
            $plan.Add($r)
            continue
        }
        foreach ($item in $g.Items) {
            $note = ''
            if ($g.Elsewhere) { $note = '一覧に書いた場所とは、違う場所にありました' }
            $r = New-Result $e '' $item '' $note
            $plan.Add($r)
        }
    }
}

$targets = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
$done = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
$copies = @($plan | Where-Object { -not $_.Status })
$cloud = @($copies | Where-Object { ([int][System.IO.File]::GetAttributes($_.Source) -band $cloudAttributes) -ne 0 } | ForEach-Object { $_.Source } | Select-Object -Unique)
if ($cloud.Count -gt 0 -and -not $WhatIfPreference) { Write-Host ('まだパソコンに無いファイルが {0} 件あります。ダウンロードするので、時間がかかることがあります' -f $cloud.Count) }
$index = 0
foreach ($r in $copies) {
    $index++
    if ($done.ContainsKey($r.Source)) {
        $first = $done[$r.Source]
        $r.Status = 'ほかの行と同じ'; $r.Destination = $first.Destination
        continue
    }
    $done[$r.Source] = $r
    $file = New-Object System.IO.FileInfo($r.Source)
    $r.Destination = Get-CopyTarget ([pscustomobject]@{ File = $file; Relative = $(if ($r.Folder) { Join-Path $r.Folder $r.File } else { $r.File }) })
    $exists = Test-Path -LiteralPath $r.Destination
    if ($exists) {
        $old = Get-Item -LiteralPath $r.Destination -Force
        if (-not $old.PSIsContainer -and $old.Length -eq $file.Length -and [Math]::Abs(($old.LastWriteTimeUtc - $file.LastWriteTimeUtc).TotalSeconds) -le 2) { $r.Status = '保存済み'; continue }
        if ($old.PSIsContainer -or -not $Overwrite) {
            $r.Status = '上書きしていない'
            $why = '保存先に、同じ名前で中身の違うファイルがあります'
            if ($old.PSIsContainer) { $why = '保存先に、同じ名前のフォルダがあります' }
            elseif ($file.LastWriteTimeUtc -gt $old.LastWriteTimeUtc) { $why += '（元のファイルのほうが新しい）' }
            else { $why += '（保存先のファイルのほうが新しい）' }
            $r.Note = (@($r.Note, $why) | Where-Object { $_ }) -join '。'
            continue
        }
    }
    if ($WhatIfPreference) { $r.Status = $(if ($exists) { '上書きする' } else { 'コピーする' }); continue }
    if (-not $PSCmdlet.ShouldProcess($r.Destination, "コピー（$($r.Source)）")) { $r.Status = '取りやめた'; continue }
    Write-Progress -Activity 'ファイルをコピーしています' -Status ('{0}/{1}  {2}' -f $index, $copies.Count, $r.File) -PercentComplete ([int](100 * ($index - 1) / $copies.Count))
    try {
        Copy-SourceFile $file $r.Destination
        $r.Status = $(if ($exists) { '上書きした' } else { 'コピーした' })
    }
    catch {
        $r.Status = 'コピーできない'
        $reason = $_.Exception.GetBaseException().Message
        if ($cloud -contains $r.Source) { $reason = "ダウンロードできません。OneDrive が動いているか、ネットワークにつながっているかを確かめてください（$reason）" }
        $r.Note = (@($r.Note, $reason) | Where-Object { $_ }) -join '。'
    }
}
if ($copies.Count -gt 0) { Write-Progress -Activity 'ファイルをコピーしています' -Completed }

$plan

# ---------------------------------------------------------------- 結果

if ($OutXlsx) {
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($r in $plan) {
        $modified = ''; $size = ''
        if ($r.Source) { $modified = $r.Modified.ToString('yyyy/MM/dd HH:mm', $invariant); $size = [double][Math]::Ceiling($r.Length / 1KB) }
        $destination = ''
        if ($r.Destination -and (Test-Path -LiteralPath $r.Destination)) { $destination = $r.Destination }
        $row = @{ Values = @($r.Status, $r.Name, $r.File, $r.Folder, $modified, $size, $destination, $r.Note) }
        if ($destination) { $row.Link = @{ Column = 2; Path = $destination } }
        $rows.Add($row)
    }
    try {
        Export-Workbook -FilePath $OutXlsx -Sheets @(@{ Name = '結果'; Rows = $rows.ToArray(); Columns = @(
                    @{ Header = '結果'; Width = 18 }, @{ Header = '一覧に書いてある名前'; Width = 40 }, @{ Header = 'ファイル'; Width = 40 }, @{ Header = '元のフォルダ'; Width = 26 },
                    @{ Header = '更新日時'; Width = 16 }, @{ Header = '大きさ（KB）'; Width = 11 }, @{ Header = '保存先'; Width = 50 }, @{ Header = '備考'; Width = 60 }) })
    }
    catch {
        Write-Warning ("結果を保存できませんでした（同名のファイルを Excel で開いていませんか）: {0} : {1}" -f $OutXlsx, $_.Exception.Message)
        $OutXlsx = $null
    }
}

Write-Host ''
Write-Host ('結果: ' + (@($plan | Group-Object Status | ForEach-Object { '{0} {1}' -f $_.Name, $_.Count }) -join '・'))
$left = @($plan | Where-Object { @('見つからない', '同じ名前が複数ある', '上書きしていない', 'コピーできない') -contains $_.Status })
foreach ($r in @($left | Select-Object -First 20)) {
    $line = '  {0}: {1}' -f $r.Status, $r.Name
    if ($r.Note) { $line += "（$($r.Note)）" }
    Write-Host $line
}
if ($left.Count -gt 20) { Write-Host ('  ほか {0} 件' -f ($left.Count - 20)) }
if ($WhatIfPreference) { Write-Host '試しに実行したので、コピーしていません' }
else { Write-Host "保存先: $OutDir" }
if ($OutXlsx) { Write-Host "結果を保存しました: $OutXlsx" }

# .SYNOPSIS
#     ファイル名の一覧（Excel・CSV・テキスト）にあるファイルを、フォルダから探して、まとめてコピーします（Excel 不要）。
#
# .DESCRIPTION
#     SharePoint のファイルは、OneDrive で同期したフォルダを -Path に指定します。まだパソコンに無いファイル（雲のマーク）は、コピーするときに
#     OneDrive がダウンロードします。共有フォルダや、パソコンのフォルダからも探せます。元のファイルは変えません。
#
#     一覧は、「ファイル名」「名前」「成果物名」「文書名」などの見出しの列を読みます（SharePoint の「Excel にエクスポート」の一覧も読めます）。
#     見出しが無ければ、1 行に 1 つのファイル名とみなします。名前のほかに、フォルダ付きのパス・SharePoint の URL・拡張子の無い名前・
#     DD02_*.xlsx のような書き方もできます。
#
#     次のものはコピーせず、どこにあるかなどを知らせます。
#
#       見つからない: 探すフォルダに無い。全角・半角や、後ろに付いた版数だけが違うファイルがあれば知らせる
#       同じ名前が複数ある: 別のフォルダに同じ名前のファイルがある。一覧に「フォルダ」の列を足すか、「設計\一覧.xlsx」のように書くと決められる
#       上書きしていない: 保存先に、同じ名前で中身の違うファイルがある。-Overwrite を付けると上書きする
#
# .PARAMETER ListPath
#     ファイル名の一覧（.xlsx・.xlsm・.xls・.xlsb・.csv・.txt）。テキストは 1 行に 1 つ書きます。
#
# .PARAMETER Path
#     ファイルを探すフォルダ（複数可・ワイルドカード可）。サブフォルダも探します。SharePoint は、OneDrive で同期したフォルダを指定します。
#
# .PARAMETER OutDir
#     コピーしたファイルの保存先のフォルダ。無ければ作ります。
#
# .PARAMETER Column
#     一覧のファイル名の列の見出し。省略すると、「ファイル名」「名前」「成果物名」「文書名」などの見出しの列を探します。
#
# .PARAMETER KeepFolder
#     元のフォルダの分け方のまま保存します。同じ名前のファイルが複数のフォルダにあれば、全部コピーします。
#
# .PARAMETER Overwrite
#     保存先に同じ名前で中身の違うファイルがあれば、上書きします。
#
# .PARAMETER OutXlsx
#     結果の一覧を xlsx に保存します（コピーしたファイルへのリンク付き）。
#
# .PARAMETER NoRecurse
#     サブフォルダを探しません。
#
# .PARAMETER NoExcel
#     Excel を起動しません（一覧が .xls / .xlsb のときは読めなくなります）。
#
# .EXAMPLE
#     .\Copy-ListedFile.ps1 D:\一覧.xlsx "C:\Users\自分\会社名\受注システム - ドキュメント" D:\ダウンロード
#     一覧にあるファイルを、OneDrive で同期した SharePoint のフォルダから探して、D:\ダウンロード にコピーします。
#
# .EXAMPLE
#     .\Copy-ListedFile.ps1 D:\一覧.xlsx D:\設計書 D:\取り出し -WhatIf
#     コピーせずに、見つかるかどうかだけを確かめます。
#
# .EXAMPLE
#     .\Copy-ListedFile.ps1 D:\納品物.csv D:\設計書, D:\報告書 D:\納品 -Column 納品物 -KeepFolder -OutXlsx D:\納品の結果.xlsx
#     「納品物」の列の名前で探し、フォルダの分け方を残してコピーして、結果の一覧も保存します。
#
# .OUTPUTS
#     一覧の 1 件（とファイル）ごとに 1 件。Name（一覧に書いてある名前）・Status・File・Folder（探すフォルダからの場所）・Destination・Modified・Length・Note・Source・Sheet・Row
#
# .NOTES
#     要件: PowerShell 5.1 以降。同じフォルダに ExcelTools.psm1 と Search-Excel.ps1 が必要です。
