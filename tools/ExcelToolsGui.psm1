#     Excel ツールの画面（Start-ExcelTools.ps1）の部品。
#     ツールの一覧（gui\ツールの一覧.psd1）を読み、各ツールの引数とヘルプから入力欄を作り、入力から引数を組み立てて、
#     別の実行空間（runspace）でツールを動かす。前半は画面（Windows Forms）を使わないので、どの OS でもテストできる

$script:CommonParameters = @([System.Management.Automation.PSCmdlet]::CommonParameters) + @([System.Management.Automation.PSCmdlet]::OptionalCommonParameters)
$script:IsWindowsOs = ($PSVersionTable.PSVersion.Major -lt 6) -or $IsWindows
$script:FieldCache = @{}

# ---------------------------------------------------------------- ツールの一覧


function Get-GuiCatalog {
    #     ツールの一覧を読む。戻り値: Groups（Name・For）と Tools（各処理。省略した項目は空の値にそろえる）
    param([string] $Path = (Join-Path (Join-Path $PSScriptRoot 'gui') 'ツールの一覧.psd1'))
    $data = Import-PowerShellDataFile -LiteralPath $Path
    $toolsDir = $PSScriptRoot
    $groups = @($data.Groups | ForEach-Object { [pscustomobject]@{ Name = $_.Name; For = $_.For } })
    $groupNames = @($groups | ForEach-Object { $_.Name })
    #     いくつもの処理にある同じ意味の欄の、名前と短い説明（引数の名前 → 名前, 短い説明）
    $common = @{}
    if ($data.ContainsKey('Common')) { $common = $data.Common }
    $ids = @{}
    $tools = foreach ($t in $data.Tools) {
        if (-not $t.Id -or -not $t.Label -or -not $t.Tool) { throw "ツールの一覧に Id・Label・Tool の無い行があります: $($t | Out-String)" }
        if ($ids.ContainsKey($t.Id)) { throw "ツールの一覧の Id が重なっています: $($t.Id)" }
        $ids[$t.Id] = $true
        if ($groupNames -notcontains $t.Group) { throw "ツールの一覧の Group が Groups にありません: $($t.Id)（$($t.Group)）" }
        $get = { param($Name, $Empty) if ($t.ContainsKey($Name) -and $null -ne $t[$Name]) { $t[$Name] } else { $Empty } }
        $output = @(& $get 'Output' @())
        $open = @(& $get 'Open' @())
        if ($open.Count -eq 0) { $open = $output }
        [pscustomobject]@{
            Id = $t.Id; Label = $t.Label; Group = $t.Group; For = (@($groups | Where-Object Name -eq $t.Group))[0].For
            Tool = $t.Tool; ToolPath = (Join-Path $toolsDir $t.Tool); Set = [string](& $get 'Set' '')
            Summary = [string](& $get 'Summary' ''); Keywords = [string](& $get 'Keywords' '')
            Main = @(& $get 'Main' @()); Labels = (& $get 'Labels' @{}); Notes = (& $get 'Notes' @{}); Details = (& $get 'Details' @{}); Common = $common; Kinds = (& $get 'Kinds' @{}); Extensions = (& $get 'Extensions' @{})
            Required = @(& $get 'Required' @()); Hide = @(& $get 'Hide' @()); Defaults = (& $get 'Defaults' @{}); Fixed = (& $get 'Fixed' @{})
            Verbatim = @(& $get 'Verbatim' @()); AllowEmpty = @(& $get 'AllowEmpty' @())
            Output = $output; OutputName = [string](& $get 'OutputName' $t.Label); Open = $open
            WhatIf = [bool](& $get 'WhatIf' $false); Confirm = [string](& $get 'Confirm' ''); ConfirmWhen = [string](& $get 'ConfirmWhen' '')
            ConfirmArguments = (& $get 'ConfirmArguments' @{}); Console = [bool](& $get 'Console' $false); NoticeSheet = [bool](& $get 'NoticeSheet' $true)
            Once = @(& $get 'Once' @()); BackupName = [string](& $get 'BackupName' '書き換える前'); LatestBackup = [string](& $get 'LatestBackup' ''); LatestResult = (& $get 'LatestResult' @{}); NextHint = [string](& $get 'NextHint' '')
            ImagePath = (Get-GuiImagePath ([string](& $get 'Image' '')))
        }
    }
    return [pscustomobject]@{ Groups = $groups; Tools = @($tools) }
}

function Get-GuiImagePath {
    #     イメージ図（gui\images の PNG）の場所。指定が無いか、ファイルが無ければ空（図のボタンを出さないだけで、画面はそのまま使える）
    param([string] $Name)
    if (-not $Name) { return '' }
    $path = Join-Path (Join-Path (Join-Path $PSScriptRoot 'gui') 'images') $Name
    if (Test-Path -LiteralPath $path -PathType Leaf) { return $path }
    return ''
}

function Find-GuiTool {
    #     処理を言葉で探す（名前・説明・キーワード・ツールのファイル名。空白で区切った言葉のすべてを含むもの）
    param($Catalog, [string] $Text)
    $words = @($Text -split '\s+' | Where-Object { $_ })
    foreach ($t in $Catalog.Tools) {
        $hay = ('{0} {1} {2} {3} {4}' -f $t.Label, $t.Summary, $t.Keywords, $t.Tool, $t.Group).ToLowerInvariant()
        if (@($words | Where-Object { $hay.IndexOf($_.ToLowerInvariant()) -lt 0 }).Count -eq 0) { $t }
    }
}

# ---------------------------------------------------------------- 入力欄


function Get-GuiFirstSentence {
    #     ヘルプの最初の文（括弧の外の最初の「。」まで）
    param([string] $Help)
    $depth = 0
    for ($i = 0; $i -lt $Help.Length; $i++) {
        $c = $Help[$i]
        if ($c -eq [char]'（' -or $c -eq [char]'(') { $depth++ }
        elseif (($c -eq [char]'）' -or $c -eq [char]')') -and $depth -gt 0) { $depth-- }
        elseif ($c -eq [char]'。' -and $depth -eq 0) { return $Help.Substring(0, $i).Trim() }
    }
    return $Help.Trim()
}

function ConvertTo-GuiDate {
    #     日付の文字を日付にする（Windows の地域の設定が和暦でも、2026/10/23 は西暦として読む）。読めなければ $null
    param([string] $Text)
    $culture = [System.Globalization.CultureInfo]::CurrentCulture.Clone()
    try { $culture.DateTimeFormat.Calendar = New-Object System.Globalization.GregorianCalendar }
    catch { $culture = [System.Globalization.CultureInfo]::InvariantCulture }
    $d = [datetime]::MinValue
    if ([datetime]::TryParse($Text, $culture, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    return $null
}

function Format-GuiTime {
    #     時刻を「09:05:03」の形にする（地域の設定で時刻の区切りを変えていても「:」）
    param([datetime] $Time)
    return $Time.ToString('HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
}

function Get-GuiLabel {
    #     ヘルプの最初の文から、入力欄の名前を作る（括弧の中を除き、長ければ最後の「、」のあと）
    param([string] $Help, [string] $Name)
    $text = Get-GuiFirstSentence $Help
    $mark = [string][char]1
    do { $before = $text; $text = [regex]::Replace($text, '（[^（）]*）|\([^()]*\)', $mark) } while ($text -ne $before)
    #     括弧を除いたところは、英数字のとなりなら空白にする（CSV（UTF-8・BOM 付き）に → CSV に）
    $text = [regex]::Replace($text, '(?<=[!-~])\x01+|\x01+(?=[!-~])', ' ').Replace($mark, '')
    $text = [regex]::Replace($text, '\s+', ' ').Trim()
    if (-not $text) { return $Name }
    if ($text.Length -gt 30 -and $text.LastIndexOf('、') -gt 0) {
        $tail = $text.Substring($text.LastIndexOf('、') + 1).Trim()
        if ($tail.Length -ge 8) { $text = $tail }
    }
    if ($text.Length -gt 34) { $text = $text.Substring(0, 33) + '…' }
    return $text
}

function Get-GuiFieldKind {
    #     入力欄の種類を、引数の名前・型・ヘルプの最初の文から決める
    param([string] $Name, [type] $Type, [string] $Help, [bool] $HasChoices)
    $element = $Type
    if ($Type.IsArray) { $element = $Type.GetElementType() }
    if ($Type -eq [System.Management.Automation.SwitchParameter]) { return 'Switch' }
    if ($HasChoices) { return 'Choice' }
    if ($element -eq [datetime]) { return 'Date' }
    if (@([int], [long], [double], [decimal], [single]) -contains $element) { return 'Number' }
    $first = Get-GuiFirstSentence $Help
    $plain = $first
    do { $before = $plain; $plain = [regex]::Replace($plain, '（[^（）]*）|\([^()]*\)', '') } while ($plain -ne $before)
    $folder = $first -match 'フォルダ'
    $file = $first -match 'ファイル|ブック|CSV|csv|xlsx|xlsm|テンプレート|雛形'
    if ($Name -match '^Out' -or ($first -match '保存します' -and ($file -or $folder))) {
        if ($Name -match '(Dir|Root)$' -or ($folder -and -not $file)) { return 'SaveFolder' }
        return 'SaveFile'
    }
    if ($Name -match '(Dir|Root)$') { return 'SaveFolder' }
    # 名前・番号・正規表現などは文字（「ファイル名」「シートの名前」もファイルを選ぶ欄にしない）
    if ($plain -match '名前|ファイル名|番号|正規表現|URL|タイトル') { return 'Text' }
    if ($file -and $folder) { return 'Path' }
    if ($folder) { return 'Folder' }
    if ($file) { return 'File' }
    return 'Text'
}

function Get-GuiExtension {
    #     保存するファイルの拡張子（引数の名前・ヘルプから。わからなければ空）
    param([string] $Name, [string] $Help)
    if ($Name -match 'Xlsx$') { return '.xlsx' }
    if ($Name -match 'Html$') { return '.html' }
    if ($Name -match 'Csv$') { return '.csv' }
    $first = ($Help -split '。')[0]
    if ($first -match 'CSV') { return '.csv' }
    if ($first -match 'xlsx') { return '.xlsx' }
    if ($first -match '\.txt') { return '.txt' }
    return ''
}

function Get-GuiFields {
    #     処理の入力欄の一覧。ツールの引数（Get-Command）とヘルプ（Get-Help）から作り、ツールの一覧の指定で上書きする。
    #     Main は最初から見せる欄（ツールの一覧の Main の順）、そのほかは「詳細な設定」の欄（ツールの引数の順）
    param($Entry)
    if ($script:FieldCache.ContainsKey($Entry.Id)) { return $script:FieldCache[$Entry.Id] }
    $cmd = Get-Command -Name $Entry.ToolPath -ErrorAction Stop
    $help = Get-Help -Name $Entry.ToolPath -ErrorAction SilentlyContinue
    $helpText = @{}
    foreach ($p in @($help.parameters.parameter)) {
        if ($p -and $p.name) { $helpText[$p.name] = ((@($p.description | ForEach-Object { $_.Text })) -join "`n").Trim() }
    }
    $fields = New-Object System.Collections.Generic.List[object]
    $order = 0
    foreach ($p in $cmd.Parameters.Values) {
        $order++
        if ($script:CommonParameters -contains $p.Name) { continue }
        if ($Entry.Hide -contains $p.Name -or $Entry.Fixed.ContainsKey($p.Name)) { continue }
        # 引数のセットの違うもの・テスト用の引数（ヘルプの無いもの・スクリプトブロック）は出さない
        $setName = $null
        if ($Entry.Set) {
            if ($p.ParameterSets.ContainsKey($Entry.Set)) { $setName = $Entry.Set }
            elseif ($p.ParameterSets.ContainsKey('__AllParameterSets')) { $setName = '__AllParameterSets' }
            else { continue }
        }
        else { $setName = @($p.ParameterSets.Keys)[0] }
        $text = [string]$helpText[$p.Name]
        if (-not $text) { continue }
        if (@([scriptblock], [object], [object[]]) -contains $p.ParameterType) { continue }
        $choices = @($p.Attributes | Where-Object { $_ -is [System.Management.Automation.ValidateSetAttribute] } | ForEach-Object { $_.ValidValues })
        $kind = Get-GuiFieldKind -Name $p.Name -Type $p.ParameterType -Help $text -HasChoices ($choices.Count -gt 0)
        if ($Entry.Kinds.ContainsKey($p.Name)) { $kind = $Entry.Kinds[$p.Name] }
        #     名前と、欄の下に出す説明。ツールの一覧の Labels・Notes、Details、Common の順に使い、無ければヘルプから作る
        $label = Get-GuiLabel -Help $text -Name $p.Name
        $note = $text
        $short = $null
        if ($Entry.Details.ContainsKey($p.Name)) { $short = @($Entry.Details[$p.Name]) }
        elseif ($Entry.Common.ContainsKey($p.Name)) { $short = @($Entry.Common[$p.Name]) }
        if ($short) { $label = [string]$short[0]; $note = [string]$short[1] }
        if ($Entry.Labels.ContainsKey($p.Name)) { $label = $Entry.Labels[$p.Name] }
        if ($Entry.Notes.ContainsKey($p.Name)) { $note = [string]$Entry.Notes[$p.Name] }
        $ext = ''
        if ($kind -eq 'SaveFile') { $ext = Get-GuiExtension -Name $p.Name -Help $text }
        if ($Entry.Extensions.ContainsKey($p.Name)) { $ext = $Entry.Extensions[$p.Name] }
        $mainIndex = [array]::IndexOf([object[]]$Entry.Main, $p.Name)
        $default = $null
        if ($Entry.Defaults.ContainsKey($p.Name)) { $default = $Entry.Defaults[$p.Name] }
        $fields.Add([pscustomobject]@{
                Name = $p.Name; Label = $label; Help = $text; Note = $note; Kind = $kind; Multiple = $p.ParameterType.IsArray
                Choices = $choices; Required = ($p.ParameterSets[$setName].IsMandatory -or $Entry.Required -contains $p.Name)
                Main = ($mainIndex -ge 0); Order = $(if ($mainIndex -ge 0) { $mainIndex } else { 1000 + $order })
                Default = $default; Extension = $ext; Type = $p.ParameterType
                # ワイルドカードを使える引数には、[ ] を含む名前がそのまま通るよう、パスを逃がして渡す
                Wildcard = ($text -match 'ワイルドカード')
            })
    }
    $missing = @($Entry.Main | Where-Object { $n = $_; @($fields | Where-Object Name -eq $n).Count -eq 0 })
    if ($missing.Count -gt 0) { throw ('ツールの一覧の Main に、{0} の引数に無い名前があります: {1}' -f $Entry.Tool, ($missing -join ', ')) }
    $sorted = @($fields | Sort-Object Order)
    $script:FieldCache[$Entry.Id] = $sorted
    return $sorted
}

# ---------------------------------------------------------------- 引数を組み立てる

# パスの一覧にチェックを外した行があるとき、値の表には、チェックの付いたパスを「引数の名前」に、一覧の全部を「引数の名前 + この文字」に入れる
$script:ListKey = '#一覧'
# フォルダの中で使わないことにしたもの（「中を選ぶ…」）は、「引数の名前 + この文字」に、「フォルダ|そのフォルダからの相対パス」の並びで入れる
# （| はファイルの名前に使えない文字）。相対パスの末尾が \ のものは、そのフォルダの中すべて
$script:SkipKey = '#使わない'

function Get-GuiSkipMap {
    #     フォルダの中で使わないことにしたもの（「フォルダ|相対パス」の並び）を、フォルダ → 相対パスの一覧にする
    param($Entries)
    $map = [ordered]@{}
    foreach ($e in @($Entries | Where-Object { $_ })) {
        $parts = ([string]$e) -split '\|', 2
        if ($parts.Count -ne 2 -or -not $parts[0] -or -not $parts[1]) { continue }
        if (-not $map.Contains($parts[0])) { $map[$parts[0]] = New-Object System.Collections.Generic.List[string] }
        $map[$parts[0]].Add($parts[1])
    }
    foreach ($k in @($map.Keys)) { $map[$k] = $map[$k].ToArray() }
    return $map
}

function Format-GuiSkipNames {
    #     使わないことにしたものの名前を並べる（多ければ Max 件まで）
    param($Names, [int] $Max = 5)
    $Names = @($Names)
    $text = @($Names | Select-Object -First $Max | ForEach-Object { if ($_ -match '[\\/]$') { '{0}（フォルダごと）' -f $_.TrimEnd('\', '/') } else { $_ } }) -join '、'
    if ($Names.Count -gt $Max) { $text += '、ほか {0} 件' -f ($Names.Count - $Max) }
    return $text
}

function Format-GuiSkipLines {
    #     使わないことにしたものを、フォルダごとの文にする（欄の下と、記録の欄に出す）
    param($Entries)
    $map = Get-GuiSkipMap $Entries
    foreach ($folder in $map.Keys) {
        $name = @($folder.TrimEnd('\', '/') -split '[\\/]')[-1]
        '「{0}」の中で使わないもの: {1}' -f $name, (Format-GuiSkipNames $map[$folder])
    }
}

function Get-GuiFolderKey {
    #     フォルダのフルパス（末尾の区切りなし）。同じフォルダかを比べるときに使う
    param([string] $Path)
    try { $Path = [System.IO.Path]::GetFullPath($Path) } catch { }
    return $Path.TrimEnd('\', '/')
}


function Test-GuiEmpty {
    param($Value)
    if ($null -eq $Value) { return $true }
    if ($Value -is [bool]) { return -not $Value }
    if ($Value -is [string]) { return -not $Value.Trim() }
    if ($Value -is [array]) { return @($Value | Where-Object { -not (Test-GuiEmpty $_) }).Count -eq 0 }
    return $false
}

function Get-GuiPickRows {
    #     フォルダの中を選ぶ画面の行（ファイルと、その入っているフォルダ。フォルダの行のすぐ下に、中のファイルとフォルダが続く）。
    #     戻り値: Path（フォルダからの相対パス）・IsFolder・Depth・Name・Time・Count（フォルダの中のファイルの数）・Parent（入っているフォルダの行の番号。無ければ -1）・Checked
    param([string] $Root, $Files, $Skips)
    $base = $Root.TrimEnd('\', '/')
    $sep = [string][System.IO.Path]::DirectorySeparatorChar
    $ignoreCase = [System.StringComparer]::OrdinalIgnoreCase
    $inside = New-Object 'System.Collections.Generic.Dictionary[string,object]' $ignoreCase   # フォルダ → すぐ下のファイル
    $counts = New-Object 'System.Collections.Generic.Dictionary[string,int]' $ignoreCase      # フォルダ → 中のファイルの数（下のフォルダも）
    $inside[''] = New-Object System.Collections.Generic.List[object]
    $skipFiles = New-Object 'System.Collections.Generic.HashSet[string]' $ignoreCase
    $skipFolders = New-Object 'System.Collections.Generic.HashSet[string]' $ignoreCase
    foreach ($n in @($Skips | Where-Object { $_ })) {
        if ($n -notmatch '[\\/]$') { [void]$skipFiles.Add($n); continue }
        $d = $n.TrimEnd('\', '/')
        [void]$skipFolders.Add($d)
        # 使わないことにしたフォルダは、いま中が空でも出す（あとで足したファイルも使わないので、付け直せるように）
        if (-not [System.IO.Directory]::Exists($base + $sep + $d)) { continue }
        for (; $d -and -not $inside.ContainsKey($d); $d = [System.IO.Path]::GetDirectoryName($d)) { $inside[$d] = New-Object System.Collections.Generic.List[object]; $counts[$d] = 0 }
    }
    foreach ($f in $Files) {
        $path = $f.FullName.Substring($base.Length).TrimStart('\', '/')
        $dir = [string][System.IO.Path]::GetDirectoryName($path)
        for ($d = $dir; $d; $d = [string][System.IO.Path]::GetDirectoryName($d)) {
            if (-not $inside.ContainsKey($d)) { $inside[$d] = New-Object System.Collections.Generic.List[object]; $counts[$d] = 0 }
            $counts[$d]++
        }
        $inside[$dir].Add([pscustomobject]@{ Path = $path; Name = $f.Name; Time = $f.LastWriteTime })
    }
    # フォルダの順。区切りをいちばん小さい文字にして、「旧版」のすぐ下に「旧版\…」が並ぶようにする（「旧版_資料」より先）
    $order = New-Object 'System.Collections.Generic.SortedDictionary[string,string]' $ignoreCase
    foreach ($d in $inside.Keys) { $order[$d.Replace($sep, [string][char]1)] = $d }
    $off = ''   # いま見ている、使わないフォルダ
    $index = 0
    $rowOf = New-Object 'System.Collections.Generic.Dictionary[string,int]' $ignoreCase
    foreach ($d in $order.Values) {
        $depth = 0
        $parent = -1
        if ($d) {
            $parts = $d.Split($sep[0])
            $depth = $parts.Count
            if (-not ($off -and $d.StartsWith($off + $sep, [System.StringComparison]::OrdinalIgnoreCase))) { $off = ''; if ($skipFolders.Contains($d)) { $off = $d } }
            [pscustomobject]@{ Path = $d + $sep; IsFolder = $true; Depth = $depth - 1; Name = $parts[-1]; Time = $null; Count = $counts[$d]; Parent = $(if ($depth -gt 1) { $rowOf[$d.Substring(0, $d.Length - $parts[-1].Length - 1)] } else { -1 }); Checked = -not $off }
            $parent = $index
            $rowOf[$d] = $index++
        }
        foreach ($x in @($inside[$d] | Sort-Object Name)) {
            [pscustomobject]@{ Path = $x.Path; IsFolder = $false; Depth = $depth; Name = $x.Name; Time = $x.Time; Count = 0; Parent = $parent; Checked = -not ($off -or $skipFiles.Contains($x.Path)) }
            $index++
        }
    }
}

function Set-GuiPickChecked {
    #     フォルダの中を選ぶ行（Get-GuiPickRows）の 1 つのチェックを変える。フォルダなら中も全部そろえ、付けたときは、入っているフォルダにも付ける。
    #     戻り値: 変わった行の番号
    param($Rows, [int] $Index, [bool] $On)
    $row = $Rows[$Index]
    if ($row.Checked -ne $On) { $row.Checked = $On; $Index }
    if ($row.IsFolder) {
        for ($i = $Index + 1; $i -lt $Rows.Count -and $Rows[$i].Depth -gt $row.Depth; $i++) { if ($Rows[$i].Checked -ne $On) { $Rows[$i].Checked = $On; $i } }
    }
    # チェックの付いた行が入っているフォルダには、いつもチェックが付いているので、付いているフォルダまででよい
    for ($i = $row.Parent; $On -and $i -ge 0 -and -not $Rows[$i].Checked; $i = $Rows[$i].Parent) { $Rows[$i].Checked = $true; $i }
}

function Get-GuiPickSkips {
    #     フォルダの中を選ぶ行から、使わないもの（相対パス）の一覧を作る。チェックを外したフォルダは、中を並べずに 1 つで表す
    param($Rows)
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $row = $Rows[$i]
        if ($row.Checked) { continue }
        $row.Path
        if ($row.IsFolder) { while ($i + 1 -lt $Rows.Count -and $Rows[$i + 1].Depth -gt $row.Depth) { $i++ } }
    }
}

function ConvertTo-GuiNumber {
    #     数の文字を数にする（全角も読む。8,000 のような 3 桁ごとのカンマも読む）。読めなければ $null
    param([string] $Text, [type] $Type)
    $styles = [System.Globalization.NumberStyles]::Float
    $n = 0.0
    $t = $Text.Trim().Normalize([System.Text.NormalizationForm]::FormKC)
    # 3 桁ごとの区切りのカンマだけを除く（7,5 のようなカンマは数として読まない）
    if ($t -match '^[+-]?[0-9]{1,3}(,[0-9]{3})+(\.[0-9]+)?$') { $t = $t.Replace(',', '') }
    if (-not [double]::TryParse($t, $styles, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return $null }
    if (@([int], [long]) -contains $Type) { if ($n -ne [math]::Truncate($n)) { return $null }; return [Convert]::ChangeType($n, $Type) }
    return $n
}

function ConvertTo-GuiArguments {
    #     入力（引数の名前 → 値）から、ツールに渡す引数（スプラッティング用のハッシュテーブル）を作る。
    #     空の欄は渡さない。戻り値: Arguments と Errors（入力の誤りの文）・ErrorFields（誤りのある欄の引数の名前）・
    #             Exclude（フォルダの中で使わないことにしたもの。フォルダ → 相対パスの一覧）
    param($Entry, $Fields, [hashtable] $Values)
    $arguments = [ordered]@{}
    $errors = New-Object System.Collections.Generic.List[string]
    $errorFields = New-Object System.Collections.Generic.List[string]
    $previous = $null
    $counted = 0
    foreach ($f in $Fields) {
        # 前の欄で誤りが増えていれば、その欄を覚える（欄の途中で continue するため、次の欄の頭で数える）
        if ($errors.Count -gt $counted) { $errorFields.Add($previous); $counted = $errors.Count }
        $previous = $f.Name
        $v = $Values[$f.Name]
        # 探す文字・置き換える文字は入力のまま（全角の空白を半角にする・" を探す、など）
        if ($Entry.Verbatim -contains $f.Name -and $v -is [string] -and $v.Length -gt 0) { $arguments[$f.Name] = $v; continue }
        if (Test-GuiEmpty $v) {
            if ($Entry.AllowEmpty -contains $f.Name) { $arguments[$f.Name] = ''; continue }
            if ($f.Required -and $Values.ContainsKey($f.Name + $script:ListKey)) { $errors.Add(('「{0}」は、1 つ以上にチェックを付けてください' -f $f.Label)) }
            elseif ($f.Required) { $errors.Add(('「{0}」を入れてください' -f $f.Label)) }
            continue
        }
        switch ($f.Kind) {
            'Switch' { $arguments[$f.Name] = $true }
            'Date' {
                $d = $v
                if ($d -isnot [datetime]) {
                    $parsed = ConvertTo-GuiDate ([string]$d)
                    if (-not $parsed) { $errors.Add(('「{0}」は日付で入れてください（例: 2026/10/23）' -f $f.Label)); continue }
                    $d = $parsed
                }
                if ($f.Type -eq [datetime]) { $arguments[$f.Name] = $d.Date } else { $arguments[$f.Name] = $d.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture) }
            }
            'Number' {
                $element = $f.Type
                if ($f.Type.IsArray) { $element = $f.Type.GetElementType() }
                # 複数の数は、カンマ・読点・空白で区切って入れられる。1 つの数の欄は区切らずに読む（8,000 を 8 にしない）
                $texts = @($v | ForEach-Object { [string]$_ })
                if ($f.Multiple) { $texts = @($texts | ForEach-Object { $_ -split '[,、\s]+' } | Where-Object { $_ }) }
                $numbers = @($texts | ForEach-Object { ConvertTo-GuiNumber $_ $element })
                if (@($numbers | Where-Object { $null -eq $_ }).Count -gt 0) { $errors.Add(('「{0}」は数で入れてください' -f $f.Label)); continue }
                if ($f.Multiple) { $arguments[$f.Name] = $numbers } else { $arguments[$f.Name] = $numbers[0] }
            }
            default {
                $items = @($v | ForEach-Object { [string]$_ } | ForEach-Object { $_.Trim().Trim('"') } | Where-Object { $_ })
                # 複数の文字は、カンマ・読点・改行で区切って入れられる（パスは 1 行に 1 つ）
                if ($f.Multiple -and $f.Kind -eq 'Text') { $items = @($items | ForEach-Object { $_ -split '[,、\r\n]+' } | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
                if ($f.Wildcard -and @('File', 'Folder', 'Path') -contains $f.Kind) { $items = @($items | ForEach-Object { [System.Management.Automation.WildcardPattern]::Escape($_) }) }
                if ($f.Multiple) { $arguments[$f.Name] = [string[]]$items } else { $arguments[$f.Name] = $items[0] }
            }
        }
    }
    if ($errors.Count -gt $counted) { $errorFields.Add($previous) }
    # フォルダの中で使わないことにしたもの。ツールはフォルダで見分けるので、同じフォルダを 2 つの欄で違う選び方にはできない
    $exclude = [ordered]@{}
    $chosen = @{}
    foreach ($f in $Fields) {
        if (@('File', 'Folder', 'Path') -notcontains $f.Kind -or -not $arguments.Contains($f.Name)) { continue }
        $skips = Get-GuiSkipMap $Values[$f.Name + $script:SkipKey]
        foreach ($p in @($Values[$f.Name] | ForEach-Object { ([string]$_).Trim().Trim('"') } | Where-Object { $_ })) {
            $names = @()
            if ($skips.Contains($p)) { $names = $skips[$p] }
            $key = Get-GuiFolderKey $p
            $text = @($names | Sort-Object) -join '|'
            if (-not $chosen.ContainsKey($key)) { $chosen[$key] = @{ Label = $f.Label; Text = $text }; if ($names.Count -gt 0) { $exclude[$key] = [string[]]$names } }
            elseif ($chosen[$key].Text -ne $text) {
                $errors.Add(('「{0}」と「{1}」に同じフォルダがあり、「中を選ぶ…」の選び方が違います。同じ選び方にするか、片方には中のフォルダを入れてください: {2}' -f $chosen[$key].Label, $f.Label, $p))
                $errorFields.Add($f.Name)
            }
        }
    }
    foreach ($k in $Entry.Fixed.Keys) { $arguments[$k] = $Entry.Fixed[$k] }
    return [pscustomobject]@{ Arguments = $arguments; Errors = $errors.ToArray(); ErrorFields = $errorFields.ToArray(); Exclude = $exclude }
}

function Get-GuiResultDir {
    #     結果の既定の保存先（「送る」と同じ「ドキュメント\Excel ツールの結果」）
    $docs = [Environment]::GetFolderPath('MyDocuments')
    if (-not $docs) { $docs = [System.IO.Path]::GetTempPath() }
    return (Join-Path $docs 'Excel ツールの結果')
}

function Get-GuiDefaultOutputs {
    #     結果の欄（ツールの一覧の Output）のうち空のものに入れるパス（名前_日時.拡張子。同じ名前があれば連番）。戻り値: 引数の名前 → パス。
    #     AutoFilled（引数の名前 → 前にここで入れたパス）のままの欄も空とみなす（入れた名前のままもう一度実行しても、前の結果を上書きしない）
    param($Entry, $Fields, [hashtable] $Values, [string] $Dir = (Get-GuiResultDir), [datetime] $Now = (Get-Date), [hashtable] $AutoFilled = @{})
    $result = @{}
    $stamp = $Now.ToString('yyyyMMdd_HHmmss', [System.Globalization.CultureInfo]::InvariantCulture)
    foreach ($name in $Entry.Output) {
        $current = $Values[$name]
        $auto = $AutoFilled -and $AutoFilled.ContainsKey($name) -and -not (Test-GuiEmpty $current) -and ([string]$current).Trim() -eq [string]$AutoFilled[$name]
        if (-not $auto -and -not (Test-GuiEmpty $current)) { continue }
        $f = @($Fields | Where-Object Name -eq $name)[0]
        if (-not $f) { continue }
        $ext = $f.Extension
        if (-not $ext) { $ext = '.xlsx' }
        $candidate = Join-Path $Dir ('{0}_{1}{2}' -f $Entry.OutputName, $stamp, $ext)
        for ($n = 2; Test-Path -LiteralPath $candidate; $n++) { $candidate = Join-Path $Dir ('{0}_{1}({2}){3}' -f $Entry.OutputName, $stamp, $n, $ext) }
        $result[$name] = $candidate
    }
    return $result
}

function Get-GuiDefaultBackupDir {
    #     書き換える前のファイルの保存先（BackupDir の欄）が空のときに使うフォルダ（結果の保存先の中の「書き換える前_日時」。同じ名前があれば連番。
    #     元に戻す処理では「元に戻す前_日時」。Get-GuiLatestBackup が、次に戻すフォルダとして選ばないように名前を分ける）。
    #     使わないとき（欄の無い処理・保存先を入れてあるとき・チェックだけで直さないとき）は空
    param($Entry, $Fields, $Arguments, [string] $Dir = (Get-GuiResultDir), [datetime] $Now = (Get-Date))
    if (@($Fields | Where-Object Name -eq 'BackupDir').Count -eq 0 -or $Arguments.Contains('BackupDir')) { return '' }
    if ($Entry.ConfirmWhen -and -not $Arguments.Contains($Entry.ConfirmWhen)) { return '' }
    $base = Join-Path $Dir ($Entry.BackupName + '_' + $Now.ToString('yyyyMMdd_HHmmss', [System.Globalization.CultureInfo]::InvariantCulture))
    $candidate = $base
    for ($n = 2; Test-Path -LiteralPath $candidate; $n++) { $candidate = '{0}({1})' -f $base, $n }
    return $candidate
}

function Get-GuiLatestResult {
    #     前の処理の結果を使う処理に、最初から入れておくファイル。この画面で最後に作った結果（Last）、無ければ、結果の保存先の中の
    #     いちばん新しい「Name_日時.xlsx」。無ければ空
    param([string] $Last, [string] $Name, [string] $Dir = (Get-GuiResultDir))
    if ($Last -and (Test-Path -LiteralPath $Last -PathType Leaf)) { return $Last }
    if (-not $Dir -or -not (Test-Path -LiteralPath $Dir -PathType Container)) { return '' }
    # 名前の日時の順（書き込んだことで変わる更新日時は使わない）。拡張子を付けたまま並べると、「…(2).xlsx」の順が PowerShell の版で変わる
    $found = @(Get-ChildItem -LiteralPath $Dir -File -Filter ($Name + '_*.xlsx') | Where-Object { $_.BaseName -match '_\d{8}_\d{6}(\(\d+\))?$' } | Sort-Object BaseName -Descending)
    if ($found.Count -eq 0) { return '' }
    return $found[0].FullName
}

function Get-GuiLatestBackup {
    #     元に戻す処理に最初から入れておくフォルダ。この画面で最後に書き換えたときに残したフォルダ（Last）、無ければ、結果の保存先の中の
    #     いちばん新しい「書き換える前_日時」（元の場所の記録のあるもの）。無ければ空
    param([string] $Last, [string] $Dir = (Get-GuiResultDir))
    $hasRecord = { param($d) Test-Path -LiteralPath (Join-Path $d '元の場所.csv') -PathType Leaf }
    if ($Last -and (& $hasRecord $Last)) { return $Last }
    if (-not $Dir -or -not (Test-Path -LiteralPath $Dir -PathType Container)) { return '' }
    # 名前の日時の順（コピーや開いたことで変わる更新日時は使わない）
    foreach ($d in @(Get-ChildItem -LiteralPath $Dir -Directory -Filter '書き換える前_*' | Sort-Object Name -Descending)) {
        if (& $hasRecord $d.FullName) { return $d.FullName }
    }
    return ''
}

function Find-GuiNewResult {
    #     フォルダに保存する処理（週次報告・品質評価など）の結果のファイル: フォルダの直下で、実行を始めてから書いたもののうち、
    #     Excel → HTML → PDF → CSV → 文字 の順、同じ種類なら新しいもの。無ければ $null
    param([string] $Dir, [datetime] $Since)
    if (-not (Test-Path -LiteralPath $Dir -PathType Container)) { return $null }
    $rank = @{ '.xlsx' = 1; '.xlsm' = 2; '.html' = 3; '.pdf' = 4; '.csv' = 5; '.txt' = 6; '.md' = 7 }
    $files = @(Get-ChildItem -LiteralPath $Dir -File | Where-Object { $rank.ContainsKey($_.Extension.ToLowerInvariant()) -and $_.LastWriteTime -ge $Since -and -not $_.Name.StartsWith('~$') })
    if ($files.Count -eq 0) { return $null }
    return @($files | Sort-Object { $rank[$_.Extension.ToLowerInvariant()] }, @{ Expression = { $_.LastWriteTime }; Descending = $true })[0].FullName
}

function Get-GuiOldNewOrder {
    #     2 つのパスを旧・新の順にする（「送る」の差分と同じ。ExcelTools.psm1 の Get-OldNewOrder。ファイルは版数か更新日時、
    #     フォルダは名前の版数・中のファイルの版数・中でいちばん新しいファイルの更新日時で決める）。
    #     Detail を付けると、パスの並び（Paths）と決め方（Rule・ByTime。決めなかったときは Rule が空）を返す
    param([string[]] $Paths, [switch] $Detail)
    $result = [pscustomobject]@{ Paths = @($Paths); Rule = ''; ByTime = $false }
    if (@($Paths).Count -eq 2) {
        Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -DisableNameChecking
        $a = Get-Item -LiteralPath $Paths[0] -ErrorAction SilentlyContinue
        $b = Get-Item -LiteralPath $Paths[1] -ErrorAction SilentlyContinue
        if ($a -and $b -and $a.PSIsContainer -eq $b.PSIsContainer) {
            $order = Get-OldNewOrder $a.FullName $b.FullName
            if ($order.Swapped) { $result.Paths = @($Paths[1], $Paths[0]) }
            $result.Rule = $order.Rule
            $result.ByTime = $order.ByTime
        }
    }
    if ($Detail) { return $result }
    return $result.Paths
}

function Get-GuiBrowseStart {
    #     ファイル・フォルダを選ぶ画面を開く場所（欄に入っているパスから）。戻り値: Dir（あるフォルダ。無ければ $null）・Name（ファイルの名前）。
    #     名前だけ・使えない文字を含むなど、フォルダのわからない入力でも止まらない
    param([string] $Current)
    $result = [pscustomobject]@{ Dir = $null; Name = '' }
    if (-not $Current -or -not $Current.Trim()) { return $result }
    $Current = $Current.Trim().Trim('"')
    try {
        if (Test-Path -LiteralPath $Current -PathType Container) { $result.Dir = $Current; return $result }
        $result.Name = Split-Path -Leaf $Current
        $parent = Split-Path -Parent $Current
        if ($parent -and (Test-Path -LiteralPath $parent -PathType Container)) { $result.Dir = $parent }
    }
    catch { }
    return $result
}

function ConvertTo-GuiLiteral {
    #     値を PowerShell の式の文字にする（コマンドの表示・PowerShell の画面での実行に使う）。日付は括弧で囲む（コマンドの引数でも日付になるように）。
    #     文字の中の引用符は 2 つ重ねる（' のほか、PowerShell が同じ引用符とみなす ‘ ’ ‚ ‛ も。Word などが Customer’s のように書く）
    param($Value)
    if ($null -eq $Value) { return '$null' }
    if ($Value -is [bool]) { if ($Value) { return '$true' } else { return '$false' } }
    if ($Value -is [datetime]) { return "([datetime]'{0}')" -f $Value.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture) }
    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal]) { return ([string]::Format([System.Globalization.CultureInfo]::InvariantCulture, '{0}', $Value)) }
    if ($Value -is [array]) { return '@(' + ((@($Value | ForEach-Object { ConvertTo-GuiLiteral $_ })) -join ', ') + ')' }
    return "'" + [System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent([string]$Value) + "'"
}

function ConvertTo-GuiExcludeLiteral {
    #     フォルダの中で使わないことにしたものを、PowerShell の式の文字にする
    param($Exclude)
    return '@{ ' + (@($Exclude.Keys | ForEach-Object { '{0} = {1}' -f (ConvertTo-GuiLiteral $_), (ConvertTo-GuiLiteral ([string[]]$Exclude[$_])) }) -join '; ') + ' }'
}

function Format-GuiCommandLine {
    #     同じことをする PowerShell のコマンド。フォルダの中で使わないものがあれば、実行の間だけ共通の変数に入れる（Get-FolderExclusion が読む）
    param([string] $ToolPath, $Arguments, $Exclude)
    $parts = New-Object System.Collections.Generic.List[string]
    $parts.Add('& ' + (ConvertTo-GuiLiteral $ToolPath))
    foreach ($k in $Arguments.Keys) {
        $v = $Arguments[$k]
        if ($v -is [bool] -and $v) { $parts.Add('-' + $k); continue }
        if ($v -is [array]) { $parts.Add(('-{0} {1}' -f $k, ((@($v | ForEach-Object { ConvertTo-GuiLiteral $_ })) -join ', '))); continue }
        $parts.Add(('-{0} {1}' -f $k, (ConvertTo-GuiLiteral $v)))
    }
    $line = $parts -join ' '
    if ($Exclude -and $Exclude.Count -gt 0) { $line = '$global:ExcelToolsExclude = {0}; try {{ {1} }} finally {{ $global:ExcelToolsExclude = $null }}' -f (ConvertTo-GuiExcludeLiteral $Exclude), $line }
    return $line
}

# ---------------------------------------------------------------- 実行


function Start-GuiToolRun {
    #     ツールを別の実行空間で動かし始める（画面が固まらないように）。Write-Host・警告・エラー・進み具合は Receive-GuiToolRun で受け取る
    param([string] $ToolPath, $Arguments, $Exclude)
    $runspace = [runspacefactory]::CreateRunspace()
    # Excel を使うツールのため、Windows では STA にする
    if ($script:IsWindowsOs) { $runspace.ApartmentState = [System.Threading.ApartmentState]::STA }
    $runspace.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $runspace.Open()
    $ps = [powershell]::Create()
    $ps.Runspace = $runspace
    # Write-Host と警告は、出力に混ぜて受け取ってから Queue に分ける。実行空間の Streams で受け取ると、ツールが中で呼んだツールの
    # 出力を 6>$null・3>$null で捨てても届いてしまい、記録の欄に関係のない行（「1 ファイル中 1 ファイルで 607 件ヒット」など）が出る
    $queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
    $runner = {
        param($ToolPath, $Arguments, $Queue, $Exclude)
        $ErrorActionPreference = 'Stop'
        # フォルダの中で使わないことにしたもの（この実行空間だけの変数）
        if ($Exclude -and $Exclude.Count -gt 0) { $global:ExcelToolsExclude = $Exclude }
        filter Split-HostRecord {
            if ($_ -is [System.Management.Automation.InformationRecord] -or $_ -is [System.Management.Automation.WarningRecord]) { $Queue.Enqueue($_) }
            else { $_ }
        }
        # 失敗を exit 1 で知らせるツール（PDF にする）のため、終了コードも受け取る
        $global:LASTEXITCODE = 0
        $result = @(& $ToolPath @Arguments 3>&1 6>&1 | Split-HostRecord)
        $code = $global:LASTEXITCODE
        $text = ''
        if ($result.Count -gt 0) { $text = ($result | Select-Object -First 200 | Format-Table -AutoSize -Wrap | Out-String -Width 220).Trim() }
        [pscustomobject]@{ Count = $result.Count; Text = $text; ExitCode = [int]$code }
    }
    $splat = @{}
    foreach ($k in $Arguments.Keys) { $splat[$k] = $Arguments[$k] }
    [void]$ps.AddScript($runner.ToString()).AddArgument($ToolPath).AddArgument($splat).AddArgument($queue).AddArgument($Exclude)
    $handle = $ps.BeginInvoke()
    return [pscustomobject]@{
        PowerShell = $ps; Runspace = $runspace; Handle = $handle; Started = (Get-Date)
        Queue = $queue; ErrorIndex = 0; Stopping = $false; Done = $false
    }
}

function ConvertTo-GuiRunMessage {
    #     Write-Host・Write-Information・警告の記録を、記録の欄の 1 行にする
    param($Record)
    if ($Record -is [System.Management.Automation.WarningRecord]) {
        return [pscustomobject]@{ Kind = '警告'; Text = ('警告: ' + $Record.Message); Color = 'DarkYellow'; NoNewLine = $false }
    }
    $data = $Record.MessageData
    if ($data -is [System.Management.Automation.HostInformationMessage]) {
        $color = ''
        if ($null -ne $data.ForegroundColor) { $color = [string]$data.ForegroundColor }
        return [pscustomobject]@{ Kind = '情報'; Text = [string]$data.Message; Color = $color; NoNewLine = [bool]$data.NoNewLine }
    }
    return [pscustomobject]@{ Kind = '情報'; Text = [string]$data; Color = ''; NoNewLine = $false }
}

function Receive-GuiToolRun {
    #     実行中のツールの新しい出力を受け取る。戻り値: Messages（Text・Kind（情報・警告・エラー）・Color・NoNewLine）・Progress・Completed・
    #     Succeeded・Summary（出力の件数と表）・Error
    param($Run)
    $messages = New-Object System.Collections.Generic.List[object]
    $streams = $Run.PowerShell.Streams
    $record = $null
    while ($Run.Queue.TryDequeue([ref]$record)) { $messages.Add((ConvertTo-GuiRunMessage $record)) }
    while ($Run.ErrorIndex -lt $streams.Error.Count) {
        $messages.Add([pscustomobject]@{ Kind = 'エラー'; Text = ('エラー: ' + $streams.Error[$Run.ErrorIndex].Exception.Message); Color = 'Red'; NoNewLine = $false })
        $Run.ErrorIndex++
    }
    $progress = $null
    if ($streams.Progress.Count -gt 0) {
        $last = $streams.Progress[$streams.Progress.Count - 1]
        $streams.Progress.Clear()
        $progress = [pscustomobject]@{ Activity = $last.Activity; Status = $last.StatusDescription; Percent = $last.PercentComplete; Completed = ($last.RecordType -eq 'Completed') }
    }
    $state = [pscustomobject]@{ Messages = $messages.ToArray(); Progress = $progress; Completed = $false; Succeeded = $false; Stopped = $false; Summary = $null; Error = $null; Seconds = ((Get-Date) - $Run.Started).TotalSeconds }
    if ($Run.Done -or -not $Run.Handle.IsCompleted) { return $state }
    $Run.Done = $true
    $state.Completed = $true
    try {
        $out = @($Run.PowerShell.EndInvoke($Run.Handle))
        $state.Summary = @($out | Where-Object { $_ -and $_.PSObject.Properties['Count'] -and $_.PSObject.Properties['Text'] })[0]
        $state.Succeeded = $true
        if ($state.Summary -and $state.Summary.ExitCode -ne 0) {
            $state.Succeeded = $false
            $state.Error = ('ツールが失敗を知らせました（終了コード {0}）。記録の欄の「失敗」の行を確かめてください' -f $state.Summary.ExitCode)
        }
    }
    catch {
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        if ($ex -is [System.Management.Automation.PipelineStoppedException] -or $Run.Stopping) { $state.Stopped = $true; $state.Error = '中止しました' }
        else {
            $err = $ex.Message
            if ($ex -is [System.Management.Automation.RuntimeException] -and $ex.ErrorRecord -and $ex.ErrorRecord.Exception) { $err = $ex.ErrorRecord.Exception.Message }
            $state.Error = $err
        }
    }
    finally {
        # 終わってから届いた出力も受け取る
        $rest = Receive-GuiToolRunTail $Run
        foreach ($m in $rest) { $messages.Add($m) }
        $state.Messages = $messages.ToArray()
        $Run.PowerShell.Dispose()
        $Run.Runspace.Dispose()
    }
    return $state
}

function Add-GuiNotice {
    #     受け取った行（Receive-GuiToolRun の Messages）のうち、知らせ（警告と黄色の行）を一覧に足す
    param($Notices, $Messages)
    $yellow = @($Messages | Where-Object { @('Yellow', 'DarkYellow') -contains $_.Color })
    if ($yellow.Count -eq 0) { return }
    Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -DisableNameChecking
    foreach ($m in $yellow) { Add-RunNotice $Notices ($m.Text -replace '^警告: ', '') $m.Color }
}

function Split-GuiLine {
    #     1 行を、幅（全角は 2）に収まるように区切る。英数字の続き（Word・ファイル名など）の途中では、なるべく区切らない
    param([string] $Text, [int] $Width)
    $start = 0
    $used = 0
    for ($i = 0; $i -lt $Text.Length; $i++) {
        $w = if ([int]$Text[$i] -lt 0x100) { 1 } else { 2 }
        if ($used + $w -gt $Width -and $i -gt $start) {
            $cut = $i
            while ($cut -gt $start -and $Text[$cut] -match '[!-~]' -and $Text[$cut - 1] -match '[!-~]') { $cut-- }
            if ($cut - $start -lt ($i - $start) / 2) { $cut = $i }
            $Text.Substring($start, $cut - $start)
            $start = $cut
            $i = $cut
            $used = 0
            $w = if ([int]$Text[$i] -lt 0x100) { 1 } else { 2 }
        }
        $used += $w
    }
    if ($start -lt $Text.Length) { $Text.Substring($start) }
}

function Format-GuiNotice {
    #     知らせを、記録の欄に出す行にする（折り返さない欄なので、長い文は区切る。多いときは最初の 10 件まで）
    param($Notices, [int] $Width = 100)
    $n = 0
    foreach ($text in $Notices) {
        $n++
        if ($n -gt 10) { '・ほか {0} 件（上の黄色の行を見てください）' -f ($Notices.Count - 10); break }
        $lines = New-Object System.Collections.Generic.List[string]
        foreach ($l in ($text -split "`n")) { foreach ($part in (Split-GuiLine $l $Width)) { $lines.Add($part) } }
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($i -ge 6) { '  …'; break }
            if ($i -eq 0) { '・' + $lines[$i] } else { '  ' + $lines[$i] }
        }
    }
}

function Get-GuiNoticeTarget {
    #     知らせを書き足す結果のファイル（今回の実行で書いた Excel と差分の画面）。できた Excel をそのまま資料に使う処理では、何も書き足さない
    param($Entry, $Arguments, [string] $ResultPath, [datetime] $Since)
    if (-not $Entry.NoticeSheet) { return }
    $paths = @($Entry.Output | Where-Object { $Arguments.Contains($_) } | ForEach-Object { [string]$Arguments[$_] }) + @($ResultPath)
    foreach ($p in ($paths | Where-Object { $_ } | Select-Object -Unique)) {
        if ((Test-Path -LiteralPath $p -PathType Leaf) -and (Get-Item -LiteralPath $p).LastWriteTime -ge $Since) { $p }
    }
}

function Receive-GuiToolRunTail {
    param($Run)
    $streams = $Run.PowerShell.Streams
    $list = New-Object System.Collections.Generic.List[object]
    $record = $null
    while ($Run.Queue.TryDequeue([ref]$record)) {
        $m = ConvertTo-GuiRunMessage $record
        $m.NoNewLine = $false
        $list.Add($m)
    }
    while ($Run.ErrorIndex -lt $streams.Error.Count) { $list.Add([pscustomobject]@{ Kind = 'エラー'; Text = ('エラー: ' + $streams.Error[$Run.ErrorIndex].Exception.Message); Color = 'Red'; NoNewLine = $false }); $Run.ErrorIndex++ }
    return $list.ToArray()
}

function Stop-GuiToolRun {
    #     実行中のツールを止める（止まったら Receive-GuiToolRun の Stopped になる）。WaitSeconds があれば、止まるまでその秒数まで待つ
    #     （画面を閉じるとき。ツールの後片付け（開いた Excel を閉じるなど）を終えさせる）。戻り値: 止まったら $true
    param($Run, [int] $WaitSeconds = 0)
    if ($Run.Done) { return $true }
    if (-not $Run.Stopping) {
        $Run.Stopping = $true
        [void]$Run.PowerShell.BeginStop($null, $null)
    }
    if ($WaitSeconds -le 0) { return $Run.Handle.IsCompleted }
    return $Run.Handle.AsyncWaitHandle.WaitOne([TimeSpan]::FromSeconds($WaitSeconds))
}

function Wait-GuiToolRun {
    #     ツールが終わるまで待ち、受け取った出力をまとめて返す（テストと、画面を使わない実行のため）
    param($Run, [int] $TimeoutSeconds = 600)
    $all = New-Object System.Collections.Generic.List[object]
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ($true) {
        $r = Receive-GuiToolRun $Run
        foreach ($m in $r.Messages) { $all.Add($m) }
        if ($r.Completed) { $r.Messages = $all.ToArray(); return $r }
        if ((Get-Date) -gt $deadline) { $null = Stop-GuiToolRun $Run; throw 'ツールが時間内に終わりませんでした' }
        Start-Sleep -Milliseconds 100
    }
}

function New-GuiConsoleScript {
    #     PowerShell の画面で実行するためのスクリプト（途中で入力が要るツール用）。引数を書き込んだ一時ファイルを作り、そのパスを返す
    param([string] $ToolPath, $Arguments, [string] $Title, [string] $Dir = (Join-Path ([System.IO.Path]::GetTempPath()) 'ExcelTools'), $Exclude)
    New-Item -ItemType Directory -Force -Path $Dir | Out-Null
    # 前に作ったスクリプトのうち、1 日より古いものは消す（たまらないように）
    Get-ChildItem -LiteralPath $Dir -Filter '実行_*.ps1' -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-1) } | Remove-Item -Force -ErrorAction SilentlyContinue
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('$ErrorActionPreference = ''Stop''')
    $lines.Add('try { $Host.UI.RawUI.WindowTitle = ' + (ConvertTo-GuiLiteral ('Excel ツール - ' + $Title)) + ' } catch { }')
    # 入れたツールなら、終わるまで更新で入れ替えないようにする（画面を先に閉じても動き続けるため）
    $lines.Add('try { Import-Module ' + (ConvertTo-GuiLiteral (Join-Path $PSScriptRoot 'ToolsInUse.psm1')) + ' -DisableNameChecking; $inUse = Enter-ToolsUse ' + (ConvertTo-GuiLiteral $PSScriptRoot) + ' } catch { }')
    $lines.Add('$arguments = @{}')
    foreach ($k in $Arguments.Keys) { $lines.Add(('$arguments[{0}] = {1}' -f (ConvertTo-GuiLiteral $k), (ConvertTo-GuiLiteral $Arguments[$k]))) }
    if ($Exclude -and $Exclude.Count -gt 0) { $lines.Add('$global:ExcelToolsExclude = ' + (ConvertTo-GuiExcludeLiteral $Exclude)) }
    $lines.Add('try { & ' + (ConvertTo-GuiLiteral $ToolPath) + ' @arguments | Out-Host }')
    $lines.Add('catch { Write-Host ''''; Write-Host (''エラー: '' + $_.Exception.Message) -ForegroundColor Red }')
    $lines.Add('Write-Host ''''')
    $lines.Add('$null = Read-Host ''Enter キーを押すと閉じます''')
    $path = Join-Path $Dir ('実行_{0}.ps1' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
    [System.IO.File]::WriteAllText($path, (($lines -join "`r`n") + "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    return $path
}

# ---------------------------------------------------------------- 入力の保存（次に開いたとき、前の入力を出す）


function Get-GuiSettingsPath {
    $base = $env:APPDATA
    if (-not $base) { $base = [Environment]::GetFolderPath('ApplicationData') }
    if (-not $base) { $base = [System.IO.Path]::GetTempPath() }
    return (Join-Path (Join-Path $base 'ExcelTools') '画面の設定.json')
}

function Enter-GuiSettingsLock {
    #     設定ファイルの読み書きを、開いている画面どうしで 1 つずつにする。戻り値は Exit-GuiSettingsLock に渡す（取れなければ $null。そのまま続ける）
    try {
        $mutex = New-Object System.Threading.Mutex($false, 'ExcelTools.GuiSettings')
        try { if ($mutex.WaitOne(5000)) { return $mutex } }
        catch [System.Threading.AbandonedMutexException] { return $mutex }
        $mutex.Dispose()
    }
    catch { }
    return $null
}

function Exit-GuiSettingsLock {
    param($Lock)
    if (-not $Lock) { return }
    try { $Lock.ReleaseMutex() } catch { }
    $Lock.Dispose()
}

function Get-GuiSavedValues {
    #     保存する形の入力（引数の名前の順。日付と空は除く）
    param([hashtable] $Values)
    $saved = [ordered]@{}
    foreach ($k in @($Values.Keys | Sort-Object)) {
        $v = $Values[$k]
        if ($v -is [datetime] -or $null -eq $v) { continue }
        $saved[$k] = $v
    }
    return $saved
}

function Get-GuiValuesText {
    #     入力が変わったかを比べるための文字
    param([hashtable] $Values)
    return (ConvertTo-Json -InputObject (Get-GuiSavedValues $Values) -Depth 6 -Compress)
}

function Read-GuiSettings {
    #     保存した入力を読む。戻り値: Tools（処理の Id → 引数の名前 → 値）・LastTool・Recent（最近実行した処理の Id）・OpenResult・ShowAdvanced・
    #     Window（画面の位置と大きさ「左,上,幅,高さ」。最大化なら末尾に「,max」）・Splitter（左の一覧の幅）・
    #     SeenChange（知らせた「変わったこと」のいちばん大きい番号。初めて使うときは $null、番号を覚える前の版で保存したものなら 0）。
    #     Base（読んだとき・最後に保存したときの値）・Touched（この画面で変えた処理）・RecentAdded（まだ保存していない、実行した処理）は、
    #     Save-GuiSettings が、ほかの画面の保存と合わせるのに使う
    param([string] $Path = (Get-GuiSettingsPath))
    $lock = Enter-GuiSettingsLock
    try { $settings = Read-GuiSettingsFile $Path } finally { Exit-GuiSettingsLock $lock }
    foreach ($n in $script:GuiSettingNames) { $settings.Base[$n] = [string]$settings.$n }
    foreach ($id in $settings.Tools.Keys) { $settings.Base['Tools/' + $id] = Get-GuiValuesText $settings.Tools[$id] }
    return $settings
}

# 画面ごとに 1 つの値を覚える設定（処理ごとの入力・最近実行した処理・知らせた番号は、別の合わせ方をする）
$script:GuiSettingNames = @('LastTool', 'Window', 'Splitter', 'OpenResult', 'ShowAdvanced')

function Read-GuiSettingsFile {
    #     設定ファイルを読む（Loaded は、読めたか）
    param([string] $Path)
    $settings = [pscustomobject]@{ Tools = @{}; LastTool = ''; Recent = @(); OpenResult = $true; ShowAdvanced = $false; Window = ''; Splitter = 0; SeenChange = $null; Loaded = $false; Base = @{}; Touched = @{}; RecentAdded = (New-Object System.Collections.Generic.List[string]) }
    if (-not (Test-Path -LiteralPath $Path)) { return $settings }
    try { $json = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json }
    catch { return $settings }
    if (-not $json) { return $settings }
    $settings.Loaded = $true
    $settings.SeenChange = 0
    if ([string]$json.SeenChange -match '^\d{1,9}$') { $settings.SeenChange = [int]$json.SeenChange }
    if ($json.LastTool) { $settings.LastTool = [string]$json.LastTool }
    if ($json.Recent) { $settings.Recent = @($json.Recent | ForEach-Object { [string]$_ } | Where-Object { $_ }) }
    if ($json.Window -and [string]$json.Window -match '^-?\d+,-?\d+,\d+,\d+(,max)?$') { $settings.Window = [string]$json.Window }
    if ($json.Splitter) { $settings.Splitter = [int]$json.Splitter }
    if ($null -ne $json.OpenResult) { $settings.OpenResult = [bool]$json.OpenResult }
    if ($null -ne $json.ShowAdvanced) { $settings.ShowAdvanced = [bool]$json.ShowAdvanced }
    if ($json.Tools) {
        foreach ($tp in $json.Tools.PSObject.Properties) {
            $values = @{}
            foreach ($vp in $tp.Value.PSObject.Properties) {
                $v = $vp.Value
                if ($v -is [array]) { $v = [string[]]@($v | ForEach-Object { [string]$_ }) }
                $values[$vp.Name] = $v
            }
            $settings.Tools[$tp.Name] = $values
        }
    }
    return $settings
}

function Save-GuiSettings {
    #     入力を保存する（結果の保存先と日付は保存しない。次は新しい名前・今日にする）。
    #     画面はいくつも開けるので、保存の直前にファイルを読み直し、この画面で変えたものだけを書く（変えていないものは、ほかの画面が保存した値のまま残す）。
    #     この画面でまだ変えていない処理の入力は、ほかの画面の値にそろえる（次に選んだときに出す）
    param($Settings, [string] $Path = (Get-GuiSettingsPath))
    $lock = Enter-GuiSettingsLock
    try {
        $disk = Read-GuiSettingsFile $Path
        $base = @{}
        $merged = @{}
        foreach ($n in $script:GuiSettingNames) {
            $base[$n] = [string]$Settings.$n
            $merged[$n] = $Settings.$n
            if ($disk.Loaded -and $Settings.Base[$n] -ceq $base[$n]) { $merged[$n] = $disk.$n }
        }
        $recent = [pscustomobject]@{ Recent = $disk.Recent; RecentAdded = (New-Object System.Collections.Generic.List[string]) }
        if (-not $disk.Loaded) { $recent.Recent = $Settings.Recent }
        else { foreach ($id in $Settings.RecentAdded) { Add-GuiRecent $recent $id } }
        $tools = [ordered]@{}
        foreach ($id in @(@($Settings.Tools.Keys) + @($disk.Tools.Keys) | Sort-Object -Unique)) {
            $values = $Settings.Tools[$id]
            if ($values) {
                $base['Tools/' + $id] = Get-GuiValuesText $values
                if ($Settings.Base['Tools/' + $id] -cne $base['Tools/' + $id]) { $Settings.Touched[$id] = $true }
                elseif ($disk.Tools.ContainsKey($id)) { $values = $null }
            }
            if (-not $values) {
                $values = $disk.Tools[$id]
                if (-not $Settings.Touched[$id]) { $Settings.Tools[$id] = $values; $base['Tools/' + $id] = Get-GuiValuesText $values }
            }
            $tools[$id] = Get-GuiSavedValues $values
        }
        $seen = [Math]::Max([int]$Settings.SeenChange, [int]$disk.SeenChange)
        $json = [ordered]@{ LastTool = $merged.LastTool; Recent = @($recent.Recent); Window = [string]$merged.Window; Splitter = [int]$merged.Splitter; OpenResult = [bool]$merged.OpenResult; ShowAdvanced = [bool]$merged.ShowAdvanced; SeenChange = $seen; Tools = $tools } | ConvertTo-Json -Depth 6
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Path) | Out-Null
        [System.IO.File]::WriteAllText($Path, $json, (New-Object System.Text.UTF8Encoding($false)))
        # 書けたときだけ、保存した値として覚える（書けなければ、次の保存でもう一度書く）
        $Settings.Base = $base
        $Settings.Recent = @($recent.Recent)
        $Settings.RecentAdded.Clear()
    }
    finally { Exit-GuiSettingsLock $lock }
}

function Add-GuiRecent {
    #     最近実行した処理の一覧の先頭に足す（同じものは前から除き、5 つまで）
    param($Settings, [string] $Id, [int] $Max = 5)
    $Settings.Recent = @(@($Id) + @($Settings.Recent | Where-Object { $_ -and $_ -ne $Id }) | Select-Object -First $Max)
    $Settings.RecentAdded.Add($Id)
}

function Get-GuiValuesToSave {
    #     保存する入力（結果の保存先・日付・試しに実行・その回だけの入力（Once）などを除く）
    param($Entry, $Fields, [hashtable] $Values)
    $keep = @{}
    foreach ($f in $Fields) {
        if ($Entry.Output -contains $f.Name -or $Entry.Once -contains $f.Name -or $f.Kind -eq 'Date') { continue }
        $v = $Values[$f.Name]
        if ($null -eq $v) { continue }
        $keep[$f.Name] = $v
        foreach ($k in $script:ListKey, $script:SkipKey) { if ($Values.ContainsKey($f.Name + $k)) { $keep[$f.Name + $k] = $Values[$f.Name + $k] } }
    }
    return $keep
}

# ---------------------------------------------------------------- 変わったことの知らせ（ツールが新しくなったとき、1 回だけ）


function Get-GuiChanges {
    #     変わったこと（gui\変わったこと.psd1）を新しい順に読む。戻り値: No・Date・Text（処理の名前を前に付けた文）。
    #     知らせのために画面が開けなくならないよう、ファイルが無い・読めないときは何も返さない
    param($Catalog, [string] $Path = (Join-Path (Join-Path $PSScriptRoot 'gui') '変わったこと.psd1'))
    if (-not (Test-Path -LiteralPath $Path)) { return }
    try { $data = Import-PowerShellDataFile -LiteralPath $Path -ErrorAction Stop } catch { return }
    foreach ($c in @($data.Changes | Where-Object { $_ -and $_.No -is [int] -and $_.Text } | Sort-Object { $_.No } -Descending)) {
        $text = [string]$c.Text
        $entry = @($Catalog.Tools | Where-Object { $c.Tool -and $_.Id -eq $c.Tool })[0]
        if ($entry) { $text = '「{0}」: {1}' -f $entry.Label, $text }
        [pscustomobject]@{ No = $c.No; Date = [string]$c.Date; Text = $text }
    }
}

function Select-GuiNewChanges {
    #     まだ知らせていない変わったこと。Seen は Read-GuiSettings の SeenChange（$null なら初めて使う人なので、知らせない）
    param($Changes, $Seen)
    if ($null -eq $Seen) { return }
    $Changes | Where-Object { $_ -and $_.No -gt $Seen }
}

function Format-GuiNews {
    #     画面の上に出す、まだ知らせていない変わったことの文（Max 件まで。残りは件数だけ）
    param($Changes, [int] $Max = 3)
    $all = @($Changes)
    $lines = @($all | Select-Object -First $Max | ForEach-Object { '・' + $_.Text })
    if ($all.Count -gt $Max) { $lines += 'ほか {0} 件は、左下の「変わったこと」で見られます。' -f ($all.Count - $Max) }
    return ($lines -join "`n")
}

function Format-GuiChanges {
    #     変わったことの一覧（日付ごと）
    param($Changes)
    $out = New-Object System.Collections.Generic.List[string]
    $date = $null
    foreach ($c in @($Changes)) {
        if ($c.Date -ne $date) {
            if ($out.Count -gt 0) { $out.Add('') }
            $out.Add($c.Date)
            $date = $c.Date
        }
        $out.Add('・' + $c.Text)
    }
    return ($out -join "`n")
}

# ---------------------------------------------------------------- 問い合わせ用の内容（「問い合わせ用にコピー」）


$script:GuiHint = '左で、やりたいことを選んでください。ファイルやフォルダは、エクスプローラーからこの画面にドラッグ＆ドロップでも入れられます。'

function Get-GuiToolsVersion {
    #     ツールの版（いちばん新しいスクリプトの更新日時と、中身から作った 8 桁の目印）。同じ版なら、どの PC でも同じ目印になる
    param([string] $ToolsDir = $PSScriptRoot)
    $root = (Get-Item -LiteralPath $ToolsDir).FullName.TrimEnd('\', '/')
    $files = @{}
    foreach ($f in @(Get-ChildItem -LiteralPath $root -Recurse -File)) {
        if (@('.ps1', '.psm1', '.psd1', '.cmd') -contains $f.Extension) { $files[$f.FullName.Substring($root.Length + 1).Replace('\', '/')] = $f }
    }
    if ($files.Count -eq 0) { return '分かりません' }
    # 並べ方が地域の設定で変わらないようにする
    $names = [string[]]@($files.Keys)
    [Array]::Sort($names, [StringComparer]::Ordinal)
    $newest = [datetime]::MinValue
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        foreach ($name in $names) {
            if ($files[$name].LastWriteTime -gt $newest) { $newest = $files[$name].LastWriteTime }
            foreach ($bytes in @(, [System.Text.Encoding]::UTF8.GetBytes($name + "`n")) + @(, [System.IO.File]::ReadAllBytes($files[$name].FullName))) { [void]$sha.TransformBlock($bytes, 0, $bytes.Length, $null, 0) }
        }
        [void]$sha.TransformFinalBlock((New-Object byte[] 0), 0, 0)
        $mark = -join ($sha.Hash | Select-Object -First 4 | ForEach-Object { $_.ToString('x2') })
    }
    finally { $sha.Dispose() }
    return ('{0}（{1}）' -f $newest.ToString('yyyy/MM/dd HH:mm', [System.Globalization.CultureInfo]::InvariantCulture), $mark)
}

function Get-GuiInstallText {
    #     ツールの置き場所。Install-ExcelTools.ps1 で入れたものなら、配布元と、更新を最後に確かめた日時も書く（配布元は見に行かない）
    param([string] $ToolsDir = $PSScriptRoot)
    $path = Join-Path (Split-Path -Parent $ToolsDir) 'install.json'
    if (-not (Test-Path -LiteralPath $path)) { return ('フォルダから直接（{0}）' -f $ToolsDir) }
    try { $info = Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json } catch { return ('この PC に入れたもの（install.json を読めません: {0}）' -f $path) }
    # PowerShell 7 の ConvertFrom-Json は、日時の文字を日時にする
    $checked = [datetime]::MinValue
    if ($info.LastCheck -is [datetime]) { $checked = $info.LastCheck }
    elseif ($info.LastCheck) { try { $checked = [datetime]::ParseExact([string]$info.LastCheck, 'yyyy-MM-ddTHH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture) } catch { } }
    $text = 'この PC に入れたもの（配布元: {0}' -f $info.Source
    if ($checked -gt [datetime]::MinValue) { $text += '、更新を確かめた日時: {0}' -f $checked.ToString('yyyy/MM/dd HH:mm', [System.Globalization.CultureInfo]::InvariantCulture) }
    if (-not $info.Fingerprint) { $text += '、写せていないファイルあり' }
    return ($text + '）')
}

function Get-GuiEnvironmentText {
    #     Windows・PowerShell・Excel の版
    $excel = 'Excel は見つかりません'
    if ($script:IsWindowsOs) {
        foreach ($hive in 'HKCU', 'HKLM') {
            try {
                $exe = (Get-ItemProperty -LiteralPath ('{0}:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe' -f $hive) -ErrorAction Stop).'(default)'
                $excel = 'Excel ' + (Get-Item -LiteralPath $exe.Trim('"') -ErrorAction Stop).VersionInfo.ProductVersion
                break
            }
            catch { }
        }
    }
    return ('{0} / PowerShell {1} / {2}' -f [Environment]::OSVersion.VersionString, $PSVersionTable.PSVersion, $excel)
}

function Format-GuiInputLines {
    #     入力欄に入れた内容（「・欄の名前: 値」。空の欄は書かない）。最初からチェックの付いている欄は、外したときだけ書く
    param($Fields, $Values)
    foreach ($f in $Fields) {
        $v = $Values[$f.Name]
        if ($f.Kind -eq 'Switch') {
            if ($v -and -not $f.Default) { '・{0}: チェックあり' -f $f.Label }
            elseif (-not $v -and $f.Default) { '・{0}: チェックなし' -f $f.Label }
            continue
        }
        $all = @($Values[$f.Name + $script:ListKey] | Where-Object { $_ })
        if ((Test-GuiEmpty $v) -and $all.Count -eq 0) { continue }
        $items = @($v | Where-Object { -not (Test-GuiEmpty $_) } | ForEach-Object { if ($_ -is [datetime]) { $_.ToString('yyyy/MM/dd', [System.Globalization.CultureInfo]::InvariantCulture) } else { ([string]$_).Trim() } })
        $text = @($items | Select-Object -First 5) -join '、'
        if ($text.Length -gt 500) { $text = $text.Substring(0, 500) + '…' }
        if ($items.Count -gt 5) { $text += '、ほか {0} 件' -f ($items.Count - 5) }
        if ($all.Count -gt $items.Count) { $text = '{0}（ほかに、チェックを外したもの {1} 件）' -f $(if ($text) { $text } else { 'なし' }), ($all.Count - $items.Count) }
        '・{0}: {1}' -f $f.Label, $text
        foreach ($l in @(Format-GuiSkipLines $Values[$f.Name + $script:SkipKey])) { '　' + $l }
    }
}

function Select-GuiLogTail {
    #     記録の欄の文字から、最後の実行の分（Header の行から後ろ。無ければ全部）を取り出す。
    #     長いときは後ろを残す（エラーは最後に出るため）。1 行目（処理の名前）は残す
    param([string] $Text, [string] $Header, [int] $MaxLines = 80, [int] $MaxLength = 6000)
    $lines = @($Text -split '\r?\n' | Where-Object { $_ -ne $script:GuiHint } | ForEach-Object { $l = $_.TrimEnd(); if ($l.Length -gt 300) { $l = $l.Substring(0, 300) + '…' }; $l })
    $start = 0
    if ($Header) { for ($i = $lines.Count - 1; $i -ge 0; $i--) { if ($lines[$i] -eq $Header) { $start = $i; break } } }
    $end = $lines.Count - 1
    while ($end -ge $start -and -not $lines[$end]) { $end-- }
    while ($start -le $end -and -not $lines[$start]) { $start++ }
    if ($end -lt $start) { return '' }
    $length = $lines[$start].Length
    $from = $end + 1
    while ($from - 1 -gt $start -and $end - $from + 2 -lt $MaxLines -and $length + $lines[$from - 1].Length + 1 -le $MaxLength) { $from--; $length += $lines[$from].Length + 1 }
    $out = @($lines[$start])
    if ($from - $start -gt 1) { $out += '（途中の {0} 行は省きました）' -f ($from - $start - 1) }
    if ($from -le $end) { $out += $lines[$from..$end] }
    return ($out -join "`r`n")
}

function Format-GuiSupportText {
    #     問い合わせ用の内容。Info: Label・Id・LastRun・Errors・Version・Install・Environment・Time・Inputs・Log
    param($Info)
    $out = New-Object System.Collections.Generic.List[string]
    $out.Add('【Excel ツールの問い合わせ】')
    $out.Add('困っていること: （ここに書いてください）')
    $out.Add('')
    $out.Add(('選んでいる処理: {0}（{1}）' -f $Info.Label, $Info.Id))
    $out.Add('最後の実行: {0}' -f $Info.LastRun)
    foreach ($e in @($Info.Errors)) { if ($e) { $out.Add('入力の誤り: {0}' -f $e) } }
    $out.Add('')
    $out.Add('入れた内容:')
    $inputs = @($Info.Inputs | Where-Object { $_ })
    if ($inputs.Count -eq 0) { $inputs = @('（空のまま）') }
    foreach ($l in $inputs) { $out.Add($l) }
    $out.Add('')
    $out.Add('ツールの版: {0}' -f $Info.Version)
    $out.Add('置き場所: {0}' -f $Info.Install)
    $out.Add('PC: {0}' -f $Info.Environment)
    $out.Add('コピーした日時: {0}' -f $Info.Time.ToString('yyyy/MM/dd HH:mm', [System.Globalization.CultureInfo]::InvariantCulture))
    $out.Add('')
    $out.Add('記録:')
    if ($Info.Log) { $out.Add($Info.Log) } else { $out.Add('（ありません）') }
    return ($out -join "`r`n")
}

# ---------------------------------------------------------------- 画面（Windows Forms。Windows でだけ使う）
#     画面の状態は $script:Gui に置く（イベントの処理はこのモジュールの中で動くので、$script: で同じものを見る）


$script:GuiLogHeight = 190   # 記録の欄の高さ

function New-GuiWindow {
    #     画面を作る（表示はしない。Start-ExcelTools.ps1 が表示する）。Path は最初のパスの欄に入れるファイル・フォルダ（「送る」から）、
    #     Tool は最初に選ぶ処理の Id。Quiet はテスト用（メッセージの画面を出さず、確認には QuietAnswer で答え、結果を開かない）
    param([string[]] $Path, [string] $Tool, [string] $SettingsPath = (Get-GuiSettingsPath), [string] $CatalogPath, [switch] $Quiet)
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    $catalogArgs = @{}
    if ($CatalogPath) { $catalogArgs['Path'] = $CatalogPath }
    $s = @{
        Catalog = (Get-GuiCatalog @catalogArgs); SettingsPath = $SettingsPath; Settings = (Read-GuiSettings $SettingsPath)
        InitialPaths = @($Path | Where-Object { $_ }); Bindings = (New-Object System.Collections.Generic.List[object]); WrapLabels = (New-Object System.Collections.Generic.List[object])
        Entry = $null; ShownText = ''; Run = $null; RunArguments = $null; RunExclude = $null; LastPick = $null; ResultPath = $null; ResultDir = $null; LastState = $null; LastErrors = @(); LastMessage = ''; LastConsoleScript = $null; AutoOutputs = @{}; LastRun = $null; LastSupport = ''; LastBackupDir = ''; LastResults = @{}
        Quiet = [bool]$Quiet; QuietAnswer = $true; CanDrop = ([System.Threading.Thread]::CurrentThread.GetApartmentState() -eq [System.Threading.ApartmentState]::STA)
    }
    $script:Gui = $s
    $s.Changes = @(Get-GuiChanges $s.Catalog)
    $s.News = @(Select-GuiNewChanges $s.Changes $s.Settings.SeenChange)
    $font = [System.Drawing.SystemFonts]::MessageBoxFont

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Excel ツール'
    $form.Font = $font
    $form.Size = New-Object System.Drawing.Size(1120, 800)
    $form.MinimumSize = New-Object System.Drawing.Size(880, 620)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $s.Form = $form
    Restore-GuiWindowBounds
    $s.ToolTip = New-Object System.Windows.Forms.ToolTip
    $s.ToolTip.AutoPopDelay = 20000

    $split = New-Object System.Windows.Forms.SplitContainer
    $split.Dock = [System.Windows.Forms.DockStyle]::Fill
    $split.FixedPanel = [System.Windows.Forms.FixedPanel]::Panel1
    $form.Controls.Add($split)
    $s.Split = $split
    try { $split.SplitterDistance = 300 } catch { }

    # ---- 左: やりたいことの一覧
    $left = New-Object System.Windows.Forms.TableLayoutPanel
    $left.Dock = [System.Windows.Forms.DockStyle]::Fill
    $left.ColumnCount = 1
    $left.RowCount = 4
    [void]$left.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    [void]$left.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    [void]$left.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$left.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    $split.Panel1.Controls.Add($left)
    $findLabel = New-Object System.Windows.Forms.Label
    $findLabel.Text = 'やりたいことを探す（例: 差分・提出）'
    $findLabel.AutoSize = $true
    $findLabel.Margin = New-Object System.Windows.Forms.Padding(6, 8, 6, 2)
    $left.Controls.Add($findLabel, 0, 0)
    $find = New-Object System.Windows.Forms.TextBox
    $find.Dock = [System.Windows.Forms.DockStyle]::Fill
    $find.Margin = New-Object System.Windows.Forms.Padding(6, 2, 6, 6)
    $left.Controls.Add($find, 0, 1)
    $s.Find = $find
    $tree = New-Object System.Windows.Forms.TreeView
    $tree.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tree.HideSelection = $false
    $tree.ShowNodeToolTips = $true
    $tree.ItemHeight = [int]($font.Height * 1.6)
    $tree.Margin = New-Object System.Windows.Forms.Padding(6, 0, 6, 6)
    $left.Controls.Add($tree, 0, 2)
    $s.Tree = $tree
    if ($s.Changes.Count -gt 0) {
        $link = New-Object System.Windows.Forms.LinkLabel
        $link.Text = '変わったこと'
        $link.AutoSize = $true
        $link.Margin = New-Object System.Windows.Forms.Padding(6, 0, 6, 8)
        $s.ToolTip.SetToolTip($link, 'ツールの変わったことを、新しい順に見ます')
        $link.Add_LinkClicked({ Invoke-GuiSafe { Show-GuiChanges } })
        $left.Controls.Add($link, 0, 3)
        $s.ChangesLink = $link
    }

    # ---- 右: 選んだ処理の説明・入力欄・実行・記録
    $right = New-Object System.Windows.Forms.TableLayoutPanel
    $right.Dock = [System.Windows.Forms.DockStyle]::Fill
    $right.ColumnCount = 1
    # 幅を決めておかないと、窓を小さくしたときに中身の幅のまま残り、右端が切れる
    [void]$right.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $right.RowCount = 7
    $right.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
    foreach ($style in @('AutoSize', 'AutoSize', 'Percent', 'AutoSize', 'AutoSize', 'Absolute', 'AutoSize')) {
        if ($style -eq 'Percent') { [void]$right.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100))) }
        elseif ($style -eq 'Absolute') { [void]$right.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, $script:GuiLogHeight))) }
        else { [void]$right.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize))) }
    }
    $split.Panel2.Controls.Add($right)
    $s.Right = $right

    $title = New-Object System.Windows.Forms.Label
    $title.AutoSize = $true
    $title.Font = New-Object System.Drawing.Font($font.FontFamily, ($font.Size + 4), [System.Drawing.FontStyle]::Bold)
    $title.Margin = New-Object System.Windows.Forms.Padding(0, 6, 0, 4)
    $right.Controls.Add($title, 0, 0)
    $s.Title = $title
    $summary = New-Object System.Windows.Forms.Label
    $summary.AutoSize = $true
    # 右側の幅いっぱいに置き、入らなければ折り返す
    $summary.Dock = [System.Windows.Forms.DockStyle]::Fill
    $summary.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)
    $right.Controls.Add($summary, 0, 1)
    $s.Summary = $summary

    $host1 = New-Object System.Windows.Forms.Panel
    $host1.Dock = [System.Windows.Forms.DockStyle]::Fill
    $host1.AutoScroll = $true
    $host1.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $right.Controls.Add($host1, 0, 2)
    $s.FieldsHost = $host1
    $table = New-Object System.Windows.Forms.TableLayoutPanel
    $table.Dock = [System.Windows.Forms.DockStyle]::Top
    $table.AutoSize = $true
    $table.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $table.ColumnCount = 2
    $table.Padding = New-Object System.Windows.Forms.Padding(4)
    [void]$table.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 240)))
    [void]$table.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $host1.Controls.Add($table)
    $s.Fields = $table

    $options = New-Object System.Windows.Forms.FlowLayoutPanel
    $options.AutoSize = $true
    $options.Dock = [System.Windows.Forms.DockStyle]::Fill
    $options.Margin = New-Object System.Windows.Forms.Padding(0, 6, 0, 0)
    $right.Controls.Add($options, 0, 3)
    $s.ShowAdvanced = New-GuiCheckBox '詳細な設定も表示する' $s.Settings.ShowAdvanced
    $s.WhatIf = New-GuiCheckBox '試しに実行（ファイルを書き換えない）' $true
    $s.OpenResult = New-GuiCheckBox '終わったら結果を開く' $s.Settings.OpenResult
    $s.ImageButton = New-GuiButton 'イメージ図'
    $s.HelpButton = New-GuiButton 'ツールの説明'
    $s.CopyButton = New-GuiButton 'コマンドをコピー'
    foreach ($c in @($s.ShowAdvanced, $s.WhatIf, $s.OpenResult, $s.ImageButton, $s.HelpButton, $s.CopyButton)) { $options.Controls.Add($c) }
    $s.ToolTip.SetToolTip($s.ImageButton, '実行するとどうなるかを、図で見ます')
    $s.ToolTip.SetToolTip($s.CopyButton, '同じことをする PowerShell のコマンドをクリップボードに写します（くり返し使うときや、ほかの人に伝えるときに）')

    $runRow = New-Object System.Windows.Forms.FlowLayoutPanel
    $runRow.AutoSize = $true
    $runRow.Dock = [System.Windows.Forms.DockStyle]::Fill
    $right.Controls.Add($runRow, 0, 4)
    $s.RunButton = New-GuiButton '実行'
    $s.RunButton.Font = New-Object System.Drawing.Font($font.FontFamily, ($font.Size + 2), [System.Drawing.FontStyle]::Bold)
    $s.RunButton.MinimumSize = New-Object System.Drawing.Size(140, 36)
    $s.StopButton = New-GuiButton '中止'
    $s.StopButton.Enabled = $false
    $s.StopButton.MinimumSize = New-Object System.Drawing.Size(80, 36)
    $s.Progress = New-Object System.Windows.Forms.ProgressBar
    $s.Progress.Size = New-Object System.Drawing.Size(260, 22)
    $s.Progress.Margin = New-Object System.Windows.Forms.Padding(12, 10, 6, 0)
    $s.Status = New-Object System.Windows.Forms.Label
    $s.Status.AutoSize = $true
    $s.Status.Margin = New-Object System.Windows.Forms.Padding(6, 12, 0, 0)
    foreach ($c in @($s.RunButton, $s.StopButton, $s.Progress, $s.Status)) { $runRow.Controls.Add($c) }
    $form.AcceptButton = $s.RunButton

    $log = New-Object System.Windows.Forms.RichTextBox
    $log.Dock = [System.Windows.Forms.DockStyle]::Fill
    $log.ReadOnly = $true
    $log.BackColor = [System.Drawing.SystemColors]::Window
    $log.WordWrap = $false
    $log.Font = New-Object System.Drawing.Font([System.Drawing.FontFamily]::GenericMonospace, $font.Size)
    $log.DetectUrls = $false
    $right.Controls.Add($log, 0, 5)
    $s.Log = $log

    $resultRow = New-Object System.Windows.Forms.FlowLayoutPanel
    $resultRow.AutoSize = $true
    $resultRow.Dock = [System.Windows.Forms.DockStyle]::Fill
    $right.Controls.Add($resultRow, 0, 6)
    $s.OpenButton = New-GuiButton '結果を開く'
    $s.FolderButton = New-GuiButton '保存先のフォルダを開く'
    $s.OpenButton.Enabled = $false
    $s.FolderButton.Enabled = $false
    $s.SupportButton = New-GuiButton '問い合わせ用にコピー'
    $s.ToolTip.SetToolTip($s.SupportButton, '選んだ処理・入れた内容・ツールの版・記録（エラーの文も）をまとめて写します。Teams やメールに貼り付けて送れます')
    $s.ResultLabel = New-Object System.Windows.Forms.Label
    $s.ResultLabel.AutoSize = $true
    $s.ResultLabel.Margin = New-Object System.Windows.Forms.Padding(6, 8, 0, 0)
    foreach ($c in @($s.OpenButton, $s.FolderButton, $s.SupportButton, $s.ResultLabel)) { $resultRow.Controls.Add($c) }

    $s.Timer = New-Object System.Windows.Forms.Timer
    $s.Timer.Interval = 200

    # ---- イベント（エラーは記録の欄とメッセージで知らせ、画面は続ける）
    $tree.Add_AfterSelect({ if ($_.Node -and $_.Node.Tag) { $id = $_.Node.Tag.Id; Invoke-GuiSafe { Select-GuiTool $id } } })
    $find.Add_TextChanged({ Invoke-GuiSafe { Update-GuiTree $script:Gui.Find.Text } })
    # 左（探す欄・一覧）では Enter で実行しない。探す欄の Enter は見つかった処理を選び、一覧の Enter は入力欄に移る
    foreach ($c in @($find, $tree)) {
        $c.Add_Enter({ $script:Gui.Form.AcceptButton = $null })
        $c.Add_Leave({ $script:Gui.Form.AcceptButton = $script:Gui.RunButton })
    }
    $find.Add_KeyDown({ $e = $_; Invoke-GuiSafe { Invoke-GuiFindKey $e } })
    $tree.Add_KeyDown({ if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) { $_.SuppressKeyPress = $true; Invoke-GuiSafe { Enter-GuiFirstField } } })
    $s.ShowAdvanced.Add_CheckedChanged({ Invoke-GuiSafe { Update-GuiAdvanced } })
    $s.RunButton.Add_Click({ Invoke-GuiSafe { Invoke-GuiRun } })
    $s.StopButton.Add_Click({ if ($script:Gui.Run) { $null = Stop-GuiToolRun $script:Gui.Run; Write-GuiLog '中止しています…' 'DarkYellow' } })
    $s.Timer.Add_Tick({ Update-GuiRun })
    $s.OpenButton.Add_Click({ if ($script:Gui.ResultPath) { Open-GuiPath $script:Gui.ResultPath } })
    $s.FolderButton.Add_Click({ if ($script:Gui.ResultDir) { Open-GuiPath $script:Gui.ResultDir } })
    $s.ImageButton.Add_Click({ Invoke-GuiSafe { Show-GuiToolHelp -Image } })
    $s.HelpButton.Add_Click({ Invoke-GuiSafe { Show-GuiToolHelp } })
    $s.CopyButton.Add_Click({ Invoke-GuiSafe { Copy-GuiCommand } })
    $s.SupportButton.Add_Click({ Invoke-GuiSafe { Copy-GuiSupport } })
    $host1.Add_Resize({ Update-GuiWrap })
    $form.Add_Load({ $d = 300; if ($script:Gui.Settings.Splitter -ge 150) { $d = $script:Gui.Settings.Splitter }; try { $script:Gui.Split.SplitterDistance = $d } catch { } })
    $form.Add_FormClosing({ Close-GuiWindow $_ })
    if ($s.CanDrop) {
        # ファイル・フォルダを画面のどこに落としても、空いているパスの欄に入れる
        foreach ($c in @($form, $host1, $table, $log, $tree)) { Enable-GuiDrop $c $null }
    }

    if ($s.News.Count -gt 0) { Add-GuiNewsBar }
    # 知らせるのは 1 回だけ（閉じるときに設定に残す）。前の版に戻して開いても、番号は小さくしない
    if ($s.Changes.Count -gt 0) { $s.Settings.SeenChange = [Math]::Max([int]$s.Settings.SeenChange, $s.Changes[0].No) }

    Write-GuiLog $script:GuiHint 'Gray'
    Update-GuiTree ''
    $first = $Tool
    if (-not $first) { $first = $s.Settings.LastTool }
    if (-not $first -or @($s.Catalog.Tools | Where-Object Id -eq $first).Count -eq 0) { $first = $s.Catalog.Tools[0].Id }
    Select-GuiTool $first
    Update-GuiWrap
    return $form
}

function Invoke-GuiSafe {
    #     画面の操作を動かし、エラーは記録の欄とメッセージで知らせる（画面は閉じない）
    param([scriptblock] $Action)
    try { & $Action }
    catch {
        Write-GuiLog ('エラー: ' + $_.Exception.Message) 'Red'
        [void](Show-GuiMessage ('エラー: ' + $_.Exception.Message) -Warning)
    }
}

function Get-GuiState {
    #     画面の状態（テスト用）
    return $script:Gui
}

function New-GuiButton {
    param([string] $Text)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.AutoSize = $true
    $b.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $b.Padding = New-Object System.Windows.Forms.Padding(6, 2, 6, 2)
    return $b
}

function New-GuiCheckBox {
    param([string] $Text, [bool] $Checked)
    $c = New-Object System.Windows.Forms.CheckBox
    $c.Text = $Text
    $c.AutoSize = $true
    $c.Checked = $Checked
    $c.Margin = New-Object System.Windows.Forms.Padding(3, 6, 12, 3)
    return $c
}

function Update-GuiTree {
    #     やりたいことの一覧（担当者向け・管理者向け → 分類 → 処理）。Filter があれば、それを含む処理だけ
    param([string] $Filter)
    $s = $script:Gui
    $tree = $s.Tree
    $entries = @($s.Catalog.Tools)
    if ($Filter -and $Filter.Trim()) { $entries = @(Find-GuiTool $s.Catalog $Filter) }
    $tree.BeginUpdate()
    try {
        $tree.Nodes.Clear()
        # 最近実行したもの（絞り込んでいないとき）
        $recent = @($s.Settings.Recent | ForEach-Object { $id = $_; @($s.Catalog.Tools | Where-Object Id -eq $id)[0] } | Where-Object { $_ })
        if (-not ($Filter -and $Filter.Trim()) -and $recent.Count -gt 0) {
            $root = New-Object System.Windows.Forms.TreeNode('最近使ったもの')
            foreach ($t in $recent) {
                $n = New-Object System.Windows.Forms.TreeNode($t.Label)
                $n.Tag = $t
                $n.ToolTipText = $t.Summary
                [void]$root.Nodes.Add($n)
            }
            [void]$tree.Nodes.Add($root)
            $root.Expand()
        }
        foreach ($for in @('担当者', '管理者')) {
            $root = New-Object System.Windows.Forms.TreeNode(($for + '向け'))
            foreach ($g in @($s.Catalog.Groups | Where-Object For -eq $for)) {
                $items = @($entries | Where-Object Group -eq $g.Name)
                if ($items.Count -eq 0) { continue }
                $gn = New-Object System.Windows.Forms.TreeNode($g.Name)
                foreach ($t in $items) {
                    $n = New-Object System.Windows.Forms.TreeNode($t.Label)
                    $n.Tag = $t
                    $n.ToolTipText = $t.Summary
                    [void]$gn.Nodes.Add($n)
                }
                [void]$root.Nodes.Add($gn)
            }
            if ($root.Nodes.Count -eq 0) { continue }
            [void]$tree.Nodes.Add($root)
            if ($Filter -or $for -eq '担当者') { $root.ExpandAll() }
        }
    }
    finally { $tree.EndUpdate() }
    Select-GuiTreeNode
}

function Invoke-GuiFindKey {
    #     探す欄のキー: Enter は見つかった処理を選んで最初の入力欄に移り、↓ は一覧に移る
    param($KeyArgs)
    $s = $script:Gui
    if ($KeyArgs.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
        $KeyArgs.SuppressKeyPress = $true
        if (Select-GuiFound) { Enter-GuiFirstField }
    }
    elseif ($KeyArgs.KeyCode -eq [System.Windows.Forms.Keys]::Down) {
        $KeyArgs.Handled = $true
        [void]$s.Tree.Focus()
    }
}

function Select-GuiFound {
    #     探す欄の言葉で見つかった処理を選ぶ（選んでいる処理が見つかったものにあればそのまま、無ければ一覧の最初のもの）。戻り値: 選んだら $true
    $s = $script:Gui
    $text = $s.Find.Text
    if (-not ($text -and $text.Trim())) { return [bool]$s.Entry }
    $found = @(Find-GuiTool $s.Catalog $text | ForEach-Object { $_.Id })
    if ($found.Count -eq 0) { return $false }
    if ($s.Entry -and $found -contains $s.Entry.Id) { return $true }
    foreach ($root in $s.Tree.Nodes) {
        foreach ($g in $root.Nodes) {
            foreach ($n in $g.Nodes) {
                if ($n.Tag -and $found -contains $n.Tag.Id) { Select-GuiTool $n.Tag.Id; return $true }
            }
        }
    }
    Select-GuiTool $found[0]
    return $true
}

function Enter-GuiFirstField {
    #     最初の入力欄に移る
    $s = $script:Gui
    $first = @($s.Bindings | Where-Object { $_.Field.Main })[0]
    if (-not $first) { $first = @($s.Bindings)[0] }
    if ($first) { [void]$first.Input.Focus() } else { [void]$s.RunButton.Focus() }
}

function Select-GuiTreeNode {
    #     一覧の中で、選んでいる処理の行を選んだ状態にする（選び直しの処理は起こさない）
    $s = $script:Gui
    if (-not $s.Entry) { return }
    # 「最近使ったもの」の行を選んだときは、その行のままにする
    $current = $s.Tree.SelectedNode
    if ($current -and $current.Tag -and $current.Tag.Id -eq $s.Entry.Id) { return }
    foreach ($root in $s.Tree.Nodes) {
        foreach ($g in $root.Nodes) {
            foreach ($n in $g.Nodes) {
                if ($n.Tag -and $n.Tag.Id -eq $s.Entry.Id) {
                    if ($s.Tree.SelectedNode -ne $n) { $s.Selecting = $true; try { $n.EnsureVisible(); $s.Tree.SelectedNode = $n } finally { $s.Selecting = $false } }
                    return
                }
            }
        }
    }
}

function Select-GuiTool {
    #     処理を選び、入力欄を作り直す（前の処理の入力は保存する）
    param([string] $Id)
    $s = $script:Gui
    if ($s.Selecting) { return }
    $entry = @($s.Catalog.Tools | Where-Object Id -eq $Id)[0]
    if (-not $entry) { throw "処理が見つかりません: $Id" }
    if ($s.Entry -and $s.Entry.Id -eq $entry.Id -and $s.Bindings.Count -gt 0) { return }
    if ($s.Entry) { Save-GuiCurrentValues }
    $s.Entry = $entry
    $s.LastErrors = @()
    $s.Title.Text = $entry.Label
    $s.Summary.Text = $entry.Summary
    $fields = Get-GuiFields $entry
    $s.CurrentFields = $fields
    $table = $s.Fields
    $table.SuspendLayout()
    try {
        foreach ($c in @($table.Controls)) { $c.Dispose() }
        $table.Controls.Clear()
        $table.RowStyles.Clear()
        $table.RowCount = 0
        $s.Bindings.Clear()
        $s.WrapLabels.Clear()
        $advancedHeader = $null
        foreach ($f in $fields) {
            if (-not $f.Main -and -not $advancedHeader) {
                $advancedHeader = New-Object System.Windows.Forms.Label
                $advancedHeader.Text = '詳細な設定（空欄・選ばないままなら、ツールの既定のとおり）'
                $advancedHeader.AutoSize = $true
                $advancedHeader.Font = New-Object System.Drawing.Font($s.Form.Font, [System.Drawing.FontStyle]::Bold)
                $advancedHeader.Margin = New-Object System.Windows.Forms.Padding(3, 14, 3, 4)
                $row = Add-GuiTableRow
                $table.Controls.Add($advancedHeader, 0, $row)
                $table.SetColumnSpan($advancedHeader, 2)
                $s.AdvancedHeader = $advancedHeader
            }
            $s.Bindings.Add(@(New-GuiFieldControl $f)[-1])
        }
        if (-not $advancedHeader) { $s.AdvancedHeader = $null }
    }
    finally { $table.ResumeLayout() }

    # 入力: 保存した前の入力 → 既定 → 「送る」から渡されたパス（最初に実行するまで、どの処理を選んでも入れる）
    $saved = $s.Settings.Tools[$entry.Id]
    foreach ($b in $s.Bindings) {
        $v = $null
        if ($saved -and $saved.ContainsKey($b.Field.Name)) { $v = $saved[$b.Field.Name] }
        elseif ($null -ne $b.Field.Default) { $v = $b.Field.Default }
        if ($entry.LatestBackup -eq $b.Field.Name) { $latest = Get-GuiLatestBackup $s.LastBackupDir; if ($latest) { $v = $latest } }
        if ($entry.LatestResult.ContainsKey($b.Field.Name)) {
            $from = @($s.Catalog.Tools | Where-Object Id -eq $entry.LatestResult[$b.Field.Name])[0]
            $latest = Get-GuiLatestResult ([string]$s.LastResults[$from.Id]) $from.OutputName
            if ($latest) { $v = $latest }
        }
        if ($null -ne $v) { Set-GuiControlValue $b $v }
        # チェックを外した行も、前の並びのまま出す
        if ($saved -and $b.Input -is [System.Windows.Forms.ListView] -and $saved.ContainsKey($b.Field.Name + $script:ListKey)) { Set-GuiListPaths $b.Input $saved[$b.Field.Name + $script:ListKey] $v }
        if ($saved -and $b.Input -is [System.Windows.Forms.ListView] -and $saved.ContainsKey($b.Field.Name + $script:SkipKey)) { Set-GuiListSkips $b.Input $saved[$b.Field.Name + $script:SkipKey] }
    }
    # 選んだときの入力を覚える（見ただけの処理は、ほかの画面が保存した入力を上書きしない）
    $s.ShownText = Get-GuiValuesText (Get-GuiValuesToSave $entry $s.CurrentFields (Get-GuiValues))
    if ($s.InitialPaths.Count -gt 0) { Add-GuiPaths $s.InitialPaths -Replace }
    # 表示する前の画面では Visible を読んでも false になるので、出しているかは WhatIfShown に覚える
    $s.WhatIf.Visible = $entry.WhatIf
    $s.WhatIfShown = $entry.WhatIf
    $s.ImageShown = [bool]$entry.ImagePath
    $s.ImageButton.Visible = $s.ImageShown
    $s.WhatIf.Checked = $true
    if ($entry.Console) { $s.RunButton.Text = 'PowerShell の画面で実行' } else { $s.RunButton.Text = '実行' }
    # 結果の欄は保存しないので、選び直したら画面が入れた保存先も忘れる
    $s.AutoOutputs = @{}
    $s.ResultPath = $null
    $s.ResultDir = $null
    $s.OpenButton.Enabled = $false
    $s.FolderButton.Enabled = $false
    $s.ResultLabel.Text = ''
    Update-GuiAdvanced
    Select-GuiTreeNode
    $s.Settings.LastTool = $entry.Id
}

function Add-GuiTableRow {
    $t = $script:Gui.Fields
    $row = $t.RowCount
    $t.RowCount = $row + 1
    [void]$t.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    return $row
}

function New-GuiFieldControl {
    #     1 つの入力欄（名前・入力・説明）を作って表に足す。戻り値: Field・Input・Rows（表示を切り替えるもの）
    param($Field)
    $s = $script:Gui
    $table = $s.Fields
    $rows = New-Object System.Collections.Generic.List[object]
    $binding = [pscustomobject]@{ Field = $Field; Input = $null; Rows = $rows; Help = $null; HelpText = '' }
    $row = Add-GuiTableRow

    $name = New-Object System.Windows.Forms.Label
    $name.AutoSize = $true
    $name.MaximumSize = New-Object System.Drawing.Size(232, 0)
    $name.Margin = New-Object System.Windows.Forms.Padding(3, 8, 3, 0)
    $text = $Field.Label
    # 結果の保存先は、空欄なら既定の保存先を入れるので、必ず入れる印は付けない
    if ($Field.Required -and $s.Entry.Output -notcontains $Field.Name) { $text += ' *' }
    if ($Field.Kind -ne 'Switch') { $name.Text = $text }
    $table.Controls.Add($name, 0, $row)
    $rows.Add($name)
    $s.ToolTip.SetToolTip($name, ('{0}（-{1}）' -f $Field.Help, $Field.Name))

    $ctl = $null
    $panel = $null
    switch ($Field.Kind) {
        'Switch' {
            $ctl = New-GuiCheckBox $text $false
            $panel = $ctl
        }
        'Choice' {
            if ($Field.Multiple) {
                $ctl = New-Object System.Windows.Forms.CheckedListBox
                $ctl.CheckOnClick = $true
                foreach ($c in $Field.Choices) { [void]$ctl.Items.Add($c) }
                $ctl.Height = [Math]::Min(140, ($Field.Choices.Count * ($s.Form.Font.Height + 3)) + 8)
                $ctl.Width = 320
                $ctl.IntegralHeight = $false
            }
            else {
                $ctl = New-Object System.Windows.Forms.ComboBox
                $ctl.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
                if (-not $Field.Required) { [void]$ctl.Items.Add('') }
                foreach ($c in $Field.Choices) { [void]$ctl.Items.Add($c) }
                $ctl.Width = 240
                $ctl.SelectedIndex = 0
            }
            $panel = $ctl
        }
        'Date' {
            $ctl = New-Object System.Windows.Forms.DateTimePicker
            $ctl.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
            $ctl.ShowCheckBox = $true
            $ctl.Checked = $false
            $ctl.Width = 180
            $panel = $ctl
        }
        'Number' {
            $ctl = New-Object System.Windows.Forms.TextBox
            $ctl.Width = 160
            $panel = $ctl
        }
        default {
            $pathKind = @('File', 'Folder', 'Path', 'SaveFile', 'SaveFolder') -contains $Field.Kind
            $buttons = @()
            if ($Field.Kind -eq 'File') { $buttons = @('ファイルを選ぶ…') }
            elseif ($Field.Kind -eq 'Folder') { $buttons = @('フォルダを選ぶ…') }
            elseif ($Field.Kind -eq 'Path') { $buttons = @('ファイル…', 'フォルダ…') }
            elseif ($Field.Kind -eq 'SaveFile') { $buttons = @('保存先…') }
            elseif ($Field.Kind -eq 'SaveFolder') { $buttons = @('フォルダを選ぶ…') }
            $multiPath = $Field.Multiple -and @('File', 'Folder', 'Path') -contains $Field.Kind
            if ($multiPath) {
                # 使うものにチェックを付けた一覧。チェックを外した行は、一覧に残したまま使わない。
                # CheckedListBox は 1 行ずつしか選べない（まとめて消せない）ので、ListView にする
                $ctl = New-Object System.Windows.Forms.ListView
                $ctl.View = [System.Windows.Forms.View]::Details
                $ctl.HeaderStyle = [System.Windows.Forms.ColumnHeaderStyle]::None
                [void]$ctl.Columns.Add('')
                $ctl.CheckBoxes = $true
                $ctl.FullRowSelect = $true
                $ctl.HideSelection = $false
                # フォルダを入れられる欄は、中のファイルを選べる（「読まないファイル・フォルダ」の欄は、除くものなので出さない）
                if ($Field.Kind -ne 'File' -and $Field.Name -ne 'Exclude') { $buttons += '中を選ぶ…' }
                $ctl.Height = 26 * ($buttons.Count + 1)
                $ctl.Dock = [System.Windows.Forms.DockStyle]::Fill
                $buttons += '一覧から消す'
                $ctl.Add_KeyDown({ Invoke-GuiListKey $this $_ })
                $ctl.Add_Resize({ Update-GuiListWidth $this })
            }
            else {
                $ctl = New-Object System.Windows.Forms.TextBox
                $ctl.Dock = [System.Windows.Forms.DockStyle]::Fill
                # エクスプローラーでコピーしたファイル・フォルダも、Ctrl+V で入れられるようにする
                if ($pathKind) { $ctl.Add_KeyDown({ $box = $this; $e = $_; Invoke-GuiSafe { Invoke-GuiPathKey $box $e } }) }
            }
            $panel = New-Object System.Windows.Forms.TableLayoutPanel
            $panel.Dock = [System.Windows.Forms.DockStyle]::Fill
            $panel.AutoSize = $true
            $panel.Margin = New-Object System.Windows.Forms.Padding(0)
            $panel.ColumnCount = 2
            $panel.RowCount = 1
            [void]$panel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
            [void]$panel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
            $panel.Controls.Add($ctl, 0, 0)
            if ($buttons.Count -gt 0) {
                $flow = New-Object System.Windows.Forms.FlowLayoutPanel
                $flow.AutoSize = $true
                $flow.WrapContents = $false
                $flow.Margin = New-Object System.Windows.Forms.Padding(0)
                if ($multiPath) { $flow.FlowDirection = [System.Windows.Forms.FlowDirection]::TopDown }
                foreach ($bt in $buttons) {
                    $btn = New-GuiButton $bt
                    $btn.Tag = $binding
                    $btn.Margin = New-Object System.Windows.Forms.Padding(2, 1, 0, 1)
                    $btn.Add_Click({ $b = $this.Tag; $t = $this.Text; Invoke-GuiSafe { Invoke-GuiBrowse $b $t } })
                    $flow.Controls.Add($btn)
                }
                $panel.Controls.Add($flow, 1, 0)
            }
            if ($pathKind -and $s.CanDrop) { Enable-GuiDrop $ctl $binding }
        }
    }
    $ctl.Tag = $binding
    $binding.Input = $ctl
    if ($panel -eq $ctl) { $ctl.Anchor = [System.Windows.Forms.AnchorStyles]::Left }
    $ctl.Margin = New-Object System.Windows.Forms.Padding(3, 4, 3, 0)
    $table.Controls.Add($panel, 1, $row)
    $rows.Add($panel)
    # 短い説明のある欄では、入力するたびに長いヘルプが重ならないようにする（ヘルプは欄の名前と「ツールの説明」で見られる）
    if ($ctl -is [System.Windows.Forms.ListView]) { $s.ToolTip.SetToolTip($ctl, 'チェックを外すと、一覧に残したまま、使わないようにできます') }
    elseif ($Field.Note -eq $Field.Help) { $s.ToolTip.SetToolTip($ctl, $Field.Help) }

    # 説明（短い説明か、ヘルプ）。結果の欄は、空欄のときの保存先も書く
    $helpText = $Field.Note -replace '\s*\r?\n\s*', ' '
    if ($s.Entry.Output -contains $Field.Name) { $helpText = '空欄なら「ドキュメント\Excel ツールの結果」に保存します。' + $helpText }
    if ($helpText.Length -gt 220) { $helpText = $helpText.Substring(0, 219) + '…' }
    $hrow = Add-GuiTableRow
    $help = New-Object System.Windows.Forms.Label
    $help.Text = $helpText
    $help.AutoSize = $true
    $help.ForeColor = [System.Drawing.SystemColors]::GrayText
    $help.Margin = New-Object System.Windows.Forms.Padding(3, 1, 3, 6)
    $table.Controls.Add($help, 1, $hrow)
    $rows.Add($help)
    $binding.Help = $help
    $binding.HelpText = $helpText
    $s.WrapLabels.Add($help)
    return $binding
}

function Get-GuiControlValue {
    param($Binding)
    $f = $Binding.Field
    $c = $Binding.Input
    switch ($f.Kind) {
        'Switch' { return [bool]$c.Checked }
        'Date' { if ($c.Checked) { return $c.Value.Date } else { return $null } }
        'Choice' {
            if ($f.Multiple) { return [string[]]@($c.CheckedItems | ForEach-Object { [string]$_ }) }
            return [string]$c.SelectedItem
        }
        default {
            if ($c -is [System.Windows.Forms.ListView]) { return [string[]]@(Get-GuiListPaths $c -Checked) }
            return $c.Text
        }
    }
}

function Set-GuiControlValue {
    param($Binding, $Value)
    $f = $Binding.Field
    $c = $Binding.Input
    switch ($f.Kind) {
        'Switch' { $c.Checked = [bool]$Value }
        'Date' {
            $d = $null
            if ($Value -and $Value -isnot [datetime]) { $d = ConvertTo-GuiDate ([string]$Value) }
            if ($Value -is [datetime]) { $c.Value = $Value; $c.Checked = $true }
            elseif ($d) { $c.Value = $d; $c.Checked = $true }
            else { $c.Checked = $false }
        }
        'Choice' {
            if ($f.Multiple) {
                $want = @($Value | ForEach-Object { [string]$_ })
                for ($i = 0; $i -lt $c.Items.Count; $i++) { $c.SetItemChecked($i, ($want -contains [string]$c.Items[$i])) }
            }
            else {
                $i = $c.Items.IndexOf([string]$Value)
                if ($i -ge 0) { $c.SelectedIndex = $i }
            }
        }
        default {
            if ($c -is [System.Windows.Forms.ListView]) { Set-GuiListPaths $c $Value $Value }
            elseif ($Value -is [array]) { $c.Text = (@($Value | ForEach-Object { [string]$_ })) -join ', ' }
            else { $c.Text = [string]$Value }
        }
    }
}

function Get-GuiListPaths {
    #     パスの一覧に入っているもの（Checked: チェックの付いたものだけ）
    param($List, [switch] $Checked)
    foreach ($item in $List.Items) { if (-not $Checked -or $item.Checked) { $item.Text } }
}

function Add-GuiListPaths {
    #     パスの一覧に足して、チェックを付ける（同じものがあれば、チェックだけ付ける）
    param($List, $Paths, [switch] $Unchecked)
    $items = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in $List.Items) { $items[$item.Text] = $item }
    $List.BeginUpdate()
    try {
        foreach ($p in @($Paths | ForEach-Object { [string]$_ } | Where-Object { $_ })) {
            if (-not $items.ContainsKey($p)) { $items[$p] = $List.Items.Add($p) }
            $items[$p].Checked = -not $Unchecked
        }
    }
    finally { $List.EndUpdate() }
    Update-GuiListWidth $List
}

function Get-GuiListSkips {
    #     パスの一覧のフォルダの、中で使わないことにしたもの（「フォルダ|相対パス」の並び。行の Tag に相対パスの一覧を持つ）
    param($List)
    foreach ($item in $List.Items) { foreach ($n in @($item.Tag | Where-Object { $_ })) { $item.Text + '|' + $n } }
}

function Set-GuiListSkips {
    #     パスの一覧の行に、中で使わないことにしたものを付ける（一覧に無いフォルダの分は使わない）
    param($List, $Entries)
    $map = Get-GuiSkipMap $Entries
    foreach ($item in $List.Items) { if ($map.Contains($item.Text)) { $item.Tag = [string[]]$map[$item.Text] } else { $item.Tag = $null } }
    Update-GuiSkipNote $List
}

function Update-GuiSkipNote {
    #     使わないことにしたものを、欄の下の説明の前に出す（見えない選び方で結果が変わることに気づけるように）
    param($List)
    $b = $List.Tag
    if (-not $b -or -not $b.Help) { return }
    $lines = @(Format-GuiSkipLines @(Get-GuiListSkips $List))
    $text = @($lines + $b.HelpText | Where-Object { $_ }) -join "`n"
    if ($b.Help.Text -ceq $text) { return }
    $b.Help.Text = $text
    if ($lines.Count -gt 0) { $b.Help.ForeColor = [System.Drawing.SystemColors]::ControlText } else { $b.Help.ForeColor = [System.Drawing.SystemColors]::GrayText }
    Update-GuiWrap
}

function Remove-GuiListSelected {
    #     パスの一覧で選んだ行を消す
    param($List)
    foreach ($item in @($List.SelectedItems)) { $List.Items.Remove($item) }
    Update-GuiListWidth $List
    Update-GuiSkipNote $List
}

function Set-GuiListPaths {
    #     パスの一覧を入れ直す。All の並びで出し、Checked のものだけにチェックを付ける（All に無いものは後ろに足す）
    param($List, $All, $Checked)
    $List.Items.Clear()
    Add-GuiListPaths $List $All -Unchecked
    Add-GuiListPaths $List $Checked
    Update-GuiSkipNote $List
}

function Update-GuiListWidth {
    #     パスの一覧の列の幅を、いちばん長いパスに合わせる（短くても、行のどこを押しても選べるように、一覧の幅まで広げる）
    param($List)
    $w = $List.Width - [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth - 6
    foreach ($item in $List.Items) { $w = [Math]::Max($w, [System.Windows.Forms.TextRenderer]::MeasureText($item.Text, $List.Font).Width + 32) }
    $w = [Math]::Max($w, 40)
    if ($List.Columns[0].Width -ne $w) { $List.Columns[0].Width = $w }
}

function Set-GuiValue {
    #     入力欄に値を入れる（テスト用。引数の名前で指定）
    param([string] $Name, $Value)
    $b = @($script:Gui.Bindings | Where-Object { $_.Field.Name -eq $Name })[0]
    if (-not $b) { throw "入力欄がありません: $Name" }
    Set-GuiControlValue $b $Value
}

function Get-GuiValues {
    $values = @{}
    foreach ($b in $script:Gui.Bindings) {
        $values[$b.Field.Name] = Get-GuiControlValue $b
        if ($b.Input -isnot [System.Windows.Forms.ListView]) { continue }
        $all = @(Get-GuiListPaths $b.Input)
        $checked = @(Get-GuiListPaths $b.Input -Checked)
        if ($all.Count -gt $checked.Count) { $values[$b.Field.Name] = [string[]]$checked; $values[$b.Field.Name + $script:ListKey] = [string[]]$all }
        $skips = @(Get-GuiListSkips $b.Input)
        if ($skips.Count -gt 0) { $values[$b.Field.Name + $script:SkipKey] = [string[]]$skips }
    }
    return $values
}

function Update-GuiAdvanced {
    $s = $script:Gui
    $show = $s.ShowAdvanced.Checked
    $s.Fields.SuspendLayout()
    try {
        foreach ($b in $s.Bindings) { if (-not $b.Field.Main) { foreach ($c in $b.Rows) { $c.Visible = $show } } }
        if ($s.AdvancedHeader) { $s.AdvancedHeader.Visible = $show }
    }
    finally { $s.Fields.ResumeLayout() }
    $s.Settings.ShowAdvanced = $show
    $s.AdvancedShown = $show
    # 隠した詳細な設定に入れてある欄の数を出す（見えない入力で結果が変わることに気づけるように。結果の保存先は数えない）
    $count = 0
    if (-not $show) { $count = @($s.Bindings | Where-Object { -not $_.Field.Main -and $s.Entry.Output -notcontains $_.Field.Name -and -not (Test-GuiEmpty (Get-GuiControlValue $_)) }).Count }
    $s.AdvancedCount = $count
    if ($count -gt 0) { $s.ShowAdvanced.Text = '詳細な設定も表示する（{0} 件入れています）' -f $count } else { $s.ShowAdvanced.Text = '詳細な設定も表示する' }
    Update-GuiWrap
}

function Update-GuiWrap {
    #     入力欄の説明の文を、右側の幅で折り返す
    $s = $script:Gui
    $w = [Math]::Max(200, $s.FieldsHost.ClientSize.Width - 290)
    foreach ($l in $s.WrapLabels) { $l.MaximumSize = New-Object System.Drawing.Size($w, 0) }
    # 欄を出し入れしたり折り返したりして変わった高さを、スクロールの範囲に入れる（入れ直さないと、いちばん下の欄までスクロールできないことがある）
    $s.FieldsHost.PerformLayout()
}

function Enable-GuiDrop {
    #     ファイル・フォルダのドラッグ＆ドロップを受ける。Binding が無ければ、空いているパスの欄に入れる
    param($Control, $Binding)
    $Control.AllowDrop = $true
    if ($Binding) { $Control.Tag = $Binding }
    $Control.Add_DragEnter({ if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) { $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy } })
    $Control.Add_DragDrop({
            $paths = @($_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop))
            $target = $null
            if ($this.Tag -and $this.Tag.PSObject.Properties['Field']) { $target = $this.Tag }
            Add-GuiPaths $paths $target
        })
}

function Add-GuiPaths {
    #     パスを入力欄に入れる（複数の欄は足す）。欄を指定しなければ、最初の空いているパスの欄に入れ、1 つしか入らない欄が
    #     続くときは順に入れる（旧・新の 2 つの欄には、版数か更新日時の古い方を旧に）。Replace は空いていなくても先頭の欄から入れ直す（「送る」から）
    param([string[]] $Paths, $Binding, [switch] $Replace)
    $s = $script:Gui
    $Paths = @($Paths | Where-Object { $_ })
    if ($Paths.Count -eq 0) { return }
    if ($Binding) {
        if ($Binding.Input -is [System.Windows.Forms.ListView]) { Add-GuiListPaths $Binding.Input $Paths }
        else { Set-GuiControlValue $Binding $Paths[0] }
        return
    }
    $candidates = @($s.Bindings | Where-Object { $_.Field.Main -and @('File', 'Folder', 'Path') -contains $_.Field.Kind })
    if (-not $Replace) {
        $empty = @($candidates | Where-Object { Test-GuiEmpty (Get-GuiControlValue $_) })
        if ($empty.Count -gt 0) { $candidates = @($candidates | Where-Object { $empty -contains $_ }) }
    }
    if ($candidates.Count -eq 0) { return }
    if ($candidates[0].Input -is [System.Windows.Forms.ListView]) {
        if ($Replace) { Set-GuiListPaths $candidates[0].Input @() @() }
        Add-GuiPaths $Paths $candidates[0]
        return
    }
    # 1 つしか入らない欄が続くところへ、順に入れる
    $singles = New-Object System.Collections.Generic.List[object]
    foreach ($c in $candidates) { if ($c.Input -is [System.Windows.Forms.ListView]) { break }; $singles.Add($c) }
    if ($Paths.Count -eq 2 -and $singles.Count -ge 2 -and $singles[0].Field.Name -eq 'Old' -and $singles[1].Field.Name -eq 'New') {
        $order = Get-GuiOldNewOrder $Paths -Detail
        $Paths = $order.Paths
        # どれで旧・新を決めたかを出す（更新日時で決めたときは、逆なら入れ替えるよう知らせる）
        if ($order.Rule -and $s.Status) {
            $s.Status.Text = '旧・新は{0}で決めました' -f $order.Rule
            if ($order.ByTime) { $s.Status.Text += '（版数で決められないため。逆のときは旧と新を入れ替えてください）' }
        }
    }
    for ($i = 0; $i -lt [Math]::Min($Paths.Count, $singles.Count); $i++) { Set-GuiControlValue $singles[$i] $Paths[$i] }
}

function Invoke-GuiListKey {
    #     パスの一覧で、Delete は一覧から消す、Space は選んだ行のチェックをまとめて付ける・外す、Ctrl+A は全部選ぶ、
    #     Ctrl+V はエクスプローラーでコピーしたファイル（または 1 行 1 つのパスの文字）を入れる
    param($List, $KeyArgs)
    if ($KeyArgs.KeyCode -eq [System.Windows.Forms.Keys]::Delete) {
        Remove-GuiListSelected $List
    }
    elseif ($KeyArgs.KeyCode -eq [System.Windows.Forms.Keys]::Space) {
        $items = @($List.SelectedItems)
        if ($items.Count -eq 0) { return }
        # 1 つでも外れていれば全部に付け、全部に付いていれば全部外す（一覧の既定の動きは、1 行だけを切り替えるので止める）
        $on = @($items | Where-Object { -not $_.Checked }).Count -gt 0
        foreach ($item in $items) { $item.Checked = $on }
        $KeyArgs.SuppressKeyPress = $true
    }
    elseif ($KeyArgs.Control -and $KeyArgs.KeyCode -eq [System.Windows.Forms.Keys]::A) {
        foreach ($item in $List.Items) { $item.Selected = $true }
        $KeyArgs.SuppressKeyPress = $true
    }
    elseif ($KeyArgs.Control -and $KeyArgs.KeyCode -eq [System.Windows.Forms.Keys]::V) {
        $paths = @()
        if ([System.Windows.Forms.Clipboard]::ContainsFileDropList()) { $paths = @([System.Windows.Forms.Clipboard]::GetFileDropList()) }
        elseif ([System.Windows.Forms.Clipboard]::ContainsText()) { $paths = @([System.Windows.Forms.Clipboard]::GetText() -split '\r?\n' | ForEach-Object { $_.Trim().Trim('"') } | Where-Object { $_ }) }
        Add-GuiPaths $paths $List.Tag
    }
}

function Invoke-GuiPathKey {
    #     1 つのパスの欄で Ctrl+V は、エクスプローラーでコピーしたファイル・フォルダを入れる（コピーしたのが文字なら、ふつうに貼り付ける）
    param($Box, $KeyArgs)
    if (-not ($KeyArgs.Control -and $KeyArgs.KeyCode -eq [System.Windows.Forms.Keys]::V)) { return }
    if (-not [System.Windows.Forms.Clipboard]::ContainsFileDropList()) { return }
    $KeyArgs.SuppressKeyPress = $true
    Add-GuiPaths @([System.Windows.Forms.Clipboard]::GetFileDropList()) $Box.Tag
}

function Get-GuiFileFilter {
    param($Field)
    $help = $Field.Help
    $all = 'すべてのファイル (*.*)|*.*'
    if ($Field.Kind -eq 'SaveFile' -and $Field.Extension) { return ('{0} (*{1})|*{1}|{2}' -f $Field.Extension.TrimStart('.').ToUpperInvariant(), $Field.Extension, $all) }
    $first = Get-GuiFirstSentence $help
    if ($first -match 'CSV' -and $first -notmatch 'Excel|xlsx|ブック') { return ('CSV (*.csv)|*.csv|{0}' -f $all) }
    if ($first -match 'Word|docx') { return ('Excel・Word (*.xlsx;*.xlsm;*.xls;*.xlsb;*.docx;*.docm)|*.xlsx;*.xlsm;*.xls;*.xlsb;*.docx;*.docm|{0}' -f $all) }
    if ($first -match 'Excel|xlsx|xlsm|ブック|テンプレート|雛形') { return ('Excel・CSV (*.xlsx;*.xlsm;*.xls;*.xlsb;*.csv)|*.xlsx;*.xlsm;*.xls;*.xlsb;*.csv|{0}' -f $all) }
    return $all
}

function Invoke-GuiBrowse {
    #     「ファイルを選ぶ」「フォルダを選ぶ」「中を選ぶ」「保存先」「一覧から消す」のボタン
    param($Binding, [string] $Action)
    $s = $script:Gui
    $f = $Binding.Field
    $c = $Binding.Input
    if ($Action -eq '一覧から消す') {
        Remove-GuiListSelected $c
        return
    }
    if ($Action -eq '中を選ぶ…') { Select-GuiFolderFiles $Binding; return }
    if ($c -is [System.Windows.Forms.ListView]) { $current = @(Get-GuiListPaths $c)[0] } else { $current = [string](Get-GuiControlValue $Binding) }
    $start = Get-GuiBrowseStart $current
    $startDir = $start.Dir
    $picked = @()
    if ($Action -match 'フォルダ') {
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = $f.Label
        $dlg.ShowNewFolderButton = $true
        if ($startDir) { $dlg.SelectedPath = $startDir }
        if ($dlg.ShowDialog($s.Form) -eq [System.Windows.Forms.DialogResult]::OK) { $picked = @($dlg.SelectedPath) }
        $dlg.Dispose()
    }
    elseif ($Action -eq '保存先…') {
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = Get-GuiFileFilter $f
        $dlg.OverwritePrompt = $true
        if ($startDir) { $dlg.InitialDirectory = $startDir } else { $dlg.InitialDirectory = Get-GuiResultDir }
        if ($start.Name) { $dlg.FileName = $start.Name }
        elseif ($s.Entry.OutputName) { $dlg.FileName = $s.Entry.OutputName + $f.Extension }
        if ($dlg.ShowDialog($s.Form) -eq [System.Windows.Forms.DialogResult]::OK) { $picked = @($dlg.FileName) }
        $dlg.Dispose()
    }
    else {
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = Get-GuiFileFilter $f
        $dlg.Multiselect = $f.Multiple
        $dlg.CheckFileExists = $false
        if ($startDir) { $dlg.InitialDirectory = $startDir }
        if ($dlg.ShowDialog($s.Form) -eq [System.Windows.Forms.DialogResult]::OK) { $picked = @($dlg.FileNames) }
        $dlg.Dispose()
    }
    if ($picked.Count -gt 0) { Add-GuiPaths $picked $Binding }
}

# 「中を選ぶ…」で並べるファイルの数の上限（多すぎると、読むのにも選ぶのにも時間がかかる）
$script:GuiPickMax = 3000

function Select-GuiFolderFiles {
    #     「中を選ぶ…」: 一覧で選んだフォルダ（フォルダか、チェックの付いたフォルダが 1 つなら、選ばなくてもよい）の中から、使うファイルを選ぶ画面を出す
    param($Binding)
    $s = $script:Gui
    $list = $Binding.Input
    $items = @($list.SelectedItems)
    if ($items.Count -eq 0) { $items = @($list.Items) }
    $folders = @($items | Where-Object { Test-Path -LiteralPath $_.Text -PathType Container })
    if ($folders.Count -eq 0) { [void](Show-GuiMessage 'フォルダを入れてから押してください。フォルダの中のファイルを、1 つずつ、使うかどうか選べます。'); return }
    if ($list.SelectedItems.Count -eq 0 -and @($folders | Where-Object { $_.Checked }).Count -eq 1) { $folders = @($folders | Where-Object { $_.Checked }) }
    if ($folders.Count -gt 1) { [void](Show-GuiMessage '一覧でフォルダの行を 1 つ選んでから、もう一度押してください。'); return }
    $item = $folders[0]
    $root = (Get-Item -LiteralPath $item.Text -Force).FullName
    Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -DisableNameChecking
    $warnings = New-Object System.Collections.Generic.List[string]
    $s.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        # Excel・Word を開いている間だけできる「~$」のファイルは出さない
        $files = @(Get-FolderFile $root 3>&1 | ForEach-Object { if ($_ -is [System.Management.Automation.WarningRecord]) { $warnings.Add($_.Message) } elseif (-not $_.Name.StartsWith('~$')) { $_ } } | Select-Object -First ($script:GuiPickMax + 1))
    }
    finally { $s.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
    if ($files.Count -gt $script:GuiPickMax) { [void](Show-GuiMessage ('ファイルが {0} 件より多いため、選ぶ画面を出せません。中のフォルダを入れてください。' -f $script:GuiPickMax)); return }
    $rows = @(Get-GuiPickRows -Root $root -Files $files -Skips $item.Tag)
    if ($rows.Count -eq 0) { [void](Show-GuiMessage (@('このフォルダには、ファイルがありません。') + $warnings -join "`n")); return }
    $pick = New-GuiPickForm $item.Text $rows $warnings
    $s.LastPick = $pick
    try {
        if ($s.Quiet -or $pick.Form.ShowDialog($s.Form) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        Set-GuiFolderSkips $list $item $pick.Rows
    }
    finally { if (-not $s.Quiet) { $pick.Form.Dispose() } }
}

function Set-GuiFolderSkips {
    #     選ぶ画面で選んだとおりに、一覧のフォルダの行に、使わないものを付ける
    param($List, $Item, $Rows)
    $skips = [string[]]@(Get-GuiPickSkips $Rows)
    if ($skips.Count -gt 0) { $Item.Tag = $skips } else { $Item.Tag = $null }
    $Item.Checked = $true
    Update-GuiSkipNote $List
}

function New-GuiPickForm {
    #     フォルダの中から使うファイルを選ぶ画面を作る（表示はしない）。戻り値: Form・List・Rows・CountLabel・Busy（チェックの知らせを聞かない間）
    param([string] $Root, $Rows, $Warnings)
    $s = $script:Gui
    $f = New-Object System.Windows.Forms.Form
    $f.Text = '使うファイルを選ぶ - ' + $Root
    $f.Font = $s.Form.Font
    $f.Size = New-Object System.Drawing.Size(760, 620)
    $f.MinimumSize = New-Object System.Drawing.Size(480, 360)
    $f.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $f.MinimizeBox = $false
    $f.ShowInTaskbar = $false
    $list = New-Object System.Windows.Forms.ListView
    $count = New-Object System.Windows.Forms.Label
    $pick = [pscustomobject]@{ Form = $f; List = $list; Rows = @($Rows); CountLabel = $count; Busy = $true }

    $table = New-Object System.Windows.Forms.TableLayoutPanel
    $table.Dock = [System.Windows.Forms.DockStyle]::Fill
    $table.Padding = New-Object System.Windows.Forms.Padding(8)
    $table.ColumnCount = 1
    [void]$table.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $table.RowCount = 4
    foreach ($kind in 'AutoSize', 'AutoSize', 'Percent', 'AutoSize') { [void]$table.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::$kind, 100))) }

    $hint = New-Object System.Windows.Forms.Label
    $hint.AutoSize = $true
    $hint.Dock = [System.Windows.Forms.DockStyle]::Fill
    $hint.Margin = New-Object System.Windows.Forms.Padding(3, 0, 3, 6)
    $hint.Text = @(@('使わないもののチェックを外してください。',
            'フォルダのチェックを外すと、中のファイルを、あとで足したものも含めて使いません。ほかの所にあとで足したファイルは、使います。') + @($Warnings | Where-Object { $_ })) -join "`n"
    $table.Controls.Add($hint, 0, 0)

    $top = New-Object System.Windows.Forms.FlowLayoutPanel
    $top.AutoSize = $true
    $top.Margin = New-Object System.Windows.Forms.Padding(0)
    foreach ($t in '全部付ける', '全部外す') {
        $b = New-GuiButton $t
        $b.Tag = $pick
        $b.Add_Click({ $p = $this.Tag; $on = $this.Text -eq '全部付ける'; Invoke-GuiSafe { Set-GuiPickState $p @(0..($p.Rows.Count - 1) | Where-Object { $p.Rows[$_].Parent -lt 0 }) $on } })
        $top.Controls.Add($b)
    }
    $count.AutoSize = $true
    $count.Margin = New-Object System.Windows.Forms.Padding(10, 9, 3, 0)
    $top.Controls.Add($count)
    $table.Controls.Add($top, 0, 1)

    $list.Dock = [System.Windows.Forms.DockStyle]::Fill
    $list.View = [System.Windows.Forms.View]::Details
    $list.CheckBoxes = $true
    $list.FullRowSelect = $true
    $list.HideSelection = $false
    $list.HeaderStyle = [System.Windows.Forms.ColumnHeaderStyle]::Nonclickable
    [void]$list.Columns.Add('ファイル・フォルダ')
    [void]$list.Columns.Add('更新日時')
    $bold = New-Object System.Drawing.Font($f.Font, [System.Drawing.FontStyle]::Bold)
    $width = 200
    $items = New-Object System.Collections.Generic.List[System.Windows.Forms.ListViewItem]
    foreach ($r in $pick.Rows) {
        $text = '　　' * $r.Depth + $r.Name
        if ($r.IsFolder) { $text += '（フォルダ。{0} 件）' -f $r.Count }
        $item = New-Object System.Windows.Forms.ListViewItem($text)
        if ($r.IsFolder) { $item.Font = $bold } else { [void]$item.SubItems.Add($r.Time.ToString('yyyy/MM/dd HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)) }
        $item.Checked = $r.Checked
        $width = [Math]::Max($width, [System.Windows.Forms.TextRenderer]::MeasureText($text, $item.Font).Width + 32)
        $items.Add($item)
    }
    $list.Items.AddRange($items.ToArray())
    $list.Columns[0].Width = $width
    $list.Columns[1].Width = [System.Windows.Forms.TextRenderer]::MeasureText('0000/00/00 00:00', $f.Font).Width + 16
    $list.Tag = $pick
    $list.Add_ItemChecked({
            $p = $this.Tag; $i = $_.Item.Index; $on = $_.Item.Checked
            if (-not $p.Busy -and $p.Rows[$i].Checked -ne $on) { Invoke-GuiSafe { Set-GuiPickState $p @($i) $on } }
        })
    $list.Add_KeyDown({ $p = $this.Tag; $e = $_; Invoke-GuiSafe { Invoke-GuiPickKey $p $e } })
    $table.Controls.Add($list, 0, 2)

    $bottom = New-Object System.Windows.Forms.FlowLayoutPanel
    $bottom.AutoSize = $true
    $bottom.Dock = [System.Windows.Forms.DockStyle]::Fill
    $bottom.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $bottom.Margin = New-Object System.Windows.Forms.Padding(0, 6, 0, 0)
    $cancel = New-GuiButton 'キャンセル'
    $cancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $ok = New-GuiButton 'OK'
    $ok.Tag = $pick
    $ok.Add_Click({ $p = $this.Tag; Invoke-GuiSafe { Complete-GuiPick $p } })
    $bottom.Controls.Add($cancel)
    $bottom.Controls.Add($ok)
    $table.Controls.Add($bottom, 0, 3)
    $f.Controls.Add($table)
    $f.AcceptButton = $ok
    $f.CancelButton = $cancel
    $f.Tag = $pick
    # 表示するまでに、画面の側でチェックの知らせが出ることがある。出し終えてから、行の一覧のとおりにそろえて聞き始める
    $f.Add_Shown({ $p = $this.Tag; Invoke-GuiSafe { Sync-GuiPick $p } })
    Update-GuiPickCount $pick
    return $pick
}

function Sync-GuiPick {
    #     選ぶ画面のチェックを、行の一覧のとおりにする（Indexes を省略すると全部）
    param($Pick, $Indexes)
    if ($null -eq $Indexes) { $Indexes = 0..($Pick.Rows.Count - 1) }
    $Pick.Busy = $true
    $Pick.List.BeginUpdate()
    try { foreach ($i in $Indexes) { if ($Pick.List.Items[$i].Checked -ne $Pick.Rows[$i].Checked) { $Pick.List.Items[$i].Checked = $Pick.Rows[$i].Checked } } }
    finally { $Pick.List.EndUpdate(); $Pick.Busy = $false }
    Update-GuiPickCount $Pick
}

function Set-GuiPickState {
    #     選ぶ画面の行（番号の並び）のチェックを変え、フォルダとその中もそろえる
    param($Pick, $Indexes, [bool] $On)
    $changed = New-Object 'System.Collections.Generic.HashSet[int]'
    foreach ($i in $Indexes) { [void]$changed.Add($i); foreach ($c in @(Set-GuiPickChecked $Pick.Rows $i $On)) { [void]$changed.Add($c) } }
    Sync-GuiPick $Pick @($changed)
}

function Update-GuiPickCount {
    param($Pick)
    $files = @($Pick.Rows | Where-Object { -not $_.IsFolder })
    $Pick.CountLabel.Text = '{0} 件のうち {1} 件にチェック' -f $files.Count, @($files | Where-Object { $_.Checked }).Count
}

function Invoke-GuiPickKey {
    #     選ぶ画面で、Space は選んだ行のチェックをまとめて付ける・外す、Ctrl+A は全部選ぶ（欄の一覧と同じ）
    param($Pick, $KeyArgs)
    if ($KeyArgs.KeyCode -eq [System.Windows.Forms.Keys]::Space) {
        $indexes = @($Pick.List.SelectedIndices)
        $KeyArgs.SuppressKeyPress = $true
        if ($indexes.Count -eq 0) { return }
        Set-GuiPickState $Pick $indexes (@($indexes | Where-Object { -not $Pick.Rows[$_].Checked }).Count -gt 0)
    }
    elseif ($KeyArgs.Control -and $KeyArgs.KeyCode -eq [System.Windows.Forms.Keys]::A) {
        $Pick.List.BeginUpdate()
        try { foreach ($item in $Pick.List.Items) { $item.Selected = $true } } finally { $Pick.List.EndUpdate() }
        $KeyArgs.SuppressKeyPress = $true
    }
}

function Complete-GuiPick {
    #     「OK」: 1 つもチェックが無ければ知らせて、画面を閉じない
    param($Pick)
    if (@($Pick.Rows | Where-Object { -not $_.IsFolder -and $_.Checked }).Count -eq 0) {
        [void](Show-GuiMessage '1 つ以上にチェックを付けてください。このフォルダを全部使わないときは、「キャンセル」で戻り、一覧の左のチェックを外してください。')
        return
    }
    $Pick.Form.DialogResult = [System.Windows.Forms.DialogResult]::OK
}

function Write-GuiLog {
    #     記録の欄に 1 行足す（色は PowerShell の色の名前）
    param([string] $Text, [string] $Color, [switch] $NoNewLine)
    $box = $script:Gui.Log
    $map = @{ Red = 'Firebrick'; DarkRed = 'DarkRed'; Yellow = 'DarkGoldenrod'; DarkYellow = 'DarkGoldenrod'; Green = 'ForestGreen'; DarkGreen = 'DarkGreen'; Cyan = 'Teal'; DarkCyan = 'Teal'; Gray = 'DimGray'; DarkGray = 'DimGray'; Blue = 'RoyalBlue'; Magenta = 'DarkMagenta' }
    $box.SelectionStart = $box.TextLength
    $box.SelectionLength = 0
    if ($Color -and $map.ContainsKey($Color)) { $box.SelectionColor = [System.Drawing.Color]::FromName($map[$Color]) } else { $box.SelectionColor = $box.ForeColor }
    if ($NoNewLine) { $box.AppendText($Text) } else { $box.AppendText($Text + "`n") }
    $box.SelectionColor = $box.ForeColor
    $box.ScrollToCaret()
}

function Show-GuiMessage {
    #     メッセージの画面（Quiet のときは出さず、確認には QuietAnswer で答える）。戻り値: はい なら $true
    param([string] $Text, [switch] $YesNo, [switch] $Warning)
    $s = $script:Gui
    $s.LastMessage = $Text
    if ($s.Quiet) { return $s.QuietAnswer }
    $buttons = [System.Windows.Forms.MessageBoxButtons]::OK
    if ($YesNo) { $buttons = [System.Windows.Forms.MessageBoxButtons]::YesNo }
    $icon = [System.Windows.Forms.MessageBoxIcon]::Information
    if ($Warning) { $icon = [System.Windows.Forms.MessageBoxIcon]::Warning }
    $r = [System.Windows.Forms.MessageBox]::Show($s.Form, $Text, 'Excel ツール', $buttons, $icon)
    return ($r -eq [System.Windows.Forms.DialogResult]::Yes -or $r -eq [System.Windows.Forms.DialogResult]::OK)
}

function Get-GuiRunArguments {
    #     入力から引数を作る（空の結果の欄と、前に画面が入れた保存先のままの欄には、新しい既定の保存先を入れる）。誤りがあれば知らせて $null
    param([switch] $NoDefaults)
    $s = $script:Gui
    $values = Get-GuiValues
    $defaults = @{}
    if (-not $NoDefaults) {
        $defaults = Get-GuiDefaultOutputs $s.Entry $s.CurrentFields $values -AutoFilled $s.AutoOutputs
        foreach ($k in $defaults.Keys) { $values[$k] = $defaults[$k] }
    }
    $built = ConvertTo-GuiArguments $s.Entry $s.CurrentFields $values
    $s.LastErrors = $built.Errors
    $s.RunExclude = $built.Exclude
    # 誤りのある欄の色を変え、最初の欄に移る（直した欄は元の色に戻す）
    $first = $null
    foreach ($b in $s.Bindings) {
        $bad = $built.ErrorFields -contains $b.Field.Name
        if ($b.Input -isnot [System.Windows.Forms.CheckBox]) {
            if ($bad) { $b.Input.BackColor = [System.Drawing.Color]::MistyRose } else { $b.Input.BackColor = [System.Drawing.SystemColors]::Window }
        }
        if ($bad -and -not $first) { $first = $b }
    }
    if ($built.Errors.Count -gt 0) {
        if ($first) { [void]$first.Input.Focus() }
        [void](Show-GuiMessage (($built.Errors -join "`n")) -Warning)
        return $null
    }
    # 空だった結果の欄に、既定の保存先を入れて見せる（入れたものは覚えておき、そのままもう一度実行したら新しい名前にする）
    foreach ($k in $defaults.Keys) {
        $b = @($s.Bindings | Where-Object { $_.Field.Name -eq $k })[0]
        if ($b) { Set-GuiControlValue $b $defaults[$k]; $s.AutoOutputs[$k] = $defaults[$k] }
    }
    return $built.Arguments
}

function Invoke-GuiRun {
    #     「実行」: 入力を確かめ、確認してから、ツールを動かし始める
    $s = $script:Gui
    Close-GuiNewsBar
    if ($s.Run -or -not $s.Entry) { return }
    $entry = $s.Entry
    $arguments = Get-GuiRunArguments
    if ($null -eq $arguments) { return }
    $whatIf = $entry.WhatIf -and $s.WhatIf.Checked
    if ($whatIf) { $arguments['WhatIf'] = $true }
    elseif ($entry.Confirm -and (-not $entry.ConfirmWhen -or $arguments.Contains($entry.ConfirmWhen))) {
        # 書き換える前のファイルは、保存先が空欄でも必ず残す（元に戻せるように）
        $backupDir = Get-GuiDefaultBackupDir $entry $s.CurrentFields $arguments
        if ($backupDir) { $arguments['BackupDir'] = $backupDir }
        $question = $entry.Confirm
        if ($arguments.Contains('BackupDir')) { $question += "`n`n上書きするファイルは、$($entry.BackupName)のものを、次のフォルダに残します。`n" + $arguments['BackupDir'] }
        if (-not (Show-GuiMessage $question -YesNo -Warning)) { Write-GuiLog '取りやめました。' 'Gray'; return }
        foreach ($k in $entry.ConfirmArguments.Keys) { $arguments[$k] = $entry.ConfirmArguments[$k] }
    }
    Add-GuiRecent $s.Settings $entry.Id
    Save-GuiCurrentValues -Ran
    $s.RecentChanged = $true
    foreach ($name in $entry.Output) {
        if ($arguments.Contains($name)) { $dir = Split-Path -Parent ([string]$arguments[$name]); if ($dir) { New-Item -ItemType Directory -Force -Path $dir | Out-Null } }
    }
    $s.RunArguments = $arguments
    $s.InitialPaths = @()
    $s.ResultPath = $null
    $s.ResultDir = $null
    $s.OpenButton.Enabled = $false
    $s.FolderButton.Enabled = $false
    $s.ResultLabel.Text = ''
    $s.Notices = New-Object System.Collections.Generic.List[string]
    Write-GuiLog ''
    $mode = ''
    if ($whatIf) { $mode = '（試しに実行。ファイルは書き換えません）' }
    $s.LastRun = @{ Header = ('■ {0}{1}　{2}' -f $entry.Label, $mode, (Format-GuiTime (Get-Date))); State = '実行中' }
    Write-GuiLog $s.LastRun.Header 'Blue'
    Write-GuiLog (Format-GuiCommandLine $entry.ToolPath $arguments $s.RunExclude) 'Gray'
    foreach ($folder in $s.RunExclude.Keys) { foreach ($l in @(Format-GuiSkipLines @($s.RunExclude[$folder] | ForEach-Object { $folder + '|' + $_ }))) { Write-GuiLog $l } }
    if ($entry.Console) {
        $consoleScript = New-GuiConsoleScript $entry.ToolPath $arguments $entry.Label -Exclude $s.RunExclude
        $s.LastConsoleScript = $consoleScript
        Write-GuiLog 'PowerShell の画面で実行しています。開いた画面の案内に沿って進めてください。' 'DarkYellow'
        if (-not $s.Quiet) {
            $exe = (Get-Process -Id $PID).Path
            Start-Process -FilePath $exe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"{0}"' -f $consoleScript))
        }
        $s.LastRun.State = 'PowerShell の画面で実行（その画面に出た文字は、ここには入りません）'
        Set-GuiResult $entry $arguments
        $s.RecentChanged = $false
        Update-GuiTree $s.Find.Text
        return
    }
    # ファイルの更新日時の細かさの違いを見込んで、少し前からにする
    $s.RunStarted = (Get-Date).AddSeconds(-2)
    $s.LastProgressText = ''
    $s.Run = Start-GuiToolRun $entry.ToolPath $arguments $s.RunExclude
    Set-GuiRunning $true
    $s.Timer.Start()
}

function Set-GuiRunning {
    param([bool] $Running)
    $s = $script:Gui
    if (-not $Running -and $s.RecentChanged) { $s.RecentChanged = $false; Update-GuiTree $s.Find.Text }
    $s.RunButton.Enabled = -not $Running
    $s.StopButton.Enabled = $Running
    $s.Tree.Enabled = -not $Running
    $s.Find.Enabled = -not $Running
    $s.Fields.Enabled = -not $Running
    if ($Running) {
        $s.Progress.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
        $s.Progress.MarqueeAnimationSpeed = 30
        $s.Status.Text = '実行しています…'
        $s.Status.BackColor = [System.Drawing.Color]::Empty
        $s.Form.Cursor = [System.Windows.Forms.Cursors]::AppStarting
    }
    else {
        $s.Progress.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
        $s.Progress.Value = 0
        $s.Form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
}

function Update-GuiRun {
    #     実行中のツールの出力を記録の欄に出す（タイマーから呼ぶ）
    $s = $script:Gui
    if (-not $s.Run) { $s.Timer.Stop(); return }
    try { $r = Receive-GuiToolRun $s.Run }
    catch {
        $s.Timer.Stop()
        $s.Run = $null
        Set-GuiRunning $false
        $s.LastRun.State = 'エラー: ' + $_.Exception.Message
        Write-GuiLog $s.LastRun.State 'Red'
        return
    }
    foreach ($m in $r.Messages) { Write-GuiLog $m.Text $m.Color -NoNewLine:$m.NoNewLine }
    Add-GuiNotice $s.Notices $r.Messages
    if ($r.Progress -and -not $r.Completed) {
        if ($r.Progress.Percent -ge 0 -and -not $r.Progress.Completed) {
            $s.Progress.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
            $s.Progress.Value = [Math]::Max(0, [Math]::Min(100, $r.Progress.Percent))
        }
        $s.LastProgressText = ('{0} {1}' -f $r.Progress.Activity, $r.Progress.Status).Trim()
        if ($r.Progress.Completed) { $s.LastProgressText = '' }
    }
    if (-not $r.Completed) {
        # 進み具合と、かかっている時間
        $text = $s.LastProgressText
        if (-not $text) { $text = '実行しています…' }
        $s.Status.Text = ('{0}（{1:N0} 秒）' -f $text, $r.Seconds)
    }
    if (-not $r.Completed) { return }
    $s.Timer.Stop()
    $s.Run = $null
    $s.LastState = $r
    Set-GuiRunning $false
    if ($r.Summary -and $r.Summary.Count -gt 0 -and $r.Summary.Text) {
        $more = ''
        if ($r.Summary.Count -gt 200) { $more = '（最初の 200 件）' }
        Write-GuiLog ('出力 {0} 件{1}:' -f $r.Summary.Count, $more) 'Gray'
        Write-GuiLog $r.Summary.Text
    }
    # 書き換えたときは、元に戻す処理を案内し、残したフォルダを覚える（その処理を選ぶと、最初から入る）
    $restore = @($s.Catalog.Tools | Where-Object { $_.LatestBackup })[0]
    if ($restore -and $s.Entry.Id -ne $restore.Id -and $s.RunArguments.Contains('BackupDir') -and (Get-GuiLatestBackup $s.RunArguments['BackupDir'] '') -eq $s.RunArguments['BackupDir']) {
        $s.LastBackupDir = [string]$s.RunArguments['BackupDir']
        Write-GuiLog ('間違えたときは、「{0}」で、書き換える前に戻せます。' -f $restore.Label) 'Gray'
    }
    if ($r.Succeeded) {
        Set-GuiResult $s.Entry $s.RunArguments $s.RunStarted
        # この結果（1 件でも出力のあったもの）を使う処理があれば案内し、できた Excel を覚える（その処理を選ぶと、最初から入る）
        $next = @($s.Catalog.Tools | Where-Object { @($_.LatestResult.Values) -contains $s.Entry.Id })[0]
        if ($next -and $r.Summary -and $r.Summary.Count -gt 0 -and $s.ResultPath -and [System.IO.Path]::GetExtension($s.ResultPath) -eq '.xlsx') {
            $s.LastResults[$s.Entry.Id] = $s.ResultPath
            if ($next.NextHint) { Write-GuiLog ($next.NextHint -f $next.Label) 'Gray' }
        }
        $s.LastRun.State = '終わりました（{0:N1} 秒）' -f $r.Seconds
        $s.Status.Text = '終わりました'
        if ($s.Notices.Count -eq 0) { Write-GuiLog $s.LastRun.State 'Green' }
        else {
            # 知らせは、出力の表に流れて見えなくなるので、最後にまとめてもう一度出す
            $count = '確かめてほしいこと {0} 件' -f $s.Notices.Count
            Write-GuiLog ''
            Write-GuiLog ($count + ':') 'DarkYellow'
            foreach ($l in (Format-GuiNotice $s.Notices)) { Write-GuiLog $l 'DarkYellow' }
            $written = @(Get-GuiNoticeTarget $s.Entry $s.RunArguments $s.ResultPath $s.RunStarted | Where-Object { Add-ResultNotice $_ $s.Notices })
            if ($written.Count -gt 0) { Write-GuiLog '結果のファイルにも書き足しました。' 'Gray' }
            $s.LastRun.State += '。' + $count
            Write-GuiLog $s.LastRun.State 'DarkYellow'
            $s.Status.Text += '。' + $count
            $s.Status.BackColor = [System.Drawing.Color]::FromArgb(255, 230, 153)
        }
        if ($s.ResultPath -and $s.OpenResult.Checked -and -not $s.Quiet) { Open-GuiPath $s.ResultPath }
    }
    else {
        $s.LastRun.State = $r.Error
        Write-GuiLog $r.Error 'Red'
        $s.Status.Text = $r.Error
        if ($r.Summary) {
            # 最後まで動いて失敗を知らせたとき（一部が失敗）は、できた結果も開けるようにする
            Set-GuiResult $s.Entry $s.RunArguments $s.RunStarted
            [void](Show-GuiMessage $r.Error -Warning)
        }
        elseif (-not $r.Stopped) { [void](Show-GuiMessage ('エラーで止まりました: ' + $r.Error) -Warning) }
    }
}

# 設定ファイル（Config）で出力先を決めるツールと、その設定を読む関数（ExcelTools.psm1）。出力先の欄が空なら、設定ファイルの出力先を開く
$script:ConfigOutDirReaders = @{ 'New-QualityReport.ps1' = 'Read-QualityReportConfig'; 'New-WeeklyReport.ps1' = 'Read-WeeklyReportConfig' }

function Get-GuiResultTarget {
    #     開く結果のファイル・フォルダ。ツールの一覧の Open の順に、引数にあって、あるもの。フォルダなら、Since（実行を始めた時刻）より
    #     あとにそのフォルダに書いた結果のファイル。Open の引数が無く、設定ファイル（Config）だけで実行したとき（品質評価・週次報告）は、
    #     設定ファイルの出力先（「送る」と同じ）。戻り値: @{ Path（ファイル。無ければ $null）; Dir（フォルダ。無ければ $null） }
    param($Entry, $Arguments, $Since)
    $paths = New-Object System.Collections.Generic.List[string]
    foreach ($name in $Entry.Open) {
        if ($Arguments.Contains($name)) { $paths.Add([System.Management.Automation.WildcardPattern]::Unescape([string](@($Arguments[$name])[0]))) }
    }
    $reader = $script:ConfigOutDirReaders[[string]$Entry.Tool]
    if ($reader -and $Arguments.Contains('Config') -and -not @($Entry.Open | Where-Object { $Arguments.Contains($_) }).Count) {
        try {
            Import-Module (Join-Path $PSScriptRoot 'ExcelTools.psm1') -DisableNameChecking
            $settings = & $reader ([string](@($Arguments['Config'])[0]))
            if ($settings.OutDir) { $paths.Add([string]$settings.OutDir) }
        }
        catch { }
    }
    foreach ($p in $paths) {
        if (Test-Path -LiteralPath $p -PathType Leaf) { return [pscustomobject]@{ Path = $p; Dir = (Split-Path -Parent $p) } }
        if (Test-Path -LiteralPath $p -PathType Container) {
            $file = $null
            if ($Since) { $file = Find-GuiNewResult $p $Since }
            return [pscustomobject]@{ Path = $file; Dir = $p }
        }
    }
    return [pscustomobject]@{ Path = $null; Dir = $null }
}

function Set-GuiResult {
    #     結果のファイル・フォルダ（Get-GuiResultTarget）を「結果を開く」「保存先のフォルダを開く」にする
    param($Entry, $Arguments, $Since)
    $s = $script:Gui
    $target = Get-GuiResultTarget $Entry $Arguments $Since
    if ($target.Dir) { $s.ResultPath = $target.Path; $s.ResultDir = $target.Dir }
    $s.OpenButton.Enabled = [bool]$s.ResultPath
    $s.FolderButton.Enabled = [bool]$s.ResultDir
    if ($s.ResultPath) { $s.ResultLabel.Text = $s.ResultPath } elseif ($s.ResultDir) { $s.ResultLabel.Text = $s.ResultDir }
}

function Wait-GuiRun {
    #     実行が終わるまで待つ（テスト用。タイマーの代わりに出力を受け取る）
    param([int] $TimeoutSeconds = 600)
    $s = $script:Gui
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ($s.Run) {
        Update-GuiRun
        [System.Windows.Forms.Application]::DoEvents()
        if ((Get-Date) -gt $deadline) { $null = Stop-GuiToolRun $s.Run; throw 'ツールが時間内に終わりませんでした' }
        Start-Sleep -Milliseconds 50
    }
}

function Open-GuiPath {
    param([string] $Path)
    try { Invoke-Item -LiteralPath $Path } catch { [void](Show-GuiMessage ('開けませんでした: {0}' -f $_.Exception.Message) -Warning) }
}

function Save-GuiCurrentValues {
    #     いまの処理の入力を、次に開いたときのために保存する。選んだときから変えていなければ、ほかの画面の入力を消さないように書かない
    #     （Ran: 実行したとき。変えていなくても、最後に実行した入力として書く）
    param([switch] $Ran)
    $s = $script:Gui
    if (-not $s.Entry) { return }
    $values = Get-GuiValuesToSave $s.Entry $s.CurrentFields (Get-GuiValues)
    $text = Get-GuiValuesText $values
    if ($Ran -or $text -cne $s.ShownText) {
        $s.Settings.Tools[$s.Entry.Id] = $values
        $s.ShownText = $text
        if ($Ran) { $s.Settings.Base.Remove('Tools/' + $s.Entry.Id) }
    }
    $s.Settings.LastTool = $s.Entry.Id
    $s.Settings.OpenResult = $s.OpenResult.Checked
    $s.Settings.ShowAdvanced = $s.ShowAdvanced.Checked
    try { Save-GuiSettings $s.Settings $s.SettingsPath } catch { }
}

function Copy-GuiCommand {
    #     同じことをする PowerShell のコマンドをクリップボードに写す（結果・書き換える前のファイルの保存先が空なら、既定の保存先を入れる）
    $s = $script:Gui
    $arguments = Get-GuiRunArguments
    if ($null -eq $arguments) { return }
    $backupDir = Get-GuiDefaultBackupDir $s.Entry $s.CurrentFields $arguments
    if ($backupDir) { $arguments['BackupDir'] = $backupDir }
    $text = Format-GuiCommandLine $s.Entry.ToolPath $arguments $s.RunExclude
    try { [System.Windows.Forms.Clipboard]::SetText($text); Write-GuiLog 'コマンドをクリップボードに写しました:' 'Gray' }
    catch { Write-GuiLog 'クリップボードに写せませんでした。次のコマンドを写してください:' 'DarkYellow' }
    Write-GuiLog $text
}

function Copy-GuiSupport {
    #     問い合わせに要ること（選んだ処理・入れた内容・ツールの版・記録）をまとめて、クリップボードに写す
    $s = $script:Gui
    $values = Get-GuiValues
    $last = 'まだ実行していません'
    $header = ''
    if ($s.LastRun) { $header = $s.LastRun.Header; $last = '{0} → {1}' -f $header.Substring(2), $s.LastRun.State }
    $inputs = @(Format-GuiInputLines @($s.Bindings | ForEach-Object { $_.Field }) $values)
    if ($s.WhatIfShown) { $inputs += '・試しに実行: ' + $(if ($s.WhatIf.Checked) { 'チェックあり' } else { 'チェックなし' }) }
    $s.LastSupport = Format-GuiSupportText @{
        Label = $s.Entry.Label; Id = $s.Entry.Id; LastRun = $last; Errors = $s.LastErrors; Inputs = $inputs; Log = (Select-GuiLogTail $s.Log.Text $header)
        Version = (Get-GuiToolsVersion); Install = (Get-GuiInstallText); Environment = (Get-GuiEnvironmentText); Time = (Get-Date)
    }
    # ほかのアプリがクリップボードを使っている間は写せないので、少し待ってくり返す
    try { [System.Windows.Forms.Clipboard]::SetDataObject($s.LastSupport, $true, 10, 100) }
    catch { throw 'クリップボードに写せませんでした。少し待ってから、もう一度押してください' }
    $text = "コピーしました。Teams やメールに貼り付け、「困っていること」を書いて送ってください。`n`nファイルの場所や、入れた文字・記録に出た文字（設計書の文など）も入っています。送る前に、見せてよい内容かを確かめてください。"
    if ($s.Entry.Console) { $text += "`n`nPowerShell の画面に文字が出ていれば、その画面の写真も一緒に送ってください。" }
    [void](Show-GuiMessage $text)
}

function New-GuiPicture {
    #     図を、画面の幅に合わせて縮めて見せる部品（縦にはスクロールする）。図をクリックすると、図のファイルを開く
    param([string] $Path)
    # ファイルを開いたままにしない（Install-ExcelTools の更新で書き換えられるように、写しを作ってから閉じる）
    $file = [System.Drawing.Image]::FromFile($Path)
    try { $source = New-Object System.Drawing.Bitmap($file) } finally { $file.Dispose() }
    $panel = New-Object System.Windows.Forms.Panel
    $panel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $panel.AutoScroll = $true
    $panel.BackColor = [System.Drawing.Color]::White
    $panel.Tag = $source
    $box = New-Object System.Windows.Forms.PictureBox
    $box.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::AutoSize
    $box.Tag = $Path
    $box.Cursor = [System.Windows.Forms.Cursors]::Hand
    $box.Add_Click({ Open-GuiPath $this.Tag })
    $box.Add_MouseEnter({ [void]$this.Parent.Focus() })
    $script:Gui.ToolTip.SetToolTip($box, 'クリックすると、図のファイルを開きます（拡大して見るとき）')
    $panel.Controls.Add($box)
    $panel.Add_Resize({ Update-GuiPicture $this })
    $panel.Add_Disposed({ if ($this.Tag) { $this.Tag.Dispose() } })
    Update-GuiPicture $panel
    return $panel
}

function Update-GuiPicture {
    #     図の大きさを、画面の幅に合わせる（元の大きさより大きくはしない）。PictureBox に縮めさせると文字がつぶれるので、縮めた図を作って見せる
    param($Panel)
    $source = $Panel.Tag
    if (-not $source -or $Panel.Controls.Count -eq 0) { return }
    $box = $Panel.Controls[0]
    $w = [Math]::Max(200, [Math]::Min($Panel.Width - [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth - 4, $source.Width))
    if ($box.Image -and $box.Image.Width -eq $w) { return }
    $small = New-Object System.Drawing.Bitmap($w, [int]($w * $source.Height / $source.Width))
    $g = [System.Drawing.Graphics]::FromImage($small)
    try {
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
        $g.DrawImage($source, (New-Object System.Drawing.Rectangle(0, 0, $small.Width, $small.Height)))
    }
    finally { $g.Dispose() }
    $old = $box.Image
    $box.Image = $small
    if ($old) { $old.Dispose() }
}

function New-GuiHelpForm {
    #     ツールの説明の画面を作る（表示はしない）。イメージ図のある処理では、「説明」と「イメージ図」をタブで切り替える
    param($Entry, [string] $Text, [switch] $Image)
    $s = $script:Gui
    $f = New-Object System.Windows.Forms.Form
    $f.Text = 'ツールの説明 - ' + $Entry.Label + '（' + $Entry.Tool + '）'
    $f.Font = $s.Form.Font
    $f.Size = New-Object System.Drawing.Size(1000, 760)
    $f.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $box = New-Object System.Windows.Forms.TextBox
    $box.Multiline = $true
    $box.ReadOnly = $true
    $box.ScrollBars = [System.Windows.Forms.ScrollBars]::Both
    $box.WordWrap = $false
    $box.Dock = [System.Windows.Forms.DockStyle]::Fill
    $box.Font = New-Object System.Drawing.Font([System.Drawing.FontFamily]::GenericMonospace, $s.Form.Font.Size)
    $box.Text = $Text -replace '\r?\n', "`r`n"
    if (-not $Entry.ImagePath) { $f.Controls.Add($box); return $f }
    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Dock = [System.Windows.Forms.DockStyle]::Fill
    $textPage = New-Object System.Windows.Forms.TabPage
    $textPage.Text = '説明'
    $textPage.Controls.Add($box)
    $imagePage = New-Object System.Windows.Forms.TabPage
    $imagePage.Text = 'イメージ図'
    $imagePage.Controls.Add((New-GuiPicture $Entry.ImagePath))
    $tabs.TabPages.Add($textPage)
    $tabs.TabPages.Add($imagePage)
    $f.Controls.Add($tabs)
    if ($Image) { $tabs.SelectedTab = $imagePage } else { $tabs.SelectedTab = $textPage }
    return $f
}

function Show-GuiToolHelp {
    #     ツールの説明（Get-Help）とイメージ図を別の画面で見せる。Image ならイメージ図を先に見せる
    param([switch] $Image)
    $s = $script:Gui
    $text = (Get-Help -Name $s.Entry.ToolPath -Full | Out-String -Width 120).Trim()
    if ($s.Quiet) { return $text }
    $f = New-GuiHelpForm $s.Entry $text -Image:$Image
    try { [void]$f.ShowDialog($s.Form) } finally { $f.Dispose() }
}

function Add-GuiNewsBar {
    #     画面のいちばん上に、まだ知らせていない変わったことを出す（「閉じる」か、ツールを実行すると消える）
    $s = $script:Gui
    $bar = New-Object System.Windows.Forms.TableLayoutPanel
    $bar.Dock = [System.Windows.Forms.DockStyle]::Top
    $bar.AutoSize = $true
    $bar.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $bar.BackColor = [System.Drawing.SystemColors]::Info
    $bar.ForeColor = [System.Drawing.SystemColors]::InfoText
    $bar.Padding = New-Object System.Windows.Forms.Padding(8, 6, 8, 6)
    $bar.ColumnCount = 2
    [void]$bar.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$bar.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
    $head = New-Object System.Windows.Forms.Label
    $head.Text = 'ツールが新しくなりました'
    $head.AutoSize = $true
    $head.Font = New-Object System.Drawing.Font($s.Form.Font, [System.Drawing.FontStyle]::Bold)
    $head.Margin = New-Object System.Windows.Forms.Padding(0, 6, 0, 2)
    $text = New-Object System.Windows.Forms.Label
    $text.Text = Format-GuiNews $s.News
    $text.AutoSize = $true
    # 幅いっぱいに置き、入らなければ折り返す
    $text.Dock = [System.Windows.Forms.DockStyle]::Fill
    $text.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 2)
    $close = New-GuiButton '閉じる'
    $close.BackColor = [System.Drawing.SystemColors]::Control
    $close.ForeColor = [System.Drawing.SystemColors]::ControlText
    $close.Add_Click({ Close-GuiNewsBar })
    $bar.Controls.Add($head, 0, 0)
    $bar.Controls.Add($close, 1, 0)
    $bar.Controls.Add($text, 0, 1)
    $bar.SetColumnSpan($text, 2)
    # あとから足した部品のほうが先に場所を取るので、残りを一覧と入力欄が使う。
    # 小さい窓で入力欄が無くならないよう、知らせの分は、まだ空の記録の欄を低くして空ける
    $bar.Add_SizeChanged({ $script:Gui.Right.RowStyles[5].Height = [Math]::Max(50, $script:GuiLogHeight - $script:Gui.NewsBar.Height) })
    $s.NewsBar = $bar
    $s.Form.Controls.Add($bar)
    $s.NewsText = $text
    $s.NewsClose = $close
    $s.NewsShown = $true
}

function Close-GuiNewsBar {
    #     知らせを消し、記録の欄の高さを元に戻す
    $s = $script:Gui
    if (-not $s.NewsShown) { return }
    $s.NewsShown = $false
    $s.NewsBar.Visible = $false
    $s.Right.RowStyles[5].Height = $script:GuiLogHeight
}

function New-GuiChangesForm {
    #     変わったことの一覧の画面を作る（表示はしない）
    $s = $script:Gui
    $f = New-Object System.Windows.Forms.Form
    $f.Text = '変わったこと - Excel ツール'
    $f.Font = $s.Form.Font
    $f.Size = New-Object System.Drawing.Size(720, 480)
    $f.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $box = New-Object System.Windows.Forms.TextBox
    $box.Multiline = $true
    $box.ReadOnly = $true
    $box.BackColor = [System.Drawing.SystemColors]::Window
    $box.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $box.Dock = [System.Windows.Forms.DockStyle]::Fill
    $box.Text = (Format-GuiChanges $s.Changes) -replace '\r?\n', "`r`n"
    $box.Select(0, 0)
    $f.Controls.Add($box)
    return $f
}

function Show-GuiChanges {
    #     変わったことの一覧を別の画面で見せる
    $s = $script:Gui
    if ($s.Quiet) { return (Format-GuiChanges $s.Changes) }
    $f = New-GuiChangesForm
    try { [void]$f.ShowDialog($s.Form) } finally { $f.Dispose() }
}

function Close-GuiWindow {
    #     閉じるとき: 実行中なら確かめて止め、入力を保存する
    param($ClosingArgs)
    $s = $script:Gui
    if ($s.Run) {
        if (-not (Show-GuiMessage '実行中です。中止して閉じますか？' -YesNo -Warning)) { $ClosingArgs.Cancel = $true; return }
        # ツールの後片付け（開いた Excel を閉じるなど）が終わるまで待つ（待たずに閉じると、Excel が残ることがある）
        $s.Status.Text = '中止しています…'
        $s.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $s.Form.Update()
        $null = Stop-GuiToolRun $s.Run -WaitSeconds 20
        $s.Run = $null
    }
    $s.Timer.Stop()
    Save-GuiWindowBounds
    Save-GuiCurrentValues
}

function Restore-GuiWindowBounds {
    #     前に閉じたときの画面の位置と大きさにする（どの画面にも入らないなら、真ん中に出す）
    $s = $script:Gui
    $m = [regex]::Match([string]$s.Settings.Window, '^(-?\d+),(-?\d+),(\d+),(\d+)(,max)?$')
    if (-not $m.Success) { return }
    $rect = New-Object System.Drawing.Rectangle([int]$m.Groups[1].Value, [int]$m.Groups[2].Value, [int]$m.Groups[3].Value, [int]$m.Groups[4].Value)
    if ($rect.Width -lt $s.Form.MinimumSize.Width -or $rect.Height -lt $s.Form.MinimumSize.Height) { return }
    if (@([System.Windows.Forms.Screen]::AllScreens | Where-Object { $_.WorkingArea.IntersectsWith($rect) }).Count -eq 0) { return }
    $s.Form.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
    $s.Form.Bounds = $rect
    if ($m.Groups[5].Success) { $s.Form.WindowState = [System.Windows.Forms.FormWindowState]::Maximized }
}

function Save-GuiWindowBounds {
    #     閉じるときの画面の位置と大きさ（最大化・最小化しているときは、元の大きさ）と、左の一覧の幅を覚える
    $s = $script:Gui
    $f = $s.Form
    $b = $f.Bounds
    if ($f.WindowState -ne [System.Windows.Forms.FormWindowState]::Normal) { $b = $f.RestoreBounds }
    $text = '{0},{1},{2},{3}' -f $b.X, $b.Y, $b.Width, $b.Height
    if ($f.WindowState -eq [System.Windows.Forms.FormWindowState]::Maximized) { $text += ',max' }
    $s.Settings.Window = $text
    $s.Settings.Splitter = $s.Split.SplitterDistance
}

Export-ModuleMember -Function *
