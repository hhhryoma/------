$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
Add-Type -Namespace Shot -Name Native -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("dwmapi.dll")] public static extern int DwmGetWindowAttribute(System.IntPtr h, int a, out RECT r, int size);
public struct RECT { public int L, T, R, B; }
'@
[System.Windows.Forms.Application]::EnableVisualStyles()
try { Set-DisplayResolution -Width 1920 -Height 1080 -Force } catch { "resolution: $_" }
Start-Sleep -Seconds 2
"screen: $([System.Windows.Forms.Screen]::PrimaryScreen.Bounds)"
$families = @((New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object { $_.Name })
'fonts: ' + (@($families | Where-Object { $_ -match 'Gothic|Meiryo|Segoe UI$|Mincho|Consolas' }) -join ', ')
if (-not (Test-Path 'D:\')) { New-Item -ItemType Directory -Force C:\shotd | Out-Null; subst D: C:\shotd }
$docs = 'D:\受注管理システム\詳細設計'
New-Item -ItemType Directory -Force $docs | Out-Null
Copy-Item (Join-Path $repo 'docs/design-sample/*.xlsx') $docs

# 日本語の Windows と同じ字体で撮る（撮影用のコピーだけを変える）
$work = 'C:\shot'
New-Item -ItemType Directory -Force $work | Out-Null
Copy-Item -Recurse (Join-Path $repo 'tools') "$work\tools"
if ($families -contains 'Yu Gothic UI') {
    $p = "$work\tools\ExcelToolsGui.psm1"
    $t = [IO.File]::ReadAllText($p)
    $t = $t.Replace('$font = [System.Drawing.SystemFonts]::MessageBoxFont', "`$font = New-Object System.Drawing.Font('Yu Gothic UI', 9)")
    [IO.File]::WriteAllText($p, $t, (New-Object Text.UTF8Encoding($true)))
}
Import-Module "$work\tools\ExcelToolsGui.psm1" -DisableNameChecking

function Wait-Paint([int] $Ms = 700) { $end = (Get-Date).AddMilliseconds($Ms); while ((Get-Date) -lt $end) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 30 } }
function Save-Shot($Form, [string] $Name, $Marks) {
    [System.Windows.Forms.Cursor]::Position = New-Object System.Drawing.Point(1900, 1060)
    $Form.Activate(); Wait-Paint 1200
    $r = New-Object Shot.Native+RECT
    [void][Shot.Native]::DwmGetWindowAttribute($Form.Handle, 9, [ref]$r, 16)
    $w = $r.R - $r.L; $h = $r.B - $r.T
    $bmp = New-Object System.Drawing.Bitmap($w, $h)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($r.L, $r.T, 0, 0, $bmp.Size)
    $g.Dispose()
    $ms = New-Object IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $b = [Convert]::ToBase64String($ms.ToArray())
    for ($i = 0; $i -lt $b.Length; $i += 3000) { "@@PNG $Name " + $b.Substring($i, [Math]::Min(3000, $b.Length - $i)) }
    foreach ($k in @($Marks.Keys)) {
        $c = $Marks[$k]
        $q = $c.RectangleToScreen($c.ClientRectangle)
        '@@MARK {0} {1} {2} {3} {4} {5}' -f $Name, $k, ($q.X - $r.L), ($q.Y - $r.T), $q.Width, $q.Height
    }
    "@@SIZE $Name $w $h"
}

$settings = "$work\settings.json"
$form = New-GuiWindow -SettingsPath $settings -Tool 'Search' -Quiet
$form.TopMost = $true
$form.Size = New-Object System.Drawing.Size(1180, 860)
$form.Show()
Wait-Paint 1500
$s = Get-GuiState
$marks = [ordered]@{ find = $s.Find; tree = $s.Tree; title = $s.Title; summary = $s.Summary; fields = $s.FieldsHost; options = $s.ShowAdvanced.Parent; advanced = $s.ShowAdvanced; image = $s.ImageButton; help = $s.HelpButton; copy = $s.CopyButton; run = $s.RunButton; stop = $s.StopButton; progress = $s.Progress; log = $s.Log; open = $s.OpenButton; folder = $s.FolderButton; result = $s.ResultLabel }

# 1. 検索: 入力した状態 → 終わった状態
Set-GuiValue 'Pattern' '顧客コード'
Set-GuiValue 'Path' @($docs)
Set-GuiValue 'OutXlsx' 'D:\受注管理システム\検索_顧客コード.xlsx'
Save-Shot $form 'search-before' $marks
Invoke-GuiRun; Wait-GuiRun -TimeoutSeconds 120
Save-Shot $form 'search-after' $marks

# 2. 置換: 試しに実行
Select-GuiTool 'Replace'
Set-GuiValue 'Pattern' '顧客コード'
Set-GuiValue 'Replacement' '得意先コード'
Set-GuiValue 'Path' @($docs)
Set-GuiValue 'BackupDir' 'D:\受注管理システム\置換前'
Set-GuiValue 'OutXlsx' 'D:\受注管理システム\置換の一覧.xlsx'
$marks2 = [ordered]@{ whatif = $s.WhatIf }; foreach ($k in $marks.Keys) { $marks2[$k] = $marks[$k] }
Invoke-GuiRun; Wait-GuiRun -TimeoutSeconds 120
Save-Shot $form 'replace-try' $marks2

# 3. 絞り込み
$s.Find.Text = '差分'
Select-GuiTool 'Compare'
$old = 'D:\受注管理システム\詳細設計_v1.0'; $new = 'D:\受注管理システム\詳細設計_v1.1'
Set-GuiValue 'Old' $old
Set-GuiValue 'New' $new
$s.Log.Clear(); $s.Status.Text = ''
Save-Shot $form 'filter' $marks

# 5. よく使う処理の画面（見た目の確認だけに使う）
$s.Find.Text = ''
foreach ($id in 'Replace', 'Terms', 'Compare', 'Merge', 'JoinTable', 'Check', 'Consistency', 'Review', 'NewDoc', 'Bump', 'TestDraft') {
    Select-GuiTool $id
    foreach ($b in $s.Bindings) { if ($b.Field.Kind -ne 'Switch' -and $b.Field.Main) { Set-GuiValue $b.Field.Name $null } }
    $s.Log.Clear(); $s.Status.Text = ''
    Save-Shot $form "all-$id" @{}
}

# 4. イメージ図
$s.Find.Text = ''
Select-GuiTool 'Merge'
$help = New-GuiHelpForm $s.Entry (Show-GuiToolHelp) -Image
$help.StartPosition = 'CenterScreen'
$help.TopMost = $true
$help.Show()
Wait-Paint 1200
Save-Shot $help 'picture' @{}
$help.Close()
$form.Close()
