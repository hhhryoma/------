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


function Save-Panel($Ctl, [string] $Name) {
    $q = $Ctl.RectangleToScreen($Ctl.ClientRectangle)
    $bmp = New-Object System.Drawing.Bitmap($q.Width, $q.Height)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($q.X, $q.Y, 0, 0, $bmp.Size); $g.Dispose()
    $ms = New-Object IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $b = [Convert]::ToBase64String($ms.ToArray())
    for ($i = 0; $i -lt $b.Length; $i += 3000) { "@@PNG $Name " + $b.Substring($i, [Math]::Min(3000, $b.Length - $i)) }
    "@@SIZE $Name $($q.Width) $($q.Height)"
}
[System.Windows.Forms.Cursor]::Position = New-Object System.Drawing.Point(1915, 1075)
$form.Location = New-Object System.Drawing.Point(0, 0)
$form.Size = New-Object System.Drawing.Size(1180, 1040)
Select-GuiTool 'CopyListed'; Save-Shot $form 'copylisted' @{}
$s.ShowAdvanced.Checked = $true
Wait-Paint 500
foreach ($c in @($s.FieldsHost.Parent, $s.FieldsHost.Parent.Parent)) { if ($c -is [System.Windows.Forms.SplitContainer]) { try { $c.SplitterDistance = $c.Height - 120 } catch { "split: $_" } } }
Select-GuiTool 'Search'; Save-Shot $form 'search-adv' @{}
foreach ($t in (Get-GuiCatalog).Tools) {
    Select-GuiTool $t.Id
    Wait-Paint 250
    $h = $s.FieldsHost
    $total = $h.DisplayRectangle.Height; $view = $h.ClientSize.Height; $y = 0; $n = 0
    "@@INFO $($t.Id) total=$total view=$view"
    while ($true) {
        $h.AutoScrollPosition = New-Object System.Drawing.Point(0, $y)
        Wait-Paint 180
        $top = -$h.AutoScrollPosition.Y
        Save-Panel $h ('adv-{0}-{1}-{2}' -f $t.Id, $n, $top)
        $n++
        if ($top + $view -ge $total -or $n -gt 6) { break }
        $y = $top + $view
    }
}
$form.Close()
