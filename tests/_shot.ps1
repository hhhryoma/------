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


# 読まないファイルを置いて、知らせの出る状態にする
foreach ($n in '旧_画面設計書.doc', 'メモ.csv', '説明資料.pptx') { [IO.File]::WriteAllText((Join-Path $docs $n), 'x') }
$settings = "$work\settings.json"
$form = New-GuiWindow -SettingsPath $settings -Tool 'Search' -Quiet
$form.TopMost = $true
$form.Size = New-Object System.Drawing.Size(1180, 860)
$form.Show()
Wait-Paint 1500
$s = Get-GuiState
$marks = [ordered]@{ status = $s.Status; log = $s.Log }
Set-GuiValue 'Pattern' '顧客コード'
Set-GuiValue 'Path' @($docs)
Set-GuiValue 'OutXlsx' 'D:\受注管理システム\検索_顧客コード.xlsx'
Invoke-GuiRun; Wait-GuiRun -TimeoutSeconds 120
Save-Shot $form 'search' $marks
Select-GuiTool 'Replace'
Set-GuiValue 'Pattern' '顧客コード'
Set-GuiValue 'Replacement' '得意先コード'
Set-GuiValue 'Path' @($docs)
Set-GuiValue 'OutXlsx' 'D:\受注管理システム\置換の一覧.xlsx'
Invoke-GuiRun; Wait-GuiRun -TimeoutSeconds 120
Save-Shot $form 'replace' $marks
$form.Size = $form.MinimumSize
Wait-Paint 800
Save-Shot $form 'small' $marks
$form.Close()
