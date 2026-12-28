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


# 検索して、できた Excel の「置換後」に書き、「検索の結果から置き換える」で試す
$form = New-GuiWindow -SettingsPath "$work\settings.json" -Tool 'Search' -Quiet
$form.TopMost = $true
$form.Size = New-Object System.Drawing.Size(1180, 860)
$form.Show()
Wait-Paint 1500
$s = Get-GuiState
$marks = [ordered]@{ status = $s.Status; log = $s.Log }
$list = 'D:\受注管理システム\検索_20261228_101500.xlsx'
Set-GuiValue 'Pattern' '受注一覧'
Set-GuiValue 'Path' @($docs)
Set-GuiValue 'OutXlsx' $list
Invoke-GuiRun; Wait-GuiRun -TimeoutSeconds 120
Save-Shot $form 'search' $marks
# 「置換後」（G 列）に書く
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::Open($list, 'Update')
$e = $zip.GetEntry('xl/worksheets/sheet1.xml')
$r = New-Object IO.StreamReader($e.Open()); $x = $r.ReadToEnd(); $r.Dispose()
$new = @{ 2 = '顧客名の書き換え'; 3 = '顧客の書き換え'; 5 = '取引先の書き換え' }
foreach ($no in $new.Keys) { $x = [regex]::Replace($x, ('<c r="G{0}" s="(\d+)"\s*/>' -f $no), ('<c r="G{0}" s="$1" t="inlineStr"><is><t>{1}</t></is></c>' -f $no, $new[$no])) }
$e.Delete(); $w = New-Object IO.StreamWriter($zip.CreateEntry('xl/worksheets/sheet1.xml').Open(), (New-Object Text.UTF8Encoding($false))); $w.Write($x); $w.Dispose(); $zip.Dispose()
Select-GuiTool 'ReplaceFound'
Wait-Paint 1200
Save-Shot $form 'empty' $marks
Set-GuiValue 'OutXlsx' 'D:\受注管理システム\置換.xlsx'
Invoke-GuiRun; Wait-GuiRun -TimeoutSeconds 120
Save-Shot $form 'run' $marks
$form.Size = $form.MinimumSize
Wait-Paint 800
Save-Shot $form 'small' $marks
$form.Close()
