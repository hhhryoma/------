& (Join-Path $PSScriptRoot 'Invoke-Tests.ps1') -Filter 'Start-ExcelTools: (変わった|新しい版|どの処理でも|画面で処理|書き換える処理)'
Import-Module (Join-Path $PSScriptRoot '../tools/ExcelToolsGui.psm1') -Force -DisableNameChecking
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
function Save-Shot($c, $name) {
    [System.Windows.Forms.Application]::DoEvents()
    $b = New-Object System.Drawing.Bitmap($c.Width, $c.Height)
    $c.DrawToBitmap($b, (New-Object System.Drawing.Rectangle(0, 0, $c.Width, $c.Height)))
    $ms = New-Object System.IO.MemoryStream; $b.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $t = [Convert]::ToBase64String($ms.ToArray())
    for ($i = 0; $i -lt $t.Length; $i += 4000) { [Console]::WriteLine('@@PNG ' + $name + ' ' + $t.Substring($i, [Math]::Min(4000, $t.Length - $i))) }
}
$p = Join-Path $env:TEMP 'g.json'
[System.IO.File]::WriteAllText($p, '{ "LastTool": "Replace" }')
$f = New-GuiWindow -SettingsPath $p -Quiet
$f.Show(); $s = Get-GuiState
Save-Shot $f 'news'
$f.Size = $f.MinimumSize; Save-Shot $f 'news-min'
$s.NewsClose.PerformClick(); Save-Shot $f 'closed'
$g = New-GuiChangesForm; $g.Show(); Save-Shot $g 'list'; $g.Dispose()
$f.Close(); $f.Dispose()
