#     Install-ExcelTools.ps1 で入れたツールを、使っている間に入れ替えないための目印（入れたフォルダの「使用中.lock」）。
#     ツールの画面と「送る」は、動いている間このファイルを開いておく。更新は、だれも開いていないときだけ行う
#     （動いている途中で入れ替えると、新しいファイルと古いファイルが混ざって動く）。
#     開いた印は、プロセスが終われば強制終了でも外れるので、残って更新できなくなることは無い。
#     更新の途中のファイルを読まないよう、ほかのモジュールより先に読み込むので、ExcelTools.psm1 とは分けてある

function Enter-ToolsUse {
    #     使っている印を付ける。更新の途中なら、終わるまで待つ（WaitSeconds まで）。戻り値は Exit-ToolsLock に渡す
    #     （Install-ExcelTools.ps1 で入れたツールではないとき・印を付けられないときは $null。そのまま使える）
    param([string] $ToolsDir, [int] $WaitSeconds = 60)
    $dir = Split-Path -Parent $ToolsDir
    if (-not $dir -or -not (Test-Path -LiteralPath (Join-Path $dir 'install.json'))) { return $null }
    $until = (Get-Date).AddSeconds($WaitSeconds)
    while ($true) {
        try { return [System.IO.File]::Open((Join-Path $dir '使用中.lock'), [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read) }
        catch [System.IO.IOException] { if ((Get-Date) -ge $until) { return $null } }
        catch { return $null }
        Start-Sleep -Milliseconds 200
    }
}

function Enter-ToolsUpdate {
    #     入れ替える間、ほかの画面や「送る」が使い始めないようにする。戻り値: InUse（ほかで使っている）・Handle（Exit-ToolsLock に渡す）。
    #     同時に閉じた画面を見分けるため、使っていても少しだけ待つ
    param([string] $InstallDir, [int] $WaitMilliseconds = 1000)
    $until = (Get-Date).AddMilliseconds($WaitMilliseconds)
    while ($true) {
        try {
            $handle = [System.IO.File]::Open((Join-Path $InstallDir '使用中.lock'), [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
            return [pscustomobject]@{ InUse = $false; Handle = $handle }
        }
        catch [System.IO.IOException] { if ((Get-Date) -ge $until) { return [pscustomobject]@{ InUse = $true; Handle = $null } } }
        catch { return [pscustomobject]@{ InUse = $false; Handle = $null } }
        Start-Sleep -Milliseconds 200
    }
}

function Exit-ToolsLock {
    param($Handle)
    if ($Handle) { $Handle.Dispose() }
}

Export-ModuleMember -Function *
