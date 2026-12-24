param([string]$Dir)
& "$PSScriptRoot/../../tools/Replace-Excel.ps1" '受注' '販売' $Dir -Force 6>$null | Out-Null
