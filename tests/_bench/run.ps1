param($Base)
$ErrorActionPreference='Stop'; [Console]::OutputEncoding=[Text.Encoding]::UTF8
$b=$PSScriptRoot; $r=$PWD.Path; $new="$r/tools/Search-Excel.ps1"; $old="$Base/tools/Search-Excel.ps1"
"計測 $($PSVersionTable.PSVersion) CPU $([Environment]::ProcessorCount)"
foreach($a in @('b480','受注番号'),@('b480','\d{4}'),@('b96','受注番号'),@('b96','見つからない語'),@('uniq','受注'),@('uniq','見つからない語')) { & $b/q.ps1 "$r/$($a[0])" $a[1] $new $old }
