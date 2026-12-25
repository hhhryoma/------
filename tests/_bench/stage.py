# 段ごとの経過時間を出す写しを作る。使い方: stage.py 元のツールのフォルダ 出力先
import sys,shutil,os
src,out=sys.argv[1],sys.argv[2]
shutil.copytree(src,out,dirs_exist_ok=True)
p=out+'/Join-ExcelTable.ps1'; s=open(p,encoding='utf-8-sig',newline='').read().replace('\r\n','\n')
marks=[("$ErrorActionPreference = 'Stop'\n",'開始',0),("$NoHeaderName = '（見出しなし）'",'モジュール',1),("$searchArgs = @{",'ファイル一覧',1),("$sheets = New-Object System.Collections.Generic.List[object]\nforeach ($f in $files)",'検索と DesignBooks',1),
("    $forms = Select-TableForm $all",'表を探す1',1),("$tables = New-Object System.Collections.Generic.List[object]\nforeach ($s in $sheets) {",'形を決める',1),("if ($tables.Count -eq 0) { throw",'表を探す2',1),("$objects = New-Object System.Collections.Generic.List[object]\n",'列',1),
("$logRows = New-Object System.Collections.Generic.List[object]\n",'行をつなげる',1),("if ($outPath) {\n    $width",'結果の表',1),("\n$objects\n\n# .SYNOPSIS",'保存',1)]
for m,name,before in marks:
    assert s.count(m)==1,(m,s.count(m))
    add=f"$global:ST_ += ,@('{name}', $global:SW_.ElapsedMilliseconds)\n"
    s=s.replace(m,(add+m) if before else (m+add))
open(p,'w',encoding='utf-8-sig',newline='').write(s.replace('\n','\r\n'))
