import re,shutil
import os; d='ahead/'; os.makedirs(d,exist_ok=True)
for f in ('Search-Excel.ps1','ExcelTools.psm1'): shutil.copy('tools/'+f,d+f)
p=d+'Search-Excel.ps1'; s=open(p,encoding='utf-8-sig',newline='').read()
for n,v in (('aheadFiles','1'),('aheadAfter','0'),('aheadRest','0')):
    s,k=re.subn(r'(?m)^(\$%s\s*= )\d+'%n,r'\g<1>'+v,s); assert k==1,n
a='$files.Count - $index -ge 4 -and'; assert s.count(a)==1; s=s.replace(a,'$true -and')
a='    $workers = New-Object System.Collections.Generic.List[object]'; assert s.count(a)==1; s=s.replace(a,'    $global:AheadStarted++\r\n'+a)
open(p,'w',encoding='utf-8-sig',newline='').write(s)
