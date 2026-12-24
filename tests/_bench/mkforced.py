import sys,shutil,os,re
src,dst=sys.argv[1:3]
shutil.copytree(src,dst,dirs_exist_ok=True)
p=dst+'/ExcelTools.psm1'
t=open(p,encoding='utf-8-sig',newline='').read()
for a,b in ((r'(?m)^(\$script:AheadAfter\s*= )\d+',r'\g<1>0'),(r'(?m)^(\$script:AheadRest\s*= )\d+',r'\g<1>0'),(r'(\$Work\.Workers\.Add\()',r'$global:TestAhead++; \1')):
    t,n=re.subn(a,b,t); assert n==1,(a,n)
open(p,'w',encoding='utf-8-sig',newline='').write(t)
