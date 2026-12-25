# ツールの写しの関数を、時間を測る関数で包む。使い方: mkprof.py ツール名 出力先
import re,sys,os,shutil,glob
tool,out=sys.argv[1],sys.argv[2]; src='tools/'; os.makedirs(out,exist_ok=True)
for f in glob.glob(src+'*.ps*1')+glob.glob(src+'*.psd1'): shutil.copy(f,out)
for d in ('templates','consistency','gui'):
    if os.path.isdir(src+d): shutil.copytree(src+d,out+'/'+d,dirs_exist_ok=True)
W='''function %s { $global:PS_.Push($global:PC_); $global:PC_=0.0; $sw_=[Diagnostics.Stopwatch]::StartNew(); try { %s @args } finally { $e_=$sw_.Elapsed.TotalMilliseconds; $global:PT_["%s"]+=$e_-$global:PC_; $global:PI_["%s"]+=$e_; $global:PN_["%s"]+=1; $global:PC_=$global:PS_.Pop()+$e_ } }
'''
def wrap(p):
    s=open(p,encoding='utf-8-sig',newline='').read().replace('\r\n','\n')
    names=re.findall(r'(?m)^function ([\w-]+)',s); add=''
    alltext=''.join(open(f,encoding='utf-8-sig').read() for f in glob.glob(src+'*.ps*1'))
    for n in names:
        if re.search(r'(?<![\w-])'+n+r'(?![\w-])[^\n|;]*\s-\w+:[$(]',alltext): continue   # -Switch:$x は @args で渡せない
        body=s[re.search(r'(?m)^function '+n+r'(?![\w-])',s).start():]; body=body[:body.index('\n}')]
        if 'ValueFromPipeline' in body or re.search(r'(?m)^\s*(process|begin)\s*\{',body) or '$input' in body or '$PSBoundParameters' in body or '$MyInvocation' in body or 'CmdletBinding' in body: continue
        s=re.sub(r'(?m)^function '+n+r'(?![\w-])','function '+n+'_0',s); add+=W%(n,n+'_0',n,n,n)
    return s,add
s,add=wrap(f'{out}/{tool}.ps1'); m=re.search(r'(?m)^function ',s); s=s[:m.start()]+add+s[m.start():]; open(f'{out}/{tool}.ps1','w',encoding='utf-8-sig').write(s)
s,add=wrap(f'{out}/ExcelTools.psm1'); i=s.rindex('Export-ModuleMember'); s=s[:i]+add+s[i:]; open(f'{out}/ExcelTools.psm1','w',encoding='utf-8-sig').write(s)
