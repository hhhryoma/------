# ツールで作ったブックを、Excel が保存したときと同じ形（共有文字列・UTF-8 のままの文字・空の <v> なし）に直す
import zipfile,re,html,sys,os,glob
def conv(src,dst):
    zi=zipfile.ZipFile(src); idx={}; lst=[]; out={}
    names=zi.namelist()
    if 'xl/sharedStrings.xml' in names: raise SystemExit('sst あり: '+src)
    def f(m):
        t=html.unescape(m[2])
        if t not in idx: idx[t]=len(lst); lst.append(t)
        return f'<c {m[1]} t="s"><v>{idx[t]}</v></c>'
    for n in names:
        b=zi.read(n)
        if n.startswith('xl/worksheets/sheet'):
            x=b.decode(); x=re.sub(r'<c ([^>]*?) t="inlineStr"><is><t[^>]*>([^<]*)</t></is></c>',f,x)
            x=re.sub(r' t="n"','',x); x=re.sub(r' t="inlineStr"></c>','/>',x); x=re.sub(r'(<c [^>/]*)></c>',r'\1/>',x); x=re.sub(r'<v>\s*</v>|<v ?/>','<v>0</v>',x); b=x.encode()
        out[n]=b
    out['[Content_Types].xml']=out['[Content_Types].xml'].replace(b'</Types>',b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
    out['xl/_rels/workbook.xml.rels']=out['xl/_rels/workbook.xml.rels'].replace(b'</Relationships>',b'<Relationship Id="rIdSST" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
    out['xl/sharedStrings.xml']=('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+''.join(f'<si><t xml:space="preserve">{html.escape(s,False)}</t></si>' for s in lst)+'</sst>').encode()
    os.makedirs(os.path.dirname(dst),exist_ok=True)
    with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as zo:
        for n,b in out.items(): zo.writestr(n,b)
    return sum(out[n].count(b'inlineStr') for n in out if 'worksheets' in n)
if __name__=='__main__':
    s,d,k=sys.argv[1],sys.argv[2],int(sys.argv[3])
    left=0
    for f in sorted(glob.glob(s+'/*.xlsx')):
        for i in range(1,k+1): left+=conv(f,f'{d}/案件{i}/'+os.path.basename(f))
    print('直接書きの残り',left)
