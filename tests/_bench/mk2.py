# sales.xlsx を、Excel が保存するときと同じ形（共有文字列・UTF-8 のままの文字）に書き直す
import zipfile,re,html,sys
src,dst=sys.argv[1:3]
zi=zipfile.ZipFile(src); x=zi.read('xl/worksheets/sheet1.xml').decode()
idx={}; lst=[]
if 't="inlineStr"' in x:
    def f(m):
        t=html.unescape(m[2])
        if t not in idx: idx[t]=len(lst); lst.append(t)
        return f'<c {m[1]} t="s"><v>{idx[t]}</v></c>'
    x=re.sub(r'<c ([^>]*?) t="inlineStr"><is><t[^>]*>([^<]*)</t></is></c>',f,x)
x=re.sub(r' t="n"','',x); x=x.replace('<v></v>','<v>0</v>').replace('<v />','<v>0</v>').replace('<v/>','<v>0</v>')
zo=zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED)
for n in zi.namelist():
    b=zi.read(n)
    if n=='xl/worksheets/sheet1.xml': b=x.encode()
    if lst and n=='[Content_Types].xml' and b'sharedStrings' not in b: b=b.replace(b'</Types>',b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
    if lst and n=='xl/_rels/workbook.xml.rels' and b'sharedStrings' not in b: b=b.replace(b'</Relationships>',b'<Relationship Id="rIdSST" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
    if n=='xl/sharedStrings.xml' and lst: continue
    zo.writestr(n,b)
if lst: zo.writestr('xl/sharedStrings.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+''.join(f'<si><t>{html.escape(s,False)}</t></si>' for s in lst)+'</sst>')
zo.close(); print(len(lst),x[600:1500])
