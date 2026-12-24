# 共有文字列の書き方をばらばらにしたブックを作る
import random,zipfile,sys,os
seed=int(sys.argv[1]); out=sys.argv[2]; random.seed(seed); os.makedirs(out,exist_ok=True)
ns='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'; rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
W=['受注','番号','ID','id','si','t','r','preserve','在庫','12','2026','a&amp;b','a&gt;b','&#21463;注','受_x000D_注','改行\n受注','改行\r\n受注',' 受注','ＩＤ','ｼﾞｭ','sst','xml','_x0041_','Id番号','ß','K']
def txt(): return ''.join(random.choice(W) for _ in range(random.randint(0,4)))
def t(x): return f'<t xml:space="preserve">{x}</t>' if random.random()<.4 else f'<t>{x}</t>'
def si():
    k=random.random()
    if k<.55: return '<si>'+t(txt())+'</si>'
    if k<.62: return '<si/>'
    if k<.66: return '<si />'
    if k<.70: return '<si><t/></si>'
    if k<.80: return '<si>'+''.join('<r><rPr><b/><sz val="11"/></rPr>'+t(txt())+'</r>' for _ in range(random.randint(1,3)))+'</si>'
    if k<.86: return '<si><r >'+t('受')+'</r><r>'+t('注')+'</r></si>'
    if k<.94: return '<si>'+t(txt())+f'<rPh sb="0" eb="1">{t(txt())}</rPh><phoneticPr fontId="1"/></si>'
    return '<si\n>\n '+t(txt())+'\n</si>'
for f in range(14):
    n=random.choice([0,1,5,40,200,900]); L=[si() for _ in range(n)]; sep=random.choice(['','','\n ','\r\n'])
    x='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<sst %s count="9" uniqueCount="9">'%ns+sep.join(L)+'</sst>'
    m=random.random(); x0=x
    if m<.06: x=x[:int(len(x)*.7)]
    elif m<.10: x=x.replace('<sst '+ns,'<x:sst xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"').replace('</sst>','</x:sst>').replace('<si','<x:si').replace('</si','</x:si').replace('<t','<x:t').replace('</t','</x:t').replace('<r','<x:r').replace('</r','</x:r').replace('<ph','<x:ph').replace('<x:x:','<x:')
    elif m<.14: x=x.replace('</sst>','<!-- 受注 --></sst>')
    elif m<.18: x=x.replace('</sst>','<extLst><ext uri="受注"/></extLst></sst>')
    elif m<.21: x=x.replace('</t>','</u>',1)
    cells=''.join('<row r="%d">'%(r+1)+''.join('<c r="%s%d" t="s"><v>%d</v></c>'%(c,r+1,random.randint(0,max(n,1))) for c in 'ABC')+'</row>' for r in range(max(3,n//2)))
    P={'[Content_Types].xml':'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
     '_rels/.rels':f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="a" Type="{rel}/officeDocument" Target="{random.choice(["xl/workbook.xml","/xl/workbook.xml","./xl/workbook.xml"])}"/></Relationships>',
     'xl/workbook.xml':f'<workbook {ns} xmlns:r="{rel}"><sheets><sheet name="S" sheetId="1" r:id="s"/></sheets></workbook>',
     'xl/_rels/workbook.xml.rels':f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="{rel}/worksheet" Target="{random.choice(["worksheets/sheet1.xml","../xl/worksheets/sheet1.xml","/xl/worksheets/sheet1.xml","worksheets//sheet1.xml"])}"/><Relationship Id="t" Type="{rel}/sharedStrings" Target="sharedStrings.xml"/></Relationships>',
     'xl/sharedStrings.xml':x,'xl/worksheets/sheet1.xml':f'<worksheet {ns}><sheetData>{cells}</sheetData></worksheet>'}
    with zipfile.ZipFile(f'{out}/f{seed}_{f:02}.xlsx','w',zipfile.ZIP_DEFLATED) as z:
        for k,v in P.items(): z.writestr(k,v.encode('utf-8'))
