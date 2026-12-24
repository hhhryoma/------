import zipfile,random
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
CT='<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
sst=['受注番号','ID','顧客コード','AB12','受注\r\n一覧','受注_x000D_\n番号','&lt;受注&gt;','１２３','ＩＤ','TRUE','  前空白','時間','007','a&amp;b','=受注','かﾞ']
SST=f'<sst xmlns="{NS}">'+''.join(f'<si><t xml:space="preserve">{s}</t></si>' for s in sst)+'<si><r><t>受注</t></r><r><t>番号</t></r><rPh sb="0" eb="1"><t>ジュチュウ</t></rPh></si></sst>'
STY=f'''<styleSheet xmlns="{NS}"><numFmts count="3"><numFmt numFmtId="170" formatCode="%s"/><numFmt numFmtId="171" formatCode="yyyy/m/d"/><numFmt numFmtId="172" formatCode="0.00E+00"/></numFmts><cellXfs count="6"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="170"/><xf numFmtId="171"/><xf numFmtId="46"/><xf numFmtId="172"/></cellXfs></styleSheet>'''
def book(name,sheets,fmt='[h]:mm',enc=None,sst=SST):
    with zipfile.ZipFile('edge/'+name,'w',zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml',CT)
        z.writestr('_rels/.rels',f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="{R}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml',f'<workbook xmlns="{NS}" xmlns:r="{R}"><sheets>'+''.join(f'<sheet name="S{i+1}" sheetId="{i+1}" r:id="s{i+1}"/>' for i in range(len(sheets)))+'</sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+''.join(f'<Relationship Id="s{i+1}" Type="{R}/worksheet" Target="worksheets/sheet{i+1}.xml"/>' for i in range(len(sheets)))+f'<Relationship Id="t" Type="{R}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="y" Type="{R}/styles" Target="styles.xml"/></Relationships>')
        z.writestr('xl/sharedStrings.xml',sst); z.writestr('xl/styles.xml',STY%fmt.replace('"','&quot;'))
        for i,s in enumerate(sheets):
            b=s if isinstance(s,bytes) else s.encode('utf-8'); z.writestr(f'xl/worksheets/sheet{i+1}.xml',b)
def ws(rows,after='',ns=f'xmlns="{NS}"',before=''): return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<worksheet {ns}><cols><col min="1" max="2" width="3"/></cols><sheetData>{before}{rows}</sheetData>{after}</worksheet>'
row=lambda n,c:f'<row r="{n}" spans="1:9" ht="12.5">{c}</row>'
forms=[]
for i in range(18): forms.append(f't="s"><v>{i}</v>')
forms+=['t="s"><v>007</v>','t="s"><v> 1 </v>','t="s"><v>+1</v>','t="s"><v>99</v>','t="s"><f>A1&amp;"受注"</f><v>0</v>','t="s">',
 '><v>12</v>','><v>-0.5</v>','><v>1E+20</v>','><v>1.5E-7</v>','><v>1e3</v>','><v>NaN</v>','><v>Infinity</v>','><v>1.7E+309</v>','><v>受注</v>','><v>0.30000000000000004</v>','s="1"><v>46024</v>','s="1"><v>46024.5</v>','s="1"><v>0.25</v>','s="2"><v>1.3125</v>','s="2" t="n"><v>1.5</v>','s="3"><v>59</v>','s="4"><v>1.1</v>','s="5"><v>123456</v>','s="1"><v>99999999</v>',' s="0" ><v>3</v>',
 't="b"><v>1</v>','t="b"><v>0</v>','t="b"><f>TRUE()</f><v>1</v>','t="e"><v>#N/A</v>','t="str"><v>受注番号</v>','t="str"><f>"受"&amp;"注"</f><v>受注</v>','t="str"><f>"受注"</f><v></v>','><f>SUM(A1:A3)</f><v>12</v>','><f>SUM(受注)</f><v>3</v>','><f>受注!A1</f>','><f>受注一覧!A1</f><v/>','t="str"><v>改行_x000D_\n受注</v>','t="str"><v>&#21463;&#27880;</v>','t="str"><v><![CDATA[受注]]></v>','t="str"><v>受<!-- x -->注</v>',
 't="d"><v>2026-10-01T09:30:00</v>','t="d"><v>受注</v>','t="inlineStr"><is><t>受注番号</t></is>','t="inlineStr"><is><t xml:space="preserve"> ID </t></is>','t="inlineStr"><is><r><t>受</t></r><r><rPr><b/></rPr><t>注</t></r></is>','t="inlineStr"><is><t>受</t><rPh sb="0" eb="1"><t>ジュ</t></rPh><t>注</t></is>','t="inlineStr"><is><t/></is>','t="inlineStr"><is><t>ＩＤ と１２３</t></is>','t="inlineStr"><is><t>か\u3099 a>b</t></is>','t="inlineStr"><is><t>a\r\nb 受注</t></is>','t="inlineStr"><is></is>','t="inlineStr">',
 '><f t="shared" ref="A1:A9" si="0">B10+AB12</f><v>1</v>','><f t="shared" si="0"/><v>2</v>','><f t="shared" si="0"></f><v>2</v>','><f t="array" ref="A1">SUM(受注*2)</f><v>2</v>','><f>_xlfn.IFS(A1,"x")</f><v>2</v>','cm="1"><f>FILTER(A1:A3,1)</f><v>4</v>','t="s" s="1"><v>0</v>']
tricky=lambda f:any(k in f for k in('CDATA','<!--','_x'))
def col(i):
    s=''
    while i: i,r=divmod(i-1,26); s=chr(65+r)+s
    return s
def cells(fs,rw): return ''.join(f'<c r="{col(i+1)}{rw}" {f}</c>'.replace('" >','">').replace('" ><','"><') for i,f in enumerate(fs))
empt='<c r="ZA1" s="1"/><c r="ZB1" /><c r="ZC1"></c><c r="ZD1" t="n" s="1"></c>'
after='<mergeCells count="2"><mergeCell ref="A1:A3"/><mergeCell ref="B1:C2"/></mergeCells><conditionalFormatting sqref="A1"><cfRule type="expression"><formula>受注</formula></cfRule></conditionalFormatting><dataValidations><dataValidation type="list" sqref="B2:B5"><formula1>"受注,ID"</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A1" display="受注"/></hyperlinks><headerFooter><oddHeader>&amp;L受注&amp;R12</oddHeader></headerFooter><rowBreaks/>'
one=[ws(row(3,cells([f],3)+empt)+row(4,''),after) for f in forms]          # 1 シート 1 つ（ほかのセルに影響されない）
book('one.xlsx',one)
book('one_hours.xlsx',one,fmt='[h]"時間"mm"ID"')
allf=[f for f in forms if not tricky(f)]
book('mix.xlsx',[ws(row(1,cells(allf,1)+empt)+row(2,empt.replace('1"','2"'))+'<row r="3"/>'+row(4,cells(allf[::-1],4)),after), ws(row(1,cells(forms,1)))])
noR=''.join(f'<c {f}</c>' for f in allf[:20])
book('nor.xlsx',[ws(f'<row>{noR}</row><row>{noR}</row><row r="9">{noR}</row><row>{noR}</row>'), ws(row(1,'<c r="A1" s="1"/><c r="B1" t="s"><v>3</v></c><c t="s"><v>0</v></c><c r="F1" s="2"/><c t="s"><v>0</v></c>')+'<row><c t="s"><v>0</v></c></row>'), ws("<row r='1'><c r='A1' t='s'><v>0</v></c><c t='s' r='B1'><v>0</v></c></row>"),
 ws(row(2,'<c r="A2" s="1"/>')+'<row spans="1:2"><c t="s"><v>0</v></c></row>')])
p=ws(row(1,cells(allf[:40],1))).replace('<worksheet xmlns=','<x:worksheet xmlns:x=').replace('</worksheet>','</x:worksheet>')
import re
p=re.sub(r'<(/?)(?!x:|\?)(\w+)',r'<\1x:\2',p)
book('prefix.xlsx',[p])
base=ws(row(1,cells(allf[:60],1)),after)
book('enc.xlsx',[base.replace('UTF-8','UTF-16').encode('utf-16'),b'\xef\xbb\xbf'+base.encode(),base.replace('UTF-8','Shift_JIS').replace('\u3099','').encode('cp932','replace'),base.replace(' encoding="UTF-8"','').encode(),base.split('?>',1)[1].strip().encode(), base.replace('UTF-8','utf-16').encode('utf-16-le')])
book('bad1.xlsx',[base.encode().replace('受注'.encode(),b'\xff\xfe',1)]); book('bad2.xlsx',[base[:-30]]); book('bad3.xlsx',[base.replace('<sheetData>','<sheetData><row r="1"><c r="A1"/></c>')])
book('dtd.xlsx',[base.replace('<worksheet','<!DOCTYPE x><worksheet',1)])
random.seed(3)
big=''.join(row(r,''.join(f'<c r="{col(c)}{r}" {random.choice(allf)}</c>' for c in range(1,30) if random.random()<.8)) for r in range(1,150))
many='<sst xmlns="%s">'%NS+''.join(f'<si><t>受注{i}</t></si>' for i in range(600))+''.join(f'<si><t>ID{i}</t></si>' for i in range(150))+'</sst>'
book('big.xlsx',[ws(big,after)]); book('many.xlsx',[ws(''.join(row(r,''.join(f'<c r="{col(c)}{r}" t="s"><v>{random.randrange(750)}</v></c>' for c in range(1,30))) for r in range(1,150)),after)],sst=many)
