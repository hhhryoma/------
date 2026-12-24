# 文字のほとんどが違う一覧（8,000 行 x 8 列）を 3 つ作る
import zipfile,random,os,sys
random.seed(1); ns='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'; rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; pk='http://schemas.openxmlformats.org/package/2006/relationships'
w='出荷 在庫 請求 画面 確認 担当 登録 変更 削除 帳票 連携 夜間 処理 エラー'.split(); os.makedirs(sys.argv[1],exist_ok=True)
for f in range(3):
    S=[];rows=[]
    for r in range(1,8001):
        c=''
        for k,col in enumerate('ABCDEFGH'): S.append(''.join(random.choice(w) for _ in range(8))+str(r*10+k)); c+=f'<c r="{col}{r}" t="s"><v>{len(S)-1}</v></c>'
        rows.append(f'<row r="{r}">{c}</row>')
    for i in range(0,64000,3000): S[i]='受注'+S[i]
    with zipfile.ZipFile(f'{sys.argv[1]}/u{f}.xlsx','w',zipfile.ZIP_DEFLATED) as o:
        o.writestr('_rels/.rels',f'<Relationships xmlns="{pk}"><Relationship Id="a" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        o.writestr('xl/workbook.xml',f'<workbook {ns} xmlns:r="{rel}"><sheets><sheet name="S" sheetId="1" r:id="s"/></sheets></workbook>')
        o.writestr('xl/_rels/workbook.xml.rels',f'<Relationships xmlns="{pk}"><Relationship Id="s" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="t" Type="{rel}/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
        o.writestr('xl/sharedStrings.xml',f'<sst {ns}>'+''.join(f'<si><t>{s}</t></si>' for s in S)+'</sst>')
        o.writestr('xl/worksheets/sheet1.xml',f'<worksheet {ns}><sheetData>'+''.join(rows)+'</sheetData></worksheet>')
