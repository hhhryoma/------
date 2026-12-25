# 乱した一覧のブックを作る。使い方: mkj.py 出力先 個数
import sys,os,random,datetime
import openpyxl
from openpyxl.styles import Alignment
out,n=sys.argv[1],int(sys.argv[2]); os.makedirs(out,exist_ok=True)
VAR={'No':['No','No.','Ｎｏ','№','項番','#','ID'],'件名':['件名','件 名','件　名','件名\n','タイトル'],'状態':['状態','状 態','ステータス'],'期限':['期限','期限.','期 限'],
 '担当':['担当','担当者','担　当'],'備考':['備考','備考','ﾋﾞｺｳ','備考（注）'],'工数(h)':['工数(h)','工数\n（ｈ）','工数（H）','工数(H)'],'区分':['区分','区分.'],'説明':['説明','説明'],'Memo':['Memo','memo','ＭＥＭＯ']}
TXT=['受注一覧','帳票がずれる','ログインできない','2 行の\n備考','○','－','完了','対応中','未着手','■印のある文','  前後の空白  ','A-01','12:30','2026/1/5 確認','2026/12/05','1,234','５','*要確認','※注記','合計値','é','テスト ',' ','=','a\tb','\u200b見えない','■','ﾊﾝｶｸ','x'*70,'とても長い全角の文字をならべた説明の文章です'*2]
def value(rnd,h):
    k=rnd.random()
    if h=='期限': return rnd.choice([datetime.datetime(2026,rnd.randint(1,12),rnd.randint(1,28)),datetime.datetime(2026,3,4,10,20),'未定','2026/4/5',None])
    if h=='工数(h)': return rnd.choice([rnd.randint(0,50),rnd.random()*100,1e20,0.1,-3,None,'3h'])
    if k<.12: return None
    if k<.2: return rnd.choice([True,False,rnd.randint(0,9999),12.5])
    return rnd.choice(TXT)
def table(ws,rnd,row,col,big):
    heads=rnd.sample(list(VAR),rnd.randint(2,8))
    if rnd.random()<.75: heads=['No']+[h for h in heads if h!='No']
    if rnd.random()<.15: heads.append(rnd.choice(heads))
    gap=[1]*len(heads)
    if rnd.random()<.2: gap=[rnd.randint(1,3) for _ in heads]
    cols=[]; c=col
    for g in gap: cols.append(c); c+=g
    two=rnd.random()<.25
    def headrow(r):
        for c,h in zip(cols,heads): ws.cell(r,c,rnd.choice(VAR[h]))
    headrow(row)
    if two:
        lo=rnd.randrange(len(heads)); e=c
        ws.cell(row,e,'予定'); ws.cell(row+1,e,'開始'); ws.cell(row+1,e+1,'終了')
        if rnd.random()<.7:
            for c0 in cols: ws.merge_cells(start_row=row,end_row=row+1,start_column=c0,end_column=c0)
        ws.merge_cells(start_row=row,end_row=row,start_column=e,end_column=e+1)
        heads=heads+['期限','期限']; cols=cols+[e,e+1]; row+=1
    if rnd.random()<.05:
        ws.merge_cells(start_row=row,end_row=row+1,start_column=cols[0],end_column=cols[0]); row+=1
    row+=1; no=1; pre=rnd.choice(['','','A-','UT-0','T.'])
    for _ in range(rnd.randint(0,40 if big else 9)):
        k=rnd.random()
        if k<.04: row+=rnd.randint(1,2); continue
        if k<.08: ws.cell(row,cols[0],rnd.choice(['■設計','■ 製造',' ■次'])); row+=1; continue
        if k<.11: headrow(row); row+=1; continue
        if k<.14: ws.cell(row,rnd.choice(cols[:2]),rnd.choice(['合計','小計','合　計','総計'])); ws.cell(row,cols[-1],rnd.randint(1,99)); row+=1; continue
        if k<.17: ws.cell(row,rnd.choice(cols),rnd.choice(['※ 仮の予定','* 注意','注: あり','メモ'])); row+=1; continue
        numbered=heads[0]=='No'
        if k<.22 and numbered: ws.cell(row,cols[0],no if not pre else pre+str(no)); no+=1; row+=1; continue
        for c,h in zip(cols,heads):
            v=(no if not pre else pre+str(no)) if h=='No' else value(rnd,h)
            if v is not None:
                x=ws.cell(row,c); x.value=v
                if isinstance(v,str) and v.startswith('='): x.data_type='s'
        if rnd.random()<.05: ws.cell(row,cols[-1]+rnd.randint(1,2),rnd.choice(['右のメモ',5,'2026/1/1']))
        if rnd.random()<.05 and len(cols)>1: ws.merge_cells(start_row=row,end_row=row+1,start_column=cols[1],end_column=cols[1]); row+=1
        no+=1; row+=1
    return row
for i in range(n):
    rnd=random.Random(7000+i); wb=openpyxl.Workbook(); wb.remove(wb.active)
    for s in range(rnd.randint(1,4)):
        ws=wb.create_sheet(rnd.choice(['課題一覧','課題','指摘','10月','11月','表紙',"it's",'一覧 (2)'])+('' if s==0 else str(s)))
        r=rnd.randint(1,4)
        if r>2: ws.cell(1,1,'管理表'); ws.cell(1,3,'更新日'); ws.cell(1,4,datetime.datetime(2026,1,2))
        for _ in range(rnd.randint(1,3)): r=table(ws,rnd,r,rnd.randint(1,3),i%10==0)+rnd.randint(0,3)
        if rnd.random()<.1: ws.sheet_state='hidden'
    if all(w.sheet_state=='hidden' for w in wb): wb.worksheets[0].sheet_state='visible'
    d=os.path.join(out,rnd.choice(['','x','y'])); os.makedirs(d,exist_ok=True); wb.save(os.path.join(d,f'j{i:03d}.xlsx'))
