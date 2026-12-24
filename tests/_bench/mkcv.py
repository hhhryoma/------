import openpyxl,random,shutil,os,glob,zipfile
from openpyxl.comments import Comment
from openpyxl.styles import Font,PatternFill
R=random.Random(7); S=os.environ['BENCH']+'/'
o,n=S+'cv/old/',S+'cv/new/'
for d in (o,n): os.makedirs(d+'設計',exist_ok=True); os.makedirs(d+'表',exist_ok=True)
src=sorted(glob.glob(S+'d48/案件1/*.xlsx'))
words=['受注','Ｏrder','order','ORDER ','販売','12','１２','更新する','2026/12/01','A&B <x>','改行\nあり','','"引用"']
def mutate(wb,k):
    for ws in list(wb):
        if ws.max_row<2: continue
        for _ in range(k):
            r=R.randint(1,ws.max_row); c=R.randint(1,ws.max_column); a=R.random()
            try:
                cell=ws.cell(r,c)
                if a<.35: cell.value=(str(cell.value or '')+R.choice(words)) if R.random()<.6 else R.choice(words)
                elif a<.45: ws.insert_rows(r); ws.cell(r,c).value=R.choice(words)+str(R.randint(1,99))
                elif a<.55: ws.delete_rows(r)
                elif a<.62: ws.insert_cols(c); [ws.cell(i,c,R.choice(words)) for i in range(1,ws.max_row+1) if R.random()<.5]
                elif a<.68: ws.delete_cols(c)
                elif a<.75: cell.comment=Comment(R.choice(words) or 'x','a')
                elif a<.82: cell.font=Font(bold=True,color='FFFF0000'); cell.fill=PatternFill('solid',fgColor='FFFFFF00')
                elif a<.9:
                    vals=[ws.cell(r,i).value for i in range(1,ws.max_column+1)]; ws.delete_rows(r); q=R.randint(1,ws.max_row); ws.insert_rows(q)
                    for i,v in enumerate(vals): ws.cell(q,i+1).value=v
                else: cell.value='=A%d&"x"'%R.randint(1,20)
            except AttributeError: pass
    if R.random()<.4 and len(wb.sheetnames)>1: wb[R.choice(wb.sheetnames)].title='改名%d'%R.randint(1,9)
    if R.random()<.2: wb.create_sheet('追加').append(['x','y'])
    if R.random()<.2 and len(wb.sheetnames)>2: del wb[R.choice(wb.sheetnames)]
for i,f in enumerate(src*2):
    b='設計/m%02d.xlsx'%i; shutil.copy(f,o+b); wb=openpyxl.load_workbook(f); mutate(wb,R.choice([0,1,3,8])); wb.save(n+b)
for i in range(14):
    wb=openpyxl.Workbook(); wb.remove(wb.active)
    for s in range(R.randint(1,3)):
        ws=wb.create_sheet('S%d'%s); nc=R.randint(1,7)
        ws.append(['No']+['列%d'%j for j in range(nc)])
        for r in range(R.randint(0,40)): ws.append([r+1]+[R.choice(['a','b','c',R.randint(1,50),'項目%d'%R.randint(1,60),None,1.5,True]) for _ in range(nc)])
    b='表/t%02d.xlsx'%i; wb.save(o+b); mutate(wb,R.choice([1,2,5])); wb.save(n+b)
shutil.copy(src[1],o+'同じ.xlsx'); shutil.copy(src[1],n+'同じ.xlsx')
shutil.copy(src[2],o+'保存し直し.xlsx')
with zipfile.ZipFile(src[2]) as a, zipfile.ZipFile(n+'保存し直し.xlsx','w',zipfile.ZIP_STORED) as z:
    for i in a.namelist(): z.writestr(i,a.read(i))
for x in ('こわれた.xlsx','保護.xlsx','空.xlsx','保護.docx'):
    for d in (o,n): shutil.copy(os.environ['REPO']+'/tests/_bench/mixed/'+x,d+x)
shutil.copy(src[0],o+'片方こわれた.xlsx'); shutil.copy(os.environ['REPO']+'/tests/_bench/mixed/こわれた.xlsx',n+'片方こわれた.xlsx')
shutil.copy(src[0],o+'旧だけ.xlsx'); shutil.copy(src[0],n+'新だけ.xlsx')
shutil.copy(src[0],o+'版_v1.0.xlsx'); wb=openpyxl.load_workbook(src[0]); mutate(wb,2); wb.save(n+'版_v1.1.xlsx')
F=os.environ['REPO']+'/tests/fixtures/compare/'
shutil.copytree(F+'v1',o+'fx',dirs_exist_ok=True); shutil.copytree(F+'v2',n+'fx',dirs_exist_ok=True)
