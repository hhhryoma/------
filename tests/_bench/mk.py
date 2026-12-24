# 6 万セルの一覧: 10 列（番号・日付・コード・名前・数量・単価・金額(数式)・状態・備考・空）× 6000 行
import openpyxl,random,datetime
random.seed(3); wb=openpyxl.Workbook(); ws=wb.active; ws.title='受注一覧'
ws.append(['No','受注日','受注番号','顧客名','数量','単価','金額','状態','備考','担当'])
names=[f'株式会社サンプル{i}' for i in range(400)]
for i in range(1,6001):
    ws.append([i,datetime.date(2026,1,1)+datetime.timedelta(days=i%360),f'ORD{i:08d}',random.choice(names),random.randint(1,99),random.randint(100,9999),f'=E{i+1}*F{i+1}',random.choice(['受付','出荷','完了']),random.choice(['','至急','分納 2 回']),random.choice(['佐藤','鈴木'])])
wb.save('tests/_bench/sales.xlsx')
