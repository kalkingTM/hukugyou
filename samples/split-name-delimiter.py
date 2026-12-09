"""見本: 氏名を姓と名に分ける / 区切り文字で3つに分ける"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/split-name-delimiter.xlsx"
wb = Workbook()
hd = PatternFill("solid", fgColor="DDEBF7")

ws = wb.active
ws.title = "氏名分割"
for c, h in enumerate(["氏名", "姓", "名", "確認"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
names = ["山田　太郎", "佐藤 花子", "鈴木一郎", "田中　美咲", "高橋 健"]
for r, n in enumerate(names, 2):
    ws.cell(r, 1, n)
    ws.cell(r, 2, f'=IFERROR(LEFT(A{r},FIND(" ",SUBSTITUTE(A{r},"　"," "))-1),A{r})')
    ws.cell(r, 3, f'=IFERROR(MID(A{r},FIND(" ",SUBSTITUTE(A{r},"　"," "))+1,100),"")')
    ws.cell(r, 4, f'=IF(C{r}="","区切りなし","OK")')
for col, w in zip("ABCD", (14, 10, 10, 12)):
    ws.column_dimensions[col].width = w

w2 = wb.create_sheet("区切り文字で分割")
for c, h in enumerate(["コード", "支店", "部署", "担当"], 1):
    x = w2.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
codes = ["T01-東京-営業-山本", "O02-大阪-総務-中村", "N03-名古屋-経理-小林"]
# 見出し行は2〜4列目、元データはA列。ここでは元データを別列(F)に置く
w2["F1"] = "元データ"; w2["F1"].font = Font(bold=True); w2["F1"].fill = hd
for r, s in enumerate(codes, 2):
    w2.cell(r, 6, s)
    for k, col in enumerate((1, 2, 3, 4), 1):
        w2.cell(r, col, f'=TRIM(MID(SUBSTITUTE($F{r},"-",REPT(" ",100)),{k - 1}*100+1,100))')
for col, w in zip("ABCDEF", (8, 10, 8, 8, 3, 22)):
    w2.column_dimensions[col].width = w
wb.save(OUT)
