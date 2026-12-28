"""見本: 銀行CSVの符号付き金額・区分型金額を、入金列・出金列に分け、残高の連続性と期末残高を検算する"""
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/bank-csv-in-out-split.xlsx"
wb = Workbook()
hd = PatternFill("solid", fgColor="DDEBF7")

def head(ws, heads):
    for c, h in enumerate(heads, 1):
        x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd

# --- シート1: 金額が+/-の符号付き型
ws = wb.active; ws.title = "符号付き型"
head(ws, ["日付", "摘要", "金額(CSV)", "残高(CSV)", "入金", "出金", "残高チェック"])
ws.cell(2, 2, "前期繰越"); ws.cell(2, 4, 500000)
rows = [(date(2026,11,2),"ABC商事 売上入金",330000,830000),
        (date(2026,11,5),"事務所家賃",-110000,720000),
        (date(2026,11,10),"文具店 事務用品",-8800,711200),
        (date(2026,11,14),"電気料金",-15400,695800),
        (date(2026,11,20),"北山工業 売上入金",220000,915800),
        (date(2026,11,25),"通信料",-6600,909200),
        (date(2026,11,28),"カード引落",-42350,866850)]
for r, (d, n, v, b) in enumerate(rows, 3):
    ws.cell(r, 1, d).number_format = "yyyy/m/d"
    ws.cell(r, 2, n); ws.cell(r, 3, v); ws.cell(r, 4, b)
    ws.cell(r, 5, f'=IF(C{r}>0,C{r},"")')
    ws.cell(r, 6, f'=IF(C{r}<0,-C{r},"")')
    ws.cell(r, 7, f'=IF(D{r}=D{r-1}+C{r},"OK","要確認")')
    for c in (3, 4, 5, 6): ws.cell(r, c).number_format = "#,##0"
ws.cell(2, 4).number_format = "#,##0"
labels = [(11,"入金合計",'=SUMIF(C3:C9,">0")'),(12,"出金合計",'=-SUMIF(C3:C9,"<0")'),
          (13,"計算した期末残高","=D2+C11-C12"),(14,"CSVの期末残高","=D9"),
          (15,"判定",'=IF(C13=C14,"一致","不一致")')]
for r, l, f in labels:
    ws.cell(r, 2, l).font = Font(bold=True); ws.cell(r, 3, f).number_format = "#,##0"

# --- シート2: 区分+金額(正の数)型
w2 = wb.create_sheet("区分型")
head(w2, ["日付", "摘要", "区分(CSV)", "金額(CSV)", "入金", "出金"])
rows2 = [(date(2026,11,2),"ABC商事 売上入金","入金",330000),
         (date(2026,11,5),"事務所家賃","出金",110000),
         (date(2026,11,10),"文具店 事務用品","出金",8800),
         (date(2026,11,20),"北山工業 売上入金","入金",220000)]
for r, (d, n, k, v) in enumerate(rows2, 2):
    w2.cell(r, 1, d).number_format = "yyyy/m/d"
    w2.cell(r, 2, n); w2.cell(r, 3, k); w2.cell(r, 4, v)
    w2.cell(r, 5, f'=IF(C{r}="入金",D{r},"")')
    w2.cell(r, 6, f'=IF(C{r}="出金",D{r},"")')
    for c in (4, 5, 6): w2.cell(r, c).number_format = "#,##0"
w2.cell(7, 2, "入金合計").font = Font(bold=True); w2.cell(7, 4, "=SUM(E2:E5)").number_format = "#,##0"
w2.cell(8, 2, "出金合計").font = Font(bold=True); w2.cell(8, 4, "=SUM(F2:F5)").number_format = "#,##0"

for s, ws_ in (("A",12),("B",20),("C",14),("D",14),("E",12),("F",12),("G",14)):
    ws.column_dimensions[s].width = ws_; w2.column_dimensions[s].width = ws_
ws.freeze_panes = "A2"
wb.save(OUT)
