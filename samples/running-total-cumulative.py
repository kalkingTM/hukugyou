"""見本: 行ごとの累計(全体・担当者別・月内)をSUM/SUMIF/SUMIFSで出す。空白行は何も表示しない"""
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/running-total-cumulative.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "累計"
hd = PatternFill("solid", fgColor="DDEBF7")
heads = ["日付", "担当者", "金額", "累計(全体)", "担当者別累計", "月内累計"]
for c, h in enumerate(heads, 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
data = [(date(2026,11,2),"田中",12000),(date(2026,11,9),"鈴木",8500),
        (date(2026,11,16),"田中",15000),(date(2026,11,30),"佐藤",6000),
        (date(2026,12,3),"鈴木",9500),(date(2026,12,7),"田中",11000),
        (date(2026,12,14),"佐藤",7000),(date(2026,12,21),"鈴木",13000),
        (date(2026,12,25),"田中",4500)]
for r, (d, n, v) in enumerate(data, 2):
    ws.cell(r, 1, d); ws.cell(r, 2, n); ws.cell(r, 3, v)
for r in range(2, 13):  # 11〜12行目は未入力の予備行
    ws.cell(r, 4, f'=IF(C{r}="","",SUM($C$2:C{r}))')
    ws.cell(r, 5, f'=IF(C{r}="","",SUMIF($B$2:B{r},B{r},$C$2:C{r}))')
    ws.cell(r, 6, f'=IF(C{r}="","",SUMIFS($C$2:C{r},$A$2:A{r},">="&DATE(YEAR(A{r}),MONTH(A{r}),1)))')
    ws.cell(r, 1).number_format = "yyyy/m/d"
    for c in (3, 4, 5, 6):
        ws.cell(r, c).number_format = "#,##0"
for col, w in zip("ABCDEF", (12, 10, 10, 14, 16, 12)):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
wb.save(OUT)
