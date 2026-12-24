"""見本: 結合セルを解除したあと空白になった部署名を、上の値で埋める"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/merged-cells-unmerge-fill.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "埋める"
hd = PatternFill("solid", fgColor="DDEBF7")
for c, h in enumerate(["部署(解除後の空白)", "担当者", "売上", "部署(埋めた後)"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
rows = [("営業部", "山田", 120000), (None, "佐藤", 95000), (None, "鈴木", 80000),
        ("総務部", "高橋", 60000), (None, "田中", 45000),
        ("製造部", "伊藤", 150000), (None, "渡辺", 70000), (None, "小林", 110000)]
for r, (d, n, v) in enumerate(rows, 2):
    if d: ws.cell(r, 1, d)
    ws.cell(r, 2, n); ws.cell(r, 3, v).number_format = "#,##0"
    ws.cell(r, 4, "=A2" if r == 2 else f'=IF(A{r}="",D{r-1},A{r})')
ws["F1"] = "部署"; ws["G1"] = "売上合計"
for c in ("F1", "G1"): ws[c].font = Font(bold=True); ws[c].fill = hd
for r, d in enumerate(["営業部", "総務部", "製造部"], 2):
    ws.cell(r, 6, d)
    ws.cell(r, 7, f"=SUMIF($D$2:$D$9,F{r},$C$2:$C$9)").number_format = "#,##0"
ws["F6"] = "A列の空白は、結合セルを解除した直後の状態"
for col, w in zip("ABCDFG", (20, 10, 10, 16, 10, 12)):
    ws.column_dimensions[col].width = w
wb.save(OUT)
