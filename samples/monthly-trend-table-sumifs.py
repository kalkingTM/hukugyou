"""見本: 明細データ(日付・科目・金額)を貼るだけで、科目別の月別推移表ができる（自作の架空データ）"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

OUT = "public/files/monthly-trend-table-sumifs.xlsx"
wb = Workbook()
d = wb.active
d.title = "データ"
t = wb.create_sheet("推移表")
hd = PatternFill("solid", fgColor="DDEBF7")
inp = PatternFill("solid", fgColor="FFF2CC")
bold = Font(bold=True)

for c, h in enumerate(["日付", "勘定科目", "金額"], 1):
    x = d.cell(1, c, h); x.font = bold; x.fill = hd
rows = [
    ((2026, 4, 3), "売上高", 520000), ((2026, 4, 15), "売上高", 310000), ((2026, 4, 25), "売上高", 180000),
    ((2026, 4, 5), "仕入高", 260000), ((2026, 4, 20), "仕入高", 140000),
    ((2026, 4, 25), "給料手当", 300000), ((2026, 4, 30), "支払家賃", 120000), ((2026, 4, 28), "通信費", 18000),
    ((2026, 5, 7), "売上高", 450000), ((2026, 5, 18), "売上高", 390000),
    ((2026, 5, 9), "仕入高", 230000), ((2026, 5, 22), "仕入高", 170000),
    ((2026, 5, 25), "給料手当", 300000), ((2026, 5, 31), "支払家賃", 120000), ((2026, 5, 28), "通信費", 19500),
    ((2026, 6, 4), "売上高", 600000), ((2026, 6, 16), "売上高", 280000), ((2026, 6, 26), "売上高", 150000),
    ((2026, 6, 6), "仕入高", 310000), ((2026, 6, 19), "仕入高", 120000),
    ((2026, 6, 25), "給料手当", 300000), ((2026, 6, 30), "支払家賃", 120000), ((2026, 6, 29), "通信費", 18500),
]
for i, (dd, k, v) in enumerate(rows, 2):
    d.cell(i, 1, dt.date(*dd)).number_format = "yyyy/m/d"
    d.cell(i, 2, k); d.cell(i, 3, v).number_format = "#,##0"
    for c in (1, 2, 3):
        d.cell(i, c).fill = inp
last = len(rows) + 1
d.column_dimensions["A"].width = 12; d.column_dimensions["B"].width = 14; d.column_dimensions["C"].width = 12

t["A1"] = "勘定科目"
for c, m in enumerate((4, 5, 6), 2):
    x = t.cell(1, c, dt.date(2026, m, 1)); x.number_format = 'm"月"'
t["E1"] = "合計"
for c in range(1, 6):
    x = t.cell(1, c); x.font = bold; x.fill = hd; x.alignment = Alignment(horizontal="center")
accts = ["売上高", "仕入高", "給料手当", "支払家賃", "通信費"]
for i, a in enumerate(accts, 2):
    t.cell(i, 1, a)
    for c, col in enumerate("BCD", 2):
        t.cell(i, c, f'=SUMIFS(データ!$C$2:$C$500,データ!$B$2:$B$500,$A{i},'
                     f'データ!$A$2:$A$500,">="&{col}$1,データ!$A$2:$A$500,"<"&EDATE({col}$1,1))')
    t.cell(i, 5, f"=SUM(B{i}:D{i})")
n = len(accts) + 2  # 7
t.cell(n, 1, "合計").font = bold
for col in "BCDE":
    t[f"{col}{n}"] = f"=SUM({col}2:{col}{n-1})"; t[f"{col}{n}"].font = bold
for row in t.iter_rows(min_row=2, max_row=n, min_col=2, max_col=5):
    for c in row:
        c.number_format = "#,##0"
t["A9"] = "データシートの総額"; t["B9"] = "=SUM(データ!C2:C500)"; t["B9"].number_format = "#,##0"
t["A10"] = "推移表との照合"; t["B10"] = '=IF(B9=E7,"一致","不一致（科目名の表記ゆれを確認）")'
t.column_dimensions["A"].width = 20
for col in "BCDE":
    t.column_dimensions[col].width = 13
wb.save(OUT)
