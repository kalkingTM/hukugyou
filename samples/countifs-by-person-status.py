"""見本: 担当者別・状態別の件数をCOUNTIFSで数える"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/countifs-by-person-status.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "案件一覧"
hd = PatternFill("solid", fgColor="DDEBF7")
for c, h in enumerate(["案件No", "担当", "状態", "金額"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
rows = [
    (1, "山田", "完了", 30000), (2, "佐藤", "対応中", 52000),
    (3, "山田", "対応中", 80000), (4, "鈴木", "未着手", 12000),
    (5, "佐藤", "完了", 45000), (6, "山田", "完了", 60000),
    (7, "鈴木", "対応中", 33000), (8, "佐藤", "未着手", 70000),
    (9, "山田", "未着手", 15000), (10, "鈴木", "完了", 90000),
    (11, "佐藤", "完了", 28000), (12, "山田", "対応中", 41000),
]
for r, row in enumerate(rows, 2):
    for c, v in enumerate(row, 1):
        ws.cell(r, c, v)
    ws.cell(r, 4).number_format = "#,##0"
for col, w in zip("ABCD", (8, 8, 8, 10)):
    ws.column_dimensions[col].width = w

s = wb.create_sheet("集計")
s["A1"] = "担当＼状態"
states = ["未着手", "対応中", "完了"]
for c, st in enumerate(states, 2):
    s.cell(1, c, st)
s.cell(1, 5, "合計")
for c in range(1, 6):
    s.cell(1, c).font = Font(bold=True); s.cell(1, c).fill = hd
for r, p in enumerate(["山田", "佐藤", "鈴木"], 2):
    s.cell(r, 1, p)
    for c in range(2, 5):
        L = "BCD"[c - 2]
        s.cell(r, c, f"=COUNTIFS(案件一覧!$B$2:$B$13,$A{r},案件一覧!$C$2:$C$13,{L}$1)")
    s.cell(r, 5, f"=SUM(B{r}:D{r})")
s["A5"] = "合計"; s["A5"].font = Font(bold=True)
for c in range(2, 6):
    L = "BCDE"[c - 2]
    s.cell(5, c, f"=SUM({L}2:{L}4)")
s["A7"] = "山田で金額5万円以上の件数"
s["E7"] = '=COUNTIFS(案件一覧!$B$2:$B$13,"山田",案件一覧!$D$2:$D$13,">=50000")'
s["A8"] = "山田で完了以外の件数"
s["E8"] = '=COUNTIFS(案件一覧!$B$2:$B$13,"山田",案件一覧!$C$2:$C$13,"<>完了")'
s["A9"] = "金額が3万円以上5万円未満の件数"
s["E9"] = '=COUNTIFS(案件一覧!$D$2:$D$13,">=30000",案件一覧!$D$2:$D$13,"<50000")'
s.column_dimensions["A"].width = 30
wb.save(OUT)
