"""見本: 別シートの一覧からプルダウンを作り、選んだ値で担当者も自動表示する（自作の架空データ）"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

OUT = "public/files/dropdown-list-other-sheet.xlsx"
wb = Workbook()
s = wb.active
s.title = "入力"
l = wb.create_sheet("リスト")
hd = PatternFill("solid", fgColor="DDEBF7")
inp = PatternFill("solid", fgColor="FFF2CC")
bold = Font(bold=True)

for c, h in enumerate(["部署", "承認者"], 1):
    x = l.cell(1, c, h); x.font = bold; x.fill = hd
for i, (b, p) in enumerate([("総務部", "山田"), ("営業部", "佐藤"), ("経理部", "鈴木"), ("製造部", "高橋")], 2):
    l.cell(i, 1, b); l.cell(i, 2, p)
l["D1"] = "登録数"; l["D1"].font = bold; l["D1"].fill = hd
l["D2"] = "=COUNTA(A2:A50)"
l.column_dimensions["A"].width = 12; l.column_dimensions["B"].width = 12

for c, h in enumerate(["日付", "部署（プルダウン）", "承認者（自動）", "金額", "確認"], 1):
    x = s.cell(1, c, h); x.font = bold; x.fill = hd
data = [((2026, 12, 1), "営業部", 12000), ((2026, 12, 2), "総務部", 3500),
        ((2026, 12, 3), "経理部", 8800), ((2026, 12, 4), "企画部", 5000)]
for i, (d, b, v) in enumerate(data, 2):
    s.cell(i, 1, dt.date(*d)).number_format = "yyyy/m/d"
    s.cell(i, 2, b)
    s.cell(i, 3, f'=IFERROR(INDEX(リスト!$B$2:$B$50,MATCH(B{i},リスト!$A$2:$A$50,0)),"未登録")')
    s.cell(i, 4, v).number_format = "#,##0"
    s.cell(i, 5, f'=IF(COUNTIF(リスト!$A$2:$A$50,B{i})>0,"OK","一覧にない部署")')
    for c in (1, 2, 4):
        s.cell(i, c).fill = inp
# 一覧が増えても自動で範囲が伸びるプルダウン
dv = DataValidation(type="list", formula1="=OFFSET(リスト!$A$2,0,0,COUNTA(リスト!$A$2:$A$50),1)", allow_blank=True)
dv.error = "一覧から選んでください"; dv.errorTitle = "入力エラー"
s.add_data_validation(dv)
dv.add("B2:B100")
s["G1"] = "一覧にない件数"; s["G1"].font = bold
s["G2"] = '=COUNTIF(E2:E5,"一覧にない部署")'
for col, w in zip("ABCDEG", (12, 18, 14, 10, 16, 14)):
    s.column_dimensions[col].width = w
wb.save(OUT)
