"""見本: 大分類を選ぶと小分類のプルダウンが変わる（自作の架空データ）"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

OUT = "public/files/dropdown-dependent-two-level.xlsx"
wb = Workbook()
s = wb.active
s.title = "入力"
l = wb.create_sheet("リスト")
hd = PatternFill("solid", fgColor="DDEBF7")
inp = PatternFill("solid", fgColor="FFF2CC")
bold = Font(bold=True)

cats = {
    "交通費": ["電車", "バス", "タクシー"],
    "消耗品費": ["文房具", "コピー用紙", "トナー", "清掃用品"],
    "通信費": ["郵送料", "宅配便"],
}
for c, (k, vs) in enumerate(cats.items(), 1):
    x = l.cell(1, c, k); x.font = bold; x.fill = hd
    for r, v in enumerate(vs, 2):
        l.cell(r, c, v)
    l.column_dimensions[l.cell(1, c).column_letter].width = 14
l["A23"] = "小分類の数"; l["A23"].font = bold
for c in range(1, 4):
    col = l.cell(1, c).column_letter
    l.cell(24, c, f"=COUNTA({col}2:{col}21)")

for c, h in enumerate(["日付", "大分類（プルダウン）", "小分類（プルダウン）", "金額", "確認"], 1):
    x = s.cell(1, c, h); x.font = bold; x.fill = hd
data = [((2026, 12, 1), "交通費", "電車", 480), ((2026, 12, 2), "消耗品費", "トナー", 9800),
        ((2026, 12, 3), "通信費", "宅配便", 1200), ((2026, 12, 4), "交通費", "トナー", 600)]
for i, (d, a, b, v) in enumerate(data, 2):
    s.cell(i, 1, dt.date(*d)).number_format = "yyyy/m/d"
    s.cell(i, 2, a); s.cell(i, 3, b)
    s.cell(i, 4, v).number_format = "#,##0"
    s.cell(i, 5, f'=IF(COUNTIF(INDEX(リスト!$A$2:$C$21,0,MATCH(B{i},リスト!$A$1:$C$1,0)),C{i})>0,"OK","組合せが違う")')
    for c in (1, 2, 3, 4):
        s.cell(i, c).fill = inp
dv1 = DataValidation(type="list", formula1="=リスト!$A$1:$C$1", allow_blank=True)
dv1.error = "一覧から選んでください"; dv1.errorTitle = "入力エラー"
dv2 = DataValidation(type="list",
    formula1="=OFFSET(リスト!$A$2,0,MATCH($B2,リスト!$A$1:$C$1,0)-1,COUNTA(OFFSET(リスト!$A$2,0,MATCH($B2,リスト!$A$1:$C$1,0)-1,20,1)),1)",
    allow_blank=True)
dv2.error = "先に大分類を選び、その小分類から選んでください"; dv2.errorTitle = "入力エラー"
s.add_data_validation(dv1); s.add_data_validation(dv2)
dv1.add("B2:B100"); dv2.add("C2:C100")
s["G1"] = "組合せが違う件数"; s["G1"].font = bold
s["G2"] = '=COUNTIF(E2:E5,"組合せが違う")'
for col, w in zip("ABCDEG", (12, 20, 20, 10, 16, 18)):
    s.column_dimensions[col].width = w
wb.save(OUT)
