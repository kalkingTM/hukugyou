"""見本: 表の縦横を入れ替える（TRANSPOSE と INDEX）（自作データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.formula import ArrayFormula

OUT = "public/files/transpose-rows-columns.xlsx"
hd = PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()

ws = wb.active
ws.title = "元の表"
data = [
    ["商品", "4月", "5月", "6月", "7月"],
    ["ボールペン", 120, 135, 110, 150],
    ["ノート", 80, 95, 70, 85],
    ["クリアファイル", 200, 180, 210, 190],
]
for r, row in enumerate(data, 1):
    for c, v in enumerate(row, 1):
        x = ws.cell(r, c, v)
        if r == 1:
            x.font = Font(bold=True); x.fill = hd
ws.column_dimensions["A"].width = 16

wi = wb.create_sheet("INDEXで入れ替え")
for r in range(1, 6):
    for c in range(1, 5):
        wi.cell(r, c, "=INDEX(元の表!$A$1:$E$4,COLUMN(),ROW())")
wi["A7"] = "合計"
wi["A7"].font = Font(bold=True)
for c in "BCD":
    wi[f"{c}7"] = f"=SUM({c}2:{c}5)"
wi["E7"] = "=SUM(B7:D7)"
wi.column_dimensions["A"].width = 8
for c in "BCD":
    wi.column_dimensions[c].width = 16

wt = wb.create_sheet("TRANSPOSEで入れ替え")
wt["A1"] = ArrayFormula("A1:D5", "=TRANSPOSE(元の表!A1:E4)")
for c in "ABCD":
    wt.column_dimensions[c].width = 16
wb.save(OUT)
