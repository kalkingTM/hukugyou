"""見本: 0を除いて平均を出す（AVERAGEIF / AVERAGEIFS）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/averageif-exclude-zero.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "売上"
hd = PatternFill("solid", fgColor="DDEBF7")
for a, h in {"A1": "日", "B1": "店舗", "C1": "売上", "E1": "項目", "F1": "結果"}.items():
    ws[a] = h; ws[a].font = Font(bold=True); ws[a].fill = hd
data = [("A", 52000), ("A", 0), ("B", 48000), ("B", 61000), ("A", 0),
        ("A", 55000), ("B", 0), ("A", 49000), ("B", 58000), ("A", 47000)]
for i, (s, v) in enumerate(data):
    r = 2 + i
    ws.cell(r, 1, i + 1); ws.cell(r, 2, s); ws.cell(r, 3, v).number_format = "#,##0"
rows = [
    ("AVERAGE（0を含む平均）", "=AVERAGE(C2:C11)"),
    ("AVERAGEIF（0を除く平均）", '=ROUND(AVERAGEIF(C2:C11,">0"),0)'),
    ("営業日数（0を除く件数）", '=COUNTIF(C2:C11,">0")'),
    ("A店の平均（0を除く）", '=ROUND(AVERAGEIFS(C2:C11,B2:B11,"A",C2:C11,">0"),0)'),
    ("B店の平均（0を除く）", '=ROUND(AVERAGEIFS(C2:C11,B2:B11,"B",C2:C11,">0"),0)'),
    ("該当なしのとき", '=IFERROR(AVERAGEIF(C2:C11,">100000"),"該当なし")'),
]
for i, (lab, f) in enumerate(rows):
    ws.cell(2 + i, 5, lab); ws.cell(2 + i, 6, f).number_format = "#,##0"
for col, w in zip("ABCDEF", (6, 8, 12, 3, 28, 12)):
    ws.column_dimensions[col].width = w
wb.save(OUT)
