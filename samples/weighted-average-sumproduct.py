"""見本: 数量で重み付けした平均単価（SUMPRODUCT）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/weighted-average-sumproduct.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "仕入"
hd = PatternFill("solid", fgColor="DDEBF7")
for a, h in {"A1": "分類", "B1": "品名", "C1": "数量", "D1": "単価", "F1": "項目", "G1": "結果"}.items():
    ws[a] = h; ws[a].font = Font(bold=True); ws[a].fill = hd
data = [("部品", "ネジ", 100, 200), ("部品", "ナット", 50, 300), ("資材", "板材", 30, 500),
        ("資材", "パイプ", 20, 800), ("資材", "ケーブル", 100, 400)]
for i, (c, n, q, p) in enumerate(data):
    r = 2 + i
    ws.cell(r, 1, c); ws.cell(r, 2, n); ws.cell(r, 3, q); ws.cell(r, 4, p).number_format = "#,##0"
W = 'ROUND(SUMPRODUCT((A2:A6="{k}")*C2:C6*D2:D6)/SUMIF(A2:A6,"{k}",C2:C6),0)'
rows = [
    ("単純平均（AVERAGE）", "=AVERAGE(D2:D6)"),
    ("金額の合計", "=SUMPRODUCT(C2:C6,D2:D6)"),
    ("数量の合計", "=SUM(C2:C6)"),
    ("加重平均単価", "=ROUND(SUMPRODUCT(C2:C6,D2:D6)/SUM(C2:C6),0)"),
    ("部品の加重平均", "=" + W.format(k="部品")),
    ("資材の加重平均", "=" + W.format(k="資材")),
    ("該当なしのとき", '=IFERROR(SUMPRODUCT((A2:A6="工具")*C2:C6*D2:D6)/SUMIF(A2:A6,"工具",C2:C6),"該当なし")'),
]
for i, (lab, f) in enumerate(rows):
    ws.cell(2 + i, 6, lab); ws.cell(2 + i, 7, f).number_format = "#,##0"
for col, w in zip("ABCDEFG", (8, 12, 8, 8, 3, 24, 12)):
    ws.column_dimensions[col].width = w
wb.save(OUT)
