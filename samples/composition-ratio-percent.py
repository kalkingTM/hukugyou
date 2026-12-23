"""見本: 合計に対する構成比を出し、丸めで合計が100%にならない問題を調整する"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

OUT = "public/files/composition-ratio-percent.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "構成比"
hd = PatternFill("solid", fgColor="DDEBF7")
for c, h in enumerate(["商品", "売上", "構成比", "丸め後(小数第1位)", "調整後"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
data = [("商品A", 575000), ("商品B", 439000), ("商品C", 55000),
        ("商品D", 105000), ("商品E", 203000), ("商品F", 83000)]
for r, (n, v) in enumerate(data, 2):
    ws.cell(r, 1, n); ws.cell(r, 2, v)
last = 1 + len(data)
tr = last + 1
ws.cell(tr, 1, "合計").font = Font(bold=True)
ws.cell(tr, 2, f"=SUM(B2:B{last})")
for r in range(2, last + 1):
    ws.cell(r, 3, f'=IF($B${tr}=0,"-",B{r}/$B${tr})')
    ws.cell(r, 4, f'=IF($B${tr}=0,"-",ROUND(B{r}/$B${tr},3))')
    # 最大の行(2行目)は残りで調整、他は丸め後と同じ
    if r == 2:
        ws.cell(r, 5, f"=1-SUM(E3:E{last})")
    else:
        ws.cell(r, 5, f"=D{r}")
for c in (3, 4, 5):
    ws.cell(tr, c, f"=SUM({chr(64+c)}2:{chr(64+c)}{last})")
for r in range(2, tr + 1):
    ws.cell(r, 2).number_format = "#,##0"
    for c in (3, 4, 5):
        ws.cell(r, c).number_format = "0.0%"
        ws.cell(r, c).alignment = Alignment(horizontal="right")
ws["G1"] = "メモ"; ws["G1"].font = Font(bold=True)
ws["G2"] = "構成比 = 各行 ÷ 合計（合計は $B$8 で固定）"
ws["G3"] = "合計が0のときは割れないので「-」を表示"
ws["G4"] = "丸め後は合計が100.1%になる（見た目の丸めのずれ）"
ws["G5"] = "調整後は最大の商品Aを「100%−他の合計」にして100.0%にそろえる"
for col, w in zip("ABCDEG", (10, 12, 10, 18, 10, 56)):
    ws.column_dimensions[col].width = w
wb.save(OUT)
