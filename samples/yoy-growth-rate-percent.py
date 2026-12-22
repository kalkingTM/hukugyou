"""見本: 前年比と増減率を出し、マイナスを見やすく表示する"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/yoy-growth-rate-percent.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "前年比"
hd = PatternFill("solid", fgColor="DDEBF7")
for c, h in enumerate(["店舗", "前年", "今年", "差額", "前年比", "増減率"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
data = [("東店", 1200000, 1350000), ("西店", 980000, 931000), ("南店", 450000, 450000),
        ("北店", 0, 320000), ("中央店", 620000, 0)]
for r, (n, p, t) in enumerate(data, 2):
    ws.cell(r, 1, n); ws.cell(r, 2, p); ws.cell(r, 3, t)
last = 1 + len(data)
tr = last + 1
ws.cell(tr, 1, "合計").font = Font(bold=True)
ws.cell(tr, 2, f"=SUM(B2:B{last})"); ws.cell(tr, 3, f"=SUM(C2:C{last})")
for r in range(2, tr + 1):
    ws.cell(r, 4, f"=C{r}-B{r}")
    ws.cell(r, 5, f'=IF(B{r}=0,"-",C{r}/B{r})')
    ws.cell(r, 6, f'=IF(B{r}=0,"-",(C{r}-B{r})/B{r})')
    for c in (2, 3):
        ws.cell(r, c).number_format = "#,##0"
    ws.cell(r, 4).number_format = '#,##0;[Red]▲#,##0;0'
    ws.cell(r, 5).number_format = "0.0%"
    ws.cell(r, 6).number_format = '0.0%;[Red]▲0.0%;0.0%'
    ws.cell(r, 5).alignment = ws.cell(r, 6).alignment = __import__("openpyxl").styles.Alignment(horizontal="right")
ws["H1"] = "メモ"; ws["H1"].font = Font(bold=True)
ws["H2"] = "前年比 = 今年÷前年（100%が前年と同じ）"
ws["H3"] = "増減率 = (今年−前年)÷前年（0%が前年と同じ）"
ws["H4"] = "前年が0のときは割れないので「-」を表示"
for col, w in zip("ABCDEFH", (10, 12, 12, 12, 10, 10, 44)):
    ws.column_dimensions[col].width = w
wb.save(OUT)
