"""見本: 売上上位5件を、元の表の並びを変えずに別の表へ自動で抜き出す"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/top5-extract-large-index.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "売上"
hd = PatternFill("solid", fgColor="DDEBF7")
for a, h in {"A1": "担当者", "B1": "売上", "C1": "順位（同点は上の行を先に）",
             "E1": "順位", "F1": "担当者", "G1": "売上", "H1": "LARGEだけの場合"}.items():
    ws[a] = h; ws[a].font = Font(bold=True); ws[a].fill = hd
data = [("田中", 520000), ("佐藤", 480000), ("鈴木", 610000), ("高橋", 395000),
        ("伊藤", 480000), ("渡辺", 350000), ("山本", 575000), ("中村", 430000),
        ("小林", 480000), ("加藤", 410000), ("吉田", 365000), ("山田", 290000)]
for i, (n, v) in enumerate(data):
    r = 2 + i
    ws.cell(r, 1, n); ws.cell(r, 2, v).number_format = "#,##0"
    ws.cell(r, 3, f"=RANK(B{r},$B$2:$B$13,0)+COUNTIF($B$2:B{r},B{r})-1")
for k in range(1, 6):
    r = 1 + k
    ws.cell(r, 5, k)
    ws.cell(r, 6, f"=INDEX($A$2:$A$13,MATCH(E{r},$C$2:$C$13,0))")
    ws.cell(r, 7, f"=INDEX($B$2:$B$13,MATCH(E{r},$C$2:$C$13,0))").number_format = "#,##0"
    ws.cell(r, 8, f"=LARGE($B$2:$B$13,E{r})").number_format = "#,##0"
ws["E8"] = "上位5件の合計"; ws["G8"] = "=SUM(G2:G6)"; ws["G8"].number_format = "#,##0"
for col, w in zip("ABCDEFGH", (10, 12, 26, 3, 14, 10, 12, 18)):
    ws.column_dimensions[col].width = w
wb.save(OUT)
