"""見本: 売上の順位をRANKで付け、同点の扱い(同順位・平均順位・連番)と部署内順位を出す"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/rank-tie-handling.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "順位"
hd = PatternFill("solid", fgColor="DDEBF7")
heads = ["担当者", "部署", "売上", "順位(RANK)", "平均順位(RANK.AVG)", "同点なし連番", "部署内順位"]
for c, h in enumerate(heads, 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
data = [("田中", "東", 520000), ("鈴木", "西", 480000), ("佐藤", "東", 480000),
        ("高橋", "西", 395000), ("伊藤", "東", 610000), ("渡辺", "西", 395000),
        ("山本", "東", 395000), ("中村", "西", 270000)]
last = 1 + len(data)
for r, (n, d, v) in enumerate(data, 2):
    ws.cell(r, 1, n); ws.cell(r, 2, d); ws.cell(r, 3, v)
    ws.cell(r, 4, f"=RANK(C{r},$C$2:$C${last},0)")
    ws.cell(r, 5, f"=_xlfn.RANK.AVG(C{r},$C$2:$C${last},0)")
    ws.cell(r, 6, f"=RANK(C{r},$C$2:$C${last},0)+COUNTIF($C$2:C{r},C{r})-1")
    ws.cell(r, 7, f'=COUNTIFS($B$2:$B${last},B{r},$C$2:$C${last},">"&C{r})+1')
    ws.cell(r, 3).number_format = "#,##0"
for col, w in zip("ABCDEFG", (10, 8, 12, 14, 22, 16, 12)):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
wb.save(OUT)
