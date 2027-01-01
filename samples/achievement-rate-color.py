"""見本: 目標達成率を出し、100%以上・80%以上・80%未満で行の色を変える(条件付き書式)"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import FormulaRule

OUT = "public/files/achievement-rate-color.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "達成率"
hd = PatternFill("solid", fgColor="DDEBF7")
heads = ["担当者", "目標", "実績", "達成率", "判定"]
for c, h in enumerate(heads, 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
data = [("田中", 500000, 540000), ("鈴木", 400000, 400000), ("佐藤", 600000, 510000),
        ("高橋", 300000, 225000), ("伊藤", 800000, 880000), ("渡辺", 500000, 400000),
        ("山本", 0, 100000), ("中村", 350000, 315000)]
last = 1 + len(data)
for r, (n, t, a) in enumerate(data, 2):
    ws.cell(r, 1, n); ws.cell(r, 2, t); ws.cell(r, 3, a)
    ws.cell(r, 4, f'=IF(B{r}=0,"",C{r}/B{r})')
    ws.cell(r, 5, f'=IF(D{r}="","目標なし",IF(D{r}>=1,"達成",IF(D{r}>=0.8,"あと一歩","未達")))')
    ws.cell(r, 2).number_format = "#,##0"
    ws.cell(r, 3).number_format = "#,##0"
    ws.cell(r, 4).number_format = "0.0%"
rng = f"A2:E{last}"
green = PatternFill("solid", bgColor="C6EFCE", fgColor="C6EFCE")
yellow = PatternFill("solid", bgColor="FFEB9C", fgColor="FFEB9C")
red = PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE")
ws.conditional_formatting.add(rng, FormulaRule(formula=['AND($D2<>"",$D2>=1)'], fill=green))
ws.conditional_formatting.add(rng, FormulaRule(formula=['AND($D2<>"",$D2>=0.8,$D2<1)'], fill=yellow))
ws.conditional_formatting.add(rng, FormulaRule(formula=['AND($D2<>"",$D2<0.8)'], fill=red))
for col, w in zip("ABCDE", (10, 12, 12, 10, 12)):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
wb.save(OUT)
