"""見本: 入出金を入れると残高が自動で出る小口現金出納帳と、実際の現金との差異チェック"""
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import FormulaRule

OUT = "public/files/petty-cash-book-balance.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "出納帳"
hd = PatternFill("solid", fgColor="DDEBF7")
for c, h in enumerate(["日付", "摘要", "入金", "出金", "残高"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
rows = [
    (date(2026, 12, 1), "前月繰越", 50000, None),
    (date(2026, 12, 3), "文房具", None, 1280),
    (date(2026, 12, 5), "郵便切手", None, 2400),
    (date(2026, 12, 8), "現金補充", 20000, None),
    (date(2026, 12, 10), "タクシー代", None, 3650),
    (date(2026, 12, 15), "来客用茶菓子", None, 1980),
    (date(2026, 12, 20), "宅配便", None, 1100),
]
LAST = 20
for i, (d, t, inn, out) in enumerate(rows):
    r = 2 + i
    ws.cell(r, 1, d); ws.cell(r, 2, t)
    if inn is not None: ws.cell(r, 3, inn)
    if out is not None: ws.cell(r, 4, out)
# 残高: 1行目は入金-出金、2行目以降は前の残高+入金-出金。入力のない行は空白
ws["E2"] = '=IF(AND(C2="",D2=""),"",C2-D2)'
for r in range(3, LAST + 1):
    ws.cell(r, 5, f'=IF(AND(C{r}="",D{r}=""),"",E{r-1}+C{r}-D{r})')
for r in range(2, LAST + 1):
    ws.cell(r, 1).number_format = "m/d"
    for c in (3, 4, 5):
        ws.cell(r, c).number_format = "#,##0"
red = PatternFill("solid", bgColor="FFC7CE")
ws.conditional_formatting.add(f"E2:E{LAST}", FormulaRule(formula=['AND(ISNUMBER($E2),$E2<0)'], fill=red, font=Font(color="9C0006")))
# 集計と差異チェック
ws["G1"] = "月末の確認"; ws["G1"].font = Font(bold=True); ws["G1"].fill = hd; ws["H1"].fill = hd
ws["G2"] = "帳簿の残高"; ws["H2"] = f"=SUM(C2:C{LAST})-SUM(D2:D{LAST})"
ws["G3"] = "実際の現金（数えた額）"; ws["H3"] = 59000
ws["G4"] = "差異（実際−帳簿）"; ws["H4"] = "=H3-H2"
ws["G5"] = "判定"; ws["H5"] = '=IF(H4=0,"一致","差異あり")'
ws["G7"] = "入金合計"; ws["H7"] = f"=SUM(C2:C{LAST})"
ws["G8"] = "出金合計"; ws["H8"] = f"=SUM(D2:D{LAST})"
for a in ("H2", "H3", "H4", "H7", "H8"):
    ws[a].number_format = "#,##0"
ws["H5"].alignment = Alignment(horizontal="right")
for col, w in zip("ABCDEFGH", (8, 16, 10, 10, 10, 3, 24, 12)):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
wb.save(OUT)
