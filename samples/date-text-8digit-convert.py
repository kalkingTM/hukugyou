"""見本: 20261108 のような8桁の数字・文字列を日付に直す（自作データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/date-text-8digit-convert.xlsx"
hd = PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()

ws = wb.active
ws.title = "8桁の数字"
for c, h in enumerate(["元データ（8桁）", "日付に直す", "日付か", "曜日"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
raw = ["20261108", "20261115", "20261201", "20270105", "20261231"]
for r, v in enumerate(raw, 2):
    a = ws.cell(r, 1, v); a.number_format = "@"
    b = ws.cell(r, 2, f"=DATE(LEFT(A{r},4),MID(A{r},5,2),RIGHT(A{r},2))")
    b.number_format = "yyyy/mm/dd"
    ws.cell(r, 3, f"=ISNUMBER(B{r})")
    ws.cell(r, 4, f'=CHOOSE(WEEKDAY(B{r}),"日","月","火","水","木","金","土")')
for col, w in zip("ABCD", (18, 14, 10, 8)):
    ws.column_dimensions[col].width = w

w2 = wb.create_sheet("区切り付きの文字列")
for c, h in enumerate(["元データ（ドット区切り）", "日付に直す", "日付か"], 1):
    x = w2.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
raw2 = ["2026.11.08", "2026.11.15", "2026.12.01", "2027.01.05"]
for r, v in enumerate(raw2, 2):
    a = w2.cell(r, 1, v); a.number_format = "@"
    c = w2.cell(r, 2, f"=DATE(LEFT(A{r},4),MID(A{r},6,2),RIGHT(A{r},2))")
    c.number_format = "yyyy/mm/dd"
    w2.cell(r, 3, f"=ISNUMBER(B{r})")
for col, w in zip("ABC", (24, 14, 10)):
    w2.column_dimensions[col].width = w

w3 = wb.create_sheet("集計")
for c, h in enumerate(["日付（直した後）", "金額"], 1):
    x = w3.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
for r in range(2, 7):
    d = w3.cell(r, 1, f"='8桁の数字'!B{r}"); d.number_format = "yyyy/mm/dd"
    w3.cell(r, 2, [1000, 2000, 3000, 4000, 5000][r - 2])
w3.cell(8, 1, "11月分の合計").font = Font(bold=True)
w3.cell(8, 2, "=SUMPRODUCT((YEAR(A2:A6)=2026)*(MONTH(A2:A6)=11)*B2:B6)")
w3.column_dimensions["A"].width = 20
wb.save(OUT)
