"""見本: 先頭の0が消えるのを防ぐ・戻す（自作データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/leading-zero-keep-display.xlsx"
hd = PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()

ws = wb.active
ws.title = "社員番号"
for c, h in enumerate(["元の数値", "TEXTで5桁", "RIGHTで5桁", "文字数", "表示形式だけ5桁"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
for r, v in enumerate([123, 4567, 89, 12345, 7], 2):
    ws.cell(r, 1, v)
    ws.cell(r, 2, f'=TEXT(A{r},"00000")')
    ws.cell(r, 3, f'=RIGHT("00000"&A{r},5)')
    ws.cell(r, 4, f"=LEN(B{r})")
    e = ws.cell(r, 5, f"=A{r}")
    e.number_format = "00000"
for col, w in zip("ABCDE", (12, 14, 14, 10, 18)):
    ws.column_dimensions[col].width = w

wp = wb.create_sheet("電話番号")
for c, h in enumerate(["0が消えた番号", "0を付け直す", "文字数"], 1):
    x = wp.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
for r, v in enumerate([312345678, 9012345678, 667890123, 8098765432], 2):
    wp.cell(r, 1, v)
    wp.cell(r, 2, f'="0"&A{r}')
    wp.cell(r, 3, f"=LEN(B{r})")
for col, w in zip("ABC", (18, 16, 10)):
    wp.column_dimensions[col].width = w
wb.save(OUT)
