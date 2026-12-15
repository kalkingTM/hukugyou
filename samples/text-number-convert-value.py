"""見本: 数字なのに計算できない（文字列の数値）を数値に直す（自作データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/text-number-convert-value.xlsx"
hd = PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()

ws = wb.active
ws.title = "混ざった数字"
heads = ["元データ（文字列）", "文字列か", "文字数", "数値に直す", "数値か"]
for c, h in enumerate(heads, 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
raw = ["1200", " 3,500", "２８００", "4500 ", "5,000円"]
for r, v in enumerate(raw, 2):
    a = ws.cell(r, 1, v)
    a.number_format = "@"
    ws.cell(r, 2, f"=ISTEXT(A{r})")
    ws.cell(r, 3, f"=LEN(A{r})")
    ws.cell(r, 4, f'=VALUE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(ASC(A{r}),_xlfn.UNICHAR(160),""),"円",""),",","")," ",""))')
    ws.cell(r, 5, f"=ISNUMBER(D{r})")
ws.cell(7, 1, "合計（元データ）").font = Font(bold=True)
ws.cell(7, 4, "=SUM(A2:A6)")
ws.cell(8, 1, "合計（数値に直した後）").font = Font(bold=True)
ws.cell(8, 4, "=SUM(D2:D6)")
for col, w in zip("ABCDE", (24, 10, 8, 14, 10)):
    ws.column_dimensions[col].width = w

w2 = wb.create_sheet("きれいな数字の文字列")
for c, h in enumerate(["元データ（文字列）", "VALUE", "掛け算(*1)", "二重マイナス(--)"], 1):
    x = w2.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
for r, v in enumerate(["1200", "3400", "560"], 2):
    a = w2.cell(r, 1, v)
    a.number_format = "@"
    w2.cell(r, 2, f"=VALUE(A{r})")
    w2.cell(r, 3, f"=A{r}*1")
    w2.cell(r, 4, f"=--A{r}")
w2.cell(5, 1, "合計（元データ）").font = Font(bold=True)
w2.cell(5, 2, "=SUM(A2:A4)")
w2.cell(6, 1, "合計（VALUEの列）").font = Font(bold=True)
w2.cell(6, 2, "=SUM(B2:B4)")
for col, w in zip("ABCD", (22, 10, 12, 16)):
    w2.column_dimensions[col].width = w
wb.save(OUT)
