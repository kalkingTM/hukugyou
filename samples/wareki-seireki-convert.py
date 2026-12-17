"""見本: 西暦と和暦（令和・平成・昭和）を相互に変換する（自作データ）"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/wareki-seireki-convert.xlsx"
hd = PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()

def head(ws, names):
    for c, h in enumerate(names, 1):
        x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd

# 元号表（LOOKUPのため開始日の昇順）
tb = wb.active
tb.title = "元号表"
head(tb, ["元号", "開始日", "西暦との差（開始年-1）", "終了日"])
rows = [("昭和", dt.date(1926, 12, 25), 1925, dt.date(1989, 1, 7)),
        ("平成", dt.date(1989, 1, 8), 1988, dt.date(2019, 4, 30)),
        ("令和", dt.date(2019, 5, 1), 2018, dt.date(9999, 12, 31))]
for r, row in enumerate(rows, 2):
    for c, v in enumerate(row, 1):
        x = tb.cell(r, c, v)
        if isinstance(v, dt.date): x.number_format = "yyyy/mm/dd"
for col, w in zip("ABCD", (8, 14, 24, 14)):
    tb.column_dimensions[col].width = w

# 西暦→和暦
w1 = wb.create_sheet("西暦→和暦", 0)
head(w1, ["西暦の日付", "元号", "和暦の年", "和暦の表記"])
dates = [dt.date(2026, 12, 18), dt.date(2019, 5, 1), dt.date(2019, 4, 30),
         dt.date(1989, 1, 8), dt.date(1989, 1, 7), dt.date(1900, 1, 1)]
for r, d in enumerate(dates, 2):
    a = w1.cell(r, 1, d); a.number_format = "yyyy/mm/dd"
    w1.cell(r, 2, f'=IFERROR(LOOKUP(A{r},元号表!$B$2:$B$4,元号表!$A$2:$A$4),"対象外")')
    w1.cell(r, 3, f'=IF(B{r}="対象外","",YEAR(A{r})-LOOKUP(A{r},元号表!$B$2:$B$4,元号表!$C$2:$C$4))')
    w1.cell(r, 4, f'=IF(B{r}="対象外","",B{r}&IF(C{r}=1,"元",C{r})&"年"&MONTH(A{r})&"月"&DAY(A{r})&"日")')
for col, w in zip("ABCD", (14, 8, 10, 18)):
    w1.column_dimensions[col].width = w

# 和暦→西暦
w2 = wb.create_sheet("和暦→西暦", 1)
head(w2, ["和暦の文字列", "元号", "和暦の年", "西暦の年", "西暦の日付", "元号の期間内か"])
txt = ["令和8年12月18日", "令和元年5月1日", "平成31年4月30日",
       "平成元年1月8日", "昭和64年1月7日", "平成31年5月1日"]
for r, v in enumerate(txt, 2):
    a = w2.cell(r, 1, v); a.number_format = "@"
    w2.cell(r, 2, f"=LEFT(A{r},2)")
    w2.cell(r, 3, f'=IF(MID(A{r},3,1)="元",1,VALUE(MID(A{r},3,FIND("年",A{r})-3)))')
    w2.cell(r, 4, f"=C{r}+VLOOKUP(B{r},元号表!$A$2:$D$4,3,FALSE)")
    e = w2.cell(r, 5, f'=DATE(D{r},MID(A{r},FIND("年",A{r})+1,FIND("月",A{r})-FIND("年",A{r})-1),MID(A{r},FIND("月",A{r})+1,FIND("日",A{r})-FIND("月",A{r})-1))')
    e.number_format = "yyyy/mm/dd"
    w2.cell(r, 6, f"=AND(E{r}>=VLOOKUP(B{r},元号表!$A$2:$D$4,2,FALSE),E{r}<=VLOOKUP(B{r},元号表!$A$2:$D$4,4,FALSE))")
for col, w in zip("ABCDEF", (18, 8, 10, 10, 14, 16)):
    w2.column_dimensions[col].width = w
wb.save(OUT)
