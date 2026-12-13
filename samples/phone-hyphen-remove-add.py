"""見本: 電話番号・郵便番号のハイフンを消す／付ける（自作データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/phone-hyphen-remove-add.xlsx"
hd = PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()

ws = wb.active
ws.title = "電話番号"
heads = ["元のデータ", "ハイフンを消す", "ハイフンを付ける", "消した後の桁数"]
for c, h in enumerate(heads, 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
data = ["03-1234-5678", "090-1234-5678", "03－1234－5678", "06ー6789ー0123",
        "0312345678", "09012345678", "0120-123-456"]
for r, a in enumerate(data, 2):
    ws.cell(r, 1, a).number_format = "@"
    ws.cell(r, 2, f'=SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(A{r},"-",""),"－",""),"ー","")," ","")')
    ws.cell(r, 3, f'=IF(LEN(B{r})=11,LEFT(B{r},3)&"-"&MID(B{r},4,4)&"-"&RIGHT(B{r},4),'
                  f'IF(AND(LEN(B{r})=10,OR(LEFT(B{r},2)="03",LEFT(B{r},2)="06")),'
                  f'LEFT(B{r},2)&"-"&MID(B{r},3,4)&"-"&RIGHT(B{r},4),"要確認"))')
    ws.cell(r, 4, f"=LEN(B{r})")
for col, w in zip("ABCD", (20, 18, 20, 16)):
    ws.column_dimensions[col].width = w

wp = wb.create_sheet("郵便番号")
for c, h in enumerate(["元のデータ", "ハイフンを消す", "ハイフンを付ける"], 1):
    x = wp.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
for r, a in enumerate(["100-0001", "1000001", "530－0001", "60-0001"], 2):
    wp.cell(r, 1, a).number_format = "@"
    wp.cell(r, 2, f'=SUBSTITUTE(SUBSTITUTE(A{r},"-",""),"－","")')
    wp.cell(r, 3, f'=IF(LEN(B{r})=7,LEFT(B{r},3)&"-"&RIGHT(B{r},4),"要確認")')
for col, w in zip("ABC", (16, 16, 18)):
    wp.column_dimensions[col].width = w
wb.save(OUT)
