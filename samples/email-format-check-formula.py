"""見本: メールアドレスの形式を数式でチェックする"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import CellIsRule

OUT = "public/files/email-format-check-formula.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "チェック"
hd = PatternFill("solid", fgColor="DDEBF7")
for c, h in enumerate(["メールアドレス", "@の数", "判定", "要確認の理由"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
data = [
    "taro.yamada@example.com",
    "hanako@example",
    "sato.example.com",
    "suzuki@@example.com",
    "tanaka @example.com",
    "ito..k@example.com",
    "kato@example.co.jp",
    "@example.com",
    "watanabe@example.com.",
    "nakamura_01@sub.example.co.jp",
    "y-kobayashi+news@example.jp",
    "mori\u3000@example.com",
]
for r, v in enumerate(data, 2):
    ws.cell(r, 1, v)
    ws.cell(r, 2, f'=LEN(A{r})-LEN(SUBSTITUTE(A{r},"@",""))')
    ws.cell(r, 3, (
        f'=IF(IFERROR(AND(B{r}=1,FIND("@",A{r})>1,'
        f'ISNUMBER(FIND(".",A{r},FIND("@",A{r})+2)),'
        f'ISERROR(FIND(" ",A{r})),ISERROR(FIND("\u3000",A{r})),'
        f'ISERROR(FIND("..",A{r})),ISERROR(FIND(".@",A{r})),ISERROR(FIND("@.",A{r})),'
        f'LEFT(A{r},1)<>".",RIGHT(A{r},1)<>"."),FALSE),"OK","要確認")'
    ))
    ws.cell(r, 4, (
        f'=IF(C{r}="OK","",IF(B{r}=0,"@がない",IF(B{r}>1,"@が2つ以上",'
        f'IF(OR(NOT(ISERROR(FIND(" ",A{r}))),NOT(ISERROR(FIND("\u3000",A{r})))),"スペースが入っている",'
        f'IF(FIND("@",A{r})=1,"@の前が空",IF(NOT(ISNUMBER(FIND(".",A{r},FIND("@",A{r})+2))),"@の後ろにドメインの . がない","ドットの位置がおかしい"))))))'
    ))
ws["F1"] = "OKの件数"; ws["G1"] = '=COUNTIF(C2:C13,"OK")'
ws["F2"] = "要確認の件数"; ws["G2"] = '=COUNTIF(C2:C13,"要確認")'
ws["F1"].font = ws["F2"].font = Font(bold=True)
ws.conditional_formatting.add("C2:C13", CellIsRule(operator="equal", formula=['"要確認"'], fill=PatternFill("solid", bgColor="F8CBAD")))
for col, w in zip("ABCDFG", (34, 8, 10, 30, 14, 8)):
    ws.column_dimensions[col].width = w
wb.save(OUT)
