"""見本: 余計なスペースをTRIM・SUBSTITUTEで消す（自作データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/space-remove-trim-fullwidth.xlsx"
hd = PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()
ws = wb.active
ws.title = "スペースを消す"
heads = ["元のデータ", "TRIMだけ", "全角・特殊スペースも対応してTRIM", "スペースを全部消す", "元の文字数", "全部消した後の文字数"]
for c, h in enumerate(heads, 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
data = [" 山田 太郎 ", "佐藤  花子", "鈴木　次郎", "高橋　 美咲 ", "中村 健", "東京支店 "]
for r, a in enumerate(data, 2):
    ws.cell(r, 1, a)
    ws.cell(r, 2, f"=TRIM(A{r})")
    ws.cell(r, 3, f'=TRIM(SUBSTITUTE(SUBSTITUTE(A{r},"　"," "),_xlfn.UNICHAR(160)," "))')
    ws.cell(r, 4, f'=SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(A{r}," ",""),"　",""),_xlfn.UNICHAR(160),"")')
    ws.cell(r, 5, f"=LEN(A{r})")
    ws.cell(r, 6, f"=LEN(D{r})")
ws["H1"] = "検索する名前"; ws["I1"] = "元のデータで一致した件数"; ws["J1"] = "TRIM後の列で一致した件数"
for x in (ws["H1"], ws["I1"], ws["J1"]): x.font = Font(bold=True); x.fill = hd
ws["H2"] = "山田 太郎"
ws["I2"] = "=COUNTIF(A2:A7,H2)"
ws["J2"] = "=COUNTIF(C2:C7,H2)"
for col, w in zip("ABCDEFGHIJ", (16, 16, 30, 18, 12, 20, 3, 14, 24, 24)):
    ws.column_dimensions[col].width = w
wb.save(OUT)
