"""見本: 全角と半角が混ざったデータをASC関数・JIS関数でそろえる（自作データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/zenkaku-hankaku-unify-asc-jis.xlsx"
hd = PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()
ws = wb.active
ws.title = "文字をそろえる"
for c, h in enumerate(["元のデータ", "半角にそろえる", "全角にそろえる", "元と半角版は同じか"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
data = ["ＡＢ－１２３", "AB-123", "ab-123", "ｱｲｳ", "ヤマダ", "ガクセイ", "ﾊﾞﾅﾅ"]
for r, a in enumerate(data, 2):
    ws.cell(r, 1, a)
    ws.cell(r, 2, f"=ASC(A{r})")
    ws.cell(r, 3, f"=JIS(A{r})")
    ws.cell(r, 4, f'=IF(A{r}=B{r},"同じ","違う")')
ws["F1"] = "全角の数字"; ws["G1"] = "計算できる数値"
for x in (ws["F1"], ws["G1"]): x.font = Font(bold=True); x.fill = hd
for r, v in enumerate(["１２３", "４５", "６"], 2):
    ws.cell(r, 6, v)
    ws.cell(r, 7, f"=VALUE(ASC(F{r}))")
ws["F6"] = "合計"; ws["G6"] = "=SUM(G2:G4)"
for col, w in zip("ABCDEFG", (18, 18, 18, 18, 3, 12, 14)):
    ws.column_dimensions[col].width = w
wb.save(OUT)
