"""見本: 空白行を飛ばして上に詰めた一覧を数式で作る（自作データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/blank-rows-remove-compact.xlsx"
hd = PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()
ws = wb.active
ws.title = "元データ"
rows = {
    1: ["伝票番号", "担当", "金額", "詰める順の番号"],
    2: ["A001", "山田", 5000], 3: ["A002", "佐藤", 3200],
    5: ["A003", "鈴木", 4800],
    8: ["A004", "田中", 1500], 9: ["A005", "高橋", 7200],
    11: ["A006", "伊藤", 2600], 12: ["A007", "渡辺", 3900],
}
for r, row in rows.items():
    for c, v in enumerate(row, 1):
        x = ws.cell(r, c, v)
        if r == 1:
            x.font = Font(bold=True); x.fill = hd
for r in range(2, 13):
    ws.cell(r, 4, f'=IF(COUNTA(A{r}:C{r})=0,"",MAX(D$1:D{r-1})+1)')
ws["F1"] = "空白行の数"; ws["F1"].font = Font(bold=True)
ws["G1"] = "=ROWS(A2:A12)-MAX(D2:D12)"
for c, w in zip("ABCDEFG", (12, 8, 8, 16, 3, 12, 6)):
    ws.column_dimensions[c].width = w

wc = wb.create_sheet("詰めた表")
for c, h in enumerate(["伝票番号", "担当", "金額"], 1):
    x = wc.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
for r in range(2, 13):
    for c, col in enumerate("ABC", 1):
        wc.cell(r, c, f'=IFERROR(INDEX(元データ!{col}$2:{col}$12,MATCH(ROW()-1,元データ!$D$2:$D$12,0)),"")')
wc["E1"] = "金額の合計"; wc["E1"].font = Font(bold=True)
wc["F1"] = "=SUM(C2:C12)"
for c, w in zip("ABCDEF", (12, 8, 8, 3, 12, 8)):
    wc.column_dimensions[c].width = w
wb.save(OUT)
