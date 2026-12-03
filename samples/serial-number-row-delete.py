"""見本: 行を削除・挿入しても崩れない連番（自作の架空データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/serial-number-row-delete.xlsx"
wb = Workbook()
s = wb.active
s.title = "連番"
hd = PatternFill("solid", fgColor="DDEBF7")
bold = Font(bold=True)
heads = ["No（ROW関数）", "品名", "数量", "No（空行を飛ばす）", "No（絞り込み中の表示行）"]
for c, h in enumerate(heads, 1):
    x = s.cell(1, c, h); x.font = bold; x.fill = hd
items = [("ボールペン", 30), ("A4コピー用紙", 5), ("クリアファイル", 50), (None, None), ("付箋", 20), ("ホッチキス針", 10)]
for i, (n, q) in enumerate(items, 2):
    s.cell(i, 1, "=ROW()-ROW($A$1)")
    if n:
        s.cell(i, 2, n); s.cell(i, 3, q)
    s.cell(i, 4, f'=IF(B{i}="","",COUNTA($B$2:B{i}))')
    s.cell(i, 5, f"=SUBTOTAL(103,$B$2:B{i})")
for col, w in zip("ABCDE", (16, 18, 8, 22, 26)):
    s.column_dimensions[col].width = w
wb.save(OUT)
