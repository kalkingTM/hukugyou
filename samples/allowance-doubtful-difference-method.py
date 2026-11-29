"""見本: 貸倒引当金（差額補充法）の繰入額・戻入額を出す計算表（自作の架空データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

OUT = "public/files/allowance-doubtful-difference-method.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "計算表"
hd = PatternFill("solid", fgColor="DDEBF7")
inp = PatternFill("solid", fgColor="FFF2CC")
bold = Font(bold=True)

ws["A1"] = "貸倒引当金の計算（差額補充法）"; ws["A1"].font = Font(bold=True, size=13)
for c, h in enumerate(["債権の種類", "期末残高", "設定率", "設定額"], 1):
    x = ws.cell(3, c, h); x.font = bold; x.fill = hd; x.alignment = Alignment(horizontal="center")
data = [("売掛金", 8400000, 0.01), ("受取手形", 2150000, 0.01)]
for i, (k, v, r) in enumerate(data, 4):
    ws.cell(i, 1, k)
    ws.cell(i, 2, v).fill = inp
    ws.cell(i, 3, r).fill = inp
    ws.cell(i, 4, f"=ROUND(B{i}*C{i},0)")
    ws.cell(i, 2).number_format = "#,##0"; ws.cell(i, 3).number_format = "0.0%"; ws.cell(i, 4).number_format = "#,##0"
ws["A6"] = "合計"; ws["A6"].font = bold
ws["B6"] = "=SUM(B4:B5)"; ws["D6"] = "=SUM(D4:D5)"
for a in ("B6", "D6"):
    ws[a].number_format = "#,##0"; ws[a].font = bold

for c, h in enumerate(["ケース", "繰入前の貸倒引当金残高", "設定額", "差額（設定額-残高）", "仕訳", "金額", "仕訳後の残高"], 1):
    x = ws.cell(8, c, h); x.font = bold; x.fill = hd; x.alignment = Alignment(horizontal="center", wrap_text=True)
for i, (k, bal) in enumerate([("ケースA（残高が足りない）", 40000), ("ケースB（残高が多すぎる）", 120000), ("ケースC（ちょうど同じ）", 105500)], 9):
    ws.cell(i, 1, k)
    ws.cell(i, 2, bal).fill = inp
    ws.cell(i, 3, "=$D$6")
    ws.cell(i, 4, f"=C{i}-B{i}")
    ws.cell(i, 5, f'=IF(D{i}>0,"貸倒引当金繰入額 / 貸倒引当金",IF(D{i}<0,"貸倒引当金 / 貸倒引当金戻入","仕訳なし"))')
    ws.cell(i, 6, f"=ABS(D{i})")
    ws.cell(i, 7, f"=B{i}+D{i}")
    for c in (2, 3, 4, 6, 7):
        ws.cell(i, c).number_format = "#,##0"
ws["A13"] = "※ 設定率1%は説明用の仮の数字です。実際の率は会社の方針や実績で決めます。"
ws.column_dimensions["A"].width = 26
for col, w in zip("BCDEFG", (16, 12, 18, 34, 12, 14)):
    ws.column_dimensions[col].width = w
ws.row_dimensions[8].height = 32
wb.save(OUT)
