"""見本: メンバーが順番に回る当番表（自作の架空データ）"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/duty-roster-rotation.xlsx"
wb = Workbook()
s = wb.active
s.title = "当番表"
hd = PatternFill("solid", fgColor="DDEBF7")
bold = Font(bold=True)
heads = {"A1": "週の開始日（月曜）", "B1": "当番（週替わり）", "D1": "日付（平日）", "E1": "当番（平日のみ日替わり）",
         "G1": "メンバー", "I1": "開始日（最初の当番の日）"}
for k, v in heads.items():
    s[k] = v; s[k].font = bold; s[k].fill = hd
for i, n in enumerate(["田中", "佐藤", "鈴木", "高橋"], 2):
    s.cell(i, 7, n)
s["I2"] = dt.date(2026, 1, 5)
s["A2"] = "=$I$2"
for r in range(3, 8):
    s.cell(r, 1, f"=A{r-1}+7")
for r in range(2, 8):
    s.cell(r, 2, f"=INDEX($G$2:$G$5,MOD((A{r}-$I$2)/7,COUNTA($G$2:$G$5))+1)")
s["D2"] = "=$I$2"
for r in range(3, 12):
    s.cell(r, 4, f"=WORKDAY(D{r-1},1)")
for r in range(2, 12):
    s.cell(r, 5, f"=INDEX($G$2:$G$5,MOD(NETWORKDAYS($I$2,D{r})-1,COUNTA($G$2:$G$5))+1)")
for r in range(2, 8):
    s.cell(r, 1).number_format = "yyyy/m/d"
for r in range(2, 12):
    s.cell(r, 4).number_format = "yyyy/m/d(aaa)"
s["I2"].number_format = "yyyy/m/d"
for col, w in zip("ABCDEFGHI", (20, 18, 3, 18, 26, 3, 12, 3, 26)):
    s.column_dimensions[col].width = w
wb.save(OUT)
