"""見本: COUNTIFで重複を見つけ、条件付き書式で色を付ける（自作の架空データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import FormulaRule

OUT = "public/files/duplicate-check-countif-color.xlsx"
wb = Workbook()
s = wb.active
s.title = "顧客リスト"
hd = PatternFill("solid", fgColor="DDEBF7")
for c, v in zip("ABCD", ["顧客コード", "会社名", "同じコードの数", "2回目以降"]):
    s[f"{c}1"] = v
    s[f"{c}1"].font = Font(bold=True)
    s[f"{c}1"].fill = hd
rows = [("C001", "青空商事"), ("C002", "みどり工業"), ("C003", "さくら食品"),
        ("C002", "みどり工業"), ("C004", "あさひ印刷"), ("C005", "つばさ運輸"),
        ("C003", "さくら食品"), ("C006", "ひかり設備"), ("C002", "みどり工業"),
        ("C007", "かもめ文具")]
for i, (code, name) in enumerate(rows, 2):
    s.cell(i, 1, code)
    s.cell(i, 2, name)
    s.cell(i, 3, f"=COUNTIF($A$2:$A$11,A{i})")
    s.cell(i, 4, f'=IF(COUNTIF($A$2:A{i},A{i})>1,"重複","")')
s.conditional_formatting.add(
    "A2:D11",
    FormulaRule(formula=["COUNTIF($A$2:$A$11,$A2)>1"], fill=PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE")))
s["F1"] = "集計"; s["F1"].font = Font(bold=True)
s["F2"] = "全体の件数";            s["G2"] = "=COUNTA($A$2:$A$11)"
s["F3"] = "重複を含む行の数";      s["G3"] = '=COUNTIF($C$2:$C$11,">1")'
s["F4"] = "2回目以降の行の数";     s["G4"] = '=COUNTIF($D$2:$D$11,"重複")'
s["F5"] = "重複を除いた件数";      s["G5"] = "=SUMPRODUCT(1/COUNTIF($A$2:$A$11,$A$2:$A$11))"
for c, w in zip("ABCDFG", [12, 14, 16, 12, 22, 8]):
    s.column_dimensions[c].width = w
wb.save(OUT)
