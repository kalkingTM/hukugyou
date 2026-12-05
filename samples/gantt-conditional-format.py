"""見本: 開始日と終了日から横棒を描くガントチャート（自作の架空データ）"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L

OUT = "public/files/gantt-conditional-format.xlsx"
wb = Workbook()
s = wb.active
s.title = "予定表"
hd = PatternFill("solid", fgColor="DDEBF7")
bold = Font(bold=True)
for c, v in zip("ABCD", ["タスク", "開始日", "終了日", "日数"]):
    s[f"{c}1"] = v
tasks = [("企画書作成", dt.date(2026, 12, 7), dt.date(2026, 12, 11)),
         ("資料収集", dt.date(2026, 12, 9), dt.date(2026, 12, 15)),
         ("社内レビュー", dt.date(2026, 12, 14), dt.date(2026, 12, 16)),
         ("修正", dt.date(2026, 12, 16), dt.date(2026, 12, 18)),
         ("提出", dt.date(2026, 12, 21), dt.date(2026, 12, 21))]
for i, (n, a, b) in enumerate(tasks, 2):
    s.cell(i, 1, n); s.cell(i, 2, a); s.cell(i, 3, b)
    s.cell(i, 4, f"=C{i}-B{i}+1")
    s.cell(i, 2).number_format = s.cell(i, 3).number_format = "m/d"
FIRST, LAST = 5, 19  # E..S = 15日分
s.cell(1, FIRST, "=MIN($B$2:$B$6)")
for c in range(FIRST + 1, LAST + 1):
    s.cell(1, c, f"={L(c-1)}1+1")
for c in range(FIRST, LAST + 1):
    s.cell(1, c).number_format = "d"
    s.cell(7, c, f"={L(c)}1"); s.cell(7, c).number_format = "aaa"
s["A7"] = "曜日"
s["A9"] = "棒の日数の合計（確認用）"
s["D9"] = f"=SUMPRODUCT(({L(FIRST)}$1:{L(LAST)}$1>=$B$2:$B$6)*({L(FIRST)}$1:{L(LAST)}$1<=$C$2:$C$6))"
for c in range(1, LAST + 1):
    for r in (1,):
        s.cell(r, c).font = bold; s.cell(r, c).fill = hd
rng = f"{L(FIRST)}2:{L(LAST)}6"
s.conditional_formatting.add(rng, FormulaRule(
    formula=[f"AND({L(FIRST)}$1>=$B2,{L(FIRST)}$1<=$C2)"], fill=PatternFill("solid", bgColor="5B9BD5", fgColor="5B9BD5"), stopIfTrue=False))
s.conditional_formatting.add(f"{L(FIRST)}1:{L(LAST)}1", FormulaRule(
    formula=[f"WEEKDAY({L(FIRST)}$1,2)>=6"], fill=PatternFill("solid", bgColor="F8CBAD", fgColor="F8CBAD")))
s.conditional_formatting.add(rng, FormulaRule(
    formula=[f"{L(FIRST)}$1=TODAY()"], fill=PatternFill("solid", bgColor="FFF2CC", fgColor="FFF2CC")))
s.column_dimensions["A"].width = 24
for c in "BCD":
    s.column_dimensions[c].width = 8
for c in range(FIRST, LAST + 1):
    s.column_dimensions[L(c)].width = 4
wb.save(OUT)
