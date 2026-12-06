"""見本: 完了数と全体数から進捗率を出す（自作の架空データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

OUT = "public/files/progress-rate-completed-count.xlsx"
wb = Workbook()
s = wb.active
s.title = "進捗表"
hd = PatternFill("solid", fgColor="DDEBF7")
for c, v in zip("ABCD", ["タスク", "担当", "状況", "工数(時間)"]):
    s[f"{c}1"] = v
    s[f"{c}1"].font = Font(bold=True)
    s[f"{c}1"].fill = hd
rows = [("見積書の作成", "田中", "完了", 2),
        ("請求書の発行", "田中", "完了", 3),
        ("取引先への連絡", "佐藤", "完了", 1),
        ("資料の印刷", "佐藤", "進行中", 1),
        ("会議の日程調整", "鈴木", "進行中", 2),
        ("議事録の作成", "鈴木", "未着手", 2),
        ("在庫の確認", "高橋", "完了", 4),
        ("発注書の作成", "高橋", "未着手", 3),
        ("", "", "", None),
        ("", "", "", None)]
for i, r in enumerate(rows, 2):
    for j, v in enumerate(r, 1):
        if v not in ("", None):
            s.cell(i, j, v)
dv = DataValidation(type="list", formula1='"完了,進行中,未着手"', allow_blank=True)
s.add_data_validation(dv)
dv.add("C2:C11")

s["F1"] = "集計"; s["F1"].font = Font(bold=True)
s["F2"] = "全体の数";  s["G2"] = "=COUNTA($A$2:$A$11)"
s["F3"] = "完了数";    s["G3"] = '=COUNTIF($C$2:$C$11,"完了")'
s["F4"] = "進捗率（件数）"; s["G4"] = "=IF(G2=0,0,G3/G2)"
s["F5"] = "進捗率（工数）"; s["G5"] = '=IF(SUM($D$2:$D$11)=0,0,SUMIFS($D$2:$D$11,$C$2:$C$11,"完了")/SUM($D$2:$D$11))'
s["G4"].number_format = s["G5"].number_format = "0%"

s["F7"] = "担当"; s["G7"] = "全体"; s["H7"] = "完了"; s["I7"] = "進捗率"
for c in "FGHI":
    s[f"{c}7"].font = Font(bold=True); s[f"{c}7"].fill = hd
for i, n in enumerate(["田中", "佐藤", "鈴木", "高橋"], 8):
    s[f"F{i}"] = n
    s[f"G{i}"] = f"=COUNTIF($B$2:$B$11,F{i})"
    s[f"H{i}"] = f'=COUNTIFS($B$2:$B$11,F{i},$C$2:$C$11,"完了")'
    s[f"I{i}"] = f"=IF(G{i}=0,0,H{i}/G{i})"
    s[f"I{i}"].number_format = "0%"
s.column_dimensions["A"].width = 20
s.column_dimensions["F"].width = 16
wb.save(OUT)
