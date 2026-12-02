"""見本: 入力規則で半角だけ・全角だけの入力に制限する（自作の架空データ）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

OUT = "public/files/input-rule-halfwidth-fullwidth.xlsx"
wb = Workbook()
s = wb.active
s.title = "入力"
hd = PatternFill("solid", fgColor="DDEBF7")
inp = PatternFill("solid", fgColor="FFF2CC")
bold = Font(bold=True)

heads = ["社員番号（半角のみ）", "氏名（全角のみ）", "社員番号の確認", "氏名の確認"]
for c, h in enumerate(heads, 1):
    x = s.cell(1, c, h); x.font = bold; x.fill = hd
rows = [("A001", "山田　太郎"), ("Ａ００２", "佐藤花子"), ("B003", "Suzuki 鈴木"), ("C004", "高橋　次郎")]
for i, (a, b) in enumerate(rows, 2):
    s.cell(i, 1, a).fill = inp
    s.cell(i, 2, b).fill = inp
    s.cell(i, 3, f'=IF(LENB(A{i})=LEN(A{i}),"OK","全角が混ざっている")')
    s.cell(i, 4, f'=IF(LENB(B{i})=LEN(B{i})*2,"OK","半角が混ざっている")')

dv1 = DataValidation(type="custom", formula1="=LENB(A2)=LEN(A2)", allow_blank=True, imeMode="off")
dv1.error = "社員番号は半角で入力してください"; dv1.errorTitle = "入力エラー"
dv2 = DataValidation(type="custom", formula1="=LENB(B2)=LEN(B2)*2", allow_blank=True, imeMode="hiragana")
dv2.error = "氏名は全角で入力してください"; dv2.errorTitle = "入力エラー"
s.add_data_validation(dv1); s.add_data_validation(dv2)
dv1.add("A2:A100"); dv2.add("B2:B100")

s["F1"] = "要確認の件数"; s["F1"].font = bold; s["F1"].fill = hd
s["F2"] = '=COUNTIF(C2:D5,"<>OK")'
for col, w in zip("ABCDF", (22, 18, 20, 18, 14)):
    s.column_dimensions[col].width = w
wb.save(OUT)
