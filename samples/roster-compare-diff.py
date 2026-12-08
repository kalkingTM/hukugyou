"""見本: 新旧2つの名簿を社員番号で比較して、追加・なくなった・部署変更を判定する"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import FormulaRule

OUT = "public/files/roster-compare-diff.xlsx"
wb = Workbook()
hd = PatternFill("solid", fgColor="DDEBF7")
old = [(1001, "青木 太郎", "営業部"), (1002, "石井 花子", "総務部"), (1003, "上田 健", "経理部"),
       (1004, "遠藤 美咲", "営業部"), (1005, "小川 翔", "開発部"), (1006, "加藤 恵", "総務部"),
       (1007, "菊地 悟", "経理部")]
new = [(1001, "青木 太郎", "営業部"), (1002, "石井 花子", "経理部"), (1003, "上田 健", "経理部"),
       (1005, "小川 翔", "開発部"), (1006, "加藤 恵", "総務部"), (1007, "菊地 悟", "営業部"),
       (1008, "佐々木 優", "開発部"), (1009, "清水 光", "営業部")]

wo = wb.active; wo.title = "旧名簿"
wn = wb.create_sheet("新名簿")
def head(ws, hs):
    for c, h in enumerate(hs, 1):
        x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
head(wo, ["社員番号", "氏名", "部署", "新名簿の部署", "状態"])
head(wn, ["社員番号", "氏名", "部署", "旧名簿の部署", "状態"])
for r, (n, nm, d) in enumerate(old, 2):
    wo.cell(r, 1, n); wo.cell(r, 2, nm); wo.cell(r, 3, d)
    wo.cell(r, 4, f'=IFERROR(INDEX(新名簿!$C$2:$C$9,MATCH(A{r},新名簿!$A$2:$A$9,0)),"")')
    wo.cell(r, 5, f'=IF(COUNTIF(新名簿!$A$2:$A$9,A{r})=0,"新名簿にない",IF(D{r}<>C{r},"部署変更","変更なし"))')
for r, (n, nm, d) in enumerate(new, 2):
    wn.cell(r, 1, n); wn.cell(r, 2, nm); wn.cell(r, 3, d)
    wn.cell(r, 4, f'=IFERROR(INDEX(旧名簿!$C$2:$C$8,MATCH(A{r},旧名簿!$A$2:$A$8,0)),"")')
    wn.cell(r, 5, f'=IF(COUNTIF(旧名簿!$A$2:$A$8,A{r})=0,"追加",IF(D{r}<>C{r},"部署変更","変更なし"))')
yellow = PatternFill("solid", bgColor="FFF2CC")
wo.conditional_formatting.add("A2:E8", FormulaRule(formula=['$E2<>"変更なし"'], fill=yellow))
wn.conditional_formatting.add("A2:E9", FormulaRule(formula=['$E2<>"変更なし"'], fill=yellow))
wn["G1"] = "件数"; wn["G1"].font = Font(bold=True); wn["G1"].fill = hd
for i, s in enumerate(["追加", "部署変更", "変更なし"], 2):
    wn.cell(i, 7, s); wn.cell(i, 8, f'=COUNTIF($E$2:$E$9,G{i})')
wo["G1"] = "件数"; wo["G1"].font = Font(bold=True); wo["G1"].fill = hd
for i, s in enumerate(["新名簿にない", "部署変更", "変更なし"], 2):
    wo.cell(i, 7, s); wo.cell(i, 8, f'=COUNTIF($E$2:$E$8,G{i})')
for ws in (wo, wn):
    for col, w in zip("ABCDEFGH", (10, 12, 10, 14, 14, 3, 14, 6)):
        ws.column_dimensions[col].width = w
wb.save(OUT)
