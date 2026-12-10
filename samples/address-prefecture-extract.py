"""見本: 住所から都道府県を取り出す（架空の住所）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = "public/files/address-prefecture-extract.xlsx"
PREF = ["北海道","青森県","岩手県","宮城県","秋田県","山形県","福島県","茨城県","栃木県","群馬県","埼玉県","千葉県","東京都","神奈川県","新潟県","富山県","石川県","福井県","山梨県","長野県","岐阜県","静岡県","愛知県","三重県","滋賀県","京都府","大阪府","兵庫県","奈良県","和歌山県","鳥取県","島根県","岡山県","広島県","山口県","徳島県","香川県","愛媛県","高知県","福岡県","佐賀県","長崎県","熊本県","大分県","宮崎県","鹿児島県","沖縄県"]
assert len(PREF) == 47
hd = PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()
ws = wb.active
ws.title = "住所分割"
for c, h in enumerate(["住所", "整形後", "都道府県", "市区町村以降", "確認"], 1):
    x = ws.cell(1, c, h); x.font = Font(bold=True); x.fill = hd
addr = ["東京都新宿区みどり町1-2-3", "神奈川県横浜市さくら区4-5", "大阪府大阪市あおぞら町2-1",
        "和歌山県和歌山市ひかり通り7", "北海道札幌市つばさ区3-3", "鹿児島県鹿児島市はな町5-6",
        "　東京都港区あさひ町9-9", "愛知県名古屋市みなと区1-1", "福岡市博多区ほし町2-2"]
for r, a in enumerate(addr, 2):
    ws.cell(r, 1, a)
    ws.cell(r, 2, f'=TRIM(SUBSTITUTE(A{r},"　"," "))')
    ws.cell(r, 3, f'=IF(OR(LEFT(B{r},3)="神奈川",LEFT(B{r},3)="和歌山",LEFT(B{r},3)="鹿児島"),LEFT(B{r},4),LEFT(B{r},3))')
    ws.cell(r, 4, f'=MID(B{r},LEN(C{r})+1,100)')
    ws.cell(r, 5, f'=IF(COUNTIF(都道府県一覧!$A$2:$A$48,C{r})=1,"OK","要確認")')
ws["G1"] = "都道府県"; ws["H1"] = "件数"
for x in (ws["G1"], ws["H1"]): x.font = Font(bold=True); x.fill = hd
ws["G2"] = "東京都"; ws["H2"] = "=COUNTIF($C$2:$C$10,G2)"
for col, w in zip("ABCDEFGH", (28, 28, 12, 22, 10, 3, 12, 8)):
    ws.column_dimensions[col].width = w
w2 = wb.create_sheet("都道府県一覧")
w2["A1"] = "都道府県"; w2["A1"].font = Font(bold=True); w2["A1"].fill = hd
for i, p in enumerate(PREF, 2):
    w2.cell(i, 1, p)
wb.save(OUT)
