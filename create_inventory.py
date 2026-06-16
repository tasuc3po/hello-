import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
import datetime

wb = openpyxl.Workbook()

# ── 共通スタイル ──────────────────────────────────────────────
thin   = Side(style="thin", color="AAAAAA")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
body_font = Font(size=10)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

# ── シート1: 在庫一覧 ──────────────────────────────────────────
ws = wb.active
ws.title = "在庫一覧"

headers = [
    "管理番号", "機械種別", "メーカー", "型番・機種名", "シリアル番号",
    "購入年月", "経過年数", "購入価格(円)", "使用頻度", "使用状況",
    "保管場所", "使用者", "コンディション", "燃料・混合比",
    "最終整備・修理日", "付属品・消耗品", "保証期限", "備考"
]

header_fill = PatternFill("solid", fgColor="2E7D32")
alt_fill    = PatternFill("solid", fgColor="E8F5E9")
header_font = Font(bold=True, color="FFFFFF", size=10)

ws.row_dimensions[1].height = 32
for col, h in enumerate(headers, 1):
    c = ws.cell(row=1, column=col, value=h)
    c.font = header_font
    c.fill = header_fill
    c.alignment = center
    c.border = border

# 列番号メモ: F=購入年月(6) G=経過年数(7)
# サンプルデータ（草刈り機×3、ブロワー×2、チェーンソー×2）
# 購入年月は date 型で格納し yyyy/mm 表示
def d(y, m, day=1):
    return datetime.date(y, m, day)

sample = [
    ["K-001","草刈り機","ゼノア","BCZ275ST","ZN-12345001",d(2021,4),None,"65,000","常時","稼働中","第1倉庫","山田","良好","混合 25:1",d(2025,12,1),"チップソー×2","2023/03",""],
    ["K-002","草刈り機","共立","SRE2655ST","KY-23456001",d(2020,6),None,"62,000","常時","稼働中","第1倉庫","田中","良好","混合 25:1",d(2025,11,15),"チップソー×1","2022/06",""],
    ["K-003","草刈り機","マキタ","EM3110L","MK-34567001",d(2022,9),None,"55,000","常時","稼働中","第2倉庫","佐藤","要注意","混合 50:1",d(2025,8,10),"チップソー×2","2024/09","刃の振動あり要確認"],
    ["B-001","ブロワー","ゼノア","EBZ8100","ZN-45678001",d(2021,5),None,"68,000","常時","稼働中","第1倉庫","山田","良好","混合 50:1",d(2025,12,1),"ノズル×2","2023/05",""],
    ["B-002","ブロワー","共立","HB265","KY-56789001",d(2023,3),None,"52,000","常時","稼働中","第2倉庫","田中","良好","混合 50:1",d(2025,11,1),"ノズル×1","2025/03",""],
    ["C-001","チェーンソー","ハスクバーナ","550XP","HV-67890001",d(2020,8),None,"98,000","随時","保管中","第1倉庫","佐藤","良好","混合 50:1",d(2025,9,1),"ソーチェーン×2、替刃×1","2022/08",""],
    ["C-002","チェーンソー","スチール","MS261","ST-78901001",d(2019,4),None,"85,000","随時","修理中","修理業者","山田","要修理","混合 50:1",d(2025,11,20),"ソーチェーン×1","2021/04","キャブレター調整中"],
]

# 列ごとの date 表示書式
DATE_FMT = "yyyy/mm/dd"
MONTH_FMT = "yyyy/mm"

def fill_row(row_idx, row_data, is_alt):
    fill = alt_fill if is_alt else PatternFill("solid", fgColor="FFFFFF")
    for col_idx, val in enumerate(row_data, 1):
        c = ws.cell(row=row_idx, column=col_idx)
        c.font = body_font
        c.fill = fill
        c.border = border
        c.alignment = center if col_idx in (1,2,7,9,10,12,13) else left
        if col_idx == 7:  # 経過年数: 自動計算（購入年月から）
            c.value = f'=IF(F{row_idx}="","",DATEDIF(F{row_idx},TODAY(),"Y")&"年")'
        elif col_idx == 6 and val is not None:  # 購入年月
            c.value = val
            c.number_format = MONTH_FMT
        elif col_idx == 15 and isinstance(val, datetime.date):  # 最終整備・修理日
            c.value = val
            c.number_format = DATE_FMT
        else:
            c.value = val

for i, row_data in enumerate(sample):
    fill_row(i + 2, row_data, (i + 2) % 2 == 0)

# 空行（合計32行ぶん＝約30台＋余白）
for row_idx in range(len(sample) + 2, 34):
    empty = [""] * len(headers)
    empty[6] = None  # 経過年数は数式が入る
    fill_row(row_idx, empty, row_idx % 2 == 0)

# 列幅
col_widths = [10,12,12,16,15,10,9,12,9,10,10,10,12,12,15,20,11,22]
for i, w in enumerate(col_widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# ドロップダウン（入力規則）
dvs = [
    ('"草刈り機,ブロワー,チェーンソー"', "B2:B33"),
    ('"常時,随時"',                      "I2:I33"),
    ('"稼働中,保管中,貸出中,修理中"',     "J2:J33"),
    ('"良好,要注意,要修理"',             "M2:M33"),
]
for formula, sqref in dvs:
    dv = DataValidation(type="list", formula1=formula, showDropDown=False)
    dv.sqref = sqref
    ws.add_data_validation(dv)

# 条件付き書式（コンディション=M列, 使用状況=J列）
red_fill    = PatternFill("solid", fgColor="FFC7CE")
red_font    = Font(color="9C0006")
yellow_fill = PatternFill("solid", fgColor="FFEB9C")
yellow_font = Font(color="9C6500")
orange_fill = PatternFill("solid", fgColor="FFD8B0")
orange_font = Font(color="974706")

ws.conditional_formatting.add("M2:M33",
    CellIsRule(operator="equal", formula=['"要修理"'], fill=red_fill, font=red_font))
ws.conditional_formatting.add("M2:M33",
    CellIsRule(operator="equal", formula=['"要注意"'], fill=yellow_fill, font=yellow_font))
ws.conditional_formatting.add("J2:J33",
    CellIsRule(operator="equal", formula=['"修理中"'], fill=orange_fill, font=orange_font))

ws.freeze_panes = "C2"  # 管理番号・機械種別を固定

# ── シート2: 修理履歴 ──────────────────────────────────────────
ws2 = wb.create_sheet("修理履歴")
headers2 = ["修理受付日", "管理番号", "機械種別", "機種名", "不具合内容",
            "修理業者", "修理完了日", "修理費用(円)", "担当者", "備考"]
header_fill2 = PatternFill("solid", fgColor="1565C0")
alt_fill2    = PatternFill("solid", fgColor="E3F2FD")

ws2.row_dimensions[1].height = 30
for col, h in enumerate(headers2, 1):
    c = ws2.cell(row=1, column=col, value=h)
    c.font = Font(bold=True, color="FFFFFF", size=10)
    c.fill = header_fill2
    c.alignment = center
    c.border = border

repair_sample = [
    ["2025/08/10","K-003","草刈り機","マキタ EM3110L","刃の振動・異音","山田機械","2025/08/15","8,500","佐藤","ギヤケース調整"],
    ["2025/11/20","C-002","チェーンソー","スチール MS261","エンジン不調","山田機械","修理中","−","山田","キャブレター調整中"],
]
for r, row_data in enumerate(repair_sample, 2):
    fill = alt_fill2 if r % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
    for col_idx, val in enumerate(row_data, 1):
        c = ws2.cell(row=r, column=col_idx, value=val)
        c.font = body_font
        c.fill = fill
        c.border = border
        c.alignment = left
for r in range(len(repair_sample) + 2, 22):
    fill = alt_fill2 if r % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
    for col_idx in range(1, len(headers2) + 1):
        c = ws2.cell(row=r, column=col_idx, value="")
        c.fill = fill
        c.border = border

col_widths2 = [13,10,12,18,25,14,13,13,10,25]
for i, w in enumerate(col_widths2, 1):
    ws2.column_dimensions[get_column_letter(i)].width = w
ws2.freeze_panes = "A2"

wb.save("/home/user/hello-/機械在庫管理表.xlsx")
print("Done")
