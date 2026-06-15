import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

# ── シート1: 在庫一覧 ──────────────────────────────────────────
ws = wb.active
ws.title = "在庫一覧"

headers = [
    "管理番号", "機械種別", "メーカー", "型番・機種名", "シリアル番号",
    "購入年月", "購入価格(円)", "使用状況", "保管場所", "担当者",
    "コンディション", "燃料種別", "最終点検日", "最終修理日",
    "付属品", "保証期限", "備考"
]

# ヘッダー色定義
header_fill = PatternFill("solid", fgColor="2E7D32")   # 深緑
alt_fill    = PatternFill("solid", fgColor="E8F5E9")   # 薄緑

thin = Side(style="thin", color="AAAAAA")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

header_font = Font(bold=True, color="FFFFFF", size=10)
body_font   = Font(size=10)
center      = Alignment(horizontal="center", vertical="center", wrap_text=True)
left        = Alignment(horizontal="left",   vertical="center", wrap_text=True)

# ヘッダー行
ws.row_dimensions[1].height = 30
for col, h in enumerate(headers, 1):
    c = ws.cell(row=1, column=col, value=h)
    c.font = header_fill and header_font
    c.fill = header_fill
    c.alignment = center
    c.border = border

# サンプルデータ（草刈り機×3、ブロワー×2、チェーンソー×2）
sample = [
    ["K-001","草刈り機","ゼノア","BCZ275ST","ZN-12345001","2021/04","65,000","稼働中","第1倉庫","山田","良好","混合燃料（25:1）","2025/12/01","","チップソー×2","2023/03",""],
    ["K-002","草刈り機","共立","SRE2655ST","KY-23456001","2020/06","62,000","稼働中","第1倉庫","田中","良好","混合燃料（25:1）","2025/11/15","","チップソー×1","2022/06",""],
    ["K-003","草刈り機","マキタ","EM3110L","MK-34567001","2022/09","55,000","稼働中","第2倉庫","佐藤","要注意","混合燃料（50:1）","2025/10/20","2025/08/10","チップソー×2","2024/09","刃の振動あり要確認"],
    ["B-001","ブロワー","ゼノア","EBZ8100","ZN-45678001","2021/05","68,000","稼働中","第1倉庫","山田","良好","混合燃料（50:1）","2025/12/01","","ノズル×2","2023/05",""],
    ["B-002","ブロワー","共立","HB265","KY-56789001","2023/03","52,000","稼働中","第2倉庫","田中","良好","混合燃料（50:1）","2025/11/01","","ノズル×1","2025/03",""],
    ["C-001","チェーンソー","ハスクバーナ","550XP","HV-67890001","2020/08","98,000","保管中","第1倉庫","佐藤","良好","混合燃料（50:1）","2025/09/01","","チェーン×2、替刃×1","2022/08",""],
    ["C-002","チェーンソー","スチール","MS261","ST-78901001","2019/04","85,000","修理中","修理業者","山田","要修理","混合燃料（50:1）","2024/06/01","2025/11/20","チェーン×1","2021/04","キャブレター調整中"],
]

for row_idx, row_data in enumerate(sample, 2):
    fill = alt_fill if row_idx % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
    for col_idx, val in enumerate(row_data, 1):
        c = ws.cell(row=row_idx, column=col_idx, value=val)
        c.font = body_font
        c.fill = fill
        c.border = border
        c.alignment = center if col_idx in (1,2,8,10,11,12) else left

# 空行（30台分の入力欄）
for row_idx in range(len(sample)+2, 33):
    fill = alt_fill if row_idx % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
    for col_idx in range(1, len(headers)+1):
        c = ws.cell(row=row_idx, column=col_idx, value="")
        c.fill = fill
        c.border = border
        c.alignment = center

# 列幅
col_widths = [10,12,12,16,16,10,13,10,10,10,12,18,13,13,20,11,20]
for i, w in enumerate(col_widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# ドロップダウンリスト（データ入力規則）
from openpyxl.worksheet.datavalidation import DataValidation

dv_type = DataValidation(type="list",
    formula1='"草刈り機,ブロワー,チェーンソー"', showDropDown=False)
dv_type.sqref = f"B2:B32"
ws.add_data_validation(dv_type)

dv_status = DataValidation(type="list",
    formula1='"稼働中,保管中,貸出中,修理中"', showDropDown=False)
dv_status.sqref = "H2:H32"
ws.add_data_validation(dv_status)

dv_cond = DataValidation(type="list",
    formula1='"良好,要注意,要修理"', showDropDown=False)
dv_cond.sqref = "K2:K32"
ws.add_data_validation(dv_cond)

# 先頭行固定
ws.freeze_panes = "A2"

# ── シート2: 修理履歴 ──────────────────────────────────────────
ws2 = wb.create_sheet("修理履歴")

headers2 = ["修理受付日", "管理番号", "機械種別", "機種名", "不具合内容",
            "修理業者", "修理完了日", "修理費用(円)", "担当者", "備考"]

header_fill2 = PatternFill("solid", fgColor="1565C0")  # 青
alt_fill2    = PatternFill("solid", fgColor="E3F2FD")

ws2.row_dimensions[1].height = 30
for col, h in enumerate(headers2, 1):
    c = ws2.cell(row=1, column=col, value=h)
    c.font = Font(bold=True, color="FFFFFF", size=10)
    c.fill = header_fill2
    c.alignment = center
    c.border = border

# サンプル修理履歴
repair_sample = [
    ["2025/08/10","K-003","草刈り機","マキタ EM3110L","刃の振動・異音","山田機械","2025/08/15","8,500","佐藤","ギヤケース調整"],
    ["2025/11/20","C-002","チェーンソー","スチール MS261","エンジン不調","山田機械","修理中","−","山田","キャブレター交換予定"],
]
for row_idx, row_data in enumerate(repair_sample, 2):
    fill = alt_fill2 if row_idx % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
    for col_idx, val in enumerate(row_data, 1):
        c = ws2.cell(row=row_idx, column=col_idx, value=val)
        c.font = body_font
        c.fill = fill
        c.border = border
        c.alignment = left

col_widths2 = [13,10,12,18,25,14,13,13,10,25]
for i, w in enumerate(col_widths2, 1):
    ws2.column_dimensions[get_column_letter(i)].width = w

ws2.freeze_panes = "A2"

wb.save("/home/user/hello-/機械在庫管理表.xlsx")
print("Done")
