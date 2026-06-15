import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "広告レポート"

# スタイル定義
title_font = Font(name="メイリオ", size=16, bold=True, color="FFFFFF")
title_fill = PatternFill("solid", fgColor="1F4E78")
header_font = Font(name="メイリオ", size=11, bold=True, color="FFFFFF")
header_fill = PatternFill("solid", fgColor="2E75B6")
total_fill = PatternFill("solid", fgColor="DDEBF7")
total_font = Font(bold=True)
center = Alignment(horizontal="center", vertical="center")
right = Alignment(horizontal="right", vertical="center")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

# タイトル
ws.merge_cells("A1:H1")
c = ws["A1"]
c.value = "月次広告パフォーマンスレポート（2026年5月）"
c.font = title_font
c.fill = title_fill
c.alignment = center
ws.row_dimensions[1].height = 30

ws.merge_cells("A2:H2")
ws["A2"] = "作成日: 2026-06-15 ／ 対象期間: 2026/05/01 - 2026/05/31"
ws["A2"].alignment = Alignment(horizontal="right")
ws["A2"].font = Font(size=9, color="808080")

# ヘッダー
headers = ["媒体", "インプレッション", "クリック数", "CTR", "コンバージョン", "広告費(円)", "CPA(円)", "ROAS"]
hrow = 4
for i, h in enumerate(headers, start=1):
    cell = ws.cell(row=hrow, column=i, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = center
    cell.border = border

# データ（仮）
data = [
    ("Google 検索広告", 1250000, 37500, 12000, 4500000, 18500000),
    ("Google ディスプレイ", 3200000, 28800, 5760, 2100000, 6300000),
    ("Yahoo! 検索広告", 680000, 17000, 5100, 1800000, 8100000),
    ("Meta (FB/IG)", 2450000, 49000, 9800, 3200000, 11200000),
    ("X (旧Twitter)", 1500000, 22500, 3375, 1500000, 4125000),
    ("LINE 広告", 1900000, 28500, 5700, 1700000, 5500000),
    ("TikTok 広告", 2800000, 50400, 7560, 2400000, 7100000),
]

start = hrow + 1
for r, (media, imp, clk, cv, cost, rev) in enumerate(data, start=start):
    ws.cell(row=r, column=1, value=media)
    ws.cell(row=r, column=2, value=imp)
    ws.cell(row=r, column=3, value=clk)
    ws.cell(row=r, column=4, value=f"=C{r}/B{r}")
    ws.cell(row=r, column=5, value=cv)
    ws.cell(row=r, column=6, value=cost)
    ws.cell(row=r, column=7, value=f"=F{r}/E{r}")
    ws.cell(row=r, column=8, value=f"=G{r}*0+ {rev}/F{r}")  # ROAS = 売上/広告費
    ws.cell(row=r, column=8, value=f"={rev}/F{r}")

last = start + len(data) - 1

# 合計行
trow = last + 1
ws.cell(row=trow, column=1, value="合計 / 平均")
ws.cell(row=trow, column=2, value=f"=SUM(B{start}:B{last})")
ws.cell(row=trow, column=3, value=f"=SUM(C{start}:C{last})")
ws.cell(row=trow, column=4, value=f"=C{trow}/B{trow}")
ws.cell(row=trow, column=5, value=f"=SUM(E{start}:E{last})")
ws.cell(row=trow, column=6, value=f"=SUM(F{start}:F{last})")
ws.cell(row=trow, column=7, value=f"=F{trow}/E{trow}")
ws.cell(row=trow, column=8, value=f"=SUMPRODUCT(H{start}:H{last},F{start}:F{last})/F{trow}")

# 書式設定
for r in range(start, trow + 1):
    for col in range(1, 9):
        cell = ws.cell(row=r, column=col)
        cell.border = border
        if col == 1:
            cell.alignment = Alignment(vertical="center")
        else:
            cell.alignment = right
        if col in (2, 3, 5):
            cell.number_format = "#,##0"
        elif col == 4:
            cell.number_format = "0.00%"
        elif col in (6, 7):
            cell.number_format = "¥#,##0"
        elif col == 8:
            cell.number_format = "0.00"
    if r == trow:
        for col in range(1, 9):
            ws.cell(row=r, column=col).fill = total_fill
            ws.cell(row=r, column=col).font = total_font

# 列幅
widths = [18, 16, 12, 9, 14, 14, 12, 9]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

# グラフ（広告費 vs コンバージョン）
chart = BarChart()
chart.title = "媒体別 広告費とコンバージョン"
chart.type = "col"
chart.style = 10
chart.height = 8
chart.width = 18
cats = Reference(ws, min_col=1, min_row=start, max_row=last)
cost_ref = Reference(ws, min_col=6, min_row=hrow, max_row=last)
cv_ref = Reference(ws, min_col=5, min_row=hrow, max_row=last)
chart.add_data(cost_ref, titles_from_data=True)
chart.add_data(cv_ref, titles_from_data=True)
chart.set_categories(cats)
ws.add_chart(chart, f"A{trow + 3}")

wb.save("/home/user/Excel/広告レポート_2026年5月.xlsx")
print("saved")
