"""仮の広告レポートを生成して Excel ファイルとして出力するスクリプト。"""

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# キャンペーン別のサンプルデータ（表示回数, クリック, 費用[円], CV）
campaigns = [
    ("ブランド検索",        120_000,  4_800,  240_000,  192),
    ("ディスプレイ_リタゲ", 850_000,  6_200,  310_000,  124),
    ("動画_YouTube",      1_400_000, 9_100,  455_000,   91),
    ("ショッピング広告",    320_000,  7_500,  375_000,  225),
    ("SNS_Instagram",     680_000,  5_400,  270_000,  135),
]

wb = Workbook()
ws = wb.active
ws.title = "広告レポート"

# タイトル
ws["A1"] = "広告レポート 2026年5月"
ws["A1"].font = Font(size=14, bold=True)
ws.merge_cells("A1:G1")

headers = ["キャンペーン", "表示回数", "クリック", "CTR", "費用(円)", "CV", "CPA(円)"]
header_row = 3
header_fill = PatternFill("solid", fgColor="4472C4")
header_font = Font(color="FFFFFF", bold=True)
center = Alignment(horizontal="center", vertical="center")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

for col, h in enumerate(headers, start=1):
    c = ws.cell(row=header_row, column=col, value=h)
    c.fill = header_fill
    c.font = header_font
    c.alignment = center
    c.border = border

row = header_row + 1
for name, imp, clk, cost, cv in campaigns:
    ctr = clk / imp
    cpa = cost / cv if cv else 0
    values = [name, imp, clk, ctr, cost, cv, cpa]
    for col, v in enumerate(values, start=1):
        c = ws.cell(row=row, column=col, value=v)
        c.border = border
    ws.cell(row=row, column=2).number_format = "#,##0"
    ws.cell(row=row, column=3).number_format = "#,##0"
    ws.cell(row=row, column=4).number_format = "0.00%"
    ws.cell(row=row, column=5).number_format = "#,##0"
    ws.cell(row=row, column=6).number_format = "#,##0"
    ws.cell(row=row, column=7).number_format = "#,##0"
    row += 1

# 合計行
total_row = row
tot_imp = sum(c[1] for c in campaigns)
tot_clk = sum(c[2] for c in campaigns)
tot_cost = sum(c[3] for c in campaigns)
tot_cv = sum(c[4] for c in campaigns)
totals = [
    "合計", tot_imp, tot_clk, tot_clk / tot_imp,
    tot_cost, tot_cv, tot_cost / tot_cv,
]
total_fill = PatternFill("solid", fgColor="D9E1F2")
for col, v in enumerate(totals, start=1):
    c = ws.cell(row=total_row, column=col, value=v)
    c.fill = total_fill
    c.font = Font(bold=True)
    c.border = border
ws.cell(row=total_row, column=2).number_format = "#,##0"
ws.cell(row=total_row, column=3).number_format = "#,##0"
ws.cell(row=total_row, column=4).number_format = "0.00%"
ws.cell(row=total_row, column=5).number_format = "#,##0"
ws.cell(row=total_row, column=6).number_format = "#,##0"
ws.cell(row=total_row, column=7).number_format = "#,##0"

# 列幅
widths = [18, 12, 10, 8, 12, 8, 10]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

# 費用の棒グラフ
chart = BarChart()
chart.title = "キャンペーン別 費用"
chart.y_axis.title = "費用(円)"
chart.x_axis.title = "キャンペーン"
data = Reference(ws, min_col=5, min_row=header_row, max_row=total_row - 1)
cats = Reference(ws, min_col=1, min_row=header_row + 1, max_row=total_row - 1)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.height = 8
chart.width = 16
ws.add_chart(chart, "I3")

out = "広告レポート_2026年5月.xlsx"
wb.save(out)
print("saved:", out)
