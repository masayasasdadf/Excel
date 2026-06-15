import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "広告レポート"

# スタイル
title_font = Font(size=16, bold=True, color="FFFFFF")
title_fill = PatternFill("solid", fgColor="2F5597")
header_font = Font(bold=True, color="FFFFFF")
header_fill = PatternFill("solid", fgColor="4472C4")
center = Alignment(horizontal="center", vertical="center")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

# タイトル
ws.merge_cells("A1:G1")
ws["A1"] = "広告パフォーマンスレポート　2026年5月"
ws["A1"].font = title_font
ws["A1"].fill = title_fill
ws["A1"].alignment = center
ws.row_dimensions[1].height = 28

# ヘッダー
headers = ["媒体", "インプレッション", "クリック", "CTR", "コスト(円)", "コンバージョン", "CPA(円)"]
for c, h in enumerate(headers, 1):
    cell = ws.cell(row=3, column=c, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = center
    cell.border = border

# ダミーデータ
data = [
    ["Google検索",   320500, 12820, 850000, 642],
    ["Yahoo検索",    185300,  6480, 410000, 298],
    ["Instagram",    540200, 10804, 520000, 415],
    ["Facebook",     298100,  5365, 280000, 187],
    ["X(Twitter)",   210400,  3998, 160000,  92],
    ["YouTube",      612000,  8568, 350000, 240],
]

r = 4
for media, imp, clk, cost, cv in data:
    ctr = clk / imp
    cpa = cost / cv if cv else 0
    row = [media, imp, clk, ctr, cost, cv, cpa]
    for c, v in enumerate(row, 1):
        cell = ws.cell(row=r, column=c, value=v)
        cell.border = border
        cell.alignment = center if c == 1 else Alignment(horizontal="right")
    ws.cell(row=r, column=2).number_format = "#,##0"
    ws.cell(row=r, column=3).number_format = "#,##0"
    ws.cell(row=r, column=4).number_format = "0.00%"
    ws.cell(row=r, column=5).number_format = "¥#,##0"
    ws.cell(row=r, column=6).number_format = "#,##0"
    ws.cell(row=r, column=7).number_format = "¥#,##0"
    r += 1

# 合計行
total_row = r
ws.cell(row=total_row, column=1, value="合計").font = Font(bold=True)
sum_imp = sum(d[1] for d in data)
sum_clk = sum(d[2] for d in data)
sum_cost = sum(d[3] for d in data)
sum_cv = sum(d[4] for d in data)
totals = [sum_imp, sum_clk, sum_clk/sum_imp, sum_cost, sum_cv, sum_cost/sum_cv]
fmts = ["#,##0", "#,##0", "0.00%", "¥#,##0", "#,##0", "¥#,##0"]
for i, (v, f) in enumerate(zip(totals, fmts), 2):
    cell = ws.cell(row=total_row, column=i, value=v)
    cell.font = Font(bold=True)
    cell.number_format = f
    cell.fill = PatternFill("solid", fgColor="D9E1F2")
    cell.border = border
    cell.alignment = Alignment(horizontal="right")
ws.cell(row=total_row, column=1).fill = PatternFill("solid", fgColor="D9E1F2")
ws.cell(row=total_row, column=1).border = border
ws.cell(row=total_row, column=1).alignment = center

# 列幅
widths = [14, 16, 12, 9, 13, 14, 11]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# グラフ（媒体別コスト）
chart = BarChart()
chart.title = "媒体別コスト"
chart.type = "col"
chart.y_axis.title = "コスト(円)"
chart.x_axis.title = "媒体"
chart.height = 8
chart.width = 16
data_ref = Reference(ws, min_col=5, min_row=3, max_row=total_row-1)
cats_ref = Reference(ws, min_col=1, min_row=4, max_row=total_row-1)
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats_ref)
ws.add_chart(chart, "I3")

fname = "広告レポート_2026年5月.xlsx"
wb.save(fname)
print("saved:", fname)
