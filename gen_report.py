#!/usr/bin/env python3
"""仮の広告レポートを生成して Excel ファイルとして出力するスクリプト。"""

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUTPUT = "広告レポート_2026年5月.xlsx"

# --- ダミーデータ（広告キャンペーン別の実績） -----------------------------
# 列: キャンペーン, 表示回数(Imp), クリック(Click), 費用(円), コンバージョン(CV)
data = [
    ("Google検索 - ブランド",      120000,  8400,  420000,  310),
    ("Google検索 - 一般",          340000, 11900,  890000,  280),
    ("Googleディスプレイ",        1250000,  6250,  375000,   95),
    ("YouTube動画",               980000,  4900,  540000,   60),
    ("Meta広告 (FB/IG)",          760000, 15200,  680000,  410),
    ("X (Twitter) 広告",          430000,  6450,  290000,  120),
    ("LINE広告",                  520000,  9360,  410000,  175),
]

# --- スタイル定義 ----------------------------------------------------------
header_fill = PatternFill("solid", fgColor="1F4E78")
header_font = Font(bold=True, color="FFFFFF", size=11)
title_font = Font(bold=True, size=16, color="1F4E78")
total_font = Font(bold=True)
total_fill = PatternFill("solid", fgColor="DDEBF7")
center = Alignment(horizontal="center", vertical="center")
right = Alignment(horizontal="right")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()
ws = wb.active
ws.title = "広告レポート"

# --- タイトル --------------------------------------------------------------
ws.merge_cells("A1:G1")
ws["A1"] = "広告パフォーマンスレポート（2026年5月）"
ws["A1"].font = title_font
ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[1].height = 28

# --- ヘッダー --------------------------------------------------------------
headers = ["キャンペーン", "表示回数", "クリック", "CTR", "費用(円)", "CV", "CPA(円)"]
header_row = 3
for col, name in enumerate(headers, start=1):
    c = ws.cell(row=header_row, column=col, value=name)
    c.fill = header_fill
    c.font = header_font
    c.alignment = center
    c.border = border

# --- データ行 --------------------------------------------------------------
r = header_row + 1
sum_imp = sum_click = sum_cost = sum_cv = 0
for name, imp, click, cost, cv in data:
    ctr = click / imp if imp else 0
    cpa = cost / cv if cv else 0
    ws.cell(row=r, column=1, value=name).border = border
    ws.cell(row=r, column=2, value=imp)
    ws.cell(row=r, column=3, value=click)
    ws.cell(row=r, column=4, value=ctr)
    ws.cell(row=r, column=5, value=cost)
    ws.cell(row=r, column=6, value=cv)
    ws.cell(row=r, column=7, value=cpa)
    for col in range(2, 8):
        cell = ws.cell(row=r, column=col)
        cell.border = border
        cell.alignment = right
    ws.cell(row=r, column=2).number_format = "#,##0"
    ws.cell(row=r, column=3).number_format = "#,##0"
    ws.cell(row=r, column=4).number_format = "0.00%"
    ws.cell(row=r, column=5).number_format = "#,##0"
    ws.cell(row=r, column=6).number_format = "#,##0"
    ws.cell(row=r, column=7).number_format = "#,##0"
    sum_imp += imp
    sum_click += click
    sum_cost += cost
    sum_cv += cv
    r += 1

# --- 合計行 ----------------------------------------------------------------
ws.cell(row=r, column=1, value="合計 / 平均")
ws.cell(row=r, column=2, value=sum_imp)
ws.cell(row=r, column=3, value=sum_click)
ws.cell(row=r, column=4, value=(sum_click / sum_imp if sum_imp else 0))
ws.cell(row=r, column=5, value=sum_cost)
ws.cell(row=r, column=6, value=sum_cv)
ws.cell(row=r, column=7, value=(sum_cost / sum_cv if sum_cv else 0))
for col in range(1, 8):
    cell = ws.cell(row=r, column=col)
    cell.font = total_font
    cell.fill = total_fill
    cell.border = border
ws.cell(row=r, column=4).number_format = "0.00%"
for col in (2, 3, 5, 6, 7):
    ws.cell(row=r, column=col).number_format = "#,##0"

# --- 列幅 ------------------------------------------------------------------
widths = [22, 12, 10, 9, 12, 8, 11]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

# --- グラフ（キャンペーン別 費用） ----------------------------------------
chart = BarChart()
chart.title = "キャンペーン別 費用"
chart.type = "col"
chart.y_axis.title = "費用(円)"
chart.x_axis.title = "キャンペーン"
chart.height = 8
chart.width = 18
cats = Reference(ws, min_col=1, min_row=header_row + 1, max_row=r - 1)
vals = Reference(ws, min_col=5, min_row=header_row, max_row=r - 1)
chart.add_data(vals, titles_from_data=True)
chart.set_categories(cats)
chart.legend = None
ws.add_chart(chart, f"A{r + 2}")

wb.save(OUTPUT)
print(f"生成しました: {OUTPUT}")
