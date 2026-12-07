# -*- coding: utf-8 -*-
"""生成40+3行人工台账的Excel公式稿与截图（作者：王汐冰 202364116）。"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[2]
LEDGER = ROOT / "06_过程" / "手算稿" / "人工问题台账.csv"
OUT = ROOT / "06_过程" / "手算稿"

led = pd.read_csv(LEDGER, encoding="utf-8-sig")
orders = pd.read_csv(ROOT / "01_数据" / "原始数据" / "orders.csv", dtype=str, keep_default_na=False)

wb = Workbook()
ws = wb.active
ws.title = "手算稿_43行"
headers = ["CSV行号", "订单号", "行号", "order_date", "customer_id", "cost_amount", "quantity",
           "unit_price", "discount_rate", "pay_amount", "预期金额(公式)", "勾稽差额(公式)",
           "空值", "重复", "孤儿外键", "格式不一致", "金额异常", "时间倒挂", "未来日期(附加)", "主要问题类型"]
ws.append(headers)
for _, row in led.iterrows():
    i = int(row["数据集行索引"])
    src = orders.loc[i]
    ws.append([
        int(row["CSV行号"]), row["订单号"], int(row["行号"]), row["order_date"],
        src["customer_id"], src["cost_amount"], float(src["quantity"]), float(src["unit_price"]),
        float(src["discount_rate"]), float(src["pay_amount"]),
        f"=ROUND(H{{r}}*G{{r}}*(1-I{{r}}),2)".format(r=ws.max_row + 1),
        f"=ROUND(ABS(J{{r}}-K{{r}}),2)".format(r=ws.max_row + 1),
        int(row["空值"]), int(row["重复"]), int(row["孤儿外键"]), int(row["格式不一致"]),
        int(row["金额异常"]), int(row["时间倒挂"]), int(row["未来日期(附加)"]), row["主要问题类型"],
    ])

head_fill = PatternFill("solid", fgColor="1F4E79")
thin = Side(style="thin", color="D9D9D9")
for c in ws[1]:
    c.fill = head_fill
    c.font = Font(color="FFFFFF", bold=True, size=10)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        c.font = Font(size=9)
    row[10].number_format = "0.00"
    row[11].number_format = "0.00"
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:T{ws.max_row}"
widths = [10, 16, 7, 13, 13, 13, 10, 11, 13, 12, 15, 15, 7, 7, 10, 12, 10, 10, 13, 24]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

note = wb.create_sheet("判定依据")
note_rows = [
    ["问题类型", "判定依据", "对应规则"],
    ["空值", "orders.customer_id 或 cost_amount 为空（strip后）", "R01/R02"],
    ["重复", "order_id+line_no 重复且全字段完全相同", "R04"],
    ["孤儿外键", "customer_id（非空）不在客户表，或 product_id 不在商品表", "R11/R12"],
    ["格式不一致", "order_date 不是严格 YYYY-MM-DD", "R06"],
    ["金额异常", "金额勾稽差额>0.01元，或折扣率越界，或数量/单价非正", "R07/R08/R10"],
    ["时间倒挂", "created_at 日期早于 order_date", "R13"],
    ["未来日期(附加)", "order_date 晚于基准日2026-12-01（修订版新增口径）", "R14"],
    ["说明", "40行为随机种子20261015抽取；3行为全表补充定位（重复/时间倒挂/未来日期各1行）", "—"],
]
for r in note_rows:
    note.append(r)
for c in note[1]:
    c.fill = head_fill; c.font = Font(color="FFFFFF", bold=True)
note.column_dimensions["A"].width = 18
note.column_dimensions["B"].width = 78
note.column_dimensions["C"].width = 14

xlsx = OUT / "手算稿_Excel公式版_43行.xlsx"
wb.save(xlsx)

# 截图示意：用同样的表头与前12行渲染为PNG（完整43行见xlsx）
plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei"]
plt.rcParams["axes.unicode_minus"] = False
sub = pd.DataFrame({
    "CSV行号": led["CSV行号"].head(12),
    "订单号": led["订单号"].head(12),
    "下单日期": led["order_date"].head(12),
    "客户编号": [orders.loc[int(i), "customer_id"] for i in led["数据集行索引"].head(12)],
    "成本金额": [orders.loc[int(i), "cost_amount"] for i in led["数据集行索引"].head(12)],
    "数量": [orders.loc[int(i), "quantity"] for i in led["数据集行索引"].head(12)],
    "单价": [orders.loc[int(i), "unit_price"] for i in led["数据集行索引"].head(12)],
    "折扣率": [orders.loc[int(i), "discount_rate"] for i in led["数据集行索引"].head(12)],
    "实付金额": [orders.loc[int(i), "pay_amount"] for i in led["数据集行索引"].head(12)],
    "主要问题": led["主要问题类型"].head(12),
})
fig, ax = plt.subplots(figsize=(16, 6.2), dpi=200)
ax.axis("off")
ax.set_title("手算稿 Excel 公式版（前12行示意，完整43行见同名 .xlsx）", fontsize=14, pad=10)
t = ax.table(cellText=sub.values, colLabels=sub.columns, cellLoc="center", loc="center")
t.auto_set_font_size(False); t.set_fontsize(8.5); t.scale(1, 1.5)
for (r, c), cell in t.get_celld().items():
    if r == 0:
        cell.set_facecolor("#1F4E79"); cell.set_text_props(color="white", weight="bold")
    elif r % 2 == 0:
        cell.set_facecolor("#F2F6FC")
ax.text(0.01, -0.02, "预期金额 Excel 公式：=ROUND(H行×G行×(1-I行),2)；勾稽差额：=ROUND(ABS(J行-K行),2)；容差0.01元。",
        transform=ax.transAxes, fontsize=9, color="#333333")
fig.savefig(OUT / "手算稿截图.png", bbox_inches="tight", facecolor="white")
plt.close(fig)
print("生成", xlsx.name, "与 手算稿截图.png")
