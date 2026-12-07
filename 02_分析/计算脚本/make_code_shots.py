# -*- coding: utf-8 -*-
"""从真实可运行脚本截取核心片段，渲染为带学号/姓名个性化的代码截图（模板要求）。
作者：王汐冰 202364116。运行：python 02_分析/计算脚本/make_code_shots.py
输出：02_分析/图表/代码截图_*.png（报告"数据观察"章节引用）。
"""
from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "02_分析" / "图表"
OUT.mkdir(parents=True, exist_ok=True)
plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei"]
plt.rcParams["axes.unicode_minus"] = False
# 中文注释与代码混排，统一用支持中文的黑体，保证无方块乱码
CODE_FONT = "Microsoft YaHei"

HEADER = "# 王汐冰 202364116｜《人工智能工具应用实践》期末大作业｜题目A"


def make_shot(name: str, title: str, lines: list[str]) -> Path:
    """把代码片段渲染成深色代码窗口截图。"""
    fig = plt.figure(figsize=(13.5, 6.2), dpi=150, facecolor="#1E2430")
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1); ax.set_ylim(0, 1); ax.axis("off")
    # 顶部标题栏
    ax.add_patch(plt.Rectangle((0, 0.925), 1, 0.075, transform=ax.transAxes,
                               facecolor="#2D3748", edgecolor="none"))
    for i, c in enumerate(["#FF6B6B", "#FFD93D", "#6BCB77"]):
        ax.add_patch(plt.Circle((0.018 + i * 0.022, 0.962), 0.007,
                                transform=ax.transAxes, color=c))
    ax.text(0.10, 0.962, title, fontsize=11, color="#E2E8F0",
            transform=ax.transAxes, va="center")
    ax.text(0.98, 0.962, "202364116 · 王汐冰", fontsize=9, color="#94A3B8",
            transform=ax.transAxes, va="center", ha="right")
    # 代码正文
    y0, dy = 0.885, 0.052
    for j, line in enumerate(lines):
        color = "#7EC8E3" if line.strip().startswith("#") else "#E6EDF3"
        ax.text(0.022, y0 - j * dy, f"{j+1:>2}  {line}", fontsize=10.5,
                color=color, transform=ax.transAxes, va="top", family=CODE_FONT)
    out = OUT / name
    fig.savefig(out, dpi=150, facecolor="#1E2430")
    plt.close(fig)
    print("生成", out.name)
    return out


# 截图1：读取三张业务表 + 种子抽样（对应"准备环境/读入业务表"）
make_shot("代码截图_读取与抽样.png", "读取三张业务表 · 固定种子抽40行（quality_audit.py 节选）", [
    HEADER,
    "import pandas as pd",
    "from pathlib import Path",
    "RAW = Path('01_数据/原始数据')",
    "",
    "# 三个CSV均按字符串读入，空单元格保留为空字符串，避免Excel自动改类型",
    "orders = pd.read_csv(RAW/'orders.csv', dtype=str, keep_default_na=False)",
    "customers = pd.read_csv(RAW/'customers.csv', dtype=str, keep_default_na=False)",
    "products = pd.read_csv(RAW/'products.csv', dtype=str, keep_default_na=False)",
    "",
    "# 题目指定命令：抽取40行人工基准样本，教师可用同一种子复核",
    "sample = orders.sample(n=40, random_state=20261015)",
    "print(len(orders), len(customers), len(products), len(sample))",
    "# 输出：25997 2500 400 40",
])

# 截图2：质量规则与质量分建模（对应"规则设计/质量分"）
make_shot("代码截图_规则与质量分.png", "14条质量规则与质量分模型（quality_audit.py 节选）", [
    HEADER,
    "SEV_W = {'高': 1.0, '中': 0.6, '低': 0.3}",
    "WEIGHTS = {'完整性':20,'唯一性':15,'有效性':20,",
    "           '一致性':20,'参照完整性':15,'及时性':10}",
    "",
    "# 金额勾稽：预期=单价×数量×(1-折扣率)，容差0.01元",
    "expect = (qty * price * (1 - discount)).round(2)",
    "amount_diff = (pay - expect).abs() > 0.01",
    "",
    "# 维度得分 = 100 - 100×(规则命中率×严重度权重 的算术平均)",
    "def dim_score(rule_ids, mask_map):",
    "    weighted = sum(mask_map[r].sum()*SEV_W[SEV[r]] for r in rule_ids)",
    "    return 100 - 100*weighted/(len(orders)*len(rule_ids))",
    "total = sum(dim_score(ids)*w for ids,w in zip(DIMS, WEIGHTS.values()))/100",
])

# 截图3：清洗映射（对应"数据清洗"章节）
make_shot("代码截图_清洗映射.png", "渠道映射与日期统一（clean_orders.py 节选）", [
    HEADER,
    "def parse_flex(s):",
    "    s = s.strip()",
    "    for fmt in ('%Y-%m-%d','%Y/%m/%d','%Y.%m.%d','%Y年%m月%d日'):",
    "        try: return datetime.strptime(s, fmt).date()",
    "        except ValueError: continue",
    "    return None",
    "",
    "# 渠道：先去首尾空格，再按 channel_map.csv 映射为4种标准值",
    "orders['channel_标准'] = orders.channel.str.strip().map(channel_map)",
    "orders['order_date_标准'] = orders.order_date.map(parse_flex)",
    "# 保留原始值列，便于追溯口径变化前后差异（不覆盖原文件）",
])
print("全部代码截图完成")
