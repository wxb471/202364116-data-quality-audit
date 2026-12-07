#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
订单数据清洗脚本（题目A：企业数据资产目录与质量巡检助手）

作用：读取"原始数据/orders.csv"与"原始数据/channel_map.csv"，生成
      "清洗后数据/orders_标准化.csv"。只读原始文件，不覆盖原文件。

口径说明（与 02_分析/计算脚本/quality_audit.py 完全一致）：
  1. 渠道：先去首尾空格，再按 channel_map.csv 映射为4种标准值；
     同时保留 channel_原始值 列，便于追溯口径变化前后的差异。
  2. 日期：用 parse_flex 兼容多种写法，解析为 YYYY-MM-DD 写入
     order_date_标准 列；无法解析的留空，原始 order_date 不改动。
  3. 金额：预期金额 = 单价 × 数量 × (1 - 折扣率)，保留2位小数，
     容差 0.01 元（是否含税/运费属业务口径，标"待确认"）。
  4. 所有字段均以字符串读入，避免 pandas 自动改类型导致的前导零丢失。

运行方式（在本仓库任意位置执行均可，路径基于本文件所在目录解析）：
    python 01_数据/清洗脚本/clean_orders.py

依赖：pandas
"""

from datetime import datetime
from pathlib import Path

import pandas as pd


# ---- 路径解析：全部相对本文件，绝不硬编码绝对/个人路径 ----
HERE = Path(__file__).resolve().parent          # .../01_数据/清洗脚本
DATA = HERE.parent                              # .../01_数据
ROOT = DATA.parent                              # 仓库根目录
SRC_ORDERS = DATA / "原始数据" / "orders.csv"
SRC_MAP = DATA / "原始数据" / "channel_map.csv"
OUT = DATA / "清洗后数据" / "orders_标准化.csv"


def parse_flex(value: str):
    """把多种写法的日期文本解析为 date；失败返回 None。"""
    s = (value or "").strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def read_csv(path: Path) -> pd.DataFrame:
    """以字符串方式读 CSV，保留空字符串和前导零。"""
    return pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")


def save_csv(df: pd.DataFrame, path: Path) -> None:
    """写出 CSV：UTF-8 with BOM，便于 Excel 直接打开不乱码。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(path, index=False, encoding="utf-8-sig")


def main() -> None:
    orders = read_csv(SRC_ORDERS)
    cmap = read_csv(SRC_MAP)
    map_dict = dict(zip(cmap["旧值"].str.strip(), cmap["新值"].str.strip()))

    clean = orders.copy()
    # 第1步：渠道标准化，原值另存一列
    clean["channel_原始值"] = orders["channel"]
    clean["channel"] = orders["channel"].str.strip().map(lambda x: map_dict.get(x, x))

    # 第2步：日期标准化（兼容多写法），解析失败留空
    clean["order_date_标准"] = clean["order_date"].map(
        lambda s: d.isoformat() if (d := parse_flex(s)) else ""
    )

    # 第3步：预期金额勾稽，空值或非法值留空
    qty = pd.to_numeric(orders["quantity"], errors="coerce")
    price = pd.to_numeric(orders["unit_price"], errors="coerce")
    disc = pd.to_numeric(orders["discount_rate"], errors="coerce")
    expected = (qty * price * (1 - disc)).round(2)
    clean["预期金额"] = expected.map(lambda x: f"{x:.2f}" if pd.notna(x) else "")

    save_csv(clean, OUT)

    # 控制台小结：便于人工确认产出与口径
    print(f"清洗完成：{len(clean)} 行 × {clean.shape[1]} 列")
    print(f"渠道映射后取值：{sorted(clean['channel'].unique())}")
    print(f"日期解析成功：{clean['order_date_标准'].ne('').sum()} 行")
    print(f"输出：{OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
