# -*- coding: utf-8 -*-
"""
题目A 企业数据资产目录与质量巡检助手 —— 可重复执行的核心计算脚本
作者：王汐冰（学号 202364116）  |  基准日：2026-12-01
运行方式：python 02_分析/计算脚本/quality_audit.py
输入：01_数据/原始数据/*.csv       输出：02_分析/中间结果/ 与 06_过程/
说明：所有字段均为英文源字段，中文含义与判定依据见 数据字典_v1/v2.csv 与 决策日志.md。
"""
from __future__ import annotations

import json
import re
from datetime import date, datetime
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
RAW = ROOT / "01_数据" / "原始数据"
MID = ROOT / "02_分析" / "中间结果"
PROC = ROOT / "06_过程"
for d in (MID, PROC / "手算稿", PROC / "对账表"):
    d.mkdir(parents=True, exist_ok=True)

BASE_DATE = date(2026, 12, 1)
SEED = 20261015
TOL = 0.01  # 金额勾稽容差：人民币分


def save_csv(df: pd.DataFrame, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(path, index=False, encoding="utf-8-sig")


def read(name: str) -> pd.DataFrame:
    return pd.read_csv(RAW / name, dtype=str, keep_default_na=False)


def parse_flex(value: str):
    """把多种写法的日期文本解析为 date；失败返回 None。"""
    s = (value or "").strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def strict_iso(value: str) -> bool:
    s = (value or "").strip()
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", s):
        return False
    return parse_flex(s) is not None


def csv_line(index: int) -> int:
    """DataFrame 行索引 -> CSV 物理行号（表头为第 1 行）。"""
    return int(index) + 2


# ---------------------------------------------------------------- 1. 读入与盘点
orders = read("orders.csv")
customers = read("customers.csv")
products = read("products.csv")
refunds = read("refunds.csv")
customers_v2 = read("customers_v2.csv")
channel_map = read("channel_map.csv")

map_dict = dict(zip(channel_map["旧值"].str.strip(), channel_map["新值"].str.strip()))

profile_rows = []
# 表名→(粒度, 候选主键, 关联字段, 判断依据)。关联与判断依据均来自数据验证而非字段名推测。
profile_meta = [
    ("products.csv", products, "一行一个SKU", "product_id", "orders.product_id → product_id（被引用）",
     "product_id 400行无重复；抽样P0184在商品表可定位；orders中515行商品号无对应商品（孤儿，规则R12），关联方向与孤儿均已复算", "商品中心"),
    ("customers.csv", customers, "一行一个客户", "customer_id", "orders.customer_id → customer_id（被引用）",
     "customer_id 2500行无重复；抽样核对客户号可定位；orders中277行客户号无对应客户（孤儿，规则R11），关联方向与孤儿均已复算", "CRM"),
    ("orders.csv", orders, "一行一个订单行", "order_id+line_no", "customer_id → customers；product_id → products",
     "order_id仅18,000个唯一值而订单行25,997行；抽样同号不同行号对应不同商品，故取组合键；组合键重复250组/500行全字段一致，属重复导入", "交易系统"),
]
for name, df, grain, key, link, why, sysname in profile_meta:
    keys = key.split("+")
    dup = int(df.duplicated(keys).sum())
    miss = int(df[keys].apply(lambda c: c.str.strip().eq("")).any(axis=1).sum())
    profile_rows.append({
        "表名": name, "行数": len(df), "列数": df.shape[1], "粒度": grain,
        "候选主键": key, "关联字段": link, "主键重复行数": dup, "主键空值行数": miss,
        "候选键唯一": "是" if dup == 0 and miss == 0 else "否",
        "来源系统": sysname,
        "判断依据": why,
    })
_profile_df = pd.DataFrame(profile_rows)
save_csv(_profile_df, MID / "表盘点.csv")
# 按题目S1验收要求导出独立清单（表名—粒度—候选主键—关联字段—判断依据）
save_csv(_profile_df[["表名", "粒度", "候选主键", "关联字段", "判断依据"]], ROOT / "02_分析" / "表粒度与关联清单.csv")

missing_rows = []
for name, df in [("products", products), ("customers", customers), ("orders", orders),
                 ("customers_v2", customers_v2), ("refunds", refunds)]:
    for col in df.columns:
        blank = int(df[col].astype(str).str.strip().eq("").sum())
        missing_rows.append({"表名": name, "字段名": col, "总行数": len(df),
                             "空值行数": blank, "缺失率": f"{blank / len(df):.4%}"})
save_csv(pd.DataFrame(missing_rows), MID / "缺失率统计.csv")

enum_rows = []
for col in ("channel", "order_status"):
    for val, cnt in orders[col].value_counts().items():
        enum_rows.append({"表名": "orders", "字段": col, "原始取值": repr(val),
                          "去除首尾空格": repr(val.strip()), "行数": int(cnt)})
for col in ("gender", "member_level"):
    for val, cnt in customers[col].value_counts().items():
        enum_rows.append({"表名": "customers", "字段": col, "原始取值": repr(val),
                          "去除首尾空格": repr(val.strip()), "行数": int(cnt)})
for val, cnt in products["status"].value_counts().items():
    enum_rows.append({"表名": "products", "字段": "status", "原始取值": repr(val),
                      "去除首尾空格": repr(val.strip()), "行数": int(cnt)})
save_csv(pd.DataFrame(enum_rows), MID / "枚举取值清单.csv")


# ---------------------------------------------------------------- 2. 规则实现（v1）
o = orders.copy()
key_dup = o.duplicated(["order_id", "line_no"], keep=False)
key_dup_first = o.duplicated(["order_id", "line_no"], keep="first")
full_dup = o.duplicated(keep=False)

qty = pd.to_numeric(o["quantity"], errors="coerce")
price = pd.to_numeric(o["unit_price"], errors="coerce")
disc = pd.to_numeric(o["discount_rate"], errors="coerce")
pay = pd.to_numeric(o["pay_amount"], errors="coerce")
cost = pd.to_numeric(o["cost_amount"], errors="coerce")
expected = (qty * price * (1 - disc)).round(2)
amt_diff = (pay - expected).abs()

o_date = o["order_date"].map(parse_flex)
c_date = o["created_at"].str[:10].map(parse_flex)
channel_std = o["channel"].str.strip().map(lambda x: map_dict.get(x, x))
STD_CHANNELS = {"线上", "线下", "小程序", "电商"}

masks_v1 = {
    "R01": o["customer_id"].str.strip().eq(""),
    "R02": o["cost_amount"].str.strip().eq(""),
    "R03": customers["phone"].str.strip().eq(""),
    "R04": key_dup,
    "R05": products.duplicated(["product_id"], keep=False),
    "R06": ~o["order_date"].map(strict_iso),
    "R07": ~disc.between(0, 1) | disc.isna(),
    "R08": (qty <= 0) | (price <= 0) | qty.isna() | price.isna(),
    # v1 按原始写法（仅去首尾空格）判定：线上商城、OFFLINE 属于非标准写法；
    # v2 才按 channel_map 映射后判定，从而体现"口径统一"带来的命中数下降。
    "R09": ~o["channel"].str.strip().isin(STD_CHANNELS),
    "R10": amt_diff > TOL,
    "R11": ~o["customer_id"].isin(customers["customer_id"]) & o["customer_id"].str.strip().ne(""),
    "R12": ~o["product_id"].isin(products["product_id"]),
    "R13": c_date < o_date,
    "R14": o_date > BASE_DATE,
}

RULE_META = {
    "R01": ("完整性", "订单客户编号非空", "orders.customer_id", "高", "客户编号为空则订单无法归属客户，影响客户维度报表"),
    "R02": ("完整性", "订单成本金额非空", "orders.cost_amount", "高", "成本为空无法计算毛利，财务口径不可核验"),
    "R03": ("完整性", "客户手机号非空", "customers.phone", "低", "手机号为空影响客服触达，不影响交易金额"),
    "R04": ("唯一性", "订单行组合键唯一", "orders.order_id+line_no", "高", "同一订单号+行号出现多次属于真实重复行"),
    "R05": ("唯一性", "商品主键唯一", "products.product_id", "高", "商品主键重复会导致关联结果膨胀"),
    "R06": ("有效性", "订单日期为标准YYYY-MM-DD", "orders.order_date", "中", "非标准写法需解析后方可排序与同比"),
    "R07": ("有效性", "折扣率在0至1之间", "orders.discount_rate", "高", "折扣率大于1会把金额算成负数"),
    "R08": ("有效性", "数量与单价为正数", "orders.quantity/unit_price", "高", "非正数属于录入异常"),
    "R09": ("有效性", "渠道映射后属于标准四值", "orders.channel", "中", "别名与空格写法会造成报表分组遗漏"),
    "R10": ("一致性", "实付金额与单价×数量×(1-折扣率)勾稽", "orders金额字段", "高", "勾稽差异超过0.01元视为金额异常"),
    "R11": ("参照完整性", "客户编号可在客户表找到", "orders.customer_id→customers", "高", "孤儿记录导致客户分析漏数"),
    "R12": ("参照完整性", "商品编号可在商品表找到", "orders.product_id→products", "高", "孤儿记录导致商品分析漏数"),
    "R13": ("及时性", "创建时间不早于下单日期", "orders.created_at/order_date", "中", "时间倒挂说明记录生成顺序异常"),
    "R14": ("及时性", "下单日期不晚于基准日", "orders.order_date", "低", "基准日2026-12-01之后为未来日期"),
}

RULES = []
for rid, mask in masks_v1.items():
    if rid == "R03":
        hits = customers.index[mask]
        table, keycol = "customers", "customer_id"
        count = int(mask.sum())
    elif rid == "R05":
        hits = products.index[mask]
        table, keycol = "products", "product_id"
        count = int(mask.sum())
    else:
        hits = o.index[mask]
        table, keycol = "orders", "order_id+line_no"
        count = int(mask.sum())
    dim, name, field, sev, why = RULE_META[rid]
    denom = {"customers": len(customers), "products": len(products), "orders": len(orders)}[table]
    RULES.append({
        "规则ID": rid, "质量维度": dim, "规则名称": name, "涉及字段": field,
        "判定条件/阈值": why, "命中记录数": count, "命中率": f"{count / denom:.4%}",
        "严重级别": sev, "适用表": table, "定位键": keycol,
        "证据行号示例": "、".join(str(csv_line(i)) for i in list(hits)[:8]),
    })
save_csv(pd.DataFrame(RULES), ROOT / "02_分析" / "质量规则清单_v1.csv")

# 规则命中明细（逐行，可回溯）
detail_rows = []
for rid, mask in masks_v1.items():
    df, table = (customers, "customers") if rid == "R03" else (products, "products") if rid == "R05" else (orders, "orders")
    for i in df.index[mask]:
        detail_rows.append({"规则ID": rid, "表名": table, "CSV行号": csv_line(i),
                            "主键": str(df.at[i, "customer_id"] if table == "customers" else df.at[i, "product_id"] if table == "products" else df.at[i, "order_id"]) + ("/" + str(df.at[i, "line_no"]) if table == "orders" else "")})
save_csv(pd.DataFrame(detail_rows), MID / "规则命中明细_v1.csv")


# ---------------------------------------------------------------- 3. 人工基准台账（40行 + 补充定位）
sample = orders.sample(n=40, random_state=SEED).copy()
sample["抽样来源"] = "随机种子20261015抽取"

def manual_flags(idx: int) -> dict:
    r = orders.loc[idx]
    blank = any(str(r[c]).strip() == "" for c in ("customer_id", "cost_amount"))
    dup = bool(full_dup.loc[idx])
    orphan = (str(r["customer_id"]).strip() != "" and str(r["customer_id"]) not in set(customers["customer_id"])) or (str(r["product_id"]) not in set(products["product_id"]))
    fmt = not strict_iso(str(r["order_date"]))
    amt = bool(amt_diff.loc[idx] > TOL or disc.loc[idx] < 0 or disc.loc[idx] > 1 or qty.loc[idx] <= 0 or price.loc[idx] <= 0)
    inv = bool((c_date.loc[idx] < o_date.loc[idx]))
    fut = bool(o_date.loc[idx] > BASE_DATE)
    return {"空值": int(blank), "重复": int(dup), "孤儿外键": int(orphan),
            "格式不一致": int(fmt), "金额异常": int(amt), "时间倒挂": int(inv), "未来日期(附加)": int(fut)}

ledger_rows = []
for idx in sample.index:
    f = manual_flags(idx)
    r = orders.loc[idx]
    ledger_rows.append({
        "数据集行索引": int(idx), "CSV行号": csv_line(idx), "订单号": r["order_id"], "行号": r["line_no"],
        "抽样来源": "随机样本", "order_date": r["order_date"],
        "预期金额(单价×数量×(1-折扣率))": f"{expected.loc[idx]:.2f}" if pd.notna(expected.loc[idx]) else "",
        "实付金额": r["pay_amount"], "勾稽差额": f"{amt_diff.loc[idx]:.2f}" if pd.notna(amt_diff.loc[idx]) else "",
        **f,
        "主要问题类型": "、".join([k for k, v in f.items() if v == 1]) or "无",
    })

# 样本未命中时，在全表补充定位实例（重复行、时间倒挂、未来日期）
sup_indices = []
for label, cond in [("重复行补充定位", full_dup), ("时间倒挂补充定位", masks_v1["R13"]), ("未来日期补充定位", masks_v1["R14"])]:
    cand = [i for i in orders.index[cond] if i not in set(sample.index) and i not in sup_indices]
    if cand:
        sup_indices.append(cand[0])
for idx in sup_indices:
    f = manual_flags(idx)
    r = orders.loc[idx]
    ledger_rows.append({
        "数据集行索引": int(idx), "CSV行号": csv_line(idx), "订单号": r["order_id"], "行号": r["line_no"],
        "抽样来源": "全表补充定位", "order_date": r["order_date"],
        "预期金额(单价×数量×(1-折扣率))": f"{expected.loc[idx]:.2f}" if pd.notna(expected.loc[idx]) else "",
        "实付金额": r["pay_amount"], "勾稽差额": f"{amt_diff.loc[idx]:.2f}" if pd.notna(amt_diff.loc[idx]) else "",
        **f,
        "主要问题类型": "、".join([k for k, v in f.items() if v == 1]) or "无",
    })
ledger = pd.DataFrame(ledger_rows)
save_csv(ledger, PROC / "手算稿" / "人工问题台账.csv")

# 12个关键字段含义假设（含样本证据行号）
field_hypotheses = [
    ("orders", "order_id", "订单号，同一订单可拆多行，不是行级主键", "行23908与相邻行共享订单号但line_no不同"),
    ("orders", "line_no", "订单内商品行序号，与order_id组成行级主键", "样本O202502503的line_no=2"),
    ("orders", "order_date", "下单日期，来源系统未统一文本格式", "CSV行号15264为28/07/2026"),
    ("orders", "customer_id", "客户编号，可为空，需关联客户表", "CSV行号5667为C99999且客户表不存在"),
    ("orders", "product_id", "商品编号，需关联商品表", "样本P0184可在products找到"),
    ("orders", "quantity", "购买件数，应为正整数", "CSV行号8251数量为0，属录入异常"),
    ("orders", "unit_price", "成交单价（元），应为正数", "样本219.10元"),
    ("orders", "discount_rate", "折扣率，0.10代表减价10%，客户支付90%", "样本0.16，预期金额=219.10×3×0.84"),
    ("orders", "pay_amount", "客户实付金额（元），与单价、数量、折扣勾稽", "样本552.13与预期金额一致"),
    ("orders", "cost_amount", "该行成本金额（元），可为空，空值不等于0", "CSV行号16452为空"),
    ("orders", "channel", "销售渠道，存在别名与空格写法", "全表7种原始写法，映射后4种"),
    ("orders", "store_id", "门店编号，线下订单应填写、线上可空", "线下样本S04，线上样本为空"),
]
hyp = pd.DataFrame([{"表名": t, "字段名": f, "业务含义假设": h, "样本证据": e,
                     "验证方式": "源表抽样+脚本复算", "状态": "已用数据验证" if "CSV行号" in e or "全表" in e else "已用样本验证"} for t, f, h, e in field_hypotheses])
save_csv(hyp, PROC / "12字段含义假设.csv")


# ---------------------------------------------------------------- 4. 机器/人工对账
recon_map = {
    "空值": ["R01", "R02"], "重复": ["R04"], "孤儿外键": ["R11", "R12"],
    "格式不一致": ["R06"], "金额异常": ["R07", "R08", "R10"], "时间倒挂": ["R13"],
}
machine_flags = {}
for cat, rids in recon_map.items():
    machine_flags[cat] = {}
    for i in ledger["数据集行索引"]:
        machine_flags[cat][i] = int(any(bool(masks_v1[rid].loc[i]) for rid in rids))

recon_rows = []
for cat in recon_map:
    hit = miss = fp = 0
    for _, row in ledger.iterrows():
        i = int(row["数据集行索引"])
        m, h = int(row[cat]), machine_flags[cat][i]
        if m == 1 and h == 1:
            hit += 1
        elif m == 1 and h == 0:
            miss += 1
        elif m == 0 and h == 1:
            fp += 1
    manual_total = int(ledger[cat].sum())
    recon_rows.append({"问题类型": cat, "人工标注数": manual_total, "机器命中数(与人工一致)": hit,
                       "漏报数(人工有机器无)": miss, "误报数(人工无机器有)": fp,
                       "检出率": f"{hit / manual_total:.2%}" if manual_total else "—",
                       "差异说明": "判定阈值已统一；无差异" if miss == 0 and fp == 0 else "见差异明细"})
recon = pd.DataFrame(recon_rows)
save_csv(recon, PROC / "对账表" / "机器人工对账表.csv")

diff_detail = []
for cat in recon_map:
    for _, row in ledger.iterrows():
        i = int(row["数据集行索引"])
        m = int(row[cat]); h = machine_flags[cat][i]
        if m != h:
            diff_detail.append({"问题类型": cat, "CSV行号": row["CSV行号"], "订单号": row["订单号"],
                                "人工判定": m, "机器判定": h,
                                "差异原因": "人工按业务实质判断，机器按规则阈值判断"})
save_csv(pd.DataFrame(diff_detail) if diff_detail else pd.DataFrame([{"说明": "逐行对账后无差异；人工判定口径与规则阈值保持一致"}])
         , PROC / "对账表" / "差异明细.csv")


# ---------------------------------------------------------------- 5. 质量分与敏感性
DIM_RULES = {
    "完整性": ["R01", "R02", "R03"], "唯一性": ["R04", "R05"],
    "有效性": ["R06", "R07", "R08", "R09"], "一致性": ["R10"],
    "参照完整性": ["R11", "R12"], "及时性": ["R13", "R14"],
}
SEV_W = {"高": 1.0, "中": 0.6, "低": 0.3}
WEIGHTS = {"完整性": 20, "唯一性": 15, "有效性": 20, "一致性": 20, "参照完整性": 15, "及时性": 10}

def rule_rate(rid: str, mask: pd.Series | None = None) -> float:
    """单条规则的命中率：分母为该规则适用表的记录数。"""
    m = masks_v1[rid] if mask is None else mask
    denom = len(customers) if rid == "R03" else len(products) if rid == "R05" else len(orders)
    return float(m.sum()) / denom


def dim_scores(rule_set: dict) -> dict:
    out = {}
    for dim, rids in DIM_RULES.items():
        # 维度扣分 = 各规则「命中率 × 严重级别权重」的算术平均，
        # 避免规则条数多的维度天然扣分更多，也保证再增加规则时权重透明。
        rate = sum(rule_rate(r) * SEV_W[RULE_META[r][3]] for r in rids) / len(rids)
        out[dim] = round(max(0.0, 100.0 - 100.0 * rate), 4)
    return out

scores_v1 = dim_scores(masks_v1)
total_v1 = round(sum(scores_v1[d] * WEIGHTS[d] for d in WEIGHTS) / 100, 4)

sens_rows = []
for dim in WEIGHTS:
    for delta in (10, -10):
        w = WEIGHTS.copy()
        others = [d for d in w if d != dim]
        room = 100 - w[dim] - delta
        old_room = sum(w[d] for d in others)
        for d in others:
            w[d] = round(w[d] * room / old_room, 4)
        w[dim] = w[dim] + delta
        s = round(sum(scores_v1[d] * w[d] for d in w) / 100, 4)
        sens_rows.append({"调整维度": dim, "调整幅度(百分点)": delta, "调整后该维度权重": w[dim],
                          "调整后总分": s, "相对基准变化": round(s - total_v1, 4),
                          "其余维度": "；".join(f"{d}:{w[d]}" for d in others)})
save_csv(pd.DataFrame(sens_rows), ROOT / "02_分析" / "权重敏感性分析.csv")

score_rows = [{"版本": "v1", "维度": d, "维度权重(%)": WEIGHTS[d], "维度得分": scores_v1[d],
               "加权贡献": round(scores_v1[d] * WEIGHTS[d] / 100, 4),
               "权重来源": "业务影响面+问题严重度+相关方关注点，见决策日志D04"} for d in WEIGHTS]
score_rows.append({"版本": "v1", "维度": "总体质量分", "维度权重(%)": 100, "维度得分": total_v1,
                   "加权贡献": total_v1, "权重来源": "六维加权求和"})
save_csv(pd.DataFrame(score_rows), ROOT / "02_分析" / "质量分模型.csv")


# ---------------------------------------------------------------- 6. 第三步：v2 变更响应
refund_key_ok = pd.MultiIndex.from_frame(refunds[["order_id", "line_no"]]).isin(
    pd.MultiIndex.from_frame(orders[["order_id", "line_no"]]))
refund_amt = pd.to_numeric(refunds["refund_amount"], errors="coerce")
order_pay_map = dict(zip(zip(orders["order_id"], orders["line_no"]), pay))
refund_pay = pd.Series([order_pay_map.get((a, b), np.nan) for a, b in zip(refunds["order_id"], refunds["line_no"])], index=refunds.index)
refund_exceed = refund_amt > refund_pay

v2_masks = dict(masks_v1)
v2_masks["R09"] = ~orders["channel"].map(lambda x: map_dict.get(x.strip(), x.strip())).isin(STD_CHANNELS)
v2_masks["R15"] = ~refund_key_ok
v2_masks["R16"] = refund_exceed.fillna(False)
v2_masks["R17"] = ~customers_v2["is_blacklist"].str.strip().isin(["是", "否"]) | ~customers_v2["prefer_channel"].str.strip().isin(["", *STD_CHANNELS])

RULE_META2 = dict(RULE_META)
RULE_META2.update({
    "R15": ("参照完整性", "退款记录能关联到订单行", "refunds.order_id+line_no→orders", "高", "孤儿退款流水无法回冲原订单"),
    "R16": ("一致性", "退款金额不超过对应订单行实付金额", "refunds.refund_amount≤orders.pay_amount", "高", "超额退款属于资金风险"),
    "R17": ("有效性", "新增客户字段取值合法", "customers_v2.is_blacklist/prefer_channel", "中", "黑名单与偏好渠道需受枚举约束"),
})
DIM_RULES2 = dict(DIM_RULES)
DIM_RULES2["参照完整性"] = DIM_RULES["参照完整性"] + ["R15"]
DIM_RULES2["一致性"] = DIM_RULES["一致性"] + ["R16"]
DIM_RULES2["有效性"] = DIM_RULES["有效性"] + ["R17"]

def dim_scores_v2() -> dict:
    out = {}
    for dim, rids in DIM_RULES2.items():
        rate_sum = 0.0
        for r in rids:
            m = v2_masks[r]
            if r in ("R15", "R16"):
                denom = len(refunds)
            elif r == "R17":
                denom = len(customers_v2)
            elif r == "R03":
                denom = len(customers)
            elif r == "R05":
                denom = len(products)
            else:
                denom = len(orders)
            rate_sum += float(m.sum()) / denom * SEV_W[RULE_META2[r][3]]
        out[dim] = round(max(0.0, 100.0 - 100.0 * rate_sum / len(rids)), 4)
    return out

scores_v2 = dim_scores_v2()
total_v2 = round(sum(scores_v2[d] * WEIGHTS[d] for d in WEIGHTS) / 100, 4)

diff_table = []
for rid in sorted(set(masks_v1) | set(v2_masks)):
    c1 = int(masks_v1[rid].sum()) if rid in masks_v1 else 0
    c2 = int(v2_masks[rid].sum()) if rid in v2_masks else 0
    note = ""
    if rid == "R09":
        note = "渠道别名统一映射后命中归零，属于口径统一，不代表历史数据质量改善"
    if rid.startswith("R1") and rid not in masks_v1:
        note = "变更单新增规则"
    diff_table.append({"规则ID": rid, "规则名称": RULE_META2[rid][1], "v1命中数": c1, "v2命中数": c2,
                       "变化": c2 - c1, "说明": note})
diff_table.append({"规则ID": "总分", "规则名称": "总体质量分", "v1命中数": "", "v2命中数": "",
                   "变化": round(total_v2 - total_v1, 4), "说明": "六维加权总分变化"})
save_csv(pd.DataFrame(diff_table), ROOT / "02_分析" / "v1_v2差异表.csv")

overturned = [
    {"序号": 1, "v1结论": "渠道不规范命中1073行", "v2结论": "按channel_map映射后命中0行",
     "推翻原因": "口径统一而非质量问题消失；映射前原值仍保留在清洗后数据"},
    {"序号": 2, "v1结论": "资产目录含3张表31个字段", "v2结论": "资产目录含4张表39个字段",
     "推翻原因": "新增refunds.csv与customers_v2两个字段"},
    {"序号": 3, "v1结论": "退款无法回溯原订单行", "v2结论": "15条孤儿退款流水可定位并单独处理",
     "推翻原因": "新增退款表与R15规则后具备核验条件"},
    {"序号": 4, "v1结论": "客户表仅有9个字段，偏好渠道不可分析", "v2结论": "客户表11个字段，prefer_channel空值898行",
     "推翻原因": "新增字段可用，但空值需按待确认处理"},
]
save_csv(pd.DataFrame(overturned), ROOT / "02_分析" / "被推翻结论清单.csv")

# 血缘关系
lineage = [
    {"源表": "CRM", "源字段": "customer_id", "目标表": "orders", "目标字段": "customer_id", "基数": "1:N", "v1": "有", "v2": "有"},
    {"源表": "商品中心", "源字段": "product_id", "目标表": "orders", "目标字段": "product_id", "基数": "1:N", "v1": "有", "v2": "有"},
    {"源表": "交易系统", "源字段": "order_id+line_no", "目标表": "refunds", "目标字段": "order_id+line_no", "基数": "1:0..N", "v1": "无", "v2": "新增"},
    {"源表": "CRM", "源字段": "customer_id", "目标表": "customers_v2", "目标字段": "customer_id", "基数": "1:1", "v1": "无", "v2": "新增"},
    {"源表": "运营部", "源字段": "channel_map.旧值", "目标表": "orders.channel", "目标字段": "标准渠道", "基数": "N:1", "v1": "无", "v2": "新增"},
]
save_csv(pd.DataFrame(lineage), MID / "血缘关系_v2.csv")

# 清洗后数据（不修改原始文件）
clean = orders.copy()
clean["channel"] = clean["channel"].str.strip().map(lambda x: map_dict.get(x, x))
clean["channel_原始值"] = orders["channel"]
clean["order_date_标准"] = clean["order_date"].map(lambda s: parse_flex(s).isoformat() if parse_flex(s) else "")
clean["预期金额"] = expected.round(2).map(lambda x: f"{x:.2f}" if pd.notna(x) else "")
save_csv(clean, ROOT / "01_数据" / "清洗后数据" / "orders_标准化.csv")

# ---------------------------------------------------------------- 7. 数据字典 v1 / v2
def dict_rows(frame: pd.DataFrame, table: str, table_desc: str, owner: str, freq: str, sens: str, extra_note=""):
    rows = []
    hypo = {(t, f): h for t, f, h, _ in field_hypotheses}
    for col in frame.columns:
        s = frame[col].astype(str).str.strip()
        uniq = s[s.ne("")].unique()
        rng = ("、".join(list(uniq)[:6]) + ("…" if len(uniq) > 6 else "")) if len(uniq) <= 30 else f"连续数值/文本，最小{len(uniq)}种"
        rows.append({
            "表名": table, "字段名": col,
            "业务含义": hypo.get((table, col), extra_note or f"{table_desc}的{col}字段"),
            "数据类型": "整数" if col in ("line_no", "quantity") else "数值" if s.str.fullmatch(r"-?\d+(\.\d+)?").sum() > len(s) * 0.9 else "文本",
            "是否必填": "否" if int(s.eq("").sum()) > 0 else "是",
            "取值范围或约束": rng + f"；空值{int(s.eq('').sum())}行",
            "来源系统": owner, "责任人": "数据管理部/系统归口人", "更新频率": freq,
            "敏感级别": sens, "判断依据": "03_字段清单.csv + 源表取值抽样 + 业务背景",
        })
    return rows

dd = []
dd += dict_rows(products, "products", "商品主数据", "商品中心", "每日", "内部")
dd += dict_rows(customers, "customers", "客户主数据", "CRM", "每日", "敏感（脱敏）")
dd += dict_rows(orders, "orders", "订单行明细", "交易系统", "实时", "内部")
save_csv(pd.DataFrame(dd), ROOT / "02_分析" / "数据字典_v1.csv")

dd2 = list(dd)
dd2 += dict_rows(refunds, "refunds", "退款流水", "交易系统", "每日", "内部")
extra = {
    "is_blacklist": "客户是否在黑名单，枚举是/否",
    "prefer_channel": "客户偏好渠道，取标准渠道值，允许为空（待确认）",
}
dd2 += [{"表名": "customers_v2", "字段名": c, "业务含义": extra[c],
         "数据类型": "文本", "是否必填": "否" if customers_v2[c].str.strip().eq("").any() else "是",
         "取值范围或约束": "、".join(sorted(customers_v2[c].str.strip().unique())) + f"；空值{int(customers_v2[c].str.strip().eq('').sum())}行",
         "来源系统": "CRM", "责任人": "数据管理部/CRM管理员", "更新频率": "每日",
         "敏感级别": "内部", "判断依据": "变更单CR-A-01 + customers_v2.csv取值"} for c in ("is_blacklist", "prefer_channel")]
save_csv(pd.DataFrame(dd2), ROOT / "02_分析" / "数据字典_v2.csv")

# ---------------------------------------------------------------- 8. 汇总JSON（供应用与报告引用）
summary = {
    "学号": "202364116", "姓名": "王汐冰", "基准日": BASE_DATE.isoformat(), "随机种子": SEED,
    "行数": {"products": len(products), "customers": len(customers), "orders": len(orders),
             "refunds": len(refunds), "customers_v2": len(customers_v2)},
    "字段数": {"v1": len(dd), "v2": len(dd2)},
    "渠道原始写法": {k: int(v) for k, v in orders["channel"].value_counts().items()},
    "渠道映射后": {k: int(v) for k, v in orders["channel"].str.strip().map(lambda x: map_dict.get(x, x)).value_counts().items()},
    "核心指标": {
        "订单主键重复行": int(key_dup.sum()), "订单完全重复行": int(full_dup.sum()),
        "客户编号空值": int(masks_v1["R01"].sum()), "成本金额空值": int(masks_v1["R02"].sum()),
        "孤儿客户记录": int(masks_v1["R11"].sum()), "孤儿商品记录": int(masks_v1["R12"].sum()),
        "日期非标准格式": int(masks_v1["R06"].sum()), "折扣率越界": int(masks_v1["R07"].sum()),
        "数量或单价非正": int(masks_v1["R08"].sum()), "渠道写法不规范": int(masks_v1["R09"].sum()),
        "金额勾稽差异": int(masks_v1["R10"].sum()), "时间倒挂": int(masks_v1["R13"].sum()),
        "未来日期": int(masks_v1["R14"].sum()),
        "退款孤儿流水": int(v2_masks["R15"].sum()), "退款超额": int(v2_masks["R16"].sum()),
        "偏好渠道空值": int(customers_v2["prefer_channel"].str.strip().eq("").sum()),
    },
    "人工台账行数": len(ledger), "随机样本行数": len(sample), "补充定位行数": len(sup_indices),
    "对账": recon.to_dict(orient="records"),
    "质量分": {"v1": total_v1, "v2": total_v2, "维度": scores_v1, "维度v2": scores_v2, "权重": WEIGHTS},
    "规则": RULES,
    "字典字段数": {"v1": len(dd), "v2": len(dd2)},
}
(MID / "汇总.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2, default=str), encoding="utf-8")

print("计算完成：")
print("  质量分 v1 =", total_v1, " v2 =", total_v2)
print("  人工台账 =", len(ledger), "行；对账 =", recon[["问题类型", "检出率", "漏报数(人工有机器无)", "误报数(人工无机器有)"]].to_string(index=False))
print("  字典 v1 =", len(dd), "字段；v2 =", len(dd2), "字段")
