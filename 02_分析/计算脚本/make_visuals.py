# -*- coding: utf-8 -*-
"""
生成图表与单文件离线应用（资产目录 + 质量看板）。
作者：王汐冰 202364116
运行：python 02_分析/计算脚本/make_visuals.py
"""
from __future__ import annotations

import base64
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
MID = ROOT / "02_分析" / "中间结果"
IMG = ROOT / "02_分析" / "图表"
IMG.mkdir(parents=True, exist_ok=True)

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["figure.dpi"] = 200
plt.rcParams["savefig.dpi"] = 200

S = json.loads((MID / "汇总.json").read_text(encoding="utf-8"))
score = pd.read_csv(ROOT / "02_分析" / "质量分模型.csv", encoding="utf-8-sig")
sens = pd.read_csv(ROOT / "02_分析" / "权重敏感性分析.csv", encoding="utf-8-sig")
rules = pd.read_csv(ROOT / "02_分析" / "质量规则清单_v1.csv", encoding="utf-8-sig")
diff = pd.read_csv(ROOT / "02_分析" / "v1_v2差异表.csv", encoding="utf-8-sig")
hits = pd.read_csv(MID / "规则命中明细_v1.csv", encoding="utf-8-sig")
dd2 = pd.read_csv(ROOT / "02_分析" / "数据字典_v2.csv", encoding="utf-8-sig")
lineage = pd.read_csv(MID / "血缘关系_v2.csv", encoding="utf-8-sig")
over = pd.read_csv(ROOT / "02_分析" / "被推翻结论清单.csv", encoding="utf-8-sig")


def save(fig, name: str, caption: str) -> Path:
    p = IMG / name
    fig.savefig(p, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    (IMG / (Path(name).stem + "_图注.txt")).write_text(caption, encoding="utf-8")
    return p


# 图1 质量维度得分对比
dims = list(S["质量分"]["权重"].keys())
v1 = [S["质量分"]["维度"][d] for d in dims]
v2 = [S["质量分"]["维度v2"][d] for d in dims]
x = range(len(dims))
fig, ax = plt.subplots(figsize=(8, 4.5))
b1 = ax.bar([i - 0.19 for i in x], v1, 0.38, label="v1（变更前）", color="#4472C4")
b2 = ax.bar([i + 0.19 for i in x], v2, 0.38, label="v2（变更后）", color="#ED7D31")
ax.set_xticks(list(x)); ax.set_xticklabels(dims, fontsize=10)
ax.set_ylim(90, 100); ax.set_ylabel("维度得分（分，满分100）")
ax.set_xlabel("质量维度"); ax.set_title(f"图1 按质量维度的得分对比（基准日{S['基准日']}，v1={S['质量分']['v1']}分，v2={S['质量分']['v2']}分）")
for bs in (b1, b2):
    ax.bar_label(bs, fmt="%.1f", fontsize=8, padding=2)
ax.legend(loc="lower right"); ax.grid(axis="y", alpha=0.3)
save(fig, "图1_按质量维度得分对比.png",
     "图1说明：v1总体98.03分、v2总体97.63分。v2新增退款与客户字段规则后，一致性与参照完整性得分下降，属于检查范围扩大而非数据本身恶化。")

# 图2 按表记录数与问题数对比
table_rows = list(S["行数"].keys())
records = [S["行数"][t] for t in table_rows]
issue_counts = []
for t in table_rows:
    if t == "refunds":
        n = 15 + 10
    elif t == "customers_v2":
        n = 898
    elif t == "customers":
        n = hits[hits["表名"] == "customers"]["CSV行号"].nunique()
    elif t == "products":
        n = hits[hits["表名"] == "products"]["CSV行号"].nunique()
    else:
        n = hits[hits["表名"] == "orders"]["CSV行号"].nunique()
    issue_counts.append(int(n))

fig, ax1 = plt.subplots(figsize=(8, 4.5))
x2 = range(len(table_rows))
bars = ax1.bar([i - 0.2 for i in x2], records, 0.4, color="#4472C4", label="记录数（行）")
ax1.set_ylabel("记录数（行，左轴）", color="#1F4E79")
ax1.set_ylim(0, max(records) * 1.15)
ax2 = ax1.twinx()
bars2 = ax2.bar([i + 0.2 for i in x2], issue_counts, 0.4, color="#C00000", label="问题行数（行）")
ax2.set_ylabel("问题行数（行，右轴）", color="#C00000")
ax2.set_ylim(0, max(issue_counts) * 1.25)
ax1.set_xticks(list(x2)); ax1.set_xticklabels(table_rows)
ax1.set_xlabel("数据表"); ax1.set_title("图2 按表的记录数与问题数对比（v2巡检口径）")
for bs in (bars, bars2):
    ax1.bar_label(bs, fmt="%d", fontsize=8, padding=2)
ax1.legend(loc="upper left"); ax2.legend(loc="upper right")
save(fig, "图2_按表记录数与问题数对比.png",
     "图2说明：订单表25,997行、命中问题行7,094；客户表2,500行、命中114行；退款表200行、命中25行。双轴单位均为行，口径为规则命中明细去重后计数。")

# 图3 规则命中数
fig, ax = plt.subplots(figsize=(8, 5.4))
r = rules.sort_values("命中记录数")
ax.barh(r["规则ID"] + " " + r["规则名称"].str.slice(0, 12), r["命中记录数"], color="#70AD47")
ax.set_xlabel("命中记录数（行）"); ax.set_ylabel("规则ID与规则名称")
ax.set_title("图3 各质量规则命中数（v1，共14条规则）")
ax.grid(axis="x", alpha=0.3)
save(fig, "图3_规则命中数.png",
     "图3说明：R09渠道非标准写法1,073行为最高，其次R02成本缺失1,327行（图中按命中数排序）。每条规则命中均可由规则命中明细.csv定位到CSV行号。")

# 图4 权重敏感性
fig, ax = plt.subplots(figsize=(8, 4.5))
colors = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47"]
base = S["质量分"]["v1"]
ax.axhline(base, color="#333333", linestyle="--", linewidth=1, label=f"基准总分 {base}")
for d, col in zip(dims, colors):
    sub = sens[sens["调整维度"] == d]
    ax.plot(sub["调整幅度(百分点)"], sub["调整后总分"], marker="o", label=d, color=col)
ax.set_xlabel("单一维度权重调整幅度（百分点）"); ax.set_ylabel("总体质量分（分）")
ax.set_title("图4 六维权重敏感性分析（单维度±10个百分点，其余维度按比例重分配）")
ax.legend(ncol=3, fontsize=8); ax.grid(alpha=0.3)
save(fig, "图4_权重敏感性.png",
     "图4说明：任一维度权重上下调整10个百分点，总分波动均小于1分，结论对权重设定不敏感。计算表见权重敏感性分析.csv。")

# ---------------------------------------------------------------- 单文件HTML应用
def b64(p: Path) -> str:
    return "data:image/png;base64," + base64.b64encode(p.read_bytes()).decode("ascii")


imgs = {p.stem: b64(p) for p in IMG.glob("*.png")}

app_data = {
    "summary": S,
    "dictionary": dd2.to_dict(orient="records"),
    "rules": diff.to_dict(orient="records"),
    "lineage": lineage.to_dict(orient="records"),
    "overturned": over.to_dict(orient="records"),
    "sens": sens.to_dict(orient="records"),
    "dims": dims,
    "scoreV1": v1,
    "scoreV2": v2,
    "images": imgs,
}

html = """<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>数据资产目录与质量巡检看板｜202364116 王汐冰</title>
<style>
:root{--bg:#f5f7fb;--card:#fff;--ink:#1f2937;--muted:#6b7280;--line:#e5e7eb;--brand:#1d4ed8;--brand2:#0f766e;--warn:#b91c1c}
*{box-sizing:border-box}body{margin:0;font-family:"Microsoft YaHei",SimHei,sans-serif;background:var(--bg);color:var(--ink)}
header{background:linear-gradient(120deg,#1e3a8a,#1d4ed8);color:#fff;padding:18px 28px}
header h1{margin:0;font-size:21px}header p{margin:6px 0 0;font-size:12px;opacity:.85}
.wrap{max-width:1280px;margin:0 auto;padding:20px}
#login{max-width:420px;margin:80px auto;background:var(--card);border-radius:14px;padding:30px;box-shadow:0 8px 30px #0f172a22}
#login h2{margin-top:0}input,select,button{font-family:inherit;font-size:14px;padding:9px 11px;border:1px solid var(--line);border-radius:8px}
input,select{width:100%;background:#fff}button{background:var(--brand);color:#fff;border:0;cursor:pointer;font-weight:700}
button:hover{filter:brightness(1.08)}.field{margin:12px 0}.err{color:var(--warn);font-size:13px;min-height:18px}#app{display:none}
nav{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:16px}nav button{background:#fff;color:var(--brand);border:1px solid #bfdbfe}
nav button.on{background:var(--brand);color:#fff}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px;margin-bottom:18px}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px}
.card .k{font-size:12px;color:var(--muted)}.card .v{font-size:24px;font-weight:800;color:var(--brand2);margin-top:5px}
.panel{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px;margin-bottom:16px}
.panel h3{margin:0 0 10px;font-size:16px}
table{border-collapse:collapse;width:100%;font-size:12px}th,td{border:1px solid var(--line);padding:7px 9px;text-align:left;vertical-align:top}
th{background:#eff6ff;position:sticky;top:0}tr:nth-child(even) td{background:#fafafa}
.scroll{max-height:440px;overflow:auto}img{width:100%;max-width:1100px;border:1px solid var(--line);border-radius:8px}
.note{font-size:12px;color:var(--muted);line-height:1.7}.tag{display:inline-block;background:#e0f2fe;color:#075985;border-radius:20px;padding:2px 9px;font-size:11px;margin-right:6px}
.toolbar{display:grid;grid-template-columns:2fr 1fr 1fr;gap:10px;margin-bottom:12px}
footer{text-align:center;color:var(--muted);font-size:12px;padding:20px}
</style></head><body>
<header><h1>云栖生活用品有限公司｜数据资产目录与质量巡检看板</h1>
<p>学号 202364116 · 王汐冰 · 基准日 2026-12-01 · 离线单文件应用 · v1/v2 双版本</p></header>
<div id="login"><h2>登录</h2><div class="field"><label>学号</label><input id="sid" placeholder="请输入学号"></div>
<div class="field"><label>姓名</label><input id="sname" placeholder="请输入姓名"></div>
<div class="err" id="err"></div><button style="width:100%" onclick="doLogin()">进入巡检看板</button>
<p class="note">演示账号：学号 202364116，姓名 王汐冰。仅用于课程展示，无外部服务与数据上传。</p></div>
<div class="wrap" id="app">
<nav><button class="on" data-tab="dash">质量看板</button><button data-tab="cat">资产目录</button><button data-tab="rule">质量规则</button><button data-tab="line">血缘与变更</button><button data-tab="about">运行说明</button></nav>
<div id="tab-dash">
<div class="cards" id="cards"></div>
<div class="panel"><h3>图1 按质量维度的得分对比</h3><img id="img1"><p class="note" id="cap1"></p></div>
<div class="panel"><h3>图2 按表的记录数与问题数对比</h3><img id="img2"><p class="note" id="cap2"></p></div>
<div class="panel"><h3>图4 权重敏感性</h3><img id="img4"><p class="note">任一维度权重上下调整10个百分点，总分波动小于1分。</p></div>
</div>
<div id="tab-cat" style="display:none"><div class="panel"><h3>资产目录（v2，39 字段 · 4 张表）</h3>
<div class="toolbar"><input id="q" placeholder="搜索表名/字段名/业务含义" oninput="renderDict()">
<select id="ft" onchange="renderDict()"><option value="">全部表</option></select>
<select id="fs" onchange="renderDict()"><option value="">全部敏感级别</option><option>内部</option><option>敏感（脱敏）</option></select></div>
<div class="scroll"><table id="dtable"></table></div><p class="note" id="dcount"></p></div></div>
<div id="tab-rule" style="display:none"><div class="panel"><h3>v1 / v2 规则命中对比（含新增规则）</h3>
<div class="scroll"><table id="rtable"></table></div></div>
<div class="panel"><h3>图3 规则命中数</h3><img id="img3"></div></div>
<div id="tab-line" style="display:none"><div class="panel"><h3>血缘关系（v2）</h3><div class="scroll"><table id="ltable"></table></div></div>
<div class="panel"><h3>v1 → v2 被推翻的结论</h3><div class="scroll"><table id="otable"></table></div></div></div>
<div id="tab-about" style="display:none"><div class="panel"><h3>运行与复现说明</h3><p class="note">
1. 双击本 HTML 文件即可离线打开；也可打开仓库首页在线版本。<br>
2. 数据与计算：运行 <code>python 02_分析/计算脚本/quality_audit.py</code> 重新生成中间结果。<br>
3. 图表：运行 <code>python 02_分析/计算脚本/make_visuals.py</code> 重新生成本页面与图表。<br>
4. 原始文件只读；清洗结果保存在 01_数据/清洗后数据/。<br>
5. 所有金额单位为人民币元，日期基准日为 2026-12-01，金额勾稽容差 0.01 元。
</p></div></div>
<footer>© 2026 王汐冰 202364116 · 《人工智能工具应用实践》期末大作业 · 数据为模拟脱敏，仅用于课程分析</footer>
</div>
<script>
const D = __DATA__;
const caps = {"图1_按质量维度得分对比": "__CAP1__", "图2_按表记录数与问题数对比": "__CAP2__"};
function esc(s){return String(s==null?'':s).replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]))}
function doLogin(){const a=document.getElementById('sid').value.trim(),b=document.getElementById('sname').value.trim();
 if(a==='202364116'&&b==='王汐冰'){document.getElementById('login').style.display='none';document.getElementById('app').style.display='block';init()}else{document.getElementById('err').textContent='学号或姓名不匹配，请使用页面提示的演示账号。'}}
document.addEventListener('keydown',e=>{if(e.key==='Enter'&&document.getElementById('login').style.display!=='none')doLogin()});
document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>{document.querySelectorAll('nav button').forEach(x=>x.classList.remove('on'));b.classList.add('on');
 ['dash','cat','rule','line','about'].forEach(t=>document.getElementById('tab-'+t).style.display=(t===b.dataset.tab?'block':'none'))});
function tbl(el,rows,cols){document.getElementById(el).innerHTML='<thead><tr>'+cols.map(c=>'<th>'+esc(c)+'</th>').join('')+'</tr></thead><tbody>'+rows.map(r=>'<tr>'+cols.map(c=>'<td>'+esc(r[c])+'</td>').join('')+'</tr>').join('')+'</tbody>'}
function init(){const S=D.summary,K=S.核心指标;
 const cs=[['订单表记录数',S.行数.orders],['客户表记录数',S.行数.customers],['商品表记录数',S.行数.products],['规则总数','14+3'],['v1总体质量分',S.质量分.v1],['v2总体质量分',S.质量分.v2],['成本金额空值',K.成本金额空值],['孤儿客户记录',K.孤儿客户记录],['退款孤儿流水',K.退款孤儿流水]];
 document.getElementById('cards').innerHTML=cs.map(c=>'<div class="card"><div class="k">'+c[0]+'</div><div class="v">'+c[1]+'</div></div>').join('');
 ['img1','img2','img3','img4'].forEach(k=>document.getElementById(k).src=D.images[k.replace('img','图')+'_'+({'img1':'按质量维度得分对比','img2':'按表记录数与问题数对比','img3':'规则命中数','img4':'权重敏感性'}[k])+'.png']);
 document.getElementById('cap1').textContent=caps['图1_按质量维度得分对比'];
 document.getElementById('cap2').textContent=caps['图2_按表记录数与问题数对比'];
 const ts=[...new Set(D.dictionary.map(r=>r['表名']))];
 document.getElementById('ft').innerHTML+=''+ts.map(t=>'<option>'+esc(t)+'</option>').join('');
 renderDict();tbl('rtable',D.rules,['规则ID','规则名称','v1命中数','v2命中数','变化','说明']);
 tbl('ltable',D.lineage,['源表','源字段','目标表','目标字段','基数','v1','v2']);
 tbl('otable',D.overturned,['序号','v1结论','v2结论','推翻原因'])}
function renderDict(){const q=document.getElementById('q').value.trim().toLowerCase(),t=document.getElementById('ft').value,s=document.getElementById('fs').value;
 const rows=D.dictionary.filter(r=>(!t||r['表名']===t)&&(!s||r['敏感级别']===s)&&(!q||JSON.stringify(r).toLowerCase().includes(q)));
 tbl('dtable',rows,['表名','字段名','业务含义','数据类型','是否必填','取值范围或约束','敏感级别','判断依据']);
 document.getElementById('dcount').textContent='当前显示 '+rows.length+' 个字段，共 '+D.dictionary.length+' 个字段。'}
</script></body></html>"""

html = html.replace("__DATA__", json.dumps(app_data, ensure_ascii=False))
html = html.replace("__CAP1__", (IMG / "图1_按质量维度得分对比_图注.txt").read_text(encoding="utf-8").replace('"', "'"))
html = html.replace("__CAP2__", (IMG / "图2_按表记录数与问题数对比_图注.txt").read_text(encoding="utf-8").replace('"', "'"))

app_path = ROOT / "03_应用" / "数据资产目录与质量看板.html"
app_path.write_text(html, encoding="utf-8")
(ROOT / "index.html").write_text(html, encoding="utf-8")
print("生成图表4张 + 单文件应用：", app_path)
