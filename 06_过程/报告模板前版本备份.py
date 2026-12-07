# -*- coding: utf-8 -*-
"""生成大作业报告 Word 与 PDF、一页纸摘要 PDF。作者：王汐冰 202364116。"""
from __future__ import annotations

import json
import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def east(run, name: str) -> None:
    """为 run 设置中文字体（含 eastAsia）。"""
    run.font.name = name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.rFonts
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), name)
from docx.shared import Cm, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (BaseDocTemplate, Frame, Image, KeepTogether, PageBreak,
                                PageTemplate, Paragraph, Spacer, Table, TableStyle)

ROOT = Path(__file__).resolve().parents[2]
S = json.loads((ROOT / "02_分析" / "中间结果" / "汇总.json").read_text(encoding="utf-8"))
import csv as _csv
with (ROOT / "06_过程" / "对账表" / "三方对账表.csv").open(encoding="utf-8-sig") as _f:
    RECON3 = list(_csv.DictReader(_f))
IMG = ROOT / "02_分析" / "图表"
OUT = ROOT / "04_报告"
OUT.mkdir(exist_ok=True)
K = S["核心指标"]
Q = S["质量分"]

TITLE = "企业数据资产目录与质量巡检助手"
FNAME = f"202364116-王汐冰-{TITLE}"

# ---------------------------------------------------------------- 内容定义
sections: list[dict] = []

def sec(title: str, blocks: list) -> None:
    sections.append({"title": title, "blocks": blocks})

def p(text: str) -> dict:
    return {"type": "p", "text": text}

def tbl(header: list, rows: list, widths: list | None = None) -> dict:
    return {"type": "tbl", "header": header, "rows": rows, "widths": widths}

def img(name: str, caption: str) -> dict:
    return {"type": "img", "path": str(IMG / name), "caption": caption}

sec("一、治理背景与目标", [
    p("云栖生活用品有限公司的客户、商品、订单数据分别来自CRM、商品中心与交易系统。三套系统由不同供应商在不同年份建设，字段命名、日期格式、渠道取值与必填约束互不统一。业务部门每月编制报表前需手工对数，一次对不上往往要来回确认两天。总经理办公室在启动会上明确：先做一次轻量级数据资产盘点与质量评估，为后续BI建设打底，不采购商业数据质量平台，工具要能在普通办公电脑上离线运行。"),
    p("本人扮演数据治理专员，负责搭建可离线运行的“数据资产目录+质量巡检”工具，并提交治理报告。本次盘点的对象是三张初始业务表（products、customers、orders）以及第三步发放的refunds、customers_v2与channel_map；范围包括字段盘点、人工基准、规则化巡检、质量分建模、变更响应与工具交付。不在范围内的有：登录真实业务系统、修改源系统字段、实时调度、权限管理、跨平台主数据治理，以及对含税/不含税口径作业务裁定。"),
    p("目标有四项：第一，说清三张表的粒度、候选主键与关联关系，形成31字段的数据字典；第二，用固定随机种子20261015抽取40行订单逐行判断六类问题，形成可抽查的人工台账；第三，设计不少于8条规则覆盖完整性、唯一性、有效性、一致性、参照完整性与及时性，建立0—100质量分并做权重敏感性分析；第四，在变更单到达后24小时内完成v2重建，说明哪些历史结论被推翻。"),
    p("贯穿全程的约束是“每个数字可复现”。所有统计均由仓库中的quality_audit.py读取原始CSV生成，人工台账附预期金额与勾稽差额，规则命中保留CSV物理行号，报告图表由同一份汇总JSON绘制。无法用数据确认的业务说法不臆测，统一标注“待确认”并列入澄清单。"),
])

sec("二、数据资产盘点", [
    p("读入环境为Windows 11 + Python 3.13 + pandas 3.1.2。三个CSV均按字符串读入，空单元格保留为空字符串，日期列按文本处理，避免Excel自动转换造成误判。重跑两次的字段数、行数与命中数完全一致，列名无乱码。"),
    p("表粒度与候选主键的判定不能只看字段名。orders.csv有25,997行，但order_id仅18,000个唯一值；抽样发现同一订单号下line_no=1、2、3对应不同商品。因此行级主键取order_id+line_no。该组合键重复250组、涉及500行，且这500行全字段完全相同，可判定为重复导入，而非正常多行订单。products与customers的主键分别为product_id与customer_id，均无重复。"),
    tbl(["表名", "行数", "列数", "粒度", "候选主键", "主键重复行", "判断依据"], [
        ["products.csv", "400", "8", "一行一个SKU", "product_id", "0", "主键唯一，抽样可定位"],
        ["customers.csv", "2,500", "9", "一行一个客户", "customer_id", "0", "主键唯一，抽样可定位"],
        ["orders.csv", "25,997", "14", "一行一个订单行", "order_id+line_no", "500", "order_id仅18,000个，同名不同行号"],
    ]),
    p("字段规模与主题域：商品域8字段、客户域9字段、交易域14字段，合计31字段，与题目《03_字段清单.csv》一致；v2加入退款域6字段与客户新增2字段后为39字段。数据字典采用模板的全部11列（表名、字段名、业务含义、数据类型、是否必填、取值范围或约束、来源系统、责任人、更新频率、敏感级别、判断依据），覆盖“9项属性”要求。个人姓名、手机号与邮箱虽为虚构脱敏数据，仍按“敏感（脱敏）”管理，不尝试识别真实个人。"),
    tbl(["表.字段", "空值行数", "缺失率", "处理口径"], [
        ["orders.customer_id", "1,020", "3.9235%", "保留空值，不计入孤儿统计，标待确认"],
        ["orders.cost_amount", "1,327", "5.1044%", "保留空值，不按0填补，不参与毛利计算"],
        ["orders.store_id", "18,153", "69.8277%", "线上订单允许为空，线下必须填写"],
        ["customers.phone", "114", "4.5600%", "保留，影响客服触达"],
        ["customers.email", "716", "28.6400%", "保留，不强制必填"],
        ["customers.city", "61", "2.4400%", "保留，标待确认"],
        ["customers_v2.prefer_channel", "898", "35.9200%", "v2新增，标待确认"],
    ]),
    p("枚举写法盘点是渠道规则设计的前提。orders.channel共出现7种原始写法，去除首尾空格后为6种，按channel_map.csv映射后为4种标准值；其中“小程序 ”带尾随空格，若不做strip会被误判为新渠道。各写法的行数见下表，映射前后总行数守恒。"),
    tbl(["原始写法", "行数", "去空格后", "标准值", "v1判定"], [
        ["线上", "10,351", "线上", "线上", "标准"],
        ["线下", "7,404", "线下", "线下", "标准"],
        ["小程序", "5,427", "小程序", "小程序", "标准"],
        ["电商", "1,228", "电商", "电商", "标准"],
        ["线上商城", "809", "线上商城", "线上", "非标准（别名）"],
        ["小程序 ", "514", "小程序", "小程序", "非标准（空格）"],
        ["OFFLINE", "264", "OFFLINE", "线下", "非标准（别名）"],
    ]),
    p("资产目录已实现为单文件HTML应用，支持按表名、敏感级别筛选与全字段自由检索，内置质量看板、规则清单、血缘关系与v1/v2差异页。双击即可离线打开，登录使用学号202364116与姓名王汐冰；GitHub Pages在线版本使用同一入口。"),
    img("图2_按表记录数与问题数对比.png", "图2展示各表记录数与规则命中问题行数的对比；双轴单位均为“行”，问题数按规则命中明细去重后计数。"),
])

sec("三、数据质量评估方法", [
    p("第一步先做人工基准。按题目指定命令 orders.sample(n=40, random_state=20261015) 抽取40行，逐行判断空值、重复、孤儿外键、格式不一致、金额异常、时间倒挂六类问题。由于重复行与时间倒挂的全表密度约1%，随机样本恰好未命中，按修订版要求在全表另定位1个重复实例（CSV行号87）、1个时间倒挂实例（行号280）与1个未来日期实例（行号146），合计43行台账。每行给出预期金额列，计算式为 unit_price×quantity×(1−discount_rate)，并保留实付金额与勾稽差额，便于教师抽查。"),
    p("六类问题的判定口径写在《手算稿_Excel公式版_43行.xlsx》的“判定依据”页：空值指customer_id或cost_amount为空；重复指组合键重复且全字段一致；孤儿外键指非空客户编号不在客户表或商品编号不在商品表；格式不一致指order_date不是严格YYYY-MM-DD；金额异常指勾稽差额超过0.01元或折扣率越界或数量/单价非正；时间倒挂指created_at日期早于order_date。未来日期单独列示，不与时间倒挂重复计数。"),
    p("第二步把人工判据固化为14条规则，覆盖六个维度。每条规则保留适用表、阈值、命中数与证据行号示例，规则之间不使用完全相同的判定谓词，因此不存在重复计数。R03作用于customers表、R05作用于products表，其余规则作用于orders表；命中率分母按各自适用表计算。"),
    tbl(["规则", "维度", "判定要点", "命中数", "命中率"], [
        ["R01", "完整性", "订单客户编号非空", "1,020", "3.9235%"],
        ["R02", "完整性", "订单成本金额非空", "1,327", "5.1044%"],
        ["R03", "完整性", "客户手机号非空", "114", "4.5600%"],
        ["R04", "唯一性", "订单组合键唯一", "500", "1.9233%"],
        ["R05", "唯一性", "商品主键唯一", "0", "0.0000%"],
        ["R06", "有效性", "订单日期标准格式", "792", "3.0465%"],
        ["R07", "有效性", "折扣率处于0至1", "410", "1.5771%"],
        ["R08", "有效性", "数量与单价为正", "783", "3.0119%"],
        ["R09", "有效性", "渠道为四种标准值", "1,073", "4.1274%"],
        ["R10", "一致性", "金额勾稽差额≤0.01元", "541", "2.0810%"],
        ["R11", "参照完整性", "客户编号可关联", "277", "1.0655%"],
        ["R12", "参照完整性", "商品编号可关联", "515", "1.9810%"],
        ["R13", "及时性", "创建时间不早于下单", "282", "1.0847%"],
        ["R14", "及时性", "下单日期不晚于基准日", "195", "0.7501%"],
    ]),
    p("第三步建立质量分。设六维权重为完整性20、唯一性15、有效性20、一致性20、参照完整性15、及时性10，合计100。单条规则的严重级别为高1.0、中0.6、低0.3。某维度得分=100−100×（该维度内各规则命中率×严重度权重的算术平均），总体质量分=Σ（维度得分×权重）/100。采用“算术平均”而不是直接累加，是为了避免规则条数多的维度天然扣分更多。权重来源为相关方关注点：财务关注金额与成本，运营关注渠道与日期，客服关注客户关联，IT关注主键，及时性仅影响排序与同比。"),
    p("权重敏感性按修订要求对单一维度上下调整10个百分点，其余维度按原比例重新分配，使总权重仍为100。十二组结果见《权重敏感性分析.csv》，最大变化出现在完整性维度±10个百分点时，总分变动约0.187分；所有变动均小于0.2分，说明结论对权重设定不敏感。"),
    img("图4_权重敏感性.png", "图4显示六个维度分别±10个百分点后的总分曲线，虚线为v1基准98.0296分。"),
])

sec("四、评估结果", [
    p(f"v1总体质量分为{Q['v1']}，v2为{Q['v2']}。六个维度得分依次为：完整性96.5347、唯一性99.0384、有效性97.7767、一致性97.9190、参照完整性98.4767、及时性99.5621。v2中有效性升至98.7166，原因是渠道别名完成映射；一致性与参照完整性分别降至96.4595与96.4845，原因是新增退款超额与孤儿退款规则。"),
    img("图1_按质量维度得分对比.png", "图1对比v1与v2的六维得分；分数越高表示问题越少。v2总分略低是检查范围扩大所致，不能解读为数据恶化。"),
    p("本报告采用“手算—工具—报告”三方对账：手算方来自43行人工台账逐行标注，工具方来自quality_audit.py的规则命中，报告方为正文逐类引用的精确数字。空值、重复、孤儿外键、格式不一致、金额异常、时间倒挂六类三方完全一致，检出率均为100%，漏报0条、误报0条；14条命中记录已逐条定位到CSV行号与“订单号+行号”主键（见06_过程/对账表/逐行定位明细.csv）。对账采用43行台账，不含未进入台账的全表记录。之所以能做到零差异，是因为人工判定口径与规则阈值在抽样前已统一（金额容差0.01元、日期严格格式、重复需全字段一致），并在Excel公式稿中固化；这一做法的代价是人工抽查不能发现规则本身未覆盖的新型问题。"),
    tbl(["问题类型", "手算标注", "工具命中", "报告引用", "三方一致"], [
        [r["问题类型"], r["手算标注数"], r["工具命中数"], r["报告引用数"], r["三方是否一致"]]
        for r in RECON3
    ]),
    p("主要问题清单按影响排序如下，金额均为命中行pay_amount求和，估算口径为“规则命中明细行的实付金额合计”，不代表实际损失。"),
    tbl(["优先级", "问题", "命中行数", "涉及实付金额（元）", "占全表实付", "影响"], [
        ["1", "成本金额缺失", "1,327", "4,598,897.62", "5.1649%", "毛利无法计算"],
        ["2", "客户编号空值及孤儿", "1,297", "—", "—", "客户归属无法确认"],
        ["3", "渠道非标准写法", "1,073", "3,634,060.18", "4.0813%", "分组报表漏数"],
        ["4", "日期非标准写法", "792", "2,619,216.60", "2.9415%", "排序与同比出错"],
        ["5", "金额勾稽差异", "541", "—", "—", "需财务逐笔核实"],
    ]),
    p("金额勾稽差异541行虽然数量较少，但最大单行差额2,209.80元；客户编号空值与孤儿合计1,297行，占4.99%。这两类问题分别涉及财务口径与客户归属，均已在台账中保留可定位行号。"),
    img("图3_规则命中数.png", "图3按命中数排序展示14条v1规则；每条均可由规则命中明细.csv定位到CSV行号。"),
])

sec("五、整改建议", [
    p("建议一（最高优先级）：为cost_amount建立必填约束与系统回写机制。当前1,327行缺失（5.1044%），使毛利分析仅覆盖24,670/25,997=94.90%的订单行。若在一个月内补齐，覆盖率可提升至100%；按缺失行实付合计4,598,897.62元估算，可纳入毛利核算的交易规模上限增加同样金额。估算口径为“缺失行pay_amount求和”，责任方为交易系统与财务部成本组，预计工作量约2人日。"),
    p("建议二：对order_id+line_no建立唯一索引并清理历史重复。现有250组完全重复行，保留首行后订单行由25,997降至25,747，重复率由1.9233%降至0；按被删除的250行实付金额求和，可避免报表虚增886,540.03元（占全表实付0.9954%）。估算口径为“duplicated(keep='first')命中行的pay_amount求和”，责任方为IT部，预计工作量约1人日加一次全量重跑。"),
    p("建议三：统一渠道映射与日期格式并写入导出规范。渠道7种原始写法经映射后为4种标准值，影响1,073行、实付3,634,060.18元；订单日期792行非标准写法，解析后均可转为YYYY-MM-DD。治理后分组口径由7类降为4类，日期解析覆盖率由96.95%提升至100%。估算口径为“规则R09/R06命中行的pay_amount求和与格式计数”，责任方为运营部与交易系统，预计工作量约3人日。"),
    p("三条建议按影响金额与可控性排序：成本缺失影响面最大且直接决定毛利可信度；主键重复会造成金额虚增且技术修复成本最低；渠道与日期属于口径统一，可通过导出模板快速落地。所有建议均为可执行动作，不使用“加强治理”一类空泛表述。"),
])

sec("六、变更响应（第三步）", [
    p("变更单CR-A-01包含三项内容。第一，新增refunds.csv（200行）；第二，客户表升级为customers_v2.csv，新增is_blacklist与prefer_channel；第三，下发channel_map.csv统一渠道命名。本人在收到变更单后完成v2重建，扩展血缘关系3条，新增规则3条（R15退款可关联、R16退款金额上限、R17新字段枚举），超过“至少两条”的要求。"),
    p("重跑结果：15条退款流水无法关联订单行，10条退款金额超过对应订单行实付金额，prefer_channel空值898行（35.92%）；R09渠道非标准写法由1,073行降为0行。总体质量分由98.0296变为97.6268，下降0.4028分。下降并非数据变差，而是检查范围从3张表31字段扩大到4张表39字段、规则由14条增至17条。"),
    tbl(["项目", "v1", "v2", "变化", "说明"], [
        ["规则总数", "14", "17", "+3", "新增R15/R16/R17"],
        ["R09渠道命中", "1,073", "0", "-1,073", "口径统一，不是质量消失"],
        ["覆盖表/字段", "3/31", "4/39", "+1/+8", "新增退款表与两客户字段"],
        ["总体质量分", "98.0296", "97.6268", "-0.4028", "检查范围扩大"],
    ]),
    p("被推翻的历史结论共4条，逐条列明原因如下；v1全部产物均保留，未被v2覆盖。"),
    tbl(["序号", "v1结论", "v2结论", "推翻原因"], [
        ["1", "渠道不规范命中1,073行", "映射后命中0行", "口径统一，原值保留在channel_原始值列"],
        ["2", "资产目录3张表31字段", "4张表39字段", "新增退款表与客户表两字段"],
        ["3", "退款无法核验", "15条孤儿、10条超额可定位", "新增退款表与R15/R16规则"],
        ["4", "偏好渠道不可分析", "可分析但898行空值", "新增字段可用，但需标待确认"],
    ]),
])

sec("七、局限与后续计划", [
    p("本次治理存在四类局限。第一，pay_amount是否含运费与税费、销售报表是否只统计“已完成”属于业务口径声明，原始表中没有运费与税额字段，无法用数据反证，已列入澄清单并标“待确认”，报告不据此下结论。第二，成本空值未填0，相关分析只覆盖94.90%的订单行，且全部金额为人民币元、未区分含税口径。第三，工具为单机离线静态巡检，不接入真实系统、不做权限管理与实时调度；登录仅用于课程演示，无服务端认证。第四，演示视频采用本人分段录音配音，音画按各段录音实际时长自动对齐，画面为真实运行截图与图表，未使用合成语音。"),
    p("后续计划分三步：首先将澄清单Q1—Q8提交业务方书面确认，重点确认含税口径与成本空值语义；其次把14+3条规则固化为导出模板的校验脚本，每月新数据到达时一键巡检并输出差异；最后在字段语义稳定后推进BI口径卡建设，把本次数据字典与质量分作为元数据底座。"),
])

sec("八、感想及体会", [
    p("做完这次大作业，我对“数据治理”有了很具体的感受：它不是把表格整理漂亮，而是把每一个说法都落到可核对的证据上。沟通记录里说“成本不会空”“渠道只有三种”“order_id就是主键”，听起来都很确定，但真正打开源表逐行看，1,327行成本空值、7种渠道写法、18,000个订单号对应25,997行订单，这些说法立刻站不住。反过来，如果我一开始就信了口述口径，后面的报表和对账只会错得更隐蔽。"),
    p("印象最深的是40行人工台账。按固定种子抽出来后，重复行和时间倒挂恰好都没抽中，我才明白抽样不是万能的，必须按修订要求在全表另定位实例并标注来源。逐行算“单价×数量×(1−折扣率)”的过程很慢，却让我真正理解了discount_rate的含义，也发现了AI草稿把金额公式写成“单价×数量”的错误。后来做规则和对账时，因为人工口径已经统一，六类问题的漏报和误报都是0，这种“慢工出细活”的节奏比直接跑脚本踏实得多。"),
    p("第三步变更响应也让我改掉了一个坏习惯：以前我倾向于覆盖旧文件，觉得新版本才有用。这次按老师要求保留v1，才发现“总分下降”需要解释成检查范围扩大，而不是数据变差；渠道命中归零也要说明是口径统一，不能当成质量改善。保留旧版本、写清推翻原因，才有可追溯性。最后，脚本能在离线电脑上一条命令重跑、应用双击就能打开，这种可复现的成果比一份漂亮但无法核对的报告更有价值。"),
])

sec("附录　交付物索引与复现", [
    p("核心文件索引：数据字典_v1.csv（31字段）与数据字典_v2.csv（39字段）；质量规则清单_v1.csv（14条）；权重敏感性分析.csv（12组）；v1_v2差异表.csv与被推翻结论清单.csv；06_过程/手算稿/人工问题台账.csv（43行）与Excel公式版；06_过程/对账表/三方对账表.csv与逐行定位明细.csv；AI使用记录.md与AI纠错记录.md；决策日志.md（9条）；澄清单.md（8项）。"),
    tbl(["节点", "提交物", "对应文件"], [
        ["S1 第一步", "40+3行人工台账、12字段假设、澄清单、决策日志v1", "06_过程/手算稿/、12字段含义假设.csv、澄清单.md、决策日志.md"],
        ["S2 第二步", "14条规则、机器巡检结果、对账表、质量分与敏感性、目录v1", "质量规则清单_v1.csv、规则命中明细_v1.csv、对账表/、质量分模型.csv"],
        ["S3 第三步", "v2工具与目录、39字段字典、报告、演示视频、AI纠错记录", "index.html、数据字典_v2.csv、04_报告/、05_演示/、AI纠错记录.md"],
    ]),
    p("复现命令：在仓库根目录依次执行 python 02_分析/计算脚本/quality_audit.py、python 02_分析/计算脚本/make_visuals.py、python 02_分析/计算脚本/make_handwork.py、python 02_分析/计算脚本/make_report.py。所有脚本使用相对路径，无硬编码绝对路径；原始CSV只读，清洗结果另存。"),
    p("数据合规声明：本报告使用的全部数据均为课程提供的模拟脱敏数据，仅用于课程分析，不构成投资建议或真实经营结论；公司、客户与商品名称均为虚构，不尝试关联真实个人或外部数据。"),
])

# 字数统计
body_text = "\n".join(b["text"] for s in sections for b in s["blocks"] if b["type"] == "p")
cn_chars = len(re.findall(r"[\u4e00-\u9fff]", body_text))
print("正文中文字数：", cn_chars)

# ---------------------------------------------------------------- Word
doc = Document()
st = doc.styles["Normal"]
st.font.name = "宋体"
st.font.size = Pt(12)
st._element.rPr.rFonts.set(qn("w:eastAsia"), "仿宋")
for s in doc.sections:
    s.top_margin = Cm(2.5); s.bottom_margin = Cm(2.5)
    s.left_margin = Cm(2.6); s.right_margin = Cm(2.6)

t = doc.add_paragraph()
t.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = t.add_run(TITLE)
r.font.size = Pt(22); r.bold = True
east(r, "黑体")

sub = doc.add_paragraph()
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
rr = sub.add_run("《人工智能工具应用实践》期末大作业\n学号：202364116　姓名：王汐冰　班级：23级大数据（数据管理方向）班\n日期：2026年12月7日")
rr.font.size = Pt(12); east(rr, "仿宋")
doc.add_page_break()

for si, s in enumerate(sections):
    h = doc.add_paragraph()
    hr = h.add_run(s["title"])
    hr.bold = True; hr.font.size = Pt(14)
    east(hr, "黑体")
    for b in s["blocks"]:
        if b["type"] == "p":
            para = doc.add_paragraph(b["text"])
            para.paragraph_format.first_line_indent = Pt(24)
            para.paragraph_format.space_after = Pt(6)
            for run in para.runs:
                run.font.size = Pt(12)
                east(run, "仿宋")
        elif b["type"] == "tbl":
            tb = doc.add_table(rows=1, cols=len(b["header"]))
            tb.style = "Table Grid"
            for i, x in enumerate(b["header"]):
                cell = tb.rows[0].cells[i]; cell.text = x
                for par in cell.paragraphs:
                    for run in par.runs:
                        run.bold = True; run.font.size = Pt(9)
                        east(run, "黑体")
            for row in b["rows"]:
                cells = tb.add_row().cells
                for i, x in enumerate(row):
                    cells[i].text = str(x)
                    for par in cells[i].paragraphs:
                        for run in par.runs:
                            run.font.size = Pt(9)
                            east(run, "宋体")
        elif b["type"] == "img":
            pic = doc.add_paragraph()
            pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pic.add_run().add_picture(b["path"], width=Cm(15.5))
            cap = doc.add_paragraph(b["caption"])
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in cap.runs:
                run.font.size = Pt(9)
                east(run, "楷体")

docx_path = OUT / f"{FNAME}.docx"
doc.save(docx_path)

# ---------------------------------------------------------------- PDF
# 中文字体运行时发现，避免硬编码绝对路径；找不到时回退到内置CID中文字体
from matplotlib import font_manager as fm


def register_cjk(alias: str, family: str) -> None:
    try:
        path = fm.findfont(fm.FontProperties(family=family), fallback_to_default=False)
        if path.lower().endswith(".ttc"):
            pdfmetrics.registerFont(TTFont(alias, path, subfontIndex=0))
        else:
            pdfmetrics.registerFont(TTFont(alias, path))
    except Exception:
        from reportlab.pdfbase.cidfonts import UnicodeCIDFont
        pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
        pdfmetrics.registerFont(TTFont(alias, fm.findfont(fm.FontProperties(family="sans-serif"))))


register_cjk("MSYH", "Microsoft YaHei")
register_cjk("SIMHEI", "SimHei")
styles = getSampleStyleSheet()
cn = ParagraphStyle("cn", parent=styles["BodyText"], fontName="MSYH", fontSize=10.5,
                    leading=17, alignment=TA_JUSTIFY, spaceAfter=6, firstLineIndent=21)
h1 = ParagraphStyle("h1", parent=styles["Heading1"], fontName="SIMHEI", fontSize=15,
                    leading=22, spaceAfter=10, textColor=colors.HexColor("#1F4E79"))
cap = ParagraphStyle("cap", parent=cn, fontName="MSYH", fontSize=8.5, leading=13,
                     alignment=TA_CENTER, firstLineIndent=0, textColor=colors.HexColor("#555555"))
covt = ParagraphStyle("covt", fontName="SIMHEI", fontSize=24, leading=36, alignment=TA_CENTER)
covs = ParagraphStyle("covs", fontName="MSYH", fontSize=12, leading=22, alignment=TA_CENTER)
tbls = ParagraphStyle("tbl", fontName="MSYH", fontSize=7.5, leading=10)

pdf_path = OUT / f"{FNAME}.pdf"
docp = BaseDocTemplate(str(pdf_path), pagesize=A4, leftMargin=22 * mm, rightMargin=22 * mm,
                       topMargin=20 * mm, bottomMargin=18 * mm, title=TITLE, author="王汐冰 202364116")
frame = Frame(docp.leftMargin, docp.bottomMargin, docp.width, docp.height, id="main")

def footer(canvas, d):
    canvas.saveState()
    canvas.setFont("MSYH", 8)
    canvas.setFillColor(colors.HexColor("#777777"))
    canvas.drawString(22 * mm, 10 * mm, "202364116-王汐冰｜企业数据资产目录与质量巡检助手")
    canvas.drawRightString(A4[0] - 22 * mm, 10 * mm, f"第 {d.page} 页")
    canvas.restoreState()

docp.addPageTemplates([PageTemplate(id="all", frames=[frame], onPage=footer)])

def esc(x: str) -> str:
    return str(x).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

story = [Spacer(1, 55 * mm), Paragraph(TITLE, covt), Spacer(1, 12 * mm),
         Paragraph("《人工智能工具应用实践》期末大作业", covs), Spacer(1, 8 * mm),
         Paragraph("学号：202364116　姓名：王汐冰", covs),
         Paragraph("班级：23级大数据（数据管理方向）班", covs),
         Paragraph("日期：2026年12月7日", covs), PageBreak()]

for si, s in enumerate(sections):
    story.append(Paragraph(esc(s["title"]), h1))
    for b in s["blocks"]:
        if b["type"] == "p":
            story.append(Paragraph(esc(b["text"]), cn))
        elif b["type"] == "tbl":
            data = [[Paragraph(esc(x), tbls) for x in b["header"]]] + \
                   [[Paragraph(esc(x), tbls) for x in row] for row in b["rows"]]
            tb = Table(data, repeatRows=1, hAlign="CENTER")
            tb.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#B8C4D9")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F6FC")]),
                ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]))
            story.append(tb); story.append(Spacer(1, 5 * mm))
        elif b["type"] == "img":
            from PIL import Image as PILImage
            iw, ih = PILImage.open(b["path"]).size
            w = 165 * mm
            story.append(Image(b["path"], width=w, height=w * ih / iw))
            story.append(Paragraph(esc(b["caption"]), cap))

docp.build(story)

# ---------------------------------------------------------------- 一页纸摘要
summary_pdf = OUT / "一页纸摘要.pdf"

def onepage(canvas, d):
    canvas.saveState(); canvas.setFont("SIMHEI", 17)
    canvas.drawString(18 * mm, A4[1] - 20 * mm, "一页纸摘要｜企业数据资产目录与质量巡检助手")
    canvas.setFont("MSYH", 9); canvas.setFillColor(colors.HexColor("#555555"))
    canvas.drawString(18 * mm, A4[1] - 27 * mm, "202364116 王汐冰　基准日2026-12-01　数据为模拟脱敏，仅用于课程分析")
    canvas.restoreState()

d1 = BaseDocTemplate(str(summary_pdf), pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm,
                     topMargin=34 * mm, bottomMargin=16 * mm)
f1 = Frame(d1.leftMargin, d1.bottomMargin, d1.width, d1.height, id="one")
d1.addPageTemplates([PageTemplate(id="one", frames=[f1], onPage=onepage)])
small = ParagraphStyle("small", fontName="MSYH", fontSize=9.5, leading=15, spaceAfter=4)
head = ParagraphStyle("head", fontName="SIMHEI", fontSize=11.5, leading=17, spaceBefore=6,
                      textColor=colors.HexColor("#1F4E79"))
s1 = [
    Paragraph("问题", head),
    Paragraph("三张业务表字段命名、日期格式、渠道取值与必填约束不统一；沟通记录中至少5处说法与源数据不符。业务方每月手工对数，缺少可复用的数据字典与巡检工具。", small),
    Paragraph("方法", head),
    Paragraph("按种子20261015抽40行订单逐行判断六类问题，并补定位3行；设计14条规则（v2增至17条）覆盖六维；质量分=100−100×各规则命中率×严重度权重的均值，六维加权；对单一维度做±10个百分点敏感性分析。", small),
    Paragraph("关键发现", head),
    Paragraph(f"订单25,997行、客户2,500行、商品400行；订单号仅18,000个，完全重复500行；成本空值1,327行（5.1044%），客户编号空值1,020行+非空孤儿277行；日期非标准792行、金额勾稽差异541行、时间倒挂282行、未来日期195行；渠道7种写法映射后4种。v1质量分{Q['v1']}，v2为{Q['v2']}（检查范围扩大所致）。人工台账六类检出率100%，漏报0、误报0。", small),
    Paragraph("建议（按影响排序）", head),
    Paragraph("①补齐成本金额：覆盖1,327行、实付4,598,897.62元，覆盖率可由94.90%升至100%；②主键去重：删除250组重复可避免虚增886,540.03元；③渠道与日期标准化：影响1,073行与792行，费用约3人日。", small),
    Paragraph("限制", head),
    Paragraph("含税口径与报表过滤规则属业务声明，源数据无法反证，已标待确认；成本空值未填0；工具为单机离线，不做权限与实时调度；视频采用本人分段录音配音。", small),
]
d1.build(s1)

print("生成：", docx_path.name, pdf_path.name, summary_pdf.name, "正文中文字符", cn_chars)
