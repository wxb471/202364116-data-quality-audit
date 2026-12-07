# -*- coding: utf-8 -*-
"""生成3—5分钟演示视频（真实运行截图 + 中文配音）。作者：王汐冰 202364116。"""
from __future__ import annotations

import asyncio
import subprocess
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pymupdf
from mutagen.mp3 import MP3
import edge_tts
import imageio_ffmpeg

ROOT = Path(__file__).resolve().parents[2]
SLIDES = ROOT / "05_演示" / "slides"
SLIDES.mkdir(parents=True, exist_ok=True)
TMP = ROOT / "02_分析" / "中间结果"
OUT = ROOT / "05_演示" / "演示视频.mp4"

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei"]
plt.rcParams["axes.unicode_minus"] = False

segments = [
    ("封面", ["题目A：企业数据资产目录与质量巡检助手", "王汐冰　202364116", "基准日 2026-12-01", "单文件离线应用 + 可复现脚本"],
     "各位老师好，我是王汐冰，学号202364116。今天演示的是题目A，企业数据资产目录与质量巡检助手。本次巡检基准日是2026年12月1日，所有数字都可以用仓库里的脚本重新算出来。", None),
    ("一、背景与目标", ["三套系统：CRM / 商品中心 / 交易系统", "业务口述与源数据不符：成本、渠道、主键", "目标：盘点资产 → 人工基准 → 规则巡检 → 变更响应", "不做：权限、实时调度、真实系统接入"],
     "云栖生活用品的客户、商品、订单分别来自三套系统，字段命名、日期格式和渠道写法都不统一。业务方说成本不会空、渠道只有三种、订单号就是主键，但我用源表一查，这三类说法都站不住。所以这次的目标很明确：先盘点资产，再做质量巡检，最后留下一个能离线复用的小工具。", None),
    ("二、资产盘点与粒度", ["商品 400 行｜客户 2,500 行｜订单 25,997 行", "order_id 仅 18,000 个唯一值 → 一单多行", "候选主键：order_id + line_no", "组合键重复 250 组 / 500 行，且全字段相同"],
     "三张初始表分别是商品四百行、客户两千五百行、订单两万五千九百九十七行。订单号只有一万八千个，说明一个订单会拆成多行，主键必须取订单号加行号。这个组合键重复了二百五十组、五百行，而且每一组都是完全一样的，属于重复导入，不是正常的多行订单。", None),
    ("三、人工基准：40+3 行", ["固定种子 sample(n=40, random_state=20261015)", "六类问题逐行判断 + 预期金额复算", "随机样本未命中重复/时间倒挂 → 全表补定位", "台账 43 行，六类检出率 100%，漏报 0、误报 0"],
     "第一步我按老师指定的随机种子，抽取四十行订单，逐行判断空值、重复、孤儿外键、格式不一致、金额异常和时间倒挂六类问题。因为重复行和时间倒挂的密度大约百分之一，随机样本恰好没抽中，我又在全表各补定位了一行，加上未来日期一行，一共四十三行。每行都算了单价乘数量乘以一减折扣率的预期金额，这张表就是手算稿截图。",
     str(ROOT / "06_过程" / "手算稿" / "手算稿截图.png")),
    ("四、14 条规则 / 六维覆盖", ["完整性：客户编号空 1,020｜成本空 1,327", "有效性：非标日期 792｜渠道非标 1,073", "一致性：金额勾稽差异 541 行", "参照完整性：孤儿客户 277｜孤儿商品 515", "及时性：时间倒挂 282｜未来日期 195"],
     "第二步把人工判据固化成十四条规则，覆盖完整性、唯一性、有效性、一致性、参照完整性和及时性。命中最多的是成本金额空值一千三百二十七行，渠道非标准写法一千零七十三行，客户编号空值一千零二十行。每条规则都保留证据行号，抽查时可以直接跳到源表那一行。", None),
    ("五、质量分与敏感性", ["v1 = 98.0296 分｜v2 = 97.6268 分", "六维权重 20/15/20/20/15/10", "单维 ±10 个百分点 → 最大变化 0.187 分", "结论对权重设定不敏感"],
     "质量分用六维加权，总分九十八点零三。我把单一维度权重上下调十个百分点做了敏感性，总分变化最大只有零点一八七分，说明结论对权重不敏感。这张图就是六个维度的得分对比，也可以看到变更前后哪些维度变了。",
     str(ROOT / "02_分析" / "图表" / "图1_按质量维度得分对比.png")),
    ("六、第三步变更响应", ["新增退款表 200 行：孤儿 15｜超额 10", "客户表 +2 字段：偏好渠道空值 898", "渠道映射后 R09 命中 1,073 → 0", "目录 3表31字段 → 4表39字段；规则 14 → 17"],
     "第三步收到变更单以后，我新增了退款表、客户表的两个字段和渠道映射规则。退款表里十五笔流水关联不到订单行，十笔退款金额超过实付金额；渠道映射以后，原来一千零七十三行的不规范写法归零，但这是口径统一，不是质量问题消失。总体分从九十八点零三降到九十七点六三，是因为检查范围从三张表扩大到四张表。", None),
    ("七、整改建议与复现", ["① 补齐成本：1,327 行 / 4,598,897.62 元", "② 主键去重：250 组 / 886,540.03 元虚增", "③ 渠道与日期标准化：1,073 + 792 行", "双击 HTML 登录；quality_audit.py 一键重跑"],
     "最后给三条整改建议：第一补齐成本，能覆盖一千三百二十七行、四百五十九万八千八百九十七元六角二分的实付金额；第二做主键唯一约束，可以避免八十八万六千五百四十元零三分的虚增；第三统一渠道和日期格式。工具是单文件网页，双击打开，输入学号和姓名就能登录。运行quality_audit.py可以一条命令重跑全部结果，谢谢大家。", None),
]


def render_slide(idx: int, title: str, bullets: list[str], image_path: str | None) -> Path:
    fig = plt.figure(figsize=(16, 9), dpi=100, facecolor="#F7F9FC")
    ax = fig.add_axes([0, 0, 1, 1]); ax.axis("off")
    ax.add_patch(plt.Rectangle((0, 0.86), 1, 0.14, transform=ax.transAxes,
                               facecolor="#1F4E79", edgecolor="none"))
    ax.text(0.045, 0.93, title, fontsize=25, color="white", weight="bold", transform=ax.transAxes)
    ax.text(0.955, 0.93, "202364116 · 王汐冰", fontsize=12, color="#CFE0F5",
            ha="right", transform=ax.transAxes)
    if image_path and Path(image_path).exists():
        # 有真实截图时只放截图，标题已说明该页主题，避免文字压图
        im = plt.imread(image_path)
        h, w = im.shape[:2]
        scale = min(0.86 / w, 0.70 / h)
        iw, ih = w * scale, h * scale
        ax.imshow(im, extent=[0.5 - iw / 2, 0.5 + iw / 2, 0.10, 0.10 + ih], aspect="auto")
    else:
        for j, b in enumerate(bullets):
            ax.text(0.075, 0.76 - j * 0.135, "●  " + b, fontsize=17, color="#1F2937",
                    transform=ax.transAxes, va="top")
    ax.text(0.045, 0.035, "《人工智能工具应用实践》期末大作业 · 数据为模拟脱敏，仅用于课程分析",
            fontsize=10, color="#6B7280", transform=ax.transAxes)
    p = SLIDES / f"slide{idx + 1}.png"
    fig.savefig(p, dpi=100, facecolor="#F7F9FC")
    plt.close(fig)
    return p


async def synth() -> list[Path]:
    paths = []
    for i, (_, _, text, _) in enumerate(segments):
        p = TMP / f"_voice_{i + 1}.mp3"
        await edge_tts.Communicate(text, "zh-CN-XiaoxiaoNeural", rate="+2%").save(str(p))
        paths.append(p)
    return paths


slide_paths = [render_slide(i, t, b, img) for i, (t, b, _, img) in enumerate(segments)]
voice_paths = asyncio.run(synth())
durations = [MP3(str(p)).info.length + 0.7 for p in voice_paths]
total = sum(durations)
print("各段时长：", [round(x, 1) for x in durations], "总时长", round(total, 1), "秒")

ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()
cmd = [ffmpeg, "-y"]
for d, p in zip(durations, slide_paths):
    cmd += ["-loop", "1", "-framerate", "25", "-t", f"{d:.2f}", "-i", str(p)]
n = len(slide_paths)
filter_parts = "".join(f"[{i}:v]" for i in range(n)) + f"concat=n={n}:v=1:a=0[v]"

# 先拼接音频
alist = TMP / "_audio_list.txt"
alist.write_text("".join(f"file '{p.name}'\n" for p in voice_paths), encoding="utf-8")
subprocess.run([ffmpeg, "-y", "-f", "concat", "-safe", "0", "-i", str(alist),
                "-c", "copy", str(TMP / "_voice_all.mp3")], check=True, capture_output=True)

cmd += ["-i", str(TMP / "_voice_all.mp3"), "-filter_complex", filter_parts,
        "-map", "[v]", "-map", f"{n}:a", "-c:v", "libx264", "-preset", "veryfast",
        "-crf", "23", "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", "128k",
        "-shortest", str(OUT)]
subprocess.run(cmd, check=True, capture_output=True)
print("生成视频：", OUT, "大小(MB)", round(OUT.stat().st_size / 1024 / 1024, 2))
