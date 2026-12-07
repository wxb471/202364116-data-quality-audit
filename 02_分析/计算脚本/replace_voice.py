#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
用本人录音替换演示视频配音，画面不变、音画自动对齐。

原理：视频原本就是 8 段独立画面 + 8 段独立旁白。本脚本读取你录的 8 段
     音频，按每段【实际时长】决定对应画面停留多久，再拼接成新 MP4。
     所以你念快念慢都不影响同步，也无需卡原版 3 分 32 秒的时间点。

使用步骤：
  1. 照 05_演示/本人配音/配音稿.md 分 8 段录音；
  2. 把 8 个音频文件命名为 01.mp3、02.mp3 … 08.mp3，
     放进 05_演示/本人配音/ 目录（wav/m4a/flac 也可，把后缀改对即可）；
  3. 运行：python 02_分析/计算脚本/replace_voice.py
  4. 生成 05_演示/演示视频_本人配音.mp4，检查满意后改名为 演示视频.mp4 即可。

说明：本脚本不改动任何现有文件；路径全部基于脚本位置解析，无硬编码绝对路径。
依赖：imageio-ffmpeg（提供 ffmpeg 可执行文件）。
"""

from pathlib import Path
import re
import subprocess
import sys

import imageio_ffmpeg

ROOT = Path(__file__).resolve().parents[2]
VOICE_DIR = ROOT / "05_演示" / "本人配音"
SLIDES = ROOT / "05_演示" / "slides"
OUT = ROOT / "05_演示" / "演示视频_本人配音.mp4"
COUNT = 8
GAP = 0.4  # 每段画面在语音结束后多停留的秒数，让切换不突兀

AUDIO_EXTS = (".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg")


def find_voice(i: int) -> Path | None:
    """按 01/1/第01段 等常见命名找到第 i 段录音。"""
    stem = f"{i:02d}"
    for ext in AUDIO_EXTS:
        for name in (stem + ext, str(i) + ext, f"第{stem}段{ext}", f"voice_{i}{ext}"):
            p = VOICE_DIR / name
            if p.exists():
                return p
    return None


def probe_duration(path: Path, ffmpeg: str) -> float:
    """用 ffmpeg 读取音频时长（秒），兼容 mp3/wav/m4a/flac。"""
    r = subprocess.run([ffmpeg, "-i", str(path)], capture_output=True, text=True)
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", r.stderr)
    if not m:
        raise ValueError(f"无法读取时长：{path.name}")
    return int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3))


def main() -> int:
    ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()
    if not VOICE_DIR.exists():
        print(f"缺少目录：{VOICE_DIR}")
        return 1

    voices: list[Path] = []
    for i in range(1, COUNT + 1):
        p = find_voice(i)
        if p is None:
            print(f"缺少第 {i} 段录音。请按 01.mp3 … 08.mp3 命名后放入：{VOICE_DIR}")
            return 1
        voices.append(p)

    durations = [probe_duration(p, ffmpeg) + GAP for p in voices]
    total = sum(durations)
    print("各段录音时长(秒)：", [round(x - GAP, 1) for x in durations])
    print(f"预计成片时长：{total:.1f} 秒（{int(total // 60)}分{int(total % 60)}秒）")

    slides: list[Path] = []
    for i in range(1, COUNT + 1):
        s = SLIDES / f"slide{i}.png"
        if not s.exists():
            print(f"缺少画面：{s}，请先运行 make_video.py 生成 slides。")
            return 1
        slides.append(s)

    # 视频：每段画面按对应录音时长显示；音频：8 段依次拼接
    cmd = [ffmpeg, "-y"]
    for d, s in zip(durations, slides):
        cmd += ["-loop", "1", "-framerate", "25", "-t", f"{d:.2f}", "-i", str(s)]
    for v in voices:
        cmd += ["-i", str(v)]

    parts = "".join(f"[{i}:v]" for i in range(COUNT)) + f"concat=n={COUNT}:v=1:a=0[v]"
    filt = parts + ";"
    # 统一采样率与声道，再顺序拼接，避免不同录音格式导致拼接失败
    for i in range(COUNT):
        filt += f"[{COUNT + i}:a]aresample=44100,aformat=sample_fmts=fltp:channel_layouts=stereo[a{i}];"
    filt += "".join(f"[a{i}]" for i in range(COUNT)) + f"concat=n={COUNT}:v=0:a=1[a]"

    cmd += ["-filter_complex", filt, "-map", "[v]", "-map", "[a]",
            "-c:v", "libx264", "-preset", "veryfast", "-crf", "23", "-pix_fmt", "yuv420p",
            "-c:a", "aac", "-b:a", "128k", "-t", f"{total:.2f}", str(OUT)]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0:
        print("合成失败：", r.stderr[-800:])
        return 1
    print(f"已生成：{OUT.relative_to(ROOT)}（{OUT.stat().st_size / 1024 / 1024:.2f} MB）")
    print("确认满意后，把它改名为 05_演示/演示视频.mp4 即可替换旧版（旧版建议先备份）。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
