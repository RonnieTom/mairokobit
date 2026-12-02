#!/usr/bin/env python3
"""
Render a presentation video from slides 1–5 only (NO scoring rules / slide 6).
Output: ~under 3 minutes, with subtitle overlays for video assignment structure.
"""

from __future__ import annotations

import math
import subprocess
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "site" / "assets"
FRAMES = ROOT / "ppt" / "frames"
OUT = ROOT / "ppt" / "SeatBoard_演示視頻_不含評分規則.mp4"

W, H = 1920, 1080
INK = (11, 17, 23)
PANEL = (21, 32, 43)
SAND = (243, 231, 211)
AMBER = (255, 179, 71)
MINT = (142, 240, 200)
FOG = (201, 190, 168)
DIM = (120, 112, 98)
LINE = (42, 54, 66)


def font(size: int, mono=False):
    candidates = (
        [
            "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
            "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
        ]
        if mono
        else [
            "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
            "/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        ]
    )
    for path in candidates:
        if Path(path).exists():
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                continue
    return ImageFont.load_default()


def round_rect(draw, xy, radius, fill):
    draw.rounded_rectangle(xy, radius=radius, fill=fill)


def text_size(draw, text, fnt):
    bbox = draw.textbbox((0, 0), text, font=fnt)
    return bbox[2] - bbox[0], bbox[3] - bbox[1]


def wrap_text(draw, text, fnt, max_width):
    lines = []
    for paragraph in text.split("\n"):
        if not paragraph:
            lines.append("")
            continue
        current = ""
        for ch in paragraph:
            trial = current + ch
            if text_size(draw, trial, fnt)[0] <= max_width:
                current = trial
            else:
                if current:
                    lines.append(current)
                current = ch
        if current:
            lines.append(current)
    return lines


def draw_wrapped(draw, xy, text, fnt, fill, max_width, line_gap=8):
    x, y = xy
    for line in wrap_text(draw, text, fnt, max_width):
        draw.text((x, y), line, font=fnt, fill=fill)
        y += text_size(draw, line or " ", fnt)[1] + line_gap
    return y


def base_canvas():
    img = Image.new("RGB", (W, H), INK)
    draw = ImageDraw.Draw(img)
    # soft glows
    for i in range(18):
        alpha = 18 - i
        # approximate radial with circles
        pass
    draw.rectangle((0, 0, 14, H), fill=AMBER)
    return img, draw


def banner(draw, label):
    f = font(28)
    draw.rectangle((70, 48, 110, 58), fill=AMBER)
    draw.text((130, 40), label, font=f, fill=AMBER)


def subtitle_bar(draw, text):
    f = font(30)
    round_rect(draw, (80, H - 120, W - 80, H - 40), 18, (18, 26, 34))
    draw.text((110, H - 100), text, font=f, fill=SAND)


def fit_image(path, max_w, max_h):
    im = Image.open(path).convert("RGB")
    im.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
    return im


def slide_cover():
    img, draw = base_canvas()
    banner(draw, "01  ·  封面｜情景導入")
    draw.text((70, 160), "SeatBoard", font=font(42), fill=AMBER)
    draw.text((70, 230), "小巴剩餘座位監測", font=font(86), fill=SAND)
    draw_wrapped(
        draw,
        (70, 360),
        "用壓力傳感器與邊沿檢測，讓司機與候車乘客一眼看清還有多少空位。",
        font(36),
        FOG,
        980,
        line_gap=14,
    )
    round_rect(draw, (1180, 220, 1840, 760), 28, PANEL)
    draw.text((1240, 280), "剩餘座位 Remaining", font=font(28), fill=DIM)
    draw.text((1240, 360), "08", font=font(140, mono=True), fill=MINT)
    draw_wrapped(draw, (1240, 560), "原型：最大 8 座\n壓力閾值 500\nP0 傳感器 · P1 指示燈", font(32), FOG, 520, 12)
    subtitle_bar(draw, "視頻結構① 情景交代：小巴座位難點算，需要即時剩餘座位顯示")
    return img


def slide_scenario():
    img, draw = base_canvas()
    banner(draw, "02  ·  專案環境與情境")
    draw.text((70, 120), "小巴與車站：痛點與解難", font=font(64), fill=SAND)
    cards = [
        ("情境背景", "地點：小巴與車站\n人物：司機與乘客\n痛點：盲猜空位、手動點算耗時、滿載才發現，容易錯過轉乘。"),
        ("建議方案", "座椅下裝壓力傳感器\n坐下 → 剩餘座位 −1\n離開確認約 6 秒 → +1\n司機側與車門側同步顯示"),
        ("課堂原型", "因環境限制用 micro:bit\n單路壓力輸入 + 按鈕模擬\n完整示範邊沿檢測核心邏輯\n正式版可擴到約 18 座"),
    ]
    x = 70
    for title, body in cards:
        round_rect(draw, (x, 240, x + 560, 820), 24, PANEL)
        draw.rectangle((x + 28, 270, x + 68, 282), fill=AMBER)
        draw.text((x + 28, 300), title, font=font(36), fill=AMBER)
        draw_wrapped(draw, (x + 28, 370), body, font(30), FOG, 500, 12)
        x += 600
    subtitle_bar(draw, "視頻結構①→②：交代場景後，進入概念實物與編碼解釋")
    return img


def slide_hardware():
    img, draw = base_canvas()
    banner(draw, "03  ·  概念實物解釋")
    draw.text((70, 120), "課堂原型硬體怎麼接", font=font(64), fill=SAND)
    items = [
        ("micro:bit", "主控、點陣顯示剩餘座位、蜂鳴提示音"),
        ("P0", "壓力傳感器類比輸入（0–1023）"),
        ("P1", "佔用指示燈：有人亮、無人滅"),
        ("按鈕 A / B", "手動模擬坐下、離開；A+B 重置"),
    ]
    y = 240
    for title, body in items:
        round_rect(draw, (70, y, 1850, y + 130), 20, PANEL)
        draw.text((110, y + 35), title, font=font(36), fill=AMBER)
        draw.text((520, y + 40), body, font=font(34), fill=FOG)
        y += 150
    subtitle_bar(draw, "視頻結構② 概念實物解釋：傳感器、指示燈與按鈕對應關係")
    return img


def slide_with_shot(banner_text, title, lead, rows, shot_path, subtitle):
    img, draw = base_canvas()
    banner(draw, banner_text)
    draw.text((70, 110), title, font=font(54), fill=SAND)
    draw_wrapped(draw, (70, 190), lead, font(28), FOG, 900, 10)
    y = 300
    for left, right in rows:
        round_rect(draw, (70, y, 980, y + 78), 14, PANEL)
        draw.text((95, y + 20), left, font=font(26), fill=AMBER)
        draw.text((360, y + 20), right, font=font(26), fill=SAND)
        y += 90
    if Path(shot_path).exists():
        shot = fit_image(shot_path, 820, 700)
        # panel behind
        px, py = 1040, 220
        round_rect(draw, (px - 16, py - 16, px + shot.width + 16, py + shot.height + 16), 18, PANEL)
        img.paste(shot, (px, py))
    subtitle_bar(draw, subtitle)
    return img


def slide_init():
    return slide_with_shot(
        "04  ·  Micro:bit 編碼｜初始化",
        "開機先設定預設值",
        "上電顯示 8 = 系統就緒。壓力 > 500 才算有人；可依傳感器靈敏度調整閾值。",
        [
            ("現在有人", "false（預設沒人）"),
            ("最大座位數", "8"),
            ("剩餘座位", "= 最大座位數"),
            ("壓力閾值", "500（0–1023）"),
            ("顯示", "點陣顯示初始座位數"),
        ],
        ASSETS / "code-init-hq.png",
        "視頻結構③ 編碼解釋：on start 初始化變數與閾值",
    )


def slide_buttons():
    return slide_with_shot(
        "05  ·  Micro:bit 編碼｜按鈕調試",
        "用按鍵模擬坐下 / 離開",
        "不好反覆實坐時：A 坐下、B 離開、A+B 重置；並有邊界保護。",
        [
            ("按鈕 A", "座位 −1，播坐下音（需 >0）"),
            ("按鈕 B", "座位 +1，播離開音（需 < 最大）"),
            ("按鈕 A+B", "重置滿座並清空狀態"),
            ("技術點", "if 條件判斷 + 事件處理"),
        ],
        ASSETS / "code-buttons-hq.png",
        "視頻結構③ 編碼解釋：按鈕事件與邊界保護（if）",
    )


def slide_loop():
    return slide_with_shot(
        "06  ·  Micro:bit 編碼｜主循環",
        "邊沿檢測：只在狀態變化時改座位",
        "forever 循環讀 P0，比較現在/上次狀態，抓剛坐下與剛離開。",
        [
            ("1 讀取", "P0 > 閾值 → 現在有人"),
            ("2 上升沿", "剛坐下 → 座位 −1 + 提示音"),
            ("3 下降沿", "剛離開 → 座位 +1 + 提示音"),
            ("4 記憶", "上次有人 = 現在有人"),
            ("5–6", "P1 指示燈 + pause 200ms"),
        ],
        ASSETS / "code-loop-hq.png",
        "視頻結構③ 編碼解釋：forever + if 邊沿檢測（核心）",
    )


def slide_demo_close():
    img, draw = base_canvas()
    banner(draw, "07  ·  實物演示對照")
    draw.text((70, 140), "演示時你可以這樣操作", font=font(64), fill=SAND)
    steps = [
        "1. 上電：點陣顯示 8，表示滿座可用",
        "2. 按 A 或對 P0 施壓：座位減少，聽到坐下提示音",
        "3. 按 B 或放開壓力：座位增加，聽到離開提示音",
        "4. 觀察 P1 指示燈：有人亮、無人滅",
        "5. 同時按 A+B：系統重置回滿座",
    ]
    y = 260
    for line in steps:
        round_rect(draw, (70, y, 1850, y + 95), 18, PANEL)
        draw.text((110, y + 28), line, font=font(34), fill=SAND)
        y += 110
    subtitle_bar(draw, "視頻結構④ 實物演示：上電 → 坐下/離開 → 指示燈 → 重置")
    return img


def write_frames():
    FRAMES.mkdir(parents=True, exist_ok=True)
    # duration seconds per slide (total under 3 minutes)
    sequence = [
        ("01_cover", slide_cover, 12),
        ("02_scenario", slide_scenario, 22),
        ("03_hardware", slide_hardware, 18),
        ("04_init", slide_init, 20),
        ("05_buttons", slide_buttons, 20),
        ("06_loop", slide_loop, 28),
        ("07_demo", slide_demo_close, 22),
    ]
    manifest = []
    for name, fn, secs in sequence:
        path = FRAMES / f"{name}.png"
        fn().save(path, optimize=True)
        manifest.append((path, secs))
        print(f"frame {name} ({secs}s)")
    return manifest


def build_video(manifest):
    # Create concat file with durations via ffmpeg loop
    # Approach: for each image, generate a short clip then concat
    clips = []
    tmp = FRAMES / "clips"
    tmp.mkdir(exist_ok=True)
    for i, (img, secs) in enumerate(manifest):
        clip = tmp / f"clip_{i:02d}.mp4"
        cmd = [
            "ffmpeg", "-y",
            "-loop", "1",
            "-i", str(img),
            "-c:v", "libx264",
            "-t", str(secs),
            "-pix_fmt", "yuv420p",
            "-vf", f"scale={W}:{H}:force_original_aspect_ratio=decrease,pad={W}:{H}:(ow-iw)/2:(oh-ih)/2",
            "-r", "30",
            str(clip),
        ]
        subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        clips.append(clip)

    lst = FRAMES / "concat.txt"
    lst.write_text("".join(f"file '{c}'\n" for c in clips))
    cmd = [
        "ffmpeg", "-y",
        "-f", "concat",
        "-safe", "0",
        "-i", str(lst),
        "-c:v", "libx264",
        "-pix_fmt", "yuv420p",
        "-movflags", "+faststart",
        str(OUT),
    ]
    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    print(f"Wrote {OUT}")


def main():
    manifest = write_frames()
    total = sum(s for _, s in manifest)
    print(f"total duration target: {total}s")
    build_video(manifest)


if __name__ == "__main__":
    main()
