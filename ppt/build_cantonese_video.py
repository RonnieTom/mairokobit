#!/usr/bin/env python3
"""
制作不超过 3 分钟的四段演示视频 + 香港粤语旁白。
顺序：1 情景交代 → 2 概念实物解释 → 3 Micro:bit 编码及解释 → 4 实物演示
不含评分规则。
"""

from __future__ import annotations

import asyncio
import subprocess
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "ppt" / "assets"
OUT_DIR = ROOT / "ppt" / "video_build"
OUT_MP4 = ROOT / "ppt" / "SeatBoard_粤语旁白演示_三分钟内.mp4"

W, H = 1920, 1080
BG = (248, 250, 252)
WHITE = (255, 255, 255)
NAVY = (30, 58, 95)
BLUE = (59, 130, 196)
SOFT = (232, 242, 251)
INK = (31, 41, 55)
MUTED = (100, 116, 139)
LINE = (203, 213, 225)

VOICES = [
    "zh-HK-HiuGaaiNeural",  # 香港粤语女声（优先）
    "zh-HK-HiuMaanNeural",
    "zh-HK-WanLungNeural",
]

# 粤语旁白（繁体，面向粤语 TTS）
PARTS = [
    {
        "id": "01_scenario",
        "label": "1｜情景交代",
        "title": "小巴剩餘座位監測",
        "points": [
            "地點：小巴車廂同車站候車處",
            "人物：司機同候車乘客",
            "痛點：嚴格載客限制下，大家要估位、數位",
            "後果：滿載先發現，容易錯過轉乘",
            "方案：座位壓力感應，同步顯示剩餘座位",
        ],
        "narration": (
            "各位好，今日介紹小巴剩餘座位監測。"
            "場景係小巴同車站，人物有司機同候車乘客。"
            "因為載客限制，大家成日要估位、數位，滿載先發現就容易錯過轉乘。"
            "方案係座位裝壓力傳感器：有人坐就減位，離開確認後就加返，"
            "司機同車門側同步顯示剩餘座位。"
        ),
        "image": None,
    },
    {
        "id": "02_hardware",
        "label": "2｜概念實物解釋",
        "title": "Micro:bit 同傳感器點樣分工",
        "points": [
            "micro:bit：主控、點陣顯示、提示音",
            "P0 壓力傳感器：讀 0–1023，超過 500 當有人",
            "P1 指示燈：有人亮、無人熄",
            "按鈕 A：模擬坐下；B：模擬離開",
            "A+B：重置返滿座",
        ],
        "narration": (
            "第二部分係概念實物解釋。"
            "課堂用精簡原型：主控係 micro:bit。"
            "P0 接壓力傳感器，讀數超過五百就當有人。"
            "P1 係指示燈，有人亮、冇人熄。"
            "按鈕 A 模擬坐下，B 模擬離開，A 加 B 重置系統。"
        ),
        "image": None,
    },
    {
        "id": "03_code",
        "label": "3｜Micro:bit 編碼及解釋",
        "title": "邊沿檢測：只喺狀態變化先改座位",
        "points": [
            "初始化：最大座位 8，閾值 500",
            "forever 持續讀 P0",
            "剛坐下：座位 −1，播提示音",
            "剛離開：座位 +1，播提示音",
            "技術：if 判斷 + forever 循環",
        ],
        "narration": (
            "第三部分係 Micro:bit 編碼解釋。"
            "開機設定最大座位八、閾值五百。"
            "主循環不停讀 P0，重點係邊沿檢測："
            "而家有人、上次冇人，就當剛坐下減一；"
            "而家冇人、上次有人，就當剛離開加一。"
            "用到 if 同 forever，避免坐住唔郁都一直扣位。"
        ),
        "image": "code-loop-hq.png",
    },
    {
        "id": "04_demo",
        "label": "4｜利用實物作解答演示",
        "title": "演示操作五步",
        "points": [
            "上電：點陣顯示 8",
            "按 A 或壓 P0：座位減少",
            "按 B 或放鬆壓力：座位增加",
            "觀察 P1：有人亮、無人熄",
            "A+B：重置返滿座",
        ],
        "narration": (
            "最後一部分係實物演示。"
            "上電顯示八；撳 A 或壓 P0，座位減少；"
            "撳 B 或放鬆壓力，座位增加；"
            "睇 P1 燈有人亮冇人熄；最後 A 加 B 重置。"
            "以上就係情景、實物、編碼同演示，多謝各位。"
        ),
        "image": "code-buttons-hq.png",
    },
]


def font(size: int):
    path = "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"
    return ImageFont.truetype(path, size=size)


def wrap(draw, text, fnt, max_w):
    lines = []
    for para in text.split("\n"):
        cur = ""
        for ch in para:
            trial = cur + ch
            if draw.textbbox((0, 0), trial, font=fnt)[2] <= max_w:
                cur = trial
            else:
                if cur:
                    lines.append(cur)
                cur = ch
        lines.append(cur)
    return lines


def draw_frame(part: dict) -> Image.Image:
    img = Image.new("RGB", (W, H), BG)
    draw = ImageDraw.Draw(img)
    draw.rectangle((0, 0, 18, H), fill=BLUE)

    f_label = font(28)
    f_title = font(54)
    f_body = font(34)
    f_sub = font(26)

    draw.text((70, 70), part["label"], font=f_label, fill=BLUE)
    # title
    y = 130
    for line in wrap(draw, part["title"], f_title, 1780):
        draw.text((70, y), line, font=f_title, fill=NAVY)
        y += 66
    draw.rectangle((70, y + 10, 220, y + 16), fill=BLUE)
    y += 50

    # points panel
    left_w = 900 if part["image"] else 1780
    panel = (60, y, 60 + left_w, 900)
    draw.rounded_rectangle(panel, radius=18, fill=WHITE, outline=LINE, width=2)
    py = y + 40
    for i, pt in enumerate(part["points"], 1):
        draw.text((95, py), f"{i:02d}", font=f_sub, fill=BLUE)
        for line in wrap(draw, pt, f_body, left_w - 160):
            draw.text((170, py), line, font=f_body, fill=INK)
            py += 48
        py += 18

    if part["image"]:
        path = ASSETS / part["image"]
        if path.exists():
            shot = Image.open(path).convert("RGB")
            box = (1040, 220, 1860, 900)
            draw.rounded_rectangle(box, radius=18, fill=WHITE, outline=LINE, width=2)
            max_w, max_h = 780, 640
            shot.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
            px = box[0] + (box[2] - box[0] - shot.width) // 2
            py2 = box[1] + (box[3] - box[1] - shot.height) // 2
            img.paste(shot, (px, py2))

    # bottom bar subtitle cue
    draw.rounded_rectangle((60, 940, 1860, 1030), radius=14, fill=SOFT)
    draw.text((90, 965), "粵語旁白講解中 · 總片長少於三分鐘", font=f_sub, fill=MUTED)
    return img


async def synth_voice(text: str, out_mp3: Path):
    import edge_tts

    last_err = None
    for voice in VOICES:
        for attempt in range(3):
            try:
                communicate = edge_tts.Communicate(text, voice, rate="-5%")
                await communicate.save(str(out_mp3))
                if out_mp3.exists() and out_mp3.stat().st_size > 1000:
                    print(f"  voice={voice} attempt={attempt + 1}")
                    return
            except Exception as e:
                last_err = e
                await asyncio.sleep(1.2 * (attempt + 1))
    raise RuntimeError(f"TTS failed: {last_err}")


def probe_duration(path: Path) -> float:
    cmd = [
        "ffprobe", "-v", "error",
        "-show_entries", "format=duration",
        "-of", "default=noprint_wrappers=1:nokey=1",
        str(path),
    ]
    out = subprocess.check_output(cmd, text=True).strip()
    return float(out)


def make_clip(image: Path, audio: Path, out: Path, duration: float):
    # 画面略长于旁白，方便呼吸
    dur = duration + 0.15
    cmd = [
        "ffmpeg", "-y",
        "-loop", "1", "-i", str(image),
        "-i", str(audio),
        "-c:v", "libx264", "-tune", "stillimage",
        "-c:a", "aac", "-b:a", "192k",
        "-pix_fmt", "yuv420p",
        "-shortest",
        "-t", f"{dur:.2f}",
        "-vf", f"scale={W}:{H}:force_original_aspect_ratio=decrease,pad={W}:{H}:(ow-iw)/2:(oh-ih)/2",
        "-r", "30",
        str(out),
    ]
    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def concat(clips: list[Path], out: Path):
    lst = OUT_DIR / "concat.txt"
    lst.write_text("".join(f"file '{c.resolve()}'\n" for c in clips))
    cmd = [
        "ffmpeg", "-y",
        "-f", "concat", "-safe", "0",
        "-i", str(lst),
        "-c:v", "libx264", "-c:a", "aac",
        "-pix_fmt", "yuv420p",
        "-movflags", "+faststart",
        str(out),
    ]
    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


async def main_async():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    clips = []
    total = 0.0

    for part in PARTS:
        print(f"building {part['id']} ...")
        frame = OUT_DIR / f"{part['id']}.png"
        audio = OUT_DIR / f"{part['id']}.mp3"
        clip = OUT_DIR / f"{part['id']}.mp4"

        draw_frame(part).save(frame, optimize=True)
        await synth_voice(part["narration"], audio)
        dur = probe_duration(audio)
        print(f"  narration {dur:.1f}s")
        make_clip(frame, audio, clip, dur)
        clips.append(clip)
        total += dur + 0.15

    print(f"raw total ~{total:.1f}s")
    if total > 179:
        print("WARNING: over 3 minutes target; consider shortening narration")

    concat(clips, OUT_MP4)
    final = probe_duration(OUT_MP4)
    print(f"Wrote {OUT_MP4} ({final:.1f}s)")


def main():
    asyncio.run(main_async())


if __name__ == "__main__":
    main()
