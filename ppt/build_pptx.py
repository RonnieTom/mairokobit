#!/usr/bin/env python3
"""
SeatBoard PPTX
顺序对齐作业视频五段：
1 情景交代 → 2 实物解释 → 3 叠加视觉辅助 → 4 Micro:bit编码及解释 → 5 实物演示
主色：白 / 浅蓝 / 少量黑；有图页左文右图；不含评分规则。
"""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "site" / "assets"
OUT = ROOT / "ppt" / "SeatBoard_小巴剩餘座位監測.pptx"
OUT_EN = ROOT / "ppt" / "SeatBoard.pptx"

# 主色调：白 + 浅蓝 + 少量黑色
BG = RGBColor(0xFF, 0xFF, 0xFF)
PANEL = RGBColor(0xEE, 0xF6, 0xFC)
PANEL2 = RGBColor(0xD7, 0xEB, 0xF8)
BLACK = RGBColor(0x14, 0x18, 0x1F)
BLUE = RGBColor(0x3A, 0x8F, 0xD0)
BLUE_DEEP = RGBColor(0x1F, 0x6F, 0xB2)
BODY = RGBColor(0x3A, 0x45, 0x55)
DIM = RGBColor(0x6B, 0x7A, 0x8C)
LINE = RGBColor(0xB7, 0xD4, 0xEA)

TOTAL = 16


def set_run(run, size=18, bold=False, color=BLACK, font="Calibri"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font


def add_text(slide, left, top, width, height, text, *, size=18, bold=False, color=BLACK, font="Calibri", align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(6)
        run = p.add_run()
        run.text = line
        set_run(run, size=size, bold=bold, color=color, font=font)
    return box


def paint_bg(slide):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = BG


def rect(slide, left, top, width, height, fill=PANEL, line=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
        shape.line.width = Pt(1)
    return shape


def accent(slide, left, top, width=Inches(0.45), height=Inches(0.07)):
    return rect(slide, left, top, width, height, fill=BLUE)


def header(slide, section, title):
    accent(slide, Inches(0.65), Inches(0.42))
    add_text(slide, Inches(1.25), Inches(0.32), Inches(11), Inches(0.32), section, size=13, bold=True, color=BLUE)
    add_text(slide, Inches(0.65), Inches(0.75), Inches(12.0), Inches(0.7), title, size=30, bold=True, color=BLACK, font="Georgia")


def footer(slide, page):
    add_text(slide, Inches(0.65), Inches(7.08), Inches(6), Inches(0.28), f"{page} / {TOTAL}", size=11, color=DIM)
    add_text(slide, Inches(7.5), Inches(7.08), Inches(5.2), Inches(0.28), "SeatBoard · 小巴剩餘座位監測", size=11, color=DIM, align=PP_ALIGN.RIGHT)


def bullets(slide, left, top, width, height, items, *, size=16):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(10)
        run = p.add_run()
        run.text = f"•  {item}"
        set_run(run, size=size, color=BODY)
    return box


def numbered(slide, left, top, width, height, items, *, size=15):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(12)
        run = p.add_run()
        run.text = f"{i + 1}.  {item}"
        set_run(run, size=size, color=BODY)
    return box


def add_table(slide, data, left, top, width, height, col_widths=None):
    rows, cols = len(data), len(data[0])
    shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    table = shape.table
    if col_widths:
        for i, w in enumerate(col_widths):
            table.columns[i].width = w
    for r in range(rows):
        for c in range(cols):
            cell = table.cell(r, c)
            cell.text = data[r][c]
            cell.fill.solid()
            cell.fill.fore_color.rgb = PANEL2 if r == 0 else PANEL
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.1)
            cell.margin_right = Inches(0.1)
            cell.margin_top = Inches(0.06)
            cell.margin_bottom = Inches(0.06)
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    set_run(run, size=13 if r else 12, bold=(r == 0 or c == 0), color=BLUE_DEEP if r == 0 else BLACK)
    return shape


def fit_picture(slide, path, left, top, max_w, max_h):
    from PIL import Image

    path = Path(path)
    if not path.exists():
        return None
    with Image.open(path) as im:
        iw, ih = im.size
    aspect = iw / float(ih)
    box_left, box_top = float(left.inches), float(top.inches)
    box_w, box_h = float(max_w.inches), float(max_h.inches)
    if aspect >= (box_w / box_h):
        w, h = box_w, box_w / aspect
    else:
        h, w = box_h, box_h * aspect
    x = box_left + (box_w - w) / 2.0
    y = box_top + (box_h - h) / 2.0
    return slide.shapes.add_picture(str(path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def left_right(slide, page, section, title, left_items, image_path, *, lead=None, as_numbered=False):
    paint_bg(slide)
    header(slide, section, title)
    if lead:
        add_text(slide, Inches(0.65), Inches(1.55), Inches(6.0), Inches(0.7), lead, size=14, color=BODY)
    content_top = Inches(2.35) if lead else Inches(1.7)
    content_height = Inches(4.4) if lead else Inches(5.0)
    if as_numbered:
        numbered(slide, Inches(0.65), content_top, Inches(6.0), content_height, left_items, size=15)
    else:
        bullets(slide, Inches(0.65), content_top, Inches(6.0), content_height, left_items, size=16)
    rect(slide, Inches(6.95), Inches(1.55), Inches(5.75), Inches(5.2), fill=PANEL, line=LINE)
    fit_picture(slide, image_path, Inches(7.1), Inches(1.7), Inches(5.45), Inches(4.9))
    footer(slide, page)


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ========== 1 封面 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    rect(s, Inches(0), Inches(0), Inches(0.18), Inches(7.5), fill=BLUE)
    rect(s, Inches(8.9), Inches(0), Inches(4.433), Inches(7.5), fill=PANEL)
    add_text(s, Inches(0.85), Inches(1.6), Inches(7.5), Inches(0.35), "MICRO:BIT 專題 · VIDEO 五段結構", size=14, bold=True, color=BLUE)
    add_text(s, Inches(0.85), Inches(2.15), Inches(7.6), Inches(1.3), "小巴剩餘座位監測", size=42, bold=True, color=BLACK, font="Georgia")
    add_text(s, Inches(0.85), Inches(3.7), Inches(7.3), Inches(1.2), "情景交代 → 實物解釋 → 視覺輔助\n編碼解釋 → 實物演示", size=18, color=BODY)
    add_text(s, Inches(9.25), Inches(2.4), Inches(3.8), Inches(0.35), "剩餘座位", size=14, bold=True, color=DIM)
    add_text(s, Inches(9.25), Inches(2.9), Inches(3.8), Inches(1.0), "08", size=72, bold=True, color=BLUE_DEEP, font="Consolas")
    add_text(s, Inches(9.25), Inches(4.3), Inches(3.8), Inches(1.3), "最大 8 座\n閾值 500\nP0 / P1", size=16, color=BODY)
    footer(s, 1)

    # ========== 2 目录：严格五段 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "目錄", "按 Video 五段順序展開")
    rows = [
        ["順序", "段落", "本簡報頁碼", "要交代什麼"],
        ["1", "情景交代", "03–05", "建議情景：小巴空位難點算"],
        ["2", "實物解釋", "06–08", "Micro:bit 與傳感器概念實物"],
        ["3", "疊加視覺輔助", "09–10", "字幕、Highlight 怎麼用"],
        ["4", "Micro:bit 編碼及解釋", "11–14", "CAP 圖 + if / looping 技術"],
        ["5", "利用實物演示", "15–16", "上電、坐下、離開、重置"],
    ]
    add_table(s, rows, Inches(0.65), Inches(1.75), Inches(12.0), Inches(4.8), [Inches(1.1), Inches(3.2), Inches(2.2), Inches(5.5)])
    footer(s, 2)

    # ========== 3-5 情景交代 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "1｜情景交代", "建議情景：小巴與車站")
    add_text(s, Inches(0.65), Inches(1.55), Inches(12), Inches(0.5), "文字版情景交代（Video 也可用畫面表演同一故事）", size=15, color=BODY)
    cards = [
        ("地點", "小巴車廂\n車站／路邊候車處"),
        ("人物", "司機\n候車乘客"),
        ("目標", "一眼看到剩餘座位\n減少猜測與等待"),
    ]
    x = 0.65
    for t, b in cards:
        rect(s, Inches(x), Inches(2.3), Inches(3.95), Inches(3.9), fill=PANEL, line=LINE)
        accent(s, Inches(x + 0.25), Inches(2.55))
        add_text(s, Inches(x + 0.25), Inches(2.85), Inches(3.4), Inches(0.5), t, size=20, bold=True, color=BLUE_DEEP, font="Georgia")
        add_text(s, Inches(x + 0.25), Inches(3.6), Inches(3.4), Inches(2.2), b, size=16, color=BODY)
        x += 4.15
    footer(s, 3)

    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "1｜情景交代", "痛點：為什麼需要這個系統？")
    pains = [
        ("盲猜空位", "司機與乘客只能憑感覺估計，容易出錯。"),
        ("手動點算慢", "開車前後數座位，耗時又分心。"),
        ("滿載才發現", "到車門才知道沒位，轉乘時機已過。"),
    ]
    x = 0.65
    for title, body in pains:
        rect(s, Inches(x), Inches(1.85), Inches(3.95), Inches(4.4), fill=PANEL, line=LINE)
        add_text(s, Inches(x + 0.3), Inches(2.3), Inches(3.3), Inches(0.7), title, size=22, bold=True, color=BLACK, font="Georgia")
        add_text(s, Inches(x + 0.3), Inches(3.3), Inches(3.3), Inches(2.2), body, size=16, color=BODY)
        x += 4.15
    footer(s, 4)

    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "1｜情景交代", "建議解難方向")
    add_text(s, Inches(0.65), Inches(1.55), Inches(12), Inches(0.5), "用座位壓力感知，把「有沒有人」變成剩餘座位數。", size=16, color=BODY)
    rows = [
        ["步驟", "做法"],
        ["1", "每個座椅下方安裝壓力傳感器"],
        ["2", "有人坐下 → 剩餘座位 −1"],
        ["3", "離開並確認穩定後 → 剩餘座位 +1"],
        ["4", "司機側、車門側同步顯示剩餘座位"],
    ]
    add_table(s, rows, Inches(0.65), Inches(2.25), Inches(12.0), Inches(4.2), [Inches(1.4), Inches(10.6)])
    footer(s, 5)

    # ========== 6-8 实物解释 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "2｜實物解釋", "課堂原型用到哪些實物？")
    add_text(s, Inches(0.65), Inches(1.55), Inches(12), Inches(0.5), "Video 這段要拿出 Micro:bit 與傳感器，講清楚每樣東西負責什麼。", size=15, color=BODY)
    rows = [
        ["實物", "概念解釋"],
        ["micro:bit", "主控：讀傳感器、算座位、顯示數字、播提示音"],
        ["壓力傳感器", "裝在座位概念位置；壓力變大 = 可能有人坐下"],
        ["P0 接線", "傳感器接到 P0，讀取 0–1023 的類比值"],
        ["P1 指示燈", "有人時亮、無人時滅，表示當前占用"],
        ["按鈕 A / B", "沒有反覆實坐時，用來手動模擬坐下與離開"],
    ]
    add_table(s, rows, Inches(0.65), Inches(2.2), Inches(12.0), Inches(4.5), [Inches(3.2), Inches(8.8)])
    footer(s, 6)

    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "2｜實物解釋", "P0 壓力傳感器怎麼理解？")
    rect(s, Inches(0.65), Inches(1.75), Inches(5.9), Inches(4.6), fill=PANEL, line=LINE)
    accent(s, Inches(0.95), Inches(2.05))
    add_text(s, Inches(0.95), Inches(2.3), Inches(5.3), Inches(0.45), "讀到的是數字", size=20, bold=True, color=BLUE_DEEP, font="Georgia")
    add_text(s, Inches(0.95), Inches(3.0), Inches(5.3), Inches(2.8), "analogReadPin(P0)\n回傳 0–1023\n\n數值越大 → 壓力通常越大\n超過閾值 500 → 判定「有人」", size=16, color=BODY)
    rect(s, Inches(6.8), Inches(1.75), Inches(5.9), Inches(4.6), fill=PANEL, line=LINE)
    accent(s, Inches(7.1), Inches(2.05))
    add_text(s, Inches(7.1), Inches(2.3), Inches(5.3), Inches(0.45), "現場怎麼調", size=20, bold=True, color=BLUE_DEEP, font="Georgia")
    add_text(s, Inches(7.1), Inches(3.0), Inches(5.3), Inches(2.8), "太容易誤觸 → 閾值調高\n不容易觸發 → 閾值調低\n\n本原型預設：500\n最大座位數：8", size=16, color=BODY)
    footer(s, 7)

    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "2｜實物解釋", "P1 指示燈與按鈕的作用")
    cards = [
        ("P1 指示燈", "有人：輸出 1（亮）\n無人：輸出 0（滅）\n\n讓占用狀態除了數字\n也能用燈號看見"),
        ("按鈕 A", "模擬有人坐下\n剩餘座位 −1\n播坐下提示音"),
        ("按鈕 B / A+B", "B：模擬離開，座位 +1\nA+B：重置回滿座\n並清空上次狀態"),
    ]
    x = 0.65
    for t, b in cards:
        rect(s, Inches(x), Inches(1.75), Inches(3.95), Inches(4.6), fill=PANEL, line=LINE)
        accent(s, Inches(x + 0.25), Inches(2.05))
        add_text(s, Inches(x + 0.25), Inches(2.3), Inches(3.4), Inches(0.55), t, size=18, bold=True, color=BLUE_DEEP, font="Georgia")
        add_text(s, Inches(x + 0.25), Inches(3.1), Inches(3.4), Inches(2.8), b, size=15, color=BODY)
        x += 4.15
    footer(s, 8)

    # ========== 9-10 叠加视觉辅助 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "3｜疊加視覺輔助工具", "Video 建議加什麼字幕／Highlight")
    add_text(s, Inches(0.65), Inches(1.55), Inches(12), Inches(0.5), "這段不是新功能，而是告訴你影片怎麼疊字幕與重點標示。", size=15, color=BODY)
    rows = [
        ["工具", "建議用法"],
        ["段落字幕", "左下角標：①情景 ②實物 ③編碼 ④演示"],
        ["名詞 Highlight", "標出 P0、P1、閾值 500、剩餘座位"],
        ["箭頭／框選", "指向傳感器、指示燈、按鈕、點陣數字"],
        ["步驟編號", "主循環六步用 1–6 編號疊在畫面"],
        ["對比字卡", "「一直坐著不會一直 −1」→ 強調邊沿檢測"],
    ]
    add_table(s, rows, Inches(0.65), Inches(2.2), Inches(12.0), Inches(4.4), [Inches(3.0), Inches(9.0)])
    footer(s, 9)

    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "3｜疊加視覺輔助工具", "建議字幕模板（可直接套用）")
    templates = [
        ("情景段", "「小巴空位難點算，司機和乘客都在猜。」"),
        ("實物段", "「P0 讀壓力，P1 顯示有沒有人，按鈕用來演示。」"),
        ("編碼段", "「用 if 判斷邊沿，用 forever 持續監測。」"),
        ("演示段", "「上電顯示 8 → 坐下 −1 → 離開 +1 → A+B 重置。」"),
    ]
    y = 1.7
    for t, b in templates:
        rect(s, Inches(0.65), Inches(y), Inches(12.0), Inches(1.15), fill=PANEL, line=LINE)
        add_text(s, Inches(0.95), Inches(y + 0.3), Inches(2.2), Inches(0.5), t, size=16, bold=True, color=BLUE_DEEP)
        add_text(s, Inches(3.3), Inches(y + 0.3), Inches(9.0), Inches(0.55), b, size=16, color=BODY)
        y += 1.25
    footer(s, 10)

    # ========== 11-14 编码及解释 ==========
    left_right(
        prs.slides.add_slide(blank),
        11,
        "4｜Micro:bit 編碼及解釋",
        "初始化（CAP 圖 + 解釋）",
        [
            "現在有人 = false",
            "最大座位數 = 8",
            "剩餘座位 = 最大座位數",
            "壓力閾值 = 500",
            "點陣顯示初始座位數",
            "技術：變數設定",
        ],
        ASSETS / "code-init-hq.png",
        lead="CAP 完成品圖在右側；左側解釋開機預設值怎麼設。",
    )

    left_right(
        prs.slides.add_slide(blank),
        12,
        "4｜Micro:bit 編碼及解釋",
        "按鈕事件（CAP 圖 + 解釋）",
        [
            "A：模擬坐下，座位 −1",
            "B：模擬離開，座位 +1",
            "A+B：重置滿座",
            "有邊界保護，避免 <0 或超上限",
            "技術：事件處理 + if",
        ],
        ASSETS / "code-buttons-hq.png",
        lead="演示不方便反覆實坐時，用按鈕代替壓力變化。",
    )

    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "4｜Micro:bit 編碼及解釋", "主循環核心：邊沿檢測")
    add_text(s, Inches(0.65), Inches(1.55), Inches(12), Inches(0.55), "為什麼不能「有人就一直 −1」？因為人坐著不動也會被扣光。", size=15, color=BODY)
    rect(s, Inches(0.65), Inches(2.3), Inches(5.9), Inches(4.0), fill=PANEL, line=LINE)
    add_text(s, Inches(0.95), Inches(2.6), Inches(5.3), Inches(0.5), "上升沿 = 剛坐下", size=18, bold=True, color=BLUE_DEEP, font="Georgia")
    add_text(s, Inches(0.95), Inches(3.3), Inches(5.3), Inches(2.5), "上次沒人，現在有人\n→ 座位 −1\n→ 播坐下提示音\n\n技術：if + 布林比較", size=16, color=BODY)
    rect(s, Inches(6.8), Inches(2.3), Inches(5.9), Inches(4.0), fill=PANEL, line=LINE)
    add_text(s, Inches(7.1), Inches(2.6), Inches(5.3), Inches(0.5), "下降沿 = 剛離開", size=18, bold=True, color=BLUE_DEEP, font="Georgia")
    add_text(s, Inches(7.1), Inches(3.3), Inches(5.3), Inches(2.5), "上次有人，現在沒人\n→ 座位 +1\n→ 播離開提示音\n\n技術：if + 狀態記憶", size=16, color=BODY)
    footer(s, 13)

    left_right(
        prs.slides.add_slide(blank),
        14,
        "4｜Micro:bit 編碼及解釋",
        "forever 主循環（CAP 圖 + 技術）",
        [
            "讀 P0，和閾值比",
            "if 剛坐下 → 座位 −1",
            "if 剛離開 → 座位 +1",
            "記住「上次有人」",
            "寫入 P1 指示燈",
            "pause 200ms",
            "技術：Looping + if",
        ],
        ASSETS / "code-loop-hq.png",
        lead="右側 CAP 圖對應左側 1–6 步；重點技術是 forever 與 if。",
        as_numbered=True,
    )

    # ========== 15-16 实物演示 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "5｜利用實物演示", "Video 演示操作順序")
    add_text(s, Inches(0.65), Inches(1.55), Inches(12), Inches(0.45), "這段要真的操作 Micro:bit／傳感器／按鈕，讓觀眾看到結果。", size=15, color=BODY)
    rows = [
        ["步驟", "操作", "預期結果"],
        ["1", "上電", "點陣顯示 8"],
        ["2", "按 A，或對 P0 施壓", "座位減少，坐下提示音"],
        ["3", "按 B，或放開壓力", "座位增加，離開提示音"],
        ["4", "看 P1 指示燈", "有人亮、無人滅"],
        ["5", "同時按 A+B", "重置回滿座"],
    ]
    add_table(s, rows, Inches(0.65), Inches(2.15), Inches(12.0), Inches(4.5), [Inches(1.2), Inches(5.0), Inches(5.8)])
    footer(s, 15)

    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "5｜利用實物演示", "演示收束：三句話講完")
    lines = [
        ("情景", "小巴空位難點算，需要即時剩餘座位。"),
        ("方法", "壓力傳感器 + 邊沿檢測（if / forever）。"),
        ("演示", "上電 → 坐下/離開 → 燈號變化 → 重置。"),
    ]
    y = 1.8
    for t, b in lines:
        rect(s, Inches(0.65), Inches(y), Inches(12.0), Inches(1.4), fill=PANEL, line=LINE)
        add_text(s, Inches(1.0), Inches(y + 0.4), Inches(2.2), Inches(0.5), t, size=20, bold=True, color=BLUE_DEEP, font="Georgia")
        add_text(s, Inches(3.5), Inches(y + 0.45), Inches(8.6), Inches(0.55), b, size=18, color=BODY)
        y += 1.55
    footer(s, 16)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    prs.save(OUT_EN)
    print(f"Wrote {OUT} and {OUT_EN} with {len(prs.slides)} slides")
    return len(prs.slides)


if __name__ == "__main__":
    build()
