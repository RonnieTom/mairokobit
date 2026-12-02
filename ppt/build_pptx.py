#!/usr/bin/env python3
"""
SeatBoard PPTX — 清晰结构，有图页统一「左文右图」，不含评分规则。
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

# 主色调：白 + 浅蓝 + 少量黑色
INK = RGBColor(0xFF, 0xFF, 0xFF)       # 背景白
PANEL = RGBColor(0xEE, 0xF6, 0xFC)     # 浅蓝面板
PANEL2 = RGBColor(0xD7, 0xEB, 0xF8)    # 表格表头浅蓝
SAND = RGBColor(0x14, 0x18, 0x1F)      # 主文字（少量黑）
AMBER = RGBColor(0x3A, 0x8F, 0xD0)     # 强调浅蓝
MINT = RGBColor(0x1F, 0x6F, 0xB2)      # 数字/强强调蓝
FOG = RGBColor(0x3A, 0x45, 0x55)       # 正文灰黑
DIM = RGBColor(0x6B, 0x7A, 0x8C)       # 次要说明
LINE = RGBColor(0xB7, 0xD4, 0xEA)      # 浅蓝描边

TOTAL = 16


def set_run(run, size=18, bold=False, color=SAND, font="Calibri"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font


def add_text(slide, left, top, width, height, text, *, size=18, bold=False, color=SAND, font="Calibri", align=PP_ALIGN.LEFT):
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
    fill.fore_color.rgb = INK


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
    return rect(slide, left, top, width, height, fill=AMBER)


def header(slide, section, title):
    """统一页眉：章节标签 + 大标题"""
    accent(slide, Inches(0.65), Inches(0.42))
    add_text(slide, Inches(1.25), Inches(0.32), Inches(11), Inches(0.32), section, size=13, bold=True, color=AMBER)
    add_text(slide, Inches(0.65), Inches(0.75), Inches(12.0), Inches(0.7), title, size=30, bold=True, color=SAND, font="Georgia")


def footer(slide, page):
    add_text(slide, Inches(0.65), Inches(7.08), Inches(6), Inches(0.28), f"{page} / {TOTAL}", size=11, color=DIM)
    add_text(slide, Inches(8.5), Inches(7.08), Inches(4.2), Inches(0.28), "SeatBoard · 小巴剩餘座位監測", size=11, color=DIM, align=PP_ALIGN.RIGHT)


def bullets(slide, left, top, width, height, items, *, size=16):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(10)
        run = p.add_run()
        run.text = f"•  {item}"
        set_run(run, size=size, color=FOG)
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
        set_run(run, size=size, color=FOG)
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
                    set_run(run, size=13 if r else 12, bold=(r == 0 or c == 0), color=AMBER if r == 0 else SAND)
    return shape


def fit_picture(slide, path, left, top, max_w, max_h):
    """等比缩放图片，完整放入右图区域，不裁切。

    注意：python-pptx 的 Length 做加减除法会出错，统一用 float inches 计算。
    """
    from PIL import Image

    path = Path(path)
    if not path.exists():
        return None
    with Image.open(path) as im:
        iw, ih = im.size
    aspect = iw / float(ih)

    box_left = float(left.inches)
    box_top = float(top.inches)
    box_w = float(max_w.inches)
    box_h = float(max_h.inches)

    if aspect >= (box_w / box_h):
        w = box_w
        h = box_w / aspect
    else:
        h = box_h
        w = box_h * aspect

    x = box_left + (box_w - w) / 2.0
    y = box_top + (box_h - h) / 2.0
    return slide.shapes.add_picture(
        str(path),
        Inches(x),
        Inches(y),
        width=Inches(w),
        height=Inches(h),
    )


def left_right(slide, page, section, title, left_items, image_path, *, lead=None, as_numbered=False):
    """有图页统一模板：左边文字，右边图片。"""
    paint_bg(slide)
    header(slide, section, title)
    if lead:
        add_text(slide, Inches(0.65), Inches(1.55), Inches(6.0), Inches(0.7), lead, size=14, color=FOG)

    content_top = Inches(2.35) if lead else Inches(1.7)
    content_height = Inches(4.4) if lead else Inches(5.0)
    if as_numbered:
        numbered(slide, Inches(0.65), content_top, Inches(6.0), content_height, left_items, size=15)
    else:
        bullets(slide, Inches(0.65), content_top, Inches(6.0), content_height, left_items, size=16)

    # 右侧图片区
    rect(slide, Inches(6.95), Inches(1.55), Inches(5.75), Inches(5.2), fill=PANEL, line=LINE)
    fit_picture(slide, image_path, Inches(7.1), Inches(1.7), Inches(5.45), Inches(4.9))
    footer(slide, page)


def two_cards(slide, page, section, title, left_title, left_body, right_title, right_body, lead=None):
    paint_bg(slide)
    header(slide, section, title)
    if lead:
        add_text(slide, Inches(0.65), Inches(1.55), Inches(12), Inches(0.55), lead, size=14, color=FOG)
    y = 2.3 if lead else 1.75
    h = 4.3 if lead else 4.85
    for x, t, b in ((0.65, left_title, left_body), (6.95, right_title, right_body)):
        rect(slide, Inches(x), Inches(y), Inches(5.75), Inches(h), fill=PANEL, line=LINE)
        accent(slide, Inches(x + 0.25), Inches(y + 0.3))
        add_text(slide, Inches(x + 0.25), Inches(y + 0.5), Inches(5.2), Inches(0.45), t, size=18, bold=True, color=AMBER, font="Georgia")
        add_text(slide, Inches(x + 0.25), Inches(y + 1.15), Inches(5.2), Inches(h - 1.4), b, size=15, color=FOG)
    footer(slide, page)


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ========== 1 封面 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    rect(s, Inches(0), Inches(0), Inches(0.18), Inches(7.5), fill=AMBER)
    rect(s, Inches(8.9), Inches(0), Inches(4.433), Inches(7.5), fill=PANEL)
    add_text(s, Inches(0.85), Inches(1.8), Inches(7.5), Inches(0.4), "MICRO:BIT 專題原型", size=14, bold=True, color=AMBER)
    add_text(s, Inches(0.85), Inches(2.4), Inches(7.6), Inches(1.4), "小巴剩餘座位監測", size=44, bold=True, color=SAND, font="Georgia")
    add_text(s, Inches(0.85), Inches(4.1), Inches(7.3), Inches(0.9), "壓力傳感器 + 邊沿檢測\n讓司機與乘客一眼看到剩餘空位", size=18, color=FOG)
    add_text(s, Inches(9.25), Inches(2.5), Inches(3.8), Inches(0.35), "剩餘座位", size=14, bold=True, color=DIM)
    add_text(s, Inches(9.25), Inches(3.0), Inches(3.8), Inches(1.0), "08", size=72, bold=True, color=MINT, font="Consolas")
    add_text(s, Inches(9.25), Inches(4.4), Inches(3.8), Inches(1.2), "最大 8 座\n閾值 500\nP0 / P1", size=16, color=FOG)
    footer(s, 1)

    # ========== 2 目录 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "目錄", "簡報分成四段")
    parts = [
        ("一", "情境", "小巴場景、人物與痛點", "03–04"),
        ("二", "方案與硬體", "解難思路、正式版與課堂原型、接線", "05–08"),
        ("三", "程式說明", "初始化、按鈕、主循環（左文右圖）", "09–13"),
        ("四", "演示與結語", "操作步驟、技術回顧、總結", "14–16"),
    ]
    x = 0.65
    for num, title, desc, pages in parts:
        rect(s, Inches(x), Inches(1.85), Inches(2.95), Inches(4.5), fill=PANEL, line=LINE)
        add_text(s, Inches(x + 0.25), Inches(2.2), Inches(2.4), Inches(0.5), num, size=28, bold=True, color=AMBER, font="Georgia")
        add_text(s, Inches(x + 0.25), Inches(2.9), Inches(2.4), Inches(0.5), title, size=20, bold=True, color=SAND)
        add_text(s, Inches(x + 0.25), Inches(3.6), Inches(2.4), Inches(1.5), desc, size=14, color=FOG)
        add_text(s, Inches(x + 0.25), Inches(5.5), Inches(2.4), Inches(0.4), pages, size=13, bold=True, color=DIM)
        x += 3.15
    footer(s, 2)

    # ========== 3 情境 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "一｜情境", "地點與人物")
    add_text(s, Inches(0.65), Inches(1.6), Inches(12), Inches(0.5), "場景：小巴車廂 + 車站候車處", size=16, color=FOG)
    two_cols = [
        (0.65, "司機", "需要專心駕駛\n不方便反覆回頭點算座位\n需要一眼可讀的剩餘座位數"),
        (4.75, "候車乘客", "要決定上不上這班車\n滿載時會錯過轉乘時機\n需要車門側的即時資訊"),
        (8.85, "共同需求", "同一套「剩餘座位」數字\n減少猜測與等待\n讓資訊在車內外同步"),
    ]
    for x, t, b in two_cols:
        rect(s, Inches(x), Inches(2.3), Inches(3.85), Inches(4.1), fill=PANEL, line=LINE)
        accent(s, Inches(x + 0.25), Inches(2.55))
        add_text(s, Inches(x + 0.25), Inches(2.8), Inches(3.3), Inches(0.5), t, size=20, bold=True, color=AMBER, font="Georgia")
        add_text(s, Inches(x + 0.25), Inches(3.5), Inches(3.3), Inches(2.6), b, size=15, color=FOG)
    footer(s, 3)

    # ========== 4 痛点 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "一｜情境", "三個痛點")
    pains = [
        ("痛點 1", "盲猜空位", "司機與乘客只能憑感覺估計，容易出錯。"),
        ("痛點 2", "手動點算慢", "開車前後來回數座位，耗時又分心。"),
        ("痛點 3", "滿載才發現", "到車門才知道沒位，轉乘時機已過。"),
    ]
    x = 0.65
    for tag, title, body in pains:
        rect(s, Inches(x), Inches(1.85), Inches(3.95), Inches(4.5), fill=PANEL, line=LINE)
        add_text(s, Inches(x + 0.3), Inches(2.2), Inches(3.3), Inches(0.4), tag, size=14, bold=True, color=AMBER)
        add_text(s, Inches(x + 0.3), Inches(2.8), Inches(3.3), Inches(0.6), title, size=24, bold=True, color=SAND, font="Georgia")
        add_text(s, Inches(x + 0.3), Inches(3.8), Inches(3.3), Inches(2.0), body, size=16, color=FOG)
        x += 4.15
    footer(s, 4)

    # ========== 5 方案 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "二｜方案", "怎麼解決？")
    add_text(s, Inches(0.65), Inches(1.6), Inches(12), Inches(0.45), "把「有沒有人坐」變成可計算訊號，再顯示剩餘座位。", size=16, color=FOG)
    rows = [
        ["步驟", "做法"],
        ["1", "每個座椅下方安裝壓力傳感器"],
        ["2", "有人坐下 → 剩餘座位 −1"],
        ["3", "離開並確認穩定後 → 剩餘座位 +1"],
        ["4", "司機側、車門側同步顯示剩餘座位"],
    ]
    add_table(s, rows, Inches(0.65), Inches(2.3), Inches(12.0), Inches(4.2), [Inches(1.4), Inches(10.6)])
    footer(s, 5)

    # ========== 6 正式版 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "二｜方案", "正式版構想")
    add_text(s, Inches(0.65), Inches(1.55), Inches(12), Inches(0.45), "參考香港小巴常見客位（約 18 座，不含司機）。", size=15, color=FOG)
    cards = [
        ("主控", "每輛小巴一台 micro:bit\n統一管理座位狀態與顯示"),
        ("傳感器", "座位 1–18 各接一路壓力傳感器\n坐下 −1，離開 +1"),
        ("顯示", "車門側：剩餘座位數\n司機側：人數 + 座位圖（白空紅占）"),
    ]
    x = 0.65
    for t, b in cards:
        rect(s, Inches(x), Inches(2.25), Inches(3.95), Inches(4.1), fill=PANEL, line=LINE)
        accent(s, Inches(x + 0.25), Inches(2.5))
        add_text(s, Inches(x + 0.25), Inches(2.75), Inches(3.4), Inches(0.5), t, size=20, bold=True, color=AMBER, font="Georgia")
        add_text(s, Inches(x + 0.25), Inches(3.5), Inches(3.4), Inches(2.4), b, size=15, color=FOG)
        x += 4.15
    footer(s, 6)

    # ========== 7 原型对比 ==========
    two_cards(
        prs.slides.add_slide(blank),
        7,
        "二｜方案",
        "課堂原型怎麼簡化？",
        "正式版",
        "• 18 路座位傳感器\n• 雙端專用顯示屏\n• 離開確認約 6 秒\n• 座位圖示總覽",
        "課堂原型",
        "• 1 路壓力輸入（P0）\n• 按鈕模擬坐下/離開\n• 點陣顯示剩餘座位\n• P1 指示燈顯示占用\n• pause 200ms 防抖",
        lead="環境有限，先用精簡原型把核心邏輯做對、講清楚。",
    )

    # ========== 8 硬件 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "二｜硬體", "接線一覽")
    rows = [
        ["接線", "作用"],
        ["micro:bit", "主控、點陣顯示、蜂鳴提示"],
        ["P0 ← 壓力傳感器", "類比讀取 0–1023；> 閾值 500 視為有人"],
        ["P1 → 指示燈", "有人亮、無人滅"],
        ["按鈕 A", "手動模擬有人坐下"],
        ["按鈕 B", "手動模擬有人離開"],
        ["按鈕 A+B", "重置系統回滿座"],
    ]
    add_table(s, rows, Inches(0.65), Inches(1.7), Inches(12.0), Inches(5.0), [Inches(3.8), Inches(8.2)])
    footer(s, 8)

    # ========== 9 初始化 左文右图 ==========
    left_right(
        prs.slides.add_slide(blank),
        9,
        "三｜程式 · 初始化",
        "開機先設定預設值",
        [
            "現在有人 = false（預設沒人）",
            "最大座位數 = 8",
            "剩餘座位 = 最大座位數",
            "壓力閾值 = 500",
            "點陣顯示初始座位數 8",
            "閾值可依傳感器靈敏度調整",
        ],
        ASSETS / "code-init-hq.png",
        lead="上電看到 8，代表系統就緒、座位全空。",
    )

    # ========== 10 按钮 左文右图 ==========
    left_right(
        prs.slides.add_slide(blank),
        10,
        "三｜程式 · 按鈕調試",
        "用按鍵代替反覆實坐",
        [
            "A：模擬坐下 → 座位 −1，播坐下音",
            "B：模擬離開 → 座位 +1，播離開音",
            "A+B：重置滿座，清空「上次有人」",
            "保護：座位不會 < 0",
            "保護：座位不會超過最大值",
            "方便課堂演示與調試",
        ],
        ASSETS / "code-buttons-hq.png",
        lead="演示時不好反覆坐上去，就用按鈕完整走流程。",
    )

    # ========== 11 主循环概念 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "三｜程式 · 主循環", "核心：邊沿檢測")
    add_text(
        s,
        Inches(0.65),
        Inches(1.6),
        Inches(12),
        Inches(0.7),
        "不關心「一直有沒有人」，只關心狀態剛發生變化的那一瞬間。",
        size=16,
        color=FOG,
    )
    rect(s, Inches(0.65), Inches(2.5), Inches(5.9), Inches(3.9), fill=PANEL, line=LINE)
    add_text(s, Inches(0.95), Inches(2.8), Inches(5.3), Inches(0.5), "如果只看當前壓力？", size=18, bold=True, color=AMBER, font="Georgia")
    add_text(
        s,
        Inches(0.95),
        Inches(3.5),
        Inches(5.3),
        Inches(2.5),
        "人一直坐著，「現在有人」一直為真，\n座位數會被反覆扣光。\n\n所以不行。",
        size=16,
        color=FOG,
    )
    rect(s, Inches(6.8), Inches(2.5), Inches(5.9), Inches(3.9), fill=PANEL, line=LINE)
    add_text(s, Inches(7.1), Inches(2.8), Inches(5.3), Inches(0.5), "正確做法", size=18, bold=True, color=AMBER, font="Georgia")
    add_text(
        s,
        Inches(7.1),
        Inches(3.5),
        Inches(5.3),
        Inches(2.5),
        "比較「上次有人」與「現在有人」：\n\n• 沒人 → 有人 = 剛坐下 → −1\n• 有人 → 沒人 = 剛離開 → +1",
        size=16,
        color=FOG,
    )
    footer(s, 11)

    # ========== 12 主循环六步 左文右图 ==========
    left_right(
        prs.slides.add_slide(blank),
        12,
        "三｜程式 · 主循環",
        "forever 每輪六步",
        [
            "讀 P0，和閾值比 → 得到「現在有人」",
            "上升沿：剛坐下 → 座位 −1 + 提示音",
            "下降沿：剛離開 → 座位 +1 + 提示音",
            "記住狀態：上次有人 = 現在有人",
            "P1 指示燈：有人亮、無人滅",
            "暫停 200ms，減少誤觸發",
        ],
        ASSETS / "code-loop-hq.png",
        lead="右邊積木註解 1–6 與左邊步驟一一對應。",
        as_numbered=True,
    )

    # ========== 13 技术总结 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "三｜程式", "用到哪些編程技術？")
    rows = [
        ["技術", "用在哪裡"],
        ["變數", "現在有人、上次有人、剩餘座位、閾值"],
        ["if 條件判斷", "邊界保護；邊沿檢測兩個 if"],
        ["forever 循環", "持續讀傳感器並更新狀態"],
        ["事件處理", "按鈕 A / B / A+B"],
        ["類比 / 數位 I/O", "P0 讀壓力；P1 寫指示燈"],
        ["函式", "坐下提示音()、離開提示音()"],
    ]
    add_table(s, rows, Inches(0.65), Inches(1.7), Inches(12.0), Inches(5.0), [Inches(3.5), Inches(8.5)])
    footer(s, 13)

    # ========== 14 演示 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "四｜演示", "拍影片時這樣操作")
    rows = [
        ["步驟", "操作", "預期結果"],
        ["1", "上電", "點陣顯示 8"],
        ["2", "按 A，或對 P0 施壓", "座位減少，坐下提示音"],
        ["3", "按 B，或放開壓力", "座位增加，離開提示音"],
        ["4", "看 P1 指示燈", "有人亮、無人滅"],
        ["5", "同時按 A+B", "重置回滿座"],
    ]
    add_table(s, rows, Inches(0.65), Inches(1.7), Inches(12.0), Inches(4.8), [Inches(1.2), Inches(5.0), Inches(5.8)])
    footer(s, 14)

    # ========== 15 回顾 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    header(s, "四｜回顧", "記住這三句話")
    lines = [
        ("1", "問題", "小巴空位難點算，司機與乘客都在猜。"),
        ("2", "方法", "壓力傳感器判斷占用，邊沿檢測才改座位數。"),
        ("3", "原型", "micro:bit + P0/P1 + 按鈕，把核心邏輯演示清楚。"),
    ]
    y = 1.85
    for num, title, body in lines:
        rect(s, Inches(0.65), Inches(y), Inches(12.0), Inches(1.4), fill=PANEL, line=LINE)
        add_text(s, Inches(1.0), Inches(y + 0.35), Inches(0.8), Inches(0.6), num, size=28, bold=True, color=AMBER, font="Georgia")
        add_text(s, Inches(2.0), Inches(y + 0.25), Inches(2.2), Inches(0.45), title, size=18, bold=True, color=SAND)
        add_text(s, Inches(4.3), Inches(y + 0.4), Inches(7.8), Inches(0.6), body, size=16, color=FOG)
        y += 1.6
    footer(s, 15)

    # ========== 16 结语 ==========
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    rect(s, Inches(0), Inches(0), Inches(0.18), Inches(7.5), fill=AMBER)
    header(s, "結語", "SeatBoard：讓剩餘座位看得見")
    add_text(
        s,
        Inches(0.65),
        Inches(1.8),
        Inches(12),
        Inches(1.0),
        "從痛點出發 → 壓力感知 → 邊沿檢測 → 可演示的 micro:bit 原型。",
        size=18,
        color=FOG,
    )
    cards = [
        ("解決什麼", "減少盲猜與點算\n共享同一套座位資訊"),
        ("怎麼做到", "P0 判斷占用\n邊沿檢測改座位數\n點陣 + P1 即時反饋"),
        ("下一步", "擴到多座位\n加入離開確認延時\n接上車門/司機雙屏"),
    ]
    x = 0.65
    for t, b in cards:
        rect(s, Inches(x), Inches(3.1), Inches(3.95), Inches(3.0), fill=PANEL, line=LINE)
        accent(s, Inches(x + 0.25), Inches(3.35))
        add_text(s, Inches(x + 0.25), Inches(3.6), Inches(3.4), Inches(0.45), t, size=18, bold=True, color=AMBER, font="Georgia")
        add_text(s, Inches(x + 0.25), Inches(4.3), Inches(3.4), Inches(1.5), b, size=15, color=FOG)
        x += 4.15
    footer(s, 16)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    print(f"Wrote {OUT} with {len(prs.slides)} slides")
    return len(prs.slides)


if __name__ == "__main__":
    build()
