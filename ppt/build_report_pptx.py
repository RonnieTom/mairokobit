#!/usr/bin/env python3
"""
高端课堂汇报 PPT —— 参考咨询/专业模板做法：
- 一页一观点（action title）
- 大留白、严格对齐网格
- 白 / 浅蓝 / 深灰黑，60-30-10
- 有图页：左文右图
- ≥15 页；覆盖评分五段内容
"""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "ppt" / "assets"
OUT_CN = ROOT / "ppt" / "SeatBoard_课堂汇报.pptx"
OUT_TW = ROOT / "ppt" / "SeatBoard_課堂匯報.pptx"

# —— 专业配色（非 AI 深色风）——
BG = RGBColor(0xF8, 0xFA, 0xFC)          # 近白
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
NAVY = RGBColor(0x1E, 0x3A, 0x5F)        # 主色：深蓝标题
BLUE = RGBColor(0x3B, 0x82, 0xC4)        # 强调浅蓝
BLUE_SOFT = RGBColor(0xE8, 0xF2, 0xFB)   # 浅底
BLUE_LINE = RGBColor(0xB6, 0xD4, 0xEC)
INK = RGBColor(0x1F, 0x29, 0x37)         # 正文近黑
MUTED = RGBColor(0x64, 0x74, 0x8B)       # 次要文字
RULE = RGBColor(0xCB, 0xD5, 0xE1)

TOTAL = 18
FONT = "Calibri"
FONT_TITLE = "Calibri"


def style(run, size=16, bold=False, color=INK, name=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = name


def tx(slide, left, top, w, h, text, *, size=16, bold=False, color=INK, align=PP_ALIGN.LEFT, name=FONT, after=6):
    box = slide.shapes.add_textbox(left, top, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(str(text).split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(after)
        r = p.add_run()
        r.text = line
        style(r, size=size, bold=bold, color=color, name=name)
    return box


def paint(slide, color=BG):
    f = slide.background.fill
    f.solid()
    f.fore_color.rgb = color


def rect(slide, left, top, w, h, fill, line=None, line_w=1):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, w, h)
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_w)
    return sh


def hline(slide, left, top, width, color=RULE):
    return rect(slide, left, top, width, Pt(1.25), color)


def footer(slide, n):
    hline(slide, Inches(0.7), Inches(7.05), Inches(11.9), RULE)
    tx(slide, Inches(0.7), Inches(7.15), Inches(5), Inches(0.25), "SeatBoard  ·  小巴剩餘座位監測", size=10, color=MUTED)
    tx(slide, Inches(9.5), Inches(7.15), Inches(3.1), Inches(0.25), f"{n:02d}  /  {TOTAL:02d}", size=10, color=MUTED, align=PP_ALIGN.RIGHT)


def kicker(slide, text):
    """页眉小标签 + 细强调线（咨询模板常见）"""
    rect(slide, Inches(0.7), Inches(0.42), Inches(0.28), Inches(0.08), BLUE)
    tx(slide, Inches(1.1), Inches(0.32), Inches(10), Inches(0.28), text.upper(), size=11, bold=True, color=BLUE)


def title(slide, text, top=Inches(0.7)):
    tx(slide, Inches(0.7), top, Inches(11.9), Inches(0.7), text, size=28, bold=True, color=NAVY, name=FONT_TITLE, after=0)


def subtitle(slide, text, top=Inches(1.4)):
    tx(slide, Inches(0.7), top, Inches(11.9), Inches(0.45), text, size=14, color=MUTED, after=0)


def pill(slide, left, top, w, h, label):
    """浅色编号块"""
    rect(slide, left, top, w, h, BLUE_SOFT, line=BLUE_LINE)
    tx(slide, left, top + Inches(0.12), w, Inches(0.35), label, size=12, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def card(slide, left, top, w, h, head, body, *, num=None):
    rect(slide, left, top, w, h, WHITE, line=RULE)
    # 左侧强调条
    rect(slide, left, top, Inches(0.08), h, BLUE)
    y = top + Inches(0.28)
    if num:
        tx(slide, left + Inches(0.3), y, Inches(0.6), Inches(0.35), num, size=18, bold=True, color=BLUE)
        tx(slide, left + Inches(0.85), y, w - Inches(1.1), Inches(0.35), head, size=16, bold=True, color=NAVY)
    else:
        tx(slide, left + Inches(0.3), y, w - Inches(0.5), Inches(0.35), head, size=16, bold=True, color=NAVY)
    tx(slide, left + Inches(0.3), y + Inches(0.5), w - Inches(0.55), h - Inches(0.9), body, size=13, color=MUTED, after=4)


def bullets(slide, left, top, w, h, items, size=15):
    box = slide.shapes.add_textbox(left, top, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(12)
        r = p.add_run()
        r.text = f"•   {item}"
        style(r, size=size, color=INK)


def numbered(slide, left, top, w, h, items, size=14):
    box = slide.shapes.add_textbox(left, top, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(14)
        r = p.add_run()
        r.text = f"{i + 1:02d}    {item}"
        style(r, size=size, bold=False, color=INK)


def add_table(slide, data, left, top, width, height, widths=None):
    rows, cols = len(data), len(data[0])
    sh = slide.shapes.add_table(rows, cols, left, top, width, height)
    tbl = sh.table
    if widths:
        for i, w in enumerate(widths):
            tbl.columns[i].width = w
    for r in range(rows):
        for c in range(cols):
            cell = tbl.cell(r, c)
            cell.text = data[r][c]
            cell.fill.solid()
            if r == 0:
                cell.fill.fore_color.rgb = NAVY
            else:
                cell.fill.fore_color.rgb = WHITE if r % 2 else BLUE_SOFT
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.12)
            cell.margin_right = Inches(0.12)
            cell.margin_top = Inches(0.08)
            cell.margin_bottom = Inches(0.08)
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    style(run, size=12 if r == 0 else 13, bold=(r == 0), color=WHITE if r == 0 else INK)
    return sh


def fit_pic(slide, path, left, top, max_w, max_h):
    from PIL import Image

    path = Path(path)
    if not path.exists():
        return None
    with Image.open(path) as im:
        iw, ih = im.size
    aspect = iw / float(ih)
    bl, bt = float(left.inches), float(top.inches)
    bw, bh = float(max_w.inches), float(max_h.inches)
    if aspect >= bw / bh:
        w, h = bw, bw / aspect
    else:
        h, w = bh, bh * aspect
    x = bl + (bw - w) / 2
    y = bt + (bh - h) / 2
    return slide.shapes.add_picture(str(path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def left_right(slide, n, section, headline, items, img, *, lead=None, as_num=False):
    paint(slide)
    kicker(slide, section)
    title(slide, headline)
    if lead:
        subtitle(slide, lead, top=Inches(1.4))
        content_top = Inches(2.05)
    else:
        content_top = Inches(1.65)
    # left column
    if as_num:
        numbered(slide, Inches(0.7), content_top, Inches(5.7), Inches(4.7), items, size=14)
    else:
        bullets(slide, Inches(0.7), content_top, Inches(5.7), Inches(4.7), items, size=15)
    # right image frame
    rect(slide, Inches(6.7), Inches(1.55), Inches(5.9), Inches(5.15), WHITE, line=RULE)
    rect(slide, Inches(6.7), Inches(1.55), Inches(5.9), Inches(0.08), BLUE)
    fit_pic(slide, img, Inches(6.9), Inches(1.8), Inches(5.5), Inches(4.7))
    footer(slide, n)


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ========== 01 封面 ==========
    s = prs.slides.add_slide(blank)
    paint(s, WHITE)
    rect(s, Inches(0), Inches(0), Inches(0.18), Inches(7.5), BLUE)
    rect(s, Inches(0.18), Inches(0), Inches(13.153), Inches(7.5), BG)
    tx(s, Inches(1.0), Inches(2.0), Inches(11), Inches(0.35), "MICRO:BIT 專題研習  ·  課堂匯報", size=13, bold=True, color=BLUE)
    tx(s, Inches(1.0), Inches(2.5), Inches(11), Inches(1.2), "小巴剩餘座位監測", size=44, bold=True, color=NAVY, name=FONT_TITLE, after=0)
    hline(s, Inches(1.0), Inches(3.85), Inches(2.2), BLUE)
    tx(s, Inches(1.0), Inches(4.15), Inches(10), Inches(0.9), "用壓力傳感器與邊沿檢測，讓司機與乘客一眼看清剩餘空位。", size=16, color=MUTED)
    tx(s, Inches(1.0), Inches(6.3), Inches(10), Inches(0.35), "情景  →  實物  →  視覺輔助  →  編碼解釋  →  演示", size=12, bold=True, color=BLUE)
    footer(s, 1)

    # ========== 02 目录 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "AGENDA")
    title(s, "匯報結構對齊評分五段")
    subtitle(s, "先講清楚問題與方案，再講實物、編碼與演示。")
    agenda = [
        ("01", "情景交代", "地點、人物、痛點、建議方案", "03–05"),
        ("02", "實物解釋", "Micro:bit、傳感器、指示燈、按鈕", "06–08"),
        ("03", "視覺輔助", "字幕、Highlight、步驟標示", "09"),
        ("04", "編碼及解釋", "CAP 截圖 + if / looping", "10–15"),
        ("05", "實物演示", "操作步驟與收束", "16–18"),
    ]
    y = 2.05
    for num, name, desc, pages in agenda:
        rect(s, Inches(0.7), Inches(y), Inches(11.9), Inches(0.82), WHITE, line=RULE)
        rect(s, Inches(0.7), Inches(y), Inches(0.08), Inches(0.82), BLUE)
        tx(s, Inches(1.05), Inches(y + 0.22), Inches(0.7), Inches(0.4), num, size=16, bold=True, color=BLUE)
        tx(s, Inches(1.9), Inches(y + 0.12), Inches(3.2), Inches(0.35), name, size=16, bold=True, color=NAVY)
        tx(s, Inches(5.2), Inches(y + 0.22), Inches(5.0), Inches(0.4), desc, size=13, color=MUTED)
        tx(s, Inches(10.5), Inches(y + 0.22), Inches(1.8), Inches(0.4), pages, size=13, bold=True, color=INK, align=PP_ALIGN.RIGHT)
        y += 0.92
    footer(s, 2)

    # ========== 03 情景 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "01  情景交代")
    title(s, "場景設定：小巴與車站")
    subtitle(s, "這是整個專題要解決的真實使用情境。")
    card(s, Inches(0.7), Inches(2.05), Inches(3.85), Inches(4.3), "地點", "小巴車廂內部\n車站／路邊候車處\n車門側是乘客取資訊的關鍵位置", num="01")
    card(s, Inches(4.75), Inches(2.05), Inches(3.85), Inches(4.3), "人物", "司機：不便反覆回頭點算\n候車乘客：要決定上不上車\n雙方需要同一套座位資訊", num="02")
    card(s, Inches(8.8), Inches(2.05), Inches(3.85), Inches(4.3), "目標", "一眼看到剩餘座位\n減少猜測與等待\n避免滿載才發現", num="03")
    footer(s, 3)

    # ========== 04 痛点 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "01  情景交代")
    title(s, "核心痛點：空位資訊不可見")
    subtitle(s, "嚴格載客限制下，盲猜與點算都會造成時間浪費。")
    items = [
        ("盲猜空位", "司機與乘客只能憑感覺估計，結果容易出錯。"),
        ("手動點算慢", "開車前後反覆數座位，耗時且分散注意力。"),
        ("滿載才發現", "到車門才知道沒位，轉乘時機往往已錯過。"),
    ]
    y = 2.1
    for i, (h, b) in enumerate(items, 1):
        rect(s, Inches(0.7), Inches(y), Inches(11.9), Inches(1.35), WHITE, line=RULE)
        rect(s, Inches(0.7), Inches(y), Inches(1.15), Inches(1.35), BLUE_SOFT)
        tx(s, Inches(0.7), Inches(y + 0.45), Inches(1.15), Inches(0.4), f"0{i}", size=20, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
        tx(s, Inches(2.15), Inches(y + 0.28), Inches(9.8), Inches(0.35), h, size=18, bold=True, color=NAVY)
        tx(s, Inches(2.15), Inches(y + 0.72), Inches(9.8), Inches(0.4), b, size=14, color=MUTED)
        y += 1.5
    footer(s, 4)

    # ========== 05 方案 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "01  情景交代")
    title(s, "建議方案：把占用變成可計算訊號")
    subtitle(s, "座椅壓力感知 → 剩餘座位更新 → 司機側與車門側同步顯示。")
    rows = [
        ["步驟", "做法"],
        ["1", "每個座椅下方安裝壓力傳感器"],
        ["2", "有人坐下 → 剩餘座位 −1"],
        ["3", "離開並確認穩定後（正式版構想約 6 秒）→ 剩餘座位 +1"],
        ["4", "司機側、車門側顯示剩餘座位數"],
        ["5", "司機側可加座位圖：白 = 空，紅 = 有人"],
    ]
    add_table(s, rows, Inches(0.7), Inches(2.05), Inches(11.9), Inches(4.5), [Inches(1.5), Inches(10.4)])
    footer(s, 5)

    # ========== 06 实物总览 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "02  實物解釋")
    title(s, "課堂原型：用精簡硬體講清核心邏輯")
    subtitle(s, "正式版可對應約 18 座；課堂因環境限制，採用單路傳感器 + 按鈕模擬。")
    rows = [
        ["實物", "概念解釋"],
        ["micro:bit", "主控：讀傳感器、計算座位、顯示數字、播放提示音"],
        ["壓力傳感器 → P0", "類比輸入 0–1023；大於閾值視為有人坐下"],
        ["指示燈 → P1", "有人亮、無人滅，呈現當前占用狀態"],
        ["按鈕 A / B / A+B", "手動模擬坐下、離開與重置，方便演示"],
    ]
    add_table(s, rows, Inches(0.7), Inches(2.05), Inches(11.9), Inches(4.5), [Inches(3.4), Inches(8.5)])
    footer(s, 6)

    # ========== 07 P0 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "02  實物解釋")
    title(s, "P0：壓力如何變成「有人／沒人」")
    card(s, Inches(0.7), Inches(1.85), Inches(5.85), Inches(4.55), "讀數", "analogReadPin(P0)\n回傳 0–1023\n\n數值越大 → 壓力通常越大\n讀數 > 500 → 判定為有人", num="P0")
    card(s, Inches(6.8), Inches(1.85), Inches(5.85), Inches(4.55), "調校", "太容易誤觸 → 閾值調高\n不容易觸發 → 閾值調低\n\n本原型預設：\n最大座位 8　｜　閾值 500", num="調")
    footer(s, 7)

    # ========== 08 P1 按钮 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "02  實物解釋")
    title(s, "P1 指示燈與按鈕分工")
    rows = [
        ["元件", "作用", "結果"],
        ["P1 指示燈", "反映現在是否有人", "有人亮 / 無人滅"],
        ["按鈕 A", "模擬有人坐下", "剩餘座位 −1，播坐下音"],
        ["按鈕 B", "模擬有人離開", "剩餘座位 +1，播離開音"],
        ["按鈕 A+B", "重置系統", "恢復滿座並清空狀態"],
    ]
    add_table(s, rows, Inches(0.7), Inches(1.85), Inches(11.9), Inches(4.6), [Inches(2.6), Inches(4.8), Inches(4.5)])
    footer(s, 8)

    # ========== 09 视觉辅助 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "03  疊加視覺輔助")
    title(s, "Video 裡如何用字幕與 Highlight")
    subtitle(s, "評分要求運用字幕、Highlight 等工具，幫助觀眾跟上重點。")
    rows = [
        ["工具", "建議用法"],
        ["段落字幕", "標明：情景 / 實物 / 編碼 / 演示"],
        ["名詞 Highlight", "標出 P0、P1、閾值 500、剩餘座位"],
        ["框選 / 箭頭", "指向傳感器、按鈕、點陣數字"],
        ["步驟編號", "主循環六步用 1–6 疊在畫面"],
        ["重點字卡", "強調「只在狀態變化時改座位」"],
    ]
    add_table(s, rows, Inches(0.7), Inches(2.0), Inches(11.9), Inches(4.5), [Inches(3.0), Inches(8.9)])
    footer(s, 9)

    # ========== 10 初始化 ==========
    left_right(
        prs.slides.add_slide(blank),
        10,
        "04  Micro:bit 編碼及解釋",
        "初始化：開機先設好預設值",
        [
            "現在有人 = false",
            "最大座位數 = 8",
            "剩餘座位 = 最大座位數",
            "壓力閾值 = 500",
            "點陣顯示初始座位數",
            "技術點：變數設定",
        ],
        ASSETS / "code-init-hq.png",
        lead="右側為 MakeCode CAP 截圖；上電顯示 8 代表系統就緒。",
    )

    # ========== 11 按钮 ==========
    left_right(
        prs.slides.add_slide(blank),
        11,
        "04  Micro:bit 編碼及解釋",
        "按鈕事件：用按鍵代替反覆實坐",
        [
            "A：模擬坐下，座位 −1",
            "B：模擬離開，座位 +1",
            "A+B：重置滿座",
            "有邊界保護，避免 < 0 或超上限",
            "技術點：事件處理 + if",
        ],
        ASSETS / "code-buttons-hq.png",
        lead="演示不方便反覆坐上去時，用按鈕完整走完流程。",
    )

    # ========== 12 边沿概念 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "04  Micro:bit 編碼及解釋")
    title(s, "為什麼需要邊沿檢測？")
    subtitle(s, "一頁一觀點：不能「有人就一直 −1」。")
    card(
        s,
        Inches(0.7),
        Inches(2.0),
        Inches(5.85),
        Inches(4.35),
        "錯誤做法",
        "只要「現在有人」為真就扣座位。\n\n人一直坐著不動，座位數也會被扣光。\n結果失真。",
        num="×",
    )
    card(
        s,
        Inches(6.8),
        Inches(2.0),
        Inches(5.85),
        Inches(4.35),
        "正確做法",
        "比較「上次有人」與「現在有人」。\n\n沒人 → 有人：剛坐下 → −1\n有人 → 沒人：剛離開 → +1",
        num="✓",
    )
    footer(s, 12)

    # ========== 13 主循环 ==========
    left_right(
        prs.slides.add_slide(blank),
        13,
        "04  Micro:bit 編碼及解釋",
        "forever 主循環六步",
        [
            "讀 P0，與閾值比較",
            "剛坐下 → 座位 −1 + 提示音",
            "剛離開 → 座位 +1 + 提示音",
            "記住「上次有人」",
            "寫入 P1 指示燈",
            "pause 200ms 減少誤觸發",
        ],
        ASSETS / "code-loop-hq.png",
        lead="右側 CAP 圖與左側步驟一一對應；核心技術是 Looping + if。",
        as_num=True,
    )

    # ========== 14 技术总结 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "04  Micro:bit 編碼及解釋")
    title(s, "本專題用到的編程技術")
    rows = [
        ["技術", "用在哪裡"],
        ["變數", "現在有人、上次有人、剩餘座位、閾值"],
        ["if then else", "邊界保護；剛坐下 / 剛離開判斷"],
        ["Looping（forever）", "持續讀傳感器並更新狀態"],
        ["事件處理", "按鈕 A / B / A+B"],
        ["類比 / 數位 I/O", "P0 讀壓力；P1 寫指示燈"],
        ["函式", "坐下提示音()、離開提示音()"],
    ]
    add_table(s, rows, Inches(0.7), Inches(1.85), Inches(11.9), Inches(4.7), [Inches(3.4), Inches(8.5)])
    footer(s, 14)

    # ========== 15 正式版 vs 原型 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "04  編程構思補充")
    title(s, "正式版構想 vs 課堂原型")
    card(
        s,
        Inches(0.7),
        Inches(1.85),
        Inches(5.85),
        Inches(4.55),
        "正式版",
        "每輛小巴一台主控\n座位 1–18 各一路傳感器\n離開確認約 6 秒防誤判\n車門側人數屏 + 司機側座位圖",
        num="A",
    )
    card(
        s,
        Inches(6.8),
        Inches(1.85),
        Inches(5.85),
        Inches(4.55),
        "課堂原型",
        "單路 P0 壓力輸入\n按鈕模擬坐下 / 離開\n點陣顯示剩餘座位\npause 200ms 作防抖原型",
        num="B",
    )
    footer(s, 15)

    # ========== 16 演示步骤 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "05  利用實物演示")
    title(s, "演示操作順序")
    subtitle(s, "這段要真的操作實物，讓觀眾看到結果變化。")
    rows = [
        ["步驟", "操作", "預期結果"],
        ["1", "上電", "點陣顯示 8"],
        ["2", "按 A，或對 P0 施壓", "座位減少，坐下提示音"],
        ["3", "按 B，或放開壓力", "座位增加，離開提示音"],
        ["4", "觀察 P1", "有人亮、無人滅"],
        ["5", "同時按 A+B", "重置回滿座"],
    ]
    add_table(s, rows, Inches(0.7), Inches(2.0), Inches(11.9), Inches(4.5), [Inches(1.4), Inches(5.3), Inches(5.2)])
    footer(s, 16)

    # ========== 17 回顾 ==========
    s = prs.slides.add_slide(blank)
    paint(s)
    kicker(s, "收束")
    title(s, "記住三句話")
    lines = [
        ("情景", "小巴空位難點算，需要即時剩餘座位。"),
        ("方法", "壓力傳感器 + 邊沿檢測（if / forever）。"),
        ("演示", "上電 → 坐下/離開 → 燈號 → 重置。"),
    ]
    y = 1.9
    for i, (h, b) in enumerate(lines, 1):
        rect(s, Inches(0.7), Inches(y), Inches(11.9), Inches(1.35), WHITE, line=RULE)
        rect(s, Inches(0.7), Inches(y), Inches(0.1), Inches(1.35), BLUE)
        tx(s, Inches(1.15), Inches(y + 0.25), Inches(2.2), Inches(0.4), h, size=18, bold=True, color=BLUE)
        tx(s, Inches(3.5), Inches(y + 0.45), Inches(8.6), Inches(0.45), b, size=16, color=INK)
        y += 1.5
    footer(s, 17)

    # ========== 18 谢谢 ==========
    s = prs.slides.add_slide(blank)
    paint(s, WHITE)
    rect(s, Inches(0), Inches(0), Inches(0.18), Inches(7.5), BLUE)
    tx(s, Inches(1.0), Inches(2.6), Inches(11), Inches(0.4), "THANK YOU", size=14, bold=True, color=BLUE)
    tx(s, Inches(1.0), Inches(3.15), Inches(11), Inches(0.9), "謝謝各位老師與同學", size=36, bold=True, color=NAVY, name=FONT_TITLE)
    hline(s, Inches(1.0), Inches(4.2), Inches(1.8), BLUE)
    tx(s, Inches(1.0), Inches(4.5), Inches(10), Inches(0.6), "SeatBoard  ·  小巴剩餘座位監測系統", size=15, color=MUTED)
    footer(s, 18)

    OUT_CN.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT_CN)
    prs.save(OUT_TW)
    print(f"Wrote {OUT_CN.name} / {OUT_TW.name}, slides={len(prs.slides)}")
    return len(prs.slides)


if __name__ == "__main__":
    build()
