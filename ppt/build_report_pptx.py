#!/usr/bin/env python3
"""
课堂汇报用 PPT（非 AI 风）
- 市面常见蓝白校园/Office 模板风格
- 按评分所需五段内容组织：情景 → 实物 → 视觉辅助 → 编码 → 演示
- 有截图页：左文右图
- ≥15 页；不含冗长评分表，但内容覆盖评分要求
"""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "ppt" / "assets"
OUT1 = ROOT / "ppt" / "SeatBoard_课堂汇报.pptx"
OUT2 = ROOT / "ppt" / "SeatBoard_課堂匯報.pptx"

# 常见 Office 蓝白模板色
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLUE = RGBColor(0x2E, 0x75, 0xB6)       # 标题蓝
BLUE_LT = RGBColor(0xDE, 0xEB, 0xF7)    # 浅蓝底
BLUE_MD = RGBColor(0xBD, 0xD7, 0xEE)    # 表头蓝
BLACK = RGBColor(0x00, 0x00, 0x00)
GRAY = RGBColor(0x40, 0x40, 0x40)
GRAY2 = RGBColor(0x70, 0x70, 0x70)
LINE = RGBColor(0x8F, 0xAA, 0xC8)

TOTAL = 16
FONT = "Calibri"


def run_style(run, size=18, bold=False, color=BLACK):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = FONT


def textbox(slide, left, top, width, height, text, *, size=18, bold=False, color=BLACK, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(str(text).split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(4)
        r = p.add_run()
        r.text = line
        run_style(r, size=size, bold=bold, color=color)
    return box


def bg(slide):
    f = slide.background.fill
    f.solid()
    f.fore_color.rgb = WHITE


def shape(slide, left, top, w, h, fill, line=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(1)
    return s


def top_bar(slide):
    """市面模板常见：顶部色带"""
    shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.55), BLUE)
    shape(slide, Inches(0), Inches(0.55), Inches(13.333), Inches(0.08), BLUE_MD)


def page_header(slide, section, title):
    top_bar(slide)
    textbox(slide, Inches(0.6), Inches(0.12), Inches(12), Inches(0.35), section, size=12, bold=True, color=WHITE)
    textbox(slide, Inches(0.6), Inches(0.85), Inches(12), Inches(0.55), title, size=28, bold=True, color=BLUE)


def footer(slide, n):
    shape(slide, Inches(0), Inches(7.22), Inches(13.333), Inches(0.28), BLUE_LT)
    textbox(slide, Inches(0.6), Inches(7.24), Inches(6), Inches(0.22), f"{n} / {TOTAL}", size=10, color=GRAY2)
    textbox(slide, Inches(7), Inches(7.24), Inches(5.7), Inches(0.22), "小巴剩餘座位監測 · 課堂匯報", size=10, color=GRAY2, align=PP_ALIGN.RIGHT)


def bullets(slide, left, top, width, height, items, size=16):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(8)
        r = p.add_run()
        r.text = f"•  {item}"
        run_style(r, size=size, color=GRAY)


def numbered(slide, left, top, width, height, items, size=15):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(10)
        r = p.add_run()
        r.text = f"{i + 1}.  {item}"
        run_style(r, size=size, color=GRAY)


def table(slide, data, left, top, width, height, widths=None):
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
            cell.fill.fore_color.rgb = BLUE_MD if r == 0 else (BLUE_LT if r % 2 else WHITE)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run_style(run, size=12 if r == 0 else 13, bold=(r == 0 or c == 0), color=BLUE if r == 0 else BLACK)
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


def left_right(slide, n, section, title, items, img, lead=None, numbered_list=False):
    bg(slide)
    page_header(slide, section, title)
    if lead:
        textbox(slide, Inches(0.6), Inches(1.55), Inches(6.1), Inches(0.6), lead, size=14, color=GRAY)
    top = Inches(2.25) if lead else Inches(1.65)
    h = Inches(4.5) if lead else Inches(5.1)
    if numbered_list:
        numbered(slide, Inches(0.6), top, Inches(6.1), h, items)
    else:
        bullets(slide, Inches(0.6), top, Inches(6.1), h, items)
    shape(slide, Inches(6.95), Inches(1.55), Inches(5.8), Inches(5.25), WHITE, line=LINE)
    fit_pic(slide, img, Inches(7.1), Inches(1.7), Inches(5.5), Inches(4.95))
    footer(slide, n)


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # 1 封面
    s = prs.slides.add_slide(blank)
    bg(s)
    shape(s, Inches(0), Inches(0), Inches(13.333), Inches(1.35), BLUE)
    shape(s, Inches(0), Inches(1.35), Inches(13.333), Inches(0.12), BLUE_MD)
    textbox(s, Inches(0.8), Inches(0.45), Inches(11.5), Inches(0.4), "Micro:bit 專題研習 · 課堂匯報", size=16, bold=True, color=WHITE)
    textbox(s, Inches(0.8), Inches(2.3), Inches(11.5), Inches(1.0), "小巴剩餘座位監測系統", size=40, bold=True, color=BLUE)
    textbox(s, Inches(0.8), Inches(3.5), Inches(11.5), Inches(0.8), "壓力傳感器 + 邊沿檢測原型\n匯報內容對應：情景交代 / 實物解釋 / 視覺輔助 / 編碼解釋 / 實物演示", size=16, color=GRAY)
    textbox(s, Inches(0.8), Inches(5.5), Inches(11.5), Inches(0.6), "課堂原型說明：因環境限制，以單路傳感器與按鈕模擬完整邏輯", size=14, color=GRAY2)
    footer(s, 1)

    # 2 目录
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "目錄", "匯報大綱（對應評分所需內容）")
    rows = [
        ["順序", "內容", "頁碼"],
        ["1", "情景交代：地點、人物、痛點與建議方案", "3 – 5"],
        ["2", "實物解釋：Micro:bit、傳感器、指示燈、按鈕", "6 – 8"],
        ["3", "疊加視覺輔助：字幕 / Highlight 做法", "9"],
        ["4", "Micro:bit 編碼及解釋（含 CAP 截圖）", "10 – 14"],
        ["5", "利用實物演示與總結", "15 – 16"],
    ]
    table(s, rows, Inches(0.8), Inches(1.8), Inches(11.7), Inches(4.6), [Inches(1.3), Inches(8.2), Inches(2.2)])
    footer(s, 2)

    # 3 情景
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "1｜情景交代", "地點與人物")
    cols = [
        (0.6, "地點", "• 小巴車廂\n• 車站 / 路邊候車處"),
        (4.75, "人物", "• 司機\n• 候車乘客"),
        (8.9, "共同需求", "• 知道剩餘座位\n• 減少猜測與等待\n• 車內外資訊同步"),
    ]
    for x, t, b in cols:
        shape(s, Inches(x), Inches(1.7), Inches(3.85), Inches(4.7), BLUE_LT, line=LINE)
        textbox(s, Inches(x + 0.25), Inches(2.0), Inches(3.3), Inches(0.5), t, size=20, bold=True, color=BLUE)
        textbox(s, Inches(x + 0.25), Inches(2.7), Inches(3.3), Inches(3.2), b, size=16, color=GRAY)
    footer(s, 3)

    # 4 痛点
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "1｜情景交代", "為什麼需要這個系統？")
    textbox(
        s,
        Inches(0.6),
        Inches(1.55),
        Inches(12),
        Inches(0.9),
        "小巴有嚴格載客限制。乘客與司機往往只能盲猜剩餘座位，或花時間點算；若到站才發現滿載，更容易錯過轉乘。",
        size=15,
        color=GRAY,
    )
    pains = [
        ("痛點 1", "盲猜空位", "只能憑感覺估計，容易出錯。"),
        ("痛點 2", "手動點算慢", "反覆數座位，耗時又分心。"),
        ("痛點 3", "滿載才發現", "到車門才知道沒位，錯過轉乘。"),
    ]
    x = 0.6
    for tag, title, body in pains:
        shape(s, Inches(x), Inches(2.7), Inches(3.95), Inches(3.6), WHITE, line=LINE)
        shape(s, Inches(x), Inches(2.7), Inches(3.95), Inches(0.55), BLUE)
        textbox(s, Inches(x + 0.2), Inches(2.8), Inches(3.5), Inches(0.35), tag, size=14, bold=True, color=WHITE)
        textbox(s, Inches(x + 0.25), Inches(3.5), Inches(3.4), Inches(0.5), title, size=20, bold=True, color=BLUE)
        textbox(s, Inches(x + 0.25), Inches(4.3), Inches(3.4), Inches(1.5), body, size=15, color=GRAY)
        x += 4.15
    footer(s, 4)

    # 5 方案
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "1｜情景交代", "建議解難方案")
    rows = [
        ["步驟", "做法"],
        ["1", "每個座椅下方安裝壓力傳感器"],
        ["2", "有人坐下 → 剩餘座位 −1"],
        ["3", "離開後確認壓力穩定（正式版構想約 6 秒）→ 剩餘座位 +1"],
        ["4", "司機側與車門側顯示剩餘座位"],
        ["5", "司機側可再顯示座位圖：白=空、紅=有人"],
    ]
    table(s, rows, Inches(0.6), Inches(1.65), Inches(12.1), Inches(5.0), [Inches(1.4), Inches(10.7)])
    footer(s, 5)

    # 6 实物总览
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "2｜實物解釋", "課堂原型用到的實物")
    textbox(s, Inches(0.6), Inches(1.5), Inches(12), Inches(0.45), "正式版可對應約 18 座；課堂因環境限制，用精簡原型演示核心邏輯。", size=14, color=GRAY)
    rows = [
        ["實物", "作用"],
        ["micro:bit", "主控、點陣顯示剩餘座位、蜂鳴提示"],
        ["壓力傳感器 → P0", "類比讀取 0–1023；大於閾值視為有人"],
        ["指示燈 → P1", "有人亮、無人滅"],
        ["按鈕 A / B / A+B", "手動模擬坐下、離開、重置"],
    ]
    table(s, rows, Inches(0.6), Inches(2.15), Inches(12.1), Inches(4.4), [Inches(3.5), Inches(8.6)])
    footer(s, 6)

    # 7 传感器
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "2｜實物解釋", "P0 壓力傳感器")
    shape(s, Inches(0.6), Inches(1.7), Inches(5.95), Inches(4.7), BLUE_LT, line=LINE)
    textbox(s, Inches(0.9), Inches(2.0), Inches(5.3), Inches(0.45), "讀數含義", size=18, bold=True, color=BLUE)
    textbox(s, Inches(0.9), Inches(2.7), Inches(5.3), Inches(3.2), "pins.analogReadPin(P0)\n回傳 0–1023\n\n數值越大，通常壓力越大\n本原型：讀數 > 500 → 判定有人", size=16, color=GRAY)
    shape(s, Inches(6.8), Inches(1.7), Inches(5.95), Inches(4.7), WHITE, line=LINE)
    textbox(s, Inches(7.1), Inches(2.0), Inches(5.3), Inches(0.45), "怎麼調整", size=18, bold=True, color=BLUE)
    textbox(s, Inches(7.1), Inches(2.7), Inches(5.3), Inches(3.2), "太容易誤觸 → 閾值調高\n不容易觸發 → 閾值調低\n\n預設最大座位數：8\n預設壓力閾值：500", size=16, color=GRAY)
    footer(s, 7)

    # 8 灯和按钮
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "2｜實物解釋", "P1 指示燈與按鈕")
    rows = [
        ["元件", "操作 / 狀態", "結果"],
        ["P1 指示燈", "現在有人 = true / false", "亮 / 滅"],
        ["按鈕 A", "模擬有人坐下", "剩餘座位 −1，播坐下音"],
        ["按鈕 B", "模擬有人離開", "剩餘座位 +1，播離開音"],
        ["按鈕 A+B", "重置系統", "恢復滿座，清空上次狀態"],
    ]
    table(s, rows, Inches(0.6), Inches(1.7), Inches(12.1), Inches(4.8), [Inches(2.5), Inches(4.8), Inches(4.8)])
    footer(s, 8)

    # 9 视觉辅助
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "3｜疊加視覺輔助工具", "影片中建議使用的輔助方式")
    textbox(s, Inches(0.6), Inches(1.5), Inches(12), Inches(0.45), "評分要求：字幕、Highlight 等。匯報時說明我們在 Video 裡如何疊加。", size=14, color=GRAY)
    rows = [
        ["輔助工具", "用法"],
        ["段落字幕", "標出：情景 / 實物 / 編碼 / 演示"],
        ["名詞 Highlight", "標出 P0、P1、閾值 500、剩餘座位"],
        ["框選 / 箭頭", "指向傳感器、按鈕、點陣數字"],
        ["步驟編號", "主循環六步用 1–6 標在畫面"],
        ["重點字卡", "強調「邊沿檢測：只在狀態變化時改座位」"],
    ]
    table(s, rows, Inches(0.6), Inches(2.15), Inches(12.1), Inches(4.4), [Inches(3.2), Inches(8.9)])
    footer(s, 9)

    # 10 初始化 左文右图
    left_right(
        prs.slides.add_slide(blank),
        10,
        "4｜Micro:bit 編碼及解釋",
        "初始化（CAP 截圖）",
        [
            "現在有人 = false",
            "最大座位數 = 8",
            "剩餘座位 = 最大座位數",
            "壓力閾值 = 500",
            "點陣顯示初始座位數",
            "編程技術：變數設定",
        ],
        ASSETS / "code-init-hq.png",
        lead="上電後先顯示 8，代表系統就緒、座位全空。",
    )

    # 11 按钮 左文右图
    left_right(
        prs.slides.add_slide(blank),
        11,
        "4｜Micro:bit 編碼及解釋",
        "按鈕調試（CAP 截圖）",
        [
            "A：模擬坐下，座位 −1",
            "B：模擬離開，座位 +1",
            "A+B：重置滿座",
            "有邊界保護，避免座位數異常",
            "編程技術：事件處理 + if",
        ],
        ASSETS / "code-buttons-hq.png",
        lead="演示不方便反覆實坐時，用按鈕代替壓力變化。",
    )

    # 12 边沿概念
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "4｜Micro:bit 編碼及解釋", "主循環核心：邊沿檢測")
    textbox(s, Inches(0.6), Inches(1.5), Inches(12), Inches(0.55), "它不關心「一直有沒有人」，只關心狀態剛發生變化的瞬間。", size=15, color=GRAY)
    shape(s, Inches(0.6), Inches(2.25), Inches(5.95), Inches(4.15), BLUE_LT, line=LINE)
    textbox(s, Inches(0.9), Inches(2.55), Inches(5.3), Inches(0.45), "如果只看當前壓力？", size=18, bold=True, color=BLUE)
    textbox(s, Inches(0.9), Inches(3.25), Inches(5.3), Inches(2.7), "人一直坐著，「現在有人」一直為真，\n座位數會被反覆扣光。\n\n所以必須比較「上次」和「現在」。", size=15, color=GRAY)
    shape(s, Inches(6.8), Inches(2.25), Inches(5.95), Inches(4.15), WHITE, line=LINE)
    textbox(s, Inches(7.1), Inches(2.55), Inches(5.3), Inches(0.45), "正確做法", size=18, bold=True, color=BLUE)
    textbox(s, Inches(7.1), Inches(3.25), Inches(5.3), Inches(2.7), "上升沿：沒人 → 有人 = 剛坐下 → −1\n下降沿：有人 → 沒人 = 剛離開 → +1\n\n編程技術：if then else、布林狀態", size=15, color=GRAY)
    footer(s, 12)

    # 13 主循环 左文右图
    left_right(
        prs.slides.add_slide(blank),
        13,
        "4｜Micro:bit 編碼及解釋",
        "forever 主循環（CAP 截圖）",
        [
            "讀 P0，與閾值比較",
            "剛坐下 → 座位 −1 + 提示音",
            "剛離開 → 座位 +1 + 提示音",
            "記住「上次有人」",
            "寫入 P1 指示燈",
            "pause 200ms",
            "編程技術：Looping + if",
        ],
        ASSETS / "code-loop-hq.png",
        lead="右側為 MakeCode 完成品截圖；左側六步與積木註解對應。",
        numbered_list=True,
    )

    # 14 技术总结
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "4｜Micro:bit 編碼及解釋", "用到的編程技術總結")
    rows = [
        ["技術", "用在哪裡"],
        ["變數", "現在有人、上次有人、剩餘座位、閾值"],
        ["if then else", "邊界保護；剛坐下 / 剛離開判斷"],
        ["Looping（forever）", "持續讀傳感器並更新狀態"],
        ["事件處理", "按鈕 A / B / A+B"],
        ["類比 / 數位 I/O", "P0 讀壓力；P1 寫指示燈"],
        ["函式", "坐下提示音()、離開提示音()"],
    ]
    table(s, rows, Inches(0.6), Inches(1.65), Inches(12.1), Inches(5.0), [Inches(3.5), Inches(8.6)])
    footer(s, 14)

    # 15 演示
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "5｜利用實物演示", "演示操作步驟")
    rows = [
        ["步驟", "操作", "預期結果"],
        ["1", "上電", "點陣顯示 8"],
        ["2", "按 A，或對 P0 施壓", "座位減少，坐下提示音"],
        ["3", "按 B，或放開壓力", "座位增加，離開提示音"],
        ["4", "觀察 P1", "有人亮、無人滅"],
        ["5", "同時按 A+B", "重置回滿座"],
    ]
    table(s, rows, Inches(0.6), Inches(1.65), Inches(12.1), Inches(5.0), [Inches(1.3), Inches(5.2), Inches(5.6)])
    footer(s, 15)

    # 16 总结
    s = prs.slides.add_slide(blank)
    bg(s)
    page_header(s, "總結", "匯報收束")
    lines = [
        ("情景", "小巴空位難點算，需要即時剩餘座位資訊。"),
        ("實物 + 編碼", "P0 壓力判斷 + 邊沿檢測（if / forever）+ P1 指示。"),
        ("演示", "上電 → 坐下/離開 → 燈號變化 → 重置，完成閉環。"),
    ]
    y = 1.7
    for t, b in lines:
        shape(s, Inches(0.6), Inches(y), Inches(12.1), Inches(1.35), BLUE_LT, line=LINE)
        textbox(s, Inches(0.95), Inches(y + 0.35), Inches(2.4), Inches(0.5), t, size=18, bold=True, color=BLUE)
        textbox(s, Inches(3.5), Inches(y + 0.4), Inches(8.8), Inches(0.55), b, size=16, color=GRAY)
        y += 1.5
    textbox(s, Inches(0.6), Inches(6.4), Inches(12), Inches(0.4), "謝謝各位老師與同學。", size=16, bold=True, color=BLUE)
    footer(s, 16)

    OUT1.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT1)
    prs.save(OUT2)
    print(f"Wrote {OUT1.name} / {OUT2.name}, slides={len(prs.slides)}")
    return len(prs.slides)


if __name__ == "__main__":
    build()
