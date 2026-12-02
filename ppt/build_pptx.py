#!/usr/bin/env python3
"""Build SeatBoard presentation: 15+ slides, NO scoring-rules page."""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "site" / "assets"
OUT = ROOT / "ppt" / "SeatBoard_小巴剩餘座位監測.pptx"

INK = RGBColor(0x0B, 0x11, 0x17)
PANEL = RGBColor(0x15, 0x20, 0x2B)
PANEL2 = RGBColor(0x1C, 0x27, 0x33)
SAND = RGBColor(0xF3, 0xE7, 0xD3)
AMBER = RGBColor(0xFF, 0xB3, 0x47)
MINT = RGBColor(0x8E, 0xF0, 0xC8)
FOG = RGBColor(0xC9, 0xBE, 0xA8)
DIM = RGBColor(0x8A, 0x80, 0x70)
LINE = RGBColor(0x2A, 0x36, 0x42)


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


def accent(slide, left, top, width=Inches(0.5), height=Inches(0.07)):
    return rect(slide, left, top, width, height, fill=AMBER)


def kicker(slide, text):
    accent(slide, Inches(0.65), Inches(0.48))
    add_text(slide, Inches(1.3), Inches(0.38), Inches(11), Inches(0.35), text, size=13, bold=True, color=AMBER)


def heading(slide, text, top=Inches(0.85), size=32):
    add_text(slide, Inches(0.65), top, Inches(12.2), Inches(0.95), text, size=size, bold=True, color=SAND, font="Georgia")


def lead(slide, text, top=Inches(1.85), width=Inches(12)):
    add_text(slide, Inches(0.65), top, width, Inches(0.9), text, size=15, color=FOG)


def card(slide, left, top, width, height, title, body, title_color=AMBER):
    rect(slide, left, top, width, height, fill=PANEL, line=LINE)
    accent(slide, left + Inches(0.22), top + Inches(0.28), width=Inches(0.38))
    add_text(slide, left + Inches(0.22), top + Inches(0.45), width - Inches(0.4), Inches(0.45), title, size=18, bold=True, color=title_color, font="Georgia")
    add_text(slide, left + Inches(0.22), top + Inches(1.05), width - Inches(0.45), height - Inches(1.25), body, size=14, color=FOG)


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
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    set_run(run, size=12 if r == 0 else 13, bold=(r == 0 or c == 0), color=AMBER if r == 0 else SAND)
    return shape


def pic(slide, path, left, top, width):
    p = Path(path)
    if p.exists():
        return slide.shapes.add_picture(str(p), left, top, width=width)
    return None


def footer(slide, text):
    add_text(slide, Inches(0.65), Inches(7.05), Inches(12), Inches(0.3), text, size=11, color=DIM)


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # 1 Cover
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    rect(s, Inches(0), Inches(0), Inches(0.18), Inches(7.5), fill=AMBER)
    rect(s, Inches(8.9), Inches(0), Inches(4.433), Inches(7.5), fill=PANEL)
    add_text(s, Inches(0.85), Inches(1.55), Inches(7.5), Inches(0.4), "MICRO:BIT 專題原型 · SEATBOARD", size=14, bold=True, color=AMBER)
    add_text(s, Inches(0.85), Inches(2.15), Inches(7.6), Inches(1.6), "小巴剩餘座位監測", size=46, bold=True, color=SAND, font="Georgia")
    add_text(s, Inches(0.85), Inches(4.0), Inches(7.4), Inches(1.1), "用壓力傳感器與邊沿檢測，\n讓司機與候車乘客一眼看清還有多少空位。", size=18, color=FOG)
    add_text(s, Inches(9.25), Inches(2.3), Inches(3.8), Inches(0.4), "剩餘座位", size=14, bold=True, color=DIM)
    add_text(s, Inches(9.25), Inches(2.85), Inches(3.8), Inches(1.0), "08", size=72, bold=True, color=MINT, font="Consolas")
    add_text(s, Inches(9.25), Inches(4.2), Inches(3.8), Inches(1.5), "原型設定\n最大 8 座\n壓力閾值 500\nP0 傳感器 · P1 指示燈", size=15, color=FOG)
    footer(s, "共 20 頁｜不含評分規則")

    # 2 Agenda
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "02  ·  目錄")
    heading(s, "今天會講什麼")
    agenda = [
        ["段落", "內容"],
        ["01–04", "封面、目錄、情境背景、痛點"],
        ["05–07", "解難方案、正式版構想、課堂原型說明"],
        ["08–10", "硬體總覽、P0 傳感器、P1 指示燈與按鈕"],
        ["11–14", "程式：初始化、按鈕調試與截圖"],
        ["15–18", "主循環邊沿檢測、六步驟、截圖、技術總結"],
        ["19–20", "實物演示步驟與結語"],
    ]
    add_table(s, agenda, Inches(0.65), Inches(2.2), Inches(12.0), Inches(4.4), [Inches(2.2), Inches(9.8)])
    footer(s, "簡報僅含專題內容，不含評分規則頁")

    # 3 Scenario place/people
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "03  ·  情境背景")
    heading(s, "地點與人物")
    lead(s, "場景設定在日常小巴通勤：車廂內要專心駕駛，車站候車處需要快速決策。")
    card(s, Inches(0.65), Inches(2.9), Inches(5.9), Inches(3.5), "地點", "• 小巴車廂內部\n• 車站／路邊候車處\n• 車門側是乘客取資訊的關鍵位置\n• 駕駛位需要一眼可讀的狀態")
    card(s, Inches(6.85), Inches(2.9), Inches(5.9), Inches(3.5), "人物", "• 司機：不便反覆回頭點算座位\n• 候車乘客：要決定上不上車或改轉乘\n• 雙方都需要「剩餘座位」這個共同資訊")
    footer(s, "03 / 20")

    # 4 Pain points
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "04  ·  情境痛點")
    heading(s, "為什麼現況不夠好？")
    lead(s, "小巴載客有嚴格限制。沒有即時座位資訊時，猜測與等待會浪費時間。")
    pains = [
        ("盲猜空位", "司機與乘客只能憑感覺估計，容易出錯。"),
        ("手動點算耗時", "開車前後來回數座位，分散注意力。"),
        ("滿載才發現", "等到車門才知道沒位，轉乘時機已錯過。"),
        ("資訊不同步", "車內狀態與候車乘客看不到同一套數字。"),
    ]
    positions = [(0.65, 2.85), (6.85, 2.85), (0.65, 5.0), (6.85, 5.0)]
    for (x, y), (t, b) in zip(positions, pains):
        card(s, Inches(x), Inches(y), Inches(5.9), Inches(1.85), t, b)
    footer(s, "04 / 20")

    # 5 Solution
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "05  ·  解難方案")
    heading(s, "每個座位感知壓力，雙端同步顯示")
    lead(s, "核心想法：把「有沒有人坐」變成可計算的訊號，再轉成剩餘座位數。")
    steps = [
        ["步驟", "做法"],
        ["1", "每個座椅下方安裝壓力傳感器"],
        ["2", "有人坐下 → 剩餘座位 −1"],
        ["3", "離開後確認壓力穩定（構想約 6 秒）→ 剩餘座位 +1"],
        ["4", "司機側與車門側各有人數顯示屏"],
        ["5", "司機側可再加座位圖示板：白=空、紅=有人"],
    ]
    add_table(s, steps, Inches(0.65), Inches(2.85), Inches(12.0), Inches(4.0), [Inches(1.2), Inches(10.8)])
    footer(s, "05 / 20")

    # 6 Formal concept
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "06  ·  正式版構想")
    heading(s, "一輛小巴、一套座位狀態系統")
    lead(s, "正式版以香港小巴常見客位數為參考（約 18 位，不含司機）。")
    card(s, Inches(0.65), Inches(2.9), Inches(3.9), Inches(3.7), "車載主控", "每輛小巴一台 micro:bit（或同級主控）統一管理座位狀態與顯示輸出。")
    card(s, Inches(4.75), Inches(2.9), Inches(3.9), Inches(3.7), "傳感器編號", "座位由前到後編號 1–18，每個壓力傳感器對應一個座位，坐下 −1、離開 +1。")
    card(s, Inches(8.85), Inches(2.9), Inches(3.9), Inches(3.7), "雙屏顯示", "車門側：剩餘座位數\n司機側：剩餘座位數 + 座位圖示總覽（白空紅占）")
    footer(s, "06 / 20")

    # 7 Prototype note
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "07  ·  課堂原型說明")
    heading(s, "環境限制下的可演示版本")
    lead(s, "由於課堂環境無法裝齊 18 路傳感器，本專題用精簡原型完整示範核心邏輯。")
    rows = [
        ["正式版", "課堂原型"],
        ["18 個座位傳感器", "1 路壓力輸入（P0）+ 按鈕模擬"],
        ["雙端專用顯示屏", "micro:bit 點陣顯示剩餘座位"],
        ["離開確認約 6 秒", "邊沿檢測 + pause 200ms（防抖原型）"],
        ["座位圖示總覽", "P1 指示燈表示當前是否有人"],
    ]
    add_table(s, rows, Inches(0.65), Inches(2.85), Inches(12.0), Inches(3.8), [Inches(6.0), Inches(6.0)])
    footer(s, "07 / 20｜先證明邏輯正確，再擴展到多座位")

    # 8 Hardware overview
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "08  ·  硬體總覽")
    heading(s, "原型需要哪些零件？")
    items = [
        ("micro:bit", "主控、點陣顯示、蜂鳴提示、按鈕輸入"),
        ("壓力傳感器 → P0", "類比讀取 0–1023，判斷是否有人坐下"),
        ("指示燈 → P1", "數位輸出：有人高電平，無人低電平"),
        ("板載按鈕 A / B", "手動模擬坐下、離開與重置，方便演示"),
    ]
    y = 2.15
    for title, body in items:
        rect(s, Inches(0.65), Inches(y), Inches(12.0), Inches(1.05), fill=PANEL, line=LINE)
        add_text(s, Inches(0.95), Inches(y + 0.28), Inches(3.2), Inches(0.5), title, size=18, bold=True, color=AMBER)
        add_text(s, Inches(4.3), Inches(y + 0.3), Inches(8.0), Inches(0.5), body, size=16, color=FOG)
        y += 1.15
    footer(s, "08 / 20")

    # 9 Sensor detail
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "09  ·  硬體細節｜壓力傳感器")
    heading(s, "P0：把「有沒有人」變成數字")
    lead(s, "analogReadPin 回傳 0–1023。超過壓力閾值就判定為有人坐著。")
    card(s, Inches(0.65), Inches(2.9), Inches(5.9), Inches(3.5), "讀取方式", "pins.analogReadPin(AnalogPin.P0)\n\n數值越大，通常代表壓力越大。\n本原型預設閾值 = 500。")
    card(s, Inches(6.85), Inches(2.9), Inches(5.9), Inches(3.5), "怎麼調閾值", "太容易誤觸 → 把閾值調高\n不容易觸發 → 把閾值調低\n\n現場依傳感器靈敏度微調即可。")
    footer(s, "09 / 20")

    # 10 LED + buttons hardware
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "10  ·  硬體細節｜指示燈與按鈕")
    heading(s, "P1 顯示占用，按鈕負責調試")
    card(s, Inches(0.65), Inches(2.1), Inches(6.0), Inches(4.5), "P1 指示燈", "digitalWritePin(DigitalPin.P1, 現在有人 ? 1 : 0)\n\n• 有人：輸出 1（亮）\n• 無人：輸出 0（滅）\n\n這讓「當前占用狀態」不只能看數字，也能看燈號。")
    card(s, Inches(6.9), Inches(2.1), Inches(5.8), Inches(4.5), "按鈕用途", "A：模擬有人坐下\nB：模擬有人離開\nA+B：重置系統\n\n當演示不方便反覆實坐時，用按鍵完整走完流程。")
    footer(s, "10 / 20")

    # 11 Init code
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "11  ·  程式｜初始化")
    heading(s, "開機時先把預設值設好")
    lead(s, "上電後先看到數字 8，代表系統就緒、座位全空。")
    init_rows = [
        ["設置", "含義"],
        ["現在有人 = false", "開機預設當作「沒人坐著」"],
        ["最大座位數 = 8", "本原型管理的座位總數"],
        ["剩餘座位 = 最大座位數", "開機時全部空閒"],
        ["壓力閾值 = 500", "P0 讀數 > 500 才判定有人"],
        ["顯示剩餘座位", "點陣先亮出初始數字，確認啟動成功"],
    ]
    add_table(s, init_rows, Inches(0.65), Inches(2.85), Inches(12.0), Inches(3.9), [Inches(4.2), Inches(7.8)])
    footer(s, "11 / 20")

    # 12 Init screenshot
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "12  ·  程式截圖｜初始化")
    heading(s, "MakeCode：當啟動時")
    lead(s, "對應積木：設定變數 → 顯示初始剩餘座位。")
    pic(s, ASSETS / "code-init-hq.png", Inches(2.4), Inches(2.5), Inches(8.5))
    footer(s, "12 / 20")

    # 13 Buttons code
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "13  ·  程式｜按鈕手動調試")
    heading(s, "A 坐下、B 離開、A+B 重置")
    lead(s, "每個操作都有邊界保護，避免座位數變成負數或超過上限。")
    buttons = [
        ["按鈕", "作用", "保護條件"],
        ["A", "模擬坐下：座位 −1，播坐下音，顯示剩餘座位", "僅當剩餘座位 > 0"],
        ["B", "模擬離開：座位 +1，播離開音，顯示剩餘座位", "僅當剩餘座位 < 最大值"],
        ["A+B", "重置：恢復滿座、清空上次有人、顯示圖案與數字", "方便重新開始演示"],
    ]
    add_table(s, buttons, Inches(0.65), Inches(2.85), Inches(12.0), Inches(3.6), [Inches(1.3), Inches(7.2), Inches(3.5)])
    footer(s, "13 / 20｜使用 if 條件判斷保護邊界")

    # 14 Buttons screenshot
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "14  ·  程式截圖｜按鈕事件")
    heading(s, "MakeCode：按鈕 A / B / A+B")
    lead(s, "左側說明與右側積木對照，方便影片做字幕與 Highlight。")
    pic(s, ASSETS / "code-buttons-hq.png", Inches(3.2), Inches(2.35), Inches(7.0))
    footer(s, "14 / 20")

    # 15 Main loop concept
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "15  ·  程式｜主循環核心概念")
    heading(s, "邊沿檢測：只在狀態變化時改座位")
    lead(s, "不關心「一直有沒有人」，只關心剛坐下 / 剛離開這兩個瞬間。")
    card(s, Inches(0.65), Inches(2.9), Inches(5.9), Inches(3.5), "為什麼不能只看當前壓力？", "如果「現在有人」為真就一直 −1，人坐著不動也會把座位數扣光。\n\n所以要比較「上次」與「現在」。")
    card(s, Inches(6.85), Inches(2.9), Inches(5.9), Inches(3.5), "兩個關鍵邊沿", "上升沿：上次沒人 → 現在有人 = 剛坐下\n\n下降沿：上次有人 → 現在沒人 = 剛離開")
    footer(s, "15 / 20")

    # 16 Main loop steps + screenshot (expand to ensure 16+)
    # Actually user asked 15+. Let me make more pages - I'll add loop steps, loop screenshot, techniques, demo, closing = more than 16

    # Recalculate - I already have 15 slides before this comment's "15". Let me continue numbering properly.
    # Current count: 1 cover, 2 agenda, 3 place, 4 pain, 5 solution, 6 formal, 7 prototype, 8 hw, 9 sensor, 10 led, 11 init, 12 init shot, 13 buttons, 14 btn shot, 15 edge concept = 15
    # Add: 16 loop steps, 17 loop screenshot, 18 techniques, 19 demo, 20 closing = 20 pages

    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "16  ·  程式｜主循環六步驟")
    heading(s, "forever 裡每輪做什麼")
    steps = [
        ["步驟", "做什麼"],
        ["1", "讀 P0 壓力，和閾值比，得到「現在有人」"],
        ["2", "現在有人 + 上次沒人 → 剛坐下，座位 −1，播提示音"],
        ["3", "現在沒人 + 上次有人 → 剛離開，座位 +1，播提示音"],
        ["4", "把「現在」存成「上次」，下一輪繼續比"],
        ["5", "P1 燈：有人亮、無人滅"],
        ["6", "暫停 200ms，避免誤觸發"],
    ]
    add_table(s, steps, Inches(0.65), Inches(2.2), Inches(12.0), Inches(4.7), [Inches(1.2), Inches(10.8)])
    footer(s, "16 / 20")

    # 17 loop screenshot
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "17  ·  程式截圖｜主循環")
    heading(s, "MakeCode：重複無限次")
    lead(s, "積木註解 1–6 與前頁步驟一一對應。")
    pic(s, ASSETS / "code-loop-hq.png", Inches(2.6), Inches(2.35), Inches(8.2))
    footer(s, "17 / 20")

    # 18 techniques
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "18  ·  編程技術總結")
    heading(s, "這個專題用到哪些技術？")
    tech = [
        ["技術", "用在哪裡"],
        ["變數", "現在有人、上次有人、剩餘座位、最大座位數、壓力閾值"],
        ["條件判斷 if", "坐下/離開邊界保護；邊沿檢測兩個 if"],
        ["無限循環 forever", "持續讀傳感器並更新狀態"],
        ["事件處理", "按鈕 A / B / A+B 被按下時執行"],
        ["類比輸入 / 數位輸出", "P0 讀壓力；P1 寫指示燈"],
        ["函式", "坐下提示音()、離開提示音()"],
    ]
    add_table(s, tech, Inches(0.65), Inches(2.2), Inches(12.0), Inches(4.7), [Inches(3.5), Inches(8.5)])
    footer(s, "18 / 20")

    # 19 demo steps
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "19  ·  實物演示步驟")
    heading(s, "拍影片時可以這樣操作")
    demo = [
        ["步驟", "操作與預期"],
        ["1", "上電：點陣顯示 8，表示滿座可用"],
        ["2", "按 A 或對 P0 施壓：剩餘座位減少，聽到坐下提示音"],
        ["3", "按 B 或放開壓力：剩餘座位增加，聽到離開提示音"],
        ["4", "觀察 P1：有人時亮、無人時滅"],
        ["5", "同時按 A+B：系統重置回滿座並清空狀態"],
    ]
    add_table(s, demo, Inches(0.65), Inches(2.2), Inches(12.0), Inches(4.5), [Inches(1.2), Inches(10.8)])
    footer(s, "19 / 20｜建議影片順序：情景 → 實物 → 編碼 → 演示")

    # 20 closing
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    rect(s, Inches(0), Inches(0), Inches(0.18), Inches(7.5), fill=AMBER)
    kicker(s, "20  ·  結語")
    heading(s, "SeatBoard：讓剩餘座位看得見")
    lead(s, "從痛點出發，用壓力感知與邊沿檢測，做出可演示的 micro:bit 原型。")
    card(s, Inches(0.65), Inches(2.9), Inches(3.9), Inches(3.4), "解決什麼", "減少盲猜與點算\n讓司機與乘客共享同一套座位資訊")
    card(s, Inches(4.75), Inches(2.9), Inches(3.9), Inches(3.4), "怎麼做到", "P0 壓力判斷\n邊沿檢測改座位數\n點陣 + P1 即時反饋")
    card(s, Inches(8.85), Inches(2.9), Inches(3.9), Inches(3.4), "下一步", "擴到多座位傳感器\n加入離開確認延時\n接上車門/司機雙屏")
    footer(s, "20 / 20｜Thank you")

    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    print(f"Wrote {OUT} with {len(prs.slides)} slides")
    return len(prs.slides)


if __name__ == "__main__":
    build()
