#!/usr/bin/env python3
"""Build a polished SeatBoard presentation PPTX (6 slides)."""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu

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
LINE = RGBColor(0x2A, 0x36, 0x42)
DIM = RGBColor(0x8A, 0x80, 0x70)


def set_run(run, size=18, bold=False, color=SAND, font="Calibri"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font


def add_text(slide, left, top, width, height, text, *, size=18, bold=False, color=SAND, font="Calibri", align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    try:
        tf._txBody.bodyPr.set("anchor", {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}[anchor])
    except Exception:
        pass
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(4)
        run = p.add_run()
        run.text = line
        set_run(run, size=size, bold=bold, color=color, font=font)
    return box


def paint_bg(slide, color=INK):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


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


def heading(slide, text, top=Inches(0.85)):
    add_text(slide, Inches(0.65), top, Inches(12), Inches(1.0), text, size=34, bold=True, color=SAND, font="Georgia")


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
            cell.margin_top = Inches(0.06)
            cell.margin_bottom = Inches(0.06)
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    set_run(run, size=12 if r == 0 else 13, bold=(r == 0 or c == 0), color=AMBER if r == 0 else SAND)
    return shape


def pic(slide, path, left, top, width):
    p = Path(path)
    if p.exists():
        return slide.shapes.add_picture(str(p), left, top, width=width)
    return None


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ===== 1 Cover =====
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    rect(s, Inches(0), Inches(0), Inches(0.18), Inches(7.5), fill=AMBER)
    rect(s, Inches(8.8), Inches(0), Inches(4.533), Inches(7.5), fill=PANEL)
    add_text(s, Inches(0.85), Inches(1.55), Inches(7.5), Inches(0.4), "MICRO:BIT 專題原型 · SEATBOARD", size=14, bold=True, color=AMBER)
    add_text(s, Inches(0.85), Inches(2.1), Inches(7.6), Inches(1.8), "小巴剩餘座位監測", size=48, bold=True, color=SAND, font="Georgia")
    add_text(
        s,
        Inches(0.85),
        Inches(4.1),
        Inches(7.4),
        Inches(1.2),
        "用壓力傳感器與邊沿檢測，讓司機與候車乘客\n一眼看清還有多少空位。",
        size=18,
        color=FOG,
    )
    add_text(s, Inches(9.2), Inches(2.2), Inches(3.8), Inches(0.4), "剩餘座位", size=14, bold=True, color=DIM)
    add_text(s, Inches(9.2), Inches(2.7), Inches(3.8), Inches(1.0), "08", size=72, bold=True, color=MINT, font="Consolas")
    add_text(s, Inches(9.2), Inches(4.0), Inches(3.8), Inches(1.4), "原型設定\n最大 8 座\n壓力閾值 500\nP0 傳感器 · P1 指示燈", size=15, color=FOG)
    add_text(s, Inches(0.85), Inches(6.55), Inches(11), Inches(0.35), "簡報結構：封面 → 主循環 → 按鈕調試 → 初始化 → 情境方案 → 評分規則", size=12, color=DIM)

    # ===== 2 Main loop =====
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "02  ·  程式說明｜主循環 forever")
    heading(s, "只抓「剛坐下 / 剛離開」這兩個瞬間")
    add_text(
        s,
        Inches(0.65),
        Inches(1.85),
        Inches(6.2),
        Inches(0.9),
        "不關心「一直有沒有人」，只關心狀態剛發生變化。用「現在有人」與「上次有人」做邊沿檢測，避免人一直坐著就一直扣座位。",
        size=14,
        color=FOG,
    )
    steps = [
        ["步驟", "做什麼"],
        ["1", "讀 P0 壓力，和閾值比，得到「現在有人」"],
        ["2", "現在有人 + 上次沒人 → 剛坐下，座位 −1，播提示音"],
        ["3", "現在沒人 + 上次有人 → 剛離開，座位 +1，播提示音"],
        ["4", "把「現在」存成「上次」，下一輪繼續比"],
        ["5", "P1 燈：有人亮、無人滅"],
        ["6", "暫停 200ms，避免誤觸發"],
    ]
    add_table(s, steps, Inches(0.65), Inches(2.85), Inches(6.2), Inches(4.2), [Inches(0.85), Inches(5.35)])
    pic(s, ASSETS / "code-loop-hq.png", Inches(7.1), Inches(1.85), Inches(5.6))

    # ===== 3 Buttons =====
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "03  ·  程式說明｜按鈕手動調試")
    heading(s, "用按鍵代替暫時無法反覆實坐的測試")
    add_text(
        s,
        Inches(0.65),
        Inches(1.85),
        Inches(6.3),
        Inches(0.85),
        "演示時不好反覆坐：A=坐下、B=離開、A+B=重置。每個操作都有邊界保護，不會讓座位數小於 0 或超過最大值。",
        size=14,
        color=FOG,
    )
    buttons = [
        ["按鈕", "作用", "保護條件"],
        ["A", "模擬坐下：座位 −1，播坐下音，顯示剩餘座位", "僅當剩餘座位 > 0"],
        ["B", "模擬離開：座位 +1，播離開音，顯示剩餘座位", "僅當剩餘座位 < 最大值"],
        ["A+B", "重置：恢復滿座、清空上次有人、顯示圖案與數字", "方便重新開始演示"],
    ]
    add_table(s, buttons, Inches(0.65), Inches(2.9), Inches(6.4), Inches(3.5), [Inches(0.9), Inches(3.5), Inches(2.0)])
    pic(s, ASSETS / "code-buttons-hq.png", Inches(7.3), Inches(1.85), Inches(5.4))

    # ===== 4 Init =====
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "04  ·  程式說明｜初始化 on start")
    heading(s, "開機時先把預設數值設好")
    add_text(
        s,
        Inches(0.65),
        Inches(1.85),
        Inches(6.3),
        Inches(0.85),
        "上電後先看到數字 8，說明系統就緒、座位全空。傳感器讀數超過 500 才算有人；現場太靈敏或太遲鈍，就調這個閾值。",
        size=14,
        color=FOG,
    )
    init_rows = [
        ["設置", "含義"],
        ["現在有人 = false", "開機預設當作「沒人坐著」"],
        ["最大座位數 = 8", "本原型管理的座位總數"],
        ["剩餘座位 = 最大座位數", "開機時全部空閒，顯示滿座可用"],
        ["壓力閾值 = 500", "P0 讀數 > 500 才判定有人（0–1023）"],
        ["顯示剩餘座位", "點陣先亮出初始數字，確認啟動成功"],
    ]
    add_table(s, init_rows, Inches(0.65), Inches(2.85), Inches(6.4), Inches(4.0), [Inches(2.5), Inches(3.9)])
    pic(s, ASSETS / "code-init-hq.png", Inches(7.3), Inches(2.0), Inches(5.4))

    # ===== 5 Scenario =====
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "05  ·  專案環境與情境")
    heading(s, "小巴與車站：從痛點到解難方案")

    blocks = [
        (
            "情境背景",
            "地點：小巴與車站\n人物：司機與乘客\n\n痛點：嚴格載客限制下，雙方只能盲猜或手動點算剩餘座位；滿載時乘客還可能錯過轉乘。",
        ),
        (
            "建議方案",
            "• 每個座椅下方安裝壓力傳感器\n• 有人坐下 → 剩餘座位 −1\n• 離開並確認約 6 秒 → 座位 +1\n• 司機側與車門側同步顯示剩餘座位",
        ),
        (
            "編程構想",
            "• 每輛小巴一台 micro:bit\n• 正式版可對應約 18 個客位\n• 座位 1–18 對應傳感器編號\n• 司機側座位圖：白=空、紅=有人\n• 課堂原型：按鈕 + 單一路徑代替完整車載",
        ),
    ]
    xs = [0.65, 4.75, 8.85]
    for x, (title, body) in zip(xs, blocks):
        rect(s, Inches(x), Inches(2.1), Inches(3.85), Inches(4.7), fill=PANEL, line=LINE)
        accent(s, Inches(x + 0.25), Inches(2.35), width=Inches(0.4))
        add_text(s, Inches(x + 0.25), Inches(2.55), Inches(3.35), Inches(0.45), title, size=18, bold=True, color=AMBER, font="Georgia")
        add_text(s, Inches(x + 0.25), Inches(3.15), Inches(3.35), Inches(3.4), body, size=14, color=FOG)

    # ===== 6 Rules (PPT only) =====
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "06  ·  評分規則與注意事項（僅簡報｜勿拍入視頻）")
    heading(s, "Video 評分 100 分 · 四個部份順序")
    add_text(s, Inches(0.65), Inches(1.85), Inches(12), Inches(0.35), "目的", size=14, bold=True, color=AMBER)
    add_text(
        s,
        Inches(0.65),
        Inches(2.2),
        Inches(12.2),
        Inches(1.35),
        "1. 讓學生在教師指導下進行小型專題研習，具備基本專題技巧。\n"
        "2. 認識視頻製作及 Micro:bit 編碼技術基本概念與應用。\n"
        "3. 探索並應用 Micro:bit 編碼知識，實踐於個人或行業場景。\n"
        "4. 從情景交代、概念實物解釋、視覺輔助、編碼解釋到實物演示，完整達成研習目的。",
        size=13,
        color=FOG,
    )
    score = [
        ["項目", "任務", "分數"],
        ["情景交代", "用 Video 交代建議情景（文字版交代到也可以）", "20"],
        ["實物解釋", "Video 裡用 Micro:bit 及傳感器作概念實物解釋", "20"],
        ["疊加視覺輔助", "字幕、Highlight 等疊加視覺輔助工具", "20"],
        ["Micro:bit 編碼及解釋", "解釋編碼做法與技術（if / loop 等），附 CAP 成品圖", "20"],
        ["利用實物演示", "Video 裡利用實物作解答演示", "20"],
    ]
    add_table(s, score, Inches(0.65), Inches(3.7), Inches(12.1), Inches(2.7), [Inches(2.5), Inches(8.2), Inches(1.4)])
    add_text(
        s,
        Inches(0.65),
        Inches(6.55),
        Inches(12.1),
        Inches(0.55),
        "注意：Video 需分四個部份順序顯示——①情景交代 ②概念實物解釋 ③Micro:bit 編碼及解釋 ④實物演示。總片長不得多於三分鐘。本頁規則勿拍入視頻。",
        size=12,
        bold=True,
        color=AMBER,
    )

    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    build()
