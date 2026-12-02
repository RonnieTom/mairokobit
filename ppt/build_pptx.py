#!/usr/bin/env python3
"""Build a polished SeatBoard presentation PPTX from the project outline."""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import nsmap
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt, Emu

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "site" / "assets"
OUT = ROOT / "ppt" / "SeatBoard_小巴剩餘座位監測.pptx"

INK = RGBColor(0x10, 0x16, 0x1C)
PANEL = RGBColor(0x15, 0x20, 0x2B)
SAND = RGBColor(0xF3, 0xE7, 0xD3)
AMBER = RGBColor(0xFF, 0xB3, 0x47)
MINT = RGBColor(0x8E, 0xF0, 0xC8)
FOG = RGBColor(0xC9, 0xBE, 0xA8)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE = RGBColor(0x2A, 0x36, 0x42)


def set_run(run, size=18, bold=False, color=SAND, font="Manrope"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font


def add_textbox(slide, left, top, width, height, text, *, size=18, bold=False, color=SAND, font="Manrope", align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    set_run(run, size=size, bold=bold, color=color, font=font)
    return box


def add_paragraph(tf, text, *, size=16, bold=False, color=SAND, font="Manrope", space_before=6, space_after=4, align=PP_ALIGN.LEFT):
    p = tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    run = p.add_run()
    run.text = text
    set_run(run, size=size, bold=bold, color=color, font=font)
    return p


def paint_bg(slide, color=INK):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def accent_bar(slide, left, top, width=Inches(0.55), height=Inches(0.06)):
    shape = slide.shapes.add_shape(1, left, top, width, height)  # rectangle
    shape.fill.solid()
    shape.fill.fore_color.rgb = AMBER
    shape.line.fill.background()
    return shape


def kicker(slide, text, left=Inches(0.7), top=Inches(0.45)):
    accent_bar(slide, left, top + Inches(0.12))
    add_textbox(slide, left + Inches(0.7), top, Inches(10), Inches(0.35), text, size=12, bold=True, color=AMBER)


def title(slide, text, left=Inches(0.7), top=Inches(0.85), width=Inches(12)):
    add_textbox(slide, left, top, width, Inches(1.1), text, size=36, bold=True, color=SAND, font="Georgia")


def panel(slide, left, top, width, height, color=PANEL):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.color.rgb = LINE
    shape.line.width = Pt(1)
    return shape


def add_table(slide, rows, cols, left, top, width, height, data, col_widths=None):
    table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    table = table_shape.table
    if col_widths:
        for i, w in enumerate(col_widths):
            table.columns[i].width = w
    for r in range(rows):
        for c in range(cols):
            cell = table.cell(r, c)
            cell.text = data[r][c]
            cell.fill.solid()
            cell.fill.fore_color.rgb = PANEL if r else RGBColor(0x1C, 0x27, 0x33)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT
                for run in p.runs:
                    set_run(run, size=13 if r else 12, bold=(r == 0 or c == 0), color=AMBER if r == 0 else SAND)
            # soften borders via cell margins
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
    return table_shape


def add_picture_safe(slide, path, left, top, width):
    if Path(path).exists():
        return slide.shapes.add_picture(str(path), left, top, width=width)
    return None


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # -------- Slide 1: Title --------
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    panel(s, Inches(0), Inches(0), Inches(13.333), Inches(7.5), INK)
    # decorative side glow
    glow = s.shapes.add_shape(1, Inches(0), Inches(0), Inches(0.18), Inches(7.5))
    glow.fill.solid()
    glow.fill.fore_color.rgb = AMBER
    glow.line.fill.background()

    add_textbox(s, Inches(0.9), Inches(1.7), Inches(10), Inches(0.4), "MICRO:BIT 專題原型", size=14, bold=True, color=AMBER)
    add_textbox(s, Inches(0.9), Inches(2.15), Inches(11.5), Inches(1.6), "SeatBoard\n小巴剩餘座位監測", size=48, bold=True, color=SAND, font="Georgia")
    add_textbox(
        s,
        Inches(0.9),
        Inches(4.2),
        Inches(10),
        Inches(1.0),
        "用壓力傳感器與邊沿檢測，讓司機與候車乘客一眼看清還有多少空位。",
        size=18,
        color=FOG,
    )
    add_textbox(s, Inches(0.9), Inches(6.5), Inches(11), Inches(0.4), "情境 → 方案 → 初始化 → 按鈕調試 → 主循環｜評分規則見最後一頁", size=13, color=FOG)

    # -------- Slide 2: Main loop --------
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "02  ·  程式說明｜主循環")
    title(s, "只抓「剛坐下 / 剛離開」這兩個瞬間")
    add_textbox(
        s,
        Inches(0.7),
        Inches(1.95),
        Inches(6.3),
        Inches(1.1),
        "它不關心「一直有沒有人」，只關心狀態剛發生變化。用現在有人與上次有人做邊沿檢測，避免一直坐著就一直扣座位。",
        size=15,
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
    add_table(
        s,
        len(steps),
        2,
        Inches(0.7),
        Inches(3.15),
        Inches(6.3),
        Inches(3.9),
        steps,
        col_widths=[Inches(0.9), Inches(5.4)],
    )
    add_picture_safe(s, ASSETS / "code-loop-hq.png", Inches(7.2), Inches(1.95), Inches(5.5))

    # -------- Slide 3: Buttons --------
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "03  ·  程式說明｜按鈕調試")
    title(s, "用按鍵代替暫時無法反覆實坐的測試")
    add_textbox(
        s,
        Inches(0.7),
        Inches(1.95),
        Inches(6.4),
        Inches(1.0),
        "A 模擬坐下、B 模擬離開；A+B 重置系統。每個操作都有邊界保護，不會讓座位數小於 0 或超過最大值。",
        size=15,
        color=FOG,
    )
    buttons = [
        ["按鈕", "作用", "保護條件"],
        ["A", "模擬坐下：座位 −1，播坐下音，顯示剩餘座位", "僅當剩餘座位 > 0"],
        ["B", "模擬離開：座位 +1，播離開音，顯示剩餘座位", "僅當剩餘座位 < 最大值"],
        ["A+B", "重置：恢復滿座、清空上次有人、顯示圖案與數字", "方便重新開始演示"],
    ]
    add_table(
        s,
        len(buttons),
        3,
        Inches(0.7),
        Inches(3.2),
        Inches(6.5),
        Inches(3.4),
        buttons,
        col_widths=[Inches(0.9), Inches(3.5), Inches(2.1)],
    )
    add_picture_safe(s, ASSETS / "code-buttons-hq.png", Inches(7.4), Inches(1.95), Inches(5.3))

    # -------- Slide 4: Init --------
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "04  ·  程式說明｜初始化")
    title(s, "開機時先把預設數值設好")
    add_textbox(
        s,
        Inches(0.7),
        Inches(1.95),
        Inches(6.4),
        Inches(1.0),
        "上電後先看到數字 8，說明系統就緒、座位全空。傳感器讀數超過 500 才算有人；現場太靈敏或太遲鈍，就調這個閾值。",
        size=15,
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
    add_table(
        s,
        len(init_rows),
        2,
        Inches(0.7),
        Inches(3.15),
        Inches(6.4),
        Inches(3.8),
        init_rows,
        col_widths=[Inches(2.5), Inches(3.9)],
    )
    add_picture_safe(s, ASSETS / "code-init-hq.png", Inches(7.3), Inches(2.1), Inches(5.4))

    # -------- Slide 5: Scenario / environment --------
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "05  ·  專案環境與情境")
    title(s, "小巴與車站：從痛點到解難方案")

    # three columns
    cols = [
        (
            "情境背景",
            [
                "地點：小巴與車站",
                "人物：司機與乘客",
                "痛點：嚴格載客限制下，雙方只能盲猜或手動點算剩餘座位；滿載時乘客還可能錯過轉乘。",
            ],
        ),
        (
            "建議方案",
            [
                "每個座椅下方安裝壓力傳感器",
                "有人坐下 → 剩餘座位 −1",
                "壓力確認離開約 6 秒後 → 剩餘座位 +1",
                "司機側與車門側同步顯示剩餘座位",
            ],
        ),
        (
            "編程構想（正式版）",
            [
                "每輛小巴一台 micro:bit 管理座位狀態",
                "香港小巴常見客位約 18（不含司機）",
                "座位 1–18 對應傳感器編號",
                "司機側加座位圖示板：白=空、紅=有人",
                "課堂原型：以按鈕與單一路徑代替完整車載環境",
            ],
        ),
    ]
    x_positions = [0.7, 4.8, 8.9]
    for x, (head, bullets) in zip(x_positions, cols):
        panel(s, Inches(x), Inches(2.15), Inches(3.8), Inches(4.7))
        add_textbox(s, Inches(x + 0.25), Inches(2.35), Inches(3.3), Inches(0.45), head, size=18, bold=True, color=AMBER, font="Georgia")
        box = s.shapes.add_textbox(Inches(x + 0.25), Inches(2.9), Inches(3.3), Inches(3.7))
        tf = box.text_frame
        tf.word_wrap = True
        first = True
        for b in bullets:
            if first:
                p = tf.paragraphs[0]
                first = False
            else:
                p = tf.add_paragraph()
            p.space_after = Pt(10)
            run = p.add_run()
            run.text = "•  " + b
            set_run(run, size=13, color=FOG)

    # -------- Slide 6: Rules (PPT only, not for video) --------
    s = prs.slides.add_slide(blank)
    paint_bg(s)
    kicker(s, "06  ·  評分規則與注意事項（僅簡報／不拍入視頻）")
    title(s, "Video 評分 100 分 · 四分部順序")

    purpose = [
        "讓學生在教師指導下進行小型專題研習，具備基本專題技巧。",
        "認識視頻製作及 Micro:bit 編碼技術基本概念與應用。",
        "探索並應用 Micro:bit 編碼知識，實踐於個人或行業場景。",
        "從情景交代、概念實物解釋、視覺輔助、編碼解釋到實物演示，完整達成研習目的。",
    ]
    add_textbox(s, Inches(0.7), Inches(1.95), Inches(12), Inches(0.35), "目的", size=14, bold=True, color=AMBER)
    box = s.shapes.add_textbox(Inches(0.7), Inches(2.3), Inches(12.2), Inches(1.5))
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(purpose):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(4)
        run = p.add_run()
        run.text = f"{i + 1}. {line}"
        set_run(run, size=13, color=FOG)

    score = [
        ["項目", "任務", "分數"],
        ["情景交代", "用 Video 交代建議情景（文字版交代到也可以）", "20"],
        ["實物解釋", "Video 裡用 Micro:bit 及傳感器作概念實物解釋", "20"],
        ["疊加視覺輔助", "字幕、Highlight 等疊加視覺輔助工具", "20"],
        ["Micro:bit 編碼及解釋", "解釋編碼做法與技術（if / loop 等），附 CAP 成品圖", "20"],
        ["利用實物演示", "Video 裡利用實物作解答演示", "20"],
    ]
    add_table(
        s,
        len(score),
        3,
        Inches(0.7),
        Inches(3.85),
        Inches(12.2),
        Inches(2.7),
        score,
        col_widths=[Inches(2.6), Inches(8.2), Inches(1.4)],
    )
    add_textbox(
        s,
        Inches(0.7),
        Inches(6.7),
        Inches(12),
        Inches(0.5),
        "注意：Video 需分四個部份順序顯示——1 情景交代、2 概念實物解釋、3 Micro:bit 編碼及解釋、4 實物演示。總片長不得多於三分鐘。本頁規則勿拍入視頻。",
        size=12,
        color=AMBER,
    )

    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    build()
