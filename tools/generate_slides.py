"""
generate_slides.py — Tạo file PowerPoint báo cáo đồ án NT230 D05 (18 slide)
Tông màu sáng hiện đại (Xanh dương - Navy - Cam nhấn - Xanh lá), ưu tiên khối & sơ đồ.

Chạy:
    python generate_slides.py
"""
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent.parent
OUT_PATH = ROOT / "docs" / "D05_LOLBins_Presentation_v2.pptx"

IMG_ARCH = ROOT / "figures" / "Kiến trúc hệ thống.png"
IMG_SHAP = ROOT / "figures" / "shap_bar.png"

# ===== Bảng màu sáng hiện đại (UIT-inspired Tech Palette) =====
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BG_LIGHT = RGBColor(0xF8, 0xFB, 0xFE)
NAVY = RGBColor(0x13, 0x2B, 0x4F)
NAVY_MID = RGBColor(0x19, 0x4E, 0x82)
BLUE = RGBColor(0x16, 0x8F, 0xD8)
BLUE_LIGHT = RGBColor(0x5B, 0xC4, 0xF7)
BLUE_SOFT = RGBColor(0xEB, 0xF5, 0xFC)
BLUE_BORDER = RGBColor(0x8C, 0xC3, 0xE8)

ORANGE = RGBColor(0xE0, 0x7A, 0x16)
ORANGE_SOFT = RGBColor(0xFF, 0xF5, 0xEB)
ORANGE_BORDER = RGBColor(0xF6, 0xB8, 0x78)

GREEN = RGBColor(0x15, 0x80, 0x3D)
GREEN_SOFT = RGBColor(0xEC, 0xFD, 0xF5)
GREEN_BORDER = RGBColor(0x86, 0xEF, 0xAC)

RED = RGBColor(0xDC, 0x26, 0x26)
RED_SOFT = RGBColor(0xFE, 0xF2, 0xF2)
RED_BORDER = RGBColor(0xFC, 0xA5, 0xA5)

TEXT_DARK = RGBColor(0x1E, 0x29, 0x3B)
TEXT_MUTED = RGBColor(0x64, 0x74, 0x8B)
GRAY_LINE = RGBColor(0xDC, 0xE6, 0xF2)
GRAY_SOFT = RGBColor(0xF1, 0xF5, 0xF9)

FONT = "Segoe UI"
TOTAL_SLIDES = 19


def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill=None, border=None, border_pt=1.2, rounded=False):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = 0.08
    if fill is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if border is not None:
        sh.line.color.rgb = border
        sh.line.width = Pt(border_pt)
    else:
        sh.line.fill.background()
    return sh


def add_oval(slide, x, y, w, h, fill, text="", text_color=WHITE, font_size=16, bold=True):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    if text:
        tf = sh.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = text
        r.font.name = FONT
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.color.rgb = text_color
    return sh


def add_arrow(slide, x, y, w=0.38, h=0.26, color=NAVY):
    sh = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    return sh


def add_down_arrow(slide, x, y, w=0.28, h=0.34, color=BLUE):
    sh = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    return sh


def add_text(slide, x, y, w, h, text, size=14, bold=False, color=TEXT_DARK,
             align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    return tb


def add_bullets(slide, x, y, w, h, items, size=13.5, color=TEXT_DARK, space_after=6):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        if isinstance(item, tuple):
            lead, rest = item
            r0 = p.add_run()
            r0.text = "• " + lead + " "
            r0.font.name = FONT
            r0.font.size = Pt(size)
            r0.font.bold = True
            r0.font.color.rgb = NAVY
            r1 = p.add_run()
            r1.text = rest
            r1.font.name = FONT
            r1.font.size = Pt(size)
            r1.font.color.rgb = color
        else:
            r = p.add_run()
            r.text = "• " + item
            r.font.name = FONT
            r.font.size = Pt(size)
            r.font.color.rgb = color
    return tb


def add_card(slide, x, y, w, h, title, items=None, body=None,
             fill=WHITE, border=BLUE_BORDER, title_color=NAVY, accent_bar=None,
             title_size=15, body_size=13):
    add_rect(slide, x, y, w, h, fill=fill, border=border, border_pt=1.3, rounded=True)
    tx = x + 0.2
    tw = w - 0.36
    if accent_bar is not None:
        add_rect(slide, x + 0.02, y + 0.14, 0.08, h - 0.28, fill=accent_bar, rounded=False)
        tx = x + 0.24
        tw = w - 0.38
    add_text(slide, tx, y + 0.14, tw, 0.38, title, size=title_size, bold=True, color=title_color)
    if items:
        add_bullets(slide, tx, y + 0.56, tw, h - 0.68, items, size=body_size, space_after=5)
    elif body:
        add_text(slide, tx, y + 0.56, tw, h - 0.68, body, size=body_size, color=TEXT_DARK)


def add_image_fit(slide, img_path, x, y, max_w, max_h, frame=True):
    if frame:
        add_rect(slide, x, y, max_w, max_h, fill=WHITE, border=GRAY_LINE, border_pt=1.0, rounded=True)
    pad = 0.12 if frame else 0.0
    bw, bh = max_w - 2 * pad, max_h - 2 * pad
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = min(bw / iw, bh / ih)
    fw, fh = iw * ratio, ih * ratio
    fx = x + (max_w - fw) / 2
    fy = y + (max_h - fh) / 2
    slide.shapes.add_picture(str(img_path), Inches(fx), Inches(fy), width=Inches(fw), height=Inches(fh))


def add_content_chrome(slide, title, subtitle, page_num):
    set_bg(slide, BG_LIGHT)
    # Top accent bar (two-tone blue, echoing the reference header)
    add_rect(slide, 0, 0, 9.2, 0.22, fill=BLUE)
    add_rect(slide, 9.2, 0, 4.133, 0.22, fill=NAVY_MID)
    # Title & optional tag
    add_text(slide, 0.65, 0.42, 10.5, 0.52, title, size=25, bold=True, color=NAVY)
    if subtitle:
        add_text(slide, 0.65, 0.94, 11.8, 0.32, subtitle, size=13, color=TEXT_MUTED)
    add_rect(slide, 0.65, 1.32, 12.03, 0.02, fill=GRAY_LINE)
    # Footer
    add_rect(slide, 0.65, 7.02, 12.03, 0.015, fill=GRAY_LINE)
    add_text(slide, 0.65, 7.08, 8.5, 0.3,
             "NT230 · Đồ án D05 — LOLBins Abuse Detection (mshta.exe / certutil.exe)",
             size=10.5, color=TEXT_MUTED)
    add_text(slide, 11.2, 7.08, 1.48, 0.3, f"{page_num} / {TOTAL_SLIDES}",
             size=10.5, bold=True, color=BLUE, align=PP_ALIGN.RIGHT)


def add_section_slide(prs, num_str, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, NAVY)
    # Right geometric decorative panel
    add_rect(slide, 9.5, 0, 3.833, 7.5, fill=NAVY_MID)
    add_rect(slide, 9.5, 0, 0.14, 7.5, fill=BLUE)
    # Decorative network nodes on right
    nodes = [(10.4, 2.3), (10.4, 3.7), (10.4, 5.1), (11.5, 3.0), (11.5, 4.4), (12.5, 3.7)]
    for nx, ny in nodes:
        add_oval(slide, nx, ny, 0.18, 0.18, fill=BLUE_LIGHT)
    # Big section number
    add_text(slide, 1.1, 1.85, 3.0, 1.3, num_str, size=72, bold=True, color=BLUE_LIGHT)
    add_rect(slide, 1.1, 3.25, 1.4, 0.08, fill=ORANGE)
    add_text(slide, 1.1, 3.55, 7.9, 1.2, title, size=36, bold=True, color=WHITE)
    add_text(slide, 1.1, 4.75, 7.9, 0.8, subtitle, size=16, color=RGBColor(0xBF, 0xDB, 0xFE))
    add_text(slide, 1.1, 6.7, 7.9, 0.4,
             "NT230 — Cơ chế hoạt động của mã độc  |  Đề tài D05",
             size=11.5, color=RGBColor(0x93, 0xC5, 0xFD))
    return slide


def style_table(table, col_widths, headers, rows, highlight_last=False):
    for i, w in enumerate(col_widths):
        table.columns[i].width = Inches(w)
    # Header
    for c, h in enumerate(headers):
        cell = table.cell(0, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER if c > 0 else PP_ALIGN.LEFT
        r = p.add_run()
        r.text = h
        r.font.name = FONT
        r.font.size = Pt(12.5)
        r.font.bold = True
        r.font.color.rgb = WHITE
    # Body
    for r_idx, row in enumerate(rows, start=1):
        is_last = highlight_last and (r_idx == len(rows))
        bg = GREEN_SOFT if is_last else (WHITE if r_idx % 2 == 1 else BG_LIGHT)
        for c, val in enumerate(row):
            cell = table.cell(r_idx, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c > 0 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(val)
            r.font.name = FONT
            r.font.size = Pt(12)
            r.font.bold = is_last or (c == 0)
            r.font.color.rgb = GREEN if is_last else (NAVY if c == 0 else TEXT_DARK)


def build_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: TRANG BÌA (Bright clean style with left blue geometric accents)
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, BG_LIGHT)
    # Left geometric blocks (echoing user's cover slide)
    add_rect(s1, -0.3, -0.3, 3.6, 2.8, fill=BLUE_LIGHT, rounded=True)
    add_rect(s1, -0.3, 5.1, 2.5, 2.7, fill=BLUE_BORDER, rounded=False)
    add_rect(s1, 0, 0, 13.333, 0.16, fill=BLUE)
    # Badge
    badge = add_rect(s1, 3.9, 1.35, 4.6, 0.44, fill=BLUE_SOFT, border=BLUE_BORDER, rounded=True)
    add_text(s1, 3.9, 1.38, 4.6, 0.38, "NT230 — CƠ CHẾ HOẠT ĐỘNG CỦA MÃ ĐỘC  |  D05",
             size=11.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    # Title
    add_text(s1, 3.9, 2.05, 8.8, 1.7,
             "Phát hiện lạm dụng LOLBins\n(mshta.exe & certutil.exe)",
             size=40, bold=True, color=NAVY)
    add_text(s1, 3.9, 3.85, 8.6, 0.85,
             "Hệ thống phát hiện hành vi 3 lớp (Rule + ML + Chain/Graph)\ndựa trên Sysmon Telemetry — MITRE T1218.005, T1059.005, T1105, T1140, T1036.003",
             size=15.5, color=TEXT_MUTED)
    add_rect(s1, 3.9, 4.95, 8.4, 0.03, fill=BLUE)
    # Presenter / School info
    add_text(s1, 3.9, 5.2, 8.8, 0.45,
             "Nhóm G14 (Cá nhân): Diệc Chí Tường — 24521953   |   GVHD: TS. Phan Thế Duy",
             size=13.5, bold=True, color=NAVY)
    add_text(s1, 3.9, 5.7, 8.6, 0.4,
             "Trường Đại học Công nghệ Thông tin — ĐHQG-HCM   |   HK5 — 2026",
             size=12.5, color=TEXT_MUTED)

    # =========================================================================
    # SLIDE 2: NỘI DUNG TRÌNH BÀY (4 Visual Numbered Cards)
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    add_content_chrome(s2, "Nội dung trình bày", "Lộ trình 4 phần từ bài toán thực tế đến đánh giá phê bình", 2)
    agenda = [
        ("01", "Bối cảnh & Mục tiêu", "Vì sao LOLBins nguy hiểm và kiến trúc pipeline đề xuất.", BLUE),
        ("02", "Lab cô lập & Tập dữ liệu", "Môi trường VMware/Sysmon, 13 kịch bản và 4 biến thể evasion.", NAVY_MID),
        ("03", "Hệ thống phát hiện 3 lớp", "Kết hợp Rule-based, RandomForest (Group Split) và Chain/Graph.", ORANGE),
        ("04", "Thực nghiệm & Phê bình", "Sửa lỗi v1 → v2, kết quả Ensemble, Ablation, SHAP & giới hạn.", GREEN),
    ]
    for idx, (num, t, desc, col) in enumerate(agenda):
        col_i = idx % 2
        row_i = idx // 2
        cx = 0.85 + col_i * 6.0
        cy = 1.75 + row_i * 2.45
        add_rect(s2, cx, cy, 5.6, 2.05, fill=WHITE, border=GRAY_LINE, border_pt=1.4, rounded=True)
        add_rect(s2, cx, cy + 0.2, 0.1, 1.65, fill=col)
        add_oval(s2, cx + 0.35, cy + 0.55, 0.92, 0.92, fill=col, text=num, font_size=22)
        add_text(s2, cx + 1.5, cy + 0.42, 3.85, 0.45, t, size=18, bold=True, color=NAVY)
        add_text(s2, cx + 1.5, cy + 0.95, 3.85, 0.9, desc, size=13.5, color=TEXT_MUTED)

    # =========================================================================
    # SLIDE 3: SECTION 01
    # =========================================================================
    add_section_slide(prs, "01", "Bối cảnh & Mục tiêu",
                      "Thách thức từ Living-off-the-Land Binaries và hướng tiếp cận đa lớp")

    # =========================================================================
    # SLIDE 4: VẤN ĐỀ — TẠI SAO LOLBINS NGUY HIỂM?
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    add_content_chrome(s4, "Vấn đề: Tại sao LOLBins khó phát hiện?",
                       "Kẻ tấn công lợi dụng công cụ quản trị hợp pháp có sẵn trên Windows để né AV", 4)
    # Top question callout
    add_rect(s4, 0.65, 1.55, 12.03, 0.78, fill=BLUE_SOFT, border=BLUE, border_pt=1.4, rounded=True)
    add_text(s4, 0.9, 1.68, 11.5, 0.52,
             "Câu hỏi cốt lõi: Làm sao phân biệt người quản trị dùng mshta / certutil hợp lệ với mã độc đang lạm dụng chúng?",
             size=15, bold=True, color=NAVY, valign=MSO_ANCHOR.MIDDLE)
    # Two LOLBin cards
    add_card(
        s4, 0.65, 2.55, 5.8, 2.45,
        "mshta.exe  (MITRE T1218.005 / T1059.005)",
        items=[
            ("Chức năng gốc:", "Thực thi ứng dụng HTML (.hta) nội bộ."),
            ("Cách bị lạm dụng:", "Chạy VBScript (T1059.005) từ file cục bộ hoặc tải trực tiếp qua URL từ xa."),
            ("Điểm khó:", "Là file ký số của Microsoft trong System32."),
        ],
        fill=WHITE, border=BLUE_BORDER, accent_bar=BLUE, title_size=15.5, body_size=13
    )
    add_card(
        s4, 6.88, 2.55, 5.8, 2.45,
        "certutil.exe  (T1105 / T1140 / T1036.003)",
        items=[
            ("Chức năng gốc:", "Quản lý chứng chỉ số, băm file (-hashfile)."),
            ("Cách bị lạm dụng:", "Tải payload (-urlcache), giải mã (-decode), đổi tên binary (T1036.003)."),
            ("Điểm khó:", "Cùng 1 binary nhưng hành vi tốt/xấu chỉ khác ở ngữ cảnh."),
        ],
        fill=WHITE, border=ORANGE_BORDER, accent_bar=ORANGE, title_size=15.5, body_size=13
    )
    # Bottom 3 goal pills
    goals = [
        ("Hạn chế AV tĩnh", "Dễ bị lách khi đổi tên file, đổi case hoặc lồng chuỗi tiến trình.", RED_SOFT, RED_BORDER, RED),
        ("Tín hiệu bền vững", "Khai thác PE Metadata (OriginalFileName) + hành vi sau thực thi.", BLUE_SOFT, BLUE_BORDER, BLUE),
        ("Mục tiêu D05", "Xây dựng & đánh giá detector 3 lớp trên telemetry Sysmon thực tế.", GREEN_SOFT, GREEN_BORDER, GREEN),
    ]
    for i, (gt, gd, gf, gb, gc) in enumerate(goals):
        gx = 0.65 + i * 4.1
        add_card(s4, gx, 5.25, 3.83, 1.5, gt, body=gd, fill=gf, border=gb, title_color=gc, title_size=14, body_size=12.5)

    # =========================================================================
    # SLIDE 5: LOLBINS LÀ GÌ & CHUỖI TẤN CÔNG (ATTACK CHAIN)
    # =========================================================================
    s_ac = prs.slides.add_slide(blank)
    add_content_chrome(s_ac, "LOLBins là gì & Chuỗi tấn công (Attack Chain)",
                       "Khái niệm Living-off-the-Land Binaries và 5 bước của một cuộc tấn công thực tế", 5)

    # Top definition banner
    add_rect(s_ac, 0.65, 1.72, 12.03, 1.15, fill=BLUE_SOFT, border=BLUE, border_pt=1.5, rounded=True)
    add_text(s_ac, 0.95, 1.84, 11.43, 0.9,
             "LOLBins (Living-off-the-Land Binaries): Các tệp thực thi hợp pháp do Microsoft cài sẵn trên Windows (mang chữ ký số hợp lệ), bị kẻ tấn công lợi dụng để thực thi mã, tải và giải mã payload nhằm qua mặt phần mềm diệt virus truyền thống.",
             size=15, bold=True, color=NAVY, valign=MSO_ANCHOR.MIDDLE)

    # Section label above flowchart
    add_text(s_ac, 0.65, 3.18, 12.03, 0.36, "Chuỗi tấn công điển hình (Attack Chain) khi lạm dụng LOLBins:",
             size=14.5, bold=True, color=NAVY)

    # 5-step Attack Chain flowchart (spacious & centered vertically)
    chain_steps = [
        ("1. Initial Access", "File đính kèm / macro\nsinh winword, cmd\n(Xâm nhập ban đầu)", GRAY_SOFT, GRAY_LINE, TEXT_MUTED, "Khởi phát"),
        ("2. Proxy Execution", "Gọi mshta / certutil\n+ đổi tên, lồng tầng\n(MITRE T1218)", BLUE_SOFT, BLUE, NAVY, "Sysmon EID 1"),
        ("3. Tool Transfer", "Tải script / payload\ntừ máy chủ qua HTTP\n(MITRE T1105)", ORANGE_SOFT, ORANGE, ORANGE, "Sysmon EID 3"),
        ("4. Decode & Stage", "Giải mã Base64,\nghi vùng user-writable\n(MITRE T1140)", GREEN_SOFT, GREEN, GREEN, "Sysmon EID 11"),
        ("5. Post-Exploit", "Persistence, LSASS,\nExfiltration dữ liệu\n(Hậu khai thác)", RED_SOFT, RED_BORDER, RED, "Hậu khai thác"),
    ]
    cx = 0.55
    cw = 2.12
    for i, (ct, cd, cf, cb, ctc, tag) in enumerate(chain_steps):
        add_rect(s_ac, cx, 3.68, cw, 2.55, fill=cf, border=cb, border_pt=1.6, rounded=True)
        add_text(s_ac, cx + 0.08, 3.84, cw - 0.16, 0.4, ct, size=13.5, bold=True, color=ctc, align=PP_ALIGN.CENTER)
        add_text(s_ac, cx + 0.08, 4.3, cw - 0.16, 1.15, cd, size=12, color=TEXT_DARK, align=PP_ALIGN.CENTER)
        pill_bg = WHITE if i in (0, 4) else cb
        pill_fg = ctc if i in (0, 4) else WHITE
        add_rect(s_ac, cx + 0.16, 5.65, cw - 0.32, 0.38, fill=pill_bg, border=cb, border_pt=1.0, rounded=True)
        add_text(s_ac, cx + 0.16, 5.66, cw - 0.32, 0.36, tag, size=11, bold=True, color=pill_fg,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        if i < len(chain_steps) - 1:
            add_arrow(s_ac, cx + cw + 0.05, 4.82, w=0.28, h=0.24, color=NAVY)
        cx += cw + 0.38

    # =========================================================================
    # SLIDE 6: TỔNG QUAN PIPELINE HỆ THỐNG (Visual Block Flowchart like ref!)
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    add_content_chrome(s5, "Tổng quan Pipeline hệ thống",
                       "Luồng xử lý từ trái sang phải: thu thập → gán nhãn → phát hiện đa lớp → giải thích", 6)

    blocks = [
        ("1. Lab & Sysmon", "VM Windows 10\n13 kịch bản + BG\nEID 1, 3, 11, 22", BLUE_SOFT, BLUE_BORDER, NAVY),
        ("2. Tiền xử lý", "Khử trùng lặp\nLọc OriginalFileName\nTrích 18 đặc trưng", BLUE_SOFT, BLUE_BORDER, NAVY),
        ("3. Detector 3 lớp\n(Trọng tâm)", "Rule + RandomForest\n+ Chain/Graph 30s", ORANGE, ORANGE, WHITE),
        ("4. Ensemble", "Bỏ phiếu OR (≥1/3)\n& Đa số (≥2/3)\n20-seed & LOSO", BLUE_SOFT, BLUE_BORDER, NAVY),
        ("5. Kiểm chứng", "Error Analysis v1→v2\nAblation (\\markers\\)\nSHAP & demo_live", GREEN_SOFT, GREEN, GREEN),
    ]
    bx = 0.55
    bw = 2.12
    for i, (bt, bd, bf, bb, tc) in enumerate(blocks):
        add_rect(s5, bx, 2.05, bw, 2.15, fill=bf, border=bb, border_pt=1.8, rounded=True)
        add_text(s5, bx + 0.1, 2.22, bw - 0.2, 0.72, bt, size=14.5, bold=True, color=tc, align=PP_ALIGN.CENTER)
        sub_c = WHITE if bf == ORANGE else TEXT_DARK
        add_text(s5, bx + 0.1, 2.98, bw - 0.2, 1.05, bd, size=12, color=sub_c, align=PP_ALIGN.CENTER)
        if i < len(blocks) - 1:
            add_arrow(s5, bx + bw + 0.05, 2.98, w=0.28, h=0.22, color=NAVY)
        bx += bw + 0.38

    # Dashed/callout connection under block 3 (Orange highlight explanation)
    add_down_arrow(s5, 6.46, 4.35, w=0.28, h=0.35, color=ORANGE)
    add_rect(s5, 2.2, 4.82, 8.93, 1.0, fill=ORANGE_SOFT, border=ORANGE, border_pt=1.5, rounded=True)
    add_text(s5, 2.4, 4.92, 8.53, 0.8,
             "Ý tưởng cốt lõi (Defense-in-Depth): Kết hợp luật tĩnh (nhanh), học máy (tổng quát hóa trên biến thể chưa thấy) và tương quan đồ thị tiến trình (nhìn hành vi mạng/file thực tế) để bù trừ điểm mù của nhau.",
             size=13.5, color=TEXT_DARK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_text(s5, 0.65, 6.1, 12.03, 0.55,
             "Pipeline tự động hóa bằng 9 script Python (scripts/): parse_label → detector_rule / train / correlate → evaluate / eval_robustness → ablation / shap_explain / demo_live",
             size=11.5, color=TEXT_MUTED, align=PP_ALIGN.CENTER)

    # =========================================================================
    # SLIDE 6: SECTION 02
    # =========================================================================
    add_section_slide(prs, "02", "Lab cô lập & Tập dữ liệu",
                      "Môi trường thực nghiệm an toàn, 13 kịch bản và 4 biến thể né tránh")

    # =========================================================================
    # SLIDE 7: KIẾN TRÚC LAB & AN TOÀN THỰC NGHIỆM
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    add_content_chrome(s7, "Kiến trúc Lab & An toàn thực nghiệm",
                       "Cô lập hoàn toàn trong VMware Host-only — không Internet, không payload phá hoại", 8)
    add_image_fit(s7, IMG_ARCH, 0.65, 1.55, 6.3, 5.2, frame=True)

    safety_cards = [
        ("Mạng cô lập (Host-only)", "VM Windows 10 chạy mạng Host-only (không Internet, không Default Gateway); HTTP server nội bộ trên máy host.", BLUE),
        ("Sysmon Telemetry (7.322 sự kiện)", "sysmonconfig.xml: ghi toàn bộ EID 1 (2.427), EID 3 (492), EID 22 (2.798 nền); lọc EID 11 (1.605) theo \\Users\\, \\Temp\\, D05_Lab.", NAVY_MID),
        ("Payload Marker vô hại", "File .hta chỉ chạy VBScript ghi 1 dòng text vào mshta_marker.txt; không exfiltration, không persistence.", GREEN),
        ("Snapshot & Rollback", "3 mốc S0_CLEAN_BASE → S1_LOGGING_READY → S2_SCRIPTS_READY; revert sạch giữa mỗi đợt thu dữ liệu.", ORANGE),
    ]
    for i, (st, sd, sc) in enumerate(safety_cards):
        add_card(s7, 7.2, 1.55 + i * 1.33, 5.48, 1.18, st, body=sd,
                 fill=WHITE, border=GRAY_LINE, accent_bar=sc, title_size=14, body_size=11.8)

    # =========================================================================
    # SLIDE 8: THIẾT KẾ 13 KỊCH BẢN & TẬP DỮ LIỆU (664 MẪU)
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    add_content_chrome(s8, "Tập dữ liệu: 13 kịch bản + nền BG (664 mẫu sau làm sạch)",
                       "Tổng hợp từ 7.322 sự kiện Sysmon — lưu ý cỡ mẫu hiệu dụng gồm 17 chuỗi CommandLine duy nhất", 9)

    # 3 KPI cards
    kpis = [
        ("304 mẫu", "Benign (B01–B05, BG)", "certutil hash/store/encode; mshta mở HTA trong Program Files; thao tác tay.", GREEN, GREEN_SOFT, GREEN_BORDER),
        ("200 mẫu", "PoC tấn công (P01–P04)", "mshta local/URL; certutil -urlcache tải file, -decode vào Users\\Public.", BLUE, BLUE_SOFT, BLUE_BORDER),
        ("160 mẫu", "Biến thể Evasion (V01–V04)", "Đổi case (MsHtA.eXe), đổi tên (cu.exe), giả parent (winword.exe), chuỗi 2 tầng.", ORANGE, ORANGE_SOFT, ORANGE_BORDER),
    ]
    for i, (num, lbl, desc, col, bg, bd) in enumerate(kpis):
        kx = 0.65 + i * 4.1
        add_rect(s8, kx, 1.55, 3.83, 1.72, fill=bg, border=bd, border_pt=1.4, rounded=True)
        add_text(s8, kx + 0.18, 1.65, 3.45, 0.55, num, size=28, bold=True, color=col)
        add_text(s8, kx + 0.18, 2.22, 3.45, 0.34, lbl, size=13.5, bold=True, color=NAVY)
        add_text(s8, kx + 0.18, 2.58, 3.45, 0.62, desc, size=11.5, color=TEXT_DARK)

    # Compact summary table (3 clean columns, no redundant per-scenario counts)
    t_shape = s8.shapes.add_table(4, 3, Inches(0.65), Inches(3.48), Inches(12.03), Inches(1.85))
    style_table(
        t_shape.table,
        [2.4, 3.8, 5.83],
        ["Nhóm", "Mã kịch bản", "Hành vi đại diện"],
        [
            ["Benign", "B01–B05, BG", "-hashfile, -store My, -encode, HTA trong Program Files, thao tác nền"],
            ["PoC gốc", "P01–P04", "mshta cục bộ/URL; certutil -urlcache tải file, -decode vào Users\\Public"],
            ["Biến thể", "V01–V04", "Đổi case, đổi tên cu.exe, giả parent winword.exe, chuỗi 2 tầng"],
        ]
    )

    # Defender real finding callout
    add_rect(s8, 0.65, 5.55, 12.03, 1.2, fill=ORANGE_SOFT, border=ORANGE, border_pt=1.5, rounded=True)
    add_text(s8, 0.88, 5.65, 11.6, 0.34,
             "Phát hiện thực tế quan trọng: Windows Defender tự chặn P03 / V02 / V03",
             size=14, bold=True, color=ORANGE)
    add_text(s8, 0.88, 6.02, 11.6, 0.64,
             "Ghi nhận log Defender trực tiếp trên V03 (Trojan:Win32/Ceprolad.A) và suy luận tương tự cho P03, V02 (cùng cờ -urlcache, vắng mặt trước EID 1) → Tắt tạm Real-time/Behavior Monitoring trong VM cô lập để thu batch4.",
             size=12.2, color=TEXT_DARK)

    # =========================================================================
    # SLIDE 9: KỸ THUẬT NÉ TRÁNH (V01–V04) & SƠ ĐỒ LUỒNG P01 vs V04 (Native Vector)
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    add_content_chrome(s9, "Biến thể né tránh (V01–V04) & So sánh luồng thực thi",
                       "So sánh trực quan luồng đơn tầng (P01) và chuỗi 2 tầng kèm URL (V04)", 10)

    variants = [
        ("V01 — Obfuscation", "MsHtA.eXe (case lạ)\n→ Bắt qua path & case", BLUE),
        ("V02 — Rename (T1036.003)", "certutil → cu.exe\n→ OriginalFileName giữ nguyên", ORANGE),
        ("V03 — Fake Parent", "cmd → winword.exe\n→ Parent lạ + EID 11 (0/20 EID 3)", RED),
        ("V04 — Multi-stage", "cmd → ps → mshta + URL\n→ Tổ tiên + EID 11 (0/60 EID 3)", GREEN),
    ]
    for i, (vt, vd, vc) in enumerate(variants):
        vx = 0.65 + i * 3.06
        add_card(s9, vx, 1.48, 2.86, 1.18, vt, body=vd, fill=WHITE, border=GRAY_LINE,
                 accent_bar=vc, title_size=12.5, body_size=11)

    # --- Lane 1: P01 (Single-stage local HTA) ---
    add_rect(s9, 0.65, 2.82, 12.03, 1.85, fill=WHITE, border=BLUE_BORDER, border_pt=1.4, rounded=True)
    add_rect(s9, 0.65, 2.82, 0.12, 1.85, fill=BLUE)
    add_text(s9, 0.9, 2.9, 6.2, 0.32, "Luồng đơn tầng — P01 (mshta chạy file .hta cục bộ)",
             size=13.5, bold=True, color=NAVY)
    # Sysmon EID pills on top-right of Lane 1
    add_rect(s9, 7.65, 2.9, 2.3, 0.3, fill=BLUE_SOFT, border=BLUE_BORDER, rounded=True)
    add_text(s9, 7.65, 2.91, 2.3, 0.28, "Sysmon EID 1 (Process)", size=10.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_rect(s9, 10.1, 2.9, 2.35, 0.3, fill=GREEN_SOFT, border=GREEN_BORDER, rounded=True)
    add_text(s9, 10.1, 2.91, 2.35, 0.28, "Sysmon EID 11 (FileCreate)", size=10.5, bold=True, color=GREEN, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    p01_steps = [
        ("1. cmd.exe", "Chạy mshta.exe\nadmin_tool.hta", BLUE_SOFT, BLUE_BORDER, NAVY),
        ("2. mshta.exe", "mshtml.dll nạp HTA\n& chạy VBScript nội bộ", BLUE_SOFT, BLUE_BORDER, NAVY),
        ("3. Ghi file cục bộ", "Tạo mshta_marker.txt\n→ tự đóng cửa sổ", GREEN_SOFT, GREEN_BORDER, GREEN),
        ("Kết quả phát hiện", "Lớp 1: ngoài Program Files\nLớp 3: EID 11 user-writable", GRAY_SOFT, GRAY_LINE, NAVY),
    ]
    px = 0.92
    pw = 2.62
    for i, (st, sd, sf, sb, sc) in enumerate(p01_steps):
        add_rect(s9, px, 3.34, pw, 1.15, fill=sf, border=sb, border_pt=1.3, rounded=True)
        add_text(s9, px + 0.1, 3.42, pw - 0.2, 0.32, st, size=12.5, bold=True, color=sc, align=PP_ALIGN.CENTER)
        add_text(s9, px + 0.1, 3.76, pw - 0.2, 0.66, sd, size=11, color=TEXT_DARK, align=PP_ALIGN.CENTER)
        if i < len(p01_steps) - 1:
            add_arrow(s9, px + pw + 0.05, 3.8, w=0.28, h=0.22, color=BLUE)
        px += pw + 0.38

    # --- Lane 2: V04 (Multi-stage chain + HTTP URL) ---
    add_rect(s9, 0.65, 4.86, 12.03, 1.98, fill=WHITE, border=ORANGE_BORDER, border_pt=1.4, rounded=True)
    add_rect(s9, 0.65, 4.86, 0.12, 1.98, fill=ORANGE)
    add_text(s9, 0.9, 4.94, 5.7, 0.32, "Luồng chuỗi 2 tầng — V04 (cmd → powershell → mshta + URL)",
             size=13.5, bold=True, color=ORANGE)
    # Sysmon EID pills on top-right of Lane 2
    add_rect(s9, 6.72, 4.94, 1.85, 0.3, fill=BLUE_SOFT, border=BLUE_BORDER, rounded=True)
    add_text(s9, 6.72, 4.95, 1.85, 0.28, "EID 1 (2 tầng)", size=10.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_rect(s9, 8.68, 4.94, 1.95, 0.3, fill=GRAY_SOFT, border=GRAY_LINE, rounded=True)
    add_text(s9, 8.68, 4.95, 1.95, 0.28, "EID 3: 0/60 thực nghiệm", size=10.0, bold=True, color=TEXT_MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_rect(s9, 10.74, 4.94, 1.72, 0.3, fill=GREEN_SOFT, border=GREEN_BORDER, rounded=True)
    add_text(s9, 10.74, 4.95, 1.72, 0.28, "EID 11 (59/60)", size=10.5, bold=True, color=GREEN, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    v04_steps = [
        ("1. cmd.exe", "Grandparent\npowershell -c \"mshta...\"", BLUE_SOFT, BLUE_BORDER, NAVY),
        ("2. powershell.exe", "Parent (EID 1)\nSpawn mshta kèm URL", BLUE_SOFT, BLUE_BORDER, NAVY),
        ("3. mshta.exe", "HTTP GET /admin_tool.hta\n(Không ghi EID 3 trong 30s)", GRAY_SOFT, GRAY_LINE, TEXT_MUTED),
        ("4. Server lab nội bộ", "Trả nội dung .hta\n(Mạng Host-only)", GRAY_SOFT, GRAY_LINE, NAVY),
        ("5. Ghi marker", "Chạy VBScript (T1059.005)\nEID 11 FileCreate (59/60)", GREEN_SOFT, GREEN_BORDER, GREEN),
    ]
    vx = 0.92
    vw = 2.04
    for i, (st, sd, sf, sb, sc) in enumerate(v04_steps):
        add_rect(s9, vx, 5.4, vw, 1.24, fill=sf, border=sb, border_pt=1.3, rounded=True)
        add_text(s9, vx + 0.08, 5.48, vw - 0.16, 0.32, st, size=12, bold=True, color=sc, align=PP_ALIGN.CENTER)
        add_text(s9, vx + 0.08, 5.82, vw - 0.16, 0.72, sd, size=10.5, color=TEXT_DARK, align=PP_ALIGN.CENTER)
        if i < len(v04_steps) - 1:
            add_arrow(s9, vx + vw + 0.04, 5.9, w=0.24, h=0.2, color=ORANGE)
        vx += vw + 0.32

    # =========================================================================
    # SLIDE 10: SECTION 03
    # =========================================================================
    add_section_slide(prs, "03", "Hệ thống phát hiện 3 lớp",
                      "Kết hợp Rule-based, Machine Learning (Group Split) và Chain/Graph Correlation")

    # =========================================================================
    # SLIDE 11: LỚP 1 (RULE-BASED) & LỚP 2 (MACHINE LEARNING)
    # =========================================================================
    s11 = prs.slides.add_slide(blank)
    add_content_chrome(s11, "Lớp 1 (Rule-based) & Lớp 2 (Machine Learning)",
                       "Phát hiện tức thời ngay tại thời điểm ProcessCreate (Sysmon EID 1)", 12)

    # Left column: Layer 1
    add_rect(s11, 0.65, 1.55, 5.8, 5.2, fill=WHITE, border=BLUE_BORDER, border_pt=1.5, rounded=True)
    add_rect(s11, 0.65, 1.55, 5.8, 0.58, fill=BLUE, rounded=False)
    add_text(s11, 0.85, 1.64, 5.4, 0.4, "Lớp 1 — Rule-based (detector_rule.py)", size=16, bold=True, color=WHITE)

    add_card(s11, 0.88, 2.32, 5.34, 1.88, "Luật cho certutil.exe (tương đương Sigma)",
             items=[
                 "Có cờ urlcache (Ingress Tool Transfer).",
                 "is_renamed = True (Image ≠ OriginalFileName).",
                 "Parent ngoài whitelist chuẩn (explorer/cmd/ps/svchost).",
                 "Có -decode ghi vào thư mục user-writable.",
             ],
             fill=BLUE_SOFT, border=BLUE_BORDER, title_size=13.5, body_size=12)

    add_card(s11, 0.88, 4.38, 5.34, 2.15, "Luật mshta.exe (3 độc lập + 1 ngữ cảnh)",
             items=[
                 "Chứa URL từ xa (http:// hoặc https://).",
                 "Không chứa 'Program Files' (lưu ý: rộng ở môi trường thật).",
                 "Case bất thường quanh tên lệnh (vd: MsHtA.eXe).",
                 "Nhánh ngữ cảnh: gọi qua powershell.exe kèm URL.",
             ],
             fill=BLUE_SOFT, border=BLUE_BORDER, title_size=13.5, body_size=11.8)

    # Right column: Layer 2
    add_rect(s11, 6.88, 1.55, 5.8, 5.2, fill=WHITE, border=ORANGE_BORDER, border_pt=1.5, rounded=True)
    add_rect(s11, 6.88, 1.55, 5.8, 0.58, fill=ORANGE, rounded=False)
    add_text(s11, 7.08, 1.64, 5.4, 0.4, "Lớp 2 — Machine Learning (train.py)", size=16, bold=True, color=WHITE)

    add_card(s11, 7.11, 2.32, 5.34, 1.88, "Mô hình & Đặc trưng đầu vào",
             items=[
                 ("Thuật toán:", "RandomForest (cân bằng trọng số lớp)."),
                 ("Đặc trưng:", "is_renamed, vị trí file, cờ lệnh, độ dài lệnh, parent_name, integrity_level."),
                 ("Loại bỏ:", "Time, GUID, batch, run_id, scenario_id để tránh rò rỉ nhãn."),
             ],
             fill=ORANGE_SOFT, border=ORANGE_BORDER, title_size=13.5, body_size=12)

    # Visual Group Split box
    add_card(s11, 7.11, 4.38, 5.34, 2.15, "Chống Data Leakage: Group Split, 20-seed & LOSO",
             items=[
                 ("seed=42:", "Train 10 kịch bản (520), Test 4 kịch bản mới (B01, BG, P01, V02)."),
                 ("Kiểm định chặt:", "Mở rộng sang 20 seed (0–19) & Leave-One-Scenario-Out (14 folds)."),
                 ("Ý nghĩa:", "Phản ánh trung thực độ ổn định trên kịch bản mới chưa gặp."),
             ],
             fill=GREEN_SOFT, border=GREEN_BORDER, title_color=GREEN, title_size=13.5, body_size=11.8)

    # =========================================================================
    # SLIDE 12: LỚP 3 (CHAIN/GRAPH) & ENSEMBLE 3 LỚP
    # =========================================================================
    s12 = prs.slides.add_slide(blank)
    add_content_chrome(s12, "Lớp 3 (Chain/Graph Correlation) & Ensemble 3 lớp",
                       "Tương quan đa sự kiện Sysmon trong cửa sổ 30 giây và cơ chế bỏ phiếu kết hợp", 13)

    # Top flow diagram: 3 EID inputs -> Correlator -> 4 Signals
    eids = [
        ("Sysmon EID 1", "Process Create\n(Cây ProcessGuid)"),
        ("Sysmon EID 3", "Network Connect\n(Kết nối mạng thật)"),
        ("Sysmon EID 11", "File Create\n(Đích ghi file thực tế)"),
    ]
    for i, (et, ed) in enumerate(eids):
        ey = 1.55 + i * 1.05
        add_rect(s12, 0.65, ey, 2.55, 0.88, fill=BLUE_SOFT, border=BLUE_BORDER, border_pt=1.3, rounded=True)
        add_text(s12, 0.78, ey + 0.08, 2.3, 0.3, et, size=13, bold=True, color=NAVY)
        add_text(s12, 0.78, ey + 0.36, 2.3, 0.45, ed, size=11, color=TEXT_DARK)

    add_arrow(s12, 3.32, 2.9, w=0.35, h=0.28, color=NAVY)
    add_rect(s12, 3.78, 1.95, 2.65, 2.15, fill=ORANGE, border=ORANGE, rounded=True)
    add_text(s12, 3.9, 2.15, 2.4, 0.75, "correlate.py\nCửa sổ 30 giây", size=16, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s12, 3.9, 3.0, 2.4, 0.95, "Truy vết tổ tiên 2 cấp\n+ kiểm tra hành vi\nsau khởi chạy\n(Score ≥ 1 → Flag)",
             size=12, color=WHITE, align=PP_ALIGN.CENTER)
    add_arrow(s12, 6.55, 2.9, w=0.35, h=0.28, color=NAVY)

    # 4 behavioral signals
    signals = [
        ("1. Chuỗi 2 tầng + URL", "grandparent (≠ explorer) → cmd/ps → LOLBin kèm URL/urlcache."),
        ("2. Kết nối mạng (EID 3)", "Tiến trình LOLBin mở kết nối mạng trong vòng 30s."),
        ("3. Ghi file User-writable", "EID 11 ghi vào \\Users\\, \\Temp\\, \\Public\\, \\markers\\."),
        ("4. Sinh tiến trình con", "LOLBin spawn tiến trình con khác (loại trừ conhost.exe)."),
    ]
    for i, (st, sd) in enumerate(signals):
        sy = 1.55 + i * 0.78
        add_rect(s12, 7.02, sy, 5.66, 0.66, fill=WHITE, border=GRAY_LINE, border_pt=1.2, rounded=True)
        add_rect(s12, 7.02, sy + 0.08, 0.08, 0.5, fill=GREEN)
        add_text(s12, 7.22, sy + 0.05, 5.35, 0.28, st, size=12.5, bold=True, color=NAVY)
        add_text(s12, 7.22, sy + 0.32, 5.35, 0.3, sd, size=11, color=TEXT_MUTED)

    # Bottom Ensemble bar
    add_rect(s12, 0.65, 4.95, 12.03, 1.8, fill=GREEN_SOFT, border=GREEN_BORDER, border_pt=1.5, rounded=True)
    add_text(s12, 0.9, 5.08, 11.5, 0.38,
             "Cơ chế kết hợp Ensemble 3 lớp (evaluate.py) — Bù trừ bề mặt né tránh",
             size=15, bold=True, color=GREEN)
    ens_items = [
        ("Ensemble OR (≥ 1/3 lớp báo):", "Ưu tiên Recall tối đa — chỉ cần 1 lớp phát hiện là cảnh báo."),
        ("Ensemble Đa số (≥ 2/3 lớp báo):", "Cân bằng Precision/Recall — giảm cảnh báo giả khi 1 lớp bị nhiễu."),
        ("Kiểm chứng trên LOSO (eval_robustness.py):", "Đo khả năng chặn lan truyền FP đơn lẻ từ Lớp 2 so với phép OR."),
    ]
    add_bullets(s12, 0.9, 5.52, 11.5, 1.15, ens_items, size=12.8, space_after=4)

    # =========================================================================
    # SLIDE 13: SECTION 04
    # =========================================================================
    add_section_slide(prs, "04", "Thực nghiệm & Phân tích phê bình",
                      "Quá trình sửa lỗi v1 → v2, kết quả Ensemble, Ablation, SHAP & giới hạn")

    # =========================================================================
    # SLIDE 14: PHÂN TÍCH LỖI & TINH CHỈNH DETECTOR (v1 -> v2)
    # =========================================================================
    s14 = prs.slides.add_slide(blank)
    add_content_chrome(s14, "Phân tích lỗi & Tinh chỉnh Detector (v1 → v2)",
                       "Quá trình gỡ False Positive thực tế — điểm nhấn quan trọng nhất của đồ án", 15)

    # Row 1: Layer 1 v1 -> v2
    add_rect(s14, 0.65, 1.58, 3.1, 1.95, fill=RED_SOFT, border=RED_BORDER, border_pt=1.4, rounded=True)
    add_text(s14, 0.85, 1.7, 2.7, 0.36, "Lớp 1 — v1 (Ban đầu)", size=14.5, bold=True, color=RED)
    add_text(s14, 0.85, 2.12, 2.7, 0.45, "60 FP  (FPR 19.7%)", size=16.5, bold=True, color=NAVY)
    add_text(s14, 0.85, 2.65, 2.7, 0.72, "Toàn bộ kịch bản benign B05 bị báo nhầm.", size=12, color=TEXT_DARK)

    add_arrow(s14, 3.88, 2.42, w=0.35, h=0.28, color=NAVY)

    add_rect(s14, 4.35, 1.58, 5.2, 1.95, fill=WHITE, border=GRAY_LINE, border_pt=1.3, rounded=True)
    add_text(s14, 4.55, 1.7, 4.8, 0.36, "Nguyên nhân & Cách sửa Lớp 1", size=14, bold=True, color=NAVY)
    add_bullets(s14, 4.55, 2.1, 4.8, 1.35, [
        ("Nguyên nhân:", "Rule đếm khoảng trắng kép bắt nhầm B05 (PowerShell tự sinh 2 dấu cách khi dựng lệnh lồng)."),
        ("Khắc phục:", "Bỏ tiêu chí khoảng trắng; giữ check case lạ + Program Files → vẫn bắt đúng V01."),
    ], size=12, space_after=4)

    add_arrow(s14, 9.68, 2.42, w=0.35, h=0.28, color=GREEN)

    add_rect(s14, 10.15, 1.58, 2.53, 1.95, fill=GREEN_SOFT, border=GREEN_BORDER, border_pt=1.5, rounded=True)
    add_text(s14, 10.3, 1.82, 2.23, 0.36, "Lớp 1 — v2", size=15, bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    add_text(s14, 10.3, 2.32, 2.23, 0.55, "0 FP", size=28, bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    add_text(s14, 10.3, 2.95, 2.23, 0.35, "FPR = 0%", size=13, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

    # Row 2: Layer 3 v1 -> v2
    add_rect(s14, 0.65, 3.78, 3.1, 2.05, fill=RED_SOFT, border=RED_BORDER, border_pt=1.4, rounded=True)
    add_text(s14, 0.85, 3.9, 2.7, 0.36, "Lớp 3 — v1 (Ban đầu)", size=14.5, bold=True, color=RED)
    add_text(s14, 0.85, 4.32, 2.7, 0.45, "240 FP  (FPR 78.9%)", size=16.5, bold=True, color=NAVY)
    add_text(s14, 0.85, 4.85, 2.7, 0.78, "Toàn bộ B01, B02, B03, B05 bị báo nhầm.", size=12, color=TEXT_DARK)

    add_arrow(s14, 3.88, 4.65, w=0.35, h=0.28, color=NAVY)

    add_rect(s14, 4.35, 3.78, 5.2, 2.05, fill=WHITE, border=GRAY_LINE, border_pt=1.3, rounded=True)
    add_text(s14, 4.55, 3.9, 4.8, 0.36, "Nguyên nhân & Cách sửa Lớp 3 (Nhiễu Test Harness)", size=14, bold=True, color=NAVY)
    add_bullets(s14, 4.55, 4.28, 4.8, 1.48, [
        ("180 FP (B01–B03):", "Tín hiệu tiến trình con bắt nhầm conhost.exe → Loại trừ conhost.exe."),
        ("60 FP (B05):", "Chuỗi 2 tầng powershell→cmd → Yêu cầu kèm URL/urlcache."),
        ("Phòng nhiễu file:", "Loại trừ thêm ground_truth.csv, \\logs\\, \\out\\; giữ \\markers\\."),
    ], size=11.6, space_after=3)

    add_arrow(s14, 9.68, 4.65, w=0.35, h=0.28, color=GREEN)

    add_rect(s14, 10.15, 3.78, 2.53, 2.05, fill=GREEN_SOFT, border=GREEN_BORDER, border_pt=1.5, rounded=True)
    add_text(s14, 10.3, 4.02, 2.23, 0.36, "Lớp 3 — v2", size=15, bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    add_text(s14, 10.3, 4.52, 2.23, 0.55, "0 FP", size=28, bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    add_text(s14, 10.3, 5.15, 2.23, 0.35, "FPR = 0%", size=13, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

    # Bottom takeaway
    add_rect(s14, 0.65, 6.06, 12.03, 0.72, fill=BLUE_SOFT, border=BLUE_BORDER, border_pt=1.2, rounded=True)
    add_text(s14, 0.88, 6.14, 11.6, 0.54,
             "Bài học triển khai EDR: Detector hành vi rất nhạy với nhiễu từ chính hạ tầng đo/script quản trị — bắt buộc phải test trên tập benign đa dạng.",
             size=13, bold=True, color=NAVY, valign=MSO_ANCHOR.MIDDLE)

    # =========================================================================
    # SLIDE 15: KẾT QUẢ TỔNG HỢP, 20-SEED, LOSO & ENSEMBLE
    # =========================================================================
    s15 = prs.slides.add_slide(blank)
    add_content_chrome(s15, "Kết quả tổng hợp, Kiểm định 20-seed, LOSO & Ensemble",
                       "Đánh giá trung thực trên cả cấu hình seed=42 lẫn 20 seed và Leave-One-Scenario-Out (14 folds)", 16)

    # Main table matching Table 5.2 in report
    t15 = s15.shapes.add_table(7, 5, Inches(0.65), Inches(1.58), Inches(8.65), Inches(4.02))
    style_table(
        t15.table,
        [2.75, 2.55, 1.15, 1.15, 1.05],
        ["Lớp / Chế độ đánh giá", "Phạm vi", "Precision", "Recall / F1", "FPR"],
        [
            ["Lớp 1 (Rule v2)", "664 mẫu (in-sample)", "1.000", "1.000", "0.0%"],
            ["Lớp 3 (Chain v2)", "664 mẫu (in-sample)", "1.000", "1.000", "0.0%"],
            ["Lớp 2 (ML — 20 seed)", "20 lần Group Split", "10/20 = 1.0", "Mean 0.789", "Min 0.250"],
            ["Lớp 2 (ML — LOSO)", "14 folds (664 mẫu)", "0.833", "0.833", "19.7%"],
            ["Ensemble OR (ML LOSO)", "Toàn bộ 664 mẫu", "0.857", "F1: 0.923", "19.7%"],
            ["Ensemble Đa số (ML LOSO)", "Toàn bộ 664 mẫu", "1.000", "1.000", "0.0%"],
        ],
        highlight_last=True
    )

    # Right KPI stack (honest, matching report)
    stat_boxes = [
        ("17 lệnh", "Cỡ mẫu hiệu dụng nhỏ", "664 dòng lặp từ 17 CommandLine", BLUE, BLUE_SOFT, BLUE_BORDER),
        ("F1 = 0.833", "Lớp 2 — LOSO (14 folds)", "Sót 60 P04 (-decode), 60 FP ở B05", ORANGE, ORANGE_SOFT, ORANGE_BORDER),
        ("10/20 seed", "Độ nhạy chia dữ liệu", "Trung bình 0.789, thấp nhất 0.250", RED, RED_SOFT, RED_BORDER),
    ]
    for i, (sn, st, sd, sc, sb, sbd) in enumerate(stat_boxes):
        sy = 1.58 + i * 1.38
        add_rect(s15, 9.52, sy, 3.16, 1.22, fill=sb, border=sbd, border_pt=1.4, rounded=True)
        add_text(s15, 9.7, sy + 0.08, 2.8, 0.45, sn, size=23, bold=True, color=sc)
        add_text(s15, 9.7, sy + 0.56, 2.8, 0.28, st, size=11.8, bold=True, color=NAVY)
        add_text(s15, 9.7, sy + 0.86, 2.8, 0.3, sd, size=10.2, color=TEXT_DARK)

    # Bottom honest caveat box
    add_rect(s15, 0.65, 5.78, 12.03, 0.98, fill=WHITE, border=GRAY_LINE, border_pt=1.3, rounded=True)
    add_rect(s15, 0.65, 5.78, 0.1, 0.98, fill=ORANGE)
    add_text(s15, 0.92, 5.86, 11.55, 0.82,
             "Diễn giải thận trọng: Vì Lớp 1 và Lớp 3 đã tinh chỉnh in-sample đạt 100%, dòng Ensemble Đa số (≥2/3) không chứng minh lợi ích vượt trội của việc kết hợp — nó chỉ minh họa khả năng chặn lan truyền 60 FP từ Lớp 2 so với phép OR (FPR = 19.7%).",
             size=12.6, color=TEXT_DARK, valign=MSO_ANCHOR.MIDDLE)

    # =========================================================================
    # SLIDE 16: ABLATION STUDY & GIẢI THÍCH MÔ HÌNH (SHAP)
    # =========================================================================
    s16 = prs.slides.add_slide(blank)
    add_content_chrome(s16, "Ablation Study & Giải thích mô hình (SHAP)",
                       "Tự kiểm chứng điểm yếu ẩn sau kết quả F1 = 1.000 trên cả 3 lớp", 17)

    # Left: 3 Ablation finding cards (clean, 1 key metric per layer)
    add_card(
        s16, 0.65, 1.55, 5.85, 1.58,
        "Lớp 1 (Rule) — Tín hiệu gánh chính",
        items=[
            ("Hai luật chủ lực:", "Kiểm tra ngoài Program Files và cờ -decode user-writable."),
            ("Tác động:", "Bỏ 1 trong 2 điều kiện → Recall giảm từ 1.0 xuống 0.83."),
        ],
        fill=WHITE, border=BLUE_BORDER, accent_bar=BLUE, title_size=14, body_size=12.5
    )
    add_card(
        s16, 0.65, 3.3, 5.85, 1.72,
        "Lớp 2 (ML) — Shortcut Learning & Thí nghiệm LOSO",
        items=[
            ("Bỏ nhóm độ dài (seed=42):", "Recall tụt 1.0 → 0.25 (sót toàn bộ P01); bỏ URL vẫn 80/80."),
            ("Kiểm chứng LOSO B05:", "Bỏ parent_cmdline_length hay thêm programfiles vẫn 60 FP ở B05 (nhiều khả năng do cụm đặc trưng tương quan & lệch kịch bản mshta)."),
        ],
        fill=ORANGE_SOFT, border=ORANGE, accent_bar=ORANGE, title_color=ORANGE, title_size=13.5, body_size=11.3
    )
    add_card(
        s16, 0.65, 5.18, 5.85, 1.62,
        "Lớp 3 (Chain) — Phụ thuộc EID 11 & đường dẫn \\markers\\",
        items=[
            ("Bỏ đường dẫn lab '\\markers\\':", "Recall tụt mạnh từ 1.000 → 0.547 (lọt P01, V01, 43/60 P02)."),
            ("Bỏ toàn bộ EID 11:", "Recall chỉ còn 0.325 (nhánh tiến trình con chưa kích hoạt)."),
        ],
        fill=RED_SOFT, border=RED_BORDER, accent_bar=RED, title_color=RED, title_size=13.5, body_size=11.8
    )

    # Right: SHAP bar chart
    add_text(s16, 6.75, 1.52, 5.93, 0.32, "Mức độ đóng góp đặc trưng SHAP (shap_bar.png)",
             size=13, bold=True, color=NAVY)
    add_image_fit(s16, IMG_SHAP, 6.75, 1.88, 5.93, 4.92, frame=True)

    # =========================================================================
    # SLIDE 17: ĐIỂM MẠNH, GIỚI HẠN & HƯỚNG PHÁT TRIỂN
    # =========================================================================
    s17 = prs.slides.add_slide(blank)
    add_content_chrome(s17, "Điểm mạnh, Giới hạn & Hướng phát triển",
                       "Đánh giá trung thực dưới góc nhìn kỹ thuật phòng thủ & bề mặt né tránh", 18)

    add_card(
        s17, 0.65, 1.6, 3.83, 5.15,
        "Điểm mạnh",
        items=[
            ("Telemetry thật:", "7.322 sự kiện Sysmon (EID 1/3/11/22) trong lab cô lập, công khai đủ lab/ & scripts/."),
            ("PE Metadata:", "Lọc bằng OriginalFileName bắt tốt biến thể đổi tên (T1036.003)."),
            ("Đánh giá chặt:", "Có Group Split, 20-seed, LOSO 14 folds và thử nghiệm bỏ/thêm đặc trưng."),
            ("Minh bạch:", "Báo cáo đủ v1→v2, Ablation (\\markers\\), SHAP & Sigma UUID v4."),
        ],
        fill=GREEN_SOFT, border=GREEN_BORDER, title_color=GREEN, accent_bar=GREEN, title_size=16, body_size=12.2
    )

    add_card(
        s17, 4.75, 1.6, 3.83, 5.15,
        "Giới hạn & Bề mặt Bypass",
        items=[
            ("Dữ liệu & Lọc EID 11:", "Chỉ 17 CommandLine lặp lại; Lớp 3 không thấy file ghi ngoài \\Users\\, \\Temp\\, D05_Lab."),
            ("Phụ thuộc \\markers\\:", "Bỏ đường dẫn lab làm Recall Lớp 3 giảm còn 0.547; v2 chỉnh in-sample."),
            ("Bypass Lớp 1 & 2:", "-verifyctl, /decode, mshta inline, hoặc Adversarial Padding."),
            ("Bypass Lớp 3:", "Fileless in-memory, sleep > 30s, hoặc PPID Spoofing thật."),
        ],
        fill=ORANGE_SOFT, border=ORANGE_BORDER, title_color=ORANGE, accent_bar=ORANGE, title_size=16, body_size=12.0
    )

    add_card(
        s17, 8.85, 1.6, 3.83, 5.15,
        "Hướng phát triển",
        items=[
            ("Kiểm chứng cơ chế:", "Bật Sysmon EID 7 (ImageLoad), Procmon, phân tích PE & đối chiếu HTTP log cho V03/V04."),
            ("Mở rộng thực nghiệm:", "Đo thực tế các bypass (-verifyctl, mshta inline) & thêm rundll32, regsvr32, bitsadmin."),
            ("Triển khai thực tế:", "Thay whitelist đường dẫn cứng bằng chữ ký số/ACL; tích hợp SIEM + AMSI/ASR."),
        ],
        fill=BLUE_SOFT, border=BLUE_BORDER, title_color=BLUE, accent_bar=BLUE, title_size=16, body_size=12.2
    )

    # =========================================================================
    # SLIDE 18: XIN CẢM ƠN (Gọn gàng: chỉ Xin cảm ơn! + Diệc Chí Tường)
    # =========================================================================
    s18 = prs.slides.add_slide(blank)
    set_bg(s18, NAVY)
    add_rect(s18, 9.6, 0, 3.733, 7.5, fill=NAVY_MID)
    add_rect(s18, 9.6, 0, 0.14, 7.5, fill=BLUE)
    for nx, ny in [(10.5, 2.2), (10.5, 3.6), (10.5, 5.0), (11.6, 2.9), (11.6, 4.3), (12.5, 3.6)]:
        add_oval(s18, nx, ny, 0.18, 0.18, fill=BLUE_LIGHT)

    add_text(s18, 1.1, 2.35, 8.0, 1.2, "Xin cảm ơn!", size=54, bold=True, color=WHITE)
    add_rect(s18, 1.1, 3.72, 2.2, 0.08, fill=ORANGE)
    add_text(s18, 1.1, 4.15, 8.0, 0.65, "Diệc Chí Tường", size=26, bold=True, color=BLUE_LIGHT)

    out_v2 = OUT_PATH
    try:
        prs.save(str(out_v2))
        saved = out_v2
    except PermissionError:
        saved = ROOT / "docs" / "D05_LOLBins_Presentation_v3.pptx"
        prs.save(str(saved))
    print(f"Đã tạo thành công: {saved} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    build_presentation()
